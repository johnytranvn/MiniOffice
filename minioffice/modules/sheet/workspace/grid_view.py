"""The cell grid: a QTableView over SheetModel that paints only what is visible.

One instance shows the sheet; frozen rows/columns are covered by up to three more views (*panes*) that share the
model and the selection, and "Split" adds a second one. No widget is created per cell.
"""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from openpyxl.utils.cell import column_index_from_string, get_column_letter
from PySide6.QtCore import QEvent, QModelIndex, QPointF, QRect, QRectF, Qt, QTimer
from PySide6.QtGui import QColor, QInputMethodEvent, QPainter, QPen
from PySide6.QtWidgets import QAbstractItemView, QApplication, QFrame, QTableView

from minioffice.modules.sheet import objects as ob
from minioffice.modules.sheet.workspace import overlay
from minioffice.modules.sheet.workspace.cell_delegate import CellDelegate
from minioffice.modules.sheet.workspace.cell_painter import CellPainter, screen_colors
from minioffice.modules.sheet.workspace.headers import GridHeader
from minioffice.modules.sheet.workspace.selection import area_text
from minioffice.ui.theme import PALETTES, current_theme

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.widget import SheetTab

HANDLE = 7   # size of selection handles in pixels


class GridView(QTableView):
    def __init__(self, tab: "SheetTab", owner: "GridView | None" = None, frozen: str = "") -> None:
        super().__init__(owner)
        self.tab = tab
        self.owner = owner            # the main view of a frozen pane
        self.frozen = frozen          # "top", "left", "corner" or "" for a normal view
        self.panes: dict[str, GridView] = {}
        self._custom: tuple[set[int], set[int]] = (set(), set())
        self._drag: dict[str, Any] | None = None
        self.setObjectName("SheetGrid")
        self.setHorizontalHeader(GridHeader(Qt.Orientation.Horizontal, self))
        self.setVerticalHeader(GridHeader(Qt.Orientation.Vertical, self))
        self.setShowGrid(False)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)  # the grid opens the editor itself
        self.setHorizontalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.setTabKeyNavigation(False)
        self.setMouseTracking(True)
        self.setAutoScroll(False)
        self.setWordWrap(False)
        self.cells = CellDelegate(self)
        self.setItemDelegate(self.cells)
        self.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.customContextMenuRequested.connect(self._cell_menu)
        for h, horizontal in ((self.horizontalHeader(), True), (self.verticalHeader(), False)):
            h.resizeDone.connect(lambda i, px, k=horizontal: tab.ctl.cells.header_resized(k, i + 1, px / self.zoom))
            h.fitRequested.connect(lambda i, k=horizontal: tab.ctl.cells.header_fit(k, i + 1))
            h.customContextMenuRequested.connect(lambda pos, k=horizontal: self._header_menu(k, pos))
        self._auto = QTimer(self)
        self._auto.setInterval(40)
        self._auto.timeout.connect(self._auto_scroll)
        if owner is not None:
            self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
            self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
            self.horizontalHeader().setVisible(frozen in ("left", "corner"))
            self.verticalHeader().setVisible(frozen in ("top", "corner"))
        else:
            self.horizontalScrollBar().valueChanged.connect(self._sync_panes)
            self.verticalScrollBar().valueChanged.connect(self._sync_panes)
            self.horizontalScrollBar().valueChanged.connect(self._more_columns)

    # -------------------------------------------------------- geometry
    @property
    def zoom(self) -> float:
        return self.tab.zoom

    def x(self, c: int) -> float:
        n = self.model().columnCount()
        return self.columnViewportPosition(c - 1) if c <= n else \
            self.columnViewportPosition(n - 1) + self.columnWidth(n - 1) + (c - n - 1) * self.horizontalHeader().defaultSectionSize()

    def w(self, c: int) -> float:
        return self.columnWidth(c - 1) if c <= self.model().columnCount() else self.horizontalHeader().defaultSectionSize()

    def y(self, r: int) -> float:
        n = self.model().rowCount()
        return self.rowViewportPosition(r - 1) if r <= n else \
            self.rowViewportPosition(n - 1) + self.rowHeight(n - 1) + (r - n - 1) * self.verticalHeader().defaultSectionSize()

    def h(self, r: int) -> float:
        return self.rowHeight(r - 1) if r <= self.model().rowCount() else self.verticalHeader().defaultSectionSize()

    def area_rect(self, a: tuple[int, int, int, int]) -> QRectF:
        x, y = self.x(a[1]), self.y(a[0])
        return QRectF(x, y, self.x(a[3]) + self.w(a[3]) - x, self.y(a[2]) + self.h(a[2]) - y)

    def object_rect(self, obj: Any) -> QRectF:
        """A floating object on screen (follows the real column and row positions at any zoom)."""
        z, a = self.zoom, obj.anchor
        if isinstance(a, ob.AbsoluteAnchor) or isinstance(a, str):
            r = ob.rect_of(self.tab.metrics(), obj)
            return QRectF(self.x(1) + r.x() * z, self.y(1) + r.y() * z, r.width() * z, r.height() * z)

        def point(m: Any) -> QPointF:
            return QPointF(self.x(m.col + 1) + m.colOff / ob.EMU * z, self.y(m.row + 1) + m.rowOff / ob.EMU * z)

        p = point(a._from)
        if isinstance(a, ob.TwoCellAnchor):
            q = point(a.to)
            return QRectF(p.x(), p.y(), max(1.0, q.x() - p.x()), max(1.0, q.y() - p.y()))
        return QRectF(p.x(), p.y(), a.ext.width / ob.EMU * z, a.ext.height / ob.EMU * z)

    def cell_at(self, pos: QPointF, clamp: bool = False) -> tuple[int, int] | None:
        x, y = int(pos.x()), int(pos.y())
        if clamp:
            vp = self.viewport()
            x, y = max(0, min(x, vp.width() - 1)), max(0, min(y, vp.height() - 1))
        r, c = self.rowAt(y), self.columnAt(x)
        if clamp:
            r = self.model().rowCount() - 1 if r < 0 else r
            c = self.model().columnCount() - 1 if c < 0 else c
        if r < 0 or c < 0:
            return None
        return self.tab.sel.grow_merged((r + 1, c + 1, r + 1, c + 1))[:2]   # any part of a merged cell is that cell

    # ----------------------------------------------------------- sizes
    def load_sizes(self) -> None:
        """Column widths, row heights, hidden sections and merged cells of the current sheet."""
        ws, z, m = self.tab.ws, self.zoom, self.tab.model()
        hh, vh = self.horizontalHeader(), self.verticalHeader()
        rows, cols = m.rowCount(), m.columnCount()
        hh.blockSignals(True)
        vh.blockSignals(True)
        for r in self._custom[0]:
            if r <= rows and self.isRowHidden(r - 1):
                vh.setSectionHidden(r - 1, False)
        for c in self._custom[1]:
            if c <= cols and self.isColumnHidden(c - 1):
                hh.setSectionHidden(c - 1, False)
        vh.setDefaultSectionSize(max(2, round(ob.default_row_px(ws) * z)))
        hh.setDefaultSectionSize(max(2, round(ob.default_col_px(ws) * z)))
        for r in self._custom[0]:   # sizes that may no longer be set (undo, another sheet)
            if r <= rows:
                vh.resizeSection(r - 1, vh.defaultSectionSize())
        for c in self._custom[1]:
            if c <= cols:
                hh.resizeSection(c - 1, hh.defaultSectionSize())
        self._custom = (set(), set())
        for letter, d in list(ws.column_dimensions.items()):
            try:
                c = column_index_from_string(letter)
            except ValueError:
                continue
            if c > cols or not (d.hidden or d.width):
                continue
            self._custom[1].add(c)
            if d.width:
                hh.resizeSection(c - 1, max(2, round(ob.width_to_px(d.width) * z)))
            if d.hidden:
                hh.setSectionHidden(c - 1, True)
        for r, px in m.auto_rows.items():
            if r <= rows:
                self._custom[0].add(r)
                vh.resizeSection(r - 1, max(2, round(px * z)))
        for r, d in list(ws.row_dimensions.items()):
            if r > rows or not (d.hidden or d.height):
                continue
            self._custom[0].add(r)
            if d.height:
                vh.resizeSection(r - 1, max(2, round(d.height * 96 / 72 * z)))
            if d.hidden:
                vh.setSectionHidden(r - 1, True)
        hh.blockSignals(False)
        vh.blockSignals(False)
        self.clearSpans()
        for mr in ws.merged_cells.ranges:
            if mr.size["rows"] * mr.size["columns"] > 1:
                self.setSpan(mr.min_row - 1, mr.min_col - 1, mr.max_row - mr.min_row + 1, mr.max_col - mr.min_col + 1)
        show = ws.sheet_view.showRowColHeaders is not False
        if self.owner is None:
            hh.setVisible(show)
            vh.setVisible(show)
        else:
            hh.setVisible(show and self.frozen in ("left", "corner"))
            vh.setVisible(show and self.frozen in ("top", "corner"))
        hh.updateGeometry()
        self.updateGeometries()
        for w in (hh.viewport(), vh.viewport(), self.viewport()):
            w.update()

    # ---------------------------------------------------- frozen panes
    def freeze(self, rows: int, cols: int) -> None:
        """Show the first *rows* rows / *cols* columns in panes that do not scroll."""
        want = ({"top"} if rows else set()) | ({"left"} if cols else set()) | ({"corner"} if rows and cols else set())
        for key in [k for k in self.panes if k not in want]:
            self.panes.pop(key).deleteLater()
        for key in ("top", "left", "corner"):
            if key in want and key not in self.panes:
                v = self.panes[key] = GridView(self.tab, self, key)
                v.setModel(self.model())
                old = v.selectionModel()
                v.setSelectionModel(self.selectionModel())
                if old is not None and old is not self.selectionModel():
                    old.deleteLater()
                v.load_sizes()
                v.show()
        self.place_panes()

    def frozen_size(self) -> tuple[int, int]:
        """(height, width) in pixels of the frozen part."""
        rows, cols = self.tab.frozen()
        return sum(self.rowHeight(r) for r in range(rows)), sum(self.columnWidth(c) for c in range(cols))

    def place_panes(self) -> None:
        if not self.panes:
            return
        fh, fw = self.frozen_size()
        hh = self.horizontalHeader().height() if self.horizontalHeader().isVisible() else 0
        vw = self.verticalHeader().width() if self.verticalHeader().isVisible() else 0
        fh, fw = min(fh, self.viewport().height()), min(fw, self.viewport().width())
        geo = {"top": QRect(0, hh, vw + self.viewport().width(), fh), "left": QRect(vw, 0, fw, hh + self.viewport().height()),
               "corner": QRect(0, 0, vw + fw, hh + fh)}
        for key in ("top", "left", "corner"):
            if key in self.panes:
                v = self.panes[key]
                v.setGeometry(geo[key])
                if vw:
                    v.verticalHeader().setFixedWidth(vw)
                if hh:
                    v.horizontalHeader().setFixedHeight(hh)
                v.raise_()
        self._sync_panes()

    def _sync_panes(self, *_a: Any) -> None:
        for key, v in self.panes.items():
            v.horizontalScrollBar().setValue(self.horizontalScrollBar().value() if key == "top" else 0)
            v.verticalScrollBar().setValue(self.verticalScrollBar().value() if key == "left" else 0)

    def updateGeometries(self) -> None:  # noqa: N802 - Qt API
        super().updateGeometries()
        if getattr(self, "panes", None):
            self.place_panes()

    def resizeEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().resizeEvent(e)
        self.place_panes()

    def focusInEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().focusInEvent(e)
        if self.owner is not None:  # not setFocusProxy(): PySide would make the owner a child of its own pane
            self.owner.setFocus(e.reason())

    def pane_for(self, r: int, c: int) -> "GridView":
        rows, cols = self.tab.frozen()
        key = "corner" if r <= rows and c <= cols else ("top" if r <= rows else ("left" if c <= cols else ""))
        return self.panes.get(key, self)

    def all_views(self) -> list["GridView"]:
        return [self, *self.panes.values()]

    def scrollTo(self, index: QModelIndex, hint: Any = QAbstractItemView.ScrollHint.EnsureVisible) -> None:  # noqa: N802
        if self.owner is not None or not index.isValid():
            return
        super().scrollTo(index, hint)
        rows, cols = self.tab.frozen()
        if self.panes:  # do not leave the cell under a frozen pane
            fh, fw = self.frozen_size()
            rect = self.visualRect(index)
            if index.row() >= rows and rect.top() < fh:
                self.verticalScrollBar().setValue(self.verticalScrollBar().value() - (fh - rect.top()))
            if index.column() >= cols and rect.left() < fw:
                self.horizontalScrollBar().setValue(self.horizontalScrollBar().value() - (fw - rect.left()))

    def wheelEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        if e.modifiers() & Qt.KeyboardModifier.ControlModifier:
            self.tab.ctl.view.zoom_step(1 if e.angleDelta().y() > 0 else -1)
            e.accept()
            return
        if self.owner is not None:
            self.owner.wheelEvent(e)
            return
        if e.modifiers() & Qt.KeyboardModifier.ShiftModifier and not e.angleDelta().x():  # sideways, as in other spreadsheets
            bar = self.horizontalScrollBar()
            bar.setValue(bar.value() - e.angleDelta().y())
            if e.angleDelta().y() < 0 and bar.value() >= bar.maximum() - 2:
                self.model().add_columns(10)
            e.accept()
            return
        super().wheelEvent(e)
        if e.angleDelta().y() < 0 and self.verticalScrollBar().value() >= self.verticalScrollBar().maximum() - 40:
            self.model().fetchMore(QModelIndex())

    def _more_columns(self, value: int) -> None:
        if value and value >= self.horizontalScrollBar().maximum() - 2 and self.model() is not None:
            self.model().add_columns(10)

    # -------------------------------------------------------- painting
    def visible_block(self, rect: QRect) -> tuple[list[int], list[int]]:
        r, c = self.rowAt(max(0, rect.top())), self.columnAt(max(0, rect.left()))
        rows, cols = [], []
        if r >= 0:
            n = self.model().rowCount()
            while r < n and self.rowViewportPosition(r) <= rect.bottom():
                if not self.isRowHidden(r):
                    rows.append(r + 1)
                r += 1
        if c >= 0:
            n = self.model().columnCount()
            while c < n and self.columnViewportPosition(c) <= rect.right():
                if not self.isColumnHidden(c):
                    cols.append(c + 1)
                c += 1
        return rows, cols

    def paintEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        p = QPainter(self.viewport())
        if self.model() is None:
            return
        rect = e.rect()
        colors = screen_colors()
        p.fillRect(rect, colors.base)
        rows, cols = self.visible_block(rect)
        grid = self.tab.ws.sheet_view.showGridLines is not False
        painter = CellPainter(self.model(), self.x, self.w, self.y, self.h, colors, self.zoom, grid)
        painter.paint(p, rows, cols)
        overlay.paint(self, p, rows, cols, painter)
        c = PALETTES[current_theme()]
        if self.frozen:
            p.setPen(QPen(QColor(c["muted"]), 1))
            b = self.viewport().rect()
            if self.frozen in ("top", "corner"):
                p.drawLine(b.bottomLeft(), b.bottomRight())
            if self.frozen in ("left", "corner"):
                p.drawLine(b.topRight(), b.bottomRight())
        p.end()

    def selectionChanged(self, a: Any, b: Any) -> None:  # noqa: N802 - Qt API
        super().selectionChanged(a, b)
        self.refresh()

    def refresh(self) -> None:
        """Frames and handles reach outside the changed cells, so the visible part is repainted."""
        self.viewport().update()
        self.horizontalHeader().viewport().update()
        self.verticalHeader().viewport().update()

    def dataChanged(self, tl: QModelIndex, br: QModelIndex, roles: Any = ()) -> None:  # noqa: N802 - Qt API
        super().dataChanged(tl, br, roles)
        if not tl.isValid():
            return
        if br.row() - tl.row() > 200:
            self.viewport().update()
            return
        # text may flow into the neighbours: repaint the row band
        y = self.rowViewportPosition(tl.row())
        self.viewport().update(QRect(0, y - 2, self.viewport().width(), self.rowViewportPosition(br.row()) + self.rowHeight(br.row()) - y + 4))

    def header_state(self, horizontal: bool, index: int) -> int:
        """0: not selected, 1: part of the selection, 2: whole row/column selected."""
        n = index + 1
        state = 0
        sel = self.tab.sel
        for a in sel.raw():
            lo, hi = (a[1], a[3]) if horizontal else (a[0], a[2])
            if lo <= n <= hi:
                if sel.is_full_cols(a) if horizontal else sel.is_full_rows(a):
                    return 2
                state = 1
        return state

    def outline_level(self, horizontal: bool, index: int) -> int:
        ws = self.tab.ws
        if horizontal:
            key = get_column_letter(index + 1)
            return int(ws.column_dimensions[key].outlineLevel or 0) if key in ws.column_dimensions else 0
        return int(ws.row_dimensions[index + 1].outlineLevel or 0) if index + 1 in ws.row_dimensions else 0

    # ----------------------------------------------------------- mouse
    def activated_pane(self) -> None:
        if self.owner is None:
            self.tab.workspace.active = self

    def mousePressEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        self.activated_pane()
        pos = e.position()
        cell = self.cell_at(pos)
        ed = self.tab.active_editor()
        if ed is not None and e.button() == Qt.MouseButton.LeftButton and ed.can_pick() and cell:
            self._drag = {"kind": "pick", "a": cell, "ed": ed}
            ed.pick(self.tab.pick_text((*cell, *cell)))
            ed.setFocus()
            return
        if e.button() == Qt.MouseButton.RightButton:
            hit = overlay.object_at(self, pos)
            if hit is not None:
                self.tab.ctl.obj.select([hit])
            elif cell and not any(a[0] <= cell[0] <= a[2] and a[1] <= cell[1] <= a[3] for a in self.tab.sel.areas()):
                self.tab.ctl.obj.select([])
                self.tab.sel.select((*cell, *cell), scroll=False)
            return
        if e.button() != Qt.MouseButton.LeftButton:
            super().mousePressEvent(e)
            return
        self.setFocus()
        self.tab.finish_editing()
        if self._object_press(e, pos) or cell is None:
            return
        self.tab.ctl.obj.select([])
        if overlay.button_at(self, pos, cell):
            return
        if overlay.fill_handle(self).adjusted(-3, -3, 3, 3).contains(pos) and self.tab.sel.kind() in ("cell", "range"):
            self._drag = {"kind": "fill", "src": self.tab.sel.bounds(), "dst": None}
            return
        mod = e.modifiers()
        if mod & Qt.KeyboardModifier.ControlModifier and self.tab.ctl.ins.open_link_at(*cell):
            return
        sel = self.tab.sel
        base: list = []
        if mod & Qt.KeyboardModifier.ShiftModifier:
            anchor = sel.current()
            sel.select(self._span(anchor, cell), anchor, scroll=False)
        else:
            anchor = cell
            if mod & Qt.KeyboardModifier.ControlModifier:
                base = list(sel.raw())
            sel.select_many([*base, (*cell, *cell)], cell, scroll=False)
        self._drag = {"kind": "select", "a": anchor, "base": base, "last": cell}

    @staticmethod
    def _span(a: tuple[int, int], b: tuple[int, int]) -> tuple[int, int, int, int]:
        return min(a[0], b[0]), min(a[1], b[1]), max(a[0], b[0]), max(a[1], b[1])

    def _object_press(self, e: Any, pos: QPointF) -> bool:
        obj_ctl = self.tab.ctl.obj
        grip = overlay.handle_at(self, pos)
        hit = obj_ctl.selected[0] if grip and len(obj_ctl.selected) == 1 else overlay.object_at(self, pos)
        if hit is None:
            return False
        if e.modifiers() & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier):
            obj_ctl.toggle(hit)
        elif not any(o is hit for o in obj_ctl.selected):
            obj_ctl.select(obj_ctl.group_of(hit))
        if self.tab.can_edit_objects():
            self._drag = {"kind": "object", "grip": grip or "", "start": pos, "delta": QPointF(0, 0), "moved": False}
        return True

    def mouseMoveEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        pos, d = e.position(), self._drag
        if d is None:
            self._hover(pos)
            return
        d["pos"] = pos
        vp = self.viewport().rect()
        if d["kind"] in ("select", "fill", "pick"):
            if not vp.contains(pos.toPoint()):
                if not self._auto.isActive():
                    self._auto.start()
            else:
                self._auto.stop()
        self._drag_to(pos)

    def _drag_to(self, pos: QPointF) -> None:
        d = self._drag
        if d is None:
            return
        if d["kind"] == "object":
            d["delta"] = pos - d["start"]
            if d["moved"] or d["delta"].manhattanLength() > 3:
                d["moved"] = True
                self.tab.workspace.refresh()
            return
        cell = self.cell_at(pos, clamp=True)
        if cell is None:
            return
        if d["kind"] == "select" and cell != d["last"]:
            d["last"] = cell
            self.tab.sel.select_many([*d["base"], self._span(d["a"], cell)], d["a"], scroll=False)
        elif d["kind"] == "pick":
            d["ed"].pick(self.tab.pick_text(self._span(d["a"], cell)))
        elif d["kind"] == "fill":
            a = d["src"]
            down, right = max(cell[0] - a[2], a[0] - cell[0], 0), max(cell[1] - a[3], a[1] - cell[1], 0)
            if not down and not right:
                d["dst"] = None
            elif down >= right:
                d["dst"] = (min(a[0], cell[0]), a[1], max(a[2], cell[0]), a[3])
            else:
                d["dst"] = (a[0], min(a[1], cell[1]), a[2], max(a[3], cell[1]))
            self.viewport().update()

    def _auto_scroll(self) -> None:
        d = self._drag
        if d is None or "pos" not in d:
            self._auto.stop()
            return
        view, vp, pos = self.owner or self, self.viewport().rect(), d["pos"]
        for bar, over in ((view.verticalScrollBar(), min(0, pos.y() - vp.top()) + max(0, pos.y() - vp.bottom())),
                          (view.horizontalScrollBar(), min(0, pos.x() - vp.left()) + max(0, pos.x() - vp.right()))):
            if over:
                bar.setValue(bar.value() + int(max(-60, min(60, over))))
        self._drag_to(pos)

    def mouseReleaseEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        d, self._drag = self._drag, None
        self._auto.stop()
        if d is None:
            super().mouseReleaseEvent(e)
            return
        if d["kind"] == "fill" and d["dst"]:
            self.tab.ctl.clip.fill_to(d["src"], d["dst"], copy_only=bool(e.modifiers() & Qt.KeyboardModifier.ControlModifier))
        elif d["kind"] == "pick":
            d["ed"].setFocus()
        elif d["kind"] == "object" and d["moved"]:
            self.tab.ctl.obj.dragged(d["grip"], d["delta"] / self.zoom)
        elif d["kind"] == "select":
            self.tab.selection_done()
        self.viewport().update()

    def mouseDoubleClickEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        pos = e.position()
        hit = overlay.object_at(self, pos)
        if hit is not None:
            self.tab.ctl.obj.edit(hit)
            return
        if overlay.fill_handle(self).adjusted(-3, -3, 3, 3).contains(pos):
            self.tab.ctl.clip.fill_auto()
            return
        cell = self.cell_at(pos)
        if cell:
            self.start_edit(*self.tab.sel.grow_merged((*cell, *cell))[:2])

    def _hover(self, pos: QPointF) -> None:
        grip = overlay.handle_at(self, pos)
        S = Qt.CursorShape
        if grip:
            shape = {"nw": S.SizeFDiagCursor, "se": S.SizeFDiagCursor, "ne": S.SizeBDiagCursor, "sw": S.SizeBDiagCursor,
                     "n": S.SizeVerCursor, "s": S.SizeVerCursor}.get(grip, S.SizeHorCursor)
        elif overlay.object_at(self, pos) is not None:
            shape = S.SizeAllCursor
        elif overlay.fill_handle(self).adjusted(-3, -3, 3, 3).contains(pos):
            shape = S.CrossCursor
        else:
            shape = S.ArrowCursor
        if self.viewport().cursor().shape() != shape:
            self.viewport().setCursor(shape)

    def dragged_rect(self, obj: Any) -> QRectF:
        """Screen rectangle of an object, including a drag in progress."""
        r = self.object_rect(obj)
        for v in self.tab.workspace.views():
            d = v._drag
            if d and d["kind"] == "object" and d["moved"] and any(o is obj for o in self.tab.ctl.obj.selected):
                return overlay.resized(r, d["grip"], d["delta"], keep_ratio=ob.kind_of(obj) == "image")
        return r

    # ------------------------------------------------------------ menus
    def _cell_menu(self, pos: Any) -> None:
        self.tab.menus.cells(self.viewport().mapToGlobal(pos))

    def _header_menu(self, horizontal: bool, pos: Any) -> None:
        header = self.horizontalHeader() if horizontal else self.verticalHeader()
        i = header.logicalIndexAt(pos)
        if i >= 0 and self.header_state(horizontal, i) != 2:
            (self.selectColumn if horizontal else self.selectRow)(i)
        self.tab.menus.cells(header.viewport().mapToGlobal(pos))

    # --------------------------------------------------------- editing
    def start_edit(self, r: int, c: int, text: str | None = None) -> bool:
        """Open the in-cell editor; *text* replaces the content (typing over a cell)."""
        if self.owner is not None:
            return self.owner.start_edit(r, c, text)
        if not self.tab.may_edit(r, c):
            return False
        pane = self.pane_for(r, c)
        idx = self.model().index(r - 1, c - 1)
        if (r, c) != self.tab.sel.current():
            self.tab.sel.select((r, c, r, c))
        self.scrollTo(idx)
        QTableView.setEditTriggers(pane, QAbstractItemView.EditTrigger.AllEditTriggers)
        QTableView.edit(pane, idx)
        QTableView.setEditTriggers(pane, QAbstractItemView.EditTrigger.NoEditTriggers)
        ed = pane.cells.editor
        if ed is None:
            return False
        pane.cells.typed = text is not None
        if text is not None:
            ed.setText(text)
        ed.setCursorPosition(len(ed.text()))
        ed.setFocus()
        return True

    def inputMethodEvent(self, e: QInputMethodEvent) -> None:  # noqa: N802 - Qt API
        """Typing with an input method (Vietnamese Telex, Chinese...) starts editing too."""
        if (e.commitString() or e.preeditString()) and self.start_edit(*self.tab.sel.current(), ""):
            QApplication.sendEvent(self.pane_for(*self.tab.sel.current()).cells.editor, e)
            return
        super().inputMethodEvent(e)

    # -------------------------------------------------------- keyboard
    OWN_KEYS = {Qt.Key.Key_Home, Qt.Key.Key_End, Qt.Key.Key_Left, Qt.Key.Key_Right, Qt.Key.Key_Up, Qt.Key.Key_Down,
                Qt.Key.Key_PageUp, Qt.Key.Key_PageDown, Qt.Key.Key_Space}

    def event(self, e: QEvent) -> bool:
        if e.type() == QEvent.Type.ShortcutOverride and e.key() in self.OWN_KEYS and \
                not e.modifiers() & Qt.KeyboardModifier.AltModifier:
            e.accept()  # Ctrl+Home goes to A1 here, not to the MiniOffice start page
            return True
        if e.type() == QEvent.Type.KeyPress and e.key() in (Qt.Key.Key_Tab, Qt.Key.Key_Backtab):
            self.keyPressEvent(e)
            return True
        return super().event(e)

    def _shown(self, r: int, c: int, dr: int, dc: int) -> tuple[int, int]:
        """The next visible cell from (r, c) in a direction (merged cells count as one)."""
        m = self.model()
        area = self.tab.sel.grow_merged((r, c, r, c))
        nr = area[2] + 1 if dr > 0 else (area[0] - 1 if dr < 0 else r)
        nc = area[3] + 1 if dc > 0 else (area[1] - 1 if dc < 0 else c)
        if nr > m.rowCount():
            m.fetchMore(QModelIndex())
        if nc > m.columnCount():
            m.add_columns(5)
        while 1 <= nr <= m.rowCount() and self.isRowHidden(nr - 1):
            nr += 1 if dr > 0 else -1
        while 1 <= nc <= m.columnCount() and self.isColumnHidden(nc - 1):
            nc += 1 if dc > 0 else -1
        if not (1 <= nr <= m.rowCount() and 1 <= nc <= m.columnCount()):
            return r, c
        return nr, nc

    def _jump(self, r: int, c: int, dr: int, dc: int) -> tuple[int, int]:
        """Ctrl+arrow: to the edge of the block of filled cells, or to the next filled cell."""
        ws = self.tab.ws
        filled = lambda rr, cc: ws._cells.get((rr, cc)) is not None and ws._cells[(rr, cc)].value not in (None, "")  # noqa: E731
        lim_r, lim_c = max(ws.max_row, 1), max(ws.max_column, 1)
        if dr:
            line = sorted(rr for (rr, cc), v in ws._cells.items() if cc == c and v.value not in (None, ""))
        else:
            line = sorted(cc for (rr, cc), v in ws._cells.items() if rr == r and v.value not in (None, ""))
        d, at = dr or dc, r if dr else c
        nxt = filled(r + dr, c + dc) if r + dr > 0 and c + dc > 0 else False
        if filled(r, c) and nxt:
            have = set(line)
            while at + d in have:
                at += d
        else:
            rest = [v for v in line if (v > at if d > 0 else v < at)]
            at = (rest[0] if d > 0 else rest[-1]) if rest else (1 if d < 0 else max(at, lim_r if dr else lim_c))
        return (at, c) if dr else (r, at)

    def step(self, dr: int, dc: int, extend: bool = False, jump: bool = False) -> None:
        sel = self.tab.sel
        cur = sel.current()
        start = sel.end if extend else cur
        to = self._jump(*start, dr, dc) if jump else self._shown(*start, dr, dc)
        self.go(to, extend)

    def go(self, to: tuple[int, int], extend: bool = False) -> None:
        sel = self.tab.sel
        if extend:
            cur = sel.current()
            sel.select(self._span(cur, to), cur, scroll=False)
            sel.end = to
            self.model().ensure_size(*to)
            self.scrollTo(self.model().index(to[0] - 1, to[1] - 1))
        else:
            sel.select((*to, *to))

    def keyPressEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        if self.owner is not None:
            self.owner.keyPressEvent(e)
            return
        K, M = Qt.Key, Qt.KeyboardModifier
        key, mod, tab = e.key(), e.modifiers(), self.tab
        ctrl, shift, alt = bool(mod & M.ControlModifier), bool(mod & M.ShiftModifier), bool(mod & M.AltModifier)
        objs = tab.ctl.obj.selected
        arrows = {K.Key_Up: (-1, 0), K.Key_Down: (1, 0), K.Key_Left: (0, -1), K.Key_Right: (0, 1)}
        e.accept()
        if objs and key in arrows:
            tab.ctl.obj.nudge(arrows[key][1] * (1 if ctrl else 8), arrows[key][0] * (1 if ctrl else 8))
        elif objs and key in (K.Key_Delete, K.Key_Backspace):
            tab.ctl.obj.delete()
        elif objs and key == K.Key_Escape:
            tab.ctl.obj.select([])
        elif key in arrows and alt and key == K.Key_Down:
            overlay.open_choices(self, *tab.sel.current())
        elif key in arrows and not alt:
            self.step(*arrows[key], extend=shift, jump=ctrl)
        elif key in (K.Key_Return, K.Key_Enter) and not ctrl:
            self._walk(-1 if shift else 1, 0)
        elif key in (K.Key_Tab, K.Key_Backtab):
            self._walk(0, -1 if shift or key == K.Key_Backtab else 1)
        elif key == K.Key_Home:
            fr, fc = tab.frozen()
            self.go((fr + 1, fc + 1) if ctrl else ((tab.sel.end if shift else tab.sel.current())[0], 1), shift)
        elif key == K.Key_End:
            r, _c = tab.sel.end if shift else tab.sel.current()
            row = [cc for (rr, cc), v in tab.ws._cells.items() if rr == r and v.value not in (None, "")]
            self.go((max(1, tab.ws.max_row), max(1, tab.ws.max_column)) if ctrl else (r, max(row, default=1)), shift)
        elif key in (K.Key_PageUp, K.Key_PageDown):
            if ctrl:
                tab.ctl.cells.step_sheet(1 if key == K.Key_PageDown else -1)
            else:
                self._page(1 if key == K.Key_PageDown else -1, alt, shift)
        elif key == K.Key_Delete:
            tab.ctl.clip.clear_contents()
        elif key == K.Key_Backspace:
            self.start_edit(*tab.sel.current(), "")
        elif key == K.Key_F2 and not shift:
            self.start_edit(*tab.sel.current())
        elif key == K.Key_Escape:
            tab.ctl.clip.cancel()
        elif key == K.Key_Space and (ctrl or shift):
            a, m = tab.sel.bounds(), self.model()
            if ctrl and shift:
                tab.ctl.clip.select_all()
            else:
                tab.sel.select((1, a[1], m.rowCount(), a[3]) if ctrl else (a[0], 1, a[2], m.columnCount()), tab.sel.current(), scroll=False)
        elif ctrl and not alt and key == K.Key_C:
            tab.ctl.clip.copy()
        elif ctrl and not alt and key == K.Key_X:
            tab.ctl.clip.cut()
        elif ctrl and not alt and key == K.Key_V:
            tab.ctl.clip.paste_values() if shift else tab.ctl.clip.paste()
        elif ctrl and not alt and key == K.Key_A:
            tab.ctl.clip.select_all()
        elif ctrl and not alt and key in (K.Key_Semicolon, K.Key_Colon):
            tab.ctl.clip.insert_now(time=shift)
        elif e.text() and e.text().isprintable() and (not ctrl or alt):
            self.start_edit(*tab.sel.current(), e.text())
        else:
            e.ignore()

    def _walk(self, dr: int, dc: int) -> None:
        """Enter/Tab: next cell; inside a selected range they go round the range."""
        sel = self.tab.sel
        if sel.kind() != "range" or len(sel.raw()) != 1:
            self.step(dr, dc)
            return
        (r1, c1, r2, c2), (r, c) = sel.areas()[0], sel.current()
        w, h = c2 - c1 + 1, r2 - r1 + 1
        n = ((c - c1) * h + (r - r1) + dr) if dr else ((r - r1) * w + (c - c1) + dc)
        n %= w * h
        to = (r1 + n % h, c1 + n // h) if dr else (r1 + n // w, c1 + n % w)
        sel.select((r1, c1, r2, c2), to, scroll=True)

    def _page(self, d: int, sideways: bool, extend: bool) -> None:
        r, c = self.tab.sel.end if extend else self.tab.sel.current()
        fh, fw = self.frozen_size() if self.panes else (0, 0)
        if sideways:
            n = max(1, int((self.viewport().width() - fw) / self.horizontalHeader().defaultSectionSize()) - 1)
            self.model().ensure_size(1, c + d * n + 2 if d > 0 else 1)
            self.go((r, max(1, c + d * n)), extend)
            return
        n = max(1, int((self.viewport().height() - fh) / self.verticalHeader().defaultSectionSize()) - 1)
        if d > 0 and r + n > self.model().rowCount():
            self.model().fetchMore(QModelIndex())
        self.go((max(1, min(self.model().rowCount(), r + d * n)), c), extend)
        self.verticalScrollBar().setValue(self.verticalScrollBar().value() + d * n * self.verticalHeader().defaultSectionSize())


__all__ = ["GridView", "area_text"]
