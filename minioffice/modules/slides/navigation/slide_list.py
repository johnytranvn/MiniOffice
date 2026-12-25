"""Slides as small pictures: the panel on the left and the slide sorter. Pictures are drawn only when seen and changed."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QEvent, QMimeData, QPoint, QRect, QRectF, QSize, Qt, QTimer
from PySide6.QtGui import QColor, QDrag, QPainter, QPen, QPixmap
from PySide6.QtWidgets import QAbstractItemView, QHBoxLayout, QLabel, QListWidget, QListWidgetItem, QStyle, QStyledItemDelegate, QToolButton, QVBoxLayout, QWidget

from minioffice.i18n import tr
from minioffice.modules.slides import comments
from minioffice.modules.slides.animation import effects, transitions
from minioffice.modules.slides.render import RenderOptions
from minioffice.modules.slides.resources.icons import icon

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.widget import SlidesTab

ACCENT = QColor("#D9572B")
_DRAG = "application/x-minioffice-slide-rows"
HEAD = 24


class _Delegate(QStyledItemDelegate):
    def __init__(self, view: "SlideList") -> None:
        super().__init__(view)
        self.view = view

    def sizeHint(self, _opt: Any, index: Any) -> QSize:  # noqa: N802 - Qt API
        return self.view.item_size(index.row())

    def paint(self, p: QPainter, opt: Any, index: Any) -> None:
        v, row = self.view, index.row()
        if row >= len(v.tab.doc):
            return
        p.save()
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        text = opt.palette.text().color()
        muted = QColor(text)
        muted.setAlpha(150)
        rect = QRect(opt.rect)
        head = v.heads.get(row)
        if v.has_sections:
            if head is not None:
                r = QRect(rect.x() + 2, rect.y(), rect.width() - 4 if not v.grid else v.thumb_w + 20, HEAD)
                p.fillRect(r, opt.palette.alternateBase())
                p.setPen(text)
                f = p.font()
                f.setBold(True)
                p.setFont(f)
                arrow = "▸" if head[0] in v.collapsed else "▾"
                p.drawText(r.adjusted(6, 0, -4, 0), Qt.AlignmentFlag.AlignVCenter, p.fontMetrics().elidedText(f"{arrow} {head[1]} ({head[2]})", Qt.TextElideMode.ElideRight, r.width() - 10))
                f.setBold(False)
                p.setFont(f)
            if head is not None or v.grid:
                rect.setTop(rect.top() + HEAD)
        if row in v.folded:
            p.restore()
            return
        slide = v.tab.doc.slides[row]
        hidden = v.tab.doc.is_hidden(slide)
        box = v.picture_rect(rect)
        chosen = bool(opt.state & QStyle.StateFlag.State_Selected)
        current = row == v.currentRow()
        if chosen:
            p.setPen(QPen(ACCENT, 3 if current else 2))
            p.setBrush(QColor(217, 87, 43, 28))
            p.drawRoundedRect(QRectF(box).adjusted(-4, -4, 4, 4), 5, 5)
        pm = v.picture(row)
        p.fillRect(box, QColor("white"))
        if pm is not None:
            p.setOpacity(0.45 if hidden else 1)
            p.drawPixmap(box, pm)
            p.setOpacity(1)
        p.setPen(QPen(QColor(128, 135, 148, 150), 1))
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawRect(box)
        num = QRect(rect.x() + 2, box.y(), v.left - 9, 18)
        p.setPen(ACCENT if chosen else text)
        p.drawText(num, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignTop, str(row + 1))
        if hidden:
            p.setPen(QPen(muted, 1.4))
            p.drawLine(num.right() - p.fontMetrics().horizontalAdvance(str(row + 1)) - 3, num.top() + 15, num.right() + 2, num.top() + 1)
        for k, name in enumerate(v.marks(slide)):
            icon(name, muted.name()).paint(p, QRect(num.right() - 13, box.y() + 19 + k * 16, 14, 14))
        f = p.font()
        f.setPointSizeF(max(7.0, f.pointSizeF() - 1))
        p.setFont(f)
        p.setPen(muted)
        line = QRect(box.x(), box.bottom() + 5, box.width(), 15)
        p.drawText(line, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, p.fontMetrics().elidedText(v.tab.doc.slide_title(slide).replace("\n", " "), Qt.TextElideMode.ElideRight, line.width()))
        p.restore()


class SlideList(QListWidget):
    """Row number == position of the slide."""

    def __init__(self, tab: "SlidesTab", grid: bool = False) -> None:
        super().__init__()
        self.tab, self.grid = tab, grid
        self.setObjectName("SlideList")
        self.left = 30
        self.thumb_w = 210 if grid else 150
        self.heads: dict[int, tuple[str, str, int]] = {}      # first row -> (key, name, number of slides)
        self.collapsed: set[str] = set()
        self.folded: set[int] = set()
        self.has_sections = False
        self._pix: dict[int, QPixmap] = {}
        self._dirty: set[int] = set()
        self._marks: dict[int, list[str]] = {}
        self._drop = -1
        self.setItemDelegate(_Delegate(self))
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setDragEnabled(True)
        self.setAcceptDrops(True)
        self.setDragDropMode(QAbstractItemView.DragDropMode.DragDrop)
        self.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setFrameShape(QListWidget.Shape.NoFrame)
        if grid:
            self.setViewMode(QListWidget.ViewMode.IconMode)
            self.setResizeMode(QListWidget.ResizeMode.Adjust)
            self.setMovement(QListWidget.Movement.Snap)
            self.setSpacing(4)
        self.setDragDropMode(QAbstractItemView.DragDropMode.DragDrop)
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(0)
        self._timer.timeout.connect(self._render_some)
        self._wanted: list[int] = []

    # --------------------------------------------------------- content
    def ratio(self) -> float:
        w, h = self.tab.doc.size
        return h / w

    def item_size(self, row: int) -> QSize:
        head = HEAD if self.has_sections and (row in self.heads or self.grid) else 0
        if row in self.folded:
            return QSize(self.thumb_w + self.left + 16, head or 1)
        return QSize(self.thumb_w + self.left + 16, head + round(self.thumb_w * self.ratio()) + 32)

    def picture_rect(self, rect: QRect) -> QRect:
        return QRect(rect.x() + self.left, rect.y() + 8, self.thumb_w, round(self.thumb_w * self.ratio()))

    def reload(self) -> None:
        """Rows and sections again after slides were added, deleted or moved; keeps the current row where possible."""
        n, cur = len(self.tab.doc), self.currentRow()
        self.blockSignals(True)
        while self.count() > n:
            self.takeItem(self.count() - 1)
        while self.count() < n:
            it = QListWidgetItem()
            it.setFlags(Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsDragEnabled)
            self.addItem(it)
        self.heads.clear()
        self.folded.clear()
        for name, idx in self.tab.doc.sections():
            if idx:
                key = f"{name}|{self.tab.doc.slides[idx[0]].slide_id}"
                self.heads[idx[0]] = (key, name, len(idx))
                if key in self.collapsed:
                    self.folded.update(idx)
        self.has_sections = bool(self.heads)
        for i in range(n):
            self.setRowHidden(i, i in self.folded and (i not in self.heads or self.grid))
        alive = {id(s.part) for s in self.tab.doc.slides}
        self._pix = {k: v for k, v in self._pix.items() if k in alive}
        self._marks.clear()
        if n and not 0 <= cur < n:
            self.setCurrentRow(min(max(cur, 0), n - 1))
        self.blockSignals(False)
        self.scheduleDelayedItemsLayout()
        self.viewport().update()

    def marks(self, slide: Any) -> list[str]:
        """Small signs beside the picture: transition, animation, comments."""
        k = id(slide.part)
        if k not in self._marks:
            out = []
            if transitions.read(slide).kind != "none":
                out.append("p_t_fade")
            if effects.read(slide):
                out.append("p_a")
            if comments.read(self.tab.doc, slide):
                out.append("comment")
            self._marks[k] = out
        return self._marks[k]

    # -------------------------------------------------------- pictures
    def picture(self, row: int) -> QPixmap | None:
        k = id(self.tab.doc.slides[row].part)
        if (k not in self._pix or k in self._dirty) and row not in self._wanted:
            self._wanted.append(row)
            self._timer.start()
        return self._pix.get(k)

    def mark(self, slides: list[Any]) -> None:
        for s in slides:
            self._dirty.add(id(s.part))
            self._marks.pop(id(s.part), None)
        self.viewport().update()

    def mark_all(self) -> None:
        self.mark(list(self.tab.doc.slides))

    def _render_some(self) -> None:
        """One picture at a time, so the window stays responsive."""
        if not self._wanted:
            return
        row = self._wanted.pop(0)
        if row < len(self.tab.doc):
            self.draw_row(row)
        if self._wanted:
            self._timer.start()

    def draw_row(self, row: int) -> None:
        s = self.tab.doc.slides[row]
        dpr = self.devicePixelRatioF()
        pm = QPixmap.fromImage(self.tab.renderer.render_image(s, round(self.thumb_w * dpr), RenderOptions(edit_mode=False)))
        self._pix[id(s.part)] = pm
        self._dirty.discard(id(s.part))
        self.update(self.model().index(row, 0))

    def finish(self) -> None:
        """Draw everything that is waiting (tests and screenshots)."""
        while self._wanted:
            self._render_some()

    # ------------------------------------------------------- selection
    def rows(self) -> list[int]:
        return sorted(i.row() for i in self.selectedIndexes() if i.row() < len(self.tab.doc))

    def select(self, rows: list[int]) -> None:
        self.blockSignals(True)
        self.clearSelection()
        for r in rows:
            if 0 <= r < self.count():
                self.item(r).setSelected(True)
        self.blockSignals(False)
        self.viewport().update()

    def collapse_all(self, on: bool) -> None:
        self.collapsed = {h[0] for h in self.heads.values()} if on else set()
        self.reload()

    def set_thumb_width(self, w: int) -> None:
        w = max(80, min(420, w))
        if w != self.thumb_w:
            self.thumb_w = w
            self._dirty = {id(s.part) for s in self.tab.doc.slides}
            self.scheduleDelayedItemsLayout()

    def _head_at(self, pos: QPoint) -> int:
        it = self.itemAt(pos)
        if it is None or not self.has_sections:
            return -1
        row = self.row(it)
        return row if row in self.heads and pos.y() < self.visualItemRect(it).y() + HEAD else -1

    # ---------------------------------------------------------- events
    def resizeEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().resizeEvent(e)
        if not self.grid:
            self.set_thumb_width(self.viewport().width() - self.left - 16)

    def mousePressEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        h = self._head_at(e.position().toPoint())
        if h >= 0:
            if e.button() == Qt.MouseButton.LeftButton:
                key = self.heads[h][0]
                self.collapsed ^= {key}
                self.reload()
            elif e.button() == Qt.MouseButton.RightButton:
                self.tab.go_to(h)
                self.tab.menus.section().exec(e.globalPosition().toPoint())
            return
        super().mousePressEvent(e)

    def mouseDoubleClickEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        if self.itemAt(e.position().toPoint()) is not None and self._head_at(e.position().toPoint()) < 0:
            self.tab.set_view_mode("normal")

    def contextMenuEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        if self._head_at(e.pos()) < 0:
            it = self.itemAt(e.pos())
            if it is not None and not it.isSelected():
                self.setCurrentItem(it)
            self.tab.menus.thumbnail().exec(e.globalPos())

    def keyPressEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        k, ctl, ctrl = e.key(), self.tab.ctl, e.modifiers() & Qt.KeyboardModifier.ControlModifier
        if k in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace):
            ctl.slides.delete()
        elif k in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self.tab.set_view_mode("normal") if self.grid else ctl.slides.add()
        elif k == Qt.Key.Key_F2:
            ctl.slides.rename()
        elif ctrl and k in (Qt.Key.Key_Up, Qt.Key.Key_Down):
            ctl.slides.move_up() if k == Qt.Key.Key_Up else ctl.slides.move_down()
        else:
            super().keyPressEvent(e)

    def wheelEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        if self.grid and e.modifiers() & Qt.KeyboardModifier.ControlModifier:
            self.set_thumb_width(self.thumb_w + (20 if e.angleDelta().y() > 0 else -20))
            return
        super().wheelEvent(e)

    # ----------------------------------------------------- drag & drop
    def startDrag(self, _actions: Any) -> None:  # noqa: N802 - Qt API
        rows = self.rows()
        if not rows or not self.tab.may_edit():
            return
        md = QMimeData()
        md.setData(_DRAG, ",".join(map(str, rows)).encode())
        d = QDrag(self)
        d.setMimeData(md)
        pm = self.picture(rows[0])
        if pm is not None:
            d.setPixmap(pm.scaledToWidth(110, Qt.TransformationMode.SmoothTransformation))
        d.exec(Qt.DropAction.MoveAction)
        self._drop = -1
        self.viewport().update()

    def dragEnterEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        if e.mimeData().hasFormat(_DRAG):
            e.acceptProposedAction()

    def dragMoveEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        self._drop = self.target(e.position().toPoint())
        self.viewport().update()
        e.acceptProposedAction()

    def dragLeaveEvent(self, _e: Any) -> None:  # noqa: N802 - Qt API
        self._drop = -1
        self.viewport().update()

    def target(self, pos: QPoint) -> int:
        """Position before which a slide dropped at *pos* goes."""
        for i in range(self.count()):
            if self.isRowHidden(i):
                continue
            r = self.visualItemRect(self.item(i))
            if (pos.y() < r.bottom() and pos.x() < r.center().x()) if self.grid else pos.y() < r.center().y():
                return i
        return self.count()

    def dropEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        md = e.mimeData()
        at, self._drop = self.target(e.position().toPoint()), -1
        if md.hasFormat(_DRAG):
            rows = [int(x) for x in bytes(md.data(_DRAG).data()).decode().split(",") if x]
            e.setDropAction(Qt.DropAction.CopyAction)   # the view must not remove its rows itself
            e.accept()
            QTimer.singleShot(0, lambda: self.tab.ctl.slides.move_to(rows, at))
        self.viewport().update()

    def paintEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().paintEvent(e)
        if self._drop >= 0 and self.count():
            p = QPainter(self.viewport())
            p.setPen(QPen(ACCENT, 3))
            last = self._drop >= self.count()
            r = self.visualItemRect(self.item(min(self._drop, self.count() - 1)))
            if self.grid:
                x = r.right() if last else r.left()
                p.drawLine(x, r.top() + 4, x, r.bottom() - 4)
            else:
                y = r.bottom() if last else r.top()
                p.drawLine(6, y, self.viewport().width() - 6, y)

    def viewportEvent(self, e: Any) -> bool:  # noqa: N802 - Qt API
        if e.type() == QEvent.Type.ToolTip:
            it = self.itemAt(e.pos())
            if it is not None and self.row(it) < len(self.tab.doc):
                it.setToolTip(self.tab.doc.slide_title(self.tab.doc.slides[self.row(it)]))
        return super().viewportEvent(e)


class SlidePanel(QWidget):
    """Left panel: a small title bar and the slides."""

    def __init__(self, tab: "SlidesTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("SlidePanel")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(0)
        top = QHBoxLayout()
        top.setContentsMargins(10, 4, 4, 4)
        top.setSpacing(1)
        lab = QLabel(tr("Slide"))
        lab.setObjectName("PanelTitle")
        top.addWidget(lab, 1)
        for ic, tip, fn in (("plus", tr("Thêm slide"), lambda: tab.ctl.slides.add()), ("close", tr("Đóng ngăn slide"), lambda: tab.ctl.view.navigation(False))):
            b = QToolButton()
            b.setAutoRaise(True)
            b.setIcon(icon(ic))
            b.setIconSize(QSize(14, 14))
            b.setToolTip(tip)
            b.clicked.connect(lambda _c=False, fn=fn: fn())
            top.addWidget(b)
        v.addLayout(top)
        self.list = SlideList(tab)
        v.addWidget(self.list, 1)
        self.setMinimumWidth(150)

    def lists(self) -> list[SlideList]:
        return [self.list] + ([self.tab.sorter] if self.tab.sorter is not None else [])

    def viewport(self) -> QWidget:
        return self.list.viewport()

    def reload(self) -> None:
        for x in self.lists():
            x.reload()

    def select(self, rows: list[int]) -> None:
        for x in self.lists():
            x.select(rows)

    def mark(self, slides: list[Any]) -> None:
        for x in self.lists():
            x.mark(slides)

    def mark_all(self) -> None:
        for x in self.lists():
            x.mark_all()

    def collapse_all(self, on: bool) -> None:
        for x in self.lists():
            x.collapse_all(on)
