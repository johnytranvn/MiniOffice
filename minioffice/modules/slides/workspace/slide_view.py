"""View of the slide being edited: selecting, moving, resizing, rotating, snapping, drawing and cropping with the mouse."""
from __future__ import annotations

import copy
import math
from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QCursor, QKeySequence, QPainter, QPainterPath, QPen, QPolygonF
from PySide6.QtWidgets import QGraphicsView

from minioffice.i18n import tr
from minioffice.modules.slides import objects
from minioffice.modules.slides.oox import child
from minioffice.modules.slides.render import Frame, shape_id
from minioffice.modules.slides.tables import owner_cell
from minioffice.modules.slides.workspace.preview import Preview
from minioffice.modules.slides.workspace.text_editor import TextEditor
from minioffice.ui.theme import current_theme

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.widget import SlidesTab

HANDLES = {"nw": (0, 0), "n": (0.5, 0), "ne": (1, 0), "e": (1, 0.5), "se": (1, 1), "s": (0.5, 1), "sw": (0, 1), "w": (0, 0.5)}
ACCENT = QColor("#D9572B")
SNAP = 6           # screen pixels
_CURSORS = (Qt.CursorShape.SizeHorCursor, Qt.CursorShape.SizeFDiagCursor, Qt.CursorShape.SizeVerCursor, Qt.CursorShape.SizeBDiagCursor)


class SlideView(QGraphicsView):
    def __init__(self, tab: "SlidesTab") -> None:
        super().__init__(tab.scene)
        self.tab = tab
        self.setObjectName("SlideView")
        self.setFrameShape(QGraphicsView.Shape.NoFrame)
        self.setViewportUpdateMode(QGraphicsView.ViewportUpdateMode.FullViewportUpdate)
        self.setTransformationAnchor(QGraphicsView.ViewportAnchor.AnchorUnderMouse)
        self.setResizeAnchor(QGraphicsView.ViewportAnchor.AnchorViewCenter)
        self.setOptimizationFlag(QGraphicsView.OptimizationFlag.DontAdjustForAntialiasing)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setMouseTracking(True)
        self.viewport().setMouseTracking(True)
        self.setAcceptDrops(True)
        self.setMinimumSize(200, 150)
        self.fit = True
        self.editor: TextEditor | None = None
        self.tool: tuple[str, Any] | None = None      # ("shape", key), ("pen", ...), ("eraser",), ("ink_select",), ("table", rows, cols), ("pick", callback)
        self.crop: Any | None = None                  # {"item", "full", "box"} while cropping
        self._mode = ""
        self._start = QPointF()
        self._start_view = QPointF()
        self._frames: dict[str, Frame] = {}
        self._copying = False
        self._rubber: QRectF | None = None
        self._stroke: QPainterPath | None = None
        self._lines: list[tuple[str, float]] = []
        self._hint = ""
        self._box = QRectF()
        self._guide = -1
        self._space = False
        self.apply_theme()

    # ------------------------------------------------------------ look
    def apply_theme(self) -> None:
        self.setBackgroundBrush(QColor("#23262B" if current_theme() == "dark" else "#E3E6EB"))

    def zoom(self) -> float:
        return self.transform().m11()

    def set_zoom(self, z: float, fit: bool = False) -> None:
        self.fit = fit
        self.resetTransform()
        self.scale(z, z)
        self.tab.scene.paper.update()
        if fit:
            self.centerOn(self.tab.scene.paper.rect().center())
        self.tab.zoom_changed(z)

    def fit_zoom(self) -> float:
        r = self.tab.scene.paper.rect()
        return max(0.05, min((self.viewport().width() - 40) / r.width(), (self.viewport().height() - 34) / r.height()))

    def fit_slide(self) -> None:
        self.set_zoom(self.fit_zoom(), fit=True)

    def resizeEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().resizeEvent(e)
        if self.fit:
            self.fit_slide()
        self.tab.rulers_moved()

    def scrollContentsBy(self, dx: int, dy: int) -> None:  # noqa: N802 - Qt API
        super().scrollContentsBy(dx, dy)
        self.tab.rulers_moved()

    def wheelEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        if e.modifiers() & Qt.KeyboardModifier.ControlModifier:
            self.tab.ctl.view.zoom_step(1 if e.angleDelta().y() > 0 else -1)
            return
        if self.fit or self.verticalScrollBar().maximum() <= 0:
            self.tab.wheel_slides(e.angleDelta().y())
            return
        super().wheelEvent(e)

    # ---------------------------------------------------- text editing
    def edit_text(self, item: Any, pos: QPointF | None = None, cell: tuple[int, int] | None = None, select_all: bool = False) -> bool:
        self.finish_text()
        if not self.tab.may_change():
            return False
        el, frame = objects.core(item.el), item.frame
        table = None
        if item.kind == "group":
            hit = next((c for c in reversed(list(objects.children(el, frame, self.tab.renderer, self.tab.scene.own)))
                        if child(objects.core(c[0]), "txBody") is not None and (pos is None or c[1].transform().inverted()[0].map(pos) in _Box(c[1]))), None)
            if hit is None:
                return False
            el, frame = objects.core(hit[0]), hit[1]
        elif item.kind == "table":
            table = item.table()
            if cell is None:
                cell = table.cell_at(item.mapFromScene(pos)) if pos is not None else (0, 0)
            if cell is None:
                return False
            cell = owner_cell(table.tbl, *cell)
        elif item.kind not in ("text", "shape"):
            return False
        if self.tab.ctl.protect.blocked(item.el, text=True):
            return False
        ed = self.editor = TextEditor(self.tab, el, frame, cell, table)
        self.tab.scene.addItem(ed)
        item.hide_text = f"{shape_id(el)}:{cell[0]}:{cell[1]}" if cell is not None else shape_id(el)
        item.update()
        ed.host = item
        self.setFocus()
        ed.setFocus()
        if select_all:
            c = ed.textCursor()
            c.select(c.SelectionType.Document)
            ed.setTextCursor(c)
        elif pos is not None:
            c = ed.textCursor()
            c.setPosition(ed.td.doc.documentLayout().hitTest(ed.mapFromScene(pos), Qt.HitTestAccuracy.FuzzyHit))
            ed.setTextCursor(c)
        else:
            c = ed.textCursor()
            c.movePosition(c.MoveOperation.End)
            ed.setTextCursor(c)
        self.viewport().update()
        self.tab.format_changed()
        return True

    def finish_text(self) -> None:
        ed = self.editor
        if ed is None:
            return
        self.editor = None
        self.tab.scene.removeItem(ed)
        ed.host.hide_text = None
        ed.host.update()
        if ed.modified():
            with self.tab.change(tr("Nhập văn bản")):
                ed.write()
                self._grow(ed)
        self.viewport().update()

    def _grow(self, ed: TextEditor) -> None:
        """A text box that fits its text changes height with it."""
        if ed.cell is None and ed.td.chain.autofit() == "spAutoFit" and not ed.turn and ed.host.kind != "group":
            ins = ed.frame.h * 4 - ed.area.height()
            h = (ed.td.text_height() + ins) / 4
            f = copy.copy(ed.frame)
            anchor = ed.td.chain.body_attr("anchor", "t")
            f.y += {"ctr": (f.h - h) / 2, "b": f.h - h}.get(anchor, 0.0)
            f.h = h
            objects.set_frame(ed.el, f)

    def next_cell(self, step: int) -> None:
        ed = self.editor
        if ed is None or ed.cell is None:
            return
        item, (i, j), sid = ed.host, ed.cell, ed.host.sid
        lay = item.table()
        order = sorted(lay.docs)
        k = order.index((i, j)) + step
        self.finish_text()
        if k >= len(order):
            self.tab.ctl.table.insert_row_at(len(lay.rows))
            item = self.tab.scene.item_of(sid)
            self.edit_text(item, cell=(len(lay.rows), 0))
            return
        item = self.tab.scene.item_of(sid)
        if k >= 0:
            self.edit_text(item, cell=order[k], select_all=True)

    # ---------------------------------------------------------- frames
    def items_selected(self) -> list[Any]:
        ids = self.tab.sel.ids
        return [i for i in self.tab.scene.shapes if i.sid in ids]

    def _handle_points(self) -> dict[str, QPointF]:
        """Handles in viewport coordinates."""
        sel = self.items_selected()
        if not sel or self.crop is not None:
            return {}
        if len(sel) == 1:
            f = sel[0].frame
            t = f.transform()
            pts = {k: t.map(QPointF(f.w * a, f.h * b)) for k, (a, b) in HANDLES.items()}
            top = t.map(QPointF(f.w / 2, 0))
            up = t.map(QPointF(f.w / 2, -1)) - top
        else:
            r = objects.bounds([i.frame for i in sel])
            pts = {k: QPointF(r.x() + r.width() * a, r.y() + r.height() * b) for k, (a, b) in HANDLES.items()}
            top, up = QPointF(r.center().x(), r.top()), QPointF(0, -1)
        if len(sel) == 1 and sel[0].kind == "line":
            pts = {k: v for k, v in pts.items() if k in (("nw", "se") if sel[0].frame.flip_h == sel[0].frame.flip_v else ("ne", "sw"))}
        out = {k: self._to_view(v) for k, v in pts.items()}
        if not all(i.kind in ("table", "chart", "smartart", "object") for i in sel):
            out["rotate"] = self._to_view(top) + up * 24
        return out

    def _to_view(self, p: QPointF) -> QPointF:
        return self.viewportTransform().map(p)

    def _handle_at(self, pos: QPointF) -> str:
        if self.editor is not None and self.editor.cell is not None:
            return ""
        pts = self._handle_points()
        best = min(pts, key=lambda k: (pts[k] - pos).manhattanLength(), default="")
        return best if best and (pts[best] - pos).manhattanLength() <= 9 else ""

    # ----------------------------------------------------------- mouse
    def mousePressEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        pos, at = e.position(), self.mapToScene(e.position().toPoint())
        self._start, self._start_view = at, pos
        if e.button() == Qt.MouseButton.MiddleButton or (self._space and e.button() == Qt.MouseButton.LeftButton):
            self._mode = "pan"
            self.viewport().setCursor(Qt.CursorShape.ClosedHandCursor)
            return
        if self.crop is not None and e.button() == Qt.MouseButton.LeftButton:
            self._crop_press(pos)
            return
        if self.editor is not None:
            if self.editor.contains(self.editor.mapFromScene(at)) or self._in_edited_shape(at):
                if e.button() == Qt.MouseButton.LeftButton and not self._handle_at(pos):
                    super().mousePressEvent(e)
                    self._mode = "text"
                    return
                if e.button() == Qt.MouseButton.RightButton:
                    super().mousePressEvent(e)
                    return
            self.finish_text()
        if e.button() == Qt.MouseButton.RightButton:
            self._pick_for_menu(at)
            return
        if e.button() != Qt.MouseButton.LeftButton or self.tab.current_slide() is None:
            return
        self.setFocus()
        if self.tool is not None:
            self._tool_press(at)
            return
        h = self._handle_at(pos) if self.tab.may_edit() else ""
        if h:
            self._begin(h)
            return
        g = self._guide_at(pos)
        item = self.tab.scene.at(at, 5 / self.zoom())
        if item is None and g >= 0:
            self._mode, self._guide = "guide", g
            return
        mods = e.modifiers()
        multi = bool(mods & (Qt.KeyboardModifier.ShiftModifier | Qt.KeyboardModifier.ControlModifier))
        if item is None:
            badge = self.tab.ctl.review.marker_at(at, 14 / self.zoom())
            if badge is not None:
                self.tab.ctl.review.open(badge)
                return
            if not multi:
                self.tab.sel.clear()
            self._mode, self._rubber = "rubber", QRectF(at, at)
            return
        if item.kind == "table" and item.sid in self.tab.sel.ids and not multi:
            cell = item.table().cell_at(item.mapFromScene(at))
            edge = item.table().cell_rect(0, 0)
            inside = QRectF(0, 0, item.frame.w, item.table().ys[-1]).adjusted(4, 4, -4, -4).contains(item.mapFromScene(at))
            if cell is not None and inside and edge is not None:
                self._mode, self._cell, self._cell_item = "cells", cell, item
                return
        if multi:
            self.tab.sel.toggle(item.sid)
            if item.sid not in self.tab.sel.ids:
                return
        elif item.sid not in self.tab.sel.ids:
            self.tab.sel.set([item.sid])
        self._copying = bool(mods & Qt.KeyboardModifier.ControlModifier)
        if self.tab.may_edit():
            self._begin("move")

    def _in_edited_shape(self, at: QPointF) -> bool:
        ed = self.editor
        q = ed.frame.transform().inverted()[0].map(at)
        if ed.cell is not None:
            return ed.table.cell_rect(*ed.cell).contains(q)
        m = 8 / self.zoom()
        return QRectF(m, m, ed.frame.w - 2 * m, ed.frame.h - 2 * m).contains(q)

    def _pick_for_menu(self, at: QPointF) -> None:
        item = self.tab.scene.at(at, 5 / self.zoom())
        if item is None:
            self.tab.sel.clear()
        elif item.sid not in self.tab.sel.ids:
            self.tab.sel.set([item.sid])
        if item is not None and item.kind == "table":
            cell = item.table().cell_at(item.mapFromScene(at))
            if cell is not None and not self.tab.sel.has_cell(*cell):
                self.tab.sel.set_cells((*cell, *cell))

    def _begin(self, mode: str) -> None:
        sel = [i for i in self.items_selected() if not self.tab.ctl.protect.blocked(i.el, quiet=True)]
        if not sel:
            self._mode = "locked"
            return
        self._mode = mode if mode in ("move", "rotate") else "resize:" + mode
        self._moved = False
        self._frames = {i.sid: copy.copy(i.frame) for i in sel}
        self._box = objects.bounds(list(self._frames.values()))

    def mouseMoveEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        pos, at = e.position(), self.mapToScene(e.position().toPoint())
        self.tab.mouse_at(at)
        m = self._mode
        if m == "pan":
            d = pos - self._start_view
            self._start_view = pos
            self.fit = False
            self.horizontalScrollBar().setValue(int(self.horizontalScrollBar().value() - d.x()))
            self.verticalScrollBar().setValue(int(self.verticalScrollBar().value() - d.y()))
            return
        if m == "text":
            super().mouseMoveEvent(e)
            return
        if m.startswith("crop"):
            self._crop_move(at)
            return
        if not m:
            self._hover(pos, at)
            super().mouseMoveEvent(e)
            return
        if m == "rubber":
            self._rubber = QRectF(self._start, at).normalized()
        elif m == "guide":
            kind, _v = self.tab.guides[self._guide]
            v = at.x() if kind == "v" else at.y()
            self.tab.guides[self._guide] = (kind, v)
            self._hint = self.tab.length(v)
        elif m == "cells":
            cell = self._cell_item.table().cell_at(self._cell_item.mapFromScene(at))
            if cell is not None and cell != self._cell:
                self.tab.sel.set_cells(_area(self._cell_item.table().tbl, self._cell, cell))
        elif m == "draw":
            self._rubber = self._draw_rect(at, e.modifiers())
        elif m == "ink" and self._stroke is not None:
            if (at - self._last).manhattanLength() * self.zoom() > 2:
                mid = (at + self._last) / 2
                self._stroke.quadTo(self._last, mid)
                self._last = at
        elif m == "erase":
            self.tab.ctl.draw.erase_at(at, 6 / self.zoom())
        elif m in ("move", "rotate") or m.startswith("resize"):
            if not self._moved and (pos - self._start_view).manhattanLength() < 4:
                return
            self._moved = True
            self._transform(at, e.modifiers())
        self.viewport().update()

    def _transform(self, at: QPointF, mods: Any) -> None:
        d = at - self._start
        shift, alt = bool(mods & Qt.KeyboardModifier.ShiftModifier), bool(mods & Qt.KeyboardModifier.AltModifier)
        new: dict[str, Frame] = {}
        self._lines = []
        if self._mode == "move":
            if shift:
                d = QPointF(d.x(), 0) if abs(d.x()) > abs(d.y()) else QPointF(0, d.y())
            box = self._box.translated(d)
            if not alt:
                sx, sy = self.snap(box)
                d += QPointF(0 if shift and not d.x() else sx, 0 if shift and not d.y() else sy)
            for sid, f in self._frames.items():
                g = copy.copy(f)
                g.x, g.y = f.x + d.x(), f.y + d.y()
                new[sid] = g
            self._hint = f"{self.tab.length(self._box.x() + d.x())} ; {self.tab.length(self._box.y() + d.y())}"
        elif self._mode == "rotate":
            c = self._box.center() if len(self._frames) > 1 else next(iter(self._frames.values())).rect().center()
            deg = math.degrees(math.atan2(at.y() - c.y(), at.x() - c.x()) - math.atan2(self._start.y() - c.y(), self._start.x() - c.x()))
            base = next(iter(self._frames.values())).rot if len(self._frames) == 1 else 0.0
            total = (base + deg) % 360
            if shift:
                total = round(total / 15) * 15
            else:
                near = round(total / 45) * 45
                total = near if abs(total - near) < 2.5 else total
            deg = total - base
            new = {sid: objects.rotate_about(f, c, deg) for sid, f in self._frames.items()}
            self._hint = f"{total % 360:.0f}°"
        else:
            new = self._resized(d, self._mode[7:], shift, alt, bool(mods & Qt.KeyboardModifier.ControlModifier))
        for sid, f in new.items():
            it = self.tab.scene.item_of(sid)
            if it is not None:
                it._layout = None
                it.set_frame(f)

    def _resized(self, d: QPointF, h: str, shift: bool, free: bool, center: bool) -> dict[str, Frame]:
        if len(self._frames) == 1:
            sid, f = next(iter(self._frames.items()))
            item = self.tab.scene.item_of(sid)
            a = math.radians(-f.rot)
            d = QPointF(d.x() * math.cos(a) - d.y() * math.sin(a), d.x() * math.sin(a) + d.y() * math.cos(a))
            ratio = (shift or objects.keeps_ratio(item.el)) and len(h) == 2 and item.kind != "line"
            r = self._pull(QRectF(f.x, f.y, f.w, f.h), d, h, ratio, center)
            if not free and not f.rot and not ratio:
                r = self._snap_edges(r, h)
            flip_h, flip_v = r.width() < 0, r.height() < 0
            r2 = r.normalized()
            # the opposite side stays in place, also when the shape is turned
            c0, c1 = QRectF(f.x, f.y, f.w, f.h).center(), r2.center()
            a = math.radians(f.rot)
            v = c1 - c0
            c = c0 + QPointF(v.x() * math.cos(a) - v.y() * math.sin(a), v.x() * math.sin(a) + v.y() * math.cos(a))
            low = 0.0 if item.kind == "line" else 4.0
            w, hh = max(low, r2.width()), max(low, r2.height())
            can = item.kind not in ("table", "chart", "smartart", "object")
            self._hint = f"{self.tab.length(w)} × {self.tab.length(hh)}"
            return {sid: Frame(c.x() - w / 2, c.y() - hh / 2, w, hh, f.rot, f.flip_h != (flip_h and can), f.flip_v != (flip_v and can))}
        b = self._box
        r = self._pull(b, d, h, shift or len(h) == 2, center)
        r = QRectF(r.x(), r.y(), max(8.0, r.width()), max(8.0, r.height()))
        if not free and len(h) == 1:
            r = self._snap_edges(r, h)
        kx, ky = r.width() / max(1e-6, b.width()), r.height() / max(1e-6, b.height())
        self._hint = f"{self.tab.length(r.width())} × {self.tab.length(r.height())}"
        out = {}
        for sid, f in self._frames.items():
            cx, cy = r.x() + (f.x + f.w / 2 - b.x()) * kx, r.y() + (f.y + f.h / 2 - b.y()) * ky
            w, hh = (f.w * ky, f.h * kx) if 45 <= f.rot % 180 < 135 else (f.w * kx, f.h * ky)
            out[sid] = Frame(cx - w / 2, cy - hh / 2, w, hh, f.rot, f.flip_h, f.flip_v)
        return out

    @staticmethod
    def _pull(r: QRectF, d: QPointF, h: str, ratio: bool, center: bool) -> QRectF:
        left, top, right, bottom = r.left(), r.top(), r.right(), r.bottom()
        dx = -d.x() if "w" in h else (d.x() if "e" in h else 0.0)
        dy = -d.y() if "n" in h else (d.y() if "s" in h else 0.0)
        if ratio and r.width() > 0 and r.height() > 0:
            k = max((r.width() + dx) / r.width(), (r.height() + dy) / r.height()) if len(h) == 2 else ((r.width() + dx) / r.width() if dx else (r.height() + dy) / r.height())
            k = max(k, 0.02)
            dx, dy = r.width() * (k - 1), r.height() * (k - 1)
        if "w" in h or center:
            left -= dx
        if "e" in h or center or (ratio and len(h) == 1 and h in "ns"):
            right += dx
        if "n" in h or center:
            top -= dy
        if "s" in h or center or (ratio and len(h) == 1 and h in "ew"):
            bottom += dy
        return QRectF(QPointF(left, top), QPointF(right, bottom))

    # -------------------------------------------------------- snapping
    def _targets(self) -> tuple[list[float], list[float]]:
        paper = self.tab.scene.paper.rect()
        xs, ys = [], []
        if self.tab.opts["smart"]:
            xs, ys = [0.0, paper.width() / 2, paper.width()], [0.0, paper.height() / 2, paper.height()]
            for i in self.tab.scene.shapes:
                if i.sid not in self._frames:
                    b = i.frame.bounds()
                    xs += [b.left(), b.center().x(), b.right()]
                    ys += [b.top(), b.center().y(), b.bottom()]
        if self.tab.opts["guides"]:
            xs += [v for k, v in self.tab.guides if k == "v"]
            ys += [v for k, v in self.tab.guides if k == "h"]
        return xs, ys

    def snap(self, box: QRectF) -> tuple[float, float]:
        """Shift that brings the box to a nearby line; remembers the lines to draw."""
        tol, (xs, ys) = SNAP / self.zoom(), self._targets()
        out = []
        for edges, lines, kind in (((box.left(), box.center().x(), box.right()), xs, "v"), ((box.top(), box.center().y(), box.bottom()), ys, "h")):
            best = min(((t - v, t) for t in lines for v in edges), key=lambda x: abs(x[0]), default=None)
            if best is not None and abs(best[0]) <= tol:
                out.append(best[0])
                self._lines.append((kind, best[1]))
            elif self.tab.opts["snap_grid"]:
                g = self.tab.grid
                out.append(round(edges[0] / g) * g - edges[0])
            else:
                out.append(0.0)
        return out[0], out[1]

    def _snap_edges(self, r: QRectF, h: str) -> QRectF:
        tol, (xs, ys) = SNAP / self.zoom(), self._targets()

        def near(v: float, lines: list[float], kind: str) -> float:
            t = min(lines, key=lambda x: abs(x - v), default=None)
            if t is not None and abs(t - v) <= tol:
                self._lines.append((kind, t))
                return t
            return round(v / self.tab.grid) * self.tab.grid if self.tab.opts["snap_grid"] else v

        left, top, right, bottom = r.left(), r.top(), r.right(), r.bottom()
        if "w" in h:
            left = near(left, xs, "v")
        if "e" in h:
            right = near(right, xs, "v")
        if "n" in h:
            top = near(top, ys, "h")
        if "s" in h:
            bottom = near(bottom, ys, "h")
        return QRectF(QPointF(left, top), QPointF(right, bottom))

    def mouseReleaseEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        m, self._mode = self._mode, ""
        self._lines, self._hint = [], ""
        at = self.mapToScene(e.position().toPoint())
        if m == "pan":
            self.viewport().unsetCursor()
        elif m == "text":
            super().mouseReleaseEvent(e)
        elif m == "rubber":
            r, self._rubber = self._rubber, None
            if r is not None and (r.width() * self.zoom() > 3 or r.height() * self.zoom() > 3):
                got = [i.sid for i in self.tab.scene.shapes if r.contains(i.frame.bounds().adjusted(1, 1, -1, -1)) and not objects.is_hidden(i.el)]
                if got:
                    self.tab.sel.set(list(dict.fromkeys([*self.tab.sel.ids, *got])))
        elif m == "guide":
            kind, v = self.tab.guides[self._guide]
            r = self.tab.scene.paper.rect()
            if not (-2 <= v <= (r.width() if kind == "v" else r.height()) + 2):
                self.tab.guides.pop(self._guide)
        elif m == "cells" and (e.position() - self._start_view).manhattanLength() < 4:
            self.tab.sel.set_cells((*self._cell, *self._cell))
            self.edit_text(self._cell_item, at, self._cell)
        elif m == "draw":
            r, self._rubber = self._rubber, None
            self.tab.ctl.insert.finish_tool(self.tool, r if r is not None else QRectF(at, at), self._start, at)
        elif m == "ink" and self._stroke is not None:
            self._stroke.lineTo(at)
            stroke, self._stroke = self._stroke, None
            if self.tool is not None and self.tool[0] == "path":
                done = self.tool[1]
                self.set_tool(None)
                done([QPointF(stroke.elementAt(i).x, stroke.elementAt(i).y) for i in range(stroke.elementCount())])
            else:
                self.tab.ctl.draw.add_stroke(stroke)
        elif m == "erase":
            self.tab.ctl.draw.erase_done()
        elif m.startswith("crop"):
            pass
        elif (m in ("move", "rotate") or m.startswith("resize")) and self._moved:
            self._drop_frames(m)
        elif m == "move" and not (e.modifiers() & (Qt.KeyboardModifier.ShiftModifier | Qt.KeyboardModifier.ControlModifier)):
            item = self.tab.scene.at(at, 5 / self.zoom())
            if item is not None and self.tab.sel.ids != [item.sid]:
                self.tab.sel.set([item.sid])
        elif not m:
            super().mouseReleaseEvent(e)
        self.viewport().update()

    def _drop_frames(self, m: str) -> None:
        frames = {i.sid: copy.copy(i.frame) for i in self.items_selected() if i.sid in self._frames}
        old, self._frames = self._frames, {}
        text = tr("Di chuyển") if m == "move" else (tr("Xoay") if m == "rotate" else tr("Đổi kích thước"))
        if self._copying and m == "move":
            for sid, f in old.items():
                self.tab.scene.item_of(sid).set_frame(f)
            sid = next(iter(old))
            self._copying = False
            self.tab.ctl.edit.duplicate_by(frames[sid].x - old[sid].x, frames[sid].y - old[sid].y)
            return
        self._copying = False
        self.tab.ctl.arrange.set_frames(frames, text)

    def mouseDoubleClickEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        at = self.mapToScene(e.position().toPoint())
        if self.editor is not None and self._in_edited_shape(at):
            super().mouseDoubleClickEvent(e)
            self._mode = "text"
            return
        if self.crop is not None:
            self.tab.ctl.picture.finish_crop()
            return
        if e.button() != Qt.MouseButton.LeftButton or self.tool is not None:
            return
        item = self.tab.scene.at(at, 5 / self.zoom())
        self._mode = ""
        if item is not None:
            self.tab.open_object(item, at)

    def _hover(self, pos: QPointF, at: QPointF) -> None:
        vp = self.viewport()
        if self._space:
            vp.setCursor(Qt.CursorShape.OpenHandCursor)
            return
        if self.tool is not None:
            vp.setCursor(Qt.CursorShape.CrossCursor)
            return
        h = self._handle_at(pos) if self.tab.may_edit() else ""
        if h == "rotate":
            vp.setCursor(Qt.CursorShape.PointingHandCursor)
        elif h:
            deg = {"e": 0, "w": 0, "se": 45, "nw": 45, "n": 90, "s": 90, "ne": 135, "sw": 135}[h]
            sel = self.items_selected()
            deg += sel[0].frame.rot if len(sel) == 1 else 0
            vp.setCursor(_CURSORS[round(deg % 180 / 45) % 4])
        elif self._guide_at(pos) >= 0:
            vp.setCursor(Qt.CursorShape.SplitHCursor if self.tab.guides[self._guide_at(pos)][0] == "v" else Qt.CursorShape.SplitVCursor)
        elif self.editor is not None and self._in_edited_shape(at):
            vp.setCursor(Qt.CursorShape.IBeamCursor)
        else:
            item = self.tab.scene.at(at, 5 / self.zoom())
            vp.setCursor(QCursor(Qt.CursorShape.SizeAllCursor) if item is not None and self.tab.may_edit() else QCursor(Qt.CursorShape.ArrowCursor))

    def leaveEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        self.tab.mouse_at(None)
        super().leaveEvent(e)

    # ----------------------------------------------------------- tools
    def set_tool(self, tool: tuple | None) -> None:
        self.finish_text()
        self.tool = tool
        self.viewport().setCursor(Qt.CursorShape.CrossCursor if tool else Qt.CursorShape.ArrowCursor)
        self.tab.tool_changed()

    def _tool_press(self, at: QPointF) -> None:
        kind = self.tool[0]
        if kind == "pick":
            fn = self.tool[1]
            item = self.tab.scene.at(at, 5 / self.zoom())
            fn(item.sid if item is not None else None)
            return
        if not self.tab.may_change():
            return
        if kind in ("pen", "path"):
            self._mode = "ink"
            self._stroke, self._last = QPainterPath(at), at
        elif kind == "eraser":
            self._mode = "erase"
            self.tab.ctl.draw.erase_at(at, 6 / self.zoom())
        else:
            self._mode, self._rubber = "draw", QRectF(at, at)
        self.viewport().update()

    def _draw_rect(self, at: QPointF, mods: Any) -> QRectF:
        r = QRectF(self._start, at)
        if mods & Qt.KeyboardModifier.ShiftModifier:
            s = max(abs(r.width()), abs(r.height()))
            r = QRectF(self._start, self._start + QPointF(math.copysign(s, r.width()), math.copysign(s, r.height())))
        return r.normalized()

    # --------------------------------------------------------- previews
    def play_transition(self, t: Any) -> None:
        self.finish_text()
        Preview(self).transition(t)

    def play_effects(self, ids: list[str] | None = None) -> None:
        self.finish_text()
        Preview(self).effects(ids)

    # ------------------------------------------------------------ crop
    def start_crop(self, item: Any) -> None:
        fill = child(objects.core(item.el), "blipFill")
        src = child(fill, "srcRect")
        a, b, c, d = ((float(src.get(k, "0").rstrip("%")) / 100000 if src is not None else 0.0) for k in "ltrb")
        f = item.frame
        fw, fh = f.w / max(0.01, 1 - a - c), f.h / max(0.01, 1 - b - d)
        self.crop = {"item": item, "full": QRectF(-a * fw, -b * fh, fw, fh), "box": QRectF(0, 0, f.w, f.h)}
        item.setOpacity(0.001)
        self.viewport().update()

    def _crop_points(self) -> dict[str, QPointF]:
        t, r = self.crop["item"].frame.transform(), self.crop["box"]
        return {k: self._to_view(t.map(QPointF(r.x() + r.width() * a, r.y() + r.height() * b))) for k, (a, b) in HANDLES.items()}

    def _crop_press(self, pos: QPointF) -> None:
        pts = self._crop_points()
        best = min(pts, key=lambda k: (pts[k] - pos).manhattanLength())
        self._crop0 = QRectF(self.crop["box"])
        inv = self.crop["item"].frame.transform().inverted()[0]
        if (pts[best] - pos).manhattanLength() <= 14:
            self._mode = "crop:" + best
        elif self.crop["full"].contains(inv.map(self._start)):
            self._mode = "crop:move"
        else:
            self.tab.ctl.picture.finish_crop()

    def _crop_move(self, at: QPointF) -> None:
        inv = self.crop["item"].frame.transform().inverted()[0]
        d = inv.map(at) - inv.map(self._start)
        full, h = self.crop["full"], self._mode[5:]
        if h == "move":
            r = self._crop0.translated(d)
            r.moveLeft(max(full.left(), min(full.right() - r.width(), r.left())))
            r.moveTop(max(full.top(), min(full.bottom() - r.height(), r.top())))
        else:
            r = QRectF(self._crop0)
            if "w" in h:
                r.setLeft(max(full.left(), min(r.right() - 8, r.left() + d.x())))
            if "e" in h:
                r.setRight(min(full.right(), max(r.left() + 8, r.right() + d.x())))
            if "n" in h:
                r.setTop(max(full.top(), min(r.bottom() - 8, r.top() + d.y())))
            if "s" in h:
                r.setBottom(min(full.bottom(), max(r.top() + 8, r.bottom() + d.y())))
        self.crop["box"] = r
        self.viewport().update()

    def end_crop(self) -> dict | None:
        c, self.crop = self.crop, None
        if c is not None:
            c["item"].setOpacity(1.0)
            self.viewport().update()
        return c

    # -------------------------------------------------------- keyboard
    def keyPressEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        k, mods = e.key(), e.modifiers()
        if self.editor is not None:
            super().keyPressEvent(e)
            return
        if self.crop is not None and k in (Qt.Key.Key_Return, Qt.Key.Key_Enter, Qt.Key.Key_Escape):
            self.tab.ctl.picture.finish_crop(k != Qt.Key.Key_Escape)
            return
        if k == Qt.Key.Key_Escape:
            if self.tool is not None:
                self.set_tool(None)
            elif self.tab.sel.cells is not None:
                self.tab.sel.set_cells(None)
            else:
                self.tab.sel.clear()
            return
        if k == Qt.Key.Key_Space and not e.isAutoRepeat() and not self.tab.sel.ids:
            self._space = True
            self.viewport().setCursor(Qt.CursorShape.OpenHandCursor)
            return
        if k in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace):
            self.tab.ctl.edit.delete()
            return
        if k in (Qt.Key.Key_PageUp, Qt.Key.Key_PageDown, Qt.Key.Key_Home, Qt.Key.Key_End):
            n = len(self.tab.doc)
            i = self.tab.current_index()
            self.tab.go_to({Qt.Key.Key_PageUp: i - 1, Qt.Key.Key_PageDown: i + 1, Qt.Key.Key_Home: 0, Qt.Key.Key_End: n - 1}[k])
            return
        arrows = {Qt.Key.Key_Left: (-1, 0), Qt.Key.Key_Right: (1, 0), Qt.Key.Key_Up: (0, -1), Qt.Key.Key_Down: (0, 1)}
        if k in arrows:
            if self.tab.sel.ids:
                dx, dy = arrows[k]
                step = 1.0 if mods & Qt.KeyboardModifier.ControlModifier else self.tab.grid if self.tab.opts["snap_grid"] else 8.0
                if mods & Qt.KeyboardModifier.ShiftModifier:
                    self.tab.ctl.arrange.resize_by(dx * step, dy * step)
                else:
                    self.tab.ctl.arrange.nudge(dx * step, dy * step)
            else:
                self.tab.go_to(self.tab.current_index() + (1 if k in (Qt.Key.Key_Right, Qt.Key.Key_Down) else -1))
            return
        if k == Qt.Key.Key_Tab or k == Qt.Key.Key_Backtab:
            self.select_next(-1 if k == Qt.Key.Key_Backtab else 1)
            return
        sel = self.items_selected()
        if len(sel) == 1 and k in (Qt.Key.Key_Return, Qt.Key.Key_Enter, Qt.Key.Key_F2):
            self.edit_text(sel[0], select_all=True, cell=self.tab.sel.cells[:2] if self.tab.sel.cells else None)
            return
        if len(sel) == 1 and e.text() and e.text().isprintable() and not mods & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier):
            if self.edit_text(sel[0], select_all=True, cell=self.tab.sel.cells[:2] if self.tab.sel.cells else None):
                self.editor.insert(e.text())
            return
        super().keyPressEvent(e)

    def event(self, e: Any) -> bool:
        if e.type() == e.Type.KeyPress and e.key() in (Qt.Key.Key_Tab, Qt.Key.Key_Backtab):
            self.keyPressEvent(e)
            return True
        if e.type() == e.Type.ShortcutOverride and self.editor is not None and (
                e.matches(QKeySequence.StandardKey.Paste) or e.matches(QKeySequence.StandardKey.Copy) or e.matches(QKeySequence.StandardKey.Cut)
                or e.matches(QKeySequence.StandardKey.SelectAll) or e.matches(QKeySequence.StandardKey.Undo) or e.matches(QKeySequence.StandardKey.Redo)):
            e.accept()  # these belong to the text while typing
            return True
        return super().event(e)

    def keyReleaseEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        if e.key() == Qt.Key.Key_Space and not e.isAutoRepeat() and self._space:
            self._space = False
            self.viewport().unsetCursor()
        super().keyReleaseEvent(e)

    def select_next(self, step: int) -> None:
        ids = [i.sid for i in self.tab.scene.shapes if not objects.is_hidden(i.el)]
        if ids:
            cur = ids.index(self.tab.sel.ids[-1]) if self.tab.sel.ids and self.tab.sel.ids[-1] in ids else (-1 if step > 0 else 0)
            self.tab.sel.set([ids[(cur + step) % len(ids)]])

    # ------------------------------------------------------- drop files
    def dragEnterEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        if e.mimeData().hasUrls() or e.mimeData().hasImage():
            e.acceptProposedAction()

    dragMoveEvent = dragEnterEvent  # noqa: N815 - Qt API

    def dropEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        self.tab.ctl.insert.drop(e.mimeData(), self.mapToScene(e.position().toPoint()))
        e.acceptProposedAction()

    def contextMenuEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        if self.editor is not None:
            self.tab.menus.text().exec(e.globalPos())
            return
        if e.reason() == e.Reason.Mouse:
            self._pick_for_menu(self.mapToScene(e.pos()))
        self.tab.menus.canvas().exec(e.globalPos())

    # -------------------------------------------------------- painting
    def _guide_at(self, pos: QPointF) -> int:
        if not self.tab.opts["guides"]:
            return -1
        for i, (k, v) in enumerate(self.tab.guides):
            p = self._to_view(QPointF(v, v))
            if abs((p.x() - pos.x()) if k == "v" else (p.y() - pos.y())) <= 3:
                return i
        return -1

    def drawForeground(self, p: QPainter, _rect: QRectF) -> None:  # noqa: N802 - Qt API
        p.save()
        vt = self.viewportTransform()
        p.resetTransform()
        dpr = self.viewport().devicePixelRatioF()
        if dpr != 1:
            p.scale(dpr, dpr)
        paper = vt.mapRect(self.tab.scene.paper.rect())
        o = self.tab.opts
        if o["grid"]:
            self._paint_grid(p, paper)
        if o["guides"]:
            p.setPen(QPen(QColor(217, 87, 43, 170), 1, Qt.PenStyle.DashLine))
            for k, v in self.tab.guides:
                q = vt.map(QPointF(v, v))
                if k == "v":
                    p.drawLine(QPointF(q.x(), 0), QPointF(q.x(), self.viewport().height()))
                else:
                    p.drawLine(QPointF(0, q.y()), QPointF(self.viewport().width(), q.y()))
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        self._paint_badges(p, vt)
        if self.crop is not None:
            self._paint_crop(p, vt)
        else:
            self._paint_selection(p, vt)
        p.setPen(QPen(QColor("#E5484D"), 1))
        for k, v in self._lines:
            q = vt.map(QPointF(v, v))
            if k == "v":
                p.drawLine(QPointF(q.x(), min(0.0, paper.top())), QPointF(q.x(), self.viewport().height()))
            else:
                p.drawLine(QPointF(0, q.y()), QPointF(self.viewport().width(), q.y()))
        if self._rubber is not None:
            r = vt.mapRect(self._rubber)
            p.setPen(QPen(ACCENT, 1))
            p.setBrush(QColor(217, 87, 43, 25))
            if self.tool is not None and self.tool[0] == "shape":
                self._paint_draft(p, r)
            else:
                p.drawRect(r)
        if self._stroke is not None:
            pen = self.tab.ctl.draw.pen()
            pen.setWidthF(pen.widthF() * self.zoom())
            p.strokePath(vt.map(self._stroke), pen)
        if self._hint and self._mode:
            self._paint_hint(p)
        p.restore()

    def _paint_draft(self, p: QPainter, r: QRectF) -> None:
        from minioffice.modules.slides import geometry
        from minioffice.modules.writer import shapes_lib

        key = self.tool[1]
        if key in geometry.LINES:
            at = self._to_view(self._start)
            q = QPointF(r.right() if abs(at.x() - r.left()) < 1 else r.left(), r.bottom() if abs(at.y() - r.top()) < 1 else r.top())
            p.drawLine(at, q)
            return
        if key == "textbox" or key not in shapes_lib.SHAPES:
            p.drawRect(r)
            return
        path = shapes_lib.geometry(key, r)[0]
        p.drawPath(path)

    def _paint_grid(self, p: QPainter, paper: QRectF) -> None:
        g = self.tab.grid * self.zoom()
        while g < 9:
            g *= 2
        p.setPen(QPen(QColor(120, 130, 150, 70), 1))
        x = paper.left() + g
        while x < paper.right():
            p.drawLine(QPointF(x, paper.top()), QPointF(x, paper.bottom()))
            x += g
        y = paper.top() + g
        while y < paper.bottom():
            p.drawLine(QPointF(paper.left(), y), QPointF(paper.right(), y))
            y += g

    def _paint_selection(self, p: QPainter, vt: Any) -> None:
        sel = self.items_selected()
        ed = self.editor
        for i in sel:
            f = i.frame
            h = max(f.h, i.table().ys[-1]) if i.kind == "table" else f.h
            poly = vt.map(f.transform().map(QPolygonF(QRectF(0, 0, f.w, h))))
            p.setPen(QPen(ACCENT, 1, Qt.PenStyle.DashLine if ed is not None and ed.host is i else Qt.PenStyle.SolidLine))
            p.setBrush(Qt.BrushStyle.NoBrush)
            if i.kind != "line":
                p.drawPolygon(poly)
        if len(sel) == 1 and sel[0].kind == "table" and self.tab.sel.cells is not None:
            lay = sel[0].table()
            i1, j1, i2, j2 = self.tab.sel.cells
            if i2 < len(lay.rows) and j2 < len(lay.cols):
                r = QRectF(QPointF(lay.xs[j1], lay.ys[i1]), QPointF(lay.xs[j2 + 1], lay.ys[i2 + 1]))
                p.setPen(QPen(ACCENT, 2))
                p.setBrush(QColor(217, 87, 43, 30))
                p.drawPolygon(vt.map(sel[0].frame.transform().map(QPolygonF(r))))
        if not sel or not self.tab.may_edit():
            return
        if len(sel) > 1:
            p.setPen(QPen(ACCENT, 1, Qt.PenStyle.DashLine))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRect(vt.mapRect(objects.bounds([i.frame for i in sel])))
        locked = all(objects.is_locked(i.el) for i in sel)
        pts = self._handle_points()
        if "rotate" in pts and "n" in pts and not locked:
            p.setPen(QPen(ACCENT, 1))
            p.drawLine(pts["n"], pts["rotate"])
            p.setBrush(QColor("white"))
            p.drawEllipse(pts["rotate"], 5, 5)
            p.drawArc(QRectF(pts["rotate"].x() - 2.5, pts["rotate"].y() - 2.5, 5, 5), 40 * 16, 270 * 16)
        p.setBrush(QColor("#9AA3AF") if locked else QColor("white"))
        p.setPen(QPen(ACCENT, 1.2))
        for k, q in pts.items():
            if k != "rotate":
                p.drawRect(QRectF(q.x() - 3.5, q.y() - 3.5, 7, 7))

    def _paint_crop(self, p: QPainter, vt: Any) -> None:
        c = self.crop
        item, f = c["item"], c["item"].frame
        el = objects.core(item.el)
        img = self.tab.renderer.image(child(el, "blipFill"), self.tab.scene.own.part, self.tab.scene.own.theme)
        p.save()
        p.setTransform(f.transform() * vt)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        if img is not None:
            p.save()
            if f.flip_h or f.flip_v:
                p.translate(f.w if f.flip_h else 0, f.h if f.flip_v else 0)
                p.scale(-1 if f.flip_h else 1, -1 if f.flip_v else 1)
            p.setOpacity(0.35)
            p.drawImage(c["full"], img)
            p.setOpacity(1)
            p.setClipRect(c["box"])
            p.drawImage(c["full"], img)
            p.restore()
        p.restore()
        p.setPen(QPen(QColor("#20242A"), 3))
        t = f.transform()
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawPolygon(vt.map(t.map(QPolygonF(c["box"]))))
        p.setBrush(QColor("white"))
        for q in self._crop_points().values():
            p.drawRect(QRectF(q.x() - 5, q.y() - 5, 10, 10))

    def _paint_badges(self, p: QPainter, vt: Any) -> None:
        """Comment markers and, on the animation tab, the order of the effects."""
        font = p.font()
        font.setPixelSize(11)
        font.setBold(True)
        p.setFont(font)
        if self.tab.opts["comments"]:
            for c in self.tab.ctl.review.comments():
                q = vt.map(c.pos)
                r = QRectF(q.x(), q.y(), 20, 16)
                p.setPen(QPen(QColor("#B77900"), 1))
                p.setBrush(QColor("#FFD166"))
                path = QPainterPath()
                path.addRoundedRect(r, 4, 4)
                p.drawPath(path)
                p.setPen(QColor("#5B3B00"))
                p.drawText(r, Qt.AlignmentFlag.AlignCenter, str(c.number))
        if self.tab.show_effects():
            seen: dict[str, int] = {}
            for num, sid in self.tab.ctl.anim.badges():
                it = self.tab.scene.item_of(sid)
                if it is None:
                    continue
                q = vt.map(it.frame.bounds().topLeft())
                n = seen[sid] = seen.get(sid, 0) + 1
                r = QRectF(q.x() - 22, q.y() + (n - 1) * 17, 20, 15)
                p.setPen(QPen(QColor("#8A6D1D"), 1))
                p.setBrush(QColor("#FFF3C4"))
                p.drawRoundedRect(r, 3, 3)
                p.setPen(QColor("#5B4300"))
                p.drawText(r, Qt.AlignmentFlag.AlignCenter, num)

    def _paint_hint(self, p: QPainter) -> None:
        font = p.font()
        font.setPixelSize(12)
        font.setBold(False)
        p.setFont(font)
        q = self.viewport().mapFromGlobal(QCursor.pos())
        w = p.fontMetrics().horizontalAdvance(self._hint) + 14
        r = QRectF(min(q.x() + 14, self.viewport().width() - w - 4), min(q.y() + 16, self.viewport().height() - 26), w, 22)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(30, 34, 40, 215))
        p.drawRoundedRect(r, 4, 4)
        p.setPen(QColor("white"))
        p.drawText(r, Qt.AlignmentFlag.AlignCenter, self._hint)


class _Box:
    """``point in _Box(frame)`` for a point in the frame's own coordinates."""

    def __init__(self, f: Frame) -> None:
        self.r = QRectF(0, 0, f.w, f.h)

    def __contains__(self, p: QPointF) -> bool:
        return self.r.contains(p)


def _area(tbl: Any, a: tuple[int, int], b: tuple[int, int]) -> tuple[int, int, int, int]:
    """Cells between two cells, grown so that merged cells are never cut."""
    from minioffice.modules.slides.tables import cells_of, rows_of

    i1, i2, j1, j2 = min(a[0], b[0]), max(a[0], b[0]), min(a[1], b[1]), max(a[1], b[1])
    rows = rows_of(tbl)
    while True:
        old = (i1, j1, i2, j2)
        for i in range(old[0], old[2] + 1):
            for j in range(old[1], old[3] + 1):
                oi, oj = owner_cell(tbl, i, j)
                tc = cells_of(rows[oi])[oj]
                i1, j1 = min(i1, oi), min(j1, oj)
                i2, j2 = max(i2, oi + int(tc.get("rowSpan", 1)) - 1), max(j2, oj + int(tc.get("gridSpan", 1)) - 1)
        if (i1, j1, i2, j2) == old:
            return old


