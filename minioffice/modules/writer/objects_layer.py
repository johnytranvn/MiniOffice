"""Objects on the page of MiniWriter: floating drawings, picture handles and on-picture cropping.

* Floating objects (text box, text art, shapes, pictures placed "in front of" / "behind" the text) are
  kept in ``session.floats`` (see :class:`FloatObject`). They are drawn by the editor - behind the text
  before Qt paints it, in front of the text by the page overlay - and saved as DOCX ``wp:anchor``.
* A selected object shows eight resize handles; a floating one also a rotate handle. Dragging the
  object moves it, the arrow keys nudge it, Delete removes it.
* Inline pictures get the same resize handles (the picture stays in the line of text).
* Crop mode shows the whole picture greyed with black crop marks on the visible part: drag a mark to
  crop, drag the picture to move it inside the frame, Enter (or a click outside) applies, Esc cancels.

All sizes are 96-DPI px at zoom 100 %; the editor shows them multiplied by the zoom.
"""
from __future__ import annotations

import copy
import dataclasses
import math
from dataclasses import dataclass

from PySide6.QtCore import QPointF, QRectF, Qt, QTimer, QUrl
from PySide6.QtGui import (
    QColor,
    QImage,
    QKeySequence,
    QPainter,
    QPen,
    QPolygonF,
    QTextBlockFormat,
    QTextCharFormat,
    QTextCursor,
    QTextFormat,
    QTextDocument,
    QTransform,
)
from PySide6.QtWidgets import QApplication, QFrame, QTextEdit

from minioffice.i18n import tr
from minioffice.modules.writer.columns import user_table
from minioffice.modules.writer import insert_objects as iobj
from minioffice.modules.writer.docx_session import NEW_IMG_PREFIX, FloatObject, ImageEntry, mm_to_px

HANDLE = 7.0          # resize handle size (screen px)
ROT_DIST = 22.0       # rotate handle distance above the top edge (screen px)
MIN_SIZE = 8.0        # smallest object (px at 100 %)
HANDLES = ("nw", "n", "ne", "e", "se", "s", "sw", "w")
CURSORS = {"nw": Qt.CursorShape.SizeFDiagCursor, "se": Qt.CursorShape.SizeFDiagCursor,
           "ne": Qt.CursorShape.SizeBDiagCursor, "sw": Qt.CursorShape.SizeBDiagCursor,
           "n": Qt.CursorShape.SizeVerCursor, "s": Qt.CursorShape.SizeVerCursor,
           "e": Qt.CursorShape.SizeHorCursor, "w": Qt.CursorShape.SizeHorCursor}
RESIZE_RERENDER = ("shape", "textbox", "smartart", "chart")  # drawn again at the new size (crisp, text rewraps)


def _handle_pos(key: str, w: float, h: float) -> QPointF:
    """Position of handle *key* on a w x h box centred on the origin."""
    x = {"w": -w / 2, "e": w / 2}.get(key[-1], 0.0) if key not in ("n", "s") else 0.0
    y = {"n": -h / 2, "s": h / 2}.get(key[0], 0.0) if key not in ("e", "w") else 0.0
    return QPointF(x, y)


@dataclass
class _Drag:
    kind: str                 # move | resize | rotate | inline | crop | pan
    start: QPointF
    handle: str = ""
    rect: QRectF | None = None        # object rect (viewport, unrotated) when the drag started
    rot: float = 0.0
    xy: tuple[float, float] = (0.0, 0.0)
    crop: QRectF | None = None
    moved: bool = False


class ObjectLayer:
    """Selection, drawing and mouse handling of the objects on MiniWriter's pages."""

    def __init__(self, tab) -> None:
        self.tab = tab
        self.sel: FloatObject | None = None
        self.inline_sel: QTextCursor | None = None   # selected inline picture (cursor selecting it)
        self.drag: _Drag | None = None
        self.preview: QRectF | None = None           # inline resize preview
        self.crop: dict | None = None
        self.text_edit: QTextEdit | None = None
        self._edit_target: FloatObject | None = None
        self._forwarding = False
        self.history: list[list[tuple]] = []
        self.clip: dict | None = None
        self.undo_ready = False                       # Ctrl+Z undoes the last object change
        self.tables = TableTools(self)

    # ----------------------------------------------------------------- helpers
    @property
    def editor(self):
        return self.tab.editor

    @property
    def session(self):
        return self.tab.data.session

    @property
    def floats(self) -> list[FloatObject]:
        return self.session.floats

    def z(self) -> float:
        return self.tab.zoom

    def image(self, name: str) -> QImage:
        res = self.tab.data.qdoc.resource(QTextDocument.ResourceType.ImageResource, QUrl(name))
        if isinstance(res, QImage) and not res.isNull():
            return res
        entry = self.session.images.get(name)
        return QImage.fromData(entry.blob) if entry is not None else QImage()

    def _origin(self, f: FloatObject) -> QPointF:
        """Viewport point of the float's (0, 0)."""
        g = self.tab.page_geometry()
        z = g["z"]
        page = self.session.page
        x0 = g["left"] - (mm_to_px(page.left_mm) * z if f.h_rel == "page" else 0.0)
        anchor = QTextCursor(f.anchor)
        anchor.movePosition(QTextCursor.MoveOperation.StartOfBlock)
        top = float(self.editor.cursorRect(anchor).top())
        if f.v_rel == "paragraph" or g["ph"] <= 0 or self.tab.web_layout:
            return QPointF(x0, top)
        k = max(0, int((top + g["scroll"]) // g["ph"]))
        y0 = k * g["ph"] - g["scroll"] + (g["top"] if f.v_rel == "margin" else 0.0)
        return QPointF(x0, y0)

    def rect(self, f: FloatObject) -> QRectF:
        """Unrotated rectangle of *f* in viewport coordinates."""
        o = self._origin(f)
        z = self.z()
        return QRectF(o.x() + f.x * z, o.y() + f.y * z, f.w * z, f.h * z)

    def _transform(self, r: QRectF, rot: float) -> QTransform:
        t = QTransform()
        t.translate(r.center().x(), r.center().y())
        t.rotate(rot)
        return t

    def polygon(self, f: FloatObject) -> QPolygonF:
        r = self.rect(f)
        box = QRectF(-r.width() / 2, -r.height() / 2, r.width(), r.height())
        return self._transform(r, f.rot).map(QPolygonF(box))

    def inline_rect(self, cur: QTextCursor) -> QRectF | None:
        """Rectangle of the inline picture selected by *cur* (viewport coordinates)."""
        if cur is None:
            return None
        pos = min(cur.position(), cur.anchor())
        probe = QTextCursor(self.tab.data.qdoc)
        probe.setPosition(pos)
        probe.setPosition(pos + 1, QTextCursor.MoveMode.KeepAnchor)
        fmt = probe.charFormat()
        if not fmt.isImageFormat():
            return None
        imf = fmt.toImageFormat()
        img = self.image(imf.name())
        z = self.z()
        w = (imf.width() if imf.width() > 0 else iobj.display_size(img)[0]) * z
        h = (imf.height() if imf.height() > 0 else iobj.display_size(img)[1]) * z
        probe.setPosition(pos)
        crect = self.editor.cursorRect(probe)
        block = probe.block()
        line = block.layout().lineForTextPosition(pos - block.position()) if block.layout() else None
        if line is not None and line.isValid():
            if imf.verticalAlignment() == imf.VerticalAlignment.AlignMiddle:
                top = crect.top() + (line.height() - h) / 2
            else:
                top = crect.top() + line.ascent() - h
        else:
            top = crect.bottom() - h
        return QRectF(crect.left(), top, w, h)

    # ----------------------------------------------------------------- history
    def _state(self) -> list[tuple]:
        return [(f, f.anchor.position(), f.x, f.y, f.w, f.h, f.rot, f.behind, f.h_rel, f.v_rel,
                 self.session.images.get(f.name), copy.deepcopy(self.session.specs.get(f.name)), f.hidden)
                for f in self.floats]

    def remember(self) -> None:
        self.history.append(self._state())
        del self.history[:-50]
        self.undo_ready = True

    def undo(self) -> bool:
        if not self.history:
            return False
        state = self.history.pop()
        self.session.floats[:] = []
        for (f, pos, x, y, w, h, rot, behind, hr, vr, entry, spec, hidden) in state:
            f.anchor.setPosition(min(pos, self.tab.data.qdoc.characterCount() - 1))
            f.x, f.y, f.w, f.h, f.rot, f.behind, f.h_rel, f.v_rel = x, y, w, h, rot, behind, hr, vr
            f.hidden = hidden
            if entry is not None:
                self.session.images[f.name] = entry
                img = QImage.fromData(entry.blob)
                if not img.isNull():
                    self.tab.data.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(f.name), img)
            if spec is not None:
                self.session.specs[f.name] = spec
            self.session.floats.append(f)
        if self.sel is not None and self.sel not in self.floats:
            self.sel = None
        self.undo_ready = bool(self.history)
        self.changed()
        return True

    def changed(self) -> None:
        self.tab.data.qdoc.setModified(True)
        self.refresh()
        for name in ("sync_shape_tab", "sync_picture_tab"):
            sync = getattr(self.tab, name, None)
            if sync is not None:
                sync()

    def refresh(self) -> None:
        self.editor.viewport().update()
        self.editor.overlay.update()

    # ----------------------------------------------------------------- painting
    def paint_floats(self, p: QPainter, behind: bool, offset: QPointF = QPointF()) -> None:
        editing = self._edit_target if self.text_edit is not None else None
        for f in self.floats:
            if f.behind != behind or f is editing or f.hidden:   # the box being typed in is shown by its editor
                continue
            img = self.image(f.name)
            if img.isNull():
                continue
            r = self.rect(f).translated(offset)
            p.save()
            p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
            p.setRenderHint(QPainter.RenderHint.Antialiasing)
            p.translate(r.center())
            p.rotate(f.rot)
            if self.crop is not None and self.crop["float"] is f:
                p.restore()
                continue
            iobj.paint_object(p, QRectF(-r.width() / 2, -r.height() / 2, r.width(), r.height()), img,
                              self.session.specs.get(f.name), self.z())
            p.restore()

    def paint_overlay(self, p: QPainter, offset: QPointF) -> None:
        """Front objects, then the selection (handles / crop marks / resize preview)."""
        self.paint_floats(p, False, offset)
        if self.crop is not None:
            self._paint_crop(p, offset)
            return
        if getattr(self.tab, "table_gridlines", False):
            self.tables.paint_gridlines(p, offset)
        if self.sel is None and self.inline_sel is None:
            self.tables.paint(p, offset)
        if self.sel is not None and self.sel in self.floats and self.text_edit is None:
            r = self.rect(self.sel).translated(offset)
            self._paint_handles(p, r, self.sel.rot, rotate=True)
        elif self.inline_sel is not None:
            r = self.preview if self.preview is not None else self.inline_rect(self.inline_sel)
            if r is not None:
                self._paint_handles(p, r.translated(offset), 0.0, rotate=False, dashed=self.preview is not None)

    def _paint_handles(self, p: QPainter, r: QRectF, rot: float, *, rotate: bool, dashed: bool = False) -> None:
        p.save()
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.translate(r.center())
        p.rotate(rot)
        w, h = r.width(), r.height()
        box = QRectF(-w / 2, -h / 2, w, h)
        p.setPen(QPen(QColor("#4A7CC9"), 1, Qt.PenStyle.DashLine if dashed else Qt.PenStyle.SolidLine))
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawRect(box)
        if rotate:
            p.drawLine(QPointF(0, -h / 2), QPointF(0, -h / 2 - ROT_DIST))
            p.setBrush(QColor("#FFFFFF"))
            p.drawEllipse(QPointF(0, -h / 2 - ROT_DIST), HANDLE / 2 + 1, HANDLE / 2 + 1)
        p.setPen(QPen(QColor("#4A7CC9"), 1))
        p.setBrush(QColor("#FFFFFF"))
        for key in HANDLES:
            c = _handle_pos(key, w, h)
            p.drawRect(QRectF(c.x() - HANDLE / 2, c.y() - HANDLE / 2, HANDLE, HANDLE))
        p.restore()

    def _paint_crop(self, p: QPainter, offset: QPointF) -> None:
        c = self.crop
        frame: QRectF = c["frame"].translated(offset)
        crop: QRectF = c["rect"]
        orig: QImage = c["orig"]
        sx, sy = c["sx"], c["sy"]
        full = QRectF(frame.left() - crop.left() * sx, frame.top() - crop.top() * sy,
                      orig.width() * sx, orig.height() * sy)
        p.save()
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        p.setOpacity(0.45)
        p.drawImage(full, orig)
        p.setOpacity(1.0)
        p.fillRect(full, QColor(255, 255, 255, 60))
        p.setClipRect(frame)
        p.drawImage(full, orig)
        p.setClipping(False)
        p.setPen(QPen(QColor("#7A8699"), 1, Qt.PenStyle.DashLine))
        p.drawRect(full)
        p.setPen(QPen(QColor("#000000"), 1))
        p.drawRect(frame)
        # black crop marks: L at the corners, bars on the edges
        arm, thick = 12.0, 4.0
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor("#000000"))
        l, t, r, b = frame.left(), frame.top(), frame.right(), frame.bottom()
        for (x, y, dx, dy) in ((l, t, 1, 1), (r, t, -1, 1), (r, b, -1, -1), (l, b, 1, -1)):
            p.drawRect(QRectF(min(x, x + dx * arm), min(y, y + dy * thick), arm, thick))
            p.drawRect(QRectF(min(x, x + dx * thick), min(y, y + dy * arm), thick, arm))
        cx, cy = frame.center().x(), frame.center().y()
        for rr in (QRectF(cx - arm / 2, t, arm, thick), QRectF(cx - arm / 2, b - thick, arm, thick),
                   QRectF(l, cy - arm / 2, thick, arm), QRectF(r - thick, cy - arm / 2, thick, arm)):
            p.drawRect(rr)
        p.restore()

    # ----------------------------------------------------------------- hit tests
    def float_at(self, pt: QPointF, *, allow_behind: bool) -> FloatObject | None:
        for f in reversed(self.floats):
            if (f.behind and not allow_behind) or f.hidden:
                continue
            if self.polygon(f).containsPoint(pt, Qt.FillRule.OddEvenFill):
                return f
        return None

    def on_text(self, pt: QPointF) -> bool:
        """True when *pt* is over characters of a line (the text wins over objects behind it)."""
        cur = self.editor.cursorForPosition(pt.toPoint())
        block = cur.block()
        layout = block.layout()
        if layout is None:
            return False
        line = layout.lineForTextPosition(cur.positionInBlock())
        if not line.isValid() or line.naturalTextWidth() <= 0:
            return False
        probe = QTextCursor(block)
        probe.setPosition(block.position() + line.textStart())
        r = self.editor.cursorRect(probe)
        return r.top() <= pt.y() <= r.top() + line.height() and \
            r.left() - 2 <= pt.x() <= r.left() + line.naturalTextWidth() + 2

    def handle_at(self, pt: QPointF) -> str | None:
        if self.sel is not None and self.sel in self.floats:
            r = self.rect(self.sel)
            local = self._transform(r, self.sel.rot).inverted()[0].map(pt)
            w, h = r.width(), r.height()
            if (local - QPointF(0, -h / 2 - ROT_DIST)).manhattanLength() <= HANDLE + 2:
                return "rot"
            for key in HANDLES:
                if (local - _handle_pos(key, w, h)).manhattanLength() <= HANDLE + 1:
                    return key
        elif self.inline_sel is not None and not self.editor.isReadOnly():
            r = self.inline_rect(self.inline_sel)
            if r is not None:
                for key in HANDLES:
                    c = r.center() + _handle_pos(key, r.width(), r.height())
                    if (pt - c).manhattanLength() <= HANDLE + 1:
                        return key
        return None

    def _crop_handle_at(self, pt: QPointF) -> str | None:
        fr: QRectF = self.crop["frame"]
        for key in HANDLES:
            c = fr.center() + _handle_pos(key, fr.width(), fr.height())
            if abs(pt.x() - c.x()) <= 9 and abs(pt.y() - c.y()) <= 9:
                return key
        return None

    # ----------------------------------------------------------------- selection
    def select(self, f: FloatObject | None) -> None:
        self.finish_text_edit()
        self.sel = f
        self.inline_sel = None
        if f is not None:
            self.editor.viewport().setFocus()
            self.tab.statusMessage.emit(self.describe(f))
        self.refresh()
        self.tab.object_selection_changed()

    def select_inline(self, cur: QTextCursor | None) -> None:
        self.finish_text_edit()
        self.sel = None
        self.inline_sel = QTextCursor(cur) if cur is not None else None
        self.refresh()
        sync = getattr(self.tab, "sync_picture_tab", None)
        if sync is not None:
            sync()

    def describe(self, f: FloatObject) -> str:
        spec = self.session.specs.get(f.name)
        label = iobj.spec_label(spec) if spec else tr("Hình ảnh")
        return tr("{v} — kéo để di chuyển, kéo ô vuông để đổi kích thước, chấm tròn để xoay", v=label)

    def clear(self) -> None:
        if self.sel is not None or self.inline_sel is not None:
            self.sel = None
            self.inline_sel = None
            self.preview = None
            self.refresh()
            self.tab.object_selection_changed()

    # ----------------------------------------------------------------- mouse
    def press(self, e) -> bool:
        pt = e.position()
        if e.button() != Qt.MouseButton.LeftButton:
            if e.button() == Qt.MouseButton.RightButton:
                f = self.float_at(pt, allow_behind=not self.on_text(pt))
                if f is not None and f is not self.sel:
                    self.select(f)
            return False
        if self.crop is not None:
            key = self._crop_handle_at(pt)
            if key is not None:
                self.drag = _Drag("crop", pt, key, QRectF(self.crop["frame"]), crop=QRectF(self.crop["rect"]))
                return True
            if self.crop["frame"].contains(pt):
                self.drag = _Drag("pan", pt, crop=QRectF(self.crop["rect"]))
                return True
            self.apply_crop()
            return True
        if self.text_edit is not None:
            self.finish_text_edit()
        read_only = self.editor.isReadOnly()
        key = self.handle_at(pt)
        if key is not None and not read_only:
            if self.sel is not None:
                self.remember()
                f = self.sel
                self.drag = _Drag("rotate" if key == "rot" else "resize", pt, key, self.rect(f), f.rot, (f.x, f.y))
            else:
                self.drag = _Drag("inline", pt, key, self.inline_rect(self.inline_sel))
            return True
        if self.sel is None and self.inline_sel is None:
            hit = self.tables.hit(pt)
            if hit is not None:
                table = self.tables.table()
                self.drag = _Drag(hit, pt, rect=self.tables.rect(table))
                if hit == "tmove":
                    self.tables.select_table()
                return True
        f = self.float_at(pt, allow_behind=not self.on_text(pt))
        if f is not None:
            if f is not self.sel:
                self.select(f)
            if not read_only:
                self.drag = _Drag("move", pt, rect=self.rect(f), xy=(f.x, f.y))
            return True
        name = self.editor.object_at(pt.toPoint())
        if name and name in self.session.images and name not in self.session.objects:
            cur = self.tab._object_cursor_at(pt)
            if cur is not None:
                already = self.inline_sel is not None and \
                    min(self.inline_sel.position(), self.inline_sel.anchor()) == min(cur.position(), cur.anchor())
                self.sel = None
                self.select_inline(cur)
                self.editor.setTextCursor(cur)
                self.tab.object_selection_changed()
                return not already   # a second press on the selected picture lets Qt drag it to a new place
        self.clear()
        return False

    def move(self, e) -> bool:
        pt = e.position()
        d = self.drag
        if d is None:
            self._hover(pt)
            return False
        if not d.moved and (pt - d.start).manhattanLength() < 3:
            return True
        if not d.moved and d.kind == "move":
            self.remember()
        d.moved = True
        z = self.z()
        if d.kind == "move":
            f = self.sel
            delta = pt - d.start
            if e.modifiers() & Qt.KeyboardModifier.ShiftModifier:
                delta = QPointF(delta.x(), 0) if abs(delta.x()) >= abs(delta.y()) else QPointF(0, delta.y())
            f.x, f.y = d.xy[0] + delta.x() / z, d.xy[1] + delta.y() / z
        elif d.kind == "resize":
            self._resize(pt, e.modifiers())
        elif d.kind == "rotate":
            c = d.rect.center()
            ang = math.degrees(math.atan2(pt.y() - c.y(), pt.x() - c.x())) + 90
            if e.modifiers() & Qt.KeyboardModifier.ShiftModifier:
                ang = round(ang / 15) * 15
            self.sel.rot = ang % 360
            self.tab.statusMessage.emit(tr("Góc xoay: {v}°", v=round(self.sel.rot)))
        elif d.kind == "inline":
            self.preview = self._inline_preview(pt, e.modifiers())
        elif d.kind == "tresize" and not self.editor.isReadOnly():
            r = QRectF(d.rect)
            r.setRight(max(r.left() + 40, pt.x()))
            self.preview = r
            self.tab.statusMessage.emit(tr("Chiều rộng bảng: {v} cm", v=round(r.width() / self.z() * 2.54 / 96, 2)))
        elif d.kind == "tmove" and not self.editor.isReadOnly():
            target = self.editor.cursorForPosition(pt.toPoint())
            target.movePosition(QTextCursor.MoveOperation.StartOfBlock)
            cr = self.editor.cursorRect(target)
            self.preview = QRectF(d.rect.left(), cr.top(), d.rect.width(), cr.height())
        elif d.kind == "crop":
            self._crop_drag(pt)
        elif d.kind == "pan":
            c = self.crop
            delta = pt - d.start
            r = QRectF(d.crop)
            r.moveLeft(min(max(0.0, d.crop.left() - delta.x() / c["sx"]), c["orig"].width() - r.width()))
            r.moveTop(min(max(0.0, d.crop.top() - delta.y() / c["sy"]), c["orig"].height() - r.height()))
            c["rect"] = r
        self.refresh()
        return True

    def release(self, e) -> bool:
        d = self.drag
        if d is None:
            return False
        self.drag = None
        if not d.moved:
            if d.kind in ("move", "resize", "rotate") and self.history and self.history[-1] == self._state():
                self.history.pop()
            return True
        if d.kind == "move":
            self._reanchor(self.sel)
        elif d.kind == "resize":
            self._finish_resize(self.sel)
        elif d.kind == "inline":
            self._finish_inline()
        elif d.kind in ("tresize", "tmove"):
            r, self.preview = self.preview, None
            if not self.editor.isReadOnly():
                if d.kind == "tresize" and r is not None:
                    self.tables.scale(r.width() / self.z())
                elif d.kind == "tmove" and not self.tables.move_to(e.position()):
                    self.tab.statusMessage.emit(tr("Thả bảng vào một đoạn văn bên ngoài bảng để di chuyển."))
            self.refresh()
            self.changed()
            self.tab.object_selection_changed()
        return True

    def double_click(self, e) -> bool:
        pt = e.position()
        f = self.float_at(pt, allow_behind=not self.on_text(pt))
        if f is None:
            return False
        self.select(f)
        if not self.editor.isReadOnly():
            self.edit(f)
        return True

    def _hover(self, pt: QPointF) -> None:
        vp = self.editor.viewport()
        if self.crop is not None:
            key = self._crop_handle_at(pt)
            if key:
                vp.setCursor(CURSORS[key])
            elif self.crop["frame"].contains(pt):
                vp.setCursor(Qt.CursorShape.SizeAllCursor)
            else:
                vp.setCursor(Qt.CursorShape.ArrowCursor)
            return
        key = self.handle_at(pt)
        if key is None and self.sel is None and self.inline_sel is None:
            tkey = self.tables.hit(pt)
            if tkey:
                vp.setCursor(Qt.CursorShape.SizeAllCursor if tkey == "tmove" else Qt.CursorShape.SizeFDiagCursor)
                return
        if key == "rot":
            vp.setCursor(Qt.CursorShape.CrossCursor)
        elif key:
            vp.setCursor(CURSORS[key])
        elif self.float_at(pt, allow_behind=not self.on_text(pt)) is not None:
            vp.setCursor(Qt.CursorShape.SizeAllCursor)
        elif vp.cursor().shape() != Qt.CursorShape.IBeamCursor and self.tab.painter_format is None:
            vp.setCursor(Qt.CursorShape.IBeamCursor)

    def _keeps_ratio(self, f: FloatObject | None, mods) -> bool:
        shift = bool(mods & Qt.KeyboardModifier.ShiftModifier)
        if f is None:
            return not shift
        kind = (self.session.specs.get(f.name) or {}).get("kind")
        natural = kind in (None, "textart", "ink")   # pictures keep their proportions, boxes do not
        return natural != shift

    def _resize(self, pt: QPointF, mods) -> None:
        d, f = self.drag, self.sel
        z = self.z()
        r0 = d.rect
        t = self._transform(r0, d.rot)
        local = t.inverted()[0].map(pt)
        w0, h0 = r0.width(), r0.height()
        left, right, top, bottom = -w0 / 2, w0 / 2, -h0 / 2, h0 / 2
        key = d.handle
        if "w" in key:
            left = min(local.x(), right - MIN_SIZE * z)
        if "e" in key:
            right = max(local.x(), left + MIN_SIZE * z)
        if key[0] == "n":
            top = min(local.y(), bottom - MIN_SIZE * z)
        if key[0] == "s":
            bottom = max(local.y(), top + MIN_SIZE * z)
        if len(key) == 2 and self._keeps_ratio(f, mods):
            ratio = h0 / w0 if w0 else 1.0
            w = right - left
            h = w * ratio
            if key[0] == "n":
                top = bottom - h
            else:
                bottom = top + h
        w, h = right - left, bottom - top
        centre = t.map(QPointF((left + right) / 2, (top + bottom) / 2))
        new_tl = centre - QPointF(w / 2, h / 2)
        o = self._origin(f)
        f.x, f.y = (new_tl.x() - o.x()) / z, (new_tl.y() - o.y()) / z
        f.w, f.h = w / z, h / z
        self.tab.statusMessage.emit(tr("Kích thước: {w} × {h} px", w=round(f.w), h=round(f.h)))

    def _finish_resize(self, f: FloatObject) -> None:
        spec = self.session.specs.get(f.name)
        if spec is not None and spec.get("kind") in RESIZE_RERENDER:
            spec["w"], spec["h"] = round(f.w), round(f.h)
            self.set_image(f, iobj.render_spec(spec))

    def _inline_preview(self, pt: QPointF, mods) -> QRectF:
        d = self.drag
        r = QRectF(d.rect)
        key = d.handle
        ratio = r.height() / r.width() if r.width() else 1.0
        w, h = r.width(), r.height()
        if "e" in key:
            w = pt.x() - r.left()
        if "w" in key:
            w = r.right() - pt.x()
        if key[0] == "s":
            h = pt.y() - r.top()
        if key[0] == "n":
            h = r.bottom() - pt.y()
        w, h = max(MIN_SIZE, w), max(MIN_SIZE, h)
        if len(key) == 2 and self._keeps_ratio(None, mods):
            h = w * ratio
        max_w = self.session.page.body_width_px * self.z()
        if w > max_w:
            h, w = h * max_w / w, max_w
        out = QRectF(r.left(), r.bottom() - h, w, h)   # inline pictures sit on the baseline
        self.tab.statusMessage.emit(tr("Kích thước: {w} × {h} px", w=round(w / self.z()), h=round(h / self.z())))
        return out

    def _finish_inline(self) -> None:
        r, self.preview = self.preview, None
        cur = self.inline_sel
        if r is None or cur is None:
            return
        z = self.z()
        fmt = cur.charFormat().toImageFormat()
        fmt.setWidth(r.width() / z)
        fmt.setHeight(r.height() / z)
        cur.setCharFormat(fmt)   # an ordinary edit: Ctrl+Z undoes it
        self.tab.panels.sync()
        self.refresh()

    def _reanchor(self, f: FloatObject) -> None:
        """After a move: attach the object to the paragraph it now stands on (it then moves with that text)."""
        r = self.rect(f)
        vp = self.editor.viewport().rect()
        y = min(max(r.top(), vp.top() + 1), vp.bottom() - 1)
        cur = self.editor.cursorForPosition(QPointF(vp.center().x(), y).toPoint())
        cur.movePosition(QTextCursor.MoveOperation.StartOfBlock)
        if cur.block() == f.anchor.block():
            return
        old_tl = r.topLeft()
        f.anchor = cur
        o = self._origin(f)
        z = self.z()
        f.x, f.y = (old_tl.x() - o.x()) / z, (old_tl.y() - o.y()) / z

    # ----------------------------------------------------------------- keyboard
    def key(self, e) -> bool:
        if self.text_edit is not None:
            if e.key() == Qt.Key.Key_Escape:
                self.finish_text_edit()
                return True
            ed = self.text_edit
            if ed.hasFocus() or self._forwarding:
                # a key the text box editor did not use travels up to the page: swallow it (sending it back
                # to the editor would bounce forever and crash the program)
                return True
            # the page has the keyboard (focus came back to it after a menu or a ribbon click): give the
            # key and the focus to the text box editor
            ed.setFocus()
            self._forwarding = True
            try:
                QApplication.sendEvent(ed, e.clone())
            finally:
                self._forwarding = False
            return True
        if self.crop is not None:
            if e.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
                self.apply_crop()
                return True
            if e.key() == Qt.Key.Key_Escape:
                self.cancel_crop()
                return True
            return True
        if e.matches(QKeySequence.StandardKey.Undo) and self.undo_ready and self.history:
            return self.undo()
        f = self.sel
        if f is None:
            if self.inline_sel is not None and e.key() == Qt.Key.Key_Escape:
                self.clear()
                return True
            return False
        ro = self.editor.isReadOnly()
        step = 1.0 if e.modifiers() & Qt.KeyboardModifier.ControlModifier else 8.0
        moves = {Qt.Key.Key_Left: (-step, 0), Qt.Key.Key_Right: (step, 0),
                 Qt.Key.Key_Up: (0, -step), Qt.Key.Key_Down: (0, step)}
        if e.key() in moves and not ro:
            self.remember()
            dx, dy = moves[e.key()]
            f.x += dx
            f.y += dy
            self.changed()
            return True
        if e.key() in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace) and not ro:
            self.delete(f)
            return True
        if e.key() == Qt.Key.Key_Escape:
            self.select(None)
            return True
        if e.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter, Qt.Key.Key_F2) and not ro:
            self.edit(f)
            return True
        if e.matches(QKeySequence.StandardKey.Copy):
            self.copy(f)
            return True
        if e.matches(QKeySequence.StandardKey.Cut) and not ro:
            self.copy(f)
            self.delete(f)
            return True
        if e.matches(QKeySequence.StandardKey.Paste) and not ro and self.clip is not None:
            self.paste()
            return True
        if e.key() == Qt.Key.Key_Tab:
            i = self.floats.index(f)
            self.select(self.floats[(i + 1) % len(self.floats)])
            return True
        if e.text() and e.text().isprintable() and not ro and \
                (self.session.specs.get(f.name) or {}).get("kind") == "textbox":
            self.edit(f, typed=e.text())   # typing on a selected text box starts editing it
            return True
        return e.key() not in (Qt.Key.Key_Control, Qt.Key.Key_Shift, Qt.Key.Key_Alt)

    # ----------------------------------------------------------------- operations
    def set_image(self, f: FloatObject, img: QImage, blob: bytes | None = None) -> None:
        from minioffice.modules.writer.docx_writer import _image_png_bytes

        entry = self.session.images.get(f.name)
        new = ImageEntry(blob or _image_png_bytes(img), entry.filename if entry else "image.png",
                         entry.drawing if entry else None, f.w, f.h)
        if entry is not None:
            new.title, new.descr, new.orig_blob, new.crop = entry.title, entry.descr, entry.orig_blob, entry.crop
        self.session.images[f.name] = new
        self.tab.data.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(f.name), img)

    def add_float(self, img: QImage, spec: dict | None, *, anchor: QTextCursor | None = None, x: float | None = None,
                  y: float | None = None, w: float | None = None, h: float | None = None, behind: bool = False,
                  blob: bytes | None = None, filename: str = "image.png", select: bool = True) -> FloatObject:
        """Add a floating object at the caret (or at *anchor* + x/y)."""
        from minioffice.modules.writer.docx_writer import _image_png_bytes

        self.remember()
        name = f"{NEW_IMG_PREFIX}{self.session.next_id()}"
        dw, dh = iobj.display_size(img) if spec is not None else (float(img.width()), float(img.height()))
        w = w or dw
        h = h or dh
        body = self.session.page.body_width_px
        if w > body:
            h, w = h * body / w, body
        if anchor is None:
            caret = QTextCursor(self.editor.textCursor())
            caret.clearSelection()
            anchor = QTextCursor(caret)
            anchor.movePosition(QTextCursor.MoveOperation.StartOfBlock)
            z = self.z()
            cr = self.editor.cursorRect(caret)
            top = self.editor.cursorRect(anchor).top()
            g = self.tab.page_geometry()
            if x is None:
                x = min(max(0.0, (cr.left() - g["left"]) / z), max(0.0, body - w))
            if y is None:
                y = (cr.bottom() - top) / z + 4
        f = FloatObject(name, QTextCursor(anchor), float(x or 0.0), float(y or 0.0), float(w), float(h),
                        behind=behind)
        self.session.images[name] = ImageEntry(blob or _image_png_bytes(img), filename, None, f.w, f.h)
        if spec is not None:
            self.session.specs[name] = spec
        self.tab.data.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), img)
        self.floats.append(f)
        if select:
            self.select(f)
        self.changed()
        return f

    def delete(self, f: FloatObject) -> None:
        self.remember()
        if f in self.floats:
            self.floats.remove(f)
        if self.sel is f:
            self.sel = None
        self.changed()
        self.tab.object_selection_changed()
        self.tab.statusMessage.emit(tr("Đã xóa đối tượng (Ctrl+Z để hoàn tác)"))

    def copy(self, f: FloatObject) -> None:
        img = self.image(f.name)
        entry = self.session.images.get(f.name)
        self.clip = {"img": img, "spec": copy.deepcopy(self.session.specs.get(f.name)), "w": f.w, "h": f.h,
                     "rot": f.rot, "behind": f.behind, "blob": entry.blob if entry else None,
                     "filename": entry.filename if entry else "image.png"}
        QApplication.clipboard().setImage(img)

    def paste(self) -> None:
        c = self.clip
        if c is None:
            return
        base = self.sel
        if base is not None:
            nf = self.add_float(c["img"], copy.deepcopy(c["spec"]), anchor=base.anchor, x=base.x + 16, y=base.y + 16,
                                w=c["w"], h=c["h"], behind=c["behind"], blob=c["blob"], filename=c["filename"])
        else:
            nf = self.add_float(c["img"], copy.deepcopy(c["spec"]), w=c["w"], h=c["h"], behind=c["behind"],
                                blob=c["blob"], filename=c["filename"])
        nf.rot = c["rot"]
        self.refresh()

    def arrange(self, how: str) -> None:
        f = self.sel
        if f is None:
            return
        self.remember()
        lst = self.floats
        i = lst.index(f)
        lst.remove(f)
        j = {"front": len(lst), "back": 0, "forward": min(len(lst), i + 1), "backward": max(0, i - 1)}[how]
        lst.insert(j, f)
        self.changed()

    def set_wrap(self, how: str) -> None:
        f = self.sel
        if f is None:
            return
        if how == "inline":
            self.to_inline(f)
            return
        self.remember()
        f.behind = how == "behind"
        self.changed()
        self.tab.object_selection_changed()

    def align(self, how: str) -> None:
        """Align the selected object to the page margins."""
        f = self.sel
        if f is None:
            return
        self.remember()
        page = self.session.page
        body_w = page.body_width_px
        body_h = mm_to_px(page.height_mm - page.top_mm - page.bottom_mm)
        dx = mm_to_px(page.left_mm) if f.h_rel == "page" else 0.0
        if how in ("left", "center", "right"):
            f.x = dx + {"left": 0.0, "center": (body_w - f.w) / 2, "right": body_w - f.w}[how]
        else:
            if f.v_rel == "paragraph":   # vertical alignment is measured from the page: switch the origin
                r = self.rect(f)
                f.v_rel = "margin"
                o = self._origin(f)
                f.y = (r.top() - o.y()) / self.z()
            dy = mm_to_px(page.top_mm) if f.v_rel == "page" else 0.0
            f.y = dy + {"top": 0.0, "middle": (body_h - f.h) / 2, "bottom": body_h - f.h}[how]
        self.changed()

    def rotate(self, deg: float) -> None:
        f = self.sel
        if f is None:
            return
        self.remember()
        f.rot = (f.rot + deg) % 360
        self.changed()

    def flip(self, horizontal: bool) -> None:
        f = self.sel
        if f is None:
            return
        spec = self.session.specs.get(f.name)
        if spec is not None and spec.get("kind") in ("textbox", "textart", "chart", "smartart"):
            self.tab.statusMessage.emit(tr("Không lật được đối tượng có chữ; hãy dùng Xoay."))
            return
        self.remember()
        img = self.image(f.name).mirrored(horizontal, not horizontal)
        self.set_image(f, img)
        self.changed()

    def edit(self, f: FloatObject, typed: str = "") -> None:
        spec = self.session.specs.get(f.name)
        if spec is None:
            self.settings(f)
            return
        if spec.get("kind") == "textbox":
            self.start_text_edit(f, typed)
            return
        if spec.get("kind") == "ink":
            from minioffice.modules.writer import drawing

            dlg = drawing.InkDialog(spec, "pen", self.tab.draw_color, self.tab.draw_width, self.tab)
        else:
            dlg = iobj.ObjectDialog(spec, self.tab)
        if not dlg.exec():
            return
        self.remember()
        new = dlg.spec()
        self.session.specs[f.name] = new
        img = iobj.render_spec(new)
        if new.get("kind") in RESIZE_RERENDER:
            f.w, f.h = float(new.get("w", f.w)), float(new.get("h", f.h))
        else:
            dw, dh = iobj.display_size(img)
            f.h = f.w * dh / dw if dw else f.h   # text art: keep the width, follow the new proportions
        self.set_image(f, img)
        self.changed()

    # text box: typing right on the page
    def start_text_edit(self, f: FloatObject, typed: str = "") -> None:
        self.finish_text_edit()
        spec = self.session.specs[f.name]
        ed = QTextEdit(self.editor.viewport())
        ed.setAcceptRichText(False)
        ed.setObjectName("FloatTextEdit")
        ed.setFrameShape(QFrame.Shape.NoFrame)
        ed.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        ed.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        bg = spec.get("fill") or "#FFFFFF"
        ed.setStyleSheet(f"QTextEdit {{ background: {bg}; color: {spec.get('color') or '#000000'};"
                         " border: 1px dashed #4A7CC9; }")
        z = self.z()
        font = iobj.textbox_font(spec)
        font.setPixelSize(max(4, round(font.pixelSize() * z)))
        ed.setFont(font)
        doc = iobj.textbox_document(spec, z)
        doc.setParent(ed)
        doc.setDocumentMargin(0)
        ff = doc.rootFrame().frameFormat()
        left, top, right, bottom = iobj.textbox_pads(spec)
        ff.setLeftMargin(max(0.0, left * z - 1))
        ff.setTopMargin(max(0.0, top * z - 1))
        ff.setRightMargin(max(0.0, right * z - 1))
        ff.setBottomMargin(max(0.0, bottom * z - 1))
        doc.rootFrame().setFrameFormat(ff)
        ed.setDocument(doc)
        ed.currentCharFormatChanged.connect(lambda fmt: self.tab.sync_box_format(fmt))
        ed.cursorPositionChanged.connect(lambda: self.tab.sync_box_align())
        r = self.rect(f).toRect()
        ed.setGeometry(r)
        ed.installEventFilter(self.tab)
        ed.show()
        ed.raise_()
        ed.setFocus(Qt.FocusReason.OtherFocusReason)
        if typed:
            c = ed.textCursor()     # typing on a selected box adds to its text
            c.movePosition(QTextCursor.MoveOperation.End)
            ed.setTextCursor(c)
            ed.insertPlainText(typed)
        elif spec.get("text") == tr("Nhập nội dung hộp chữ") and not spec.get("rich"):
            ed.selectAll()
        else:
            c = ed.textCursor()
            c.movePosition(QTextCursor.MoveOperation.End)
            ed.setTextCursor(c)
        self.text_edit = ed
        self._edit_target = f
        self.refresh()
        # the ribbon button / menu that inserted the box gives the focus back to the page when it closes:
        # take it again once that has happened
        QTimer.singleShot(0, self._refocus_text_edit)
        QTimer.singleShot(150, self._refocus_text_edit)
        self.tab.statusMessage.emit(tr("Đang sửa hộp chữ. Esc hoặc bấm ra ngoài để xong."))

    def _refocus_text_edit(self) -> None:
        ed = self.text_edit
        if ed is not None and not ed.hasFocus():
            w = QApplication.focusWidget()
            if w is None or w is self.editor or w is self.editor.viewport() or self.tab.isAncestorOf(w) is False:
                ed.setFocus(Qt.FocusReason.OtherFocusReason)

    def focus_left_text_edit(self) -> None:
        ed = self.text_edit
        if ed is None or ed.hasFocus():
            return
        w = QApplication.focusWidget()
        if w is None or w is self.editor or w is self.editor.viewport() or QApplication.activePopupWidget():
            return   # back on the page (keys are forwarded) or a menu is open: keep editing
        if self.editor.viewport().isAncestorOf(w):
            self.finish_text_edit()   # another editor on the page (header/footer...) took the keyboard
        # the ribbon (font box, size box...) or a side panel: keep editing, their formatting goes to the box

    def finish_text_edit(self) -> None:
        ed = self.text_edit
        if ed is None:
            return
        self.text_edit = None
        f = self._edit_target
        spec = self.session.specs.get(f.name)
        rich = iobj.rich_from_document(ed.document(), spec or {}, self.z())
        ed.hide()
        ed.deleteLater()
        if spec is not None and f in self.floats and rich != iobj.textbox_rich(spec):
            self.remember()
            spec["rich"] = rich
            spec["text"] = iobj.rich_text(rich)
            self.autofit(f, spec)
            self.set_image(f, iobj.render_spec(spec))
            self.changed()
        self.refresh()
        self.editor.viewport().setFocus()

    # text box formatting from the Home tab (font, size, bold, italic, underline, colour, alignment)
    def box_target(self) -> str | None:
        """"edit" while typing in a text box, "box" when a text box is selected, else None."""
        if self.text_edit is not None:
            return "edit"
        if self.sel is not None and (self.session.specs.get(self.sel.name) or {}).get("kind") == "textbox":
            return "box"
        return None

    def _box_fmt(self, scale: float, family=None, size=None, bold=None, italic=None, underline=None, strike=None,
                 color=None, fmt: QTextCharFormat | None = None) -> QTextCharFormat:
        out = QTextCharFormat(fmt) if fmt is not None else QTextCharFormat()
        if family is not None:
            out.setFontFamilies([family])
        if size is not None:
            out.setProperty(QTextFormat.Property.FontPixelSize, max(1, round(size * 96 / 72 * scale)))
            out.clearProperty(QTextFormat.Property.FontPointSize)
        if bold is not None:
            out.setFontWeight(700 if bold else 400)
        if italic is not None:
            out.setFontItalic(italic)
        if underline is not None:
            out.setFontUnderline(underline)
        if strike is not None:
            out.setFontStrikeOut(strike)
        if color is not None:
            out.setForeground(color)
        return out

    def format_box(self, **kw) -> bool:
        """Apply character formatting to the text being typed / selected in the box, or to the whole
        selected box. False when no text box is concerned."""
        target = self.box_target()
        if target is None:
            return False
        if target == "edit":
            ed = self.text_edit
            fmt = self._box_fmt(self.z(), **kw)
            cur = ed.textCursor()
            if not cur.hasSelection():
                cur.select(QTextCursor.SelectionType.WordUnderCursor)
            if cur.hasSelection():
                cur.mergeCharFormat(fmt)
            ed.mergeCurrentCharFormat(fmt)
            ed.setFocus()
            return True
        self._format_whole(lambda cur: cur.mergeCharFormat(self._box_fmt(1.0, **kw)))
        return True

    def align_box(self, flag) -> bool:
        target = self.box_target()
        if target is None:
            return False
        if target == "edit":
            self.text_edit.setAlignment(flag)
            self.text_edit.setFocus()
            return True

        def apply(cur):
            bf = QTextBlockFormat()
            bf.setAlignment(flag)
            cur.mergeBlockFormat(bf)
        self._format_whole(apply)
        return True

    def _format_whole(self, apply) -> None:
        f = self.sel
        spec = self.session.specs[f.name]
        doc = iobj.textbox_document(spec)
        cur = QTextCursor(doc)
        cur.select(QTextCursor.SelectionType.Document)
        apply(cur)
        rich = iobj.rich_from_document(doc, spec)
        if rich == iobj.textbox_rich(spec):
            return
        self.remember()
        spec["rich"] = rich
        spec["text"] = iobj.rich_text(rich)
        self.autofit(f, spec)
        self.set_image(f, iobj.render_spec(spec))
        self.changed()

    def autofit(self, f: FloatObject, spec: dict) -> None:
        """"Resize shape to fit text": the box takes the height of its text."""
        if spec.get("kind") == "textbox" and spec.get("autofit") == "shape":
            spec["w"] = round(f.w)
            h = iobj.text_height(spec)
            f.h = float(h)
            spec["h"] = round(h)

    def update_spec(self, f: FloatObject, change, *, remember: bool = True) -> bool:
        """Change the spec of *f* with *change(spec)* (returns False for "nothing to do"), then redraw it."""
        spec = self.session.specs.get(f.name)
        if spec is None:
            return False
        if self.text_edit is not None and self._edit_target is f:
            self.finish_text_edit()
            spec = self.session.specs.get(f.name)
        before = copy.deepcopy(spec)
        if change(spec) is False or spec == before:
            return False
        after = copy.deepcopy(spec)
        spec.clear()
        spec.update(before)
        if remember:
            self.remember()
        spec.clear()
        spec.update(after)
        if spec.get("kind") in RESIZE_RERENDER:
            spec["w"], spec["h"] = round(f.w), round(f.h)
        self.autofit(f, spec)
        self.set_image(f, iobj.render_spec(spec))
        self.changed()
        return True

    def box_point_format(self, fmt: QTextCharFormat) -> QTextCharFormat:
        """*fmt* of the box editor with its size in points (for the ribbon)."""
        out = QTextCharFormat(fmt)
        px = fmt.font().pixelSize()
        if px > 0:
            out.setFontPointSize(round(px / self.z() * 72 / 96 * 2) / 2)
        return out

    def place_text_edit(self) -> None:
        if self.text_edit is not None:
            self.text_edit.setGeometry(self.rect(self._edit_target).toRect())

    # conversions
    def to_float(self, cur: QTextCursor, behind: bool) -> FloatObject | None:
        """Take the inline picture selected by *cur* out of the line and place it on the page."""
        r = self.inline_rect(cur)
        fmt = cur.charFormat().toImageFormat()
        name = fmt.name()
        entry = self.session.images.get(name)
        if r is None or entry is None:
            return None
        anchor = QTextCursor(cur)
        anchor.clearSelection()
        anchor.movePosition(QTextCursor.MoveOperation.StartOfBlock)
        z = self.z()
        top = self.editor.cursorRect(anchor).top()
        g = self.tab.page_geometry()
        img = self.image(name)
        spec = copy.deepcopy(self.session.specs.get(name))
        w = fmt.width() if fmt.width() > 0 else r.width() / z
        h = fmt.height() if fmt.height() > 0 else r.height() / z
        x, y = (r.left() - g["left"]) / z, (r.top() - top) / z
        cur.removeSelectedText()
        anchor.movePosition(QTextCursor.MoveOperation.StartOfBlock)
        f = self.add_float(img, spec, anchor=anchor, x=x, y=y, w=w, h=h, behind=behind, blob=entry.blob,
                           filename=entry.filename)
        new = self.session.images[f.name]
        new.title, new.descr, new.orig_blob, new.crop = entry.title, entry.descr, entry.orig_blob, entry.crop
        new.fx, new.fx_src, new.fx_size, new.fx_offset = entry.fx, entry.fx_src, entry.fx_size, entry.fx_offset
        self.inline_sel = None
        self.tab.statusMessage.emit(tr("Hình đã nổi trên trang: kéo để di chuyển."))
        return f

    def to_inline(self, f: FloatObject) -> None:
        """Put a floating object back in the line of text, at the start of its paragraph."""
        self.remember()
        entry = self.session.images.get(f.name)
        img = self.image(f.name)
        cur = QTextCursor(f.anchor)
        cur.movePosition(QTextCursor.MoveOperation.StartOfBlock)
        name = f"{NEW_IMG_PREFIX}{self.session.next_id()}"
        new = ImageEntry(entry.blob, entry.filename, None, f.w, f.h)
        new.title, new.descr, new.orig_blob, new.crop = entry.title, entry.descr, entry.orig_blob, entry.crop
        new.fx, new.fx_src, new.fx_size, new.fx_offset = entry.fx, entry.fx_src, entry.fx_size, entry.fx_offset
        self.session.images[name] = new
        if f.name in self.session.specs:
            self.session.specs[name] = self.session.specs[f.name]
        self.tab.data.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), img)
        from PySide6.QtGui import QTextImageFormat

        fmt = QTextImageFormat()
        fmt.setName(name)
        fmt.setWidth(min(f.w, self.session.page.body_width_px))
        fmt.setHeight(f.h * fmt.width() / f.w if f.w else f.h)
        cur.insertImage(fmt)
        self.floats.remove(f)
        self.sel = None
        self.changed()
        self.tab.object_selection_changed()
        self.tab.statusMessage.emit(tr("Hình đã về cùng dòng chữ."))

    def settings(self, f: FloatObject | None = None, start: str = "size") -> None:
        """Advanced settings of a floating object (size, position, wrap, rotation, fill & line, text box,
        alternative text)."""
        from minioffice.modules.writer.shape_advanced import ShapeAdvancedDialog

        f = f or self.sel
        if f is None:
            return
        if self.text_edit is not None:
            self.finish_text_edit()
        spec = self.session.specs.get(f.name)
        work = copy.deepcopy(spec) if spec is not None else None
        entry = self.session.images.get(f.name)
        dlg = ShapeAdvancedDialog(f, work, copy.copy(entry) if entry is not None else None, self.tab, start=start)
        if not dlg.exec():
            return
        self.remember()
        old_entry = entry
        dlg.apply()
        if spec is not None:
            spec.clear()
            spec.update(work)
            if spec.get("kind") in RESIZE_RERENDER:
                spec["w"], spec["h"] = round(f.w), round(f.h)
            self.autofit(f, spec)
            self.set_image(f, iobj.render_spec(spec))
        if old_entry is not None and dlg.entry is not None:
            cur = self.session.images.get(f.name)
            if cur is not None:
                self.session.images[f.name] = dataclasses.replace(cur, title=dlg.entry.title, descr=dlg.entry.descr)
        self.changed()
        if dlg.wrap() == "inline":
            self.to_inline(f)
        self.tab.object_selection_changed()

    # ----------------------------------------------------------------- crop
    def crop_target(self) -> tuple[str, object] | None:
        if self.sel is not None:
            if self.sel.name in self.session.specs:
                return None
            return "float", self.sel
        sel = self.tab.selected_picture()
        if sel is None or sel[1] in self.session.specs:
            return None
        return "inline", sel[0]

    def _orig(self, name: str) -> tuple[QImage, QRectF]:
        entry = self.session.images[name]
        if entry.orig_blob:
            img = QImage.fromData(entry.orig_blob)
            if not img.isNull():
                x, y, w, h = entry.crop or (0, 0, img.width(), img.height())
                return img, QRectF(x, y, w, h)
        img = self.image(name)
        return img, QRectF(0, 0, img.width(), img.height())

    def start_crop(self) -> bool:
        target = self.crop_target()
        if target is None:
            return False
        kind, obj = target
        if kind == "float":
            if obj.rot % 360:
                self.tab.statusMessage.emit(tr("Hãy đưa góc xoay về 0° trước khi cắt ảnh."))
                return False
            name, frame = obj.name, self.rect(obj)
        else:
            name = obj.charFormat().toImageFormat().name()
            frame = self.inline_rect(obj)
            self.select_inline(obj)
        orig, rect = self._orig(name)
        if orig.isNull() or frame is None or rect.width() <= 0 or rect.height() <= 0:
            return False
        self.crop = {"kind": kind, "float": obj if kind == "float" else None, "cursor": obj if kind == "inline" else None,
                     "name": name, "orig": orig, "rect": rect, "frame": QRectF(frame), "frame0": QRectF(frame),
                     "sx": frame.width() / rect.width(), "sy": frame.height() / rect.height()}
        self.editor.viewport().setFocus()
        self.refresh()
        self.tab.statusMessage.emit(tr("Cắt ảnh: kéo các vạch đen để cắt, kéo ảnh để dời. Enter để áp dụng, Esc để hủy."))
        return True

    def _crop_drag(self, pt: QPointF) -> None:
        d, c = self.drag, self.crop
        fr, cr = QRectF(d.rect), QRectF(d.crop)
        sx, sy = c["sx"], c["sy"]
        ow, oh = c["orig"].width(), c["orig"].height()
        delta = pt - d.start
        key = d.handle
        if "w" in key:
            dx = min(max(delta.x() / sx, -cr.left()), cr.width() - 4)
            cr.setLeft(cr.left() + dx)
            fr.setLeft(fr.left() + dx * sx)
        if "e" in key:
            dx = max(min(delta.x() / sx, ow - cr.right()), 4 - cr.width())
            cr.setRight(cr.right() + dx)
            fr.setRight(fr.right() + dx * sx)
        if key[0] == "n":
            dy = min(max(delta.y() / sy, -cr.top()), cr.height() - 4)
            cr.setTop(cr.top() + dy)
            fr.setTop(fr.top() + dy * sy)
        if key[0] == "s":
            dy = max(min(delta.y() / sy, oh - cr.bottom()), 4 - cr.height())
            cr.setBottom(cr.bottom() + dy)
            fr.setBottom(fr.bottom() + dy * sy)
        c["rect"], c["frame"] = cr, fr

    def cancel_crop(self) -> None:
        self.crop = None
        self.drag = None
        self.refresh()
        self.tab.statusMessage.emit(tr("Đã hủy cắt ảnh"))

    def apply_crop(self) -> None:
        c, self.crop = self.crop, None
        self.drag = None
        if c is None:
            return
        rect = c["rect"].toAlignedRect().intersected(c["orig"].rect())
        out = c["orig"].copy(rect)
        z = self.z()
        w, h = c["frame"].width() / z, c["frame"].height() / z
        self._store_crop(c["kind"], c["float"] or c["cursor"], c["name"], c["orig"], out, w, h,
                         (rect.x(), rect.y(), rect.width(), rect.height()),
                         (c["frame"].left() - c["frame0"].left()) / z, (c["frame"].top() - c["frame0"].top()) / z)
        self.tab.statusMessage.emit(tr("Đã cắt ảnh (có thể cắt lại để lấy lại phần đã bỏ cho tới khi đóng file)"))

    def _store_crop(self, kind: str, obj, name: str, orig: QImage, out: QImage, w: float, h: float, crop, dx=0.0,
                    dy=0.0) -> None:
        from minioffice.modules.writer.docx_writer import _image_png_bytes

        entry = self.session.images[name]
        orig_blob = entry.orig_blob or entry.blob
        if QImage.fromData(orig_blob).isNull():
            orig_blob = _image_png_bytes(orig)
        if kind == "float":
            f = obj
            self.remember()
            f.x += dx
            f.y += dy
            f.w, f.h = w, h
            self.set_image(f, out)
            new = self.session.images[f.name]
            new.orig_blob, new.crop = orig_blob, crop
            stem = (entry.filename or "image").rsplit(".", 1)[0]
            new.filename = f"{stem}.png"
            self.changed()
        else:
            cur = obj
            stem = (entry.filename or "image").rsplit(".", 1)[0]
            new_name = self.tab._put_picture(cur, out, w, h, filename=f"{stem}.png")
            new = self.session.images[new_name]
            new.orig_blob, new.crop = orig_blob, crop
            self.select_inline(cur)
            self.tab.data.qdoc.setModified(True)

    def crop_fill_fit(self, mode: str) -> bool:
        """Fill: the picture covers its frame (the overflow is cropped). Fit: the whole picture inside the frame."""
        target = self.crop_target()
        if target is None:
            return False
        kind, obj = target
        if kind == "float":
            name, w, h = obj.name, obj.w, obj.h
        else:
            fmt = obj.charFormat().toImageFormat()
            name = fmt.name()
            w, h = fmt.width(), fmt.height()
        orig, _rect = self._orig(name)
        if orig.isNull() or w <= 0 or h <= 0:
            return False
        aspect = w / h
        ow, oh = orig.width(), orig.height()
        if mode == "fill":
            if ow / oh > aspect:
                cw, ch = oh * aspect, oh
            else:
                cw, ch = ow, ow / aspect
            rect = QRectF((ow - cw) / 2, (oh - ch) / 2, cw, ch).toAlignedRect().intersected(orig.rect())
            out = orig.copy(rect)
            crop = (rect.x(), rect.y(), rect.width(), rect.height())
        else:
            if ow / oh > aspect:
                cw, ch = ow, ow / aspect
            else:
                cw, ch = oh * aspect, oh
            out = QImage(max(1, round(cw)), max(1, round(ch)), QImage.Format.Format_ARGB32_Premultiplied)
            out.fill(Qt.GlobalColor.transparent)
            p = QPainter(out)
            p.drawImage(QPointF((cw - ow) / 2, (ch - oh) / 2), orig)
            p.end()
            crop = None
        self._store_crop(kind, obj, name, orig, out, w, h, crop)
        self.tab.statusMessage.emit(tr("Ảnh đã lấp đầy khung") if mode == "fill" else tr("Ảnh đã vừa khít khung"))
        return True


# ---------------------------------------------------------------- tables
class TableTools:
    """Table column markers (ruler), move handle (top-left) and resize handle (bottom-right)."""

    def __init__(self, layer: ObjectLayer) -> None:
        self.layer = layer

    @property
    def tab(self):
        return self.layer.tab

    def table(self):
        return user_table(self.tab.editor.textCursor())

    def _edge(self, table) -> float:
        fmt = table.format()
        return (fmt.cellPadding() + fmt.border()) * self.tab.zoom

    def boundaries(self, table) -> list[float]:
        """Viewport x of the left edge of every column, then of the right edge of the table."""
        lay = self.tab.data.qdoc.documentLayout()
        hs = self.tab.editor.horizontalScrollBar().value()
        edge = self._edge(table)
        out: list[float | None] = [None] * table.columns()
        last_right = None
        for r in range(table.rows()):
            for c in range(table.columns()):
                cell = table.cellAt(r, c)
                if out[c] is None and cell.column() == c:
                    br = lay.blockBoundingRect(cell.firstCursorPosition().block())
                    out[c] = br.left() - edge - hs
                    if c + cell.columnSpan() == table.columns():
                        right = br.right() + edge - hs
                        last_right = right if last_right is None else max(last_right, right)
        if any(v is None for v in out) or last_right is None:
            return []
        return [float(v) for v in out] + [float(last_right)]

    def rect(self, table) -> QRectF | None:
        xs = self.boundaries(table)
        if not xs:
            return None
        ed = self.tab.editor
        edge = self._edge(table)
        top = ed.cursorRect(table.firstCursorPosition()).top() - edge
        bottom = ed.cursorRect(table.lastCursorPosition()).bottom() + edge
        return QRectF(xs[0], top, xs[-1] - xs[0], bottom - top)

    def cell_rect(self, table, row: int, col: int) -> QRectF | None:
        from minioffice.modules.writer.table_ui import cell_rect_in

        return cell_rect_in(self, table, row, col)

    def paint_gridlines(self, p: QPainter, offset: QPointF) -> None:
        """Dotted lines around every cell of every visible table ("View gridlines"; never printed)."""
        from PySide6.QtGui import QTextTable

        ed = self.tab.editor
        vis = QRectF(ed.viewport().rect())
        vs = ed.verticalScrollBar().value()
        lay = self.tab.data.qdoc.documentLayout()
        p.save()
        p.setPen(QPen(QColor("#7FA7E0"), 1, Qt.PenStyle.DotLine))
        p.setBrush(Qt.BrushStyle.NoBrush)
        stack = list(self.tab.data.qdoc.rootFrame().childFrames())
        while stack:
            fr = stack.pop()
            stack.extend(fr.childFrames())
            if not isinstance(fr, QTextTable):
                continue
            box = lay.frameBoundingRect(fr).translated(0, -vs)
            if not box.intersects(vis):
                continue
            seen = set()
            for r in range(fr.rows()):
                for c in range(fr.columns()):
                    cell = fr.cellAt(r, c)
                    key = (cell.row(), cell.column())
                    if key in seen:
                        continue
                    seen.add(key)
                    rect = self.cell_rect(fr, *key)
                    if rect is not None and rect.intersects(vis):
                        p.drawRect(rect.translated(offset))
        p.restore()

    def handles(self, table) -> tuple[QRectF, QRectF] | None:
        r = self.rect(table)
        if r is None:
            return None
        move = QRectF(r.left() - 15, r.top() - 15, 12, 12)
        size = QRectF(r.right() + 2, r.bottom() + 2, 9, 9)
        return move, size

    def paint(self, p: QPainter, offset: QPointF) -> None:
        table = self.table()
        if table is None:
            return
        hs = self.handles(table)
        if hs is None:
            return
        move, size = (h.translated(offset) for h in hs)
        p.save()
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setPen(QPen(QColor("#7A8699"), 1))
        p.setBrush(QColor("#FFFFFF"))
        p.drawRect(move)
        c = move.center()
        p.setPen(QPen(QColor("#4A5568"), 1))
        for dx, dy in ((1, 0), (-1, 0), (0, 1), (0, -1)):
            tip = c + QPointF(dx * 5, dy * 5)
            p.drawLine(c, tip)
            p.drawLine(tip, tip + QPointF(-dx * 2 + dy * 2, -dy * 2 + dx * 2))
            p.drawLine(tip, tip + QPointF(-dx * 2 - dy * 2, -dy * 2 - dx * 2))
        p.setPen(QPen(QColor("#7A8699"), 1))
        p.setBrush(QColor("#FFFFFF"))
        p.drawRect(size)
        d = self.layer.drag
        if d is not None and d.kind == "tresize" and d.rect is not None and self.layer.preview is not None:
            p.setPen(QPen(QColor("#4A7CC9"), 1, Qt.PenStyle.DashLine))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRect(self.layer.preview.translated(offset))
        if d is not None and d.kind == "tmove" and self.layer.preview is not None:
            p.setPen(QPen(QColor("#4A7CC9"), 2))
            r = self.layer.preview.translated(offset)
            p.drawLine(r.topLeft(), r.topRight())
        p.restore()

    def hit(self, pt: QPointF) -> str | None:
        table = self.table()
        if table is None:
            return None
        hs = self.handles(table)
        if hs is None:
            return None
        if hs[0].adjusted(-2, -2, 2, 2).contains(pt):
            return "tmove"
        if hs[1].adjusted(-2, -2, 2, 2).contains(pt):
            return "tresize"
        return None

    # ---- operations
    def set_widths(self, table, widths_px: list[float], keep_width: bool = False) -> None:
        """Give *table* these column widths (96-DPI px); its width follows their sum unless *keep_width*."""
        from PySide6.QtGui import QTextLength

        from minioffice.modules.writer.tables import PROP_TBL_EDITED

        widths = [max(12.0, w) for w in widths_px]
        total = sum(widths)
        z = self.tab.zoom
        doc = self.tab.data.qdoc
        fr = doc.rootFrame().frameFormat()
        body = (doc.textWidth() - fr.leftMargin() * z - fr.rightMargin() * z) / z if doc.textWidth() > 0 \
            else self.tab.data.session.page.body_width_px   # what 100 % means in the editor
        fmt = table.format()
        if keep_width and fmt.width().type() == QTextLength.Type.PercentageLength:
            fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.PercentageLength, 100 * w / total)
                                           for w in widths])
        elif fmt.width().type() == QTextLength.Type.FixedLength or total > body + 1:
            fmt.setWidth(QTextLength(QTextLength.Type.FixedLength, total))
            fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.FixedLength, w) for w in widths])
        else:
            fmt.setWidth(QTextLength(QTextLength.Type.PercentageLength, min(100.0, 100 * total / body)))
            fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.PercentageLength, 100 * w / total)
                                           for w in widths])
        fmt.setProperty(PROP_TBL_EDITED, True)
        table.setFormat(fmt)

    def move_boundary(self, index: int, x: float) -> bool:
        """Move column boundary *index* (0 = left edge ... n = right edge) to viewport x."""
        table = self.table()
        if table is None:
            return False
        xs = self.boundaries(table)
        if not xs or not 0 < index < len(xs):
            return False
        z = self.tab.zoom
        widths = [(xs[i + 1] - xs[i]) / z for i in range(len(xs) - 1)]
        d = (x - xs[index]) / z
        if index == len(xs) - 1:
            widths[-1] = max(12.0, widths[-1] + d)
        else:
            d = max(12.0 - widths[index - 1], min(d, widths[index] - 12.0))
            widths[index - 1] += d
            widths[index] -= d
        self.set_widths(table, widths, keep_width=index < len(xs) - 1)
        return True

    def scale(self, new_width_px: float) -> None:
        table = self.table()
        xs = self.boundaries(table) if table is not None else []
        if not xs:
            return
        z = self.tab.zoom
        old = (xs[-1] - xs[0]) / z
        f = max(0.1, new_width_px / old) if old else 1.0
        self.set_widths(table, [(xs[i + 1] - xs[i]) / z * f for i in range(len(xs) - 1)])

    def select_table(self) -> None:
        from minioffice.modules.writer import tables as wtables

        table = self.table()
        if table is not None:
            self.tab.editor.setTextCursor(wtables.select(table, self.tab.editor.textCursor(), "table"))

    def move_to(self, pt: QPointF) -> bool:
        """Move the table at the caret to the paragraph under viewport point *pt*."""
        table = self.table()
        if table is None:
            return False
        ed = self.tab.editor
        target = ed.cursorForPosition(pt.toPoint())
        start, end = table.firstPosition() - 1, table.lastPosition() + 1
        if start <= target.position() <= end or target.currentTable() is not None:
            return False
        doc = self.tab.data.qdoc
        sel = QTextCursor(doc)
        sel.setPosition(start)
        sel.setPosition(min(end, doc.characterCount() - 1), QTextCursor.MoveMode.KeepAnchor)
        target.movePosition(QTextCursor.MoveOperation.StartOfBlock)
        frag = sel.selection()
        sel.beginEditBlock()
        pos = target.position()
        length = sel.selectionEnd() - sel.selectionStart()
        sel.removeSelectedText()
        if pos > start:
            pos -= length
        ins = QTextCursor(doc)
        ins.setPosition(max(0, min(pos, doc.characterCount() - 1)))
        ins.insertFragment(frag)
        sel.endEditBlock()
        moved = ins.currentTable()
        if moved is None:
            probe = QTextCursor(doc)
            probe.setPosition(max(0, min(pos + 1, doc.characterCount() - 1)))
            moved = probe.currentTable()
        if moved is not None:
            ed.setTextCursor(moved.cellAt(0, 0).firstCursorPosition())
        return True
