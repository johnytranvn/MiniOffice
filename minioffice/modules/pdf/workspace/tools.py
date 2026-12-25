"""What the mouse does on a page: select text, choose and move objects, draw comments, crop, fill in forms.

This class only finds out what the user points at; changes to the document go through the controllers.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Any

import pymupdf
from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QPainter, QPainterPath, QPen, QPolygonF

from minioffice.i18n import tr
from minioffice.modules.pdf import annots, content, forms, outline, textedit, textsel

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.pdf.workspace.pdf_view import PdfView

Rect, Point = pymupdf.Rect, pymupdf.Point
MARKUP = ("highlight", "underline", "strikeout", "squiggly")
SHAPES = ("rect", "ellipse", "line", "arrow")
POLY = ("polygon", "polyline")
AREA = ("text", "link", "textnote", "redact", "crop", "sign", "snapshot")     # tools that ask for a rectangle
HANDLES = ((0, 0), (0.5, 0), (1, 0), (1, 0.5), (1, 1), (0.5, 1), (0, 1), (0, 0.5))
CURSORS = {"hand": Qt.CursorShape.OpenHandCursor, "edit_text": Qt.CursorShape.IBeamCursor, "note": Qt.CursorShape.PointingHandCursor, "stamp": Qt.CursorShape.PointingHandCursor,
           "image": Qt.CursorShape.PointingHandCursor}
TIPS = {
    "edit_text": tr("Nhấn vào dòng chữ cần sửa; giữ Ctrl và nhấn để sửa cả đoạn. Esc để thoát."), "text": tr("Nhấn hoặc kéo một khung rồi gõ chữ. Esc để thoát."),
    "link": tr("Kéo một khung cho liên kết. Esc để thoát."), "object": tr("Nhấn vào hình ảnh hoặc đối tượng để chọn, kéo để di chuyển, kéo ô vuông để đổi cỡ. Esc để thoát."),
    "crop": tr("Kéo khung phần giữ lại, nhấn Enter để cắt trang, Esc để bỏ."), "redact": tr("Kéo qua chữ hoặc kéo khung để đánh dấu, sau đó chọn Áp dụng xóa. Esc để thoát."),
    "note": tr("Nhấn vào chỗ cần đặt ghi chú. Esc để thoát."), "textnote": tr("Nhấn hoặc kéo một khung rồi gõ chú thích. Esc để thoát."), "stamp": tr("Nhấn vào chỗ cần đóng dấu. Esc để thoát."),
    "image": tr("Nhấn vào chỗ đặt ảnh, hoặc kéo một khung. Esc để thoát."), "ink": tr("Giữ chuột và vẽ. Esc để thoát."), "polygon": tr("Nhấn từng đỉnh, nhấn đúp để kết thúc. Esc để bỏ."),
    "polyline": tr("Nhấn từng đỉnh, nhấn đúp để kết thúc. Esc để bỏ."), "sign": tr("Kéo khung nơi hiện chữ ký. Esc để bỏ."), "field": tr("Nhấn để chọn trường, kéo để di chuyển, nhấn đúp để sửa thuộc tính. Esc để thoát."),
    "new_field": tr("Nhấn hoặc kéo một khung để đặt trường. Esc để thoát."), "snapshot": tr("Kéo khung cần chụp; ảnh được chép vào bộ nhớ tạm."),
}


@dataclass
class Selection:
    """The chosen objects of one page. ``kind``: "", "object", "annot", "field" or "link"; ``ids``: object numbers (position for "object")."""

    kind: str = ""
    page: int = -1
    ids: list[int] = field(default_factory=list)


class Tools:
    def __init__(self, view: "PdfView") -> None:
        self.view = view
        self.tab = view.tab
        self.name = "select"
        self.option: Any = None               # shape, stamp, picture or kind of field, depending on the tool
        self.sticky = False
        self.sel = Selection()
        self.text_from: tuple[int, int] | None = None
        self.text_to: tuple[int, int] | None = None
        self.editor: Any = None
        self.crop: tuple[int, Rect] | None = None
        self.points: list[Point] = []
        self.points_page = -1
        self.stroke: list[Point] = []
        self.hover: tuple[int, Rect] | None = None
        self.mouse = QPointF()
        self._drag: dict[str, Any] | None = None
        self._cache: dict[tuple[str, int], Any] = {}

    # ------------------------------------------------------------- what
    def forget(self, pages: list[int] | None = None) -> None:
        self._cache = {} if pages is None else {k: v for k, v in self._cache.items() if k[1] not in pages}

    def _get(self, kind: str, i: int) -> Any:
        key = (kind, i)
        if key not in self._cache:
            doc = self.view.doc
            read = {"object": content.objects, "annot": annots.on_page, "field": forms.on_page, "link": lambda d, n: outline.links(d[n]), "line": textedit.lines, "para": textedit.paragraphs}[kind]
            try:
                self._cache[key] = read(doc, i)
            except Exception:  # noqa: BLE001 - damaged page
                self._cache[key] = []
        return self._cache[key]

    def objects(self, i: int) -> list[content.Placed]:
        return self._get("object", i)

    def annots(self, i: int) -> list[annots.Info]:
        return self._get("annot", i)

    def fields(self, i: int) -> list[forms.Field]:
        return self._get("field", i)

    # ------------------------------------------------------------ tools
    def use(self, name: str, option: Any = None, sticky: bool = False) -> None:
        """Choose a tool; *sticky* keeps it after it was used once."""
        self.finish_editor()
        self.name, self.option, self.sticky = name, option, sticky
        self._drag, self.points, self.stroke, self.hover = None, [], [], None
        if name != "crop":
            self.crop = None
        if name not in ("select", "object", "field"):
            self.clear()
        self.view.viewport().setCursor(CURSORS.get(name, Qt.CursorShape.ArrowCursor if name in ("select", "object", "field") else Qt.CursorShape.CrossCursor))
        self.tab.tool_changed(TIPS.get(name, ""))
        self.view.viewport().update()

    def _done(self) -> None:
        if not self.sticky:
            self.use("select")

    # -------------------------------------------------------- selection
    def select(self, kind: str, page: int = -1, ids: list[int] | None = None) -> None:
        new = Selection(kind, page, list(ids or [])) if ids else Selection()
        if new != self.sel or self.text_from is not None:
            self.sel = new
            self.text_from = self.text_to = None
            self.tab.selection_changed()
        self.view.viewport().update()

    def clear(self) -> None:
        self.select("")

    def items(self) -> list[Any]:
        """The chosen things themselves (they are read again after each change)."""
        s = self.sel
        if s.kind == "object":
            objs = self.objects(s.page)
            return [objs[k] for k in s.ids if k < len(objs)]
        if s.kind in ("annot", "field"):
            return [x for x in self._get(s.kind, s.page) if x.xref in s.ids]
        if s.kind == "link":
            return [x for x in self._get("link", s.page) if x["xref"] in s.ids]
        return []

    @staticmethod
    def rect_of(item: Any) -> Rect:
        return Rect(item["from"] if isinstance(item, dict) else item.rect)

    def recheck(self) -> None:
        """After a change of the document: things that are gone are no longer selected."""
        if self.sel.kind and (self.sel.page >= self.view.doc.page_count or not self.items()):
            self.sel = Selection()
        if self.text_from is not None and max(self.text_from[0], self.text_to[0]) >= self.view.doc.page_count:
            self.text_from = self.text_to = None

    # ------------------------------------------------------------- text
    def text_parts(self) -> list[tuple[int, int, int]]:
        """The selected text as (page, first letter, last letter + 1)."""
        if self.text_from is None or self.text_to is None or self.text_from == self.text_to:
            return []
        (pa, a), (pb, b) = sorted((self.text_from, self.text_to))
        if pa == pb:
            return [(pa, a, b)]
        return [(i, a if i == pa else 0, b if i == pb else len(self.view.text(i))) for i in range(pa, pb + 1)]

    def selected_text(self) -> str:
        return "\n".join(self.view.text(i).text[a:b].strip("\n") for i, a, b in self.text_parts())

    def text_rects(self) -> list[tuple[int, list[Rect]]]:
        return [(i, textsel.rects(self.view.text(i), a, b)) for i, a, b in self.text_parts()]

    def select_text(self, start: tuple[int, int], end: tuple[int, int]) -> None:
        self.sel = Selection()
        self.text_from, self.text_to = start, end
        self.tab.selection_changed()
        self.view.viewport().update()

    def select_all(self) -> None:
        if self.name == "object" or self.sel.kind == "object":
            i = self.view.current_page()
            self.select("object", i, list(range(len(self.objects(i)))))
        elif self.name == "field":
            i = self.view.current_page()
            self.select("field", i, [f.xref for f in self.fields(i)])
        else:
            n = self.view.doc.page_count - 1
            self.select_text((0, 0), (n, len(self.view.text(n))))

    # ------------------------------------------------------- hit testing
    def _under(self, q: QPointF) -> tuple[str, int, Any]:
        """(kind, page, thing) under the mouse for the present tool; ("", page, None) for nothing."""
        i = self.view.page_at(q)
        if i < 0:
            return "", -1, None
        p = self.view.from_window(i, q)
        fld = next((f for f in reversed(self.fields(i)) if (f.rect + (-1, -1, 1, 1)).contains(p)), None)
        if self.name == "field":
            return ("field", i, fld) if fld else ("", i, None)
        hit = [a for a in self.annots(i) if not a.reply_to and (a.rect + (-2, -2, 2, 2)).contains(p)]
        note = min(reversed(hit), key=lambda a: a.rect.get_area()) if hit else None
        if note is not None:
            return "annot", i, note
        if fld is not None and self.name != "object":
            return "field", i, fld
        if self.name != "object":
            link = next((x for x in self._get("link", i) if Rect(x["from"]).contains(p)), None)
            if link is not None:
                return "link", i, link
        objs = self.objects(i) if self.name == "object" else [o for o in self.objects(i) if o.tag in ("text", "image")]
        o = content.at([o for o in objs if o.tag != "ocr"], p)
        return ("object", i, o) if o is not None else ("", i, None)

    def _boxes(self) -> list[QRectF]:
        return [self.view.rect_in_window(self.sel.page, self.rect_of(x)) for x in self.items()]

    def _frame(self) -> QRectF:
        out = QRectF()
        for b in self._boxes():
            out = out.united(b)
        return out

    def resizable(self) -> bool:
        x = self.items()
        if len(x) != 1 or self.tab.read_only:
            return False
        return self.sel.kind in ("object", "link") or self.sel.kind == "field" and self.name == "field" or self.sel.kind == "annot" and x[0].type in annots.RESIZABLE

    def movable(self) -> bool:
        if self.tab.read_only or not self.sel.kind:
            return False
        if self.sel.kind == "field":
            return self.name == "field"
        return self.sel.kind != "annot" or all(a.type in annots.MOVABLE for a in self.items())

    def _handle(self, q: QPointF) -> int:
        if not self.resizable():
            return -1
        r = self._frame()
        for k, (x, y) in enumerate(HANDLES):
            c = QPointF(r.x() + r.width() * x, r.y() + r.height() * y)
            if abs(c.x() - q.x()) <= 6 and abs(c.y() - q.y()) <= 6:
                return k
        return -1

    # ------------------------------------------------------------ mouse
    def press(self, e: Any) -> None:
        q = e.position()
        self.finish_editor()
        if e.button() == Qt.MouseButton.MiddleButton or e.button() == Qt.MouseButton.LeftButton and self.name == "hand":
            i, p = self.view.page_at(q), None
            if i >= 0 and e.button() == Qt.MouseButton.LeftButton:
                kind, i, thing = self._under(q)
                p = (kind, i, thing) if kind in ("link", "field") else None
            self._drag = {"do": "pan", "q": q, "from": self.view.offset(), "hit": p, "moved": False}
            self.view.viewport().setCursor(Qt.CursorShape.ClosedHandCursor)
            return
        if e.button() != Qt.MouseButton.LeftButton:
            return
        name, i = self.name, self.view.page_at(q)
        if name in ("select", "object", "field"):
            self._press_select(e, q)
        elif i < 0:
            return
        elif name == "edit_text":
            self.tab.ctl.edit.text_at(i, self.view.from_window(i, q), bool(e.modifiers() & Qt.KeyboardModifier.ControlModifier))
        elif name in MARKUP or name == "redact" and textsel.over(self.view.text(i), self.view.from_window(i, q)):
            self._start_text(i, q)
        elif name == "ink":
            self.stroke = [self.view.from_window(i, q)]
            self._drag = {"do": "ink", "page": i}
        elif name in POLY:
            if self.points and self.points_page != i:
                self.points = []
            self.points_page = i
            self.points.append(self.view.from_window(i, q))
        elif name == "note":
            self.tab.ctl.annot.place_note(i, self.view.from_window(i, q))
            self._done()
        elif name == "stamp":
            self.tab.ctl.annot.place_stamp(i, self.view.from_window(i, q))
            self._done()
        else:
            self._drag = {"do": "area", "page": i, "q": q, "to": q}
        self.view.viewport().update()

    def _start_text(self, i: int, q: QPointF) -> None:
        at = textsel.nearest(self.view.text(i), self.view.from_window(i, q))
        self.sel = Selection()
        self.text_from = self.text_to = (i, at)
        self._drag = {"do": "text", "q": q}

    def _press_select(self, e: Any, q: QPointF) -> None:
        k = self._handle(q)
        if k >= 0:
            self._drag = {"do": "resize", "handle": k, "q": q, "rect": self._frame(), "new": self._frame()}
            return
        kind, i, thing = self._under(q)
        many = bool(e.modifiers() & (Qt.KeyboardModifier.ShiftModifier | Qt.KeyboardModifier.ControlModifier))
        ident = thing["xref"] if isinstance(thing, dict) else thing.index if kind == "object" else thing.xref if thing is not None else 0
        if kind == "link" and self.name == "select" and not e.modifiers():
            self._drag = {"do": "click", "hit": (kind, i, thing), "q": q}
            return
        if kind == "field" and self.name == "select":
            self._drag = {"do": "click", "hit": (kind, i, thing), "q": q}
            return
        if kind == "object" and self.name == "select" and textsel.over(self.view.text(i), self.view.from_window(i, q)) and not (self.sel.kind == "object" and ident in self.sel.ids):
            self._start_text(i, q)                           # a click chooses the box, a drag its text
            self._drag["hit"] = (kind, i, [ident])
            return
        if kind:
            if many and self.sel.kind == kind and self.sel.page == i:
                ids = [x for x in self.sel.ids if x != ident] if ident in self.sel.ids else [*self.sel.ids, ident]
                self.select(kind, i, ids)
            elif not (self.sel.kind == kind and self.sel.page == i and ident in self.sel.ids):
                self.select(kind, i, [ident])
            if self.movable():
                self._drag = {"do": "move", "q": q, "by": QPointF()}
            return
        if self.name == "select":
            j = i if i >= 0 else self.view.page_at(q, near=True)
            if e.modifiers() & Qt.KeyboardModifier.ShiftModifier and self.text_from is not None and j >= 0:
                self.select_text(self.text_from, (j, textsel.nearest(self.view.text(j), self.view.from_window(j, q))))
                return
            had = self.sel.kind or self.text_parts()
            if j >= 0:
                self._start_text(j, q)
            if had:
                self.tab.selection_changed()
        else:
            self.clear()
            if i >= 0:
                self._drag = {"do": "band", "page": i, "q": q, "to": q}

    def move(self, e: Any) -> None:
        q = e.position()
        self.mouse = q
        d = self._drag
        if d is None:
            self._hover(q)
            if self.points:
                self.view.viewport().update()
            return
        do = d["do"]
        if do == "pan":
            v = q - d["q"]
            d["moved"] = d["moved"] or v.manhattanLength() > 4
            self.view.horizontalScrollBar().setValue(int(d["from"].x() - v.x()))
            self.view.verticalScrollBar().setValue(int(d["from"].y() - v.y()))
            return
        if do == "text":
            j = self.view.page_at(q, near=True)
            if j >= 0:
                self.text_to = (j, textsel.nearest(self.view.text(j), self.view.from_window(j, q)))
        elif do == "ink":
            p = self.view.from_window(d["page"], q)
            if abs(p.x - self.stroke[-1].x) + abs(p.y - self.stroke[-1].y) > 0.8:
                self.stroke.append(p)
        elif do in ("area", "band"):
            d["to"] = q
        elif do == "move":
            by = q - d["q"]
            if by.manhattanLength() > 3 or not d["by"].isNull():
                if e.modifiers() & Qt.KeyboardModifier.ShiftModifier:
                    by = QPointF(by.x(), 0) if abs(by.x()) > abs(by.y()) else QPointF(0, by.y())
                d["by"] = by
        elif do == "resize":
            d["new"] = self._resized(d, q, bool(e.modifiers() & Qt.KeyboardModifier.ShiftModifier))
        self._scroll_along(q)
        self.view.viewport().update()

    def _scroll_along(self, q: QPointF) -> None:
        """Dragging near the edge scrolls."""
        h = self.view.viewport().height()
        d = -20 if q.y() < 8 else 20 if q.y() > h - 8 else 0
        if d and self._drag and self._drag["do"] in ("text",):
            self.view.verticalScrollBar().setValue(self.view.verticalScrollBar().value() + d)

    def _resized(self, d: dict, q: QPointF, free: bool) -> QRectF:
        r, (hx, hy) = QRectF(d["rect"]), HANDLES[d["handle"]]
        v = q - d["q"]
        x0, y0, x1, y1 = r.left(), r.top(), r.right(), r.bottom()
        if hx == 0:
            x0 = min(x1 - 6, x0 + v.x())
        elif hx == 1:
            x1 = max(x0 + 6, x1 + v.x())
        if hy == 0:
            y0 = min(y1 - 6, y0 + v.y())
        elif hy == 1:
            y1 = max(y0 + 6, y1 + v.y())
        item = self.items()[0]
        keep = self.sel.kind == "object" and item.tag != "text" or self.sel.kind == "annot" and item.type == pymupdf.PDF_ANNOT_STAMP
        if keep != free and hx != 0.5 and hy != 0.5 and r.width() and r.height():        # corners keep the proportions of pictures
            k = max((x1 - x0) / r.width(), (y1 - y0) / r.height())
            w, h = r.width() * k, r.height() * k
            x0, x1 = (x1 - w, x1) if hx == 0 else (x0, x0 + w)
            y0, y1 = (y1 - h, y1) if hy == 0 else (y0, y0 + h)
        return QRectF(x0, y0, x1 - x0, y1 - y0)

    def _hover(self, q: QPointF) -> None:
        vp = self.view.viewport()
        if self.name == "edit_text":
            i = self.view.page_at(q)
            got = None
            if i >= 0:
                p = self.view.from_window(i, q)
                got = next(((i, x.rect) for x in self._get("line", i) if (x.rect + (-1, -1, 1, 1)).contains(p)), None)
            if got != self.hover:
                self.hover = got
                vp.update()
            return
        if self.name not in ("select", "object", "field", "hand"):
            return
        k = self._handle(q)
        if k >= 0:
            vp.setCursor((Qt.CursorShape.SizeFDiagCursor, Qt.CursorShape.SizeVerCursor, Qt.CursorShape.SizeBDiagCursor, Qt.CursorShape.SizeHorCursor)[k % 4])
            return
        kind, i, thing = self._under(q)
        if self.name == "hand":
            vp.setCursor(Qt.CursorShape.PointingHandCursor if kind in ("link", "field") else Qt.CursorShape.OpenHandCursor)
            return
        shape = Qt.CursorShape.ArrowCursor
        if kind == "field" and self.name == "select":
            shape = Qt.CursorShape.IBeamCursor if thing.kind == "text" else Qt.CursorShape.PointingHandCursor
        elif kind == "link":
            shape = Qt.CursorShape.PointingHandCursor
        elif kind:
            shape = Qt.CursorShape.SizeAllCursor if self.sel.kind == kind and self.movable() else Qt.CursorShape.PointingHandCursor
        elif self.name == "select" and i >= 0 and textsel.over(self.view.text(i), self.view.from_window(i, q)):
            shape = Qt.CursorShape.IBeamCursor
        vp.setCursor(shape)
        tip = ""
        if kind == "annot":
            tip = f"{thing.name} - {thing.author}\n{thing.text}".strip(" -\n")
        elif kind == "link":
            tip = thing.get("uri") or (tr("Tới trang {n}", n=thing["page"] + 1) if thing.get("page", -1) >= 0 else "")
        elif kind == "field":
            tip = thing.label or thing.name
        vp.setToolTip(tip)

    def _page_rect(self, i: int, a: QPointF, b: QPointF) -> Rect:
        p, r = self.view.from_window(i, a), self.view.from_window(i, b)
        return Rect(min(p.x, r.x), min(p.y, r.y), max(p.x, r.x), max(p.y, r.y))

    def release(self, e: Any) -> None:
        d, self._drag = self._drag, None
        if d is None:
            return
        q, do, ctl = e.position(), d["do"], self.tab.ctl
        if do == "pan":
            self.view.viewport().setCursor(CURSORS.get(self.name, Qt.CursorShape.ArrowCursor))
            if d["hit"] and not d["moved"]:
                self._click(*d["hit"])
        elif do == "click":
            if (q - d["q"]).manhattanLength() < 6:
                self._click(*d["hit"])
        elif do == "text":
            self._text_done(d)
        elif do == "ink":
            pts, self.stroke = self.stroke, []
            if len(pts) > 1:
                ctl.annot.add_ink(d["page"], [(p.x, p.y) for p in pts])
        elif do == "area":
            self._area_done(d, q)
        elif do == "band":
            r = self._page_rect(d["page"], d["q"], q)
            kind = "field" if self.name == "field" else "object"
            got = [(x.xref if kind == "field" else x.index) for x in (self.fields(d["page"]) if kind == "field" else self.objects(d["page"])) if r.intersects(x.rect) and r.width > 2]
            self.select(kind, d["page"], got)
        elif do == "move" and not d["by"].isNull():
            i = self.sel.page
            a, b = self.view.from_window(i, QPointF(0, 0), False), self.view.from_window(i, d["by"], False)
            ctl.edit.move_by(b.x - a.x, b.y - a.y)
        elif do == "resize" and d["new"] != d["rect"]:
            i, n = self.sel.page, d["new"]
            a, b = self.view.from_window(i, n.topLeft(), False), self.view.from_window(i, n.bottomRight(), False)
            ctl.edit.set_rect(Rect(min(a.x, b.x), min(a.y, b.y), max(a.x, b.x), max(a.y, b.y)))
        self.view.viewport().update()

    def _text_done(self, d: dict) -> None:
        parts = self.text_parts()
        if self.name in MARKUP or self.name == "redact":
            if parts:
                rects = self.text_rects()
                self.text_from = self.text_to = None
                self.tab.ctl.annot.mark_text(self.name, rects) if self.name in MARKUP else self.tab.ctl.protect.mark(rects)
            return
        if not parts and d.get("hit"):
            self.select(*d["hit"])
            return
        if not parts:
            self.text_from = self.text_to = None
        self.tab.selection_changed()

    def _area_done(self, d: dict, q: QPointF) -> None:
        i, name, ctl = d["page"], self.name, self.tab.ctl
        tiny = (q - d["q"]).manhattanLength() < 8
        r = self._page_rect(i, d["q"], q)
        p = self.view.from_window(i, d["q"])
        if name in SHAPES:
            if not tiny:
                a, b = p, self.view.from_window(i, q)
                ctl.annot.add_shape(i, name, [a, b])
                self._done()
        elif name == "text":
            ctl.edit.new_text(i, p if tiny else r)
        elif name == "textnote":
            ctl.annot.new_text(i, p if tiny else r)
        elif name == "image":
            ctl.edit.place_image(i, p if tiny else r)
            self._done()
        elif name == "new_field":
            ctl.form.place(i, p if tiny else r)
            self._done()
        elif tiny:
            return
        elif name == "link":
            ctl.edit.new_link(i, r)
            self._done()
        elif name == "crop":
            self.crop = (i, r)
            self.tab.tool_changed(TIPS["crop"])
        elif name == "redact":
            ctl.protect.mark([(i, [r])])
        elif name == "sign":
            self.use("select")
            ctl.protect.sign_at(i, r)
        elif name == "snapshot":
            ctl.edit.snapshot(i, r)
            self._done()

    def _click(self, kind: str, i: int, thing: Any) -> None:
        if kind == "link":
            self.tab.ctl.view.follow(thing)
        else:
            self.tab.ctl.form.click(i, thing)

    def double(self, e: Any) -> None:
        if e.button() != Qt.MouseButton.LeftButton:
            return
        q = e.position()
        if self.name in POLY and self.points:
            pts, self.points = self.points, []
            if len(pts) > (2 if self.name == "polygon" else 1):
                self.tab.ctl.annot.add_shape(self.points_page, self.name, pts)
            self._done()
            return
        if self.name not in ("select", "object", "field"):
            return
        kind, i, thing = self._under(q)
        if kind == "annot":
            self.tab.ctl.annot.open(i, thing)
        elif kind == "object" and thing.tag == "text":
            self.select("object", i, [thing.index])
            self.tab.ctl.edit.edit_own_text()
        elif kind == "field" and self.name == "field":
            self.tab.ctl.form.properties()
        elif kind == "" and self.name == "select" and i >= 0:
            t = self.view.text(i)
            p = self.view.from_window(i, q)
            if textsel.over(t, p):
                a, b = textsel.word_at(t, textsel.nearest(t, p))
                self.select_text((i, a), (i, b))

    def context(self, e: Any) -> None:
        q = QPointF(e.pos())
        self.finish_editor()
        if self.name not in ("select", "object", "field", "hand"):
            self.use("select")
            return
        kind, i, thing = self._under(q)
        if kind:
            ident = thing["xref"] if isinstance(thing, dict) else thing.index if kind == "object" else thing.xref
            if not (self.sel.kind == kind and self.sel.page == i and ident in self.sel.ids):
                self.select(kind, i, [ident])
        elif not self.text_parts():
            self.clear()
        if i >= 0:
            self.view._set_current(i)
            self.tab.last_point = (i, self.view.from_window(i, q))
        self.tab.menus.page(kind, thing).exec(e.globalPos())

    def key(self, e: Any) -> bool:
        k = e.key()
        if k == Qt.Key.Key_Escape:
            if self.points or self._drag:
                self.points, self._drag, self.stroke = [], None, []
                self.view.viewport().update()
            elif self.crop:
                self.crop = None
                self.view.viewport().update()
            elif self.name != "select":
                self.use("select")
            else:
                self.clear()
                self.tab.ctl.view.escape()
            return True
        if k in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and self.crop:
            self.tab.ctl.page.apply_crop()
            return True
        if k in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace) and self.sel.kind:
            self.tab.ctl.edit.delete()
            return True
        steps = {Qt.Key.Key_Left: (-1, 0), Qt.Key.Key_Right: (1, 0), Qt.Key.Key_Up: (0, -1), Qt.Key.Key_Down: (0, 1)}
        if k in steps and self.movable():
            far = 10 if e.modifiers() & Qt.KeyboardModifier.ShiftModifier else 1
            x, y = steps[k]
            a = self.view.from_window(self.sel.page, QPointF(0, 0), False)
            b = self.view.from_window(self.sel.page, QPointF(x, y) * far * self.view.scale(), False)
            self.tab.ctl.edit.move_by(b.x - a.x, b.y - a.y)
            return True
        return False

    # ----------------------------------------------------------- editor
    def finish_editor(self) -> None:
        if self.editor is not None:
            self.editor.finish()

    def moved(self) -> None:
        if self.editor is not None:
            self.editor.place()

    # ------------------------------------------------------------ paint
    def paint(self, p: QPainter) -> None:
        v = self.view
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        seen = v.visible_pages()
        for i, rects in self.text_rects():
            if i in seen:
                t = v.to_window(i)
                for r in rects:
                    p.fillRect(t.mapRect(QRectF(r.x0, r.y0, r.width, r.height)), QColor(40, 110, 255, 85))
        if self.name in ("field", "new_field"):
            for i in seen:
                for f in self.fields(i):
                    b = v.rect_in_window(i, f.rect)
                    p.fillRect(b, QColor(90, 140, 255, 45))
                    v.frame(p, b, "#5A8CFF")
        elif self.tab.show_fields:
            for i in seen:
                for f in self.fields(i):
                    if not f.read_only and f.kind not in ("button", "signature"):
                        p.fillRect(v.rect_in_window(i, f.rect), QColor(120, 160, 255, 40))
        if self.hover and self.hover[0] in seen and self.editor is None:
            v.frame(p, v.rect_in_window(*self.hover), dashed=True)
        if self.sel.kind and self.sel.page in seen:
            self._paint_selection(p)
        if self.crop and self.crop[0] in seen:
            page, r = v.page_rect(self.crop[0]), v.rect_in_window(*self.crop)
            path = QPainterPath()
            path.addRect(page)
            hole = QPainterPath()
            hole.addRect(r)
            p.fillPath(path - hole, QColor(0, 0, 0, 110))
            v.frame(p, r, "#D9572B", width=1.6)
        self._paint_drag(p)

    def _paint_selection(self, p: QPainter) -> None:
        v, d = self.view, self._drag or {}
        by = d.get("by", QPointF()) if d.get("do") == "move" else QPointF()
        for b in self._boxes():
            v.frame(p, b.translated(by), dashed=not by.isNull())
        if d.get("do") == "resize":
            v.frame(p, d["new"], dashed=True)
        elif self.resizable() and by.isNull():
            r = self._frame()
            p.setPen(QPen(QColor("#1A66FF"), 1))
            p.setBrush(QColor("#FFFFFF"))
            for x, y in HANDLES:
                p.drawRect(QRectF(r.x() + r.width() * x - 3.5, r.y() + r.height() * y - 3.5, 7, 7))

    def _paint_drag(self, p: QPainter) -> None:
        v, d = self.view, self._drag
        look = self.tab.ctl.annot.look
        if self.stroke and d:
            t = v.to_window(d["page"])
            p.setPen(QPen(QColor("#" + look["ink_color"]), max(1.0, look["ink_width"] * v.scale()), Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
            p.drawPolyline(QPolygonF([t.map(QPointF(a.x, a.y)) for a in self.stroke]))
        if self.points:
            t = v.to_window(self.points_page)
            p.setPen(QPen(QColor("#" + look["color"]), 1.5))
            p.drawPolyline(QPolygonF([t.map(QPointF(a.x, a.y)) for a in self.points] + [self.mouse]))
        if d and d["do"] in ("area", "band"):
            a, b = d["q"], d["to"]
            if self.name in ("line", "arrow"):
                p.setPen(QPen(QColor("#" + look["color"]), 1.5))
                p.drawLine(a, b)
            elif self.name == "ellipse":
                p.setPen(QPen(QColor("#" + look["color"]), 1.5))
                p.drawEllipse(QRectF(a, b).normalized())
            else:
                r = QRectF(a, b).normalized()
                p.fillRect(r, QColor(26, 102, 255, 30))
                v.frame(p, r, dashed=True)
