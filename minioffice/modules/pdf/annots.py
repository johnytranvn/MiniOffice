"""Comments and markup: highlights, notes, text comments, drawings, stamps, replies. All are standard PDF annotations."""
from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import datetime
from typing import Any, Iterable

import pymupdf

from minioffice.modules.pdf import content
from minioffice.modules.pdf.pdf_io import PdfError
from minioffice.modules.pdf.textbox import TextStyle, dump, hex_of, image_page, parse, rgb, size_of, text_page

from minioffice.i18n import tr

T = pymupdf
MARKUP = {"highlight": T.PDF_ANNOT_HIGHLIGHT, "underline": T.PDF_ANNOT_UNDERLINE, "strikeout": T.PDF_ANNOT_STRIKE_OUT, "squiggly": T.PDF_ANNOT_SQUIGGLY}
NAMES = {
    T.PDF_ANNOT_TEXT: tr("Ghi chú dán"), T.PDF_ANNOT_FREE_TEXT: tr("Chú thích chữ"), T.PDF_ANNOT_LINE: tr("Đường thẳng"), T.PDF_ANNOT_SQUARE: tr("Hình chữ nhật"),
    T.PDF_ANNOT_CIRCLE: tr("Hình elip"), T.PDF_ANNOT_POLYGON: tr("Đa giác"), T.PDF_ANNOT_POLY_LINE: tr("Đường gấp khúc##polyline"), T.PDF_ANNOT_HIGHLIGHT: tr("Tô sáng"),
    T.PDF_ANNOT_UNDERLINE: tr("Gạch chân"), T.PDF_ANNOT_SQUIGGLY: tr("Gạch lượn sóng"), T.PDF_ANNOT_STRIKE_OUT: tr("Gạch ngang chữ"), T.PDF_ANNOT_REDACT: tr("Vùng sẽ xóa"),
    T.PDF_ANNOT_STAMP: tr("Con dấu"), T.PDF_ANNOT_CARET: tr("Dấu chèn"), T.PDF_ANNOT_INK: tr("Nét vẽ tay"), T.PDF_ANNOT_FILE_ATTACHMENT: tr("Tệp đính kèm"),
}
HIDDEN = {T.PDF_ANNOT_POPUP, T.PDF_ANNOT_LINK, T.PDF_ANNOT_WIDGET}
RESIZABLE = {T.PDF_ANNOT_FREE_TEXT, T.PDF_ANNOT_SQUARE, T.PDF_ANNOT_CIRCLE, T.PDF_ANNOT_STAMP, T.PDF_ANNOT_LINE, T.PDF_ANNOT_INK, T.PDF_ANNOT_POLYGON, T.PDF_ANNOT_POLY_LINE,
             T.PDF_ANNOT_REDACT}
MOVABLE = RESIZABLE | {T.PDF_ANNOT_TEXT, T.PDF_ANNOT_FILE_ATTACHMENT, T.PDF_ANNOT_CARET}
STAMPS = {"approved": (tr("ĐÃ DUYỆT"), "1E8E3E"), "rejected": (tr("KHÔNG DUYỆT"), "C5221F"), "draft": (tr("BẢN NHÁP"), "5F6368"), "final": (tr("BẢN CHÍNH THỨC"), "1A56C4"),
          "secret": (tr("MẬT"), "C5221F"), "urgent": (tr("KHẨN"), "D9572B"), "copy": (tr("BẢN SAO"), "5F6368"), "paid": (tr("ĐÃ THANH TOÁN"), "1E8E3E"),
          "received": (tr("ĐÃ NHẬN"), "1A56C4"), "sign": (tr("CẦN KÝ"), "D9572B")}


@dataclass
class Info:
    page: int
    xref: int
    type: int
    rect: pymupdf.Rect
    author: str = ""
    text: str = ""
    created: str = ""
    modified: str = ""
    color: str = ""
    fill: str = ""
    opacity: float = 1.0
    width: float = 1.0
    reply_to: int = 0
    style: str = ""                 # MOData of text comments and stamps made here

    @property
    def name(self) -> str:
        return NAMES.get(self.type, tr("Chú thích##annotation"))

    @property
    def when(self) -> str:
        m = re.match(r"D:(\d{4})(\d\d)(\d\d)(\d\d)?(\d\d)?", self.modified or self.created)
        return "" if not m else f"{m[3]}/{m[2]}/{m[1]}" + (f" {m[4]}:{m[5]}" if m[4] and m[5] else "")


def _info(doc: pymupdf.Document, pno: int, a: Any) -> Info:
    i, c = a.info, a.colors or {}
    op = a.opacity
    kind, irt = doc.xref_get_key(a.xref, "IRT")
    return Info(pno, a.xref, a.type[0], pymupdf.Rect(a.rect), i.get("title", ""), i.get("content", ""), i.get("creationDate", ""), i.get("modDate", ""), hex_of(c.get("stroke")),
                hex_of(c.get("fill")), op if 0 <= op <= 1 else 1.0, max(0.0, (a.border or {}).get("width", 1.0)), int(irt.split()[0]) if kind == "xref" else 0,
                content._text_key(doc, a.xref, "MOData"))


def on_page(doc: pymupdf.Document, pno: int) -> list[Info]:
    page = doc[pno]
    return [_info(doc, pno, a) for a in page.annots() if a.type[0] not in HIDDEN]


def every(doc: pymupdf.Document) -> list[Info]:
    out = []
    for i in range(doc.page_count):
        if doc.xref_get_key(doc.page_xref(i), "Annots")[0] != "null":
            out += on_page(doc, i)
    return out


def get(doc: pymupdf.Document, pno: int, xref: int) -> Info | None:
    return next((a for a in on_page(doc, pno) if a.xref == xref), None)


def _load(page: pymupdf.Page, xref: int) -> Any:
    for a in page.annots():
        if a.xref == xref:
            a.held = page                # an annotation dies with its page
            return a
    raise PdfError(tr("Chú thích không còn trên trang"))


def _now() -> str:
    d = datetime.now().astimezone()
    z = d.strftime("%z")
    return d.strftime("D:%Y%m%d%H%M%S") + f"{z[:3]}'{z[3:]}'"


def _stamp_info(a: Any, author: str, text: str = "") -> None:
    a.set_info(title=author, content=text, creationDate=_now(), modDate=_now())


# --------------------------------------------------------------- add
def markup(doc: pymupdf.Document, pno: int, kind: str, quads: list[Any], color: str, author: str, opacity: float = 1.0, text: str = "") -> int:
    page = doc[pno]
    a = getattr(page, f"add_{kind}_annot")(quads=quads)
    a.set_colors(stroke=rgb(color))
    a.set_opacity(opacity)
    _stamp_info(a, author, text)
    a.update()
    return a.xref


def note(doc: pymupdf.Document, pno: int, p: pymupdf.Point, text: str, color: str, author: str) -> int:
    a = doc[pno].add_text_annot(p, text, icon="Note")
    a.set_colors(stroke=rgb(color))
    _stamp_info(a, author, text)
    a.update()
    return a.xref


def _appearance(doc: pymupdf.Document, xref: int, src: pymupdf.Document) -> None:
    """Make the page of *src* the picture of an annotation or a form field (with its embedded fonts, so Vietnamese shows everywhere)."""
    w, h = src[0].rect.width, src[0].rect.height
    tmp = doc.new_page(width=w, height=h)
    n = tmp.number
    form = 0
    try:
        tmp.show_pdf_page(tmp.rect, src, keep_proportion=False)
        form = next(f[0] for f in doc.get_page_xobjects(n) if f[2] == 0)
    finally:
        doc.delete_page(n)
    doc.xref_set_key(xref, "AP", f"<</N {form} 0 R>>")


def _level(doc: pymupdf.Document, pno: int, xref: int) -> None:
    """Text on a turned page reads level: the picture carries the opposite rotation."""
    rot = doc[pno].rotation
    if not rot:
        return
    kind, value = doc.xref_get_key(xref, "AP/N")
    form = int(value.split()[0])
    b = content._box(doc, form, "BBox", (0, 0, 1, 1))
    w, h = b[2], b[3]
    m = {90: f"[0 1 -1 0 {h:g} 0]", 180: f"[-1 0 0 -1 {w:g} {h:g}]", 270: f"[0 -1 1 0 0 {w:g}]"}[rot]
    doc.xref_set_key(form, "Matrix", m)


def free_text(doc: pymupdf.Document, pno: int, rect: pymupdf.Rect, text: str, style: TextStyle, author: str) -> int:
    """A text comment. *rect* is in page coordinates."""
    a = doc[pno].add_freetext_annot(rect, text, fontsize=style.size, text_color=rgb(style.color))
    _stamp_info(a, author, text)
    xref = a.xref
    _write_text(doc, pno, xref, rect, text, style)
    return xref


def _write_text(doc: pymupdf.Document, pno: int, xref: int, rect: pymupdf.Rect, text: str, style: TextStyle) -> None:
    page = doc[pno]
    w, h = content.shown_size(page, rect.width, rect.height)
    need = size_of(text, style, w)[1]
    if need > h + 0.5:                       # the box grows downwards with the text, as the reader sees it
        shown = (rect * page.rotation_matrix).normalize()
        rect = (pymupdf.Rect(shown.x0, shown.y0, shown.x1, shown.y0 + need) * page.derotation_matrix).normalize()
        h = need
    _set_box(doc, page, xref, rect)
    _appearance(doc, xref, text_page(text, style, w, h))
    _level(doc, pno, xref)
    doc.xref_set_key(xref, "Contents", pymupdf.get_pdf_str(text))
    doc.xref_set_key(xref, "MOData", pymupdf.get_pdf_str(dump(text, style)))
    doc.xref_set_key(xref, "DA", pymupdf.get_pdf_str("{:g} {:g} {:g} rg /Helv {:g} Tf".format(*rgb(style.color), style.size)))
    doc.xref_set_key(xref, "RC", "null")
    doc.xref_set_key(xref, "Q", {"left": "0", "center": "1", "right": "2"}[style.align])


def _set_box(doc: pymupdf.Document, page: pymupdf.Page, xref: int, rect: pymupdf.Rect) -> None:
    r = (rect * ~page.transformation_matrix).normalize()
    doc.xref_set_key(xref, "Rect", f"[{r.x0:.3f} {r.y0:.3f} {r.x1:.3f} {r.y1:.3f}]")
    for key in ("RD", "CL"):
        if doc.xref_get_key(xref, key)[0] != "null":
            doc.xref_set_key(xref, key, "null")


def shape(doc: pymupdf.Document, pno: int, kind: str, points: list[pymupdf.Point], color: str, author: str, width: float = 1.5, fill: str = "", opacity: float = 1.0) -> int:
    page = doc[pno]
    if kind in ("rect", "ellipse"):
        r = pymupdf.Rect(points[0], points[1]).normalize()
        a = page.add_rect_annot(r) if kind == "rect" else page.add_circle_annot(r)
    elif kind in ("line", "arrow"):
        a = page.add_line_annot(points[0], points[1])
        if kind == "arrow":
            a.set_line_ends(pymupdf.PDF_ANNOT_LE_NONE, pymupdf.PDF_ANNOT_LE_CLOSED_ARROW)
            fill = color
    elif kind == "polygon":
        a = page.add_polygon_annot(points)
    else:
        a = page.add_polyline_annot(points)
    a.set_border(width=width)
    a.set_colors(stroke=rgb(color), **({"fill": rgb(fill)} if fill else {}))
    a.set_opacity(opacity)
    _stamp_info(a, author)
    a.update()
    return a.xref


def ink(doc: pymupdf.Document, pno: int, strokes: list[list[tuple[float, float]]], color: str, author: str, width: float = 2.0, opacity: float = 1.0) -> int:
    a = doc[pno].add_ink_annot(strokes)
    a.set_border(width=width)
    a.set_colors(stroke=rgb(color))
    a.set_opacity(opacity)
    _stamp_info(a, author)
    a.update()
    return a.xref


def stamp(doc: pymupdf.Document, pno: int, centre: pymupdf.Point, author: str, text: str = "", color: str = "C5221F", image: bytes | None = None, sub: str = "", width: float = 0) -> int:
    """A stamp with a text (and a small second line), or with a picture."""
    if image:
        src = image_page(image)
        text = text or tr("Ảnh")
    else:
        big = TextStyle(size=22, bold=True, color=color, align="center", pad=8, spacing=1.15)
        small = TextStyle(size=8, color=color, align="center", pad=0)
        w, h = size_of(text, big)
        if sub:
            w = max(w, size_of(sub, small)[0] + 16)
        src = pymupdf.open()
        p = src.new_page(width=w, height=h + (12 if sub else 0))
        p.draw_rect(p.rect + (1.5, 1.5, -1.5, -1.5), color=rgb(color), width=2.4, radius=0.12)
        from minioffice.modules.pdf.textbox import draw

        draw(p, pymupdf.Rect(0, 0, w, h), text, big, middle=True)
        if sub:
            draw(p, pymupdf.Rect(4, h - 5, w - 4, h + 9), sub, small, middle=True)
        src.subset_fonts()
    r = src[0].rect
    page = doc[pno]
    k = (width or min(r.width, page.rect.width * (0.35 if image else 0.9))) / r.width
    pw, ph = content.shown_size(page, r.width * k, r.height * k)
    box = pymupdf.Rect(centre.x - pw / 2, centre.y - ph / 2, centre.x + pw / 2, centre.y + ph / 2)
    a = page.add_stamp_annot(box, stamp=0)
    _stamp_info(a, author, text + (f" - {sub}" if sub else ""))
    xref = a.xref
    _set_box(doc, page, xref, box)
    _appearance(doc, xref, src)
    _level(doc, pno, xref)
    doc.xref_set_key(xref, "Name", "/MiniOfficeStamp")
    return xref


def reply(doc: pymupdf.Document, pno: int, xref: int, text: str, author: str) -> int:
    page = doc[pno]
    parent = _load(page, xref)
    r = parent.rect
    a = page.add_text_annot(r.tl, text)
    _stamp_info(a, author, text)
    a.set_irt_xref(xref)
    a.set_flags(a.flags | pymupdf.PDF_ANNOT_IS_HIDDEN)            # shown in the comment list, not on the page
    a.update()
    return a.xref


# ------------------------------------------------------------ change
def set_text(doc: pymupdf.Document, pno: int, xref: int, text: str) -> None:
    info = get(doc, pno, xref)
    if info is None:
        raise PdfError(tr("Chú thích không còn trên trang"))
    if info.type == T.PDF_ANNOT_FREE_TEXT:
        _write_text(doc, pno, xref, info.rect, text, style_of(info))
    else:
        doc.xref_set_key(xref, "Contents", pymupdf.get_pdf_str(text))
    doc.xref_set_key(xref, "M", pymupdf.get_pdf_str(_now()))


def style_of(info: Info) -> TextStyle:
    if info.style:
        return parse(info.style)[1]
    return TextStyle(size=12, color=info.color or "000000")


def set_style(doc: pymupdf.Document, info: Info, style: TextStyle) -> None:
    """New look of a text comment."""
    _write_text(doc, info.page, info.xref, info.rect, info.text, style)


def set_props(doc: pymupdf.Document, pno: int, xref: int, color: str | None = None, fill: str | None = None, opacity: float | None = None, width: float | None = None,
              author: str | None = None) -> None:
    page = doc[pno]
    a = _load(page, xref)
    if author is not None:
        a.set_info(title=author)
    kind = a.type[0]
    if kind in (T.PDF_ANNOT_FREE_TEXT, T.PDF_ANNOT_STAMP):
        if kind == T.PDF_ANNOT_FREE_TEXT and (color or opacity is not None or fill is not None):
            info = get(doc, pno, xref)
            st = style_of(info)
            st.color, st.opacity, st.fill = color or st.color, st.opacity if opacity is None else opacity, st.fill if fill is None else fill
            set_style(doc, info, st)
        return
    if color is not None or fill is not None:
        c = a.colors or {}
        stroke, inner = rgb(color) if color else c.get("stroke"), rgb(fill) if fill else (None if fill == "" else c.get("fill"))
        kw = {k: v for k, v in (("stroke", stroke), ("fill", inner)) if v}
        if fill == "" and doc.xref_get_key(xref, "IC")[0] != "null":
            doc.xref_set_key(xref, "IC", "[]")
        a.set_colors(**kw)
    if width is not None:
        a.set_border(width=width)
    if opacity is not None:
        a.set_opacity(opacity)
    a.set_info(modDate=_now())
    a.update()


def set_rect(doc: pymupdf.Document, pno: int, xref: int, rect: pymupdf.Rect) -> None:
    """Move or resize; points of lines and drawings move along."""
    page = doc[pno]
    a = _load(page, xref)
    old, kind = pymupdf.Rect(a.rect), a.type[0]
    if kind not in MOVABLE:
        raise PdfError(tr("Loại chú thích này gắn với chữ nên không di chuyển được"))
    if kind == T.PDF_ANNOT_FREE_TEXT:
        info = _info(doc, pno, a)
        _write_text(doc, pno, xref, rect, info.text, style_of(info))
        return
    if kind in (T.PDF_ANNOT_STAMP, T.PDF_ANNOT_TEXT, T.PDF_ANNOT_FILE_ATTACHMENT, T.PDF_ANNOT_CARET):      # their picture stays the same
        if kind != T.PDF_ANNOT_STAMP:            # icons keep their size, and stand elsewhere than /Rect says when the page is turned
            box = (pymupdf.Rect(content._box(doc, xref, "Rect", (0, 0, 0, 0))) * page.transformation_matrix).normalize()
            rect = box + (rect.x0 - old.x0, rect.y0 - old.y0) * 2
        _set_box(doc, page, xref, rect)
        content.refresh(doc, page)
        return
    if kind in (T.PDF_ANNOT_SQUARE, T.PDF_ANNOT_CIRCLE):
        a.set_rect(rect)
        a.update()
        return
    sx, sy = rect.width / max(0.01, old.width), rect.height / max(0.01, old.height)
    move = pymupdf.Matrix(1, 0, 0, 1, -old.x0, -old.y0) * pymupdf.Matrix(sx, 0, 0, sy, rect.x0, rect.y0)
    m = page.transformation_matrix * move * ~page.transformation_matrix
    from minioffice.modules.pdf.pages import _moved

    for key in ("L", "Vertices", "QuadPoints"):
        k, v = doc.xref_get_key(xref, key)
        if k == "array":
            doc.xref_set_key(xref, key, _moved(v, m))
    k, v = doc.xref_get_key(xref, "InkList")
    if k == "array":
        doc.xref_set_key(xref, "InkList", "[" + " ".join(_moved(s, m) for s in re.findall(r"\[[^\[\]]*\]", v)) + "]")
    r = (rect * ~page.transformation_matrix).normalize()
    doc.xref_set_key(xref, "Rect", f"[{r.x0:.3f} {r.y0:.3f} {r.x1:.3f} {r.y1:.3f}]")
    content.refresh(doc, page)
    _load(doc[pno], xref).update()


def delete(doc: pymupdf.Document, pno: int, xrefs: Iterable[int]) -> int:
    """Delete annotations with their replies."""
    page = doc[pno]
    want = set(xrefs)
    while True:
        more = {a.xref for a in on_page(doc, pno) if a.reply_to in want} - want
        if not more:
            break
        want |= more
    for x in sorted(want, reverse=True):
        if x in {a[0] for a in page.annot_xrefs()}:          # replies can go together with what they answer
            page.delete_annot(_load(page, x))
            page = doc[pno]
    return len(want)


def flatten(doc: pymupdf.Document, annots: bool = True, widgets: bool = False) -> None:
    """Make comments (or form fields) part of the page content."""
    doc.bake(annots=annots, widgets=widgets)


def export_text(infos: list[Info]) -> str:
    """The comment list as plain text."""
    rows = []
    for i in infos:
        rows.append(("    " if i.reply_to else "") + tr("Trang {n}", n=i.page + 1) + f" - {i.name}" + (f" - {i.author}" if i.author else "") + (f" ({i.when})" if i.when else "") + f": {i.text}")
    return "\n".join(rows)
