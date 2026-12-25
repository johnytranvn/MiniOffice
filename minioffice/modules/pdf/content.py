"""Objects in the page content: pictures, and what MiniPDF itself has added (text boxes, watermarks, page numbers...).

A page draws a picture or a form with the operator ``/Name Do``. This module finds those operators in the content stream and
knows the matrix in force at each one, so an object can be moved, resized, replaced or removed in the page itself; nothing is
covered up. What MiniPDF adds is a form marked with ``/MOKind`` and ``/MOData`` (text and style), so it can be edited again later.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

import pymupdf

from minioffice.modules.pdf.pdf_io import PdfError

from minioffice.i18n import tr

Matrix = pymupdf.Matrix
_WS = b"\0\t\n\f\r "
_DELIM = b"()<>[]{}/%"
_NUM = rb"[-+]?[\d.]+(?:[eE][-+]?\d+)?"
_BEFORE = re.compile(rb"q\s+(" + rb"\s+".join([_NUM] * 6) + rb")\s+cm\s+$")
_AFTER = re.compile(rb"^\s+Q(?=[\s]|$)")


@dataclass
class Placed:
    """One use of a picture or a form on a page. ``rect`` is in the coordinates of the page without its rotation."""

    page: int
    index: int                    # position among the objects of the page, back to front
    name: str
    xref: int
    kind: str                     # "image" or "form"
    start: int
    end: int
    ctm: Matrix
    rect: pymupdf.Rect
    tag: str = ""                 # MOKind: text, image, watermark, header, number, background, stamp
    data: str = ""                # MOData
    size: tuple[int, int] = field(default=(0, 0))   # pixels of a picture

    @property
    def own(self) -> bool:
        return bool(self.tag)


def tokens(data: bytes):
    """(operator, operands, start of the operands, end) for every operator of a content stream."""
    i, n = 0, len(data)
    ops: list[bytes] = []
    first = -1
    while i < n:
        c = data[i]
        if c in _WS:
            i += 1
            continue
        if c == 0x25:                                   # comment
            while i < n and data[i] not in b"\r\n":
                i += 1
            continue
        at = i
        if c == 0x28:                                   # (string)
            depth = 0
            while i < n:
                ch = data[i]
                if ch == 0x5C:
                    i += 1
                elif ch == 0x28:
                    depth += 1
                elif ch == 0x29:
                    depth -= 1
                    if not depth:
                        break
                i += 1
            i += 1
        elif c == 0x3C and data[i + 1:i + 2] != b"<":   # <hex>
            j = data.find(b">", i)
            i = n if j < 0 else j + 1
        elif data[i:i + 2] in (b"<<", b">>"):
            i += 2
        elif c in b"[]{}":
            i += 1
        elif c == 0x2F:                                 # /Name
            i += 1
            while i < n and data[i] not in _WS and data[i] not in _DELIM:
                i += 1
        elif c in b")>":                                # damaged stream
            i += 1
            continue
        else:
            while i < n and data[i] not in _WS and data[i] not in _DELIM:
                i += 1
            word = data[at:i]
            if not re.fullmatch(_NUM, word) and word not in (b"true", b"false", b"null"):
                if word == b"BI":                       # inline picture: skip its binary data
                    m = re.compile(rb"\bID[\s]").search(data, i)
                    end = re.compile(rb"[\s]EI(?=[\s]|$)").search(data, m.end() if m else i)
                    i = end.end() if end else n
                yield word, ops, first if first >= 0 else at, i
                ops, first = [], -1
                continue
        if first < 0:
            first = at
        ops.append(data[at:i])


def refresh(doc: pymupdf.Document, page: pymupdf.Page) -> None:
    """Annotations or fields were written directly into the file structure: let MuPDF read them again."""
    pymupdf.mupdf.pdf_sync_page(pymupdf.mupdf.pdf_page_from_fz_page(page.this))


def _name(raw: bytes) -> str:
    return re.sub(rb"#([0-9A-Fa-f]{2})", lambda m: bytes([int(m[1], 16)]), raw[1:]).decode("latin-1")


def _text_key(doc: pymupdf.Document, xref: int, key: str) -> str:
    kind, value = doc.xref_get_key(xref, key)
    return value if kind == "string" else ""


def _box(doc: pymupdf.Document, xref: int, key: str, default: tuple) -> tuple:
    kind, value = doc.xref_get_key(xref, key)
    nums = re.findall(r"[-+]?[\d.]+", value) if kind == "array" else []
    return tuple(float(x) for x in nums) if len(nums) == len(default) else default


def objects(doc: pymupdf.Document, pno: int) -> list[Placed]:
    page = doc[pno]
    images = {i[7]: (i[0], i[2], i[3]) for i in doc.get_page_images(pno, full=True) if i[9] == 0}
    forms = {f[1]: f[0] for f in doc.get_page_xobjects(pno) if f[2] == 0}
    if not images and not forms:
        return []
    to_page = page.transformation_matrix
    out: list[Placed] = []
    ctm, stack = Matrix(1, 0, 0, 1, 0, 0), []
    for op, args, start, end in tokens(page.read_contents()):
        if op == b"q":
            stack.append(Matrix(ctm))
        elif op == b"Q":
            ctm = stack.pop() if stack else ctm
        elif op == b"cm" and len(args) >= 6:
            try:
                ctm = Matrix(*(float(a) for a in args[-6:])) * ctm
            except ValueError:
                continue
        elif op == b"Do" and args:
            name = _name(args[-1])
            if name in images:
                xref, w, h = images[name]
                r = pymupdf.Rect(0, 0, 1, 1) * ctm * to_page
                out.append(Placed(pno, len(out), name, xref, "image", start, end, Matrix(ctm), r, size=(w, h)))
            elif name in forms:
                xref = forms[name]
                own = Matrix(*_box(doc, xref, "Matrix", (1, 0, 0, 1, 0, 0)))
                b = _box(doc, xref, "BBox", (0, 0, 0, 0))
                r = pymupdf.Rect(min(b[0], b[2]), min(b[1], b[3]), max(b[0], b[2]), max(b[1], b[3])) * own * ctm * to_page
                out.append(Placed(pno, len(out), name, xref, "form", start, end, Matrix(ctm), r, _text_key(doc, xref, "MOKind"), _text_key(doc, xref, "MOData")))
    return out


def _put(doc: pymupdf.Document, page: pymupdf.Page, data: bytes) -> None:
    """Give the page a content stream of its own (pages can share one)."""
    xref = doc.get_new_xref()
    doc.update_object(xref, "<<>>")
    doc.update_stream(xref, data)
    page.set_contents(xref)


def _fresh(doc: pymupdf.Document, obj: Placed) -> Placed:
    """The object as it is now; fails when the page has changed in between."""
    now = objects(doc, obj.page)
    if obj.index >= len(now) or now[obj.index].name != obj.name:
        raise PdfError(tr("Đối tượng không còn trên trang"))
    return now[obj.index]


def transform(doc: pymupdf.Document, obj: Placed, change: Matrix) -> None:
    """Move, resize or turn an object; *change* works in page coordinates (without the page rotation)."""
    obj = _fresh(doc, obj)
    page = doc[obj.page]
    to_page = page.transformation_matrix
    wanted = obj.ctm * to_page * change * ~to_page
    inverse = Matrix(obj.ctm)
    if inverse.invert():
        raise PdfError(tr("Không đổi được đối tượng này"))
    m = wanted * inverse
    data = page.read_contents()
    head, tail = data[:obj.start], data[obj.end:]
    before, after = _BEFORE.search(head, max(0, len(head) - 200)), _AFTER.match(tail)
    if before and after:                      # moved before: change that matrix instead of adding another one
        m = m * Matrix(*(float(x) for x in before.group(1).split()))
        head, tail = head[:before.start()], tail[after.end():]
    text = " ".join(f"{v:.6f}".rstrip("0").rstrip(".") or "0" for v in m)
    _put(doc, page, head + f"q {text} cm ".encode() + data[obj.start:obj.end] + b" Q" + tail)


def set_rect(doc: pymupdf.Document, obj: Placed, rect: pymupdf.Rect) -> None:
    r = obj.rect
    if r.width <= 0 or r.height <= 0:
        raise PdfError(tr("Không đổi được đối tượng này"))
    sx, sy = rect.width / r.width, rect.height / r.height
    transform(doc, obj, Matrix(1, 0, 0, 1, -r.x0, -r.y0) * Matrix(sx, 0, 0, sy, rect.x0, rect.y0))


def turn(doc: pymupdf.Document, obj: Placed, degrees: float) -> None:
    """Turn clockwise around the middle of the object."""
    c = (obj.rect.tl + obj.rect.br) / 2
    transform(doc, obj, Matrix(1, 0, 0, 1, -c.x, -c.y) * Matrix(-degrees) * Matrix(1, 0, 0, 1, c.x, c.y))


def flip(doc: pymupdf.Document, obj: Placed, horizontal: bool) -> None:
    c = (obj.rect.tl + obj.rect.br) / 2
    transform(doc, obj, Matrix(1, 0, 0, 1, -c.x, -c.y) * Matrix(-1 if horizontal else 1, 0, 0, 1 if horizontal else -1, c.x, c.y))


def _forget(doc: pymupdf.Document, page: pymupdf.Page, name: str) -> None:
    """Take an unused object out of the page resources, so that saving drops its data from the file."""
    if any(op == b"Do" and a and _name(a[-1]) == name for op, a, _s, _e in tokens(page.read_contents())):
        return
    kind, value = doc.xref_get_key(page.xref, "Resources")
    if kind == "null":
        return                                # inherited from the page tree: other pages use it too
    if kind == "xref":
        mine = value
        if sum(1 for i in range(doc.page_count) if doc.xref_get_key(doc.page_xref(i), "Resources")[1] == mine) > 1:
            return
        owner, prefix = int(value.split()[0]), ""
    else:
        owner, prefix = page.xref, "Resources/"
    kind, value = doc.xref_get_key(owner, prefix + "XObject")
    if kind == "xref":
        doc.xref_set_key(int(value.split()[0]), name, "null")
    elif kind == "dict":
        doc.xref_set_key(owner, f"{prefix}XObject/{name}", "null")


def delete(doc: pymupdf.Document, objs: list[Placed]) -> None:
    for pno in {o.page for o in objs}:
        page = doc[pno]
        mine = [_fresh(doc, o) for o in objs if o.page == pno]
        data = page.read_contents()
        for o in sorted(mine, key=lambda o: o.start, reverse=True):
            data = data[:o.start] + data[o.end:]
        _put(doc, page, data)
        for name in {o.name for o in mine}:
            _forget(doc, doc[pno], name)


def restack(doc: pymupdf.Document, obj: Placed, front: bool) -> None:
    """Draw the object last (front) or first (back)."""
    obj = _fresh(doc, obj)
    page = doc[obj.page]
    data = page.read_contents()
    call = b"q " + " ".join(f"{v:.6f}" for v in obj.ctm).encode() + b" cm " + data[obj.start:obj.end] + b" Q"
    rest = data[:obj.start] + data[obj.end:]
    _put(doc, page, b"q\n" + rest + b"\nQ\n" + call + b"\n" if front else call + b"\n" + rest)


def place(doc: pymupdf.Document, pno: int, src: pymupdf.Document, rect: pymupdf.Rect, tag: str, data: str = "", under: bool = False, upright: bool = True) -> None:
    """Put the first page of *src* into *rect* (page coordinates) as an object of its own.

    *upright* keeps it level for the reader when the page is turned."""
    page = doc[pno]
    if not page.is_wrapped:
        page.wrap_contents()
    before = {f[1] for f in doc.get_page_xobjects(pno) if f[2] == 0}
    page.show_pdf_page(rect, src, keep_proportion=False, overlay=not under, rotate=page.rotation if upright else 0)
    page = doc[pno]
    new = [f for f in doc.get_page_xobjects(pno) if f[2] == 0 and f[1] not in before]
    if not new:
        raise PdfError(tr("Không chèn được đối tượng vào trang"))
    doc.xref_set_key(new[-1][0], "MOKind", f"({tag})")
    if data:
        doc.xref_set_key(new[-1][0], "MOData", pymupdf.get_pdf_str(data))


def shown_size(page: pymupdf.Page, w: float, h: float) -> tuple[float, float]:
    """Width and height in page coordinates of something that shall look *w* x *h* to the reader."""
    return (h, w) if page.rotation in (90, 270) else (w, h)


def at(objs: list[Placed], p: pymupdf.Point) -> Placed | None:
    """The topmost object under a point; a page-filling background gives way to what lies on it."""
    hit = [o for o in objs if o.rect.contains(p)]
    return min(reversed(hit), key=lambda o: (o.tag == "background", 0)) if hit else None


def image_bytes(doc: pymupdf.Document, xref: int) -> tuple[bytes, str]:
    """The picture as a file, and its extension; a soft mask becomes transparency."""
    info = doc.extract_image(xref)
    if not info:
        raise PdfError(tr("Không đọc được hình ảnh này"))
    if not info.get("smask") and info["ext"] in ("jpeg", "jpg", "png"):
        return info["image"], "jpg" if info["ext"] != "png" else "png"
    pix = pymupdf.Pixmap(doc, xref)
    if pix.colorspace is not None and pix.colorspace.n > 3:
        pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
    if info.get("smask"):
        mask = pymupdf.Pixmap(doc, info["smask"])
        if (mask.width, mask.height) == (pix.width, pix.height):
            pix = pymupdf.Pixmap(pymupdf.Pixmap(pix, 0) if pix.alpha else pix, mask)
    return pix.tobytes("png"), "png"


def replace_image(doc: pymupdf.Document, obj: Placed, data: bytes) -> None:
    """Another picture in the same place; other uses of the old picture stay as they are."""
    from minioffice.modules.pdf.textbox import image_page

    obj = _fresh(doc, obj)
    page = doc[obj.page]
    rot, rect = page.rotation, pymupdf.Rect(obj.rect)
    src = image_page(data)
    r = src[0].rect
    shown = rect * page.rotation_matrix
    k = min(shown.width / r.width, shown.height / r.height)       # keep the proportions of the new picture
    c, w, h = (shown.tl + shown.br) / 2, r.width * k, r.height * k
    target = pymupdf.Rect(c.x - w / 2, c.y - h / 2, c.x + w / 2, c.y + h / 2) * page.derotation_matrix
    delete(doc, [obj])
    place(doc, obj.page, src, target.normalize(), "image")
    assert doc[obj.page].rotation == rot
