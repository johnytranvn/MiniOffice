"""Page tools: insert, delete, extract, replace, reorder, crop, resize, page numbers, header and footer, watermark, background."""
from __future__ import annotations

from datetime import date
from typing import Any, Iterable

import pymupdf

from minioffice.modules.pdf import content
from minioffice.modules.pdf.pdf_io import PdfError
from minioffice.modules.pdf.textbox import TextStyle, dump, image_page, rgb, size_of, text_page

from minioffice.i18n import tr

MM = 72 / 25.4
PAPERS = {"A3": (841.89, 1190.55), "A4": (595.28, 841.89), "A5": (419.53, 595.28), "B5": (498.9, 708.66), "Letter": (612, 792), "Legal": (612, 1008)}
OWN_LAYERS = {"number", "header", "watermark", "background"}


def insert_blank(doc: pymupdf.Document, at: int, count: int = 1, size: tuple[float, float] | None = None) -> None:
    """New empty pages in front of position *at* (page_count = end)."""
    if size is None:
        r = doc[max(0, min(at, doc.page_count) - 1)].rect
        size = (r.width, r.height)
    for i in range(count):
        doc.new_page(pno=at + i if at + i < doc.page_count else -1, width=size[0], height=size[1])


def insert_from(doc: pymupdf.Document, src: pymupdf.Document, at: int, pages: list[int] | None = None) -> int:
    pages = list(range(src.page_count)) if pages is None else pages
    if pages == list(range(src.page_count)):
        doc.insert_pdf(src, start_at=at if at < doc.page_count else -1)
    else:
        with extract(src, pages) as part:
            doc.insert_pdf(part, start_at=at if at < doc.page_count else -1)
    return len(pages)


def delete(doc: pymupdf.Document, pages: Iterable[int]) -> None:
    pages = sorted(set(pages))
    if len(pages) >= doc.page_count:
        raise PdfError(tr("Không thể xóa hết mọi trang: PDF phải có ít nhất một trang"))
    doc.delete_pages(pages)


def extract(doc: pymupdf.Document, pages: list[int]) -> pymupdf.Document:
    """A new document with the given pages in that order (annotations, form fields and links included)."""
    out = pymupdf.open(stream=doc.tobytes(garbage=0, encryption=pymupdf.PDF_ENCRYPT_NONE), filetype="pdf")
    out.select(pages)
    return out


def replace(doc: pymupdf.Document, pages: list[int], src: pymupdf.Document, from_pages: list[int]) -> None:
    """The pages *from_pages* of *src* take the place of *pages*."""
    first = min(pages)
    before = doc.page_count
    insert_from(doc, src, max(pages) + 1, from_pages)
    assert doc.page_count == before + len(from_pages)
    doc.delete_pages(sorted(set(pages)))
    if first > doc.page_count:  # pragma: no cover - cannot happen, pages were added first
        raise PdfError(tr("Không thay được trang"))


def reorder(doc: pymupdf.Document, order: list[int]) -> None:
    if sorted(order) != list(range(doc.page_count)):
        raise PdfError(tr("Thứ tự trang không hợp lệ"))
    toc = doc.get_toc(simple=False)
    doc.select(order)
    if toc:                       # select() may drop bookmarks: they follow their pages
        where = {old: new for new, old in enumerate(order)}
        _put_toc(doc, [[lv, title, where.get(p - 1, -2) + 1 if p > 0 else p, *rest] for lv, title, p, *rest in toc])


def _put_toc(doc: pymupdf.Document, toc: list[list[Any]]) -> None:
    clean = []
    for lv, title, p, *rest in toc:
        dest = dict(rest[0]) if rest and isinstance(rest[0], dict) else {}
        dest = {k: v for k, v in dest.items() if k in ("kind", "to", "zoom", "color", "bold", "italic", "collapse", "uri", "file")}
        if dest.get("kind") == pymupdf.LINK_GOTO or not dest:
            dest["kind"] = pymupdf.LINK_GOTO
            dest["page"] = p - 1
            dest.setdefault("to", pymupdf.Point(0, 0))
        clean.append([lv, title, p, dest])
    doc.set_toc(clean)


def duplicate(doc: pymupdf.Document, pages: list[int]) -> list[int]:
    """A copy of every page right behind it; returns where the copies are."""
    with extract(doc, sorted(pages)) as part:
        made = []
        for k, p in enumerate(sorted(pages)):
            at = p + 1 + k
            doc.insert_pdf(part, from_page=k, to_page=k, start_at=at if at < doc.page_count else -1)
            made.append(at)
    return made


def crop(doc: pymupdf.Document, pages: Iterable[int], margins: tuple[float, float, float, float] | None = None, rect: pymupdf.Rect | None = None) -> None:
    """Crop by *margins* (left, top, right, bottom as the reader sees them, in points) or to *rect* (page coordinates of the first page)."""
    for i in pages:
        page = doc[i]
        shown = page.rect
        if rect is not None:
            box = pymupdf.Rect(rect).normalize()
        else:
            a, b, c, d = margins or (0, 0, 0, 0)
            r = pymupdf.Rect(shown.x0 + a, shown.y0 + b, shown.x1 - c, shown.y1 - d)
            if r.width < 10 or r.height < 10:
                raise PdfError(tr("Phần còn lại của trang quá nhỏ"))
            box = (r * page.derotation_matrix).normalize()
        old = page.cropbox               # set_cropbox counts from the media box, page coordinates from the crop box
        box = (box + (old.x0, old.y0, old.x0, old.y0)) & old
        if box.width < 10 or box.height < 10:
            raise PdfError(tr("Phần còn lại của trang quá nhỏ"))
        page.set_cropbox(box)


def uncrop(doc: pymupdf.Document, pages: Iterable[int]) -> None:
    for i in pages:
        xref = doc.page_xref(i)
        for key in ("CropBox", "TrimBox", "BleedBox", "ArtBox"):
            if doc.xref_get_key(xref, key)[0] != "null":
                doc.xref_set_key(xref, key, "null")


def resize(doc: pymupdf.Document, pages: Iterable[int], size: tuple[float, float], scale: bool = True) -> None:
    """Change the paper size. With *scale* the content is fitted and centred, otherwise it stays as large as it is, centred."""
    for i in pages:
        page = doc[i]
        r = page.rect
        w, h = size if (r.width <= r.height) == (size[0] <= size[1]) else (size[1], size[0])
        if page.rotation in (90, 270):
            w, h = h, w
        box = page.cropbox
        k = min(w / box.width, h / box.height) if scale else 1.0
        dx, dy = (w - box.width * k) / 2, (h - box.height * k) / 2
        m = page.transformation_matrix * pymupdf.Matrix(k, 0, 0, k, dx, dy) * ~pymupdf.Matrix(1, 0, 0, -1, 0, h)
        old = [(a.xref, a.type[0]) for a in page.annots()] + [(x.xref, -1) for x in page.widgets()] + [(ln["xref"], -2) for ln in page.get_links()]
        if not page.is_wrapped:
            page.wrap_contents()
        data = page.read_contents()
        content._put(doc, page, ("q " + " ".join(f"{v:.6f}" for v in m) + " cm\n").encode() + data + b"\nQ\n")
        for key in ("CropBox", "TrimBox", "BleedBox", "ArtBox"):
            doc.xref_set_key(page.xref, key, "null")
        doc.xref_set_key(page.xref, "MediaBox", f"[0 0 {w:.2f} {h:.2f}]")
        for xref, _t in old:
            for key, step in (("Rect", 2), ("QuadPoints", 2), ("Vertices", 2), ("L", 2), ("CL", 2)):
                kind, value = doc.xref_get_key(xref, key)
                if kind == "array":
                    doc.xref_set_key(xref, key, _moved(value, m))
            kind, value = doc.xref_get_key(xref, "InkList")
            if kind == "array":
                doc.xref_set_key(xref, "InkList", "[" + " ".join(_moved(part, m) for part in value.strip()[1:-1].replace("]", "]|").split("|") if part.strip()) + "]")


def _moved(array: str, m: pymupdf.Matrix) -> str:
    v = [float(x) for x in array.replace("[", " ").replace("]", " ").split()]
    out = []
    for x, y in zip(v[::2], v[1::2]):
        p = pymupdf.Point(x, y) * m
        out += [f"{p.x:.3f}", f"{p.y:.3f}"]
    return "[" + " ".join(out) + "]"


# ------------------------------------------------------------ layers
POSITIONS = {"tl": tr("Trên, trái"), "tc": tr("Trên, giữa"), "tr": tr("Trên, phải"), "bl": tr("Dưới, trái"), "bc": tr("Dưới, giữa"), "br": tr("Dưới, phải")}


def fill_in(text: str, number: int, total: int, name: str = "") -> str:
    """{n} page number, {total} number of pages, {date} today, {file} file name"""
    return text.replace("{n}", str(number)).replace("{total}", str(total)).replace("{date}", date.today().strftime("%d/%m/%Y")).replace("{file}", name)


def _corner(page: pymupdf.Page, w: float, h: float, pos: str, margin: tuple[float, float]) -> pymupdf.Rect:
    """Where a box of w x h goes, in page coordinates, for a position as the reader sees the page."""
    r = page.rect
    x = {"l": r.x0 + margin[0], "c": (r.x0 + r.x1 - w) / 2, "r": r.x1 - margin[0] - w}[pos[1]]
    y = r.y0 + margin[1] if pos[0] == "t" else r.y1 - margin[1] - h
    return (pymupdf.Rect(x, y, x + w, y + h) * page.derotation_matrix).normalize()


def add_texts(doc: pymupdf.Document, pages: Iterable[int], texts: dict[str, str], style: TextStyle, margin: tuple[float, float] = (36, 24), start: int = 1,
              tag: str = "header", name: str = "") -> int:
    """Page numbers, header and footer: *texts* maps a position (see POSITIONS) to a text with {n}, {total}, {date}, {file}."""
    done = 0
    pages = list(pages)
    total = len(pages) + start - 1
    for k, i in enumerate(pages):
        for pos, pattern in texts.items():
            text = fill_in(pattern, start + k, total, name)
            if not text.strip():
                continue
            page = doc[i]
            w, h = size_of(text, style)
            st = TextStyle(**{**style.__dict__, "align": {"l": "left", "c": "center", "r": "right"}[pos[1]]})
            content.place(doc, i, text_page(text, st, w), _corner(page, w, h, pos, margin), tag, dump(text, st))
            done += 1
    return done


def watermark(doc: pymupdf.Document, pages: Iterable[int], text: str = "", style: TextStyle | None = None, image: bytes | None = None, angle: float = 45, scale: float = 0.6,
              opacity: float = 0.25, under: bool = False) -> None:
    """A text or a picture across the middle of the pages; *scale* is the part of the page width or height it fills."""
    if image:
        src = image_page(image, opacity)
        if angle % 360:
            import math

            a, r = math.radians(angle), src[0].rect
            out = pymupdf.open()
            p = out.new_page(width=abs(r.width * math.cos(a)) + abs(r.height * math.sin(a)), height=abs(r.width * math.sin(a)) + abs(r.height * math.cos(a)))
            p.show_pdf_page(p.rect, src, rotate=angle)
            src = out
        data = ""
    else:
        st = style or TextStyle(size=60, bold=True, color="808080")
        st = TextStyle(**{**st.__dict__, "opacity": opacity, "align": "center"})
        src = text_page(text, st, angle=angle)
        data = dump(text, st, angle=angle)
    b = src[0].rect
    for i in pages:
        page = doc[i]
        r = page.rect
        k = min(r.width * scale / b.width, r.height * scale / b.height)
        c = (r.tl + r.br) / 2
        box = pymupdf.Rect(c.x - b.width * k / 2, c.y - b.height * k / 2, c.x + b.width * k / 2, c.y + b.height * k / 2)
        content.place(doc, i, src, (box * page.derotation_matrix).normalize(), "watermark", data, under=under)


def background(doc: pymupdf.Document, pages: Iterable[int], color: str = "", image: bytes | None = None, opacity: float = 1.0) -> None:
    remove_layers(doc, pages := list(pages), {"background"})
    src = image_page(image, opacity) if image else None
    for i in pages:
        page = doc[i]
        s = src
        if s is None:
            s = pymupdf.open()
            r = page.rect
            q = s.new_page(width=r.width, height=r.height)
            q.draw_rect(q.rect, color=None, fill=rgb(color), fill_opacity=opacity)
        content.place(doc, i, s, (page.rect * page.derotation_matrix).normalize(), "background", under=True)


def remove_layers(doc: pymupdf.Document, pages: Iterable[int], tags: set[str]) -> int:
    """Take out what MiniPDF itself has added earlier (numbers, header, watermark, background)."""
    n = 0
    for i in pages:
        got = [o for o in content.objects(doc, i) if o.tag in tags]
        if got:
            content.delete(doc, got)
            n += len(got)
    return n
