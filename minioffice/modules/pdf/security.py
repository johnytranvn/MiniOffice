"""Real redaction, hidden information, permissions and making files smaller."""
from __future__ import annotations

from collections import Counter
from typing import Any, Iterable

import pymupdf

from minioffice.modules.pdf import textsel
from minioffice.modules.pdf.pdf_io import ALL_PERMISSIONS, PERMISSIONS, PdfError

from minioffice.i18n import tr

PATTERNS = {
    "email": (tr("Địa chỉ email"), r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+"),
    "phone": (tr("Số điện thoại Việt Nam"), r"(?<!\d)(?:\+84|0)(?:[ .-]?\d){9}(?!\d)"),
    "cccd": (tr("Số căn cước (12 số)"), r"(?<!\d)\d{12}(?!\d)"),
    "card": (tr("Số thẻ ngân hàng (16 số)"), r"(?<!\d)(?:\d{4}[ -]?){3}\d{4}(?!\d)"),
}


def permission_bits(allowed: Iterable[str]) -> int:
    """The /P value for the allowed actions; everything else is forbidden. Reading aloud for blind people is always allowed."""
    bits = ALL_PERMISSIONS
    for v in PERMISSIONS.values():
        bits &= ~v
    for k in allowed:
        bits |= PERMISSIONS[k]
    return bits | pymupdf.PDF_PERM_ACCESSIBILITY


# ---------------------------------------------------------- redaction
def mark(doc: pymupdf.Document, pno: int, rects: list[pymupdf.Rect], author: str = "") -> int:
    page = doc[pno]
    for r in rects:
        a = page.add_redact_annot(r, fill=(0, 0, 0))
        if author:
            a.set_info(title=author)
    return len(rects)


def mark_found(doc: pymupdf.Document, pno: int, query: str, regex: bool = False, case: bool = False, whole: bool = False) -> int:
    t = textsel.read(doc[pno])
    n = 0
    for a, b in textsel.find(t, query, case, whole, regex=regex):
        n += mark(doc, pno, textsel.rects(t, a, b))
    return n


def marks(doc: pymupdf.Document) -> dict[int, list[pymupdf.Rect]]:
    out = {}
    for i in range(doc.page_count):
        if doc.xref_get_key(doc.page_xref(i), "Annots")[0] == "null":
            continue
        got = [pymupdf.Rect(a.rect) for a in doc[i].annots(types=[pymupdf.PDF_ANNOT_REDACT])]
        if got:
            out[i] = got
    return out


def redact(doc: pymupdf.Document, step: Any = None) -> dict[str, int]:
    """Remove everything under the marks for good: letters, picture areas, lines, and also comments, fields and links that touch them."""
    todo = marks(doc)
    done = {"areas": 0, "pages": 0, "annots": 0}
    for k, (i, rects) in enumerate(todo.items()):
        page = doc[i]
        for a in list(page.annots()):
            if a.type[0] != pymupdf.PDF_ANNOT_REDACT and any(pymupdf.Rect(a.rect).intersects(r) for r in rects):
                page.delete_annot(a)
                done["annots"] += 1
        fields = [w.xref for w in page.widgets() if any(pymupdf.Rect(w.rect).intersects(r) for r in rects)]
        if fields:
            from minioffice.modules.pdf import forms

            forms.delete(doc, i, fields)
            done["annots"] += len(fields)
            page = doc[i]
        for ln in page.get_links():
            if any(pymupdf.Rect(ln["from"]).intersects(r) for r in rects):
                page.delete_link(ln)
                done["annots"] += 1
        page = doc[i]
        before = textsel.read(page)
        may_stay = _letters(before) - _under(before, rects)
        page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_PIXELS, graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_TOUCHED, text=pymupdf.PDF_REDACT_TEXT_REMOVE)
        if _letters(textsel.read(doc[i])) - may_stay:        # never report success when a letter is still in the file
            raise PdfError(tr("Trang {n}: vẫn còn chữ dưới vùng đã đánh dấu, tài liệu được trả về như cũ", n=i + 1))
        done["areas"] += len(rects)
        done["pages"] += 1
        if step is not None:
            step(k + 1, len(todo))
    return done


def _letters(t: textsel.PageText) -> Counter:
    return Counter(c for c in t.chars if c.strip())


def _under(t: textsel.PageText, rects: list[pymupdf.Rect]) -> Counter:
    """Letters whose middle lies in one of the areas."""
    return Counter(c for c, b in zip(t.chars, t.boxes) if c.strip() and any(r.contains(((b[0] + b[2]) / 2, (b[1] + b[3]) / 2)) for r in rects))


def hidden_info(doc: pymupdf.Document) -> dict[str, int]:
    """What a reader does not see at once but others can find in the file."""
    m = doc.metadata or {}
    annots = sum(len(doc.page_annot_xrefs(i)) for i in range(doc.page_count))
    js = sum(1 for x in range(1, doc.xref_length()) if doc.xref_get_key(x, "S")[1] == "/JavaScript")
    unseen = 0                 # letters drawn invisibly, such as an OCR layer; one page that has some is enough to know
    for i in range(doc.page_count):
        try:
            unseen = sum(len(s["chars"]) for s in doc[i].get_texttrace() if s["type"] == 3)
        except Exception:  # noqa: BLE001 - damaged page
            continue
        if unseen:
            break
    return {"hidden_text": unseen, "metadata": sum(1 for k in ("title", "author", "subject", "keywords", "creator", "producer") if m.get(k)) + (1 if doc.get_xml_metadata() else 0),
            "files": doc.embfile_count(), "bookmarks": len(doc.get_toc()), "comments": annots, "scripts": js}


def clean(doc: pymupdf.Document, metadata: bool = True, files: bool = False, scripts: bool = True, bookmarks: bool = False, hidden_text: bool = False) -> None:
    doc.scrub(attached_files=files, clean_pages=False, embedded_files=files, hidden_text=hidden_text, javascript=scripts, metadata=metadata, redactions=False, remove_links=False,
              reset_fields=False, reset_responses=False, thumbnails=True, xml_metadata=metadata)
    if bookmarks:
        doc.set_toc([])


# --------------------------------------------------------------- size
LEVELS = {"light": (tr("Nhẹ: ảnh 200 dpi, chất lượng cao"), 200, 85), "medium": (tr("Vừa: ảnh 150 dpi"), 150, 72), "strong": (tr("Mạnh: ảnh 96 dpi, mờ hơn"), 96, 50)}


def compress(data: bytes, level: str, save_options: dict) -> bytes:
    """Smaller pictures, no duplicates or unused objects. Works on a copy."""
    _t, dpi, quality = LEVELS[level]
    with pymupdf.open(stream=data, filetype="pdf") as doc:
        doc.rewrite_images(dpi_threshold=dpi + 10, dpi_target=dpi, quality=quality)
        try:
            doc.subset_fonts()
        except Exception:  # noqa: BLE001 - fonts stay whole
            pass
        return doc.tobytes(garbage=4, deflate=True, deflate_images=True, deflate_fonts=True, use_objstms=1, clean=False, **save_options)
