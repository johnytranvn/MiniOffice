"""Bookmarks, attached files and links."""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any

import pymupdf

from minioffice.modules.pdf.pages import _put_toc
from minioffice.modules.pdf.pdf_io import PdfError

from minioffice.i18n import tr


@dataclass
class Mark:
    level: int
    title: str
    page: int                       # 1-based; -1 when it leads nowhere in this document
    more: dict


def marks(doc: pymupdf.Document) -> list[Mark]:
    return [Mark(lv, title, p, rest[0] if rest and isinstance(rest[0], dict) else {}) for lv, title, p, *rest in doc.get_toc(simple=False)]


def write(doc: pymupdf.Document, items: list[Mark]) -> None:
    """Levels are put right: the first is 1, and a level grows by at most one."""
    last, toc = 0, []
    for m in items:
        last = max(1, min(m.level, last + 1))
        toc.append([last, m.title or tr("Dấu trang"), m.page, {k: v for k, v in m.more.items() if k != "xref"}])
    _put_toc(doc, toc)


def add(doc: pymupdf.Document, title: str, pno: int, y: float, after: int | None = None) -> int:
    """A bookmark to a place on a page, behind entry *after* and on its level; without it, in page order."""
    items = marks(doc)
    if after is None:
        at = next((i for i, m in enumerate(items) if m.page > pno + 1 and m.level == 1), len(items))
        level = 1
    else:
        level, at = items[after].level, after + 1
        while at < len(items) and items[at].level > level:
            at += 1
    items.insert(at, Mark(level, title, pno + 1, {"kind": pymupdf.LINK_GOTO, "to": pymupdf.Point(0, y)}))
    write(doc, items)
    return at


def block(items: list[Mark], i: int) -> int:
    """End of an entry with everything below it."""
    k = i + 1
    while k < len(items) and items[k].level > items[i].level:
        k += 1
    return k


def delete(doc: pymupdf.Document, i: int) -> None:
    items = marks(doc)
    del items[i:block(items, i)]
    write(doc, items)


def rename(doc: pymupdf.Document, i: int, title: str) -> None:
    items = marks(doc)
    items[i].title = title
    write(doc, items)


def shift(doc: pymupdf.Document, i: int, by: int) -> None:
    """Deeper (+1) or higher (-1)."""
    items = marks(doc)
    for k in range(i, block(items, i)):
        items[k].level = max(1, items[k].level + by)
    write(doc, items)


# -------------------------------------------------------- attachments
def _plain(text: str) -> str:
    """PyMuPDF gives names with other than ASCII letters as UTF-8 bytes read as Latin-1."""
    try:
        return text.encode("latin-1").decode("utf-8")
    except UnicodeError:
        return text


def files(doc: pymupdf.Document) -> list[dict]:
    out = []
    for name in doc.embfile_names():
        i = doc.embfile_info(name)
        out.append({"key": name, "name": _plain(i.get("ufilename") or i.get("filename") or name), "size": i.get("length") or i.get("size") or 0, "desc": _plain(i.get("description") or "")})
    return out


def attach(doc: pymupdf.Document, name: str, data: bytes) -> None:
    have = {_plain(x) for x in doc.embfile_names()}
    key, k = name, 2
    while key in have:
        key, k = f"{k}_{name}", k + 1
    doc.embfile_add(key, data, filename=name, ufilename=name)


def file_bytes(doc: pymupdf.Document, key: str) -> bytes:
    return doc.embfile_get(key)


def detach(doc: pymupdf.Document, key: str) -> None:
    doc.embfile_del(key)


# -------------------------------------------------------------- links
def links(page: pymupdf.Page) -> list[dict]:
    return page.get_links()


def link_at(page: pymupdf.Page, p: pymupdf.Point) -> dict | None:
    return next((x for x in page.get_links() if pymupdf.Rect(x["from"]).contains(p)), None)


def clean_url(text: str) -> str:
    """A web or mail address, or "" when it is neither (other kinds of links can start programs)."""
    s = text.strip()
    if "@" in s and "/" not in s and ":" not in s:
        return "mailto:" + s
    if s and ":" not in s.split("/")[0].split("?")[0]:
        s = "https://" + s
    return s if s.lower().startswith(("http://", "https://", "mailto:")) else ""


def add_link(doc: pymupdf.Document, pno: int, rect: pymupdf.Rect, url: str = "", to: int | None = None) -> None:
    page = doc[pno]
    if url:
        page.insert_link({"kind": pymupdf.LINK_URI, "from": rect, "uri": url})
    elif to is not None and 0 <= to < doc.page_count:
        page.insert_link({"kind": pymupdf.LINK_GOTO, "from": rect, "page": to, "to": pymupdf.Point(0, 0)})
    else:
        raise PdfError(tr("Địa chỉ liên kết không hợp lệ"))


def _same(page: pymupdf.Page, xref: int) -> dict:
    got = next((x for x in page.get_links() if x["xref"] == xref), None)
    if got is None:
        raise PdfError(tr("Liên kết không còn trên trang"))
    return got


def delete_link(doc: pymupdf.Document, pno: int, xref: int) -> None:
    page = doc[pno]
    page.delete_link(_same(page, xref))


def change_link(doc: pymupdf.Document, pno: int, xref: int, url: str = "", to: int | None = None) -> None:
    page = doc[pno]
    old = _same(page, xref)
    rect = pymupdf.Rect(old["from"])
    page.delete_link(old)
    add_link(doc, pno, rect, url, to)
