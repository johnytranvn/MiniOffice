"""The letters of a page with their places: selecting, copying and searching text."""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field

import pymupdf


@dataclass
class PageText:
    """All letters of a page in reading order. Line and block ends are kept as empty boxes holding a line break."""

    chars: list[str] = field(default_factory=list)
    boxes: list[tuple[float, float, float, float]] = field(default_factory=list)
    line: list[int] = field(default_factory=list)
    lines: list[tuple[int, int, pymupdf.Rect]] = field(default_factory=list)      # first, last + 1, box

    @property
    def text(self) -> str:
        return "".join(self.chars)

    def __len__(self) -> int:
        return len(self.chars)


def read(page: pymupdf.Page) -> PageText:
    out = PageText()
    flags = pymupdf.TEXT_PRESERVE_WHITESPACE | pymupdf.TEXT_PRESERVE_LIGATURES * 0 | pymupdf.TEXT_MEDIABOX_CLIP
    for b in page.get_text("rawdict", flags=flags)["blocks"]:
        for ln in b.get("lines", ()):
            first = len(out.chars)
            for s in ln["spans"]:
                for c in s["chars"]:
                    out.chars.append(c["c"])
                    out.boxes.append(tuple(c["bbox"]))
                    out.line.append(len(out.lines))
            if len(out.chars) == first:
                continue
            r = pymupdf.Rect(ln["bbox"])
            out.lines.append((first, len(out.chars), r))
            out.chars.append("\n")
            out.boxes.append((r.x1, r.y0, r.x1, r.y1))
            out.line.append(len(out.lines) - 1)
    return out


def nearest(t: PageText, p: pymupdf.Point) -> int:
    """The gap between letters closest to a point (0 .. len)."""
    if not t.lines:
        return 0
    def far(r: pymupdf.Rect) -> tuple[float, float]:
        dy = max(r.y0 - p.y, 0, p.y - r.y1)
        dx = max(r.x0 - p.x, 0, p.x - r.x1)
        return (dy * 3 + dx, dx)
    first, last, r = min(t.lines, key=lambda ln: far(ln[2]))
    tall = r.height > r.width * 1.5 and last - first > 2
    for i in range(first, last):
        b = t.boxes[i]
        if (p.y < (b[1] + b[3]) / 2) if tall else (p.x < (b[0] + b[2]) / 2):
            return i
    return last


def over(t: PageText, p: pymupdf.Point) -> bool:
    return any((r + (-1, -1, 1, 1)).contains(p) for _a, _b, r in t.lines)


def word_at(t: PageText, i: int) -> tuple[int, int]:
    s = t.text
    if not s:
        return 0, 0
    i = min(i, len(s) - 1)
    if not s[i].strip() and i:
        i -= 1
    a = b = i
    while a > 0 and (s[a - 1].isalnum() or s[a - 1] == "_"):
        a -= 1
    while b < len(s) and (s[b].isalnum() or s[b] == "_"):
        b += 1
    return (a, b) if b > a else (i, i + 1)


def line_at(t: PageText, i: int) -> tuple[int, int]:
    return next(((a, b) for a, b, _r in t.lines if a <= i <= b), (i, i))


def rects(t: PageText, a: int, b: int) -> list[pymupdf.Rect]:
    """One box for every line touched by the letters a..b."""
    out: dict[int, pymupdf.Rect] = {}
    for i in range(max(0, a), min(b, len(t))):
        if t.chars[i] == "\n":
            continue
        r = pymupdf.Rect(t.boxes[i])
        k = t.line[i]
        out[k] = out[k] | r if k in out else r
    return [r for r in out.values() if not r.is_empty]


def plain(s: str) -> str:
    """The text without accents, letter for letter ("Đường" -> "duong")."""
    out = []
    for c in s:
        d = unicodedata.normalize("NFD", c)[:1] or c
        out.append({"đ": "d", "Đ": "D"}.get(d, d))
    return "".join(out)


def find(t: PageText, query: str, case: bool = False, whole: bool = False, accents: bool = True, regex: bool = False) -> list[tuple[int, int]]:
    """Places of *query*; a line break counts as a space."""
    text = "".join(c if len(c) == 1 else c[:1] for c in t.chars).replace("\n", " ") if t.chars else ""
    if not query or not text:
        return []
    if not accents:
        text, query = plain(text), query if regex else plain(query)
    pattern = query if regex else r"\s+".join(re.escape(w) for w in query.split())
    if whole:
        pattern = rf"(?<!\w)(?:{pattern})(?!\w)"
    try:
        return [m.span() for m in re.finditer(pattern, text, 0 if case else re.IGNORECASE) if m.end() > m.start()]
    except re.error:
        return []
