"""Changes the text of the page itself: the old letters are taken out of the content and the new ones are written in their place."""
from __future__ import annotations

import math
from dataclasses import dataclass, field

import pymupdf

from minioffice.modules.pdf import fonts
from minioffice.modules.pdf.textbox import TextStyle, hex_of, rgb, wrap

SUPERSCRIPT, ITALIC, SERIF, MONO, BOLD = 1, 2, 4, 8, 16


@dataclass
class Line:
    """A line of text (or a paragraph, when ``rows`` has several lines) as found on the page."""

    page: int
    rect: pymupdf.Rect
    text: str
    font: str                     # name in the PDF
    style: TextStyle
    origin: tuple[float, float]
    direction: tuple[float, float] = (1.0, 0.0)
    boxes: list[pymupdf.Rect] = field(default_factory=list)      # what is removed
    rows: int = 1

    @property
    def angle(self) -> float:
        return math.degrees(math.atan2(self.direction[1], self.direction[0]))


def _style(spans: list[dict]) -> tuple[str, TextStyle]:
    main = max(spans, key=lambda s: len(s["text"].strip()) or 0)
    _base, bold, italic = fonts.split_name(main["font"])
    return main["font"], TextStyle(family=fonts.match(main["font"]), size=round(main["size"], 2), bold=bold or bool(main["flags"] & BOLD),
                                   italic=italic or bool(main["flags"] & ITALIC), color=hex_of(main["color"]), opacity=main.get("alpha", 255) / 255, pad=0)


def _shrunk(span: dict) -> pymupdf.Rect:
    """The middle of the letters: removing it takes the whole letters but not those of the lines above and below."""
    r = pymupdf.Rect(span["bbox"])
    d = min(r.width, r.height)
    return r + (0.05, d * 0.3, -0.05, -d * 0.3) if r.width >= r.height else r + (d * 0.3, 0.05, -d * 0.3, -0.05)


def lines(doc: pymupdf.Document, pno: int) -> list[Line]:
    out = []
    for b in doc[pno].get_text("dict", flags=pymupdf.TEXT_PRESERVE_WHITESPACE)["blocks"]:
        for ln in b.get("lines", ()):
            spans = [s for s in ln["spans"] if s["text"]]
            text = "".join(s["text"] for s in spans)
            if not text.strip():
                continue
            name, style = _style(spans)
            out.append(Line(pno, pymupdf.Rect(ln["bbox"]), text.rstrip(), name, style, tuple(spans[0]["origin"]), tuple(ln["dir"]), [_shrunk(s) for s in spans]))
    return out


def paragraphs(doc: pymupdf.Document, pno: int) -> list[Line]:
    """Text blocks whose lines are level; each is edited as one text that wraps."""
    out = []
    for b in doc[pno].get_text("dict", flags=pymupdf.TEXT_PRESERVE_WHITESPACE)["blocks"]:
        rows = [ln for ln in b.get("lines", ()) if "".join(s["text"] for s in ln["spans"]).strip()]
        if not rows or any(abs(ln["dir"][1]) > 0.01 for ln in rows):
            continue
        spans = [s for ln in rows for s in ln["spans"] if s["text"]]
        name, style = _style(spans)
        rect = pymupdf.Rect(b["bbox"])
        tops = [ln["spans"][0]["origin"][1] for ln in rows]
        gaps = [q - p for p, q in zip(tops, tops[1:]) if q - p > style.size * 0.5]
        style.spacing = max(0.9, min(3.0, (sum(gaps) / len(gaps) / style.size) if gaps else 1.2))
        text = ""
        for i, ln in enumerate(rows):
            t = "".join(s["text"] for s in ln["spans"]).strip()
            same_row = i and abs(tops[i] - tops[i - 1]) < style.size * 0.5
            short = i and not same_row and rows[i - 1]["bbox"][2] < rect.x1 - rect.width * 0.25      # the line above ended early: new line
            text += ("\n" if short else " " if i else "") + t
        out.append(Line(pno, rect, text, name, style, tuple(rows[0]["spans"][0]["origin"]), (1.0, 0.0), [_shrunk(s) for s in spans], len(rows)))
    return out


def find(doc: pymupdf.Document, pno: int, p: pymupdf.Point, whole: bool = False) -> Line | None:
    got = [x for x in (paragraphs if whole else lines)(doc, pno) if (x.rect + (-2, -2, 2, 2)).contains(p)]
    return min(got, key=lambda x: x.rect.get_area()) if got else None


def _embedded(doc: pymupdf.Document, pno: int, name: str, text: str) -> pymupdf.Font | None:
    """The font of the old text, if the file has it with every letter that is needed now."""
    for f in doc.get_page_fonts(pno, full=True):
        if f[3].split("+")[-1] != name.split("+")[-1]:
            continue
        try:
            _n, ext, _t, buf = doc.extract_font(f[0])
            if not buf or ext == "n/a":
                continue
            font = pymupdf.Font(fontbuffer=buf)
            if all(font.has_glyph(ord(c)) and font.glyph_advance(ord(c)) > 0 for c in set(text) - {" ", "\n"}):
                return font
        except Exception:  # noqa: BLE001 - a font MuPDF cannot open again
            continue
    return None


def remove(doc: pymupdf.Document, pno: int, boxes: list[pymupdf.Rect]) -> None:
    """Take the letters under *boxes* out of the page; pictures, lines and the user's own redaction marks stay."""
    page = doc[pno]
    kept = []
    for a in list(page.annots(types=[pymupdf.PDF_ANNOT_REDACT])):
        kept.append((a.rect, a.info.get("title", "")))
        page.delete_annot(a)
    for r in boxes:
        page.add_redact_annot(r, fill=False, cross_out=False)
    page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE, graphics=pymupdf.PDF_REDACT_LINE_ART_NONE, text=pymupdf.PDF_REDACT_TEXT_REMOVE)
    for r, _who in kept:
        doc[pno].add_redact_annot(r, fill=(0, 0, 0))


def replace(doc: pymupdf.Document, line: Line, text: str, style: TextStyle | None = None) -> str:
    """Write *text* instead of the line. Returns the name of the substitute font, or "" when the original font was used."""
    style = style or line.style
    same_look = (style.family, style.bold, style.italic) == (line.style.family, line.style.bold, line.style.italic)
    keep = _embedded(doc, line.page, line.font, text) if same_look and text.strip() else None
    remove(doc, line.page, line.boxes)
    if not text.strip():
        return ""
    page = doc[line.page]
    if not page.is_wrapped:
        page.wrap_contents()
    turned = page.rotation               # text is written on the level page
    if turned:
        page.set_rotation(0)
    main = keep or style.font()
    x, y = line.origin
    tw = pymupdf.TextWriter(page.rect, color=rgb(style.color), opacity=style.opacity)
    if keep:
        rows = [[(t, keep)] for t in _wrap_with(keep, text, style, line)]
    else:
        rows = [r for r, _w in wrap(text, style, line.rect.width + 0.5 if line.rows > 1 else None)]
    marks = []
    for pieces in rows:
        cx = x
        for t, f in pieces:
            if t:
                tw.append((cx, y), t, font=f, fontsize=style.size)
                cx += f.text_length(t, fontsize=style.size)
        if style.underline:
            marks.append(((x, y + style.size * 0.12), (cx, y + style.size * 0.12)))
        if style.strike:
            marks.append(((x, y - style.size * 0.28), (cx, y - style.size * 0.28)))
        y += style.size * style.spacing
    turn = (pymupdf.Point(line.origin), pymupdf.Matrix(-line.angle)) if abs(line.angle) > 0.05 else None
    tw.write_text(page, morph=turn)
    for a, b in marks:
        page.draw_line(a, b, color=rgb(style.color), width=max(0.4, style.size / 16), morph=turn)
    if turned:
        page.set_rotation(turned)
    if keep:
        return ""
    return f"{style.family}" if main else ""


def _wrap_with(font: pymupdf.Font, text: str, style: TextStyle, line: Line) -> list[str]:
    if line.rows == 1:
        return text.split("\n")
    out = []
    for para in text.split("\n"):
        row = ""
        for word in para.split(" "):
            trial = f"{row} {word}" if row else word
            if row and font.text_length(trial, fontsize=style.size) > line.rect.width + 0.5:
                out.append(row)
                row = word
            else:
                row = trial
        out.append(row)
    return out
