"""Lays out text and draws it on a small PDF page; that page becomes a text box, stamp, watermark or page number."""
from __future__ import annotations

import json
from dataclasses import asdict, dataclass

import pymupdf

from minioffice.modules.pdf import fonts


@dataclass
class TextStyle:
    family: str = ""
    size: float = 12.0
    bold: bool = False
    italic: bool = False
    underline: bool = False
    strike: bool = False
    color: str = "000000"
    align: str = "left"            # left, center, right
    opacity: float = 1.0
    fill: str = ""                 # background, "" for none
    border: str = ""               # frame colour, "" for none
    border_width: float = 1.0
    spacing: float = 1.2           # line height / font size
    pad: float = 2.0

    def font(self) -> pymupdf.Font:
        return fonts.font(self.family or fonts.default_family(), self.bold, self.italic)


def rgb(value: str) -> tuple[float, float, float]:
    v = value.lstrip("#") or "000000"
    return int(v[0:2], 16) / 255, int(v[2:4], 16) / 255, int(v[4:6], 16) / 255


def hex_of(c: tuple | list | int | None) -> str:
    if c is None:
        return ""
    if isinstance(c, int):
        return f"{c & 0xFFFFFF:06X}"
    c = list(c)
    if len(c) == 1:
        c = c * 3
    if len(c) == 4:                # CMYK
        c = [(1 - min(1, x)) * (1 - min(1, c[3])) for x in c[:3]]
    return "".join(f"{round(max(0, min(1, x)) * 255):02X}" for x in c[:3]) if len(c) == 3 else ""


Run = tuple[str, pymupdf.Font]


def _width(pieces: list[Run], size: float) -> float:
    return sum(f.text_length(t, fontsize=size) for t, f in pieces)


def wrap(text: str, style: TextStyle, width: float | None) -> list[tuple[list[Run], float]]:
    """Lines of runs with their widths; *width* None keeps every line whole."""
    main = style.font()
    out: list[tuple[list[Run], float]] = []

    def measure(s: str) -> tuple[list[Run], float]:
        pieces = fonts.runs(s, main, style.bold, style.italic)
        return pieces, _width(pieces, style.size)

    for para in text.replace("\r\n", "\n").replace("\t", "    ").split("\n"):
        if width is None:
            out.append(measure(para))
            continue
        line = ""
        for word in para.split(" "):
            trial = word if not line else line + " " + word
            if measure(trial)[1] <= width + 0.01:
                line = trial
                continue
            if line:
                out.append(measure(line))
            line = word
            while line and measure(line)[1] > width:       # one word wider than the box
                k = len(line) - 1
                while k > 1 and measure(line[:k])[1] > width:
                    k -= 1
                if k < 1 or len(line) == 1:
                    break
                out.append(measure(line[:k]))
                line = line[k:]
        out.append(measure(line))
    return out


def size_of(text: str, style: TextStyle, width: float | None = None) -> tuple[float, float]:
    """Room needed by the text; with *width* it is wrapped to that width."""
    inner = None if width is None else max(1.0, width - 2 * style.pad)
    lines = wrap(text, style, inner)
    w = width if width is not None else max((x for _r, x in lines), default=0) + 2 * style.pad + 0.5
    return max(4.0, w), len(lines) * style.size * style.spacing + 2 * style.pad


def draw(page: pymupdf.Page, rect: pymupdf.Rect, text: str, style: TextStyle, middle: bool = False) -> None:
    """Write the text into *rect* of a page."""
    if style.fill or style.border:
        bw = style.border_width if style.border else 0
        box = rect + (bw / 2, bw / 2, -bw / 2, -bw / 2)
        page.draw_rect(box, color=rgb(style.border) if style.border else None, fill=rgb(style.fill) if style.fill else None, width=bw,
                       stroke_opacity=style.opacity, fill_opacity=style.opacity)
    lines = wrap(text, style, max(1.0, rect.width - 2 * style.pad) if rect.width else None)
    main = style.font()
    step = style.size * style.spacing
    asc, desc = main.ascender, main.descender
    y = rect.y0 + style.pad + (step - (asc - desc) * style.size) / 2 + asc * style.size
    if middle:
        y += max(0.0, (rect.height - 2 * style.pad - step * len(lines)) / 2)
    tw = pymupdf.TextWriter(page.rect, color=rgb(style.color), opacity=style.opacity)
    marks = []
    for pieces, w in lines:
        free = rect.width - 2 * style.pad - w
        x = rect.x0 + style.pad + (free / 2 if style.align == "center" else free if style.align == "right" else 0)
        x0 = x
        for t, f in pieces:
            if t:
                tw.append((x, y), t, font=f, fontsize=style.size)
                x += f.text_length(t, fontsize=style.size)
        if w > 0 and style.underline:
            marks.append((x0, y + style.size * 0.12, x))
        if w > 0 and style.strike:
            marks.append((x0, y - style.size * 0.28, x))
        y += step
    if any(t.strip() for pieces, _w in lines for t, _f in pieces):
        tw.write_text(page)
    for a, yy, b in marks:
        page.draw_line((a, yy), (b, yy), color=rgb(style.color), width=max(0.4, style.size / 16), stroke_opacity=style.opacity)


def text_page(text: str, style: TextStyle, width: float | None = None, height: float | None = None, angle: float = 0, middle: bool = False) -> pymupdf.Document:
    """A one-page document that just holds the text, turned by *angle* degrees (counterclockwise)."""
    w, h = size_of(text, style, width)
    h = max(h, height or 0)
    src = pymupdf.open()
    page = src.new_page(width=w, height=h)
    draw(page, page.rect, text, style, middle)
    if any(not t.isascii() for t in text) or style.family:
        try:
            src.subset_fonts()
        except Exception:  # noqa: BLE001 - a font that cannot be cut down stays whole
            pass
    if angle % 360 == 0:
        return src
    import math

    a = math.radians(angle)
    W, H = abs(w * math.cos(a)) + abs(h * math.sin(a)), abs(w * math.sin(a)) + abs(h * math.cos(a))
    out = pymupdf.open()
    turned = out.new_page(width=W, height=H)
    turned.show_pdf_page(turned.rect, src, rotate=angle, keep_proportion=True)
    return out


def image_page(data: bytes, opacity: float = 1.0) -> pymupdf.Document:
    """A one-page document filled by a picture (EXIF rotation applied by Pillow)."""
    import io

    from PIL import Image, ImageOps

    im = Image.open(io.BytesIO(data))
    im = ImageOps.exif_transpose(im)
    keep = im.format in ("JPEG", "PNG") or data[:3] == b"\xff\xd8\xff" or data[:4] == b"\x89PNG"
    turned = Image.open(io.BytesIO(data)).getexif().get(274, 1) not in (0, 1)
    if opacity < 1 or turned or not keep:
        im = im.convert("RGBA")
        if opacity < 1:
            im.putalpha(im.getchannel("A").point(lambda v: round(v * opacity)))
        buf = io.BytesIO()
        im.save(buf, "PNG")
        data = buf.getvalue()
    dpi = im.info.get("dpi", (96, 96))[0] or 96
    k = 72 / (float(dpi) if 30 <= float(dpi) <= 1200 else 96)
    src = pymupdf.open()
    page = src.new_page(width=max(1, im.width * k), height=max(1, im.height * k))
    page.insert_image(page.rect, stream=data)
    return src


def dump(text: str, style: TextStyle, **more: object) -> str:
    return json.dumps({"text": text, "style": asdict(style), **more}, ensure_ascii=False)


def parse(data: str) -> tuple[str, TextStyle, dict]:
    """The reverse of :func:`dump`; damaged data gives an empty text."""
    try:
        d = json.loads(data)
        known = {k: v for k, v in d.get("style", {}).items() if k in TextStyle.__dataclass_fields__}
        return str(d.get("text", "")), TextStyle(**known), d
    except (ValueError, TypeError, AttributeError):
        return "", TextStyle(), {}
