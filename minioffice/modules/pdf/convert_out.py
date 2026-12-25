"""PDF to Word, Excel, PowerPoint, pictures, text and HTML. Each target has its own engine; every engine works on a copy in a worker thread."""
from __future__ import annotations

import io
import re
from collections import Counter
from pathlib import Path
from typing import Any, Callable

import pymupdf

from minioffice.modules.pdf import fonts
from minioffice.modules.pdf.pdf_io import PdfError
from minioffice.modules.pdf.textbox import hex_of

from minioffice.i18n import tr

pymupdf.no_recommend_layout()

Progress = Callable[[int, int], None]
_XML_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")


def _nothing(_a: int, _b: int) -> None:
    pass


def _ok(text: str) -> str:
    return _XML_BAD.sub("", text)


def tables(page: pymupdf.Page) -> list[Any]:
    """Tables drawn with lines (MuPDF's own finder, without its optional AI layout model)."""
    try:
        got = page.find_tables(use_layout=False).tables
    except Exception:  # noqa: BLE001 - odd drawings; the page is then converted without tables
        return []
    return [t for t in got if t.row_count > 1 and t.col_count > 1]


def _pictures(doc: pymupdf.Document, page: pymupdf.Page) -> list[tuple[pymupdf.Rect, bytes]]:
    from minioffice.modules.pdf import content

    out = []
    for i in page.get_image_info(xrefs=True):
        r = pymupdf.Rect(i["bbox"]) & (page.rect * page.derotation_matrix)
        if not i["xref"] or r.is_empty or r.width < 4 or r.height < 4:
            continue
        try:
            data, _ext = content.image_bytes(doc, i["xref"])
            t = i["transform"]
            if abs(t[1]) > 0.01 or abs(t[2]) > 0.01 or t[0] < 0 or t[3] < 0:       # turned or mirrored: take it as it looks
                data = page.get_pixmap(clip=r, dpi=200).tobytes("png")
            out.append((r, data))
        except Exception:  # noqa: BLE001 - unreadable picture
            continue
    return out


def _blocks(page: pymupdf.Page, skip: list[pymupdf.Rect]) -> list[dict]:
    """Text blocks outside of *skip*; rows are merged and carry their spans."""
    out = []
    for b in page.get_text("dict", flags=pymupdf.TEXT_PRESERVE_WHITESPACE, sort=False)["blocks"]:
        rows = []
        for ln in b.get("lines", ()):
            r = pymupdf.Rect(ln["bbox"])
            spans = [s for s in ln["spans"] if s["text"]]
            if not "".join(s["text"] for s in spans).strip() or any(t.contains((r.tl + r.br) / 2) for t in skip):
                continue
            base = spans[0]["origin"][1]
            if rows and abs(rows[-1]["base"] - base) < max(2, spans[0]["size"] * 0.3) and r.x0 >= rows[-1]["rect"].x1 - 1:
                rows[-1]["gaps"].append((len(rows[-1]["spans"]), r.x0 - rows[-1]["rect"].x1))
                rows[-1]["spans"] += spans
                rows[-1]["rect"] |= r
            else:
                rows.append({"rect": r, "spans": spans, "base": base, "gaps": [], "dir": ln["dir"]})
        if rows:
            rect = pymupdf.Rect(rows[0]["rect"])
            for x in rows[1:]:
                rect |= x["rect"]
            out.append({"rect": rect, "rows": rows})
    return out


def _look(span: dict) -> tuple[str, float, bool, bool, str]:
    base, bold, italic = fonts.split_name(span["font"])
    name = {"arialmt": "Arial", "helvetica": "Arial", "timesnewromanps": "Times New Roman", "timesnewromanpsmt": "Times New Roman", "times": "Times New Roman",
            "couriernewps": "Courier New", "couriernewpsmt": "Courier New", "courier": "Courier New"}.get(base.lower().replace(" ", ""), re.sub(r"(?<=[a-z])(?=[A-Z])", " ", base))
    return name, round(span["size"] * 2) / 2, bold or bool(span["flags"] & 16), italic or bool(span["flags"] & 2), hex_of(span["color"])


def _align(rect: pymupdf.Rect, rows: list[dict], left: float, right: float) -> str:
    wide = right - left
    if len(rows) == 1 or all(abs(r["rect"].x0 - rect.x0) > 3 for r in rows[1:]):
        a, b = min(r["rect"].x0 for r in rows) - left, right - max(r["rect"].x1 for r in rows)
        if abs(a - b) < wide * 0.03 and a > wide * 0.08:
            return "center"
        if b < wide * 0.02 and a > wide * 0.3:
            return "right"
    if len(rows) > 2 and all(abs(r["rect"].x1 - rect.x1) < 2 for r in rows[:-1]) and all(abs(r["rect"].x0 - rect.x0) < 2 for r in rows[1:]):
        return "justify"
    return "left"


# --------------------------------------------------------------- Word
def to_docx(doc: pymupdf.Document, pages: list[int], out: Path, progress: Progress = _nothing) -> dict[str, int]:
    """Paragraphs with their fonts, tables and pictures in reading order. The text flows; places are not kept to the millimetre."""
    import docx
    from docx.enum.section import WD_ORIENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor

    d = docx.Document()
    normal = d.styles["Normal"]
    normal.paragraph_format.space_after = Pt(0)
    made = Counter()
    sizes = Counter(round(s["size"]) for i in pages for b in doc[i].get_text("dict", flags=0)["blocks"] for ln in b.get("lines", ()) for s in ln["spans"] for _c in s["text"])
    body = sizes.most_common(1)[0][0] if sizes else 11
    for n, i in enumerate(pages):
        progress(n, len(pages))
        page = doc[i]
        flat = page.rect * page.derotation_matrix
        found = tables(page)
        areas = [pymupdf.Rect(t.bbox) for t in found]
        blocks = _blocks(page, areas)
        pics = _pictures(doc, page)
        w, h = page.rect.width, page.rect.height
        if n == 0:
            sec = d.sections[0]
        elif (round(w), round(h)) != (round(d.sections[-1].page_width.pt), round(d.sections[-1].page_height.pt)):
            sec = d.add_section()
        else:
            sec = None
            last = d.paragraphs[-1] if d.paragraphs and d.element.body[-2].tag == qn("w:p") else d.add_paragraph()
            last.add_run().add_break(WD_BREAK.PAGE)
        everything = [b["rect"] for b in blocks] + areas + [p[0] for p in pics]
        left = max(18.0, min((r.x0 for r in everything), default=56))
        right = min(flat.x1 - 18, max((r.x1 for r in everything), default=flat.x1 - 56))
        if sec is not None:
            sec.page_width, sec.page_height = Pt(w), Pt(h)
            sec.orientation = WD_ORIENT.LANDSCAPE if w > h else WD_ORIENT.PORTRAIT
            sec.left_margin, sec.right_margin = Pt(min(left, w * 0.3)), Pt(max(18.0, min(flat.x1 - right, w * 0.3)))
            sec.top_margin = Pt(max(18.0, min((r.y0 for r in everything), default=56)) * 0.95)
            sec.bottom_margin = Pt(28)
        items = [(b["rect"], "text", b) for b in blocks] + [(r, "table", t) for r, t in zip(areas, found)] + [(r, "image", p) for r, p in pics]
        y = min((r.y0 for r in everything), default=0)
        for r, kind, what in _reading_order(items, flat):
            if kind == "text":
                y = _word_text(d, what, r, y, left, right, body, WD_ALIGN_PARAGRAPH, Pt, RGBColor, qn)
                made["paragraphs"] += 1
            elif kind == "table":
                rows = what.extract()
                t = d.add_table(rows=len(rows), cols=max(len(x) for x in rows))
                t.style = "Table Grid"
                for a, row in enumerate(rows):
                    for b, v in enumerate(row):
                        if v is not None:
                            t.cell(a, b).text = _ok(v)
                _word_spans(t, what)
                d.add_paragraph()
                made["tables"] += 1
            else:
                para = d.add_paragraph()
                para.paragraph_format.space_before = Pt(max(0, min(40, r.y0 - y)))
                if abs((r.x0 - left) - (right - r.x1)) < 12 and r.x0 - left > 8:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                try:
                    para.add_run().add_picture(io.BytesIO(what), width=Pt(min(r.width, right - left)))
                    made["images"] += 1
                except Exception:  # noqa: BLE001 - a kind of picture Word does not take
                    para.add_run().add_picture(io.BytesIO(pymupdf.Pixmap(what).tobytes("png")), width=Pt(min(r.width, right - left)))
                    made["images"] += 1
            y = r.y1
    m = doc.metadata or {}
    d.core_properties.title, d.core_properties.author = (m.get("title") or "")[:255], (m.get("author") or "")[:255]
    d.save(str(out))
    return dict(made)


def _reading_order(items: list[tuple], flat: pymupdf.Rect) -> list[tuple]:
    """Top to bottom; two columns are read one after the other when nothing crosses the middle between them."""
    items = sorted(items, key=lambda x: (x[0].y0, x[0].x0))
    out: list[tuple] = []
    group: list[tuple] = []
    mid = (flat.x0 + flat.x1) / 2

    def flush() -> None:
        lefts, rights = [x for x in group if x[0].x1 <= mid + 6], [x for x in group if x[0].x0 >= mid - 6]
        if len(lefts) > 1 and len(rights) > 1:
            out.extend(lefts + rights)
        else:
            out.extend(group)
        group.clear()
    for it in items:
        if it[0].x0 < mid - 6 and it[0].x1 > mid + 6:
            flush()
            out.append(it)
        else:
            group.append(it)
    flush()
    return out


def _word_text(d: Any, b: dict, r: pymupdf.Rect, y: float, left: float, right: float, body: float, AL: Any, Pt: Any, RGBColor: Any, qn: Any) -> float:
    rows = b["rows"]
    big = max(s["size"] for x in rows for s in x["spans"])
    text = " ".join("".join(s["text"] for s in x["spans"]).strip() for x in rows)
    heading = len(text) < 120 and len(rows) <= 2 and big > body * 1.18
    p = d.add_paragraph(style=("Heading 1" if big > body * 1.6 else "Heading 2") if heading else None)
    how = _align(r, rows, left, right)
    p.alignment = {"center": AL.CENTER, "right": AL.RIGHT, "justify": AL.JUSTIFY}.get(how)
    f = p.paragraph_format
    f.space_before = Pt(max(0, min(48, r.y0 - y)))
    f.space_after = Pt(0)
    if how in ("left", "justify") and r.x0 - left > 6:
        f.left_indent = Pt(r.x0 - left)
    first = rows[0]["rect"].x0 - r.x0
    if len(rows) > 1 and first > 4 and how != "center":
        f.first_line_indent = Pt(first)
    for k, x in enumerate(rows):
        gaps = dict(x["gaps"])
        if k:
            short = rows[k - 1]["rect"].x1 < r.x1 - r.width * 0.25
            if short or re.match(r"\s*(?:[-•–▪]|\d+[.)])\s", x["spans"][0]["text"] + " "):
                p.add_run().add_break()
            elif p.runs and not p.runs[-1].text.endswith((" ", "-")):
                p.add_run(" ")
        for j, s in enumerate(x["spans"]):
            t = _ok(s["text"])
            if gaps.get(j, 0) > s["size"]:
                p.add_run("\t")
            elif j in gaps and p.runs and not p.runs[-1].text.endswith(" "):
                p.add_run(" ")
            run = p.add_run(t)
            name, size, bold, italic, color = _look(s)
            run.font.name, run.font.size = name, Pt(max(1, size))
            rp = run._element.get_or_add_rPr()
            rp.rFonts.set(qn("w:eastAsia"), name)
            rp.rFonts.set(qn("w:cs"), name)
            run.font.bold, run.font.italic = bold or (False if heading else None), italic or None
            if color and (color != "000000" or heading):
                run.font.color.rgb = RGBColor.from_string(color)
            if s["flags"] & 1:
                run.font.superscript = True
    return r.y1


def _word_spans(t: Any, table: Any) -> None:
    """Merge the cells that the finder reports as part of a wider or taller one."""
    try:
        rows = table.rows
        xs = sorted({round(c[0], 1) for r in rows for c in r.cells if c} | {round(c[2], 1) for r in rows for c in r.cells if c})
        for a, r in enumerate(rows):
            for b, c in enumerate(r.cells):
                if not c:
                    continue
                last = b
                while last + 1 < len(r.cells) and r.cells[last + 1] is None and len(xs) > last + 1 and c[2] > xs[last + 1] + 1:
                    last += 1
                if last > b:
                    text = t.cell(a, b).text
                    t.cell(a, b).merge(t.cell(a, last)).text = text
    except Exception:  # noqa: BLE001 - the text is there, only the merging is lost
        return


# -------------------------------------------------------------- Excel
_NUMBER = re.compile(r"[-+(]?\s*\d[\d.,\s]*\)?\s*%?$")


def number(text: str) -> float | int | str:
    """Numbers become numbers; text with leading zeros, dates and codes stay text. Understands 1.234,5 and 1,234.5."""
    s = text.strip()
    if not _NUMBER.fullmatch(s) or re.match(r"0\d", s):
        return text
    neg, pct = s.startswith(("-", "(")), s.endswith("%")
    core = re.sub(r"[^\d.,]", "", s)
    if re.search(r"\d\s+\d", s) and not re.fullmatch(r"\D*\d{1,3}(\s\d{3})+([.,]\d+)?\D*", s):
        return text
    if "." in core and "," in core:
        dec = max(core.rfind("."), core.rfind(","))
        thou = "," if core[dec] == "." else "."
        if not re.fullmatch(rf"\d{{1,3}}(\{thou}\d{{3}})+", core[:dec]):
            return text
        core = core[:dec].replace(thou, "") + "." + core[dec + 1:]
    elif re.fullmatch(r"\d{1,3}([.,]\d{3})+", core):
        if len(set(re.sub(r"\d", "", core))) > 1:
            return text
        core = re.sub(r"[.,]", "", core)
    elif core.count(",") + core.count(".") == 1:
        core = core.replace(",", ".")
    elif re.search(r"[.,]", core):
        return text
    if len(core.replace(".", "")) > 15:
        return text
    v = float(core)
    v = -v if neg else v
    return v / 100 if pct else (int(v) if v == int(v) and "." not in core else v)


def to_xlsx(doc: pymupdf.Document, pages: list[int], out: Path, progress: Progress = _nothing) -> dict[str, int]:
    """A sheet for every table; a page without a table gives a sheet with its text, columns taken from the gaps between words."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    wb.remove(wb.active)
    thin = Side(style="thin", color="999999")
    made = Counter()
    for n, i in enumerate(pages):
        progress(n, len(pages))
        page = doc[i]
        found = tables(page)
        for k, t in enumerate(found):
            ws = wb.create_sheet(tr("Trang {n}", n=i + 1) + (f" ({k + 1})" if len(found) > 1 else ""))
            made["tables"] += 1
            for a, row in enumerate(t.extract(), 1):
                for b, v in enumerate(row, 1):
                    if v is not None:
                        _cell(ws, a, b, v).border = Border(thin, thin, thin, thin)
                        ws.cell(a, b).alignment = Alignment(wrap_text="\n" in v, vertical="top")
                        if a == 1:
                            ws.cell(a, b).font = Font(bold=True)
        if not found:
            grid = _grid(page)
            if grid:
                ws = wb.create_sheet(tr("Trang {n}", n=i + 1))
                made["texts"] += 1
                for a, row in enumerate(grid, 1):
                    for b, v in row.items():
                        _cell(ws, a, b + 1, v)
    if not wb.sheetnames:
        raise PdfError(tr("Các trang này không có chữ. Nếu là bản quét, hãy chạy Nhận dạng chữ (OCR) trước."))
    for ws in wb.worksheets:
        for col in ws.columns:
            longest = max((max(len(x) for x in str(c.value).split("\n")) for c in col if c.value is not None), default=0)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(60, max(8.4, longest + 2))
    wb.save(str(out))
    return dict(made)


def _cell(ws: Any, a: int, b: int, text: str) -> Any:
    c = ws.cell(a, b)
    v = number(_ok(text))
    c.value = v
    if isinstance(v, str) and v[:1] in "=+-@":
        c.data_type = "s"                       # text from a PDF never becomes a formula
    elif not isinstance(v, str) and text.strip().endswith("%"):
        c.number_format = "0.##%"
    return c


def _grid(page: pymupdf.Page) -> list[dict[int, str]]:
    words = page.get_text("words", sort=True)
    if not words:
        return []
    rows: list[list] = []
    for w in sorted(words, key=lambda w: ((w[1] + w[3]) / 2, w[0])):
        mid = (w[1] + w[3]) / 2
        if rows and abs(rows[-1][0] - mid) < (w[3] - w[1]) * 0.5:
            rows[-1][1].append(w)
        else:
            rows.append([mid, [w]])
    cells = []
    for _m, ws in rows:
        ws.sort(key=lambda w: w[0])
        row = [[ws[0][0], ws[0][2], ws[0][4]]]
        for w in ws[1:]:
            if w[0] - row[-1][1] > (w[3] - w[1]) * 0.9:
                row.append([w[0], w[2], w[4]])
            else:
                row[-1][1], row[-1][2] = w[2], row[-1][2] + " " + w[4]
        cells.append(row)
    starts: list[float] = []
    for x in sorted(c[0] for r in cells for c in r):
        if not starts or x - starts[-1] > 12:
            starts.append(x)
    return [{max(k for k, s in enumerate(starts) if s <= c[0] + 0.01): c[2] for c in r} for r in cells]


# --------------------------------------------------------- PowerPoint
def _apart(blocks: list[dict]) -> list[dict]:
    """Blocks with wide gaps inside their rows (tables, tabs) become a box for each piece, so every piece stays in its place."""
    out = []
    for b in blocks:
        if not any(g > x["spans"][k]["size"] for x in b["rows"] for k, g in x["gaps"]):
            out.append(b)
            continue
        for x in b["rows"]:
            cuts = [0, *(k for k, g in x["gaps"] if g > x["spans"][k]["size"]), len(x["spans"])]
            for a, z in zip(cuts, cuts[1:]):
                rect = pymupdf.Rect(x["spans"][a]["bbox"])
                for s in x["spans"][a:z]:
                    rect |= s["bbox"]
                out.append({"rect": rect, "rows": [{"rect": rect, "spans": x["spans"][a:z], "base": x["base"], "gaps": []}]})
    return out


def to_pptx(doc: pymupdf.Document, pages: list[int], out: Path, progress: Progress = _nothing) -> dict[str, int]:
    """One slide for a page: drawings become the background picture, text stays text and pictures stay pictures, all in their places."""
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_ANCHOR
    from pptx.util import Pt

    from minioffice.modules.pdf import textedit

    prs = Presentation()
    first = doc[pages[0]].rect
    prs.slide_width, prs.slide_height = Pt(first.width), Pt(first.height)
    made = Counter()
    for n, i in enumerate(pages):
        progress(n, len(pages))
        page = doc[i]
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        k = min(first.width / page.rect.width, first.height / page.rect.height)
        dx, dy = (first.width - page.rect.width * k) / 2, (first.height - page.rect.height * k) / 2
        spin = page.rotation_matrix
        blocks, pics = _blocks(page, []), _pictures(doc, page)
        level = page.rotation == 0
        with pymupdf.open() as tmp:             # what is left when text and pictures are taken away
            tmp.insert_pdf(doc, from_page=i, to_page=i)
            if level:
                textedit.remove(tmp, 0, [textedit._shrunk(s) for b in blocks for x in b["rows"] for s in x["spans"]])
                from minioffice.modules.pdf import content

                content.delete(tmp, [o for o in content.objects(tmp, 0) if o.kind == "image"])
            pix = tmp[0].get_pixmap(dpi=150, alpha=False)
            if not pix.is_unicolor or pix.pixel(0, 0) != (255, 255, 255):
                slide.shapes.add_picture(io.BytesIO(pix.tobytes("png")), Pt(dx), Pt(dy), Pt(page.rect.width * k), Pt(page.rect.height * k))
                made["backgrounds"] += 1
        if not level:                            # a turned page stays a picture
            continue
        for r, data in pics:
            r = r * spin
            try:
                slide.shapes.add_picture(io.BytesIO(data), Pt(dx + r.x0 * k), Pt(dy + r.y0 * k), Pt(r.width * k), Pt(r.height * k))
            except Exception:  # noqa: BLE001
                slide.shapes.add_picture(io.BytesIO(pymupdf.Pixmap(data).tobytes("png")), Pt(dx + r.x0 * k), Pt(dy + r.y0 * k), Pt(r.width * k), Pt(r.height * k))
            made["images"] += 1
        for b in _apart(blocks):
            r = b["rect"]
            box = slide.shapes.add_textbox(Pt(dx + r.x0 * k - 1), Pt(dy + r.y0 * k), Pt(r.width * k * 1.04 + 4), Pt(r.height * k))
            tf = box.text_frame
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.word_wrap, tf.vertical_anchor = False, MSO_ANCHOR.TOP
            for j, x in enumerate(b["rows"]):
                p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
                for s in x["spans"]:
                    run = p.add_run()
                    run.text = _ok(s["text"])
                    name, size, bold, italic, color = _look(s)
                    run.font.name, run.font.size, run.font.bold, run.font.italic = name, Pt(max(1, size * k)), bold, italic
                    run.font.color.rgb = RGBColor.from_string(color or "000000")
            made["texts"] += 1
    prs.core_properties.title = ((doc.metadata or {}).get("title") or "")[:255]
    prs.core_properties.author = ((doc.metadata or {}).get("author") or "")[:255]
    prs.save(str(out))
    return dict(made)


# ----------------------------------------------------- simple targets
def to_images(doc: pymupdf.Document, pages: list[int], folder: Path, stem: str, ext: str = "png", dpi: int = 150, progress: Progress = _nothing) -> list[Path]:
    out = []
    width = len(str(doc.page_count))
    for n, i in enumerate(pages):
        progress(n, len(pages))
        p = folder / f"{stem}_{i + 1:0{width}d}.{ext}"
        pix = doc[i].get_pixmap(dpi=dpi, alpha=False)
        p.write_bytes(pix.tobytes("jpg", jpg_quality=90) if ext == "jpg" else pix.tobytes(ext))
        out.append(p)
    return out


def to_text(doc: pymupdf.Document, pages: list[int], out: Path, progress: Progress = _nothing) -> dict[str, int]:
    parts = []
    for n, i in enumerate(pages):
        progress(n, len(pages))
        parts.append(doc[i].get_text(sort=True).rstrip())
    text = "\n\n\f".join(parts)
    if not text.strip():
        raise PdfError(tr("Các trang này không có chữ. Nếu là bản quét, hãy chạy Nhận dạng chữ (OCR) trước."))
    out.write_text(text, encoding="utf-8-sig", newline="\r\n")
    return {"letters": len("".join(text.split()))}


def to_html(doc: pymupdf.Document, pages: list[int], out: Path, progress: Progress = _nothing) -> dict[str, int]:
    from html import escape

    title = escape((doc.metadata or {}).get("title") or out.stem)
    with out.open("w", encoding="utf-8") as fh:
        fh.write(f'<!DOCTYPE html>\n<html><head><meta charset="utf-8"><title>{title}</title>\n<style>body{{background:#ddd;margin:0;padding:12px}}'
                 "body>div{position:relative;background:#fff;margin:0 auto 14px;box-shadow:0 1px 4px #888;overflow:hidden}p{margin:0}</style></head><body>\n")
        for n, i in enumerate(pages):
            progress(n, len(pages))
            fh.write(doc[i].get_text("html"))
        fh.write("</body></html>\n")
    return {"pages": len(pages)}


ENGINES: dict[str, tuple[str, str, Callable[..., dict[str, int]]]] = {
    "docx": (tr("Word (*.docx)"), "Word", to_docx), "xlsx": (tr("Excel (*.xlsx)"), "Excel", to_xlsx), "pptx": (tr("PowerPoint (*.pptx)"), "PowerPoint", to_pptx),
    "txt": (tr("Văn bản (*.txt)"), "TXT", to_text), "html": (tr("Trang web (*.html)"), "HTML", to_html),
}


def run(data: bytes, ext: str, pages: list[int], out: Path, progress: Progress = _nothing) -> dict[str, int]:
    """Convert pages of a copy of the document and check that the file can be read again before calling it done."""
    from minioffice.core.file_manager import safe_save

    made: dict[str, int] = {}

    def write(tmp: Path) -> None:
        with pymupdf.open(stream=data, filetype="pdf") as doc:
            if ext == "html" and not (doc.metadata or {}).get("title"):
                doc.set_metadata({**(doc.metadata or {}), "title": out.stem})        # *tmp* has a name of its own
            made.update(ENGINES[ext][2](doc, pages, tmp, progress))
        check(tmp, ext)
    safe_save(out, write)
    return made


def check(path: Path, ext: str) -> None:
    if ext == "docx":
        import docx

        docx.Document(str(path))
    elif ext == "xlsx":
        from openpyxl import load_workbook

        load_workbook(str(path)).close()
    elif ext == "pptx":
        from pptx import Presentation

        Presentation(str(path))
    if path.stat().st_size == 0:
        raise PdfError(tr("Tệp tạo ra bị rỗng"))
