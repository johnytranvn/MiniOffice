"""Pages of a worksheet: splitting into pages, drawing a page, printing and PDF export (no LibreOffice needed).

The settings are the worksheet's own (paper, margins, scale, print area, titles, breaks), so Excel prints the same
layout as far as fonts and column widths allow.
"""
from __future__ import annotations

import datetime as _dt
import re
from dataclasses import dataclass
from typing import Any

from openpyxl.utils.cell import column_index_from_string, get_column_letter, range_boundaries
from PySide6.QtCore import QMarginsF, QPointF, QRectF, QSizeF, Qt
from PySide6.QtGui import QColor, QFont, QImage, QPageLayout, QPageSize, QPainter, QPdfWriter, QPen

from minioffice.i18n import tr
from minioffice.modules.sheet import objects as ob
from minioffice.modules.sheet.model import SheetModel
from minioffice.modules.sheet.workspace.cell_painter import CellPainter, paper_colors

PAPERS = {  # openpyxl/Excel paper code -> (label, width mm, height mm)
    9: (tr("A4"), 210.0, 297.0), 8: (tr("A3"), 297.0, 420.0), 11: (tr("A5"), 148.0, 210.0), 1: (tr("Letter"), 215.9, 279.4),
    5: (tr("Legal"), 215.9, 355.6), 13: (tr("B5"), 182.0, 257.0), 7: (tr("Executive"), 184.2, 266.7), 3: (tr("Tabloid"), 279.4, 431.8),
}
MARGINS = {  # inches: left, right, top, bottom, header, footer
    "normal": (tr("Thường"), (0.7, 0.7, 0.75, 0.75, 0.3, 0.3)), "narrow": (tr("Hẹp"), (0.25, 0.25, 0.75, 0.75, 0.3, 0.3)),
    "wide": (tr("Rộng"), (1.0, 1.0, 1.0, 1.0, 0.5, 0.5)),
}
HEAD_W, HEAD_H = 36.0, 20.0    # printed row/column headings, px at 100 %
MAX_PAGES = 2000


@dataclass
class Page:
    rows: list[int]
    cols: list[int]
    title_rows: list[int]
    title_cols: list[int]
    number: int = 1


@dataclass
class Layout:
    pages: list[Page]
    scale: float
    paper: tuple[float, float]                      # px at 96 dpi
    margins: tuple[float, float, float, float]      # left, top, right, bottom in px


def paper_size(ws: Any) -> tuple[float, float]:
    try:
        code = int(ws.page_setup.paperSize or 9)
    except (TypeError, ValueError):
        code = 9
    _l, w, h = PAPERS.get(code, PAPERS[9])
    if ws.page_setup.orientation == "landscape":
        w, h = h, w
    return w / 25.4 * 96, h / 25.4 * 96


def print_ranges(ws: Any) -> list[tuple[int, int, int, int]]:
    """Areas to print as (r1, c1, r2, c2): the print area, or the used part with its floating objects."""
    if ws.print_area:
        out = []
        areas = ws.print_area if isinstance(ws.print_area, (list, tuple)) else re.split(r",(?=(?:[^']*'[^']*')*[^']*$)", str(ws.print_area))
        for part in areas:
            try:
                c1, r1, c2, r2 = range_boundaries(part.split("!")[-1].replace("$", ""))
                out.append((r1 or 1, c1 or 1, r2 or ws.max_row, c2 or ws.max_column))
            except ValueError:
                continue
        if out:
            return out
    rows = [r for (r, _c), v in ws._cells.items() if v.value not in (None, "") or v.has_style]
    cols = [c for (_r, c), v in ws._cells.items() if v.value not in (None, "") or v.has_style]
    r2, c2 = max(rows, default=0), max(cols, default=0)
    m = ob.Metrics(ws)
    for o in [*ws._images, *ws._charts]:
        q = ob.rect_of(m, o)
        r, c, _y, _x = m.cell_at(q.right(), q.bottom())
        r2, c2 = max(r2, r), max(c2, c)
    return [(1, 1, r2, c2)] if r2 and c2 else []


def _titles(ws: Any) -> tuple[list[int], list[int]]:
    rows: list[int] = []
    cols: list[int] = []
    if ws.print_title_rows:
        a, b = str(ws.print_title_rows).replace("$", "").split(":")
        rows = list(range(int(a), int(b) + 1))
    if ws.print_title_cols:
        a, b = str(ws.print_title_cols).replace("$", "").split(":")
        cols = list(range(column_index_from_string(a), column_index_from_string(b) + 1))
    return rows, cols


def _split(items: list[int], size: Any, room: float, breaks: set[int]) -> list[list[int]]:
    out: list[list[int]] = [[]]
    used = 0.0
    for i in items:
        s = size(i)
        if out[-1] and used + s > room + 0.5:
            out.append([])
            used = 0.0
        out[-1].append(i)
        used += s
        if i in breaks:
            out.append([])
            used = 0.0
    return [g for g in out if g]


def layout(ws: Any, auto: dict[int, int] | None = None) -> Layout:
    m = ob.Metrics(ws, auto)
    pw, ph = paper_size(ws)
    pm = ws.page_margins
    margins = tuple(float(v or 0) * 96 for v in (pm.left, pm.top, pm.right, pm.bottom))
    room_w, room_h = max(50.0, pw - margins[0] - margins[2]), max(50.0, ph - margins[1] - margins[3])
    heads = bool(ws.print_options.headings)
    title_rows, title_cols = _titles(ws)
    ranges = print_ranges(ws)
    size_w = {}

    def w(c: int) -> float:
        if c not in size_w:
            size_w[c] = m.col_width(c)
        return size_w[c]

    def spans(area: tuple[int, int, int, int]) -> tuple[list[int], list[int]]:
        r1, c1, r2, c2 = area
        return [r for r in range(r1, r2 + 1) if m.row_height(r) > 0], [c for c in range(c1, c2 + 1) if w(c) > 0]

    parts = [spans(a) for a in ranges]
    fit = bool(ws.sheet_properties.pageSetUpPr and ws.sheet_properties.pageSetUpPr.fitToPage)
    row_breaks = {b.id for b in ws.row_breaks.brk}
    col_breaks = {b.id for b in ws.col_breaks.brk}

    def split(scale: float) -> list[Page]:
        pages: list[Page] = []
        rw, rh = room_w / scale - (HEAD_W if heads else 0), room_h / scale - (HEAD_H if heads else 0)
        for rows, cols in parts:
            tr_h = sum(m.row_height(r) for r in title_rows)
            tc_w = sum(w(c) for c in title_cols)
            col_groups = _split(cols, w, max(30.0, rw - (tc_w if title_cols and cols and cols[0] <= title_cols[-1] else 0)),
                                set() if fit else col_breaks)
            row_groups = _split(rows, m.row_height, max(20.0, rh - tr_h), set() if fit else row_breaks)
            across = ws.page_setup.pageOrder == "overThenDown"
            pairs = [(rg, cg) for rg in row_groups for cg in col_groups] if across else [(rg, cg) for cg in col_groups for rg in row_groups]
            for rg, cg in pairs:
                pages.append(Page(rg, cg, [r for r in title_rows if r < rg[0]], [c for c in title_cols if c < cg[0]], len(pages) + 1))
                if len(pages) >= MAX_PAGES:
                    return pages
        return pages

    scale = 1.0
    if fit:
        nw = ws.page_setup.fitToWidth
        nh = ws.page_setup.fitToHeight
        nw, nh = 1 if nw is None else int(nw), 1 if nh is None else int(nh)
        for rows, cols in parts:
            tw, th = sum(w(c) for c in cols) + (HEAD_W if heads else 0), sum(m.row_height(r) for r in rows) + (HEAD_H if heads else 0)
            if nw and tw:
                scale = min(scale, room_w * nw / tw)
            if nh and th:
                scale = min(scale, room_h * nh / th)
        scale = max(0.1, scale)
        for _ in range(12):  # rounding at page edges may need a little less
            pages = split(scale)
            wide = max((len({tuple(p.cols) for p in pages}), 1))
            tall = max((len({tuple(p.rows) for p in pages}), 1))
            if (not nw or wide <= nw * len(parts)) and (not nh or tall <= nh * len(parts)):
                break
            scale *= 0.97
    elif ws.page_setup.scale:
        scale = max(0.1, min(4.0, int(ws.page_setup.scale) / 100))
    return Layout(split(scale), scale, (pw, ph), margins)  # type: ignore[arg-type]


def _header_text(code: str, ws: Any, page: int, pages: int, name: str) -> str:
    now = _dt.datetime.now()
    out = re.sub(r'&"[^"]*"|&K[0-9A-F]{6}|&\d+|&[BIUES]', "", code or "")
    for k, v in (("&P", str(page)), ("&N", str(pages)), ("&D", now.strftime("%d/%m/%Y")), ("&T", now.strftime("%H:%M")),
                 ("&A", ws.title), ("&F", name), ("&Z", ""), ("&G", ""), ("&&", "&")):
        out = out.replace(k, v)
    return out


def paint_page(p: QPainter, doc: Any, ws: Any, lay: Layout, page: Page, model: SheetModel | None = None, name: str = "",
               images: dict | None = None) -> None:
    """Draw one page; the painter is scaled so that one unit is 1/96 inch."""
    m = model or SheetModel(doc, ws, None, read_only=True)
    metrics = ob.Metrics(ws, m.auto_rows)
    heads, grid = bool(ws.print_options.headings), bool(ws.print_options.gridLines)
    cols, rows = page.title_cols + page.cols, page.title_rows + page.rows
    xs, ys = {}, {}
    x, y = (HEAD_W if heads else 0.0), (HEAD_H if heads else 0.0)
    for c in cols:
        xs[c] = x
        x += metrics.col_width(c)
    for r in rows:
        ys[r] = y
        y += metrics.row_height(r)
    s = lay.scale
    left, top = lay.margins[0], lay.margins[1]
    if ws.print_options.horizontalCentered:
        left += max(0.0, (lay.paper[0] - lay.margins[0] - lay.margins[2] - x * s) / 2)
    if ws.print_options.verticalCentered:
        top += max(0.0, (lay.paper[1] - lay.margins[1] - lay.margins[3] - y * s) / 2)
    p.save()
    p.setRenderHint(QPainter.RenderHint.TextAntialiasing)
    p.translate(left, top)
    p.scale(s, s)
    p.save()
    p.setClipRect(QRectF(-1, -1, x + 2, y + 2), Qt.ClipOperation.IntersectClip)

    def px(c: int) -> float:
        if c in xs:
            return xs[c]
        near = min(cols, key=lambda k: abs(k - c))
        return xs[near] + (sum(metrics.col_width(i) for i in range(near, c)) if c > near else -sum(metrics.col_width(i) for i in range(c, near)))

    def py(r: int) -> float:
        if r in ys:
            return ys[r]
        near = min(rows, key=lambda k: abs(k - r))
        return ys[near] + (sum(metrics.row_height(i) for i in range(near, r)) if r > near else -sum(metrics.row_height(i) for i in range(r, near)))

    painter = CellPainter(m, px, metrics.col_width, py, metrics.row_height, paper_colors(), 1.0, grid)
    for rg in (page.title_rows, page.rows):
        for cg in (page.title_cols, page.cols):
            if rg and cg:
                painter.paint(p, rg, cg)
    if grid:
        p.setPen(QPen(paper_colors().grid, 1))
        x0, y0 = (HEAD_W if heads else 0.0), (HEAD_H if heads else 0.0)
        p.drawLine(QPointF(x0, y0), QPointF(x, y0))
        p.drawLine(QPointF(x0, y0), QPointF(x0, y))
    ox, oy = px(page.cols[0]) - metrics.x(page.cols[0]), py(page.rows[0]) - metrics.y(page.rows[0])
    area = QRectF(px(page.cols[0]), py(page.rows[0]), x - px(page.cols[0]), y - py(page.rows[0]))
    p.setClipRect(area.adjusted(-1, -1, 1, 1), Qt.ClipOperation.IntersectClip)
    p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
    for obj in [*ws._charts, *ws._images]:
        r = ob.rect_of(metrics, obj).translated(ox, oy)
        if not r.intersects(area):
            continue
        if ob.kind_of(obj) == "chart":
            cache = images if images is not None else {}
            if id(obj) not in cache:
                cache[id(obj)] = ob.render_chart(doc, ws, obj, r.width(), r.height())
            img = cache[id(obj)]
        else:
            img = ob.qimage(obj)
        if img is None:
            continue
        p.save()
        rot = ob.rotation(obj)
        if rot:
            p.translate(r.center())
            p.rotate(rot)
            p.translate(-r.center())
        p.drawImage(r, img)
        p.restore()
    p.restore()
    if heads:
        f = QFont("Arial")
        f.setPointSizeF(8)
        p.setFont(f)
        p.setPen(QPen(QColor("#9AA3AF"), 1))
        for c in cols:
            q = QRectF(xs[c], 0, metrics.col_width(c), HEAD_H)
            p.drawRect(q)
            p.drawText(q, int(Qt.AlignmentFlag.AlignCenter), get_column_letter(c))
        for r in rows:
            q = QRectF(0, ys[r], HEAD_W, metrics.row_height(r))
            p.drawRect(q)
            p.drawText(q, int(Qt.AlignmentFlag.AlignCenter), str(r))
    p.restore()
    f = QFont("Arial")
    f.setPointSizeF(9)
    p.setFont(f)
    p.setPen(QColor("#000000"))
    pm = ws.page_margins
    w = lay.paper[0]
    first = int(ws.page_setup.firstPageNumber or 1) if ws.page_setup.useFirstPageNumber else 1
    for part, yy in ((ws.oddHeader, float(pm.header or 0.3) * 96), (ws.oddFooter, lay.paper[1] - float(pm.footer or 0.3) * 96 - 16)):
        for side, al in (("left", Qt.AlignmentFlag.AlignLeft), ("center", Qt.AlignmentFlag.AlignHCenter), ("right", Qt.AlignmentFlag.AlignRight)):
            t = getattr(part, side).text if part is not None else None
            if t:
                p.drawText(QRectF(lay.margins[0], yy, w - lay.margins[0] - lay.margins[2], 60), int(al),
                           _header_text(t, ws, page.number + first - 1, len(lay.pages), name))


def page_image(doc: Any, ws: Any, lay: Layout, page: Page, scale: float = 1.0, model: SheetModel | None = None, name: str = "",
               images: dict | None = None) -> QImage:
    img = QImage(int(lay.paper[0] * scale), int(lay.paper[1] * scale), QImage.Format.Format_ARGB32_Premultiplied)
    img.fill(Qt.GlobalColor.white)
    img.setDotsPerMeterX(3780)
    img.setDotsPerMeterY(3780)
    p = QPainter(img)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.scale(scale, scale)
    paint_page(p, doc, ws, lay, page, model, name, images)
    p.end()
    return img


def _page_layout(lay: Layout) -> QPageLayout:
    size = QSizeF(lay.paper[0] * 0.75, lay.paper[1] * 0.75)
    return QPageLayout(QPageSize(size, QPageSize.Unit.Point, "", QPageSize.SizeMatchPolicy.ExactMatch), QPageLayout.Orientation.Portrait, QMarginsF(0, 0, 0, 0))


def jobs(doc: Any, sheets: list[Any]) -> list[tuple[Any, Layout, SheetModel]]:
    out = []
    for ws in sheets:
        m = SheetModel(doc, ws, None, read_only=True)
        lay = layout(ws, m.auto_rows)
        if lay.pages:
            out.append((ws, lay, m))
    return out


def print_to(device: Any, doc: Any, sheets: list[Any], name: str = "", first: int = 1, last: int = 0, progress: Any = None) -> int:
    """Draw the pages of *sheets* on a QPrinter or QPdfWriter; returns the number of pages."""
    todo = [(ws, lay, m, pg) for ws, lay, m in jobs(doc, sheets) for pg in lay.pages]
    todo = todo[first - 1:last or None]
    if not todo:
        return 0
    device.setPageLayout(_page_layout(todo[0][1]))
    p = QPainter(device)
    if not p.isActive():
        raise OSError(tr("Không mở được máy in hoặc tệp đích."))
    images: dict = {}
    for i, (ws, lay, m, pg) in enumerate(todo):
        if i:
            device.setPageLayout(_page_layout(lay))
            device.newPage()
        p.save()
        p.scale(device.logicalDpiX() / 96, device.logicalDpiY() / 96)
        paint_page(p, doc, ws, lay, pg, m, name, images)
        p.restore()
        if progress is not None:
            progress(i + 1, len(todo))
    p.end()
    return len(todo)


def export_pdf(path: str, doc: Any, sheets: list[Any], name: str = "", progress: Any = None) -> int:
    """Write a PDF; a failed export never leaves a broken file at *path*."""
    import os
    import tempfile

    fd, tmp = tempfile.mkstemp(suffix=".pdf", dir=os.path.dirname(os.path.abspath(path)))
    os.close(fd)
    try:
        w = QPdfWriter(tmp)
        w.setResolution(96)   # screen fonts keep their sizes; text and lines stay vectors
        w.setTitle(name)
        w.setCreator("MiniOffice MiniSpreadsheet")
        n = print_to(w, doc, sheets, name, progress=progress)
        del w
        if n:
            os.replace(tmp, path)
        return n
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)
