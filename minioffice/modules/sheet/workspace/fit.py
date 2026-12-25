"""Sizes that fit the contents of rows and columns (in pixels at 100 %)."""
from __future__ import annotations

import datetime as _dt
import math
from typing import Any

from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QFontMetricsF

from minioffice.modules.sheet.objects import Metrics, default_col_px, default_row_px, px_to_width


def row_need(model: Any, r: int, cols: list[int] | None = None) -> int:
    """Height needed by row *r*: wrapped lines, large fonts and rotated text."""
    ws, best = model.ws, default_row_px(model.ws)
    m = Metrics(ws)
    merged = {(a.min_row, a.min_col) for a in ws.merged_cells.ranges}
    for c in (cols if cols is not None else [c for (rr, c) in ws._cells if rr == r]):
        cell = ws._cells.get((r, c))
        if cell is None or isinstance(cell, MergedCell) or cell.value in (None, "") or (r, c) in merged:
            continue
        st = model.base_style(r, c)
        fm = QFontMetricsF(st.qfont(1.0))
        if st.rotation and st.rotation != 255:
            w = fm.horizontalAdvance(model.display(r, c))
            a = math.radians(st.rotation if st.rotation <= 90 else st.rotation - 90)
            need = w * math.sin(a) + fm.height() * math.cos(a) + 4
        elif st.wrap:
            width = max(10.0, m.col_width(c) - 6 - 9 * st.indent)
            need = fm.boundingRect(QRectF(0, 0, width, 1e5), int(Qt.TextFlag.TextWordWrap), model.display(r, c)).height() + 3
        elif st.size > 11.5:
            need = fm.height() + 3
        else:
            continue
        best = max(best, math.ceil(need))
    return min(best, 545)


def auto_rows(model: Any, limit: int = 60_000) -> dict[int, int]:
    """Rows without a stored height that need more than the default one."""
    ws = model.ws
    rows: dict[int, list[int]] = {}
    if len(ws._cells) > limit:
        return {}
    for (r, c), cell in ws._cells.items():
        if cell.value in (None, "") or not cell.has_style:
            continue
        st = model.base_style(r, c)
        if st.wrap or st.size > 11.5 or (st.rotation and st.rotation != 255):
            rows.setdefault(r, []).append(c)
    base = default_row_px(ws)
    out = {}
    for r, cols in rows.items():
        if r in ws.row_dimensions and ws.row_dimensions[r].height:
            continue
        h = row_need(model, r, cols)
        if h > base:
            out[r] = h
    return out


def col_need(model: Any, c: int, rows: range | None = None) -> int:
    ws, best = model.ws, 0
    merged = {(r, cc) for a in ws.merged_cells.ranges if a.max_col > a.min_col for r, cc in ((a.min_row, a.min_col),)}
    for (r, cc), cell in ws._cells.items():
        if cc != c or cell.value in (None, "") or (r, cc) in merged or (rows is not None and r not in rows):
            continue
        st = model.look(r, c)
        fm = QFontMetricsF(st.qfont(1.0))
        lines = model.display(r, c).split("\n")
        w = max(fm.horizontalAdvance(s) for s in lines) + 9 + 9 * st.indent
        if st.rotation and st.rotation != 255:
            w = fm.height() + 6 if st.rotation in (90, 180) else w * 0.75
        best = max(best, math.ceil(w))
    return min(best, 900)


def number_widths(model: Any, cells: list[tuple[int, int]], limit: int = 3000) -> dict[str, float]:
    """Columns that would show "####" for the numbers and dates in *cells*: letter -> new width.

    Only columns that still have the default width (or were widened this way before) change; the longest texts
    decide, so a large paste stays fast."""
    if model.show_formulas or not cells:
        return {}
    ws = model.ws
    m, base = Metrics(ws), default_col_px(ws)
    by_col: dict[int, list[int]] = {}
    for r, c in cells:
        by_col.setdefault(c, []).append(r)
    merged = {(a.min_row, a.min_col) for a in ws.merged_cells.ranges}
    out: dict[str, float] = {}
    for c, rows in by_col.items():
        letter = get_column_letter(c)
        now = m.col_width(c)
        if now == 0 or (now != base and letter not in model.auto_cols):
            continue
        texts = []
        for r in rows[:limit]:
            cell = ws._cells.get((r, c))
            if cell is None or isinstance(cell, MergedCell) or cell.value in (None, "") or (r, c) in merged:
                continue
            v = model.doc.value(ws, r, c)
            if isinstance(v, bool) or not isinstance(v, (int, float, _dt.date, _dt.time)):
                continue
            if isinstance(v, float) and cell.number_format == "General":
                continue   # shown with fewer digits instead
            texts.append((len(model.display(r, c)), r))
        need = 0
        for _n, r in sorted(texts, reverse=True)[:20]:
            st = model.look(r, c)
            if st.wrap or st.rotation:
                continue
            need = max(need, math.ceil(QFontMetricsF(st.qfont(1.0)).horizontalAdvance(model.display(r, c))) + 9 + 9 * st.indent)
        if need > now:
            out[letter] = px_to_width(min(need, 400) + 1)
    return out
