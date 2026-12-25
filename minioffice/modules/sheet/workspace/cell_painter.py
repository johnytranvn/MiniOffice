"""Draws a block of cells: fills, grid lines, text (overflowing into empty neighbours) and borders.

Used by the grid on screen and by the printer, so a page looks like the sheet.
"""
from __future__ import annotations

import datetime as _dt
from dataclasses import dataclass
from typing import Any, Callable

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFontMetricsF, QPainter, QPen

from minioffice.modules.sheet import formula as fx
from minioffice.modules.sheet.styles import CellStyle, border_pen, stronger

PAD = 3.0


@dataclass
class Colors:
    base: QColor
    text: QColor
    grid: QColor
    dark: bool = False


def paper_colors() -> Colors:
    return Colors(QColor("#FFFFFF"), QColor("#000000"), QColor("#C9CED6"))


def screen_colors() -> Colors:
    from minioffice.ui.theme import current_theme

    if current_theme() == "dark":
        return Colors(QColor("#1E2129"), QColor("#E5E7EB"), QColor("#363C49"), True)
    return Colors(QColor("#FFFFFF"), QColor("#000000"), QColor("#DDE1E7"))


def text_color(st: CellStyle, colors: Colors) -> QColor:
    """Automatic text follows the theme; dark text on an unfilled cell is lightened in dark mode."""
    if st.color is None:
        return colors.text if st.fill is None else QColor("#000000")
    if colors.dark and st.fill is None and st.color.lightnessF() < 0.45:
        h, s, light, a = st.color.getHslF()
        return QColor.fromHslF(max(0.0, h), s, 1.0 - light * 0.6 if s < 0.05 else 0.68, a)
    return st.color


class CellPainter:
    """*x*, *w*, *y*, *h* give the geometry of a column/row (1-based) in device pixels."""

    def __init__(self, model: Any, x: Callable[[int], float], w: Callable[[int], float], y: Callable[[int], float],
                 h: Callable[[int], float], colors: Colors, zoom: float, gridlines: bool = True) -> None:
        self.m, self.x, self.w, self.y, self.h = model, x, w, y, h
        self.colors, self.zoom, self.gridlines = colors, zoom, gridlines
        self._looks: dict[tuple[int, int], CellStyle] = {}

    def look(self, r: int, c: int) -> CellStyle:
        key = (r, c)
        got = self._looks.get(key)
        if got is None:
            got = self._looks[key] = self.m.look(r, c)
        return got

    def area_rect(self, r1: int, c1: int, r2: int, c2: int) -> QRectF:
        x, y = self.x(c1), self.y(r1)
        w = sum(self.w(c) for c in range(c1, min(c2, c1 + 2000) + 1))
        h = sum(self.h(r) for r in range(r1, min(r2, r1 + 5000) + 1))
        return QRectF(x, y, w, h)

    def paint(self, p: QPainter, rows: list[int], cols: list[int]) -> None:
        if not rows or not cols:
            return
        r1, r2, c1, c2 = rows[0], rows[-1], cols[0], cols[-1]
        merged: dict[tuple[int, int], Any] = {}
        ranges = []
        for mr in self.m.ws.merged_cells.ranges:
            if mr.min_row <= r2 and mr.max_row >= r1 and mr.min_col <= c2 and mr.max_col >= c1:
                ranges.append(mr)
                for r in range(max(r1, mr.min_row), min(r2, mr.max_row) + 1):
                    for c in range(max(c1, mr.min_col), min(c2, mr.max_col) + 1):
                        merged[(r, c)] = mr
        xs = {c: (self.x(c), self.w(c)) for c in cols}
        ys = {r: (self.y(r), self.h(r)) for r in rows}
        left, right = xs[c1][0], xs[c2][0] + xs[c2][1]
        top, bottom = ys[r1][0], ys[r2][0] + ys[r2][1]
        if self.gridlines:
            p.setPen(QPen(self.colors.grid, 1))
            for c in cols:
                x = xs[c][0] + xs[c][1] - 0.5
                p.drawLine(QPointF(x, top), QPointF(x, bottom))
            for r in rows:
                y = ys[r][0] + ys[r][1] - 0.5
                p.drawLine(QPointF(left, y), QPointF(right, y))
        bordered = False
        for r in rows:
            y, h = ys[r]
            for c in cols:
                if (r, c) in merged:
                    continue
                st = self.look(r, c)
                if any(st.borders):
                    bordered = True
                if st.fill is not None:
                    x, w = xs[c]
                    p.fillRect(QRectF(x - 1, y - 1, w + 1, h + 1), st.fill)
                if st.bar is not None:
                    self._bar(p, st, QRectF(xs[c][0], y, xs[c][1], h))
        for mr in ranges:
            st = self.look(mr.min_row, mr.min_col)
            rect = self.area_rect(mr.min_row, mr.min_col, mr.max_row, mr.max_col)
            p.fillRect(rect.adjusted(0, 0, -1, -1) if st.fill is None else rect.adjusted(-1, -1, 0, 0), st.fill or self.colors.base)
            self.text(p, mr.min_row, mr.min_col, rect, st, None)
            bordered = bordered or any(any(self.look(r, c).borders) for (r, c), m in merged.items() if m is mr)
        cells = self.m.ws._cells
        for r in rows:
            y, h = ys[r]
            for c in self._row_starts(r, c1, cells) + cols:
                if (r, c) not in cells or (r, c) in merged:
                    continue
                x, w = xs.get(c) or (self.x(c), self.w(c))
                self.text(p, r, c, QRectF(x, y, w, h), self.look(r, c), (r, c))
        if bordered:
            self._borders(p, rows, cols, xs, ys, merged)

    @staticmethod
    def _row_starts(r: int, c1: int, cells: dict) -> list[int]:
        """The nearest filled cell on the left of the block may flow into it."""
        for c in range(c1 - 1, max(0, c1 - 40), -1):
            cell = cells.get((r, c))
            if cell is not None and cell.value not in (None, ""):
                return [c]
        return []

    @staticmethod
    def _bar(p: QPainter, st: CellStyle, rect: QRectF) -> None:
        frac, color = st.bar
        c = QColor(color)
        c.setAlphaF(0.65)
        p.fillRect(QRectF(rect.x() + 1, rect.y() + 2, max(0.0, (rect.width() - 3) * frac), rect.height() - 4), c)

    # ------------------------------------------------------------ text
    def _empty(self, r: int, c: int) -> bool:
        cell = self.m.ws._cells.get((r, c))
        return cell is None or (cell.value in (None, "") and type(cell).__name__ != "MergedCell")

    def text(self, p: QPainter, r: int, c: int, rect: QRectF, st: CellStyle, spill: tuple[int, int] | None) -> None:
        if rect.width() < 2 or rect.height() < 2:
            return
        s = self.m.display(r, c)
        if not s:
            return
        z = self.zoom
        font = st.qfont(z)
        p.setFont(font)
        fm = QFontMetricsF(font, p.device()) if p.device() is not None else QFontMetricsF(font)
        align = self.m.alignment(r, c, st)
        pad = PAD * z
        ind = st.indent * 9 * z
        box = rect.adjusted(pad, 1, -pad, -1)
        if ind:
            if align & Qt.AlignmentFlag.AlignRight:
                box.setRight(box.right() - ind)
            else:
                box.setLeft(box.left() + ind)
        p.setPen(text_color(st, self.colors))
        if st.rotation:
            self._rotated(p, s, st, rect, fm)
            return
        value = self.m.doc.value(self.m.ws, r, c) if not self.m.show_formulas else None
        numeric = isinstance(value, (int, float, _dt.date, _dt.time)) and not isinstance(value, bool)
        multi = st.wrap or st.h in ("justify", "distributed")
        width = fm.horizontalAdvance(s) if not multi else 0.0
        clip = rect
        if numeric and not multi and width > box.width() + pad and not isinstance(value, fx.XlError):
            if st.numfmt == "General" and isinstance(value, float):  # fewer digits first, like other spreadsheets
                for digits in range(9, 0, -1):
                    s2 = f"{value:.{digits}g}"
                    if fm.horizontalAdvance(s2) <= box.width() + pad:
                        s, width = s2, fm.horizontalAdvance(s2)
                        break
            if width > box.width() + pad:
                n = max(1, int(box.width() / max(1.0, fm.horizontalAdvance("#"))))
                s, width = "#" * n, 0.0
        elif width > box.width() and spill is not None and not numeric:
            clip = self._spill(r, c, rect, align, width - box.width() + pad)
            if align & Qt.AlignmentFlag.AlignRight:
                box.setLeft(clip.left())
            elif align & Qt.AlignmentFlag.AlignHCenter:
                extra = (width - box.width()) / 2
                box.adjust(-extra, 0, extra, 0)
            else:
                box.setRight(max(clip.right(), box.left() + 1))
        p.save()
        p.setClipRect(clip, Qt.ClipOperation.IntersectClip)
        flags = int(align) | int(Qt.TextFlag.TextDontClip)   # the clip rectangle set above is the limit
        if multi:
            flags |= int(Qt.TextFlag.TextWordWrap)
        else:
            s = s.replace("\n", " ")
            flags |= int(Qt.TextFlag.TextSingleLine)
        used = p.drawText(box, flags, s)
        if st.underline == "double":
            y = used.bottom() - fm.descent() + 1.5
            p.drawLine(QPointF(used.left(), y), QPointF(used.right(), y))
            p.drawLine(QPointF(used.left(), y + 2), QPointF(used.right(), y + 2))
        p.restore()

    def _spill(self, r: int, c: int, rect: QRectF, align: Any, need: float) -> QRectF:
        out = QRectF(rect)
        if align & Qt.AlignmentFlag.AlignHCenter:
            need /= 2
        if not align & Qt.AlignmentFlag.AlignRight:
            k, n = c + 1, need
            while n > 0 and k <= c + 60 and self._empty(r, k):
                out.setRight(out.right() + self.w(k))
                n -= self.w(k)
                k += 1
        if align & (Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignHCenter):
            k, n = c - 1, need
            while n > 0 and k >= 1 and self._empty(r, k):
                out.setLeft(out.left() - self.w(k))
                n -= self.w(k)
                k -= 1
        return out

    def _rotated(self, p: QPainter, s: str, st: CellStyle, rect: QRectF, fm: QFontMetricsF) -> None:
        p.save()
        p.setClipRect(rect, Qt.ClipOperation.IntersectClip)
        if st.rotation == 255:  # stacked letters
            p.drawText(rect, int(Qt.AlignmentFlag.AlignCenter), "\n".join(s))
            p.restore()
            return
        deg = st.rotation if st.rotation <= 90 else 90 - st.rotation
        w, h = fm.horizontalAdvance(s) + 4, fm.height()
        import math

        a = math.radians(abs(deg))
        bw, bh = w * math.cos(a) + h * math.sin(a), w * math.sin(a) + h * math.cos(a)
        cx = rect.center().x() if st.h in ("center", "general") else (
            rect.left() + bw / 2 + 2 if st.h == "left" else rect.right() - bw / 2 - 2)
        cy = {"top": rect.top() + bh / 2 + 1, "center": rect.center().y()}.get(st.v, rect.bottom() - bh / 2 - 1)
        p.translate(cx, cy)
        p.rotate(-deg)
        p.drawText(QRectF(-w / 2, -h / 2, w, h), int(Qt.AlignmentFlag.AlignCenter), s)
        p.restore()

    # --------------------------------------------------------- borders
    def _borders(self, p: QPainter, rows: list[int], cols: list[int], xs: dict, ys: dict, merged: dict) -> None:
        z = max(1.0, self.zoom)

        def draw(side: tuple, a: QPointF, b: QPointF, vertical: bool) -> None:
            style, color = side
            if self.colors.dark and color.lightnessF() < 0.35:
                side = (style, QColor("#C6CCD6"))
            p.setPen(border_pen(side, z))
            if style == "double":
                d = QPointF(1, 0) if vertical else QPointF(0, 1)
                p.drawLine(a - d, b - d)
                p.drawLine(a + d, b + d)
            else:
                p.drawLine(a, b)

        for r in rows:
            y, h = ys[r]
            y0, y1 = y - 0.5, y + h - 0.5
            for i, c in enumerate(cols):
                x, w = xs[c]
                st, mr = self.look(r, c).borders, merged.get((r, c))
                if i == 0 and c > 1:
                    side = stronger(st[0], self.look(r, c - 1).borders[2])
                    if side and not (mr is not None and mr.min_col < c):
                        draw(side, QPointF(x - 0.5, y0), QPointF(x - 0.5, y1), True)
                elif i == 0 and st[0]:
                    draw(st[0], QPointF(x + 0.5, y0), QPointF(x + 0.5, y1), True)
                if not (mr is not None and c < mr.max_col):
                    nxt = cols[i + 1] if i + 1 < len(cols) else c + 1
                    side = stronger(st[2], self.look(r, nxt).borders[0])
                    if side:
                        draw(side, QPointF(x + w - 0.5, y0), QPointF(x + w - 0.5, y1), True)
        for j, r in enumerate(rows):
            y, h = ys[r]
            for c in cols:
                x, w = xs[c]
                st, mr = self.look(r, c).borders, merged.get((r, c))
                x0, x1 = x - 0.5, x + w - 0.5
                if j == 0:
                    side = stronger(st[1], self.look(r - 1, c).borders[3]) if r > 1 else st[1]
                    if side and not (mr is not None and mr.min_row < r):
                        draw(side, QPointF(x0, y - 0.5 if r > 1 else y + 0.5), QPointF(x1, y - 0.5 if r > 1 else y + 0.5), False)
                if not (mr is not None and r < mr.max_row):
                    nxt = rows[j + 1] if j + 1 < len(rows) else r + 1
                    side = stronger(st[3], self.look(nxt, c).borders[1])
                    if side:
                        draw(side, QPointF(x0, y + h - 0.5), QPointF(x1, y + h - 0.5), False)
