"""Draws the charts of a presentation from their XML: column, bar, line, area, pie, doughnut, scatter and mixed charts."""
from __future__ import annotations

import math
from dataclasses import dataclass, field
from typing import Any

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFontMetricsF, QPainter, QPainterPath, QPen, QPolygonF

from minioffice.modules.slides.oox import child, local, read_color, tag
from minioffice.modules.slides.textmodel import K, PT, make_font

PLOTS = {"barChart", "bar3DChart", "lineChart", "line3DChart", "areaChart", "area3DChart", "pieChart", "pie3DChart", "ofPieChart", "doughnutChart", "scatterChart",
         "bubbleChart", "radarChart", "stockChart"}


@dataclass
class Series:
    name: str
    values: list[float | None]
    xs: list[float]
    color: QColor | None
    points: dict[int, QColor]
    kind: str
    smooth: bool = False
    marker: bool = True
    line: bool = True


@dataclass
class ChartModel:
    kind: str = "bar"                 # bar | line | area | pie | doughnut | scatter | radar
    horizontal: bool = False
    reverse: bool = False             # first category on top in a bar chart
    grouping: str = "clustered"
    cats: list[str] = field(default_factory=list)
    series: list[Series] = field(default_factory=list)
    title: str = ""
    legend: str = ""                  # b | t | r | l | ""
    labels: bool = False
    percent: bool = False
    grid: bool = True
    x_title: str = ""
    y_title: str = ""
    x_axis: bool = True
    y_axis: bool = True
    size: float = 14.0
    low: float | None = None
    high: float | None = None
    gap: float = 1.5
    text: QColor | None = None


def _val(el: Any, name: str, default: str = "") -> str:
    c = child(el, name)
    return c.get("val", default) if c is not None else default


def _text(el: Any) -> str:
    return "\n".join("".join(t.text or "" for t in p.iter(tag("a:t"))) for p in el.iter(tag("a:p"))) if el is not None else ""


def _points(ref: Any) -> dict[int, str]:
    out: dict[int, str] = {}
    if ref is None:
        return out
    levels = list(ref.iter(tag("c:lvl")))
    for pt in (levels[0] if levels else ref).iter(tag("c:pt")):
        v = child(pt, "v")
        out[int(pt.get("idx", 0))] = (v.text or "") if v is not None else ""
    return out


def _float(s: str) -> float | None:
    try:
        return float(s)
    except ValueError:
        return None


def read(space: Any, theme: Any) -> ChartModel:
    """The model of a <c:chartSpace>."""
    m = ChartModel()
    chart = child(space, "chart")
    area = child(chart, "plotArea")
    plots = [p for p in area if local(p) in PLOTS]
    first = True
    for plot in plots:
        name = local(plot).replace("3D", "").replace("Chart", "")
        kind = {"ofPie": "pie", "bubble": "scatter", "stock": "line"}.get(name, name)
        if first:
            m.kind, m.grouping = kind, _val(plot, "grouping", "clustered" if kind == "bar" else "standard")
            m.horizontal = kind == "bar" and _val(plot, "barDir", "col") == "bar"
            m.gap = float(_val(plot, "gapWidth", "150")) / 100
        dl = child(plot, "dLbls")
        if dl is not None and ("1" in (_val(dl, "showVal"), _val(dl, "showPercent"))):
            m.labels, m.percent = True, _val(dl, "showPercent") == "1"
        for ser in (s for s in plot if local(s) == "ser"):
            vals = _points(child(ser, "val", "yVal"))
            cats = _points(child(ser, "cat", "xVal"))
            n = max([-1, *vals, *cats]) + 1
            if len(m.cats) < n:
                m.cats = [cats.get(i, str(i + 1)) for i in range(n)]
            sp = child(ser, "spPr")
            col = None
            if sp is not None:
                ln = child(sp, "ln")
                col = read_color(child(sp, "solidFill"), theme) if kind not in ("line", "scatter") else None
                if col is None and ln is not None:
                    col = read_color(child(ln, "solidFill"), theme) if child(ln, "solidFill") is not None else None
                if col is None:
                    g = sp.find(".//" + tag("a:gs"))
                    col = read_color(g, theme) if g is not None else read_color(child(sp, "solidFill"), theme)
            pts = {}
            for d in (d for d in ser if local(d) == "dPt"):
                c = read_color(child(child(d, "spPr"), "solidFill"), theme)
                if c is not None:
                    pts[int(_val(d, "idx", "0"))] = c
            dl = child(ser, "dLbls")
            if dl is not None and ("1" in (_val(dl, "showVal"), _val(dl, "showPercent"))):
                m.labels, m.percent = True, _val(dl, "showPercent") == "1"
            mk = child(ser, "marker")
            no_line = sp is not None and child(child(sp, "ln"), "noFill") is not None
            m.series.append(Series("".join(_points(child(ser, "tx")).values()) or "", [_float(vals.get(i, "")) for i in range(n)],
                                   [_float(cats.get(i, "")) if _float(cats.get(i, "")) is not None else float(i + 1) for i in range(n)], col, pts, kind,
                                   _val(ser, "smooth", "0") == "1", not (mk is not None and _val(mk, "symbol") == "none"),
                                   not no_line and not (kind == "scatter" and _val(plot, "scatterStyle") == "marker")))
        first = False
    title = child(chart, "title")
    if title is not None:
        m.title = _text(child(title, "tx")) or (m.series[0].name if len(m.series) == 1 else "")
    elif len(m.series) == 1 and _val(chart, "autoTitleDeleted", "0") != "1" and m.series[0].name:
        m.title = m.series[0].name
    lg = child(chart, "legend")
    m.legend = {"tr": "r"}.get(_val(lg, "legendPos", "r"), _val(lg, "legendPos", "r")) if lg is not None else ""
    axes = [a for a in area if local(a) in ("catAx", "valAx", "dateAx", "serAx")]
    vals = [a for a in axes if local(a) == "valAx"]
    cat = next((a for a in axes if local(a) in ("catAx", "dateAx")), vals[0] if len(vals) > 1 else None)
    val = vals[-1] if m.kind == "scatter" and vals else (vals[0] if vals else None)
    if val is not None:
        m.grid, m.y_title = child(val, "majorGridlines") is not None, _text(child(val, "title"))
        m.y_axis = _val(val, "delete", "0") != "1"
        sc = child(val, "scaling")
        m.low, m.high = _float(_val(sc, "min", "x")), _float(_val(sc, "max", "x"))
    if cat is not None:
        m.x_title, m.x_axis = _text(child(cat, "title")), _val(cat, "delete", "0") != "1"
        m.reverse = _val(child(cat, "scaling"), "orientation", "minMax") == "maxMin"
    tx = child(space, "txPr")
    if tx is not None:
        d = tx.find(".//" + tag("a:defRPr"))
        if d is not None:
            if d.get("sz"):
                m.size = float(d.get("sz")) / 100
            m.text = read_color(child(d, "solidFill"), theme)
    return m


def nice_scale(lo: float, hi: float, steps: int = 5) -> tuple[float, float, float]:
    lo, hi = min(0.0, lo) if lo > 0 or lo == 0 else lo, max(0.0, hi)
    if hi - lo < 1e-12:
        hi = lo + 1
    raw = (hi - lo) / steps
    mag = 10 ** math.floor(math.log10(raw))
    step = next(f * mag for f in (1, 2, 2.5, 5, 10) if f * mag >= raw * 0.999)
    return math.floor(lo / step + 1e-9) * step, math.ceil(hi / step - 1e-9) * step, step


def number(v: float) -> str:
    if abs(v) >= 1000:
        return f"{v:,.0f}" if abs(v - round(v)) < 1e-9 else f"{v:,.1f}"
    return f"{v:.10g}" if abs(v - round(v)) < 1e-9 else f"{v:.4g}"


class ChartPainter:
    """Paints in layout units (a quarter pixel)."""

    def __init__(self, m: ChartModel, theme: Any, tone: Any) -> None:
        self.m, self.theme, self.tone = m, theme, tone
        self.ink = m.text or theme.get("tx1") or QColor("#333333")
        self.font = make_font(theme.fonts["minor"], m.size)
        self.fm = QFontMetricsF(self.font)

    def color(self, i: int, n: int = 1) -> QColor:
        c = self.theme.get(f"accent{i % 6 + 1}") or QColor("#4472C4")
        return c.darker(100 + 25 * (i // 6)) if i >= 6 else c

    def _series_color(self, i: int) -> QColor:
        return self.tone(self.m.series[i].color or self.color(i))

    def _point_color(self, s: Series, i: int, j: int, vary: bool) -> QColor:
        return self.tone(s.points.get(j) or (self.color(j) if vary else s.color or self.color(i)))

    def _write(self, p: QPainter, r: QRectF, text: str, flags: Any = Qt.AlignmentFlag.AlignCenter, elide: bool = True) -> None:
        p.setPen(self.tone(self.ink))
        p.drawText(r, flags | Qt.TextFlag.TextDontClip, self.fm.elidedText(text, Qt.TextElideMode.ElideRight, r.width()) if elide else text)

    def paint(self, p: QPainter, r: QRectF) -> None:
        m = self.m
        p.save()
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setFont(self.font)
        pad = 8 * K
        r = r.adjusted(pad, pad, -pad, -pad)
        if m.title:
            f = make_font(self.theme.fonts["minor"], m.size * 1.2, True)
            p.setFont(f)
            h = QFontMetricsF(f).height() * (m.title.count("\n") + 1)
            p.setPen(self.tone(self.ink))
            p.drawText(QRectF(r.x(), r.y(), r.width(), h), Qt.AlignmentFlag.AlignCenter, m.title)
            r.setTop(r.top() + h + 6 * K)
            p.setFont(self.font)
        if m.legend:
            r = self._legend(p, r)
        if r.width() > 20 * K and r.height() > 20 * K and m.series:
            if m.kind in ("pie", "doughnut"):
                self._pie(p, r)
            elif m.kind == "radar":
                self._radar(p, r)
            else:
                self._axes(p, r)
        p.restore()

    def _legend(self, p: QPainter, r: QRectF) -> QRectF:
        m = self.m
        pie = m.kind in ("pie", "doughnut")
        items = [(c, self._point_color(m.series[0], 0, j, True)) for j, c in enumerate(m.cats)] if pie else \
            [(s.name or f"{i + 1}", self._series_color(i)) for i, s in enumerate(m.series)]
        box, line = self.fm.height() * 0.6, self.fm.height() * 1.25
        r = QRectF(r)
        if m.legend in ("r", "l"):
            w = min(r.width() * 0.4, max((self.fm.horizontalAdvance(t) for t, _c in items), default=0) + box * 2)
            x = r.right() - w if m.legend == "r" else r.left()
            y = r.center().y() - line * len(items) / 2
            for t, c in items:
                p.fillRect(QRectF(x, y + (line - box) / 2, box, box), c)
                self._write(p, QRectF(x + box * 1.6, y, w - box * 1.6, line), t, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
                y += line
            r.setRight(r.right() - w - 8 * K) if m.legend == "r" else r.setLeft(r.left() + w + 8 * K)
            return r
        rows, row, used = [], [], 0.0
        for t, c in items:
            w = min(r.width(), self.fm.horizontalAdvance(t) + box * 3.2)
            if used + w > r.width() and row:
                rows.append((row, used))
                row, used = [], 0.0
            row.append((t, c, w))
            used += w
        rows.append((row, used))
        h = line * len(rows)
        y = r.bottom() - h if m.legend == "b" else r.top()
        for row, used in rows:
            x = r.center().x() - used / 2
            for t, c, w in row:
                p.fillRect(QRectF(x, y + (line - box) / 2, box, box), c)
                self._write(p, QRectF(x + box * 1.5, y, w - box * 1.6, line), t, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
                x += w
            y += line
        r.setBottom(r.bottom() - h - 6 * K) if m.legend == "b" else r.setTop(r.top() + h + 6 * K)
        return r

    def _pie(self, p: QPainter, r: QRectF) -> None:
        m, s = self.m, self.m.series[0]
        rings = m.series if m.kind == "doughnut" else [s]
        side = min(r.width(), r.height()) * 0.94
        full = QRectF(r.center().x() - side / 2, r.center().y() - side / 2, side, side)
        hole = 0.55 if m.kind == "doughnut" else 0.0
        for k, ser in enumerate(rings):
            total = sum(abs(v or 0) for v in ser.values) or 1
            a = 90.0
            inner = hole + (1 - hole) * k / len(rings)      # the first series is the innermost ring
            outer = hole + (1 - hole) * (k + 1) / len(rings)
            for j, v in enumerate(ser.values):
                span = -360 * abs(v or 0) / total
                path = QPainterPath()
                big = _scaled(full, outer)
                if m.kind == "doughnut":
                    small = _scaled(full, inner)
                    path.arcMoveTo(big, a)
                    path.arcTo(big, a, span)
                    path.arcTo(small, a + span, -span)
                else:
                    path.moveTo(full.center())
                    path.arcTo(big, a, span)
                path.closeSubpath()
                p.setPen(QPen(self.tone(QColor("white")), 1.5 * K))
                p.setBrush(self._point_color(ser, k, j, True))
                p.drawPath(path)
                if m.labels and abs(span) > 12:
                    mid = math.radians(a + span / 2)
                    d = side / 2 * ((outer + inner) / 2 if hole else 0.65)
                    c = full.center() + QPointF(math.cos(mid) * d, -math.sin(mid) * d)
                    text = f"{abs(v or 0) / total * 100:.0f}%" if m.percent else number(v or 0)
                    p.setPen(QColor("white") if self._point_color(ser, k, j, True).lightness() < 170 else QColor("#222222"))
                    p.drawText(QRectF(c.x() - 100 * K, c.y() - 50 * K, 200 * K, 100 * K), Qt.AlignmentFlag.AlignCenter, text)
                a += span

    def _range(self) -> tuple[float, float, float]:
        m = self.m
        if m.grouping == "percentStacked":
            return 0.0, 1.0, 0.2
        base = [s for s in m.series]
        vals = [v for s in base for v in s.values if v is not None]
        if m.grouping == "stacked":
            st = [s for s in base if s.kind == m.kind]
            for j in range(len(m.cats)):
                col = [s.values[j] or 0 for s in st if j < len(s.values)]
                vals += [sum(v for v in col if v > 0), sum(v for v in col if v < 0)]
        lo, hi, step = nice_scale(min(vals, default=0), max(vals, default=1))
        if m.low is not None:
            lo = m.low
        if m.high is not None and m.high > lo:
            hi = m.high
        return lo, hi, step

    def _axes(self, p: QPainter, r: QRectF) -> None:
        m = self.m
        lo, hi, step = self._range()
        n_ticks = min(40, int((hi - lo) / step + 1.0001))
        ticks = [lo + i * step for i in range(n_ticks)]
        show = (lambda v: f"{v * 100:.0f}%") if m.grouping == "percentStacked" else number
        lh = self.fm.height()
        r = QRectF(r)
        if m.y_title:
            p.save()
            box = QRectF(r)
            if m.horizontal:
                self._write(p, QRectF(r.x(), r.bottom() - lh, r.width(), lh), m.y_title)
                r.setBottom(r.bottom() - lh * 1.2)
            else:
                p.translate(box.left() + lh / 2, box.center().y())
                p.rotate(-90)
                self._write(p, QRectF(-box.height() / 2, -lh / 2, box.height(), lh), m.y_title)
                r.setLeft(r.left() + lh * 1.2)
            p.restore()
        if m.x_title and m.horizontal:
            p.save()
            p.translate(r.left() + lh / 2, r.center().y())
            p.rotate(-90)
            self._write(p, QRectF(-r.height() / 2, -lh / 2, r.height(), lh), m.x_title)
            p.restore()
            r.setLeft(r.left() + lh * 1.2)
        elif m.x_title:
            self._write(p, QRectF(r.x(), r.bottom() - lh, r.width(), lh), m.x_title)
            r.setBottom(r.bottom() - lh * 1.2)
        val_w = max(self.fm.horizontalAdvance(show(t)) for t in ticks) + 5 * K if m.y_axis else 2 * K
        scatter = m.kind == "scatter"
        if m.horizontal:
            cat_w = min(r.width() * 0.35, max((self.fm.horizontalAdvance(c) for c in m.cats), default=0) + 6 * K) if m.x_axis else 2 * K
            plot = QRectF(r.x() + cat_w, r.y() + 2 * K, r.width() - cat_w - val_w / 2, r.height() - (lh * 1.2 if m.y_axis else 0) - 2 * K)
        else:
            plot = QRectF(r.x() + val_w, r.y() + lh * 0.5, r.width() - val_w - 2 * K, r.height() - (lh * 1.4 if m.x_axis else 0) - lh * 0.5)
        pos = (lambda v: plot.left() + (v - lo) / (hi - lo) * plot.width()) if m.horizontal else (lambda v: plot.bottom() - (v - lo) / (hi - lo) * plot.height())
        soft = QColor(self.ink)
        soft.setAlphaF(0.18)
        for t in ticks:
            c = pos(t)
            p.setPen(QPen(self.tone(soft), 0.75 * K))
            if m.grid:
                p.drawLine(QPointF(c, plot.top()), QPointF(c, plot.bottom())) if m.horizontal else p.drawLine(QPointF(plot.left(), c), QPointF(plot.right(), c))
            if m.y_axis:
                if m.horizontal:
                    self._write(p, QRectF(c - 60 * K, plot.bottom() + 2 * K, 120 * K, lh), show(t), elide=False)
                else:
                    self._write(p, QRectF(r.x(), c - lh / 2, val_w - 4 * K, lh), show(t), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, elide=False)
        n = max(1, len(m.cats))
        if scatter:
            self._scatter(p, plot, pos, lh)
        else:
            across = plot.height() if m.horizontal else plot.width()
            edge = m.kind == "area" and all(s.kind == "area" for s in m.series)
            slot = across / (max(1, n - 1) if edge else n)
            at = (lambda j: plot.top() + slot * ((j if m.reverse else n - 1 - j) + 0.5)) if m.horizontal else ((lambda j: plot.left() + slot * j) if edge else (lambda j: plot.left() + slot * (j + 0.5)))
            if m.x_axis:
                widest = max((self.fm.horizontalAdvance(c) for c in m.cats), default=0) + 4 * K
                every = 1 if m.horizontal else max(1, math.ceil(min(widest, 90 * K) / slot))
                for j, c in enumerate(m.cats):
                    if j % every:
                        continue
                    if m.horizontal:
                        self._write(p, QRectF(r.x(), at(j) - lh / 2, plot.left() - r.x() - 4 * K, lh), c, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                    else:
                        w = max(slot * every, 20 * K)
                        self._write(p, QRectF(at(j) - w / 2, plot.bottom() + 3 * K, w, lh), c.split("\n")[0])
            p.save()
            p.setClipRect(plot.adjusted(-6 * K, -lh, 6 * K, 6 * K))
            for kind in ("area", "bar", "line"):
                group = [(i, s) for i, s in enumerate(m.series) if s.kind == kind]
                if group:
                    getattr(self, "_" + kind)(p, group, plot, at, pos, slot, lo, hi)
            p.restore()
        axis = QColor(self.ink)
        axis.setAlphaF(0.5)
        p.setPen(QPen(self.tone(axis), K))
        zero = pos(max(lo, min(hi, 0.0)))
        p.drawLine(QPointF(zero, plot.top()), QPointF(zero, plot.bottom())) if m.horizontal else p.drawLine(QPointF(plot.left(), zero), QPointF(plot.right(), zero))

    def _stack(self, group: list, j: int, upto: int) -> tuple[float, float]:
        """(start, end) of value *upto* of a stacked group in category *j*."""
        vals = [(s.values[j] or 0.0) if j < len(s.values) else 0.0 for _i, s in group]
        total = sum(abs(v) for v in vals) or 1.0
        scale = 1 / total if self.m.grouping == "percentStacked" else 1.0
        v = vals[upto]
        start = sum(x for x in vals[:upto] if (x >= 0) == (v >= 0))
        return start * scale, (start + v) * scale

    def _bar(self, p: QPainter, group: list, plot: QRectF, at: Any, pos: Any, slot: float, lo: float, hi: float) -> None:
        m = self.m
        stacked = m.grouping in ("stacked", "percentStacked")
        k = 1 if stacked else len(group)
        w = slot / (k + m.gap)
        for g, (i, s) in enumerate(group):
            for j, v in enumerate(s.values):
                if v is None:
                    continue
                a, b = self._stack(group, j, g) if stacked else (0.0, v)
                a, b = pos(max(lo, min(hi, a))), pos(max(lo, min(hi, b)))
                c = at(j) - w * k / 2 + (0 if stacked else w * (k - 1 - g if m.horizontal and not m.reverse else g))
                rect = QRectF(QPointF(a, c), QPointF(b, c + w)) if m.horizontal else QRectF(QPointF(c, a), QPointF(c + w, b))
                rect = rect.normalized().adjusted(w * 0.03, 0, -w * 0.03, 0) if not m.horizontal else rect.normalized().adjusted(0, w * 0.03, 0, -w * 0.03)
                col = self._point_color(s, i, j, False)
                p.fillRect(rect, col)
                if m.labels:
                    lh, text = self.fm.height(), number(v)
                    if stacked:
                        p.setPen(QColor("white") if col.lightness() < 150 else QColor("#222222"))
                        p.drawText(rect.adjusted(-30 * K, -30 * K, 30 * K, 30 * K), Qt.AlignmentFlag.AlignCenter, text)
                    elif m.horizontal:
                        self._write(p, QRectF(rect.right() + 3 * K, rect.center().y() - lh / 2, 100 * K, lh), text, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, False)
                    else:
                        self._write(p, QRectF(rect.center().x() - 60 * K, (rect.top() - lh) if v >= 0 else rect.bottom(), 120 * K, lh), text, elide=False)

    def _points_of(self, group: list, g: int, s: Series, at: Any, pos: Any) -> list[QPointF]:
        stacked = self.m.grouping in ("stacked", "percentStacked") and s.kind == self.m.kind
        return [QPointF(at(j), pos(self._stack(group, j, g)[1] if stacked else v)) for j, v in enumerate(s.values) if v is not None]

    def _line(self, p: QPainter, group: list, plot: QRectF, at: Any, pos: Any, *_a: Any) -> None:
        for g, (i, s) in enumerate(group):
            self._polyline(p, self._points_of(group, g, s, at, pos), s, self._series_color(i))

    def _polyline(self, p: QPainter, pts: list[QPointF], s: Series, col: QColor) -> None:
        if not pts:
            return
        path = QPainterPath(pts[0])
        for a, b in zip(pts, pts[1:]):
            if s.smooth:
                mx = (a.x() + b.x()) / 2
                path.cubicTo(QPointF(mx, a.y()), QPointF(mx, b.y()), b)
            else:
                path.lineTo(b)
        if s.line:
            pen = QPen(col, 2.25 * PT)
            pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
            p.strokePath(path, pen)
        if s.marker:
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(col)
            for q in pts:
                p.drawEllipse(q, 3.4 * K, 3.4 * K)
        if self.m.labels:
            lh = self.fm.height()
            for q, v in zip(pts, [v for v in s.values if v is not None]):
                self._write(p, QRectF(q.x() - 60 * K, q.y() - lh - 3 * K, 120 * K, lh), number(v), elide=False)

    def _area(self, p: QPainter, group: list, plot: QRectF, at: Any, pos: Any, slot: float, lo: float, hi: float) -> None:
        stacked = self.m.grouping in ("stacked", "percentStacked")
        for g, (i, s) in enumerate(group):
            pts = self._points_of(group, g, s, at, pos)
            if not pts:
                continue
            base = [QPointF(at(j), pos(self._stack(group, j, g)[0])) for j in range(len(s.values))] if stacked else [QPointF(q.x(), pos(max(lo, 0.0))) for q in pts]
            col = QColor(self._series_color(i))
            if not stacked:
                col.setAlphaF(0.75)
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(col)
            p.drawPolygon(QPolygonF(pts + base[::-1]))

    def _scatter(self, p: QPainter, plot: QRectF, pos: Any, lh: float) -> None:
        m = self.m
        xs = [x for s in m.series for x in s.xs]
        lo, hi, step = nice_scale(min(xs, default=0), max(xs, default=1))
        at = lambda x: plot.left() + (x - lo) / (hi - lo) * plot.width()  # noqa: E731
        if m.x_axis:
            for i in range(int((hi - lo) / step + 1.0001)):
                v = lo + i * step
                self._write(p, QRectF(at(v) - 60 * K, plot.bottom() + 3 * K, 120 * K, lh), number(v), elide=False)
        for i, s in enumerate(m.series):
            self._polyline(p, [QPointF(at(x), pos(v)) for x, v in zip(s.xs, s.values) if v is not None], s, self._series_color(i))

    def _radar(self, p: QPainter, r: QRectF) -> None:
        m, n = self.m, max(3, len(self.m.cats))
        lo, hi, step = self._range()
        rad = min(r.width(), r.height()) / 2 - self.fm.height() * 1.3
        c = r.center()
        at = lambda j, k: c + QPointF(math.sin(2 * math.pi * j / n) * rad * k, -math.cos(2 * math.pi * j / n) * rad * k)  # noqa: E731
        soft = QColor(self.ink)
        soft.setAlphaF(0.2)
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.setPen(QPen(self.tone(soft), 0.75 * K))
        for i in range(1, int((hi - lo) / step + 1.0001)):
            p.drawPolygon(QPolygonF([at(j, i * step / (hi - lo)) for j in range(n)]))
        for j, t in enumerate(m.cats):
            q = at(j, 1.0 + self.fm.height() * 0.7 / max(1, rad))
            self._write(p, QRectF(q.x() - 60 * K, q.y() - self.fm.height() / 2, 120 * K, self.fm.height()), t, elide=False)
        for i, s in enumerate(m.series):
            col = self._series_color(i)
            p.setPen(QPen(col, 2 * PT))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawPolygon(QPolygonF([at(j, ((v or 0) - lo) / (hi - lo)) for j, v in enumerate(s.values)]))


def _scaled(r: QRectF, k: float) -> QRectF:
    return QRectF(r.center().x() - r.width() * k / 2, r.center().y() - r.height() * k / 2, r.width() * k, r.height() * k)
