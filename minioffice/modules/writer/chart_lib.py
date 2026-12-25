"""Charts of MiniWriter (Insert > Chart), drawn with QtCharts and inserted as pictures.

A chart is a spec ``{"kind": "chart", "type", "title", "categories", "series": [[name, [values]]],
"w", "h"}`` plus optional display settings: ``legend`` (bottom/top/left/right/none), ``labels``
(data labels), ``grid``, ``x_title``, ``y_title`` and ``palette``. Specs written by older
versions (type "bar", "line", "pie", no settings) draw as before.
"""
from __future__ import annotations

import math

from PySide6.QtCharts import (
    QAbstractBarSeries,
    QAreaSeries,
    QBarCategoryAxis,
    QBarSeries,
    QBarSet,
    QChart,
    QHorizontalBarSeries,
    QHorizontalPercentBarSeries,
    QHorizontalStackedBarSeries,
    QLineSeries,
    QPercentBarSeries,
    QPieSeries,
    QScatterSeries,
    QSplineSeries,
    QStackedBarSeries,
    QValueAxis,
)
from PySide6.QtCore import QRectF, QSize, Qt
from PySide6.QtGui import QColor, QFont, QIcon, QImage, QPainter, QPen, QPixmap
from PySide6.QtWidgets import QGraphicsScene

from minioffice.i18n import tr

DPR = 2.0

CATEGORIES = {
    "column": tr("Cột"),
    "bar": tr("Thanh ngang"),
    "line": tr("Đường"),
    "area": tr("Vùng"),
    "pie": tr("Tròn"),
    "scatter": tr("Phân tán (XY)"),
}

# key -> (category, label)
TYPES = {
    "column": ("column", tr("Cột nhóm")),
    "column_stacked": ("column", tr("Cột chồng")),
    "column_percent": ("column", tr("Cột chồng 100%")),
    "hbar": ("bar", tr("Thanh nhóm")),
    "hbar_stacked": ("bar", tr("Thanh chồng")),
    "hbar_percent": ("bar", tr("Thanh chồng 100%")),
    "line": ("line", tr("Đường")),
    "line_markers": ("line", tr("Đường có điểm đánh dấu")),
    "spline": ("line", tr("Đường cong mượt")),
    "area": ("area", tr("Vùng")),
    "area_stacked": ("area", tr("Vùng chồng")),
    "pie": ("pie", tr("Tròn")),
    "doughnut": ("pie", tr("Vành khuyên")),
    "scatter": ("scatter", tr("Phân tán")),
    "scatter_lines": ("scatter", tr("Phân tán có đường nối")),
}
ALIASES = {"bar": "column"}  # MiniOffice 1.0-1.5 called a vertical column chart "bar"

LEGEND = {"bottom": tr("Dưới"), "top": tr("Trên"), "right": tr("Phải"), "left": tr("Trái"), "none": tr("Ẩn")}

PALETTES = {
    "office": ("#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#264478", "#9E480E", "#636363",
               "#997300"),
    "colorful": ("#E15759", "#4E79A7", "#F28E2B", "#76B7B2", "#59A14F", "#EDC948", "#B07AA1", "#FF9DA7", "#9C755F",
                 "#BAB0AC"),
    "blue": ("#1F3864", "#2F5597", "#4472C4", "#8FAADC", "#B4C7E7", "#DAE3F3", "#203864", "#5B9BD5", "#9DC3E6",
             "#BDD7EE"),
    "green": ("#375623", "#548235", "#70AD47", "#A9D18E", "#C5E0B4", "#E2F0D9", "#385723", "#92D050", "#00B050",
              "#C9E7A7"),
    "warm": ("#C00000", "#ED7D31", "#FFC000", "#F4B183", "#FFD966", "#843C0C", "#FF0000", "#FFE699", "#F8CBAD",
             "#BF9000"),
    "gray": ("#262626", "#595959", "#7F7F7F", "#A6A6A6", "#BFBFBF", "#D9D9D9", "#404040", "#8C8C8C", "#B3B3B3",
             "#E0E0E0"),
}
PALETTE_NAMES = {"office": tr("Văn phòng"), "colorful": tr("Nhiều màu"), "blue": tr("Xanh dương"),
                 "green": tr("Xanh lá"), "warm": tr("Tông nóng"), "gray": tr("Xám")}

_ALIGN = {"bottom": Qt.AlignmentFlag.AlignBottom, "top": Qt.AlignmentFlag.AlignTop,
          "left": Qt.AlignmentFlag.AlignLeft, "right": Qt.AlignmentFlag.AlignRight}


LABELS_UNSUPPORTED = {"area", "area_stacked"}  # QtCharts would also label the hidden lower edge


def chart_type(spec: dict) -> str:
    t = spec.get("type", "column")
    t = ALIASES.get(t, t)
    return t if t in TYPES else "column"


def label(key: str) -> str:
    return TYPES.get(ALIASES.get(key, key), TYPES["column"])[1]


def by_category(cat: str) -> list[str]:
    return [k for k, v in TYPES.items() if v[0] == cat]


def default_spec(sub: str | None = None) -> dict:
    t = ALIASES.get(sub or "column", sub or "column")
    t = t if t in TYPES else "column"
    spec = {"kind": "chart", "type": t, "title": tr("Doanh thu theo quý"),
            "categories": [tr("Quý 1"), tr("Quý 2"), tr("Quý 3"), tr("Quý 4")],
            "series": [[tr("Năm trước"), [120.0, 135.0, 150.0, 170.0]],
                       [tr("Năm nay"), [140.0, 160.0, 155.0, 190.0]]],
            "w": 520, "h": 300, "legend": "bottom", "labels": False, "grid": True, "x_title": "", "y_title": "",
            "palette": "office"}
    if TYPES[t][0] == "pie":
        spec.update(title=tr("Tỷ trọng doanh thu"), series=[[tr("Năm nay"), [140.0, 160.0, 155.0, 190.0]]],
                    legend="right", labels=True, w=440)
    elif TYPES[t][0] == "scatter":
        spec.update(title=tr("Quan hệ giữa hai đại lượng"), categories=["1", "2", "3", "4", "5", "6"],
                    series=[[tr("Mẫu A"), [2.0, 4.5, 5.2, 7.9, 8.1, 11.0]], [tr("Mẫu B"), [1.0, 2.2, 4.1, 4.8, 6.5, 7.0]]],
                    x_title="X", y_title="Y")
    return spec


def _series(spec: dict) -> list[tuple[str, list[float]]]:
    out = []
    for item in spec.get("series", []):
        name, vals = item[0], item[1]
        clean = []
        for v in vals:
            try:
                f = float(v)
            except (TypeError, ValueError):
                f = 0.0
            clean.append(f if math.isfinite(f) else 0.0)
        out.append((str(name), clean))
    return out


def _num_categories(cats: list[str]) -> list[float]:
    out = []
    for i, c in enumerate(cats):
        try:
            out.append(float(str(c).replace(",", ".")))
        except ValueError:
            out.append(float(i + 1))
    return out


def build(spec: dict, *, thumb: bool = False) -> QChart:
    """The QChart of *spec*. *thumb*: a small gallery picture without texts."""
    t = chart_type(spec)
    cat = TYPES[t][0]
    colors = [QColor(c) for c in PALETTES.get(spec.get("palette", "office"), PALETTES["office"])]
    cats = [str(c) for c in spec.get("categories", [])]
    series = _series(spec) or [(tr("Chuỗi {v}", v=1), [0.0] * len(cats))]
    n = max([len(cats)] + [len(v) for _n, v in series])
    cats = (cats + [str(i + 1) for i in range(len(cats), n)])[:n]
    series = [(name, (vals + [0.0] * n)[:n]) for name, vals in series]
    labels = bool(spec.get("labels", False)) and not thumb and cat != "area"  # see LABELS_UNSUPPORTED
    grid = bool(spec.get("grid", True))
    chart = QChart()
    chart.setAnimationOptions(QChart.AnimationOption.NoAnimation)
    chart.setBackgroundBrush(QColor("#FFFFFF"))
    chart.setBackgroundRoundness(0)
    if not thumb:
        chart.setTitle(str(spec.get("title", "")))
        f = chart.titleFont()
        f.setPointSizeF(12)
        f.setBold(True)
        chart.setTitleFont(f)
    legend = spec.get("legend", "bottom")
    if thumb or legend == "none":
        chart.legend().hide()
    else:
        chart.legend().setAlignment(_ALIGN.get(legend, Qt.AlignmentFlag.AlignBottom))
    if cat == "pie":
        ps = QPieSeries()
        if t == "doughnut":
            ps.setHoleSize(0.45)
        vals = series[0][1]
        total = sum(v for v in vals if v > 0) or 1
        for i, (c, v) in enumerate(zip(cats, vals)):
            if v <= 0:
                continue
            sl = ps.append(c, v)
            sl.setColor(colors[i % len(colors)])
            sl.setBorderColor(QColor("#FFFFFF"))
            if labels:
                sl.setLabel(f"{c}: {v / total * 100:.0f}%")
                sl.setLabelVisible(True)
        chart.addSeries(ps)
        return chart
    if cat in ("column", "bar"):
        cls = {"column": QBarSeries, "column_stacked": QStackedBarSeries, "column_percent": QPercentBarSeries,
               "hbar": QHorizontalBarSeries, "hbar_stacked": QHorizontalStackedBarSeries,
               "hbar_percent": QHorizontalPercentBarSeries}[t]
        bs = cls()
        for i, (name, vals) in enumerate(series):
            st = QBarSet(name)
            st.append(vals)
            st.setColor(colors[i % len(colors)])
            st.setBorderColor(colors[i % len(colors)].darker(115))
            bs.append(st)
        if labels:
            bs.setLabelsVisible(True)
            bs.setLabelsPosition(QAbstractBarSeries.LabelsPosition.LabelsInsideEnd
                                 if t.endswith(("stacked", "percent")) else QAbstractBarSeries.LabelsPosition.LabelsOutsideEnd)
            for st in bs.barSets():
                st.setLabelColor(QColor("#1F2937") if not t.endswith(("stacked", "percent")) else QColor("#FFFFFF"))
        chart.addSeries(bs)
        axis_c = QBarCategoryAxis()
        axis_c.append(cats)
        axis_v = QValueAxis()
        if t.endswith("percent"):
            axis_v.setRange(0, 100)
            axis_v.setLabelFormat("%.0f%%")
        else:
            totals = ([sum(max(0.0, s[1][i]) for s in series) for i in range(n)] if t.endswith("stacked")
                      else [v for _n, vals in series for v in vals]) or [0.0]
            lows = [v for _n, vals in series for v in vals if v < 0] or [0.0]
            hi = max(totals)
            axis_v.setRange(min(0.0, min(lows) * 1.1), hi * (1.18 if labels else 1.1) if hi > 0 else 1)
            axis_v.applyNiceNumbers()
        horizontal = cat == "bar"
        chart.addAxis(axis_c, Qt.AlignmentFlag.AlignLeft if horizontal else Qt.AlignmentFlag.AlignBottom)
        chart.addAxis(axis_v, Qt.AlignmentFlag.AlignBottom if horizontal else Qt.AlignmentFlag.AlignLeft)
        bs.attachAxis(axis_c)
        bs.attachAxis(axis_v)
        _style_axes(spec, axis_c, axis_v, grid, thumb, horizontal)
        return chart
    if cat == "scatter":
        xs = _num_categories(cats)
        axis_x, axis_y = QValueAxis(), QValueAxis()
        chart.addAxis(axis_x, Qt.AlignmentFlag.AlignBottom)
        chart.addAxis(axis_y, Qt.AlignmentFlag.AlignLeft)
        all_y = [v for _n, vals in series for v in vals] or [0.0]
        for i, (name, vals) in enumerate(series):
            col = colors[i % len(colors)]
            if t == "scatter_lines":
                ls = QLineSeries()
                ls.setName(name)
                ls.setPen(QPen(col, 2))
                for x, y in sorted(zip(xs, vals)):
                    ls.append(x, y)
                chart.addSeries(ls)
                ls.attachAxis(axis_x)
                ls.attachAxis(axis_y)
                if not thumb:
                    chart.legend().markers(ls)[0].setVisible(False)
            ss = QScatterSeries()
            ss.setName(name)
            ss.setColor(col)
            ss.setBorderColor(col.darker(120))
            ss.setMarkerSize(7 if thumb else 10)
            for x, y in zip(xs, vals):
                ss.append(x, y)
            ss.setPointLabelsVisible(labels)
            ss.setPointLabelsFormat("@yPoint")
            chart.addSeries(ss)
            ss.attachAxis(axis_x)
            ss.attachAxis(axis_y)
        lo_x, hi_x = min(xs or [0.0]), max(xs or [1.0])
        pad_x = (hi_x - lo_x) * 0.08 or 1
        axis_x.setRange(lo_x - pad_x, hi_x + pad_x)
        lo, hi = min(all_y), max(all_y)
        pad = (hi - lo) * 0.1 or 1
        axis_y.setRange(min(0.0, lo - pad) if lo >= 0 else lo - pad, hi + pad)
        axis_x.applyNiceNumbers()
        axis_y.applyNiceNumbers()
        _style_axes(spec, axis_x, axis_y, grid, thumb, False)
        return chart
    # line / area: x = category index on a value axis, category names as labels
    axis_c = QBarCategoryAxis()
    axis_c.append(cats)
    axis_v = QValueAxis()
    chart.addAxis(axis_c, Qt.AlignmentFlag.AlignBottom)
    chart.addAxis(axis_v, Qt.AlignmentFlag.AlignLeft)
    if cat == "area":
        base = [0.0] * n
        tops = []
        for name, vals in series:
            top = [b + v for b, v in zip(base, vals)] if t == "area_stacked" else list(vals)
            tops.append((name, list(base) if t == "area_stacked" else [0.0] * n, top))
            if t == "area_stacked":
                base = top
        hi = max([v for _n, _b, top in tops for v in top] + [0.0])
        lo = min([v for _n, _b, top in tops for v in top] + [0.0])
        for i, (name, low, top) in enumerate(tops if t == "area_stacked" else list(reversed(tops))):
            idx = i if t == "area_stacked" else len(tops) - 1 - i
            upper, lower = QLineSeries(), QLineSeries()
            for x in range(n):
                upper.append(x, top[x])
                lower.append(x, low[x])
            area = QAreaSeries(upper, lower)
            upper.setParent(area)  # the area series only borrows its boundary lines
            lower.setParent(area)
            area.setName(name)
            col = QColor(colors[idx % len(colors)])
            area.setPen(QPen(col.darker(115), 1.5))
            col.setAlpha(255 if t == "area_stacked" else 170)
            area.setColor(col)
            chart.addSeries(area)
            area.attachAxis(axis_c)
            area.attachAxis(axis_v)
    else:
        all_v = [v for _n, vals in series for v in vals] or [0.0]
        hi, lo = max(all_v + [0.0]), min(all_v + [0.0])
        for i, (name, vals) in enumerate(series):
            ls = QSplineSeries() if t == "spline" else QLineSeries()
            ls.setName(name)
            col = colors[i % len(colors)]
            ls.setPen(QPen(col, 2.5 if not thumb else 2))
            for x, v in enumerate(vals):
                ls.append(x, v)
            ls.setPointsVisible(t == "line_markers")
            if t == "line_markers":
                ls.setMarkerSize(8)
            ls.setPointLabelsVisible(labels)
            ls.setPointLabelsFormat("@yPoint")
            ls.setPointLabelsClipping(False)
            chart.addSeries(ls)
            ls.attachAxis(axis_c)
            ls.attachAxis(axis_v)
    axis_v.setRange(lo * 1.1 if lo < 0 else 0, hi * (1.18 if labels else 1.1) if hi > 0 else 1)
    axis_v.applyNiceNumbers()
    _style_axes(spec, axis_c, axis_v, grid, thumb, False)
    return chart


def _style_axes(spec: dict, axis_c, axis_v, grid: bool, thumb: bool, horizontal: bool) -> None:
    if isinstance(axis_c, QValueAxis):
        axis_c.setLabelFormat("%g")
    if not axis_v.labelFormat().endswith("%%"):
        axis_v.setLabelFormat("%g")
    axis_c.setGridLineVisible(False)
    axis_v.setGridLineVisible(grid)
    axis_v.setGridLineColor(QColor("#D9D9D9"))
    if thumb:
        for a in (axis_c, axis_v):
            a.setLabelsVisible(False)
            a.setTitleVisible(False)
        return
    small = QFont()
    small.setPointSizeF(8.5)
    for a in (axis_c, axis_v):
        a.setLabelsFont(small)
    x_title, y_title = str(spec.get("x_title") or ""), str(spec.get("y_title") or "")
    if horizontal:  # categories on the vertical axis
        x_title, y_title = y_title, x_title
    if x_title:
        axis_c.setTitleText(x_title)
    if y_title:
        axis_v.setTitleText(y_title)


def render(spec: dict, *, thumb: bool = False) -> QImage:
    w, h = float(spec.get("w", 520)), float(spec.get("h", 300))
    chart = build(spec, thumb=thumb)
    if thumb:
        chart.setMargins(chart.margins() * 0)
        chart.layout().setContentsMargins(0, 0, 0, 0)
    scene = QGraphicsScene()
    scene.addItem(chart)
    chart.setGeometry(QRectF(0, 0, w, h))
    img = QImage(max(2, int(math.ceil(w * DPR))), max(2, int(math.ceil(h * DPR))),
                 QImage.Format.Format_ARGB32_Premultiplied)
    img.setDevicePixelRatio(DPR)
    img.fill(Qt.GlobalColor.transparent)
    p = QPainter(img)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setRenderHint(QPainter.RenderHint.TextAntialiasing)
    scene.render(p, QRectF(0, 0, w, h), QRectF(0, 0, w, h))
    p.end()
    scene.removeItem(chart)
    chart.deleteLater()
    return img


def thumbnail(key: str, size: QSize = QSize(84, 56)) -> QIcon:
    spec = default_spec(key)
    spec.update(w=size.width() * 2.4, h=size.height() * 2.4, labels=False)
    img = render(spec, thumb=True)
    pix = QPixmap(size * 2)
    pix.setDevicePixelRatio(2)
    pix.fill(QColor("#FFFFFF"))
    p = QPainter(pix)
    p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
    p.drawImage(QRectF(1, 1, size.width() - 2, size.height() - 2), img)
    p.setPen(QPen(QColor("#D0D5DD"), 1))
    p.drawRect(QRectF(0.5, 0.5, size.width() - 1, size.height() - 1))
    p.end()
    return QIcon(pix)


def rows_to_data(rows: list[list[str]]) -> tuple[list[str], list[list]]:
    """Categories and series from a block of cells: first row = series names, first column = categories."""
    rows = [r for r in rows if any(str(v).strip() for v in r)]
    if len(rows) < 2 or max(len(r) for r in rows) < 2:
        raise ValueError(tr("Cần ít nhất 2 hàng và 2 cột: hàng đầu là tên chuỗi, cột đầu là nhãn."))
    width = max(len(r) for r in rows)
    rows = [list(r) + [""] * (width - len(r)) for r in rows]
    names = [str(v).strip() or tr("Chuỗi {v}", v=i) for i, v in enumerate(rows[0][1:], 1)]
    cats, series = [], [[nm, []] for nm in names]
    numeric = [False] * len(names)
    for r in rows[1:]:
        cats.append(str(r[0]))
        for j, v in enumerate(r[1:]):
            text = str(v).replace(" ", "").replace("\u00a0", "")
            try:
                series[j][1].append(float(text.replace(",", ".")))
                numeric[j] = True
            except ValueError:
                series[j][1].append(0.0)
    keep = [s for s, ok in zip(series, numeric) if ok]
    if not keep:
        raise ValueError(tr("Không tìm thấy cột số nào để vẽ biểu đồ."))
    return cats, keep
