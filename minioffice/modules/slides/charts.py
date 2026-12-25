"""Native charts: reading, building and changing chart parts (the data stays editable in PowerPoint)."""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from pptx.chart.data import CategoryChartData, XyChartData
from pptx.chart.xmlwriter import ChartXmlWriter
from pptx.enum.chart import XL_CHART_TYPE as X
from pptx.enum.chart import XL_LEGEND_POSITION
from pptx.oxml import parse_xml

from minioffice.i18n import tr
from minioffice.modules.slides import chart_painter
from minioffice.modules.slides.oox import SPPR_ORDER, child, color_xml, drop, local, put, solid, tag, xml

KINDS: dict[str, tuple[str, Any, str]] = {     # key: (name, python-pptx type, icon)
    "column": (tr("Cột"), X.COLUMN_CLUSTERED, "c_column"), "column_stacked": (tr("Cột chồng"), X.COLUMN_STACKED, "c_column"),
    "column_percent": (tr("Cột chồng 100%"), X.COLUMN_STACKED_100, "c_column"), "bar": (tr("Thanh ngang"), X.BAR_CLUSTERED, "c_bar"),
    "bar_stacked": (tr("Thanh ngang chồng"), X.BAR_STACKED, "c_bar"), "line": (tr("Đường"), X.LINE, "c_line"),
    "line_markers": (tr("Đường có điểm"), X.LINE_MARKERS, "c_line"), "pie": (tr("Tròn"), X.PIE, "c_pie"), "doughnut": (tr("Vành khuyên"), X.DOUGHNUT, "c_doughnut"),
    "area": (tr("Vùng"), X.AREA, "c_area"), "area_stacked": (tr("Vùng chồng"), X.AREA_STACKED, "c_area"), "scatter": (tr("Phân tán"), X.XY_SCATTER, "c_scatter"),
    "scatter_lines": (tr("Phân tán có đường nối"), X.XY_SCATTER_LINES, "c_scatter"), "combo": (tr("Cột và đường"), X.COLUMN_CLUSTERED, "c_combo"),
    "radar": (tr("Mạng nhện"), X.RADAR_MARKERS, "c_line"),
}
LEGENDS = {"": tr("Không hiện"), "r": tr("Bên phải"), "l": tr("Bên trái"), "t": tr("Phía trên"), "b": tr("Phía dưới")}
_POS = {"r": XL_LEGEND_POSITION.RIGHT, "l": XL_LEGEND_POSITION.LEFT, "t": XL_LEGEND_POSITION.TOP, "b": XL_LEGEND_POSITION.BOTTOM}
PALETTES: dict[str, tuple[str, list[str]]] = {
    "theme": (tr("Theo chủ đề"), ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]),
    "mono1": (tr("Đơn sắc 1"), ["accent1-25", "accent1", "accent1+25", "accent1+45", "accent1+65", "accent1+80"]),
    "mono2": (tr("Đơn sắc 2"), ["accent2-25", "accent2", "accent2+25", "accent2+45", "accent2+65", "accent2+80"]),
    "mono5": (tr("Đơn sắc 3"), ["accent5-25", "accent5", "accent5+25", "accent5+45", "accent5+65", "accent5+80"]),
    "colorful": (tr("Nhiều màu"), ["E15759", "4E79A7", "F28E2B", "76B7B2", "59A14F", "EDC948"]),
    "gray": (tr("Xám"), ["262626", "595959", "7F7F7F", "A6A6A6", "BFBFBF", "D9D9D9"]),
}
STYLES = {"plain": tr("Đơn giản"), "clean": tr("Gọn, có nhãn số"), "soft": tr("Nền nhạt"), "dark": tr("Nền tối"), "framed": tr("Có khung")}


@dataclass
class ChartSpec:
    kind: str = "column"
    cats: list[str] = field(default_factory=list)
    series: list[tuple[str, list[float | None]]] = field(default_factory=list)
    title: str = ""
    legend: str = "b"
    labels: bool = False
    grid: bool = True
    x_title: str = ""
    y_title: str = ""

    def rows(self) -> list[list[str]]:
        """As a table: first row = names, first column = labels."""
        f = lambda v: "" if v is None else (f"{v:g}" if abs(v) < 1e6 else repr(v).removesuffix(".0"))  # noqa: E731
        return [["", *(n for n, _v in self.series)]] + [[c, *(f(v[i]) if i < len(v) else "" for _n, v in self.series)] for i, c in enumerate(self.cats)]


def default(kind: str) -> ChartSpec:
    s = ChartSpec(kind)
    if kind.startswith("scatter"):
        s.cats, s.series = ["0.7", "1.8", "2.6", "3.4"], [(tr("Giá trị Y"), [2.7, 3.2, 0.8, 4.1])]
    elif kind in ("pie", "doughnut"):
        s.cats, s.series = [tr("Quý {n}", n=i) for i in range(1, 5)], [(tr("Doanh thu"), [8.2, 3.2, 1.4, 1.2])]
        s.title = tr("Doanh thu")
    else:
        s.cats = [tr("Mục {n}", n=i) for i in range(1, 5)]
        s.series = [(tr("Chuỗi {v}", v=1), [4.3, 2.5, 3.5, 4.5]), (tr("Chuỗi {v}", v=2), [2.4, 4.4, 1.8, 2.8]), (tr("Chuỗi {v}", v=3), [2, 2, 3, 5])]
    return s


def _data(s: ChartSpec) -> Any:
    if s.kind.startswith("scatter"):
        d = XyChartData()
        for name, values in s.series:
            ser = d.add_series(name)
            for i, v in enumerate(values):
                if v is not None:
                    try:
                        x = float(str(s.cats[i]).replace(",", "."))
                    except (ValueError, IndexError):
                        x = float(i + 1)
                    ser.add_data_point(x, v)
        return d
    d = CategoryChartData()
    d.categories = [c or " " for c in s.cats]
    for name, values in s.series:
        d.add_series(name, [*values, *([None] * (len(s.cats) - len(values)))][:len(s.cats)])
    return d


def chart_xml(s: ChartSpec) -> tuple[Any, bytes]:
    """(<c:chartSpace>, workbook with the data)."""
    data = _data(s)
    root = parse_xml(ChartXmlWriter(KINDS[s.kind][1], data).xml.encode("utf-8"))
    if s.kind == "combo" and len(s.series) > 1:
        area = child(child(root, "chart"), "plotArea")
        bar = child(area, "barChart")
        line = xml('<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/></c:lineChart>')
        last = [x for x in bar if local(x) == "ser"][-1]
        drop(last, "invertIfNegative")
        line.append(last)
        line.append(xml('<c:marker val="1"/>'))
        for ax in [x for x in bar if local(x) == "axId"]:
            line.append(xml(f'<c:axId val="{ax.get("val")}"/>'))
        bar.addnext(line)
    return root, data.xlsx_blob


def insert(slide: Any, s: ChartSpec, x: int, y: int, cx: int, cy: int) -> Any:
    """Add the chart; returns the element of its frame."""
    frame = slide.shapes.add_chart(KINDS[s.kind][1], x, y, cx, cy, _data(s))
    if s.kind == "combo":
        replace(frame.chart.part, s)
    apply(frame.chart.part, s)
    return frame._element


def replace(part: Any, s: ChartSpec) -> None:
    """New type or data in an existing part; colours of the series are kept when possible."""
    root = part._element
    looks = [child(x, "spPr") for x in root.iter(tag("c:ser"))]
    same_family = _family(read(part, None).kind) == _family(s.kind)
    extra = [c for c in root if local(c) in ("spPr", "txPr", "clrMapOvr", "style")]
    new, blob = chart_xml(s)
    keep = {local(c): c for c in extra}
    data = child(root, "externalData")
    root[:] = list(new)
    for name in ("txPr", "spPr"):
        if name in keep:
            drop(root, name)
            child(root, "chart").addnext(keep[name])
    if data is not None:
        root.append(data)
    if same_family and s.kind not in ("scatter", "scatter_lines"):       # those differ just by the look of the series
        for ser, look in zip(root.iter(tag("c:ser")), looks):
            if look is not None and child(ser, "spPr") is None and child(ser, "tx") is not None:
                child(ser, "tx").addnext(look)
    part.chart_workbook.update_from_xlsx_blob(blob)
    fresh(part)


def _family(kind: str) -> str:
    return "flat" if kind.startswith(("column", "bar", "area", "combo")) else ("round" if kind in ("pie", "doughnut") else "line")


def fresh(part: Any) -> None:
    from minioffice.modules.slides.history import forget

    chart = part.__dict__.get("chart")
    if chart is not None:
        forget(chart)
    forget(part)


def _labels(c: Any, on: bool) -> None:
    for plot in c.plots:
        el = plot._element
        for ser in el.iter(tag("c:ser")):
            drop(ser, "dLbls")
        if local(el) == "scatterChart":     # python-pptx has no labels for these; they are written per series
            for ser in el.iter(tag("c:ser")) if on else ():
                child(ser, "xVal").addprevious(xml('<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/>'
                                                   '<c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'))
            continue
        plot.has_data_labels = on
        if on:
            plot.data_labels.show_value = True


def apply(part: Any, s: ChartSpec) -> None:
    """Title, legend, labels, grid lines and axis titles."""
    c = part.chart
    c.has_title = bool(s.title)
    if s.title:
        c.chart_title.text_frame.text = s.title
    c.has_legend = bool(s.legend)
    if s.legend:
        c.legend.position = _POS[s.legend]
        c.legend.include_in_layout = False
    _labels(c, s.labels)
    if s.kind in ("pie", "doughnut"):
        return
    try:
        val, cat = c.value_axis, c.category_axis
    except ValueError:
        return
    val.has_major_gridlines = s.grid
    for ax, text in ((cat, s.x_title), (val, s.y_title)):
        ax.has_title = bool(text)
        if text:
            ax.axis_title.text_frame.text = text


def read(part: Any, theme: Any) -> ChartSpec:
    """What can be edited of an existing chart."""
    m = chart_painter.read(part._element, theme if theme is not None else _NoTheme())
    kinds = {x.kind for x in m.series}
    k = m.kind
    if {"bar", "line"} <= kinds:
        k = "combo"
    elif k == "bar":
        k = ("bar" if m.horizontal else "column") + {"stacked": "_stacked", "percentStacked": "_percent"}.get(m.grouping, "")
        k = "bar_stacked" if k == "bar_percent" else k
    elif k == "line":
        k = "line_markers" if any(x.marker for x in m.series) else "line"
    elif k == "area":
        k = "area_stacked" if m.grouping in ("stacked", "percentStacked") else "area"
    elif k == "scatter":
        k = "scatter_lines" if any(x.line for x in m.series) else "scatter"
    cats = m.cats if m.kind != "scatter" or not m.series else [f"{v:g}" for v in m.series[0].xs]
    return ChartSpec(k if k in KINDS else "column", list(cats), [(x.name, list(x.values)) for x in m.series], m.title, m.legend, m.labels, m.grid, m.x_title, m.y_title)


def stored_series(part: Any, s: ChartSpec) -> list[tuple[str, list[float | None]]]:
    """A pie shows one series only; the others are still in the embedded workbook and come back with another type."""
    import io

    from openpyxl import load_workbook

    try:
        wb = load_workbook(io.BytesIO(part.chart_workbook.xlsx_part.blob), read_only=True, data_only=True)
        rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
    except Exception:  # noqa: BLE001 - no workbook, or one that cannot be read
        return s.series
    body = rows[1:len(s.cats) + 1]
    if not rows or [str(r[0]) for r in body] != [str(c) for c in s.cats]:
        return s.series
    num = lambda v: float(v) if isinstance(v, (int, float)) else None  # noqa: E731
    out = [(str(name), [num(r[j]) for r in body]) for j, name in enumerate(rows[0]) if j and name not in (None, "")]
    return out if out and out[0][1] == s.series[0][1] else s.series


class _NoTheme:
    fonts = {"minor": "Calibri", "major": "Calibri"}

    def get(self, _k: str) -> None:
        return None


def recolor(part: Any, key: str) -> None:
    colors = PALETTES[key][1]
    root = part._element
    for plot in child(child(root, "chart"), "plotArea"):
        kind = local(plot)
        sers = [x for x in plot if local(x) == "ser"]
        for i, ser in enumerate(sers):
            n = int(child(ser, "idx").get("val", i))
            drop(ser, "dPt")
            if kind.startswith(("pie", "doughnut")):
                count = len({pt.get("idx") for pt in child(ser, "val").iter(tag("c:pt"))}) if child(ser, "val") is not None else 0
                at = child(ser, "explosion", "spPr", "tx", "order")
                for j in reversed(range(count)):
                    d = xml(f'<c:dPt><c:idx val="{j}"/><c:bubble3D val="0"/><c:spPr/></c:dPt>')
                    d[-1].append(solid(colors[j % len(colors)]))
                    at.addnext(d)
                continue
            sp = child(ser, "spPr")
            if sp is None:
                sp = xml("<c:spPr/>")
                child(ser, "tx", "order").addnext(sp)
            line = kind.startswith(("line", "scatter", "radar"))
            drop(sp, "solidFill", "gradFill", "noFill")
            if line:
                ln = child(sp, "ln")
                if ln is None:
                    ln = put(sp, xml('<a:ln w="28575" cap="rnd"/>'), SPPR_ORDER)
                if child(ln, "noFill") is None:
                    drop(ln, "solidFill")
                    ln.insert(0, solid(colors[n % len(colors)]))
                mk = child(ser, "marker")
                if mk is not None and child(mk, "symbol") is not None and child(mk, "symbol").get("val") != "none":
                    drop(mk, "spPr")
                    mk.append(xml("<c:spPr/>"))
                    mk[-1].append(solid(colors[n % len(colors)]))
            else:
                put(sp, solid(colors[n % len(colors)]), SPPR_ORDER)


def series_color(part: Any, index: int, value: str) -> None:
    sers = list(part._element.iter(tag("c:ser")))
    if index >= len(sers):
        return
    ser = sers[index]
    sp = child(ser, "spPr")
    if sp is None:
        sp = xml("<c:spPr/>")
        child(ser, "tx", "order").addnext(sp)
    if local(ser.getparent()).startswith(("line", "scatter", "radar")):
        ln = child(sp, "ln")
        if ln is None:
            ln = put(sp, xml('<a:ln w="28575" cap="rnd"/>'), SPPR_ORDER)
        drop(ln, "solidFill", "noFill")
        ln.insert(0, solid(value))
    else:
        drop(sp, "solidFill", "gradFill", "noFill")
        put(sp, solid(value), SPPR_ORDER)


def style(part: Any, key: str) -> None:
    """Ready-made looks: background, text colour and labels."""
    root = part._element
    drop(root, "spPr", "txPr")
    look = {"plain": (None, None, "tx1"), "clean": (None, None, "tx1"), "soft": ("accent1+80", None, "tx1"), "dark": ("dk2-25", None, "lt1"),
            "framed": ("lt1", "accent1", "tx1")}[key]
    sp = xml("<c:spPr/>")
    sp.append(solid(look[0]))
    ln = xml('<a:ln w="12700"/>')
    ln.append(solid(look[1]))
    sp.append(ln)
    tx = xml('<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400"><a:solidFill/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>')
    tx.find(".//" + tag("a:solidFill")).append(color_xml(look[2]))
    chart = child(root, "chart")
    chart.addnext(tx)
    chart.addnext(sp)
    c = part.chart
    clean = key == "clean"
    _labels(c, clean)
    try:
        c.value_axis.has_major_gridlines = not clean
        c.value_axis.visible = not clean
    except ValueError:
        pass
