"""Floating objects of a worksheet: pictures, MiniOffice drawings and charts.

Everything here works on openpyxl's own objects, so what is drawn is what gets saved:

* pictures and drawings are ``openpyxl.drawing.image.Image``; a drawing (shape, text box, equation...)
  carries its editable description in the picture's alternative text, as in MiniWriter;
* charts are openpyxl charts. :class:`ChartInfo` reads one into plain settings and builds a new one.
"""
from __future__ import annotations

import re
import io
from copy import deepcopy
from dataclasses import dataclass, field, replace
from typing import Any

from openpyxl.chart import (AreaChart, BarChart, DoughnutChart, LineChart, PieChart, ScatterChart)
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import (AbsoluteAnchor, AnchorMarker, OneCellAnchor, SpreadsheetDrawing,
                                                  TwoCellAnchor)
from openpyxl.drawing.geometry import Transform2D
from openpyxl.drawing.xdr import XDRPoint2D, XDRPositiveSize2D
from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter
from openpyxl.utils.units import cm_to_EMU
from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QRectF
from PySide6.QtGui import QImage

from minioffice.i18n import tr
from minioffice.modules.sheet import formula as fx

EMU = 9525  # per pixel at 96 dpi
SPEC_KINDS = ("shape", "textbox", "textart", "smartart", "equation", "icon")


# --------------------------------------------------------------- geometry
class Metrics:
    """Pixel positions of columns and rows at 100 % (hidden ones have no size)."""

    def __init__(self, ws: Any, auto: dict[int, int] | None = None) -> None:
        self.ws = ws
        self.auto = auto or {}   # rows grown to fit wrapped or large text (height not stored in the file)

    def col_width(self, c: int) -> int:
        letter = get_column_letter(c)
        if letter in self.ws.column_dimensions:
            d = self.ws.column_dimensions[letter]
            if d.hidden:
                return 0
            if d.width and d.customWidth:
                return width_to_px(d.width)
        return default_col_px(self.ws)

    def row_height(self, r: int) -> int:
        if r in self.ws.row_dimensions:
            d = self.ws.row_dimensions[r]
            if d.hidden:
                return 0
            if d.height:
                return round(d.height * 96 / 72)
        return self.auto.get(r) or default_row_px(self.ws)

    def x(self, c: int, off: float = 0) -> float:
        return sum(self.col_width(i) for i in range(1, c)) + off

    def y(self, r: int, off: float = 0) -> float:
        base = default_row_px(self.ws)
        extra = sum(self.row_height(i) - base for i in set(self.ws.row_dimensions) | set(self.auto) if i < r)
        return (r - 1) * base + extra + off

    def cell_at(self, x: float, y: float) -> tuple[int, int, float, float]:
        """(row, column, offset y, offset x) of a sheet position."""
        c, x = 1, max(0.0, x)
        while c < 16_384 and x >= (w := self.col_width(c)):
            x -= w
            c += 1
        r, y = 1, max(0.0, y)
        while r < 1_048_576 and y >= (h := self.row_height(r)):
            y -= h
            r += 1
        return r, c, y, x


def width_to_px(width: float) -> int:
    return int(width * 7 + 5)


def px_to_width(px: float) -> float:
    return round(max(0.0, (px - 5) / 7), 2)


def default_col_px(ws: Any) -> int:
    w = ws.sheet_format.defaultColWidth
    return width_to_px(w) if w else 64


def column_of(ws: Any, letter: str) -> Any:
    """The settings of a column; a new record keeps the width the column has now (openpyxl starts at 13)."""
    new = letter not in ws.column_dimensions
    dim = ws.column_dimensions[letter]
    if new:
        dim.width = px_to_width(default_col_px(ws))
    return dim


def default_row_px(ws: Any) -> int:
    h = ws.sheet_format.defaultRowHeight
    return round((h or 15) * 96 / 72)


def rect_of(m: Metrics, obj: Any) -> QRectF:
    """Position of an object on the sheet, in pixels at 100 %."""
    a = obj.anchor
    if isinstance(a, str):
        r, c = coordinate_to_tuple(a)
        w, h = (obj.width, obj.height) if isinstance(obj, Image) else (cm_to_EMU(obj.width) / EMU, cm_to_EMU(obj.height) / EMU)
        return QRectF(m.x(c), m.y(r), w, h)
    if isinstance(a, AbsoluteAnchor):
        return QRectF(a.pos.x / EMU, a.pos.y / EMU, a.ext.width / EMU, a.ext.height / EMU)
    f = a._from
    x, y = m.x(f.col + 1, f.colOff / EMU), m.y(f.row + 1, f.rowOff / EMU)
    if isinstance(a, TwoCellAnchor):
        t = a.to
        return QRectF(x, y, max(1.0, m.x(t.col + 1, t.colOff / EMU) - x), max(1.0, m.y(t.row + 1, t.rowOff / EMU) - y))
    return QRectF(x, y, a.ext.width / EMU, a.ext.height / EMU)


def placement(obj: Any) -> str:
    """"move" (with cells), "size" (move and size with cells) or "free"."""
    a = obj.anchor
    if isinstance(a, AbsoluteAnchor):
        return "free"
    if isinstance(a, TwoCellAnchor):
        return {"oneCell": "move", "absolute": "free"}.get(a.editAs or "twoCell", "size")
    return "move"


def place(m: Metrics, obj: Any, r: QRectF, mode: str | None = None) -> None:
    """Move/resize an object, keeping its placement unless *mode* is given."""
    mode = mode or placement(obj)
    old = obj.anchor
    pic = getattr(old, "pic", None)
    w, h = max(8.0, r.width()), max(8.0, r.height())
    x, y = max(0.0, r.x()), max(0.0, r.y())

    def mark(px: float, py: float) -> AnchorMarker:
        row, col, oy, ox = m.cell_at(px, py)
        return AnchorMarker(col=col - 1, colOff=int(ox * EMU), row=row - 1, rowOff=int(oy * EMU))

    ext = XDRPositiveSize2D(int(w * EMU), int(h * EMU))
    if mode == "free":
        a: Any = AbsoluteAnchor(pos=XDRPoint2D(int(x * EMU), int(y * EMU)), ext=ext)
    elif mode == "size":
        a = TwoCellAnchor(editAs="twoCell", _from=mark(x, y), to=mark(x + w, y + h))
    else:
        a = OneCellAnchor(_from=mark(x, y), ext=ext)
    a.pic = pic
    obj.anchor = a
    if isinstance(obj, Image):
        obj.width, obj.height = w, h
        if pic is not None and pic.spPr is not None and pic.spPr.xfrm is not None:
            pic.spPr.xfrm.ext = None  # the anchor decides the size
            pic.spPr.xfrm.off = None
    else:
        obj.width, obj.height = w * EMU / 360000, h * EMU / 360000


# --------------------------------------------------------------- pictures
def _frame(img: Image) -> Any:
    """The picture frame of an image (created on demand), which holds its rotation and description."""
    a = img.anchor
    if isinstance(a, str):
        raise ValueError("anchor the picture first")
    if a.pic is None:
        a.pic = SpreadsheetDrawing()._picture_frame(1)
    return a.pic


def keep_bytes(img: Image) -> Image:
    """Make an image reusable: openpyxl closes the picture's stream on every save."""
    if not hasattr(img, "_mo_bytes"):
        ref = img.ref
        if isinstance(ref, io.BytesIO):
            data = ref.getvalue()
        elif hasattr(ref, "read"):
            ref.seek(0)
            data = ref.read()
        elif isinstance(ref, (str, bytes)):
            with open(ref, "rb") as fh:
                data = fh.read()
        else:  # a PIL image
            buf = io.BytesIO()
            ref.save(buf, format="png")
            data = buf.getvalue()
        if img.format not in ("png", "jpeg", "gif"):
            from PIL import Image as PILImage

            buf = io.BytesIO()
            PILImage.open(io.BytesIO(data)).save(buf, format="png")
            data, img.format = buf.getvalue(), "png"
        img._mo_bytes = data
        img._data = lambda: data
    return img


def new_picture(data: bytes, m: Metrics, x: float, y: float, w: float | None = None, h: float | None = None,
                spec: dict | None = None) -> Image:
    img = keep_bytes(Image(io.BytesIO(data)))
    w, h = w or img.width, h or img.height
    img.anchor = "A1"
    place(m, img, QRectF(x, y, w, h), "move")
    if spec is not None:
        set_spec(img, spec)
    return img


def qimage(img: Image) -> QImage:
    keep_bytes(img)
    got = getattr(img, "_mo_qimage", None)
    if got is None:
        got = img._mo_qimage = QImage.fromData(QByteArray(img._mo_bytes))
    return got


def png_bytes(image: QImage) -> bytes:
    ba = QByteArray()
    buf = QBuffer(ba)
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    image.save(buf, "PNG")
    buf.close()
    return bytes(ba.data())


def rotation(img: Any) -> float:
    a = getattr(img, "anchor", None)
    pic = getattr(a, "pic", None)
    x = pic.spPr.xfrm if pic is not None and pic.spPr is not None else None
    return (x.rot or 0) / 60000 if x is not None else 0.0


def set_rotation(img: Image, degrees: float) -> None:
    pic = _frame(img)
    if pic.spPr.xfrm is None:
        pic.spPr.xfrm = Transform2D()
    pic.spPr.xfrm.rot = int((degrees % 360) * 60000)


def spec_of(img: Any) -> dict | None:
    """The MiniOffice drawing behind a picture, or None for an ordinary picture."""
    if hasattr(img, "_mo_spec"):
        return img._mo_spec
    from minioffice.modules.writer.insert_objects import SPEC_MARK, spec_from_descr

    pic = getattr(getattr(img, "anchor", None), "pic", None)
    descr = pic.nvPicPr.cNvPr.descr if pic is not None and pic.nvPicPr is not None else None
    spec = None
    if descr and SPEC_MARK in descr:
        import json

        try:
            raw = json.loads(descr.split(SPEC_MARK, 1)[1])
        except ValueError:
            raw = None
        if isinstance(raw, dict) and raw.get("kind") in ("equation", "icon"):
            spec = raw
        else:
            spec = spec_from_descr(descr)
    if isinstance(img, Image):
        img._mo_spec = spec
    return spec


def set_spec(img: Image, spec: dict) -> None:
    import json

    from minioffice.modules.writer.insert_objects import SPEC_MARK, spec_descr

    img._mo_spec = spec
    if spec["kind"] in ("equation", "icon"):
        text = label_of_spec(spec) + "\n" + SPEC_MARK + json.dumps(spec, ensure_ascii=False, separators=(",", ":"))
    else:
        text = spec_descr(spec)
    _frame(img).nvPicPr.cNvPr.descr = text


def label_of_spec(spec: dict) -> str:
    if spec["kind"] == "equation":
        return tr("Phương trình: {v}", v=spec.get("source", ""))
    if spec["kind"] == "icon":
        return tr("Biểu tượng")
    from minioffice.modules.writer.insert_objects import spec_label

    return spec_label(spec)


def render_spec(spec: dict) -> QImage:
    """Draw a MiniOffice drawing (reuses MiniWriter's shape library)."""
    if spec["kind"] == "equation":
        from minioffice.modules.writer import equation

        return equation.render(equation.parse(spec["source"]), float(spec.get("size", 24)))
    if spec["kind"] == "icon":
        from minioffice.modules.sheet.resources.icons import icon

        return icon(spec["name"], color=spec.get("fill") or "#2F6FED").pixmap(256, 256).toImage()
    from minioffice.modules.writer import insert_objects

    return insert_objects.render_spec(spec)


def spec_picture(m: Metrics, spec: dict, x: float, y: float) -> Image:
    image = render_spec(spec)
    dpr = image.devicePixelRatio() or 1
    w, h = (64.0, 64.0) if spec["kind"] == "icon" else (image.width() / dpr, image.height() / dpr)
    return new_picture(png_bytes(image), m, x, y, float(spec.get("w") or w), float(spec.get("h") or h), spec)


def redraw(m: Metrics, img: Image, spec: dict) -> Image:
    """A new picture for *spec* at the place (and with the rotation) of *img*."""
    r = rect_of(m, img)
    rot = rotation(img)
    mode = placement(img)
    image = render_spec(spec)
    new = new_picture(png_bytes(image), m, r.x(), r.y(), float(spec.get("w") or r.width()),
                      float(spec.get("h") or r.height()), spec)
    place(m, new, rect_of(m, new), mode)
    if rot:
        set_rotation(new, rot)
    return new


def kind_of(obj: Any) -> str:
    """"chart", "shape" or "image"."""
    if not isinstance(obj, Image):
        return "chart"
    return "shape" if spec_of(obj) else "image"


# ----------------------------------------------------------------- charts
KINDS = {  # key -> (label, chart_lib type used for drawing)
    "column": (tr("Cột"), "column"), "column_stacked": (tr("Cột chồng"), "column_stacked"),
    "bar": (tr("Thanh ngang"), "hbar"), "bar_stacked": (tr("Thanh chồng"), "hbar_stacked"),
    "line": (tr("Đường"), "line"), "line_markers": (tr("Đường có điểm"), "line_markers"),
    "pie": (tr("Tròn"), "pie"), "doughnut": (tr("Vành khuyên"), "doughnut"), "area": (tr("Vùng"), "area"),
    "area_stacked": (tr("Vùng chồng"), "area_stacked"), "scatter": (tr("Phân tán"), "scatter"),
    "combo": (tr("Kết hợp cột và đường"), "column"),
}
LEGEND = {"b": tr("Dưới"), "t": tr("Trên"), "r": tr("Phải"), "l": tr("Trái"), "": tr("Không có")}


@dataclass
class ChartInfo:
    kind: str = "column"
    title: str = ""
    # (name reference or literal, value reference) with sheet-qualified references
    series: list[tuple[str, str]] = field(default_factory=list)
    cats: str = ""
    legend: str = "b"
    x_title: str = ""
    y_title: str = ""
    grid: bool = True
    labels: bool = False
    axes: bool = True
    palette: str = "office"


def _title_text(t: Any) -> str:
    try:
        return "".join(r.t for p in t.tx.rich.p for r in (p.r or []))
    except (AttributeError, TypeError):
        return ""


def chart_info(chart: Any) -> ChartInfo | None:
    """Settings of an openpyxl chart, or None when the type cannot be drawn here."""
    name = type(chart).__name__.replace("3D", "")
    combo = len(getattr(chart, "_charts", [])) > 1
    if name == "BarChart":
        kind = "bar" if chart.type == "bar" else "column"
        if chart.grouping in ("stacked", "percentStacked"):
            kind += "_stacked"
        if combo:
            kind = "combo"
    elif name == "LineChart":
        marks = any(s.marker is not None and s.marker.symbol not in (None, "none") for s in chart.series)
        kind = "line_markers" if marks else "line"
    elif name == "AreaChart":
        kind = "area_stacked" if chart.grouping == "stacked" else "area"
    elif name in ("PieChart", "DoughnutChart", "ScatterChart"):
        kind = {"PieChart": "pie", "DoughnutChart": "doughnut", "ScatterChart": "scatter"}[name]
    else:
        return None
    info = ChartInfo(kind, _title_text(chart.title), palette=getattr(chart, "_mo_palette", "") or "")
    all_series = [s for c in (getattr(chart, "_charts", None) or [chart]) for s in c.series]
    for s in all_series:
        val = s.yVal if name == "ScatterChart" else s.val
        ref = val.numRef.f if val is not None and val.numRef is not None else ""
        nm = ""
        if s.tx is not None:
            nm = "=" + s.tx.strRef.f if s.tx.strRef is not None else (s.tx.v or "")
        info.series.append((nm, ref))
        cat = s.xVal if name == "ScatterChart" else s.cat
        if not info.cats and cat is not None:
            for r in (cat.numRef, cat.strRef):
                if r is not None:
                    info.cats = r.f
                    break
    info.legend = (chart.legend.position or "r") if chart.legend is not None else ""
    if hasattr(chart, "x_axis"):
        info.x_title, info.y_title = _title_text(chart.x_axis.title), _title_text(chart.y_axis.title)
        info.grid = chart.y_axis.majorGridlines is not None
        info.axes = not chart.x_axis.delete
    info.labels = bool(chart.dataLabels is not None and chart.dataLabels.showVal) or \
        any(s.dLbls is not None and s.dLbls.showVal for s in all_series)
    if not info.palette:
        info.palette = _guess_palette(all_series)
    return info


def _guess_palette(series: list) -> str:
    from minioffice.modules.writer.chart_lib import PALETTES

    try:
        s = series[0]
        gp = s.dPt[0].graphicalProperties if s.dPt else s.graphicalProperties
        fill = gp.solidFill or gp.line.solidFill
        rgb = "#" + fill.srgbClr.val.upper()
    except (AttributeError, IndexError, TypeError):
        return "office"
    return next((k for k, v in PALETTES.items() if v[0].upper() == rgb), "office")


def _ref(text: str) -> str:
    return text.lstrip("=")


def build_chart(info: ChartInfo, points: int = 0) -> Any:
    """A new openpyxl chart from settings."""
    from minioffice.modules.writer.chart_lib import PALETTES

    colors = [c[1:] for c in PALETTES.get(info.palette, PALETTES["office"])]
    base = info.kind.split("_")[0]
    cls = {"column": BarChart, "bar": BarChart, "combo": BarChart, "line": LineChart, "pie": PieChart,
           "doughnut": DoughnutChart, "area": AreaChart, "scatter": ScatterChart}[base]
    chart = cls()
    if cls is BarChart:
        chart.type = "bar" if base == "bar" else "col"
        chart.grouping = "stacked" if info.kind.endswith("stacked") else "clustered"
        chart.overlap = 100 if info.kind.endswith("stacked") else None
    elif cls is AreaChart:
        chart.grouping = "stacked" if info.kind.endswith("stacked") else "standard"
    elif cls is ScatterChart:
        chart.style = 13
        chart.scatterStyle = "lineMarker"
    other = LineChart() if base == "combo" and len(info.series) > 1 else None
    from openpyxl.chart.data_source import AxDataSource, NumDataSource, NumRef, StrRef
    from openpyxl.chart.marker import DataPoint, Marker
    from openpyxl.chart.series import Series as PlainSeries, SeriesLabel, XYSeries

    for i, (name, vals) in enumerate(info.series):
        color = colors[i % len(colors)]
        s = XYSeries() if cls is ScatterChart else PlainSeries()
        s = s if cls is ScatterChart else _plain_series()
        num = NumDataSource(numRef=NumRef(f=_ref(vals)))
        cat = AxDataSource(strRef=StrRef(f=_ref(info.cats))) if info.cats else None
        if cls is ScatterChart:
            s.yVal = num
            if info.cats:
                s.xVal = AxDataSource(numRef=NumRef(f=_ref(info.cats)))
            s.marker = Marker(symbol="circle", size=7)
            s.marker.graphicalProperties = GraphicalProperties(solidFill=color)
            s.graphicalProperties = GraphicalProperties()
            s.graphicalProperties.line.noFill = True
        else:
            s.val, s.cat = num, cat
            s.graphicalProperties = GraphicalProperties()
            as_line = cls is LineChart or (other is not None and i == len(info.series) - 1)
            if as_line:
                s.graphicalProperties.line.solidFill = color
                s.graphicalProperties.line.width = 28575
                s.smooth = False
                s.marker = Marker(symbol="circle" if info.kind == "line_markers" else "none")
                if info.kind == "line_markers":
                    s.marker.graphicalProperties = GraphicalProperties(solidFill=color)
            elif cls in (PieChart, DoughnutChart):
                for p in range(min(points, 60)):
                    dp = DataPoint(idx=p)
                    dp.graphicalProperties = GraphicalProperties(solidFill=colors[p % len(colors)])
                    s.dPt.append(dp)
            else:
                s.graphicalProperties.solidFill = color
        if name:
            s.tx = SeriesLabel(strRef=StrRef(f=name[1:])) if name.startswith("=") else SeriesLabel(v=name)
        target = other if other is not None and i == len(info.series) - 1 else chart
        target.series.append(s)
    chart.title = info.title or None
    if chart.legend is not None:
        if info.legend:
            chart.legend.position = info.legend
        else:
            chart.legend = None
    if info.labels:
        chart.dataLabels = DataLabelList()
        chart.dataLabels.showVal = True
        for k in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
            setattr(chart.dataLabels, k, False)
    if hasattr(chart, "x_axis"):
        chart.x_axis.title, chart.y_axis.title = info.x_title or None, info.y_title or None
        chart.x_axis.delete = chart.y_axis.delete = not info.axes
        if not info.grid:
            chart.y_axis.majorGridlines = None
    if other is not None:
        other.x_axis.delete = other.y_axis.delete = not info.axes
        chart += other
    chart._mo_palette = info.palette
    return chart


def _plain_series() -> Any:
    from openpyxl.chart.series import Series as RawSeries

    return RawSeries()


def quote(sheet: str) -> str:
    """Sheet name as written before '!': quoted unless it is a plain name that cannot be read as a cell."""
    if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*", sheet) and not re.fullmatch(r"(?i)[a-z]{1,3}\d+|[rc]\d*|r\d*c\d*|true|false", sheet):
        return sheet
    return "'" + sheet.replace("'", "''") + "'"


def info_from_range(doc: Any, ws: Any, area: tuple[int, int, int, int], kind: str, title: str = "",
                    header: bool | None = None, category: bool | None = None) -> ChartInfo:
    """Guess series, names and categories from a block of cells."""
    r1, c1, r2, c2 = area
    val = lambda r, c: doc.value(ws, r, c)  # noqa: E731
    if header is None:
        header = r2 > r1 and any(isinstance(val(r1, c), str) and val(r1, c) for c in range(c1 + (c2 > c1), c2 + 1))
    if category is None:
        first = [val(r, c1) for r in range(r1 + bool(header), r2 + 1)]
        category = c2 > c1 and (kind == "scatter" or any(isinstance(v, str) and v or hasattr(v, "year") for v in first))
    top, left = r1 + (1 if header else 0), c1 + (1 if category else 0)
    q = quote(ws.title)

    def ref(c: int, a: int, b: int) -> str:
        L = get_column_letter(c)
        return f"{q}!${L}${a}:${L}${b}"

    info = ChartInfo(kind, title, cats=ref(c1, top, r2) if category else "")
    last = left if kind in ("pie", "doughnut") else c2
    for c in range(left, last + 1):
        L = get_column_letter(c)
        info.series.append((f"={q}!${L}${r1}" if header else tr("Chuỗi {v}", v=c - left + 1), ref(c, top, r2)))
    if kind in ("pie", "doughnut"):
        info.legend, info.labels = "r", True
    if not title and header and len(info.series) == 1:
        info.title = str(val(r1, left) or "")
    return info


def read_ref(doc: Any, ws: Any, ref: str) -> list[Any]:
    if not ref:
        return []
    out = []
    for part in ref.strip("()").split(",") if "'" not in ref else [ref]:
        sheet, addr = fx.split_sheet(part.lstrip("="))
        sheet = sheet or ws.title
        if sheet not in doc.wb.sheetnames:
            continue
        t = doc.wb[sheet]
        area = fx.parse_area(addr.replace("$", ""), t.max_row, t.max_column)
        if area is None:
            continue
        r1, c1, r2, c2 = area
        out += [doc.value(t, r, c) for r in range(r1, min(r2, r1 + 5000) + 1) for c in range(c1, c2 + 1)]
    return out


def draw_spec(doc: Any, ws: Any, info: ChartInfo, w: float, h: float) -> dict:
    """The chart as a MiniWriter chart spec with current cell values (what chart_lib draws)."""
    from minioffice.modules.sheet.model import format_value

    def num(v: Any) -> float:
        if isinstance(v, bool) or not isinstance(v, (int, float)):
            return fx.to_serial(v) if hasattr(v, "year") else 0.0
        return float(v)

    series = []
    for i, (name, ref) in enumerate(info.series):
        if name.startswith("="):
            got = read_ref(doc, ws, name[1:])
            name = format_value(got[0]) if got else ""
        series.append([name or tr("Chuỗi {v}", v=i + 1), [num(v) for v in read_ref(doc, ws, info.series[i][1])]])
    n = max((len(s[1]) for s in series), default=0)
    cats = [format_value(v) for v in read_ref(doc, ws, info.cats)] or [str(i + 1) for i in range(n)]
    return {"kind": "chart", "type": KINDS[info.kind][1], "title": info.title, "categories": cats, "series": series,
            "w": max(60, w), "h": max(50, h), "legend": {"b": "bottom", "t": "top", "l": "left", "r": "right"}.get(info.legend, "none"),
            "labels": info.labels, "grid": info.grid, "x_title": info.x_title, "y_title": info.y_title,
            "palette": info.palette, "combo": info.kind == "combo", "axes": info.axes}


def render_chart(doc: Any, ws: Any, chart: Any, w: float, h: float) -> QImage | None:
    """Picture of a chart from the current cell values, or None if its type is not supported."""
    from PySide6.QtCharts import QBarCategoryAxis, QLineSeries, QValueAxis
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QColor, QPainter, QPen
    from PySide6.QtWidgets import QGraphicsScene

    from minioffice.modules.writer import chart_lib

    info = chart_info(chart)
    if info is None:
        return None
    spec = draw_spec(doc, ws, info, w, h)
    line = None
    if spec["combo"] and len(spec["series"]) > 1:
        line = spec["series"][-1]
        spec = dict(spec, series=spec["series"][:-1])
    qc = chart_lib.build(spec)
    if line is not None:
        cat_axis = next(a for a in qc.axes() if isinstance(a, QBarCategoryAxis))
        val_axis = next(a for a in qc.axes() if isinstance(a, QValueAxis))
        ls = QLineSeries()
        ls.setName(line[0])
        colors = chart_lib.PALETTES.get(info.palette, chart_lib.PALETTES["office"])
        ls.setPen(QPen(QColor(colors[len(spec["series"]) % len(colors)]), 2.5))
        for i, v in enumerate(line[1]):
            ls.append(i, v)
        qc.addSeries(ls)
        ls.attachAxis(cat_axis)
        ls.attachAxis(val_axis)
        top = max(line[1] + [val_axis.max()])
        val_axis.setRange(min(line[1] + [val_axis.min()]), top)
        val_axis.applyNiceNumbers()
    longest = max((len(c) for c in spec["categories"]), default=0)
    if longest * 6.5 > (spec["w"] - 90) / max(1, len(spec["categories"])):  # upright labels instead of "T..." (Qt also cuts slanted ones)
        for a in qc.axes():
            if isinstance(a, QBarCategoryAxis) and info.kind != "bar":
                a.setLabelsAngle(-90)
    if not info.axes:
        for a in qc.axes():
            a.setVisible(False)
    scene = QGraphicsScene()
    scene.addItem(qc)
    qc.setGeometry(QRectF(0, 0, spec["w"], spec["h"]))
    img = QImage(int(spec["w"] * 2), int(spec["h"] * 2), QImage.Format.Format_ARGB32_Premultiplied)
    img.setDevicePixelRatio(2)
    img.fill(Qt.GlobalColor.white)
    p = QPainter(img)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setRenderHint(QPainter.RenderHint.TextAntialiasing)
    scene.render(p, QRectF(0, 0, spec["w"], spec["h"]), QRectF(0, 0, spec["w"], spec["h"]))
    p.end()
    scene.removeItem(qc)
    qc.deleteLater()
    return img


def change_chart(doc: Any, ws: Any, chart: Any, **changes: Any) -> Any:
    """A copy of *chart* with some settings changed, at the same place."""
    info = chart_info(chart)
    if info is None:
        return chart
    info = replace(info, **changes)
    points = len(read_ref(doc, ws, info.series[0][1])) if info.series else 0
    new = build_chart(info, points)
    new.anchor, new.width, new.height = deepcopy(chart.anchor), chart.width, chart.height
    return new


def new_picture_like(img: Image) -> Image:
    """An independent copy of a picture (same place, rotation and drawing description)."""
    keep_bytes(img)
    new = keep_bytes(Image(io.BytesIO(img._mo_bytes)))
    new.width, new.height = img.width, img.height
    new.anchor = deepcopy(img.anchor)
    if spec_of(img) is not None:
        new._mo_spec = deepcopy(spec_of(img))
    return new
