"""Basic charts: create openpyxl charts (saved in the XLSX) and preview them with QtCharts."""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.utils.cell import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
from PySide6.QtCharts import (
    QBarCategoryAxis,
    QBarSeries,
    QBarSet,
    QChart,
    QChartView,
    QLineSeries,
    QPieSeries,
    QValueAxis,
)
from PySide6.QtCore import Qt
from PySide6.QtGui import QPainter
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QLineEdit,
    QListWidget,
    QVBoxLayout,
    QWidget,
)

from minioffice.modules.sheet import formula as fx
from minioffice.modules.sheet.workbook_io import SheetDocument

from minioffice.i18n import tr

CHART_TYPES = {"bar": tr('Cột'), "line": tr('Đường'), "pie": tr('Tròn')}


@dataclass
class ChartSpec:
    kind: str
    title: str
    categories: list[str]
    series: list[tuple[str, list[float]]] = field(default_factory=list)


def _num(v: Any) -> float:
    if isinstance(v, bool) or v is None or isinstance(v, (str, fx.XlError)):
        try:
            return float(v) if isinstance(v, str) else 0.0
        except ValueError:
            return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def spec_from_range(doc: SheetDocument, ws: Worksheet, r1: int, c1: int, r2: int, c2: int, kind: str,
                    title: str, header_row: bool, category_col: bool) -> ChartSpec:
    data_r1 = r1 + 1 if header_row else r1
    data_c1 = c1 + 1 if category_col else c1
    cats = [str(doc.value(ws, r, c1)) if category_col else str(r - data_r1 + 1) for r in range(data_r1, r2 + 1)]
    series = []
    for c in range(data_c1, c2 + 1):
        name = str(doc.value(ws, r1, c)) if header_row else tr('Chuỗi {v}', v=c - data_c1 + 1)
        series.append((name, [_num(doc.value(ws, r, c)) for r in range(data_r1, r2 + 1)]))
    return ChartSpec(kind, title, cats, series)


def build_qchart(spec: ChartSpec) -> QChart:
    chart = QChart()
    chart.setTitle(spec.title)
    chart.setAnimationOptions(QChart.AnimationOption.NoAnimation)
    if spec.kind == "pie":
        s = QPieSeries()
        values = spec.series[0][1] if spec.series else []
        for cat, v in zip(spec.categories, values):
            if v > 0:
                sl = s.append(cat, v)
                sl.setLabelVisible(len(values) <= 12)
        chart.addSeries(s)
        chart.legend().setAlignment(Qt.AlignmentFlag.AlignRight)
        return chart
    axis_x = QBarCategoryAxis()
    axis_x.append(spec.categories)
    axis_y = QValueAxis()
    chart.addAxis(axis_x, Qt.AlignmentFlag.AlignBottom)
    chart.addAxis(axis_y, Qt.AlignmentFlag.AlignLeft)
    all_vals = [v for _n, vals in spec.series for v in vals] or [0]
    axis_y.setRange(min(0, min(all_vals)), max(all_vals) * 1.1 if max(all_vals) > 0 else 1)
    if spec.kind == "bar":
        bs = QBarSeries()
        for name, vals in spec.series:
            st = QBarSet(name)
            st.append(vals)
            bs.append(st)
        chart.addSeries(bs)
        bs.attachAxis(axis_x)
        bs.attachAxis(axis_y)
    else:
        for name, vals in spec.series:
            ls = QLineSeries()
            ls.setName(name)
            for i, v in enumerate(vals):
                ls.append(i + 0.5, v)
            chart.addSeries(ls)
            ls.attachAxis(axis_y)
            # Category axis positions are 0..n; use a hidden value axis for x
            vx = QValueAxis()
            vx.setRange(0, max(1, len(vals)))
            vx.setVisible(False)
            chart.addAxis(vx, Qt.AlignmentFlag.AlignBottom)
            ls.attachAxis(vx)
    return chart


def add_openpyxl_chart(ws: Worksheet, r1: int, c1: int, r2: int, c2: int, kind: str, title: str,
                       header_row: bool, category_col: bool) -> None:
    """Insert a real Excel chart object into the worksheet (saved in XLSX)."""
    chart = {"bar": BarChart, "line": LineChart, "pie": PieChart}[kind]()
    chart.title = title or None
    data_c1 = c1 + 1 if category_col else c1
    data = Reference(ws, min_col=data_c1, min_row=r1, max_col=c2 if kind != "pie" else data_c1, max_row=r2)
    chart.add_data(data, titles_from_data=header_row)
    if category_col:
        cats = Reference(ws, min_col=c1, min_row=r1 + 1 if header_row else r1, max_row=r2)
        chart.set_categories(cats)
    chart.width = 16
    chart.height = 8
    ws.add_chart(chart, f"{get_column_letter(c2 + 2)}{r1}")


def spec_from_openpyxl(doc: SheetDocument, ws: Worksheet, chart: Any) -> ChartSpec | None:
    """Read an existing openpyxl chart's references so it can be previewed."""
    kind = {"BarChart": "bar", "BarChart3D": "bar", "LineChart": "line", "LineChart3D": "line",
            "PieChart": "pie", "PieChart3D": "pie", "DoughnutChart": "pie"}.get(type(chart).__name__)
    if kind is None:
        return None

    def values(ref: str | None) -> list[Any]:
        if not ref:
            return []
        sheet, addr = fx.split_sheet(ref.replace("$", ""))
        sheet = sheet or ws.title
        if sheet not in doc.wb.sheetnames:
            return []
        tws = doc.wb[sheet]
        area = fx.parse_area(addr, tws.max_row, tws.max_column)
        if area is None:
            return []
        r1, c1, r2, c2 = area
        return [doc.value(tws, r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]

    title = ""
    try:
        if chart.title and chart.title.tx and chart.title.tx.rich:
            title = "".join(r.t for p in chart.title.tx.rich.p for r in (p.r or []))
    except AttributeError:
        title = ""
    series = []
    cats: list[str] = []
    for i, s in enumerate(chart.series):
        vals = values(s.val.numRef.f if s.val and s.val.numRef else None)
        name = tr('Chuỗi {v}', v=i + 1)
        if s.tx and s.tx.strRef is not None:
            nv = values(s.tx.strRef.f)
            if nv:
                name = str(nv[0])
        if not cats and s.cat is not None:
            ref = s.cat.numRef.f if s.cat.numRef is not None else (s.cat.strRef.f if s.cat.strRef is not None else None)
            cats = [str(v) for v in values(ref)]
        series.append((name, [_num(v) for v in vals]))
    n = max((len(v) for _n, v in series), default=0)
    if len(cats) < n:
        cats = cats + [str(i + 1) for i in range(len(cats), n)]
    return ChartSpec(kind, title or tr('Biểu đồ'), cats[:n], series)


class ChartDialog(QDialog):
    """Create a chart from the selected range, with live preview."""

    def __init__(self, doc: SheetDocument, ws: Worksheet, area: tuple[int, int, int, int], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr('Tạo biểu đồ'))
        self.resize(720, 520)
        self.doc, self.ws, self.area = doc, ws, area
        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.kind = QComboBox()
        for k, label in CHART_TYPES.items():
            self.kind.addItem(label, k)
        self.title = QLineEdit(tr('Biểu đồ'))
        r1, c1, _r2, _c2 = area
        first_row_text = any(isinstance(doc.value(ws, r1, c), str) for c in range(c1, area[3] + 1))
        first_col_text = any(isinstance(doc.value(ws, r, c1), str) for r in range(r1 + 1, area[2] + 1))
        self.header = QCheckBox(tr('Hàng đầu là tên chuỗi'))
        self.header.setChecked(first_row_text)
        self.catcol = QCheckBox(tr('Cột đầu là nhãn danh mục'))
        self.catcol.setChecked(first_col_text)
        form.addRow(tr('Loại:'), self.kind)
        form.addRow(tr('Tiêu đề:'), self.title)
        form.addRow(self.header)
        form.addRow(self.catcol)
        lay.addLayout(form)
        self.view = QChartView()
        self.view.setRenderHint(QPainter.RenderHint.Antialiasing)
        lay.addWidget(self.view, 1)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.button(QDialogButtonBox.StandardButton.Ok).setText(tr('Chèn vào sheet'))
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        for w in (self.kind,):
            w.currentIndexChanged.connect(self.update_preview)
        self.title.textChanged.connect(self.update_preview)
        self.header.toggled.connect(self.update_preview)
        self.catcol.toggled.connect(self.update_preview)
        self.update_preview()

    def options(self) -> tuple[str, str, bool, bool]:
        return self.kind.currentData(), self.title.text(), self.header.isChecked(), self.catcol.isChecked()

    def update_preview(self) -> None:
        kind, title, header, cat = self.options()
        spec = spec_from_range(self.doc, self.ws, *self.area, kind, title, header, cat)
        self.view.setChart(build_qchart(spec))


class ChartsViewer(QDialog):
    """Preview the charts that exist in a worksheet (rendered from their data references)."""

    def __init__(self, doc: SheetDocument, ws: Worksheet, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr('Biểu đồ trong {title}', title=ws.title))
        self.resize(760, 520)
        lay = QVBoxLayout(self)
        self.list = QListWidget()
        self.list.setMaximumHeight(90)
        lay.addWidget(self.list)
        self.view = QChartView()
        self.view.setRenderHint(QPainter.RenderHint.Antialiasing)
        lay.addWidget(self.view, 1)
        self.specs = []
        for i, ch in enumerate(getattr(ws, "_charts", [])):
            spec = spec_from_openpyxl(doc, ws, ch)
            label = f"{i + 1}. {type(ch).__name__}"
            if spec is not None:
                label += f" — {spec.title}"
            self.list.addItem(label)
            self.specs.append(spec)
        self.list.currentRowChanged.connect(self._show)
        if self.specs:
            self.list.setCurrentRow(0)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def _show(self, i: int) -> None:
        spec = self.specs[i] if 0 <= i < len(self.specs) else None
        if spec is None:
            c = QChart()
            c.setTitle(tr('Loại biểu đồ này chưa xem trước được (vẫn được giữ nguyên khi lưu)'))
            self.view.setChart(c)
        else:
            self.view.setChart(build_qchart(spec))
