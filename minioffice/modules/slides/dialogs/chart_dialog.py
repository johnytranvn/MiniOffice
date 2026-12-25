"""Data and options of a chart, with a live picture of it."""
from __future__ import annotations

from types import SimpleNamespace
from typing import Any

from PySide6.QtCore import QEvent, QRectF, Qt, QTimer
from PySide6.QtGui import QKeySequence, QPainter
from PySide6.QtWidgets import (QApplication, QCheckBox, QDialog, QFormLayout, QHBoxLayout, QLineEdit, QPushButton, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget)
from pptx.chart.chart import Chart

from minioffice.i18n import tr
from minioffice.modules.sheet.dialogs.common import buttons, combo, hint
from minioffice.modules.slides import chart_painter, charts


def number(text: str) -> float | None:
    """12,5 and 12.5 and 1.234,5 are all understood."""
    t = text.strip().replace(" ", "").replace("\u00a0", "").rstrip("%")
    if not t:
        return None
    if "," in t and "." in t:
        t = t.replace(".", "").replace(",", ".") if t.rfind(",") > t.rfind(".") else t.replace(",", "")
    try:
        return float(t.replace(",", "."))
    except ValueError:
        return None


class _Picture(QWidget):
    def __init__(self, dlg: "ChartDialog") -> None:
        super().__init__()
        self.dlg = dlg
        self.setMinimumSize(330, 250)

    def paintEvent(self, _e: Any) -> None:  # noqa: N802 - Qt API
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.fillRect(self.rect(), Qt.GlobalColor.white)
        s = self.dlg.spec()
        if s.cats and s.series:
            k = 4       # the painter works in quarter pixels
            p.scale(1 / k, 1 / k)
            box = QRectF(0, 0, self.width() * k, self.height() * k).adjusted(4 * k, 4 * k, -4 * k, -4 * k)
            root = charts.chart_xml(s)[0]
            charts.apply(SimpleNamespace(chart=Chart(root, None)), s)
            m = chart_painter.read(root, self.dlg.theme)
            chart_painter.ChartPainter(m, self.dlg.theme, lambda c: c).paint(p, box)
        p.end()


class ChartDialog(QDialog):
    def __init__(self, spec: charts.ChartSpec, theme: Any, tab: Any) -> None:
        super().__init__(tab)
        self.theme, self.start = theme, spec
        self.setWindowTitle(tr("Biểu đồ"))
        self.resize(900, 520)
        lay = QVBoxLayout(self)
        top = QHBoxLayout()
        left = QVBoxLayout()
        left.addWidget(hint(tr("Hàng đầu là tên chuỗi, cột đầu là nhãn. Dán được bảng từ MiniSpreadsheet hoặc Excel (Ctrl+V).")))
        rows = spec.rows()
        self.table = QTableWidget(max(len(rows) + 2, 8), max(len(rows[0]) + 1, 5))
        self.table.horizontalHeader().setDefaultSectionSize(92)
        for i, r in enumerate(rows):
            for j, v in enumerate(r):
                self.table.setItem(i, j, QTableWidgetItem(str(v)))
        self.table.installEventFilter(self)
        left.addWidget(self.table, 1)
        row = QHBoxLayout()
        for text, fn in ((tr("Thêm hàng"), lambda: self.table.insertRow(self.table.rowCount())), (tr("Thêm cột"), lambda: self.table.insertColumn(self.table.columnCount())),
                         (tr("Đổi hàng và cột"), self.swap)):
            b = QPushButton(text)
            b.setAutoDefault(False)
            b.clicked.connect(lambda _c=False, fn=fn: fn())
            row.addWidget(b)
        row.addStretch(1)
        left.addLayout(row)
        top.addLayout(left, 3)
        right = QVBoxLayout()
        self.picture = _Picture(self)
        right.addWidget(self.picture, 1)
        f = QFormLayout()
        self.kind = combo({k: v[0] for k, v in charts.KINDS.items()}, spec.kind)
        self.title, self.x, self.y = QLineEdit(spec.title), QLineEdit(spec.x_title), QLineEdit(spec.y_title)
        self.legend = combo(charts.LEGENDS, spec.legend)
        self.labels, self.grid = QCheckBox(tr("Nhãn số liệu")), QCheckBox(tr("Đường lưới"))
        self.labels.setChecked(spec.labels)
        self.grid.setChecked(spec.grid)
        for text, w in ((tr("Loại:"), self.kind), (tr("Tiêu đề:"), self.title), (tr("Trục ngang:"), self.x), (tr("Trục dọc:"), self.y), (tr("Chú giải:"), self.legend)):
            f.addRow(text, w)
        f.addRow(self.labels, self.grid)
        right.addLayout(f)
        top.addLayout(right, 2)
        lay.addLayout(top, 1)
        self.warn = hint("")
        lay.addWidget(self.warn)
        self.box = buttons(self)
        lay.addWidget(self.box)
        self.timer = QTimer(self)
        self.timer.setSingleShot(True)
        self.timer.setInterval(150)
        self.timer.timeout.connect(self.refresh)
        self.table.itemChanged.connect(lambda _i: self.timer.start())
        for w in (self.title, self.x, self.y):
            w.textChanged.connect(lambda _t: self.timer.start())
        for w in (self.kind, self.legend):
            w.currentIndexChanged.connect(lambda _i: self.timer.start())
        for w in (self.labels, self.grid):
            w.toggled.connect(lambda _o: self.timer.start())
        self.refresh()

    def cells(self) -> list[list[str]]:
        t = self.table
        rows = [[t.item(i, j).text().strip() if t.item(i, j) else "" for j in range(t.columnCount())] for i in range(t.rowCount())]
        while rows and not any(rows[-1]):
            rows.pop()
        n = max((j + 1 for r in rows for j, v in enumerate(r) if v), default=0)
        return [r[:n] for r in rows]

    def fill(self, rows: list[list[str]], at: tuple[int, int] = (0, 0)) -> None:
        t = self.table
        t.setRowCount(max(t.rowCount(), at[0] + len(rows)))
        t.setColumnCount(max(t.columnCount(), at[1] + max((len(r) for r in rows), default=0)))
        for i, r in enumerate(rows):
            for j, v in enumerate(r):
                t.setItem(at[0] + i, at[1] + j, QTableWidgetItem(v))

    def swap(self) -> None:
        rows = self.cells()
        self.table.clearContents()
        self.fill([list(c) for c in zip(*rows)])

    def spec(self) -> charts.ChartSpec:
        rows = self.cells()
        head, body = (rows[0], [r for r in rows[1:] if any(r)]) if rows else ([], [])
        return charts.ChartSpec(self.kind.currentData(), [r[0] or str(i + 1) for i, r in enumerate(body)],
                                [(head[j] or tr("Chuỗi {n}", n=j), [number(r[j]) for r in body]) for j in range(1, len(head)) if head[j] or any(r[j] for r in body)],
                                self.title.text(), self.legend.currentData(), self.labels.isChecked(), self.grid.isChecked(), self.x.text(), self.y.text())

    def refresh(self) -> None:
        s = self.spec()
        bad = [r[j] for r in self.cells()[1:] for j in range(1, len(r)) if r[j] and number(r[j]) is None]
        ok = bool(s.cats and s.series)
        self.warn.setText(tr("Cần ít nhất một hàng và một cột số.") if not ok else (tr("Không phải số, sẽ để trống: {v}", v=", ".join(bad[:5])) if bad else ""))
        for b in self.box.buttons():
            if self.box.buttonRole(b) == self.box.ButtonRole.AcceptRole:
                b.setEnabled(ok)
        self.picture.update()

    def eventFilter(self, o: Any, e: Any) -> bool:  # noqa: N802 - Qt API
        if o is self.table and e.type() == QEvent.Type.KeyPress:
            if e.matches(QKeySequence.StandardKey.Paste):
                text = QApplication.clipboard().text().rstrip("\r\n")
                self.fill([r.split("\t") for r in text.splitlines()], (max(0, self.table.currentRow()), max(0, self.table.currentColumn())))
                return True
            if e.key() in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace):
                for it in self.table.selectedItems():
                    it.setText("")
                return True
        return super().eventFilter(o, e)
