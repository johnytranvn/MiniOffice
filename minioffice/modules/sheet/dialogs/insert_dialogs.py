"""Dialogs of the Insert tab: table, summary, icon, chart and link."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import QSize, Qt
from PySide6.QtWidgets import (QCheckBox, QDialog, QFileDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit, QListWidget, QListWidgetItem,
                               QPushButton, QTableWidget, QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget)

from minioffice.i18n import tr
from minioffice.modules.sheet import objects as ob
from minioffice.modules.sheet.controllers.insert_controller import AGGREGATES
from minioffice.modules.sheet.dialogs.common import ColorButton, buttons, combo, hint
from minioffice.modules.sheet.dialogs.data_dialogs import _checked, _checklist
from minioffice.modules.sheet.resources.icons import PICTURE_ICONS, icon


class TableDialog(QDialog):
    def __init__(self, ref: str, header: bool, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Tạo bảng"))
        f = QFormLayout(self)
        self.ref = QLineEdit(ref)
        self._header = QCheckBox(tr("Dòng đầu là tiêu đề"))
        self._header.setChecked(header)
        names = ["TableStyleLight9", "TableStyleLight10", "TableStyleLight14", "TableStyleMedium2", "TableStyleMedium3", "TableStyleMedium4",
                 "TableStyleMedium5", "TableStyleMedium7", "TableStyleMedium9", "TableStyleDark2"]
        self._style = combo({n: n.replace("TableStyle", "") for n in names}, "TableStyleMedium2")
        f.addRow(tr("Vùng dữ liệu:"), self.ref)
        f.addRow(self._header)
        f.addRow(tr("Kiểu bảng:"), self._style)
        f.addRow(buttons(self))

    def range_text(self) -> str:
        return self.ref.text().strip()

    def header(self) -> bool:
        return self._header.isChecked()

    def style_name(self) -> str:
        return self._style.currentData()


class PivotDialog(QDialog):
    def __init__(self, heads: list[str], numeric: list[bool], ref: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Bảng tổng hợp"))
        self.resize(380, 420)
        f = QFormLayout(self)
        idx = range(len(heads))
        first = next((i for i in idx if not numeric[i]), 0)
        self.rows = _checklist(list(enumerate(heads)), {first})
        self.col = combo([(-1, tr("(không chia cột)")), *enumerate(heads)], -1)
        self.value = combo(list(enumerate(heads)), next((i for i in reversed(idx) if numeric[i]), len(heads) - 1))
        self.how = combo(AGGREGATES, "sum" if any(numeric) else "count")
        f.addRow(QLabel(tr("Dữ liệu: {v}", v=ref)))
        f.addRow(tr("Nhóm theo hàng:"), self.rows)
        f.addRow(tr("Chia theo cột:"), self.col)
        f.addRow(tr("Giá trị:"), self.value)
        f.addRow(tr("Phép tính:"), self.how)
        f.addRow(hint(tr("Kết quả là bảng tĩnh trên trang tính mới, không tự cập nhật khi dữ liệu nguồn đổi.")))
        f.addRow(buttons(self, tr("Tạo")))

    def accept(self) -> None:
        if _checked(self.rows):
            super().accept()

    def values(self) -> tuple[list[int], int | None, int, str]:
        c = self.col.currentData()
        rows = _checked(self.rows)
        return rows, None if c < 0 or c in rows else c, self.value.currentData(), self.how.currentData()


class IconDialog(QDialog):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Chèn biểu tượng"))
        self.resize(420, 360)
        lay = QVBoxLayout(self)
        self.list = QListWidget()
        self.list.setViewMode(QListWidget.ViewMode.IconMode)
        self.list.setIconSize(QSize(36, 36))
        self.list.setGridSize(QSize(56, 56))
        self.list.setResizeMode(QListWidget.ResizeMode.Adjust)
        self.list.setMovement(QListWidget.Movement.Static)
        for name in PICTURE_ICONS:
            i = QListWidgetItem(icon(name), "")
            i.setData(Qt.ItemDataRole.UserRole, name)
            self.list.addItem(i)
        self.list.itemDoubleClicked.connect(lambda _i: self.accept())
        self.list.setCurrentRow(0)
        lay.addWidget(self.list, 1)
        self._color = ColorButton("1F9D61")
        row = QHBoxLayout()
        row.addWidget(QLabel(tr("Màu:")))
        row.addWidget(self._color)
        row.addStretch(1)
        lay.addLayout(row)
        lay.addWidget(buttons(self, tr("Chèn")))

    def name(self) -> str:
        i = self.list.currentItem()
        return i.data(Qt.ItemDataRole.UserRole) if i is not None else ""

    def color(self) -> str:
        return "#" + (self._color.rgb or "1F9D61")


class LinkDialog(QDialog):
    def __init__(self, text: str, link: Any | None, sheets: list[str], external: bool, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Liên kết ngoài") if external else tr("Liên kết"))
        self.setMinimumWidth(440)
        self.removed = False
        lay = QVBoxLayout(self)
        f = QFormLayout()
        self.text = QLineEdit(text)
        f.addRow(tr("Chữ hiển thị:"), self.text)
        lay.addLayout(f)
        self.tabs = QTabWidget()
        web, place = QWidget(), QWidget()
        self.tabs.addTab(web, tr("Web, email, tệp"))
        self.tabs.addTab(place, tr("Trong bảng tính"))
        g = QFormLayout(web)
        self.target = QLineEdit((link.target or "") if link is not None else "")
        self.target.setPlaceholderText(tr("https://..., ten@congty.vn hoặc đường dẫn tệp"))
        browse = QPushButton(tr("Chọn tệp..."))
        browse.clicked.connect(self._browse)
        g.addRow(tr("Địa chỉ:"), self.target)
        g.addRow("", browse)
        g = QFormLayout(place)
        loc = (link.location or "") if link is not None else ""
        sheet, _s, cell = loc.rpartition("!")
        self.sheet = combo({s: s for s in sheets}, sheet.strip("'") or None)
        self.cell = QLineEdit(cell or "A1")
        g.addRow(tr("Trang tính:"), self.sheet)
        g.addRow(tr("Ô hoặc vùng:"), self.cell)
        lay.addWidget(self.tabs)
        if loc and not (link is not None and link.target):
            self.tabs.setCurrentIndex(1)
        f = QFormLayout()
        self.tip = QLineEdit((link.tooltip or "") if link is not None else "")
        f.addRow(tr("Chú thích khi rê chuột:"), self.tip)
        lay.addLayout(f)
        b = buttons(self)
        if link is not None:
            rm = QPushButton(tr("Bỏ liên kết"))
            rm.clicked.connect(self._remove)
            b.addButton(rm, b.ButtonRole.DestructiveRole)
        lay.addWidget(b)

    def _browse(self) -> None:
        path, _f = QFileDialog.getOpenFileName(self, tr("Chọn tệp"))
        if path:
            self.target.setText(path)

    def _remove(self) -> None:
        self.removed = True
        super().accept()

    def accept(self) -> None:
        if (self.target if self.tabs.currentIndex() == 0 else self.cell).text().strip():
            super().accept()

    def values(self) -> tuple[str, str, str, str]:
        web = self.tabs.currentIndex() == 0
        return (self.text.text(), self.target.text().strip() if web else "",
                "" if web else f"{ob.quote(self.sheet.currentData())}!{self.cell.text().strip().upper()}", self.tip.text().strip())


class ChartDialog(QDialog):
    """Type, titles and data series of a chart."""

    def __init__(self, doc: Any, ws: Any, info: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Thiết kế biểu đồ"))
        self.resize(560, 460)
        self.doc, self.ws, self.info = doc, ws, info
        lay = QVBoxLayout(self)
        f = QFormLayout()
        self.kind = combo({k: v[0] for k, v in ob.KINDS.items()}, info.kind)
        self.title, self.x, self.y = QLineEdit(info.title), QLineEdit(info.x_title), QLineEdit(info.y_title)
        self.legend = combo(ob.LEGEND, info.legend)
        self.cats = QLineEdit(info.cats)
        for text, w in ((tr("Loại:"), self.kind), (tr("Tiêu đề:"), self.title), (tr("Chú giải:"), self.legend), (tr("Tên trục ngang:"), self.x),
                        (tr("Tên trục dọc:"), self.y), (tr("Vùng nhãn trục:"), self.cats)):
            f.addRow(text, w)
        lay.addLayout(f)
        lay.addWidget(QLabel(tr("Chuỗi dữ liệu:")))
        self.series = QTableWidget(0, 2)
        self.series.setHorizontalHeaderLabels([tr("Tên (ô hoặc chữ)"), tr("Giá trị (vùng)")])
        self.series.horizontalHeader().setStretchLastSection(True)
        self.series.setColumnWidth(0, 200)
        for s in info.series:
            self._add(*s)
        lay.addWidget(self.series, 1)
        b = buttons(self)
        for text, fn in ((tr("Thêm chuỗi"), lambda: self._add("", f"{ob.quote(ws.title)}!B2:B10")), (tr("Xóa chuỗi"), self._remove)):
            w = QPushButton(text)
            w.clicked.connect(fn)
            b.addButton(w, b.ButtonRole.ActionRole)
        lay.addWidget(b)

    def _add(self, name: str, ref: str) -> None:
        r = self.series.rowCount()
        self.series.insertRow(r)
        self.series.setItem(r, 0, QTableWidgetItem(name))
        self.series.setItem(r, 1, QTableWidgetItem(ref))

    def _remove(self) -> None:
        if self.series.rowCount() > 1 and self.series.currentRow() >= 0:
            self.series.removeRow(self.series.currentRow())

    def _refs(self) -> list[tuple[str, str]]:
        t = self.series
        return [(t.item(r, 0).text().strip(), t.item(r, 1).text().strip()) for r in range(t.rowCount()) if t.item(r, 1).text().strip()]

    def accept(self) -> None:
        for r, (_n, ref) in enumerate(self._refs()):
            if not ob.read_ref(self.doc, self.ws, ref):
                self.series.setCurrentCell(r, 1)
                return
        super().accept()

    def changes(self) -> dict[str, Any]:
        new = {"kind": self.kind.currentData(), "title": self.title.text().strip(), "legend": self.legend.currentData(), "x_title": self.x.text().strip(),
               "y_title": self.y.text().strip(), "cats": self.cats.text().strip(), "series": self._refs()}
        return {k: v for k, v in new.items() if v != getattr(self.info, k)}
