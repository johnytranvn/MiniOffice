"""Saved views and spreadsheet settings."""
from __future__ import annotations

from typing import Any

from PySide6.QtWidgets import QCheckBox, QDialog, QFormLayout, QInputDialog, QLineEdit, QListWidget, QPushButton, QSpinBox, QVBoxLayout

from minioffice.i18n import tr
from minioffice.modules.sheet.dialogs.common import buttons, combo, hint


class CustomViewsDialog(QDialog):
    def __init__(self, ctl: Any, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Chế độ xem đã lưu"))
        self.resize(360, 280)
        self.ctl = ctl
        lay = QVBoxLayout(self)
        self.list = QListWidget()
        self.list.addItems(list(ctl.saved))
        self.list.itemDoubleClicked.connect(lambda _i: self._apply())
        lay.addWidget(self.list)
        lay.addWidget(hint(tr("Lưu trang tính, vùng chọn, vị trí cuộn, thu phóng và cố định khung. Danh sách chỉ giữ trong phiên làm việc này.")))
        b = buttons(self, close_only=True)
        for text, fn in ((tr("Lưu chế độ hiện tại..."), self._add), (tr("Áp dụng"), self._apply), (tr("Xóa"), self._delete)):
            w = QPushButton(text)
            w.clicked.connect(fn)
            b.addButton(w, b.ButtonRole.ActionRole)
        lay.addWidget(b)

    def _add(self) -> None:
        name, ok = QInputDialog.getText(self, tr("Chế độ xem đã lưu"), tr("Tên:"))
        if ok and name.strip():
            if name.strip() not in self.ctl.saved:
                self.list.addItem(name.strip())
            self.ctl.save_view(name.strip())

    def _apply(self) -> None:
        if self.list.currentItem():
            self.ctl.restore_view(self.list.currentItem().text())
            self.accept()

    def _delete(self) -> None:
        i = self.list.currentItem()
        if i:
            self.ctl.saved.pop(i.text(), None)
            self.list.takeItem(self.list.row(i))


class SheetSettingsDialog(QDialog):
    def __init__(self, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Cài đặt bảng tính"))
        self.tab = tab
        f = QFormLayout(self)
        v = tab.ws.sheet_view
        self.calc = combo({False: tr("Tự động"), True: tr("Thủ công (F9)")}, bool(tab.doc.manual_calc))
        self.zoom = QSpinBox()
        self.zoom.setRange(25, 400)
        self.zoom.setSuffix(" %")
        self.zoom.setValue(round(tab.zoom * 100))
        self.grid, self.heads = QCheckBox(tr("Hiện đường lưới")), QCheckBox(tr("Hiện tiêu đề hàng/cột"))
        self.grid.setChecked(v.showGridLines is not False)
        self.heads.setChecked(v.showRowColHeaders is not False)
        self.author = QLineEdit(tab.author())
        f.addRow(tr("Tính công thức:"), self.calc)
        f.addRow(tr("Thu phóng:"), self.zoom)
        f.addRow(self.grid)
        f.addRow(self.heads)
        f.addRow(tr("Tác giả bình luận:"), self.author)
        f.addRow(hint(tr("Đường lưới, tiêu đề và thu phóng áp dụng cho trang tính đang mở.")))
        f.addRow(buttons(self))

    def apply(self) -> None:
        t = self.tab
        if bool(t.doc.manual_calc) != bool(self.calc.currentData()):
            t.ctl.fml._mode(bool(self.calc.currentData()))
        t.ctl.view.set_zoom(self.zoom.value() / 100)
        v = t.ws.sheet_view
        if (v.showGridLines is not False) != self.grid.isChecked():
            t.ctl.view.gridlines(self.grid.isChecked())
        if (v.showRowColHeaders is not False) != self.heads.isChecked():
            t.ctl.view.headings(self.heads.isChecked())
        t.set_author(self.author.text().strip())
