"""Page setup, print titles, header and footer."""
from __future__ import annotations

import re
from typing import Any

from openpyxl.utils.cell import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties
from PySide6.QtWidgets import (QCheckBox, QDialog, QDoubleSpinBox, QFormLayout, QGridLayout, QGroupBox, QLabel, QLineEdit, QPushButton,
                               QRadioButton, QSpinBox, QTabWidget, QVBoxLayout, QWidget)

from minioffice.i18n import tr
from minioffice.modules.sheet.dialogs.common import buttons, combo, hint
from minioffice.modules.sheet.printing import PAPERS

SIDES = {"left": tr("Trái"), "center": tr("Giữa"), "right": tr("Phải")}


class PrintTitlesDialog(QDialog):
    def __init__(self, rows: str | None, cols: str | None, bounds: tuple[int, int, int, int], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Tiêu đề in"))
        f = QFormLayout(self)
        self.rows, self.cols = QLineEdit((rows or "").replace("$", "")), QLineEdit((cols or "").replace("$", ""))
        self.rows.setPlaceholderText("1:2")
        self.cols.setPlaceholderText("A:B")
        f.addRow(tr("Hàng lặp lại ở đầu trang:"), self.rows)
        f.addRow(tr("Cột lặp lại bên trái:"), self.cols)
        r1, c1, r2, c2 = bounds
        use_r, use_c = QPushButton(tr("Dùng hàng đang chọn")), QPushButton(tr("Dùng cột đang chọn"))
        use_r.clicked.connect(lambda: self.rows.setText(f"{r1}:{min(r2, r1 + 20)}"))
        use_c.clicked.connect(lambda: self.cols.setText(f"{get_column_letter(c1)}:{get_column_letter(min(c2, c1 + 10))}"))
        f.addRow(use_r, use_c)
        f.addRow(hint(tr("Để trống nếu không cần lặp lại.")))
        f.addRow(buttons(self))

    def accept(self) -> None:
        rows, cols = self.values()
        if rows and not re.match(r"^\d+:\d+$", rows):
            self.rows.setFocus()
        elif cols and not re.match(r"^[A-Z]{1,3}:[A-Z]{1,3}$", cols):
            self.cols.setFocus()
        else:
            super().accept()

    def values(self) -> tuple[str, str]:
        def two(t: str) -> str:
            t = t.replace("$", "").replace(" ", "").upper()
            return f"{t}:{t}" if t and ":" not in t else t
        return two(self.rows.text()), two(self.cols.text())


class HeaderFooterDialog(QDialog):
    def __init__(self, ws: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Đầu trang và chân trang"))
        self.setMinimumWidth(460)
        lay = QVBoxLayout(self)
        self.edits: dict[tuple[str, str], QLineEdit] = {}
        for part, title, hf in (("oddHeader", tr("Đầu trang"), ws.oddHeader), ("oddFooter", tr("Chân trang"), ws.oddFooter)):
            box = QGroupBox(title)
            g = QGridLayout(box)
            for i, (side, text) in enumerate(SIDES.items()):
                e = QLineEdit(getattr(hf, side).text or "")
                g.addWidget(QLabel(text), 0, i)
                g.addWidget(e, 1, i)
                self.edits[(part, side)] = e
            lay.addWidget(box)
        lay.addWidget(hint(tr("Mã dùng được: &P số trang, &N tổng số trang, &D ngày, &T giờ, &F tên tệp, &A tên trang tính.")))
        quick = QPushButton(tr("Chân trang: Trang 1 / 5"))
        quick.clicked.connect(lambda: self.edits[("oddFooter", "center")].setText(tr("Trang {n}", n="&P") + " / &N"))
        lay.addWidget(quick)
        lay.addWidget(buttons(self))

    def apply_to(self, ws: Any) -> None:
        for (part, side), e in self.edits.items():
            getattr(getattr(ws, part), side).text = e.text() or None


class PageSetupDialog(QDialog):
    def __init__(self, ws: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Thiết lập trang"))
        self.setMinimumWidth(420)
        ps, m, po = ws.page_setup, ws.page_margins, ws.print_options
        props = ws.sheet_properties.pageSetUpPr
        lay = QVBoxLayout(self)
        tabs = QTabWidget()
        page, margins, sheet = QWidget(), QWidget(), QWidget()
        for w, t in ((page, tr("Trang")), (margins, tr("Lề")), (sheet, tr("Trang tính"))):
            tabs.addTab(w, t)
        f = QFormLayout(page)
        self.orient = combo({"portrait": tr("Dọc"), "landscape": tr("Ngang")}, ps.orientation or "portrait")
        self.paper = combo({k: v[0] for k, v in PAPERS.items()}, int(ps.paperSize or 9))
        self.by_scale, self.by_fit = QRadioButton(tr("Tỷ lệ:")), QRadioButton(tr("Vừa số trang:"))
        self.scale = QSpinBox()
        self.scale.setRange(10, 400)
        self.scale.setSuffix(" %")
        self.scale.setValue(int(ps.scale or 100))
        self.wide, self.tall = QSpinBox(), QSpinBox()
        for s, v in ((self.wide, ps.fitToWidth), (self.tall, ps.fitToHeight)):
            s.setRange(0, 999)
            s.setSpecialValueText(tr("Tự động"))
            s.setValue(1 if v is None else int(v))
        fit = bool(props and props.fitToPage)
        self.by_fit.setChecked(fit)
        self.by_scale.setChecked(not fit)
        f.addRow(tr("Hướng giấy:"), self.orient)
        f.addRow(tr("Khổ giấy:"), self.paper)
        f.addRow(self.by_scale, self.scale)
        f.addRow(self.by_fit, self.wide)
        f.addRow(tr("Số trang cao:"), self.tall)
        f = QFormLayout(margins)
        self.margin: dict[str, QDoubleSpinBox] = {}
        for k, t in (("left", tr("Trái:")), ("right", tr("Phải:")), ("top", tr("Trên:")), ("bottom", tr("Dưới:")), ("header", tr("Đầu trang:")),
                     ("footer", tr("Chân trang:"))):
            s = QDoubleSpinBox()
            s.setRange(0, 15)
            s.setSuffix(" cm")
            s.setSingleStep(0.1)
            s.setValue(float(getattr(m, k) or 0) * 2.54)
            self.margin[k] = s
            f.addRow(t, s)
        self.center_h, self.center_v = QCheckBox(tr("Căn giữa theo chiều ngang")), QCheckBox(tr("Căn giữa theo chiều dọc"))
        self.center_h.setChecked(bool(po.horizontalCentered))
        self.center_v.setChecked(bool(po.verticalCentered))
        f.addRow(self.center_h)
        f.addRow(self.center_v)
        v = QVBoxLayout(sheet)
        self.grid, self.heads = QCheckBox(tr("In đường lưới")), QCheckBox(tr("In tiêu đề hàng/cột"))
        self.grid.setChecked(bool(po.gridLines))
        self.heads.setChecked(bool(po.headings))
        v.addWidget(self.grid)
        v.addWidget(self.heads)
        v.addStretch(1)
        lay.addWidget(tabs)
        lay.addWidget(buttons(self))

    def apply_to(self, ws: Any) -> None:
        ps, po = ws.page_setup, ws.print_options
        ps.orientation, ps.paperSize = self.orient.currentData(), self.paper.currentData()
        fit = self.by_fit.isChecked()
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=fit)
        if fit:
            ps.fitToWidth, ps.fitToHeight, ps.scale = self.wide.value(), self.tall.value(), None
        else:
            ps.scale = self.scale.value()
        for k, s in self.margin.items():
            setattr(ws.page_margins, k, round(s.value() / 2.54, 4))
        po.horizontalCentered, po.verticalCentered = self.center_h.isChecked() or None, self.center_v.isChecked() or None
        po.gridLines, po.headings = self.grid.isChecked() or None, self.heads.isChecked() or None
