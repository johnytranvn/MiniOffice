"""Format cells: number, alignment, font, border, fill and protection. Only what the user changed is applied."""
from __future__ import annotations

from copy import copy
from typing import Any, Callable

from openpyxl.styles.colors import Color
from PySide6.QtWidgets import (QCheckBox, QDialog, QDoubleSpinBox, QFontComboBox, QFormLayout, QGridLayout, QLabel, QLineEdit, QListWidget,
                               QPushButton, QSpinBox, QTabWidget, QVBoxLayout, QWidget)

from minioffice.i18n import tr
from minioffice.modules.sheet import styles
from minioffice.modules.sheet.dialogs.common import ColorButton, buttons, combo, hint
from minioffice.modules.sheet.model import format_value, with_alignment, with_fill, with_font

CODES = {
    "general": ["General"], "number": ["#,##0.00", "#,##0", "0", "0.00", "#,##0.00;[Red]-#,##0.00"],
    "currency": ['#,##0 "₫"', '#,##0.00 "₫"', "$#,##0.00", "[$€-2] #,##0.00", "[$¥-411]#,##0"],
    "accounting": [styles.NUMBER_FORMATS["accounting"][1]], "percent": ["0%", "0.00%", "0.0%"],
    "date": ["dd/mm/yyyy", "d/m/yy", "yyyy-mm-dd", "dd mmmm yyyy", "mm/yyyy", "dd/mm/yyyy hh:mm"],
    "time": ["hh:mm:ss", "hh:mm", "h:mm AM/PM", "[h]:mm:ss"], "fraction": ["# ?/?", "# ??/??"], "scientific": ["0.00E+00", "0E+00"], "text": ["@"],
}
H = {"general": tr("Chung"), "left": tr("Trái"), "center": tr("Giữa"), "right": tr("Phải"), "fill": tr("Lặp đầy"), "justify": tr("Đều hai bên"),
     "centerContinuous": tr("Giữa vùng chọn")}
V = {"top": tr("Trên"), "center": tr("Giữa"), "bottom": tr("Dưới"), "justify": tr("Đều")}
U = {"": tr("Không"), "single": tr("Đơn"), "double": tr("Đôi")}
EDGES = {"outside": tr("Viền ngoài"), "inside": tr("Viền trong"), "all": tr("Tất cả"), "top": tr("Trên"), "bottom": tr("Dưới"), "left": tr("Trái"),
         "right": tr("Phải"), "none": tr("Bỏ viền")}


class FormatCellsDialog(QDialog):
    NUMBER, ALIGN, FONT, BORDER, FILL, PROTECTION = range(6)

    def __init__(self, style: styles.CellStyle, value: Any, page: int = 0, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Định dạng ô"))
        self.resize(500, 440)
        self.style0, self.value = style, value
        self._borders: list[tuple[str, str, str]] = []
        lay = QVBoxLayout(self)
        self.tabs = QTabWidget()
        lay.addWidget(self.tabs, 1)
        for title, build in ((tr("Số"), self._number), (tr("Căn lề"), self._align), (tr("Phông chữ"), self._font),
                             (tr("Đường viền"), self._border), (tr("Nền"), self._fill), (tr("Bảo vệ"), self._protection)):
            w = QWidget()
            build(w)
            self.tabs.addTab(w, title)
        self.tabs.setCurrentIndex(page)
        lay.addWidget(buttons(self))
        self._before = self._state()

    def _number(self, w: QWidget) -> None:
        g = QGridLayout(w)
        self.kinds = QListWidget()
        self.kinds.addItems([styles.NUMBER_FORMATS[k][0] for k in CODES])
        self.codes = QListWidget()
        self.code = QLineEdit(self.style0.numfmt)
        self.sample = QLabel()
        g.addWidget(QLabel(tr("Loại:")), 0, 0)
        g.addWidget(QLabel(tr("Kiểu:")), 0, 1)
        g.addWidget(self.kinds, 1, 0)
        g.addWidget(self.codes, 1, 1)
        g.addWidget(QLabel(tr("Mã định dạng:")), 2, 0)
        g.addWidget(self.code, 2, 1)
        g.addWidget(QLabel(tr("Xem trước:")), 3, 0)
        g.addWidget(self.sample, 3, 1)
        keys = list(CODES)

        def kind(i: int) -> None:
            self.codes.clear()
            self.codes.addItems(CODES[keys[i]])

        self.kinds.currentRowChanged.connect(kind)
        self.kinds.setCurrentRow(keys.index(styles.format_key(self.style0.numfmt)))
        self.codes.itemClicked.connect(lambda i: self.code.setText(i.text()))
        self.kinds.itemClicked.connect(lambda _i: self.code.setText(self.codes.item(0).text()))
        self.code.textChanged.connect(lambda _t: self._sample())
        self._sample()

    def _sample(self) -> None:
        v = self.value if self.value not in (None, "") else 1234.567
        try:
            self.sample.setText(format_value(v, self.code.text() or "General"))
        except Exception:  # noqa: BLE001 - half-typed codes
            self.sample.setText(tr("(mã chưa hợp lệ)"))

    def _align(self, w: QWidget) -> None:
        f, s = QFormLayout(w), self.style0
        self.h, self.v = combo(H, s.h), combo(V, s.v)
        self.indent, self.rot = QSpinBox(), QSpinBox()
        self.indent.setRange(0, 15)
        self.indent.setValue(s.indent)
        self.rot.setRange(-90, 90)
        self.rot.setSuffix("°")
        self.stacked = QCheckBox(tr("Xếp chữ dọc"))
        self.stacked.setChecked(s.rotation == 255)
        self.rot.setValue(0 if s.rotation == 255 else (90 - s.rotation if s.rotation > 90 else s.rotation))
        self.wrap = QCheckBox(tr("Xuống dòng tự động"))
        self.wrap.setChecked(s.wrap)
        for label, x in ((tr("Ngang:"), self.h), (tr("Dọc:"), self.v), (tr("Thụt lề:"), self.indent), (tr("Góc xoay:"), self.rot)):
            f.addRow(label, x)
        f.addRow(self.stacked)
        f.addRow(self.wrap)

    def _font(self, w: QWidget) -> None:
        f, s = QFormLayout(w), self.style0
        self.family = QFontComboBox()
        self.family.setEditText(s.family)
        self.size = QDoubleSpinBox()
        self.size.setRange(1, 409)
        self.size.setDecimals(1)
        self.size.setValue(s.size)
        self.b, self.i, self.strike = QCheckBox(tr("In đậm")), QCheckBox(tr("In nghiêng")), QCheckBox(tr("Gạch ngang"))
        for box, on in ((self.b, s.bold), (self.i, s.italic), (self.strike, s.strike)):
            box.setChecked(on)
        self.u = combo(U, s.underline)
        self.color = ColorButton(s.color.name()[1:].upper() if s.color else None)
        auto = QPushButton(tr("Tự động"))
        auto.clicked.connect(lambda: self.color.set(None))
        f.addRow(tr("Phông chữ:"), self.family)
        f.addRow(tr("Cỡ chữ:"), self.size)
        for box in (self.b, self.i, self.strike):
            f.addRow(box)
        f.addRow(tr("Gạch chân:"), self.u)
        f.addRow(tr("Màu chữ:"), self.color)
        f.addRow("", auto)

    def _border(self, w: QWidget) -> None:
        lay = QVBoxLayout(w)
        f = QFormLayout()
        self.line = combo(styles.BORDER_STYLES, "thin")
        self.line_color = ColorButton("000000")
        f.addRow(tr("Kiểu nét:"), self.line)
        f.addRow(tr("Màu:"), self.line_color)
        lay.addLayout(f)
        g = QGridLayout()
        for i, (key, text) in enumerate(EDGES.items()):
            b = QPushButton(text)
            b.clicked.connect(lambda _c=False, key=key: self._add_border(key))
            g.addWidget(b, i // 4, i % 4)
        lay.addLayout(g)
        self.border_list = hint(tr("Chọn kiểu nét và màu, rồi bấm các cạnh cần kẻ."))
        lay.addWidget(self.border_list)
        lay.addStretch(1)

    def _add_border(self, key: str) -> None:
        if key == "none":
            self._borders.clear()
        self._borders.append((key, self.line.currentData(), self.line_color.rgb or "000000"))
        self.border_list.setText(tr("Sẽ áp dụng: {v}", v=", ".join(f"{EDGES[k]} ({styles.BORDER_STYLES[s].lower()})" if k != "none" else EDGES[k]
                                                                    for k, s, _c in self._borders)))

    def _fill(self, w: QWidget) -> None:
        f = QFormLayout(w)
        self.fill = ColorButton(self.style0.fill.name()[1:].upper() if self.style0.fill else None, tr("Không tô"))
        clear = QPushButton(tr("Không tô"))
        clear.clicked.connect(lambda: self.fill.set(None))
        f.addRow(tr("Màu nền:"), self.fill)
        f.addRow("", clear)
        g = QGridLayout()
        for i, rgb in enumerate(styles.STANDARD_COLORS):
            b = QPushButton()
            b.setFixedSize(28, 22)
            b.setStyleSheet(f"background:{rgb}; border:1px solid #888; border-radius:3px;")
            b.setToolTip(rgb)
            b.clicked.connect(lambda _c=False, rgb=rgb: self.fill.set(rgb[1:]))
            g.addWidget(b, 0, i)
        f.addRow(g)

    def _protection(self, w: QWidget) -> None:
        lay = QVBoxLayout(w)
        self.locked, self.hidden = QCheckBox(tr("Khóa ô")), QCheckBox(tr("Ẩn công thức"))
        self.locked.setChecked(self.style0.locked)
        self.hidden.setChecked(self.style0.hidden)
        lay.addWidget(self.locked)
        lay.addWidget(self.hidden)
        lay.addWidget(hint(tr("Chỉ có tác dụng khi trang tính được bảo vệ (tab Bảo vệ).")))
        lay.addStretch(1)

    # --------------------------------------------------------- results
    def _rotation(self) -> int:
        v = self.rot.value()
        return 255 if self.stacked.isChecked() else (90 - v if v < 0 else v)

    def _state(self) -> dict[str, Any]:
        return {"numfmt": self.code.text() or "General", "h": self.h.currentData(), "v": self.v.currentData(), "indent": self.indent.value(),
                "rot": self._rotation(), "wrap": self.wrap.isChecked(), "family": self.family.currentText(), "size": self.size.value(),
                "b": self.b.isChecked(), "i": self.i.isChecked(), "strike": self.strike.isChecked(), "u": self.u.currentData(),
                "color": self.color.rgb, "fill": self.fill.rgb, "locked": self.locked.isChecked(), "hidden": self.hidden.isChecked()}

    def borders(self) -> list[tuple[str, str, str]]:
        return list(self._borders)

    def changes(self) -> Callable[[Any], None] | None:
        now = self._state()
        d = {k: v for k, v in now.items() if v != self._before[k]}
        if not d:
            return None
        font = {o: d[k] for k, o in (("family", "name"), ("size", "sz"), ("b", "b"), ("i", "i"), ("strike", "strike")) if k in d}
        if "u" in d:
            font["u"] = d["u"] or None
        if "color" in d:
            font["color"] = Color(rgb="FF" + d["color"]) if d["color"] else None
        if "family" in d:
            font["scheme"] = None
        align = {o: d[k] for k, o in (("h", "horizontal"), ("v", "vertical"), ("indent", "indent"), ("rot", "textRotation")) if k in d}
        if "wrap" in d:
            align["wrap_text"] = d["wrap"] or None

        def fn(c: Any) -> None:
            if "numfmt" in d:
                c.number_format = d["numfmt"]
            if font:
                with_font(c, **font)
            if align:
                with_alignment(c, **align)
            if "fill" in d:
                with_fill(c, d["fill"])
            if "locked" in d or "hidden" in d:
                p = copy(c.protection)
                p.locked, p.hidden = d.get("locked", p.locked), d.get("hidden", p.hidden)
                c.protection = p

        return fn

