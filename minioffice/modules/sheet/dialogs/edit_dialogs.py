"""Paste special, go to, simple choices and conditional formatting rules."""
from __future__ import annotations

from typing import Any

from PySide6.QtWidgets import (QButtonGroup, QCheckBox, QDialog, QFormLayout, QGroupBox, QHBoxLayout, QLineEdit, QListWidget, QPushButton,
                               QRadioButton, QVBoxLayout, QWidget)

from minioffice.i18n import tr
from minioffice.modules.sheet import condfmt
from minioffice.modules.sheet.dialogs.common import ColorButton, buttons, combo, hint, table

MODES = {"all": tr("Tất cả"), "values": tr("Giá trị"), "values_fmt": tr("Giá trị và định dạng số"), "formulas": tr("Công thức"),
         "formats": tr("Định dạng"), "noborder": tr("Tất cả trừ đường viền"), "widths": tr("Độ rộng cột"), "link": tr("Liên kết tới ô nguồn")}
OPERATIONS = {"": tr("Không"), "add": tr("Cộng"), "sub": tr("Trừ"), "mul": tr("Nhân"), "div": tr("Chia")}


def _radios(options: dict[str, str], current: str) -> tuple[QButtonGroup, list[QRadioButton]]:
    group, out = QButtonGroup(), []
    for key, text in options.items():
        b = QRadioButton(text)
        b.setProperty("key", key)
        b.setChecked(key == current)
        group.addButton(b)
        out.append(b)
    return group, out


class ChoiceDialog(QDialog):
    """Pick one of a few options."""

    def __init__(self, title: str, options: dict[str, str], parent: QWidget | None = None, default: str = "") -> None:
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setMinimumWidth(300)
        lay = QVBoxLayout(self)
        self.group, radios = _radios(options, default or next(iter(options)))
        for b in radios:
            lay.addWidget(b)
        lay.addWidget(buttons(self))

    def value(self) -> str:
        return self.group.checkedButton().property("key")


class PasteSpecialDialog(QDialog):
    def __init__(self, has_cells: bool, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Dán đặc biệt"))
        lay = QVBoxLayout(self)
        row = QHBoxLayout()
        self.mode, modes = _radios(MODES, "all" if has_cells else "values")
        self.op, ops = _radios(OPERATIONS, "")
        for title, radios in ((tr("Dán"), modes), (tr("Phép tính với ô đích"), ops)):
            box = QGroupBox(title)
            v = QVBoxLayout(box)
            for b in radios:
                v.addWidget(b)
            v.addStretch(1)
            row.addWidget(box)
        lay.addLayout(row)
        self.skip, self.transpose = QCheckBox(tr("Bỏ qua ô trống")), QCheckBox(tr("Chuyển vị (đổi hàng thành cột)"))
        lay.addWidget(self.skip)
        lay.addWidget(self.transpose)
        if not has_cells:
            for b in modes:
                b.setEnabled(b.property("key") == "values")
            for b in ops:
                b.setEnabled(b.property("key") == "")
            self.skip.setEnabled(False)
            lay.addWidget(hint(tr("Dữ liệu trong bộ nhớ tạm đến từ ứng dụng khác nên chỉ dán được giá trị.")))
        lay.addWidget(buttons(self))

    def values(self) -> dict[str, Any]:
        return {"mode": self.mode.checkedButton().property("key"), "op": self.op.checkedButton().property("key"),
                "transpose": self.transpose.isChecked(), "skip_blanks": self.skip.isChecked()}


class GotoDialog(QDialog):
    def __init__(self, names: dict[str, str], current: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Đi tới"))
        self.special = False
        lay = QVBoxLayout(self)
        self.list = QListWidget()
        self.list.addItems(sorted(names, key=str.lower))
        self.list.currentTextChanged.connect(lambda t: self.edit.setText(t))
        self.list.itemDoubleClicked.connect(lambda _i: self.accept())
        if names:
            lay.addWidget(self.list)
        else:
            self.list.hide()
        self.edit = QLineEdit(current)
        self.edit.setPlaceholderText(tr("Ô, vùng hoặc tên, ví dụ B12, A1:D9, Sheet2!C3"))
        self.edit.selectAll()
        form = QFormLayout()
        form.addRow(tr("Đi tới:"), self.edit)
        lay.addLayout(form)
        b = buttons(self)
        more = QPushButton(tr("Đặc biệt..."))
        more.clicked.connect(self._special)
        b.addButton(more, b.ButtonRole.ActionRole)
        lay.addWidget(b)
        self.edit.setFocus()

    def _special(self) -> None:
        self.special = True
        self.accept()

    def target(self) -> str:
        return self.edit.text().strip()


class RuleDialog(QDialog):
    """A conditional formatting rule: kind, its values and a preset look."""

    KINDS = {**condfmt.OPS, "contains": tr("Chứa chữ"), "duplicate": tr("Giá trị trùng lặp"), "unique": tr("Giá trị duy nhất"),
             "top": tr("Các giá trị lớn nhất"), "bottom": tr("Các giá trị nhỏ nhất"), "above": tr("Trên trung bình"),
             "below": tr("Dưới trung bình"), "formula": tr("Theo công thức"), "scale": tr("Thang màu"), "bar": tr("Thanh dữ liệu")}

    def __init__(self, kind: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Định dạng có điều kiện"))
        self.setMinimumWidth(380)
        self.form = QFormLayout(self)
        self._kind = combo(self.KINDS, kind)
        self.a, self.b = QLineEdit(), QLineEdit()
        self._look = combo({k: v[0] for k, v in condfmt.LOOKS.items()}, "red")
        self.colors = [ColorButton(c) for c in ("F8696B", "FFEB84", "63BE7B")]
        self.bar_color = ColorButton("638EC6")
        self.form.addRow(tr("Điều kiện:"), self._kind)
        self.form.addRow(tr("Giá trị:"), self.a)
        self.form.addRow(tr("Đến:"), self.b)
        self.form.addRow(tr("Định dạng:"), self._look)
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        for c in self.colors:
            h.addWidget(c)
        self.color_row = w
        self.form.addRow(tr("Màu thấp / giữa / cao:"), w)
        self.form.addRow(tr("Màu thanh:"), self.bar_color)
        self.form.addRow(buttons(self))
        self._kind.currentIndexChanged.connect(self._sync)
        self._sync()

    def _sync(self) -> None:
        k = self.kind()
        needs_a = k in condfmt.OPS or k in ("contains", "top", "bottom", "formula")
        self.form.setRowVisible(self.a, needs_a)
        self.form.setRowVisible(self.b, k == "between")
        self.form.setRowVisible(self._look, k not in ("scale", "bar"))
        self.form.setRowVisible(self.color_row, k == "scale")
        self.form.setRowVisible(self.bar_color, k == "bar")
        self.a.setPlaceholderText({"formula": "=$B2>100", "top": "10", "bottom": "10"}.get(k, tr("Số, chữ hoặc =ô")))
        self.adjustSize()

    def accept(self) -> None:
        k = self.kind()
        if self.form.isRowVisible(self.a) and not self.a.text().strip():
            if k not in ("top", "bottom"):
                self.a.setFocus()
                return
        if k in ("top", "bottom") and not (self.a.text().strip() or "10").isdigit():
            self.a.setFocus()
            return
        if k == "between" and not self.b.text().strip():
            self.b.setFocus()
            return
        super().accept()

    def kind(self) -> str:
        return self._kind.currentData()

    def args(self) -> list[str]:
        k = self.kind()
        if k == "scale":
            return [c.rgb or "FFFFFF" for c in self.colors]
        if k == "bar":
            return [self.bar_color.rgb or "638EC6"]
        if k == "between":
            return [self.a.text().strip(), self.b.text().strip()]
        return [self.a.text().strip() or "10"] if self.form.isRowVisible(self.a) else []

    def look(self) -> str:
        return self._look.currentData()


class RulesDialog(QDialog):
    """Rules of the sheet, newest first; the user marks the ones to delete."""

    def __init__(self, rows: list[tuple[str, str, Any]], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Quản lý quy tắc"))
        self.resize(520, 320)
        self.rows, self.removed = list(rows), []
        lay = QVBoxLayout(self)
        self.table = table([tr("Vùng áp dụng"), tr("Quy tắc")], [(a, b) for a, b, _x in rows])
        lay.addWidget(self.table)
        if not rows:
            lay.addWidget(hint(tr("Trang tính này chưa có quy tắc nào.")))
        b = buttons(self)
        rm = QPushButton(tr("Xóa quy tắc đã chọn"))
        rm.setEnabled(bool(rows))
        rm.clicked.connect(self._remove)
        b.addButton(rm, b.ButtonRole.ActionRole)
        lay.addWidget(b)

    def _remove(self) -> None:
        for i in sorted({x.row() for x in self.table.selectedIndexes()}, reverse=True):
            self.removed.append(self.rows.pop(i)[2])
            self.table.removeRow(i)


