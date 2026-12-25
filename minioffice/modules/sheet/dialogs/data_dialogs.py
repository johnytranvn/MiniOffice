"""Dialogs of the Data tab."""
from __future__ import annotations

from typing import Any

from openpyxl.worksheet.datavalidation import DataValidation
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QCheckBox, QDialog, QFormLayout, QHBoxLayout, QInputDialog, QLabel, QLineEdit, QListWidget, QListWidgetItem,
                               QPlainTextEdit, QPushButton, QVBoxLayout, QWidget)

from minioffice.i18n import tr
from minioffice.modules.sheet.controllers.insert_controller import AGGREGATES
from minioffice.modules.sheet.dialogs.common import buttons, combo, hint, table
from minioffice.modules.sheet.validation import TYPES
from minioffice.modules.sheet.workspace.selection import area_text

DELIMITERS = {",": tr("Dấu phẩy ( , )"), ";": tr("Dấu chấm phẩy ( ; )"), "\t": tr("Tab"), " ": tr("Khoảng trắng"), "|": tr("Gạch đứng ( | )"),
              "-": tr("Gạch ngang ( - )"), "other": tr("Khác..."), "fixed": tr("Độ rộng cố định")}


def _checklist(items: list[tuple[Any, str]], checked: set) -> QListWidget:
    w = QListWidget()
    for key, text in items:
        i = QListWidgetItem(text)
        i.setData(Qt.ItemDataRole.UserRole, key)
        i.setFlags(i.flags() | Qt.ItemFlag.ItemIsUserCheckable)
        i.setCheckState(Qt.CheckState.Checked if key in checked else Qt.CheckState.Unchecked)
        w.addItem(i)
    return w


def _checked(w: QListWidget) -> list[Any]:
    return [w.item(i).data(Qt.ItemDataRole.UserRole) for i in range(w.count()) if w.item(i).checkState() == Qt.CheckState.Checked]


def _col_names(names: dict[int, str]) -> dict[int, str]:
    from openpyxl.utils.cell import get_column_letter

    return {c: (f"{get_column_letter(c)}: {n}" if n else tr("Cột {n}", n=get_column_letter(c))) for c, n in names.items()}


class SplitDialog(QDialog):
    """Choose how text is split, with a preview of the first lines."""

    def __init__(self, lines: list[str], title: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(title)
        self.resize(600, 400)
        self.lines = lines
        self.lay = QVBoxLayout(self)
        guess = max((",", ";", "\t", "|", " "), key=lambda d: (sum(x.count(d) for x in lines) if d != " " else 0.5))
        self.kind = combo(DELIMITERS, guess)
        self.other = QLineEdit()
        self.other.setPlaceholderText(tr("Ký tự phân cách"))
        self.cuts = QLineEdit()
        self.cuts.setPlaceholderText(tr("Vị trí cắt, ví dụ 5, 12, 20"))
        row = QHBoxLayout()
        row.addWidget(QLabel(tr("Tách theo:")))
        for w in (self.kind, self.other, self.cuts):
            row.addWidget(w)
        row.addStretch(1)
        self.lay.addLayout(row)
        self.preview = table([], [])
        self.lay.addWidget(self.preview, 1)
        self.lay.addWidget(buttons(self))
        self.kind.currentIndexChanged.connect(self._sync)
        self.other.textChanged.connect(self._sync)
        self.cuts.textChanged.connect(self._sync)
        self._sync()

    def _sync(self, *_a: Any) -> None:
        from minioffice.modules.sheet.controllers.data_controller import split_line

        self.other.setVisible(self.kind.currentData() == "other")
        self.cuts.setVisible(self.kind.currentData() == "fixed")
        d, widths = self.delimiter(), self.widths()
        rows = [split_line(x, d, widths) if d or widths else [x] for x in self.lines if x]
        n = max(map(len, rows), default=1)
        new = table([str(i + 1) for i in range(n)], [r + [""] * (n - len(r)) for r in rows])
        self.lay.replaceWidget(self.preview, new)
        self.preview.deleteLater()
        self.preview = new

    def delimiter(self) -> str:
        k = self.kind.currentData()
        return self.other.text() if k == "other" else ("" if k == "fixed" else k)

    def widths(self) -> list[int] | None:
        if self.kind.currentData() != "fixed":
            return None
        return sorted({int(x) for x in self.cuts.text().replace(",", " ").split() if x.isdigit() and int(x)}) or None

    def accept(self) -> None:
        if self.delimiter() or self.widths():
            super().accept()


class SortDialog(QDialog):
    def __init__(self, names: dict[int, str], header: bool, current: int, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Sắp xếp tùy chỉnh"))
        self.setMinimumWidth(460)
        self.names = names
        lay = QVBoxLayout(self)
        self._header = QCheckBox(tr("Dòng đầu là tiêu đề"))
        self._header.setChecked(header)
        lay.addWidget(self._header)
        self.rows = QVBoxLayout()
        lay.addLayout(self.rows)
        self._levels: list[tuple[QWidget, Any, Any]] = []
        b = buttons(self)
        add, rm = QPushButton(tr("Thêm mức")), QPushButton(tr("Bớt mức"))
        add.clicked.connect(lambda: self._add(None))
        rm.clicked.connect(self._remove)
        b.addButton(add, b.ButtonRole.ActionRole)
        b.addButton(rm, b.ButtonRole.ActionRole)
        lay.addStretch(1)
        lay.addWidget(b)
        self._header.toggled.connect(self._relabel)
        self._add(current if current in names else None)

    def _labels(self) -> dict[int, str]:
        return _col_names(self.names if self._header.isChecked() else {c: "" for c in self.names})

    def _relabel(self) -> None:
        labels = self._labels()
        for _w, col, _o in self._levels:
            for i in range(col.count()):
                col.setItemText(i, labels[col.itemData(i)])

    def _add(self, col: int | None) -> None:
        if len(self._levels) >= min(8, len(self.names)):
            return
        used = {c.currentData() for _w, c, _o in self._levels}
        col = col if col is not None else next(c for c in self.names if c not in used)
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        c, o = combo(self._labels(), col), combo({False: tr("Tăng dần"), True: tr("Giảm dần")}, False)
        h.addWidget(QLabel(tr("Sắp xếp theo") if not self._levels else tr("Sau đó theo")))
        h.addWidget(c, 1)
        h.addWidget(o)
        self.rows.addWidget(w)
        self._levels.append((w, c, o))

    def _remove(self) -> None:
        if len(self._levels) > 1:
            self._levels.pop()[0].deleteLater()

    def header(self) -> bool:
        return self._header.isChecked()

    def levels(self) -> list[tuple[int, bool]]:
        out: dict[int, bool] = {}
        for _w, c, o in self._levels:
            out.setdefault(c.currentData(), bool(o.currentData()))
        return list(out.items())


class AdvancedFilterDialog(QDialog):
    def __init__(self, data: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Lọc nâng cao"))
        self.setMinimumWidth(420)
        f = QFormLayout(self)
        self.data, self.criteria, self.target = QLineEdit(data), QLineEdit(), QLineEdit()
        self.criteria.setPlaceholderText("F1:G3")
        self.target.setPlaceholderText("J1")
        self.copy_to, self.unique = QCheckBox(tr("Chép kết quả tới:")), QCheckBox(tr("Chỉ lấy hàng không trùng"))
        self.target.setEnabled(False)
        self.copy_to.toggled.connect(self.target.setEnabled)
        f.addRow(tr("Vùng dữ liệu:"), self.data)
        f.addRow(tr("Vùng điều kiện:"), self.criteria)
        f.addRow(self.copy_to, self.target)
        f.addRow(self.unique)
        f.addRow(hint(tr("Vùng điều kiện có dòng tiêu đề giống dữ liệu. Các điều kiện cùng hàng là \"và\", khác hàng là \"hoặc\". Ví dụ: >100, Hà*, <>0.")))
        f.addRow(buttons(self))

    def values(self) -> dict[str, Any]:
        return {"data": self.data.text().strip(), "criteria": self.criteria.text().strip(), "target": self.target.text().strip(),
                "copy": self.copy_to.isChecked(), "unique": self.unique.isChecked()}


class DuplicatesDialog(QDialog):
    def __init__(self, names: dict[int, str], header: bool, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Xóa trùng lặp"))
        self.resize(360, 360)
        lay = QVBoxLayout(self)
        self._header = QCheckBox(tr("Dòng đầu là tiêu đề"))
        self._header.setChecked(header)
        lay.addWidget(self._header)
        lay.addWidget(QLabel(tr("Hai hàng là trùng khi giống nhau ở các cột:")))
        self.list = _checklist(list(_col_names(names).items()), set(names))
        lay.addWidget(self.list)
        lay.addWidget(buttons(self))

    def accept(self) -> None:
        if self.columns():
            super().accept()

    def columns(self) -> list[int]:
        return _checked(self.list)

    def header(self) -> bool:
        return self._header.isChecked()


class ValidationDialog(QDialog):
    OPS = {"between": tr("Trong khoảng"), "notBetween": tr("Ngoài khoảng"), "equal": tr("Bằng"), "notEqual": tr("Khác"),
           "greaterThan": tr("Lớn hơn"), "lessThan": tr("Nhỏ hơn"), "greaterThanOrEqual": tr("Lớn hơn hoặc bằng"),
           "lessThanOrEqual": tr("Nhỏ hơn hoặc bằng")}
    STYLES = {"stop": tr("Chặn"), "warning": tr("Chỉ cảnh báo trong Excel"), "information": tr("Chỉ thông báo trong Excel")}

    def __init__(self, dv: Any | None, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Kiểm tra dữ liệu"))
        self.setMinimumWidth(420)
        self.form = f = QFormLayout(self)
        self.kind = combo(TYPES, dv.type if dv is not None and dv.type in TYPES else "any")
        self.op = combo(self.OPS, dv.operator or "between" if dv is not None else "between")
        a = str(dv.formula1 or "") if dv is not None else ""
        self.a = QLineEdit(a.strip('"') if a.startswith('"') else ("=" + a if dv is not None and dv.type == "list" and a else a))
        self.b = QLineEdit(str(dv.formula2 or "") if dv is not None else "")
        self.blank = QCheckBox(tr("Cho phép để trống"))
        self.blank.setChecked(dv is None or bool(dv.allowBlank))
        self.severity = combo(self.STYLES, (dv.errorStyle or "stop") if dv is not None else "stop")
        self.error, self.prompt = QLineEdit(dv.error or "" if dv is not None else ""), QLineEdit(dv.prompt or "" if dv is not None else "")
        f.addRow(tr("Cho phép:"), self.kind)
        f.addRow(tr("Điều kiện:"), self.op)
        f.addRow(tr("Giá trị:"), self.a)
        f.addRow(tr("Đến:"), self.b)
        f.addRow(self.blank)
        f.addRow(tr("Khi nhập sai:"), self.severity)
        f.addRow(tr("Thông báo lỗi:"), self.error)
        f.addRow(tr("Gợi ý khi chọn ô:"), self.prompt)
        f.addRow(buttons(self))
        self.kind.currentIndexChanged.connect(self._sync)
        self.op.currentIndexChanged.connect(self._sync)
        self._sync()

    def _sync(self, *_a: Any) -> None:
        k = self.kind.currentData()
        ranged = k in ("whole", "decimal", "date", "time", "textLength")
        self.form.setRowVisible(self.op, ranged)
        self.form.setRowVisible(self.a, k != "any")
        self.form.setRowVisible(self.b, ranged and self.op.currentData() in ("between", "notBetween"))
        self.a.setPlaceholderText({"list": tr("Có, Không, Chờ  hoặc  =$H$2:$H$9"), "custom": "=LEN(A1)>3", "date": "01/01/2026", "time": "08:00"}.get(k, ""))

    def accept(self) -> None:
        if self.kind.currentData() != "any" and not self.a.text().strip():
            self.a.setFocus()
            return
        if self.form.isRowVisible(self.b) and not self.b.text().strip():
            self.b.setFocus()
            return
        super().accept()

    @staticmethod
    def _operand(text: str) -> str:
        from minioffice.modules.sheet.formula import to_serial
        from minioffice.modules.sheet.workbook_io import parse_input

        t = text.strip()
        if t.startswith("="):
            return t[1:]
        v = parse_input(t)
        return str(to_serial(v)) if hasattr(v, "year") or hasattr(v, "hour") else str(v)

    def rule(self) -> DataValidation | None:
        k = self.kind.currentData()
        if k == "any" and not self.prompt.text().strip():
            return None
        text = self.a.text().strip()
        dv = DataValidation(type=None if k == "any" else k, allow_blank=self.blank.isChecked())
        if k == "list":
            dv.formula1 = text[1:] if text.startswith("=") else '"' + ",".join(x.strip() for x in text.replace(";", ",").split(",") if x.strip()) + '"'
        elif k == "custom":
            dv.formula1 = text.lstrip("=")
        elif k != "any":
            dv.operator = self.op.currentData()
            dv.formula1 = self._operand(text)
            if self.form.isRowVisible(self.b):
                dv.formula2 = self._operand(self.b.text())
        dv.errorStyle = self.severity.currentData()
        dv.showErrorMessage = True
        dv.error = self.error.text().strip() or None
        dv.prompt = self.prompt.text().strip() or None
        dv.showInputMessage = bool(dv.prompt)
        return dv


class ConsolidateDialog(QDialog):
    def __init__(self, current: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Hợp nhất"))
        self.setMinimumWidth(420)
        f = QFormLayout(self)
        self.how = combo(AGGREGATES, "sum")
        self.refs = QPlainTextEdit(current)
        self.refs.setMaximumHeight(110)
        self.labels = QCheckBox(tr("Ghép theo nhãn ở dòng đầu và cột trái"))
        self.labels.setChecked(True)
        f.addRow(tr("Phép tính:"), self.how)
        f.addRow(tr("Các vùng (mỗi dòng một vùng):"), self.refs)
        f.addRow(self.labels)
        f.addRow(hint(tr("Ví dụ: Sheet1!A1:D10. Kết quả được ghi bắt đầu từ ô đang chọn.")))
        f.addRow(buttons(self))

    def values(self) -> tuple[list[str], str, bool]:
        return [x.strip() for x in self.refs.toPlainText().splitlines() if x.strip()], self.how.currentData(), self.labels.isChecked()


class SubtotalDialog(QDialog):
    def __init__(self, names: dict[int, str], numeric: list[bool], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Tổng phụ"))
        self.resize(380, 380)
        f = QFormLayout(self)
        labels = _col_names(names)
        cols = list(names)
        self.by = combo(labels, next((c for c, n in zip(cols, numeric) if not n), cols[0]))
        self.how = combo(AGGREGATES, "sum")
        self.cols = _checklist(list(labels.items()), {c for c, n in zip(cols, numeric) if n})
        f.addRow(tr("Mỗi khi đổi giá trị ở cột:"), self.by)
        f.addRow(tr("Phép tính:"), self.how)
        f.addRow(tr("Thêm tổng cho cột:"), self.cols)
        f.addRow(hint(tr("Hãy sắp xếp dữ liệu theo cột nhóm trước.")))
        f.addRow(buttons(self))

    def values(self) -> tuple[int, str, list[int]]:
        return self.by.currentData(), self.how.currentData(), _checked(self.cols)


class GoalSeekDialog(QDialog):
    def __init__(self, target: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Tìm mục tiêu"))
        f = QFormLayout(self)
        self.target, self.goal, self.source = QLineEdit(target), QLineEdit(), QLineEdit()
        f.addRow(tr("Ô công thức:"), self.target)
        f.addRow(tr("Cần đạt giá trị:"), self.goal)
        f.addRow(tr("Bằng cách thay đổi ô:"), self.source)
        f.addRow(buttons(self))

    def values(self) -> tuple[str, float | None, str]:
        from minioffice.modules.sheet.workbook_io import parse_input

        v = parse_input(self.goal.text().strip())
        return self.target.text().strip(), float(v) if isinstance(v, (int, float)) else None, self.source.text().strip()


class ScenarioDialog(QDialog):
    def __init__(self, ctl: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Quản lý kịch bản"))
        self.resize(420, 340)
        self.ctl = ctl
        lay = QVBoxLayout(self)
        self.list, self.info = QListWidget(), hint("")
        lay.addWidget(self.list)
        lay.addWidget(self.info)
        b = buttons(self, close_only=True)
        for text, fn in ((tr("Lưu giá trị vùng chọn..."), self._add), (tr("Áp dụng"), self._apply), (tr("Xóa"), self._delete)):
            w = QPushButton(text)
            w.clicked.connect(fn)
            b.addButton(w, b.ButtonRole.ActionRole)
        lay.addWidget(b)
        self.list.currentRowChanged.connect(self._show)
        self._fill()

    def _fill(self) -> None:
        self.list.clear()
        self.list.addItems([s.name for s in self.ctl.scenario_list()])
        self.list.setCurrentRow(self.list.count() - 1)
        self._show(self.list.currentRow())

    def _show(self, i: int) -> None:
        got = self.ctl.scenario_list()
        self.info.setText(", ".join(f"{c.r} = {c.val}" for c in got[i].inputCells) if 0 <= i < len(got)
                          else tr("Chọn các ô đầu vào trên bảng rồi bấm \"Lưu giá trị vùng chọn\"."))

    def _add(self) -> None:
        cells = self.ctl.sel.cells()
        if len(cells) > 32:
            self.info.setText(tr("Mỗi kịch bản giữ tối đa 32 ô; vùng {v} quá lớn.", v=area_text(self.ctl.sel.bounds())))
            return
        name, ok = QInputDialog.getText(self, tr("Kịch bản"), tr("Tên kịch bản:"))
        if ok and name.strip():
            self.ctl.add_scenario(name.strip(), cells)
            self._fill()

    def _apply(self) -> None:
        if self.list.currentItem():
            self.ctl.apply_scenario(self.list.currentItem().text())

    def _delete(self) -> None:
        if self.list.currentItem():
            self.ctl.delete_scenario(self.list.currentItem().text())
            self._fill()
