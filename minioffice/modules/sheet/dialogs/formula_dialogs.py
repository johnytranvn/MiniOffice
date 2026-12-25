"""Insert function, arguments, formula builder, names, errors and step-by-step evaluation."""
from __future__ import annotations

from typing import Any, Callable

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit, QListWidget, QMessageBox, QPlainTextEdit, QPushButton,
                               QScrollArea, QVBoxLayout, QWidget)

from minioffice.i18n import tr
from minioffice.modules.sheet import functions
from minioffice.modules.sheet.dialogs.common import buttons, combo, hint, table


class FunctionDialog(QDialog):
    """Find a function by group or by typing part of its name or description."""

    def __init__(self, parent: QWidget | None = None, category: str = "") -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Chèn hàm"))
        self.resize(460, 440)
        lay = QVBoxLayout(self)
        self.search = QLineEdit()
        self.search.setPlaceholderText(tr("Tìm hàm theo tên hoặc mô tả"))
        self.cat = combo([("", tr("Tất cả")), *functions.CATEGORIES.items()], category)
        row = QHBoxLayout()
        row.addWidget(self.search, 1)
        row.addWidget(self.cat)
        lay.addLayout(row)
        self.list = QListWidget()
        lay.addWidget(self.list, 1)
        self.sig = QLabel()
        self.sig.setWordWrap(True)
        self.sig.setStyleSheet("font-weight:600;")
        self.help = hint("")
        lay.addWidget(self.sig)
        lay.addWidget(self.help)
        lay.addWidget(buttons(self, tr("Tiếp tục")))
        self.search.textChanged.connect(self._fill)
        self.cat.currentIndexChanged.connect(self._fill)
        self.list.currentTextChanged.connect(self._show)
        self.list.itemDoubleClicked.connect(lambda _i: self.accept())
        self._fill()

    def _fill(self, *_a: Any) -> None:
        t, cat = self.search.text().strip().lower(), self.cat.currentData()
        self.list.clear()
        for name in sorted(functions.CATALOG):
            if (not cat or functions.CATALOG[name][0] == cat) and (t in name.lower() or t in functions.HELP.get(name, "").lower()):
                self.list.addItem(name)
        self.list.setCurrentRow(0)

    def _show(self, name: str) -> None:
        self.sig.setText(functions.signature(name) if name else "")
        self.help.setText((functions.HELP.get(name) or tr("Nhóm: {v}", v=functions.CATEGORIES[functions.CATALOG[name][0]])) if name else tr("Không tìm thấy hàm nào."))

    def name(self) -> str:
        i = self.list.currentItem()
        return i.text() if i is not None else ""


class ArgumentsDialog(QDialog):
    """One field per argument, with the value of each field and of the whole function."""

    def __init__(self, name: str, values: list[str], preview: Callable[[str], str], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Đối số hàm: {v}", v=name))
        self.resize(500, 340)
        self.fn, self.preview = name, preview
        lay = QVBoxLayout(self)
        head = QLabel(functions.signature(name))
        head.setStyleSheet("font-weight:600;")
        head.setWordWrap(True)
        lay.addWidget(head)
        if functions.HELP.get(name):
            lay.addWidget(hint(functions.HELP[name]))
        body = QWidget()
        self.form = QFormLayout(body)
        area = QScrollArea()
        area.setWidgetResizable(True)
        area.setFrameShape(QScrollArea.Shape.NoFrame)
        area.setWidget(body)
        lay.addWidget(area, 1)
        self.edits: list[QLineEdit] = []
        self.results: list[QLabel] = []
        names = functions.argument_names(name)
        self.repeat = bool(names) and names[-1][0].endswith("...") or "..." in functions.signature(name)
        for i in range(max(len(names), len(values))):
            text, optional = names[i] if i < len(names) else (tr("tiếp theo"), True)
            self._row(text, optional, values[i] if i < len(values) else "")
        self.answer = QLabel()
        self.answer.setWordWrap(True)
        lay.addWidget(self.answer)
        b = buttons(self)
        if self.repeat:
            more = QPushButton(tr("Thêm đối số"))
            more.clicked.connect(lambda: self._row(tr("tiếp theo"), True, "").setFocus())
            b.addButton(more, b.ButtonRole.ActionRole)
        lay.addWidget(b)
        self._sync()

    def _row(self, text: str, optional: bool, value: str) -> QLineEdit:
        e, r = QLineEdit(value), QLabel()
        r.setObjectName("Muted")
        r.setMinimumWidth(110)
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        h.addWidget(e, 1)
        h.addWidget(r)
        self.form.addRow(text + (" " + tr("(tùy chọn)") if optional else "") + ":", w)
        self.edits.append(e)
        self.results.append(r)
        e.textChanged.connect(self._sync)
        return e

    def _sync(self, *_a: Any) -> None:
        for e, r in zip(self.edits, self.results):
            r.setText("= " + self.preview("=" + e.text())[:24] if e.text().strip() else "")
        if hasattr(self, "result"):
            self.answer.setText(f"{self.formula()}\n" + tr("Kết quả: {v}", v=self.preview(self.formula())))

    def formula(self) -> str:
        args = [e.text().strip() for e in self.edits]
        while args and not args[-1]:
            args.pop()
        return f"={self.fn}({','.join(args)})"


class BuilderDialog(QDialog):
    """Compose a formula from functions, names and operators, with a live result."""

    def __init__(self, formula: str, ctl: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Dựng công thức"))
        self.resize(620, 460)
        self.ctl = ctl
        lay = QVBoxLayout(self)
        self.edit = QPlainTextEdit(formula)
        self.edit.setMaximumHeight(90)
        lay.addWidget(self.edit)
        ops = QHBoxLayout()
        for op in "+ - * / ^ & = <> > < ( ) ,".split():
            b = QPushButton(op.replace("&", "&&"))
            b.setFixedWidth(36)
            b.clicked.connect(lambda _c=False, op=op: self._insert(op))
            ops.addWidget(b)
        ops.addStretch(1)
        lay.addLayout(ops)
        row = QHBoxLayout()
        self.cat = combo([("", tr("Tất cả")), *functions.CATEGORIES.items()], "")
        self.funcs, self.names = QListWidget(), QListWidget()
        left, right = QVBoxLayout(), QVBoxLayout()
        left.addWidget(self.cat)
        left.addWidget(self.funcs)
        right.addWidget(QLabel(tr("Tên và trang tính:")))
        right.addWidget(self.names)
        row.addLayout(left, 1)
        row.addLayout(right, 1)
        lay.addLayout(row, 1)
        self.sig, self.answer = hint(tr("Nhấp đúp để chèn vào công thức.")), QLabel()
        lay.addWidget(self.sig)
        lay.addWidget(self.answer)
        lay.addWidget(buttons(self, tr("Nhập vào ô")))
        self.names.addItems(sorted(ctl.doc.names(), key=str.lower))
        from minioffice.modules.sheet.objects import quote

        self.names.addItems([quote(t) + "!" for t in ctl.doc.wb.sheetnames])
        self.cat.currentIndexChanged.connect(self._fill)
        self.funcs.currentTextChanged.connect(lambda n: self.sig.setText((functions.signature(n) + "  " + functions.HELP.get(n, "")) if n else ""))
        self.funcs.itemDoubleClicked.connect(lambda i: self._insert(i.text() + "()", 1))
        self.names.itemDoubleClicked.connect(lambda i: self._insert(i.text()))
        self.edit.textChanged.connect(self._sync)
        self._fill()
        self._sync()

    def _fill(self, *_a: Any) -> None:
        cat = self.cat.currentData()
        self.funcs.clear()
        self.funcs.addItems([n for n in sorted(functions.CATALOG) if not cat or functions.CATALOG[n][0] == cat])

    def _insert(self, text: str, back: int = 0) -> None:
        c = self.edit.textCursor()
        c.insertText(text)
        for _ in range(back):
            c.movePosition(c.MoveOperation.Left)
        self.edit.setTextCursor(c)
        self.edit.setFocus()

    def _sync(self) -> None:
        self.answer.setText(tr("Kết quả: {v}", v=self.ctl.preview(self.formula())))

    def formula(self) -> str:
        t = " ".join(self.edit.toPlainText().split())
        return t if t.startswith("=") else "=" + t


class NameDialog(QDialog):
    def __init__(self, name: str, ref: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Đặt tên"))
        self.setMinimumWidth(380)
        f = QFormLayout(self)
        self.name, self.ref = QLineEdit(name), QLineEdit(ref)
        self.warn = QLabel()
        self.warn.setWordWrap(True)
        self.warn.setStyleSheet("color:#C0392B;")
        f.addRow(tr("Tên:"), self.name)
        f.addRow(tr("Trỏ tới:"), self.ref)
        f.addRow(self.warn)
        f.addRow(buttons(self))

    def accept(self) -> None:
        from minioffice.modules.sheet import formula as fx
        from minioffice.modules.sheet.controllers.formula_controller import name_error

        err = name_error(self.name.text().strip())
        if not err:
            try:
                fx.parse("=" + self.ref.text().strip().lstrip("="))
            except Exception:  # noqa: BLE001
                err = tr("Địa chỉ hoặc công thức chưa đúng.")
        if err:
            self.warn.setText(err)
            return
        super().accept()

    def values(self) -> tuple[str, str]:
        return self.name.text().strip(), self.ref.text().strip().lstrip("=")


class NameManagerDialog(QDialog):
    def __init__(self, ctl: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Quản lý tên"))
        self.resize(560, 360)
        self.ctl = ctl
        self.lay = QVBoxLayout(self)
        self.table = table([], [])
        self.lay.addWidget(self.table)
        b = buttons(self, close_only=True)
        for text, fn in ((tr("Mới..."), self._new), (tr("Sửa..."), self._edit), (tr("Xóa"), self._delete), (tr("Đi tới"), self._goto)):
            w = QPushButton(text)
            w.clicked.connect(fn)
            w.setEnabled(not ctl.tab.read_only or fn == self._goto)
            b.addButton(w, b.ButtonRole.ActionRole)
        self.lay.addWidget(b)
        self._fill()

    def _fill(self) -> None:
        names = self.ctl.doc.names()
        new = table([tr("Tên"), tr("Trỏ tới"), tr("Giá trị")], [(n, names[n], self.ctl.preview("=" + n)[:60]) for n in sorted(names, key=str.lower)])
        self.lay.replaceWidget(self.table, new)
        self.table.deleteLater()
        self.table = new
        new.doubleClicked.connect(lambda _i: self._edit())
        if names:
            new.selectRow(0)

    def _name(self) -> str:
        r = self.table.currentRow()
        return self.table.item(r, 0).text() if r >= 0 else ""

    def _new(self) -> None:
        self._dialog("", self.ctl._selection_ref())

    def _edit(self) -> None:
        if self._name() and not self.ctl.tab.read_only:
            self._dialog(self._name(), self.ctl.doc.names()[self._name()])

    def _dialog(self, name: str, ref: str) -> None:
        dlg = NameDialog(name, ref, self)
        if self.ctl.tab.run(dlg) and self.ctl.tab.may_change():
            self.ctl.set_name(*dlg.values(), old=name)
            self._fill()

    def _delete(self) -> None:
        name = self._name()
        if name and QMessageBox.question(self, tr("Xóa tên"), tr("Xóa tên {v}? Công thức dùng tên này sẽ báo lỗi.", v=name)) == QMessageBox.StandardButton.Yes:
            self.ctl.delete_name(name)
            self._fill()

    def _goto(self) -> None:
        if self._name():
            self.ctl.goto_name(self._name())
            self.accept()


class ErrorsDialog(QDialog):
    def __init__(self, found: list[tuple[Any, int, int, str]], tab: Any) -> None:
        super().__init__(tab)
        from minioffice.modules.sheet.controllers.formula_controller import ERROR_HELP
        from minioffice.modules.sheet.workspace.selection import area_text

        self.setWindowTitle(tr("Kiểm tra lỗi: {n} ô", n=len(found)))
        self.resize(620, 360)
        self.found, self.tab = found, tab
        lay = QVBoxLayout(self)
        self.table = table([tr("Trang tính"), tr("Ô"), tr("Lỗi"), tr("Công thức"), tr("Ý nghĩa")],
                           [(ws.title, area_text((r, c, r, c)), err, tab.model_of(ws).source_text(r, c), ERROR_HELP.get(err, "")) for ws, r, c, err in found[:2000]])
        lay.addWidget(self.table)
        lay.addWidget(hint(tr("Nhấp đúp để đi tới ô.")))
        lay.addWidget(buttons(self, close_only=True))
        self.table.doubleClicked.connect(self._goto)

    def _goto(self, index: Any) -> None:
        ws, r, c, _e = self.found[index.row()]
        self.tab.show_sheet(ws)
        self.tab.sel.select((r, c, r, c))


class EvaluateDialog(QDialog):
    def __init__(self, formula: str, steps: list[tuple[str, str]], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Tính từng bước"))
        self.resize(560, 360)
        lay = QVBoxLayout(self)
        head = QLabel(formula)
        head.setWordWrap(True)
        head.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        lay.addWidget(head)
        self.steps, self.shown = steps, 0
        self.table = table([tr("Phần công thức"), tr("Kết quả")], steps)
        lay.addWidget(self.table)
        b = buttons(self, close_only=True)
        self.next, all_ = QPushButton(tr("Bước tiếp")), QPushButton(tr("Hiện tất cả"))
        self.next.clicked.connect(lambda: self._show(self.shown + 1))
        all_.clicked.connect(lambda: self._show(len(steps)))
        b.addButton(self.next, b.ButtonRole.ActionRole)
        b.addButton(all_, b.ButtonRole.ActionRole)
        lay.addWidget(b)
        self._show(1)

    def _show(self, n: int) -> None:
        self.shown = min(n, len(self.steps))
        for i in range(len(self.steps)):
            self.table.setRowHidden(i, i >= self.shown)
        self.table.selectRow(self.shown - 1)
        self.next.setEnabled(self.shown < len(self.steps))
