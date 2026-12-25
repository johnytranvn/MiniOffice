"""Find and replace in the sheet or the whole workbook. The dialog stays open while the user edits."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QCheckBox, QDialog, QGridLayout, QHBoxLayout, QLabel, QLineEdit, QPushButton, QVBoxLayout

from minioffice.i18n import tr


class FindDialog(QDialog):
    def __init__(self, tab: Any) -> None:
        super().__init__(tab)
        self.tab = tab
        self.setModal(False)
        self.setMinimumWidth(440)
        lay = QVBoxLayout(self)
        g = QGridLayout()
        self.needle, self.new = QLineEdit(), QLineEdit()
        self.new_label = QLabel(tr("Thay bằng:"))
        g.addWidget(QLabel(tr("Tìm:")), 0, 0)
        g.addWidget(self.needle, 0, 1)
        g.addWidget(self.new_label, 1, 0)
        g.addWidget(self.new, 1, 1)
        lay.addLayout(g)
        row = QHBoxLayout()
        self.case, self.whole = QCheckBox(tr("Phân biệt hoa thường")), QCheckBox(tr("Khớp cả ô"))
        self.all_sheets = QCheckBox(tr("Mọi trang tính"))
        for w in (self.case, self.whole, self.all_sheets):
            row.addWidget(w)
        row.addStretch(1)
        lay.addLayout(row)
        self.info = QLabel()
        self.info.setObjectName("Muted")
        lay.addWidget(self.info)
        row = QHBoxLayout()
        self.one, self.every = QPushButton(tr("Thay")), QPushButton(tr("Thay tất cả"))
        prev, nxt, close = QPushButton(tr("Tìm trước")), QPushButton(tr("Tìm tiếp")), QPushButton(tr("Đóng"))
        nxt.setDefault(True)
        for w, fn in ((self.one, self.replace_one), (self.every, self.replace_all), (prev, lambda: self.step(-1)), (nxt, lambda: self.step(1)), (close, self.close)):
            w.clicked.connect(fn)
            row.addWidget(w)
        lay.addLayout(row)

    def open_for(self, replace: bool) -> None:
        replace = replace and not self.tab.read_only
        self.setWindowTitle(tr("Tìm và thay thế") if replace else tr("Tìm"))
        for w in (self.new_label, self.new, self.one, self.every):
            w.setVisible(replace)
        self.info.clear()
        self.show()
        self.raise_()
        self.activateWindow()
        self.needle.setFocus(Qt.FocusReason.ShortcutFocusReason)
        self.needle.selectAll()

    def _options(self) -> dict[str, bool]:
        return {"case": self.case.isChecked(), "whole": self.whole.isChecked()}

    def matches(self) -> list[tuple[Any, int, int]]:
        t = self.needle.text()
        return self.tab.ctl.file.matches(t, **self._options(), all_sheets=self.all_sheets.isChecked()) if t else []

    def step(self, d: int = 1) -> bool:
        found = self.matches()
        if not found:
            self.info.setText(tr("Không tìm thấy") if self.needle.text() else "")
            return False
        sheets = {id(w): i for i, w in enumerate(self.tab.doc.wb.worksheets)}
        key = lambda x: (sheets[id(x[0])], x[1], x[2])  # noqa: E731
        now = (sheets[id(self.tab.ws)], *self.tab.sel.current())
        if d > 0:
            i = next((k for k, x in enumerate(found) if key(x) > now), 0)
        else:
            i = next((k for k in range(len(found) - 1, -1, -1) if key(found[k]) < now), len(found) - 1)
        ws, r, c = found[i]
        self.tab.show_sheet(ws)
        self.tab.sel.select((r, c, r, c))
        self.info.setText(tr("{i} / {n} kết quả", i=i + 1, n=len(found)))
        return True

    def replace_one(self) -> None:
        r, c = self.tab.sel.current()
        if any(x[0] is self.tab.ws and x[1:] == (r, c) for x in self.matches()):
            self.tab.ctl.file.replace_in([(self.tab.ws, r, c)], self.needle.text(), self.new.text(), **self._options())
        self.step(1)

    def replace_all(self) -> None:
        n = self.tab.ctl.file.replace_in(self.matches(), self.needle.text(), self.new.text(), **self._options())
        self.info.setText(tr("Đã thay ở {n} ô", n=n))
