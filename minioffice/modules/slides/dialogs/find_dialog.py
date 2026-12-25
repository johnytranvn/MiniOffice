"""Find and replace in the text of objects and in the notes."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QCheckBox, QDialog, QGridLayout, QHBoxLayout, QLabel, QLineEdit, QPushButton, QVBoxLayout

from minioffice.i18n import tr


class FindDialog(QDialog):
    def __init__(self, tab: Any) -> None:
        super().__init__(tab)
        self.tab, self.at = tab, -1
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
        self.case, self.whole = QCheckBox(tr("Phân biệt hoa thường")), QCheckBox(tr("Khớp cả từ"))
        row.addWidget(self.case)
        row.addWidget(self.whole)
        row.addStretch(1)
        lay.addLayout(row)
        self.info = QLabel()
        self.info.setObjectName("Muted")
        lay.addWidget(self.info)
        row = QHBoxLayout()
        self.one, self.every = QPushButton(tr("Thay")), QPushButton(tr("Thay tất cả"))
        prev, nxt, close = QPushButton(tr("Tìm trước")), QPushButton(tr("Tìm tiếp")), QPushButton(tr("Đóng"))
        for w, fn in ((self.one, self.replace_one), (self.every, self.replace_all), (prev, lambda: self.step(-1)), (nxt, lambda: self.step(1)), (close, self.close)):
            w.setAutoDefault(False)
            w.clicked.connect(lambda _c=False, fn=fn: fn())
            row.addWidget(w)
        nxt.setDefault(True)
        lay.addLayout(row)
        for sig in (self.needle.textChanged, self.case.toggled, self.whole.toggled):
            sig.connect(self._restart)

    def _restart(self, *_a: Any) -> None:
        self.at = -1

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

    def _matches(self) -> list[Any]:
        return self.tab.ctl.edit.matches(self.needle.text(), self.case.isChecked(), self.whole.isChecked())

    def step(self, d: int = 1) -> bool:
        self.tab.finish_editing()
        found = self._matches()
        if not found:
            self.info.setText(tr("Không tìm thấy") if self.needle.text() else "")
            return False
        if self.at < 0:     # start from the slide in view
            here = self.tab.current_index()
            self.at = next((k for k, m in enumerate(found) if m[0] >= here), 0) if d > 0 else next((k for k in range(len(found) - 1, -1, -1) if found[k][0] <= here), len(found) - 1)
        else:
            self.at = (self.at + d) % len(found)
        self.tab.ctl.edit.show_match(found[self.at])
        self.info.setText(tr("{i} / {n} kết quả, slide {s}", i=self.at + 1, n=len(found), s=found[self.at][0] + 1))
        return True

    def replace_one(self) -> None:
        found = self._matches()
        if 0 <= self.at < len(found):
            self.tab.ctl.edit.replace_all(self.needle.text(), self.new.text(), self.case.isChecked(), self.whole.isChecked(), only=found[self.at][2])
            self.at -= 1
        self.step(1)

    def replace_all(self) -> None:
        n = self.tab.ctl.edit.replace_all(self.needle.text(), self.new.text(), self.case.isChecked(), self.whole.isChecked())
        self.info.setText(tr("Đã thay ở {n} chỗ", n=n))
        self.at = -1
