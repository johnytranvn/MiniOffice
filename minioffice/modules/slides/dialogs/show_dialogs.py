"""Slide show setup and custom shows."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QCheckBox, QDialog, QFormLayout, QHBoxLayout, QLineEdit, QListWidget, QListWidgetItem, QPushButton, QSpinBox, QVBoxLayout, QWidget

from minioffice.i18n import tr
from minioffice.modules.sheet.dialogs.common import buttons, combo, hint
from minioffice.modules.slides.showprops import ShowProps


class SetupDialog(QDialog):
    def __init__(self, p: ShowProps, shows: list[tuple[str, str, list[int]]], n: int, presenter: bool, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Thiết lập trình chiếu"))
        f = QFormLayout(self)
        self.kind = combo({"present": tr("Người trình bày (toàn màn hình)"), "browse": tr("Tự xem (trong cửa sổ)"), "kiosk": tr("Ki-ốt (toàn màn hình, tự lặp)")}, p.kind)
        f.addRow(tr("Kiểu trình chiếu:"), self.kind)
        self.loop, self.animate, self.timings = QCheckBox(tr("Lặp lại đến khi nhấn Esc")), QCheckBox(tr("Chạy hoạt ảnh")), QCheckBox(tr("Tự chuyển slide theo thời gian đã đặt"))
        self._presenter = QCheckBox(tr("Mở chế độ diễn giả"))
        for w, on in ((self.loop, p.loop), (self.animate, p.animate), (self.timings, p.timings), (self._presenter, presenter)):
            w.setChecked(on)
            f.addRow(w)
        self.which = combo({"all": tr("Tất cả slide"), "range": tr("Một đoạn slide"), **({"custom": tr("Trình chiếu tùy chỉnh")} if shows else {})}, p.which)
        self.first, self.last = QSpinBox(), QSpinBox()
        for w, v in ((self.first, p.first), (self.last, p.last)):
            w.setRange(1, max(1, n))
            w.setValue(v)
        span = QWidget()
        h = QHBoxLayout(span)
        h.setContentsMargins(0, 0, 0, 0)
        h.addWidget(self.first)
        h.addWidget(self.last)
        self.custom = combo({s[0]: s[1] for s in shows}, p.custom)
        f.addRow(tr("Slide:"), self.which)
        f.addRow(tr("Từ, đến:"), span)
        f.addRow(tr("Nhóm tùy chỉnh:"), self.custom)
        f.addRow(buttons(self))

        def sync() -> None:
            span.setEnabled(self.which.currentData() == "range")
            self.custom.setEnabled(self.which.currentData() == "custom")
        self.which.currentIndexChanged.connect(lambda _i: sync())
        sync()

    def props(self) -> ShowProps:
        a, b = sorted((self.first.value(), self.last.value()))
        return ShowProps(self.kind.currentData(), self.loop.isChecked(), self.animate.isChecked(), self.timings.isChecked(), self.which.currentData(), a, b, self.custom.currentData() or "")

    def presenter(self) -> bool:
        return self._presenter.isChecked()


class CustomShowsDialog(QDialog):
    """Named lists of slides; the order can differ from the presentation."""

    def __init__(self, shows: list[tuple[str, str, list[int]]], doc: Any, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Trình chiếu tùy chỉnh"))
        self.resize(720, 440)
        self.data = [(i, n, list(s)) for i, n, s in shows]
        self.titles = [f"{i + 1}. {doc.slide_title(s)}" for i, s in enumerate(doc.slides)]
        self._start = ""
        lay = QVBoxLayout(self)
        row = QHBoxLayout()
        a = QVBoxLayout()
        self.list = QListWidget()
        a.addWidget(self.list)
        new, gone = QPushButton(tr("Tạo mới")), QPushButton(tr("Xóa"))
        new.setAutoDefault(False)
        gone.setAutoDefault(False)
        new.clicked.connect(lambda: self.add())
        gone.clicked.connect(lambda: self.remove())
        a.addWidget(new)
        a.addWidget(gone)
        row.addLayout(a, 2)
        b = QVBoxLayout()
        self.name = QLineEdit()
        self.name.setPlaceholderText(tr("Tên nhóm"))
        self.name.textEdited.connect(self._rename)
        b.addWidget(self.name)
        self.slides = QListWidget()
        self.slides.setDragDropMode(QListWidget.DragDropMode.InternalMove)
        self.slides.itemChanged.connect(lambda _i: self._store())
        self.slides.model().rowsMoved.connect(lambda *_a: self._store())
        b.addWidget(self.slides, 1)
        b.addWidget(hint(tr("Đánh dấu slide cần trình chiếu, kéo để đổi thứ tự.")))
        row.addLayout(b, 3)
        lay.addLayout(row, 1)
        self.box = buttons(self, tr("Trình chiếu##show"))
        self.go = next(x for x in self.box.buttons() if self.box.buttonRole(x) == self.box.ButtonRole.AcceptRole)
        lay.addWidget(self.box)
        for w in (new, gone, self.name, self.slides):
            w.setEnabled(not tab.read_only)
        self._busy = False
        self.list.currentRowChanged.connect(self._show)
        self.list.addItems([n for _i, n, _s in self.data])
        self.list.setCurrentRow(0 if self.data else -1)
        self._show(self.list.currentRow())

    def add(self, name: str = "") -> None:
        sid = str(max([int(i) for i, _n, _s in self.data if i.isdigit()], default=-1) + 1)
        self.data.append((sid, name or tr("Nhóm {n}", n=len(self.data) + 1), list(range(len(self.titles)))))
        self.list.addItem(self.data[-1][1])
        self.list.setCurrentRow(len(self.data) - 1)

    def remove(self) -> None:
        i = self.list.currentRow()
        if i >= 0:
            del self.data[i]
            self.list.takeItem(i)
            self._show(self.list.currentRow())

    def _show(self, i: int) -> None:
        self._busy = True
        self.slides.clear()
        ok = 0 <= i < len(self.data)
        self.name.setText(self.data[i][1] if ok else "")
        for x in (self.name, self.slides, self.go):
            x.setVisible(ok) if x is not self.go else x.setEnabled(ok and bool(self.data[i][2]))
        if ok:
            chosen = self.data[i][2]
            for k in [*chosen, *(k for k in range(len(self.titles)) if k not in chosen)]:
                it = QListWidgetItem(self.titles[k])
                it.setData(Qt.ItemDataRole.UserRole, k)
                it.setFlags(it.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                it.setCheckState(Qt.CheckState.Checked if k in chosen else Qt.CheckState.Unchecked)
                self.slides.addItem(it)
        self._busy = False

    def _rename(self, text: str) -> None:
        i = self.list.currentRow()
        if i >= 0 and text.strip():
            self.data[i] = (self.data[i][0], text.strip(), self.data[i][2])
            self.list.item(i).setText(text.strip())

    def _store(self) -> None:
        i = self.list.currentRow()
        if self._busy or i < 0:
            return
        items = [self.slides.item(k) for k in range(self.slides.count())]
        self.data[i] = (*self.data[i][:2], [x.data(Qt.ItemDataRole.UserRole) for x in items if x.checkState() == Qt.CheckState.Checked])
        self.go.setEnabled(bool(self.data[i][2]))

    def accept(self) -> None:
        i = self.list.currentRow()
        if 0 <= i < len(self.data):
            self._start = self.data[i][0]
        super().accept()

    def shows(self) -> list[tuple[str, str, list[int]]]:
        return [s for s in self.data if s[2]]

    def start(self) -> str:
        return self._start
