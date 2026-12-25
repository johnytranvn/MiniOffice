"""Dialogs of the Collaboration and Protection tabs."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QPixmap
from PySide6.QtWidgets import QDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit, QListWidget, QPushButton, QVBoxLayout

from minioffice.i18n import tr
from minioffice.modules.sheet.dialogs.common import buttons, hint, table
from minioffice.modules.slides.render import SlideRenderer


class ChangesDialog(QDialog):
    def __init__(self, changes: list[tuple[Any, int, str]], tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Danh sách thay đổi"))
        self.resize(520, 420)
        lay = QVBoxLayout(self)
        lay.addWidget(hint(tr("Các thao tác từ khi bật Theo dõi thay đổi trong phiên này. Danh sách không được lưu vào tệp; dùng Hoàn tác để quay lại.")))
        self.table = table([tr("Lúc"), tr("Slide"), tr("Thao tác")], [(t.strftime("%H:%M:%S"), i + 1, text) for t, i, text in changes])
        self.table.itemDoubleClicked.connect(lambda it: tab.go_to(changes[it.row()][1]))
        lay.addWidget(self.table, 1)
        if not changes:
            lay.addWidget(QLabel(tr("Chưa có thay đổi nào được ghi lại.")))
        lay.addWidget(buttons(self, close_only=True))


class CompareDialog(QDialog):
    """Differences between this presentation and another one, slide against slide."""

    def __init__(self, other: Any, name: str, tab: Any) -> None:
        super().__init__(tab)
        self.tab, self.other = tab, other
        self.setWindowTitle(tr("So sánh với {name}", name=name))
        self.resize(900, 560)
        self.items = tab.ctl.review.differences(other)
        self.r2 = SlideRenderer(other.prs)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(tr("{n} khác biệt", n=len(self.items)) if self.items else tr("Hai bản trình chiếu giống nhau.")))
        pics = QHBoxLayout()
        self.left, self.right = QLabel(), QLabel()
        for title, w in ((tr("Bản đang mở"), self.left), (name, self.right)):
            v = QVBoxLayout()
            v.addWidget(QLabel(title))
            w.setFixedSize(420, 237)
            w.setAlignment(Qt.AlignmentFlag.AlignCenter)
            v.addWidget(w)
            pics.addLayout(v)
        lay.addLayout(pics)
        self.list = QListWidget()
        for a, b, text in self.items:
            self.list.addItem(f"{a + 1 if a is not None else '-'} | {b + 1 if b is not None else '-'}   {text}")
        self.list.currentRowChanged.connect(self._show)
        self.list.itemDoubleClicked.connect(lambda _i: self._go())
        lay.addWidget(self.list, 1)
        lay.addWidget(buttons(self, close_only=True))
        if self.items:
            self.list.setCurrentRow(0)

    def _go(self) -> None:
        a = self.items[self.list.currentRow()][0]
        if a is not None:
            self.tab.go_to(a)

    def _show(self, i: int) -> None:
        a, b, _t = self.items[i]
        for lab, k, doc, r in ((self.left, a, self.tab.doc, self.tab.renderer), (self.right, b, self.other, self.r2)):
            if k is None:
                lab.setText(tr("(không có)"))
            else:
                pm = QPixmap.fromImage(r.render_image(doc.slides[k], 840))
                lab.setPixmap(pm.scaled(lab.size(), Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))


class PasswordDialog(QDialog):
    def __init__(self, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Bảo vệ bản trình chiếu"))
        f = QFormLayout(self)
        self.a, self.b = QLineEdit(), QLineEdit()
        for w in (self.a, self.b):
            w.setEchoMode(QLineEdit.EchoMode.Password)
        f.addRow(hint(tr("Ai cũng mở và xem được; muốn sửa phải nhập mật khẩu. Đây không phải mã hóa: nội dung tệp vẫn đọc được bằng phần mềm khác.")))
        f.addRow(tr("Mật khẩu:"), self.a)
        f.addRow(tr("Nhập lại:"), self.b)
        self.warn = hint("")
        f.addRow(self.warn)
        f.addRow(buttons(self))

    def accept(self) -> None:
        if not self.a.text():
            self.warn.setText(tr("Hãy nhập mật khẩu"))
        elif self.a.text() != self.b.text():
            self.warn.setText(tr("Hai lần nhập chưa khớp"))
        else:
            super().accept()

    def password(self) -> str:
        return self.a.text()


class SecurityDialog(QDialog):
    def __init__(self, tab: Any) -> None:
        super().__init__(tab)
        self.tab = tab
        self.setWindowTitle(tr("Kiểm tra tài liệu"))
        self.resize(560, 420)
        lay = QVBoxLayout(self)
        lay.addWidget(hint(tr("Những thông tin có thể cần xem lại trước khi gửi tệp cho người khác.")))
        self.table = table([tr("Mục"), tr("Kết quả"), ""], [])
        lay.addWidget(self.table, 1)
        lay.addWidget(buttons(self, close_only=True))
        self.fill()

    def fill(self) -> None:
        from PySide6.QtWidgets import QTableWidgetItem

        rows = self.tab.ctl.protect.report()
        self.table.setRowCount(len(rows))
        for i, (what, found, key) in enumerate(rows):
            self.table.setItem(i, 0, QTableWidgetItem(what))
            self.table.setItem(i, 1, QTableWidgetItem(found))
            self.table.removeCellWidget(i, 2)
            if key and not self.tab.read_only:
                b = QPushButton(tr("Xóa"))
                b.clicked.connect(lambda _c=False, key=key, what=what: self._clean(key, what))
                self.table.setCellWidget(i, 2, b)
        self.table.resizeColumnsToContents()

    def _clean(self, key: str, what: str) -> None:
        if self.tab.ask(tr("Kiểm tra tài liệu"), tr("Xóa \"{what}\" khỏi bản trình chiếu?", what=what)):
            self.tab.ctl.protect.clean(key)
            self.fill()
