"""Sheet protection and editable ranges."""
from __future__ import annotations

from PySide6.QtWidgets import QCheckBox, QDialog, QFormLayout, QLabel, QLineEdit, QPlainTextEdit, QVBoxLayout, QWidget

from minioffice.i18n import tr
from minioffice.modules.sheet.dialogs.common import buttons, hint

ALLOWED = {
    "selectLockedCells": tr("Chọn ô bị khóa"), "selectUnlockedCells": tr("Chọn ô không khóa"), "formatCells": tr("Định dạng ô"),
    "formatColumns": tr("Định dạng cột"), "formatRows": tr("Định dạng hàng"), "insertColumns": tr("Chèn cột"), "insertRows": tr("Chèn hàng"),
    "insertHyperlinks": tr("Chèn liên kết"), "deleteColumns": tr("Xóa cột"), "deleteRows": tr("Xóa hàng"), "sort": tr("Sắp xếp"),
    "autoFilter": tr("Dùng bộ lọc"), "objects": tr("Sửa đối tượng"), "scenarios": tr("Sửa kịch bản"),
}


class ProtectSheetDialog(QDialog):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Bảo vệ trang tính"))
        lay = QVBoxLayout(self)
        f = QFormLayout()
        self.p1, self.p2 = QLineEdit(), QLineEdit()
        for e in (self.p1, self.p2):
            e.setEchoMode(QLineEdit.EchoMode.Password)
        f.addRow(tr("Mật khẩu (có thể để trống):"), self.p1)
        f.addRow(tr("Nhập lại mật khẩu:"), self.p2)
        lay.addLayout(f)
        self.warn = QLabel()
        self.warn.setStyleSheet("color:#C0392B;")
        self.warn.hide()
        lay.addWidget(self.warn)
        lay.addWidget(QLabel(tr("Cho phép người dùng:")))
        self.boxes = {}
        for k, text in ALLOWED.items():
            b = QCheckBox(text)
            b.setChecked(k in ("selectLockedCells", "selectUnlockedCells"))
            self.boxes[k] = b
            lay.addWidget(b)
        lay.addWidget(hint(tr("Các quyền này được lưu vào tệp cho Excel. MiniSpreadsheet chặn mọi thay đổi với ô bị khóa. Mật khẩu chỉ chặn sửa, không mã hóa nội dung.")))
        lay.addWidget(buttons(self))

    def accept(self) -> None:
        if self.p1.text() != self.p2.text():
            self.warn.setText(tr("Hai mật khẩu không giống nhau."))
            self.warn.show()
            return
        super().accept()

    def password(self) -> str:
        return self.p1.text()

    def allowed(self) -> set[str]:
        return {k for k, b in self.boxes.items() if b.isChecked()}


class AllowRangesDialog(QDialog):
    def __init__(self, current: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Vùng được phép sửa"))
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(tr("Các vùng vẫn sửa được khi trang tính được bảo vệ (mỗi dòng một vùng):")))
        self.edit = QPlainTextEdit(current)
        lay.addWidget(self.edit)
        lay.addWidget(buttons(self))

    def ranges(self) -> list[str]:
        return self.edit.toPlainText().replace(",", "\n").replace(";", "\n").splitlines()
