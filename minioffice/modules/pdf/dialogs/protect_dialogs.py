"""Dialogs of the Protect tab."""
from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtWidgets import QCheckBox, QDialog, QFileDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit, QPlainTextEdit, QPushButton, QSpinBox, QVBoxLayout, QWidget

from minioffice.i18n import tr
from minioffice.modules.pdf import security, signatures
from minioffice.modules.pdf.dialogs.page_dialogs import PageDialog, PictureRow
from minioffice.modules.pdf.pdf_io import PERMISSIONS, PdfError, Security
from minioffice.modules.sheet.dialogs.common import buttons, hint

ALLOWED = {"print": tr("In"), "copy": tr("Sao chép chữ và hình ảnh"), "modify": tr("Sửa nội dung"), "annotate": tr("Thêm nhận xét"), "form": tr("Điền biểu mẫu"), "assemble": tr("Chèn, xóa, xoay trang")}


def secret(text: str = "") -> QLineEdit:
    e = QLineEdit(text)
    e.setEchoMode(QLineEdit.EchoMode.Password)
    return e


class PasswordDialog(PageDialog):
    """Ask for a password; with *twice* it is a new one."""

    def __init__(self, title: str, text: str, twice: bool, parent: QWidget | None = None) -> None:
        super().__init__(title, parent)
        lab = QLabel(text)
        lab.setWordWrap(True)
        self.lay.insertWidget(0, lab)
        self.a, self.b, self.twice = secret(), secret(), twice
        self.form.addRow(tr("Mật khẩu:"), self.a)
        if twice:
            self.form.addRow(tr("Nhập lại:"), self.b)
            self.lay.addWidget(hint(tr("Hãy ghi nhớ mật khẩu: không có cách nào lấy lại.")))
        self.finish()

    def password(self) -> str:
        return self.a.text()

    def check(self) -> None:
        if not self.a.text():
            raise PdfError(tr("Chưa nhập mật khẩu"))
        if self.twice and self.a.text() != self.b.text():
            raise PdfError(tr("Hai mật khẩu không giống nhau"))


class EncryptDialog(PageDialog):
    def __init__(self, s: Security, parent: QWidget | None = None) -> None:
        super().__init__(tr("Mã hóa và quyền"), parent)
        self.user, self.owner = secret(s.user_pw), secret(s.owner_pw)
        self.form.addRow(tr("Mật khẩu mở tài liệu:"), self.user)
        self.form.addRow(tr("Mật khẩu chủ sở hữu:"), self.owner)
        show = QCheckBox(tr("Hiện mật khẩu"))
        show.toggled.connect(lambda on: [e.setEchoMode(QLineEdit.EchoMode.Normal if on else QLineEdit.EchoMode.Password) for e in (self.user, self.owner)])
        self.form.addRow("", show)
        self.lay.addWidget(QLabel(tr("Người mở không có mật khẩu chủ sở hữu được:")))
        self.boxes = {}
        for k, t in ALLOWED.items():
            self.boxes[k] = QCheckBox(t)
            self.boxes[k].setChecked(not s.encrypted or bool(s.permissions & PERMISSIONS[k]))
            self.lay.addWidget(self.boxes[k])
        self.lay.addWidget(hint(tr("Mã hóa AES-256. Giới hạn quyền chỉ có tác dụng với phần mềm tôn trọng chúng; muốn giữ kín nội dung, hãy đặt mật khẩu mở. Quên mật khẩu thì không lấy lại được.")))
        self.finish()

    def values(self) -> tuple[str, str, list[str]]:
        return self.user.text(), self.owner.text(), [k for k, b in self.boxes.items() if b.isChecked()]

    def check(self) -> None:
        user, owner, allowed = self.values()
        if not user and not owner:
            raise PdfError(tr("Hãy nhập ít nhất một mật khẩu"))
        if len(allowed) < len(ALLOWED) and (not owner or owner == user):
            raise PdfError(tr("Để giới hạn quyền có tác dụng, cần mật khẩu chủ sở hữu khác mật khẩu mở"))


class CertificateDialog(PageDialog):
    def __init__(self, name: str, parent: QWidget | None = None) -> None:
        super().__init__(tr("Tạo chứng thư tự ký"), parent)
        self.name, self.email, self.org = QLineEdit(name), QLineEdit(), QLineEdit()
        self.a, self.b = secret(), secret()
        self.years = QSpinBox()
        self.years.setRange(1, 10)
        self.years.setValue(3)
        for t, w in ((tr("Họ tên:"), self.name), (tr("Email:"), self.email), (tr("Tổ chức:"), self.org), (tr("Mật khẩu:"), self.a), (tr("Nhập lại:"), self.b), (tr("Hiệu lực (năm):"), self.years)):
            self.form.addRow(t, w)
        self.lay.addWidget(hint(tr("Chứng thư tự ký cho biết tài liệu có bị sửa sau khi ký hay không, nhưng không phải chữ ký số do tổ chức chứng thực cấp và không có giá trị như chữ ký số công cộng.")))
        self.finish(tr("Tạo"))

    def values(self) -> dict[str, Any]:
        return {"name": self.name.text().strip(), "email": self.email.text().strip(), "organisation": self.org.text().strip(), "password": self.a.text(), "years": self.years.value()}

    def check(self) -> None:
        if not self.name.text().strip():
            raise PdfError(tr("Chưa nhập họ tên"))
        if len(self.a.text()) < 4:
            raise PdfError(tr("Mật khẩu cần ít nhất 4 ký tự"))
        if self.a.text() != self.b.text():
            raise PdfError(tr("Hai mật khẩu không giống nhau"))


class SignDialog(PageDialog):
    def __init__(self, path: str, parent: QWidget | None = None) -> None:
        super().__init__(tr("Ký số"), parent)
        row = QWidget()
        h = QHBoxLayout(row)
        h.setContentsMargins(0, 0, 0, 0)
        self.path = QLineEdit(path)
        b = QPushButton(tr("Chọn..."))
        b.clicked.connect(self._pick)
        h.addWidget(self.path, 1)
        h.addWidget(b)
        self.pw = secret()
        self.reason, self.location = QLineEdit(), QLineEdit()
        self.picture = PictureRow()
        for t, w in ((tr("Chứng thư (.p12, .pfx):"), row), (tr("Mật khẩu chứng thư:"), self.pw), (tr("Lý do ký:"), self.reason), (tr("Nơi ký:"), self.location), (tr("Ảnh chữ ký:"), self.picture)):
            self.form.addRow(t, w)
        self.lay.addWidget(hint(tr("Bản đã ký được lưu thành tệp mới. Chưa có chứng thư? Dùng Tạo chứng thư ở thẻ Bảo vệ. Chứng thư nằm trong USB token chưa dùng được.")))
        self.finish(tr("Ký..."))

    def _pick(self) -> None:
        p = QFileDialog.getOpenFileName(self, tr("Chọn chứng thư"), self.path.text(), tr("Chứng thư số") + " (*.p12 *.pfx)")[0]
        if p:
            self.path.setText(p)

    def values(self) -> dict[str, Any]:
        return {"path": self.path.text().strip(), "password": self.pw.text(), "reason": self.reason.text().strip(), "location": self.location.text().strip(), "image": self.picture.data()}

    def check(self) -> None:
        self.picture.data()
        try:
            raw = Path(self.path.text().strip()).read_bytes()
        except OSError as exc:
            raise PdfError(tr("Không đọc được tệp chứng thư")) from exc
        if not signatures.read_certificate(raw, self.pw.text()).valid_now:
            raise PdfError(tr("Chứng thư đã hết hạn hoặc chưa có hiệu lực"))


class VerifyDialog(QDialog):
    MARK = {"good": ("✓", "#1E8E3E"), "unknown": ("?", "#B06000"), "bad": ("✕", "#C5221F")}

    def __init__(self, got: list[signatures.Verdict], unsaved: bool, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Kiểm tra chữ ký"))
        self.setMinimumWidth(520)
        v = QVBoxLayout(self)
        if unsaved:
            v.addWidget(hint(tr("Kết quả là của tệp đã lưu; những thay đổi chưa lưu không được tính.")))
        for x in got:
            sign, color = self.MARK[x.state]
            head = QLabel(f"{sign} {x.summary}")
            head.setWordWrap(True)
            head.setStyleSheet(f"color: {color}; font-weight: 600;")
            v.addWidget(head)
            rows = [(tr("Người ký:"), x.signer), (tr("Cấp bởi:"), x.issuer), (tr("Lúc:"), x.when), (tr("Lý do:"), x.reason), (tr("Ô chữ ký:"), x.field)]
            f = QFormLayout()
            f.setContentsMargins(18, 0, 0, 8)
            for a, b in rows:
                if b:
                    f.addRow(a, QLabel(b))
            for n in x.notes:
                f.addRow(hint(n))
            v.addLayout(f)
        v.addWidget(hint(tr("Kiểm tra ngoại tuyến: chưa hỏi tổ chức cấp xem chứng thư đã bị thu hồi hay chưa.")))
        v.addWidget(buttons(self, close_only=True))


class FindMarkDialog(PageDialog):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(tr("Tìm và đánh dấu"), parent)
        self.words = QPlainTextEdit()
        self.words.setPlaceholderText(tr("Mỗi dòng một từ hoặc cụm từ"))
        self.words.setFixedHeight(90)
        self.lay.insertWidget(0, self.words)
        self.boxes = {k: QCheckBox(v[0]) for k, v in security.PATTERNS.items()}
        for b in self.boxes.values():
            self.lay.addWidget(b)
        self.case, self.whole = QCheckBox(tr("Phân biệt chữ hoa, chữ thường")), QCheckBox(tr("Khớp cả từ"))
        self.lay.addWidget(self.case)
        self.lay.addWidget(self.whole)
        self.lay.addWidget(hint(tr("Chỉ tìm được trong chữ, không tìm trong hình ảnh hay trang quét. Hãy xem lại các vùng đánh dấu trước khi xóa.")))
        self.finish(tr("Đánh dấu"))

    def values(self) -> tuple[list[tuple[str, bool]], bool, bool]:
        q = [(x.strip(), False) for x in self.words.toPlainText().splitlines() if x.strip()]
        return q + [(security.PATTERNS[k][1], True) for k, b in self.boxes.items() if b.isChecked()], self.case.isChecked(), self.whole.isChecked()

    def check(self) -> None:
        if not self.values()[0]:
            raise PdfError(tr("Hãy nhập chữ cần tìm hoặc chọn một loại"))


class CleanDialog(PageDialog):
    def __init__(self, info: dict[str, int], parent: QWidget | None = None) -> None:
        super().__init__(tr("Xóa thông tin ẩn"), parent)
        self.boxes = {}
        for k, t, on in (("metadata", tr("Siêu dữ liệu (tên tác giả, phần mềm, ngày giờ...)"), True), ("scripts", tr("Mã script và hành động tự chạy"), True), ("files", tr("Tệp đính kèm"), True),
                         ("bookmarks", tr("Dấu trang"), False), ("hidden_text", tr("Chữ ẩn (gồm cả lớp chữ OCR)"), False)):
            n = info.get(k, 0)
            b = self.boxes[k] = QCheckBox(f"{t}: {n}" if n else tr("{what}: không có", what=t))
            b.setChecked(on and bool(n))
            b.setEnabled(bool(n))
            self.lay.addWidget(b)
        self.finish(tr("Xóa"))

    def values(self) -> dict[str, bool]:
        return {k: b.isChecked() for k, b in self.boxes.items()}

    def check(self) -> None:
        if not any(self.values().values()):
            raise PdfError(tr("Chưa chọn mục nào"))
