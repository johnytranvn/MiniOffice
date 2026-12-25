"""Small dialogs: links, notes, stamps, settings and the optional parts."""
from __future__ import annotations

from datetime import datetime
from typing import Any

from PySide6.QtWidgets import QCheckBox, QDialog, QFileDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit, QMessageBox, QPlainTextEdit, QPushButton, QRadioButton, QSpinBox, QVBoxLayout, QWidget

from minioffice.i18n import tr
from minioffice.modules.pdf import engines, ocr, outline
from minioffice.modules.sheet.dialogs.common import ColorButton, buttons, combo, hint


class LinkDialog(QDialog):
    def __init__(self, page_count: int, url: str = "", page: int = -1, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Liên kết##one"))
        self.setMinimumWidth(420)
        v = QVBoxLayout(self)
        self.web = QRadioButton(tr("Địa chỉ web hoặc email:"))
        self.url = QLineEdit(url)
        self.url.setPlaceholderText("https://")
        self.inside = QRadioButton(tr("Tới trang trong tài liệu:"))
        self.page = QSpinBox()
        self.page.setRange(1, page_count)
        self.page.setValue(max(1, page + 1))
        for w in (self.web, self.url, self.inside, self.page):
            v.addWidget(w)
        (self.inside if page >= 0 and not url else self.web).setChecked(True)
        self.url.textEdited.connect(lambda _t: self.web.setChecked(True))
        self.page.valueChanged.connect(lambda _v: self.inside.setChecked(True))
        v.addWidget(buttons(self))

    def values(self) -> tuple[str, int | None]:
        return (outline.clean_url(self.url.text()), None) if self.web.isChecked() else ("", self.page.value() - 1)

    def accept(self) -> None:
        if self.web.isChecked() and not outline.clean_url(self.url.text()):
            QMessageBox.warning(self, self.windowTitle(), tr("Địa chỉ liên kết không hợp lệ"))
            return
        super().accept()


class NoteDialog(QDialog):
    def __init__(self, title: str, text: str, hint_text: str = "", read_only: bool = False, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(title)
        self.resize(420, 240)
        v = QVBoxLayout(self)
        if hint_text:
            v.addWidget(hint(hint_text))
        self.edit = QPlainTextEdit(text)
        self.edit.setReadOnly(read_only)
        v.addWidget(self.edit, 1)
        v.addWidget(buttons(self, close_only=read_only))
        self.edit.setFocus()

    def text(self) -> str:
        return self.edit.toPlainText().strip()


class StampDialog(QDialog):
    def __init__(self, author: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Con dấu tự soạn"))
        f = QFormLayout(self)
        self.main = QLineEdit(tr("ĐÃ NHẬN"))
        self.sub = QLineEdit(f"{author} - {datetime.now():%d/%m/%Y %H:%M}")
        self.color = ColorButton("C5221F")
        f.addRow(tr("Chữ:"), self.main)
        f.addRow(tr("Dòng nhỏ:"), self.sub)
        f.addRow(tr("Màu:"), self.color)
        f.addRow(buttons(self))

    def values(self) -> dict[str, Any]:
        return {"text": self.main.text().strip(), "color": self.color.rgb or "C5221F", "sub": self.sub.text().strip()}


class SettingsDialog(QDialog):
    """Settings of the PDF module and its optional parts."""

    def __init__(self, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Cài đặt MiniPDF"))
        self.setMinimumWidth(520)
        f = QFormLayout(self)
        self.author = QLineEdit(engines.setting("author", ""))
        self.author.setPlaceholderText(tab.user_name())
        f.addRow(tr("Tên người nhận xét:"), self.author)
        row = QWidget()
        h = QHBoxLayout(row)
        h.setContentsMargins(0, 0, 0, 0)
        self.tesseract = QLineEdit(engines.setting("tesseract_path", ""))
        self.tesseract.setPlaceholderText(str(ocr.program() or tr("Tự tìm")))
        b = QPushButton(tr("Chọn..."))
        b.clicked.connect(self._pick)
        h.addWidget(self.tesseract, 1)
        h.addWidget(b)
        f.addRow(tr("Tesseract OCR:"), row)
        self.lang = QLineEdit(engines.setting("ocr_lang", "vie+eng"))
        f.addRow(tr("Ngôn ngữ OCR:"), self.lang)
        self.office = combo({"own": tr("Bộ dàn trang của MiniOffice"), "libreoffice": tr("LibreOffice, nếu máy có")}, engines.setting("office_engine", "own"))
        f.addRow(tr("Office sang PDF bằng:"), self.office)
        f.addRow(buttons(self, tr("Lưu")))

    def _pick(self) -> None:
        p = QFileDialog.getOpenFileName(self, "Tesseract OCR", self.tesseract.text())[0]
        if p:
            self.tesseract.setText(p)

    def apply(self) -> None:
        engines.put_setting("author", self.author.text().strip())
        engines.put_setting("tesseract_path", self.tesseract.text().strip())
        engines.put_setting("ocr_lang", self.lang.text().strip() or "vie+eng")
        engines.put_setting("office_engine", self.office.currentData())


class PartsDialog(QDialog):
    """The optional parts: what they do, whether they are there, and a switch for each."""

    def __init__(self, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Quản lý tiện ích"))
        self.setMinimumWidth(560)
        v = QVBoxLayout(self)
        v.addWidget(hint(tr("Đây là các phần có sẵn của MiniPDF, bật hoặc tắt được. MiniOffice không tải và không chạy mã bên ngoài.")))
        self.boxes: dict[str, QCheckBox] = {}
        for key, part in engines.PARTS.items():
            b = self.boxes[key] = QCheckBox(part.name)
            b.setChecked(engines.enabled(key))
            b.toggled.connect(lambda on, key=key: engines.enable(key, on))
            v.addSpacing(6)
            v.addWidget(b)
            where = part.found()
            lab = QLabel(part.what + "\n" + (tr("Đã có: {where}", where=where) if where else tr("Chưa có trên máy hoặc chưa bật")) + "\n" + tr("Giấy phép: {x}", x=part.license))
            lab.setWordWrap(True)
            lab.setObjectName("Muted")
            lab.setContentsMargins(24, 0, 0, 0)
            v.addWidget(lab)
        b = QPushButton(tr("Cài đặt..."))
        b.clicked.connect(tab.ctl.file.settings)
        row = QHBoxLayout()
        row.addWidget(b)
        row.addStretch(1)
        row.addWidget(buttons(self, close_only=True))
        v.addLayout(row)
