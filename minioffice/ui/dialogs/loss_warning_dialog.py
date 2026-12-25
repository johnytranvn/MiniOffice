"""Pre-save warning when saving may lose or simplify content."""
from __future__ import annotations

from PySide6.QtWidgets import QDialog, QDialogButtonBox, QLabel, QPlainTextEdit, QPushButton, QVBoxLayout, QWidget

from minioffice.office_compatibility.loss_warning import LossWarning

from minioffice.i18n import tr


class LossWarningDialog(QDialog):
    def __init__(self, warning: LossWarning, overwriting_original: bool, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr('Cảnh báo trước khi lưu'))
        self.setMinimumWidth(520)
        self._choice = "cancel"
        lay = QVBoxLayout(self)
        head = QLabel(tr('<b>Lưu dưới dạng {v} có thể làm thay đổi tài liệu.</b>', v=warning.target.value.upper()))
        head.setWordWrap(True)
        lay.addWidget(head)
        body = QPlainTextEdit(warning.as_text())
        body.setReadOnly(True)
        body.setMinimumHeight(160)
        lay.addWidget(body)
        hint = QLabel(
            tr('Khuyến nghị: chọn <b>Lưu bản sao</b> để giữ nguyên file gốc.') if overwriting_original
            else tr('Bạn có thể tiếp tục hoặc chọn định dạng khác.')
        )
        hint.setWordWrap(True)
        lay.addWidget(hint)
        bb = QDialogButtonBox()
        copy_btn = QPushButton(tr('Lưu bản sao...'))
        save_btn = QPushButton(tr('Vẫn lưu') if overwriting_original else tr('Lưu'))
        cancel_btn = QPushButton(tr('Hủy'))
        bb.addButton(copy_btn, QDialogButtonBox.ButtonRole.ActionRole)
        bb.addButton(save_btn, QDialogButtonBox.ButtonRole.AcceptRole)
        bb.addButton(cancel_btn, QDialogButtonBox.ButtonRole.RejectRole)
        if overwriting_original:
            copy_btn.setDefault(True)
        else:
            save_btn.setDefault(True)
        copy_btn.clicked.connect(lambda: self._set("copy"))
        save_btn.clicked.connect(lambda: self._set("save"))
        cancel_btn.clicked.connect(lambda: self._set("cancel"))
        lay.addWidget(bb)

    def _set(self, choice: str) -> None:
        self._choice = choice
        self.accept() if choice != "cancel" else self.reject()

    def exec_choice(self) -> str:
        self.exec()
        return self._choice
