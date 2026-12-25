"""MiniAI side panel. Sends text only when the user clicks "Gửi", after showing what will be sent."""
from __future__ import annotations

from PySide6.QtCore import Signal
from PySide6.QtWidgets import (
    QComboBox,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from minioffice.core.config import load_config
from minioffice.modules.ai.client import AIError, ChatMessage, chat
from minioffice.modules.ai.prompts import ACTIONS, SYSTEM, build_prompt

from minioffice.i18n import tr

DEFAULT_ACTION = {"writer": "summarize", "sheet": "analyze", "slides": "slides", "pdf": "summarize"}


class AIPanel(QWidget):
    settingsRequested = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.doc = None
        self.setMinimumWidth(300)
        lay = QVBoxLayout(self)
        self.state = QLabel()
        self.state.setWordWrap(True)
        lay.addWidget(self.state)
        self.settings_btn = QPushButton(tr('Mở cài đặt AI...'))
        self.settings_btn.clicked.connect(self.settingsRequested.emit)
        lay.addWidget(self.settings_btn)
        self.action = QComboBox()
        for key, (label, _instr) in ACTIONS.items():
            self.action.addItem(label, key)
        lay.addWidget(QLabel(tr('Tác vụ:')))
        lay.addWidget(self.action)
        lay.addWidget(QLabel(tr('Yêu cầu thêm (tùy chọn):')))
        self.question = QPlainTextEdit()
        self.question.setMaximumHeight(70)
        self.question.setPlaceholderText(tr('Ví dụ: viết ngắn gọn hơn, công thức tính tổng theo điều kiện...'))
        lay.addWidget(self.question)
        row = QHBoxLayout()
        self.take_btn = QPushButton(tr('Lấy nội dung từ tài liệu'))
        self.take_btn.setToolTip(tr('Lấy phần đang chọn (hoặc toàn bộ tài liệu) vào ô bên dưới. Chưa gửi đi đâu cả.'))
        self.take_btn.clicked.connect(self.take_context)
        row.addWidget(self.take_btn)
        lay.addLayout(row)
        lay.addWidget(QLabel(tr('Nội dung sẽ gửi (bạn có thể sửa/xóa bớt):')))
        self.context = QPlainTextEdit()
        lay.addWidget(self.context, 1)
        self.send_btn = QPushButton(tr('Gửi tới AI'))
        self.send_btn.setObjectName("Primary")
        self.send_btn.clicked.connect(self.send)
        lay.addWidget(self.send_btn)
        lay.addWidget(QLabel(tr('Kết quả:')))
        self.result = QPlainTextEdit()
        self.result.setReadOnly(False)
        lay.addWidget(self.result, 1)
        self.insert_btn = QPushButton(tr('Chèn kết quả vào tài liệu'))
        self.insert_btn.clicked.connect(self.insert)
        lay.addWidget(self.insert_btn)
        self._busy = False
        self.refresh_state()

    def refresh_state(self) -> None:
        cfg = load_config().ai
        if cfg.enabled:
            self.state.setText(tr('<b>AI đang bật</b> · {model}<br><small>Chỉ nội dung trong ô "Nội dung sẽ gửi" được gửi, và chỉ khi bạn nhấn Gửi.</small>', model=cfg.model))
        else:
            self.state.setText(tr('<b>Trợ lý AI đang tắt.</b><br>Không có dữ liệu nào được gửi ra ngoài. Bật và cấu hình endpoint trong Cài đặt > Trợ lý AI nếu muốn dùng.'))
        self.send_btn.setEnabled(cfg.enabled and not self._busy)

    def set_document(self, doc) -> None:
        self.doc = doc
        if doc is not None:
            key = DEFAULT_ACTION.get(doc.module_key)
            i = self.action.findData(key)
            if i >= 0:
                self.action.setCurrentIndex(i)
        self.take_btn.setEnabled(doc is not None)
        self.insert_btn.setEnabled(doc is not None and doc.module_key != "pdf")

    def preset(self, action: str) -> None:
        """Select *action* and copy the document's selection/text into the box (nothing is sent)."""
        i = self.action.findData(action)
        if i >= 0:
            self.action.setCurrentIndex(i)
        if self.doc is not None and action != "generate":
            self.take_context()

    def take_context(self) -> None:
        if self.doc is None:
            return
        text = self.doc.ai_context_text()
        limit = load_config().ai.max_chars
        if len(text) > limit:
            text = text[:limit]
            QMessageBox.information(self, "AI", tr('Nội dung dài, chỉ lấy {limit:,} ký tự đầu (chỉnh trong Cài đặt).', limit=limit))
        self.context.setPlainText(text)

    def send(self) -> None:
        cfg = load_config().ai
        if not cfg.enabled:
            self.refresh_state()
            return
        content = self.context.toPlainText().strip()
        question = self.question.toPlainText().strip()
        action = self.action.currentData()
        if not content and not question:
            QMessageBox.information(self, "AI", tr('Hãy lấy nội dung từ tài liệu hoặc nhập yêu cầu.'))
            return
        if len(content) > cfg.max_chars:
            content = content[: cfg.max_chars]
        host = cfg.endpoint.split("//", 1)[-1].split("/", 1)[0]
        if QMessageBox.question(self, tr('Xác nhận gửi'), tr('Gửi {v:,} ký tự tới {host}?', v=len(content), host=host)) \
                != QMessageBox.StandardButton.Yes:
            return
        messages = [ChatMessage("system", SYSTEM), ChatMessage("user", build_prompt(action, content, question))]
        self._busy = True
        self.send_btn.setEnabled(False)
        self.result.setPlainText(tr('Đang chờ phản hồi...'))
        from minioffice.ui.workers import run_task

        def done(text: str) -> None:
            self._busy = False
            self.refresh_state()
            self.result.setPlainText(text)

        def failed(exc: Exception) -> None:
            self._busy = False
            self.refresh_state()
            self.result.setPlainText("")
            QMessageBox.warning(self, "AI", str(exc) if isinstance(exc, AIError) else tr('Lỗi: {exc}', exc=exc))

        run_task(self, tr('Đang gửi tới AI...'), lambda: chat(messages), done, failed, show_after_ms=100000)

    def insert(self) -> None:
        text = self.result.toPlainText().strip()
        if not text or self.doc is None:
            return
        if not self.doc.ai_insert_text(text):
            QMessageBox.information(self, "AI", tr('Không chèn được vào vị trí hiện tại.'))
