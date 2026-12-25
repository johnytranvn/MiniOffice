"""Application settings: general, LibreOffice, AI, modules and data."""
from __future__ import annotations

import copy
import sys

from PySide6.QtCore import QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from minioffice.core.config import AppConfig, load_api_key, load_config, save_api_key, save_config
from minioffice.core.paths import app_data_dir, backup_dir
from minioffice.modules import MODULES
from minioffice.office_compatibility import conversion_manager as cm

from minioffice.i18n import tr


def confirm_open_url(parent: QWidget, url: str) -> None:
    """URLs are never opened without explicit confirmation."""
    if QMessageBox.question(parent, tr('Mở liên kết'), tr('Mở trang web sau trong trình duyệt?\n\n{url}', url=url)) == \
            QMessageBox.StandardButton.Yes:
        QDesktopServices.openUrl(QUrl(url))


class SettingsDialog(QDialog):
    def __init__(self, parent: QWidget | None = None, initial_tab: str = "") -> None:
        super().__init__(parent)
        self.setWindowTitle(tr('Cài đặt MiniOffice'))
        self.resize(620, 480)
        self.cfg: AppConfig = copy.deepcopy(load_config())
        lay = QVBoxLayout(self)
        self.tabs = QTabWidget()
        lay.addWidget(self.tabs)
        self.tabs.addTab(self._general(), tr('Chung'))
        self.tabs.addTab(self._libreoffice(), "LibreOffice")
        self.tabs.addTab(self._ai(), tr('Trợ lý AI'))
        self.tabs.addTab(self._modules(), tr('Phân hệ'))
        self.tabs.addTab(self._data(), tr('Dữ liệu'))
        if initial_tab == "ai":
            self.tabs.setCurrentIndex(2)
        elif initial_tab == "modules":
            self.tabs.setCurrentIndex(3)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel)
        bb.button(QDialogButtonBox.StandardButton.Save).setText(tr('Lưu'))
        bb.button(QDialogButtonBox.StandardButton.Cancel).setText(tr('Hủy'))
        bb.accepted.connect(self._save)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    # ------------------------------------------------------------- tabs
    def _general(self) -> QWidget:
        w = QWidget()
        f = QFormLayout(w)
        self.theme = QComboBox()
        self.theme.addItem(tr('Sáng'), "light")
        self.theme.addItem(tr('Tối'), "dark")
        self.theme.setCurrentIndex(0 if self.cfg.theme == "light" else 1)
        f.addRow(tr('Giao diện:'), self.theme)
        from minioffice.i18n import LANGUAGES

        self.language = QComboBox()
        for code, name in LANGUAGES.items():
            self.language.addItem(name, code)
        self.language.setCurrentIndex(max(0, self.language.findData(self.cfg.language)))
        f.addRow(tr('Ngôn ngữ / Language:'), self.language)
        self.max_recent = QSpinBox()
        self.max_recent.setRange(5, 200)
        self.max_recent.setValue(self.cfg.max_recent)
        f.addRow(tr('Số tài liệu gần đây:'), self.max_recent)
        self.backup = QCheckBox(tr('Tạo bản sao lưu trước khi ghi đè tài liệu'))
        self.backup.setChecked(self.cfg.backup_before_overwrite)
        f.addRow(self.backup)
        self.keep = QSpinBox()
        self.keep.setRange(1, 100)
        self.keep.setValue(self.cfg.backups_to_keep)
        f.addRow(tr('Số bản sao lưu giữ lại mỗi file:'), self.keep)
        self.large = QSpinBox()
        self.large.setRange(5, 2000)
        self.large.setSuffix(" MB")
        self.large.setValue(self.cfg.large_file_warning_mb)
        f.addRow(tr('Cảnh báo file lớn từ:'), self.large)
        return w

    def _libreoffice(self) -> QWidget:
        w = QWidget()
        v = QVBoxLayout(w)
        v.addWidget(QLabel(
            tr('LibreOffice là thành phần <b>tùy chọn</b>, dùng để mở/lưu định dạng cũ (DOC, RTF, XLS, PPT) và xuất PDF trình chiếu chất lượng cao. DOCX, XLSX, XLSM, PPTX, CSV, TXT, PDF hoạt động không cần LibreOffice.')))
        row = QHBoxLayout()
        self.lo_path = QLineEdit(self.cfg.libreoffice_path)
        self.lo_path.setPlaceholderText(tr('Tự động nhận diện'))
        browse = QPushButton(tr('Chọn...'))
        browse.clicked.connect(self._browse_lo)
        detect = QPushButton(tr('Kiểm tra'))
        detect.clicked.connect(self._detect_lo)
        row.addWidget(self.lo_path)
        row.addWidget(browse)
        row.addWidget(detect)
        v.addLayout(row)
        self.lo_status = QLabel()
        self.lo_status.setWordWrap(True)
        v.addWidget(self.lo_status)
        dl = QPushButton(tr('Hướng dẫn tải LibreOffice...'))
        dl.clicked.connect(lambda: confirm_open_url(self, cm.LIBREOFFICE_DOWNLOAD_URL))
        v.addWidget(dl)
        v.addStretch()
        self._show_lo_status(cm.find_libreoffice())
        return w

    def _ai(self) -> QWidget:
        w = QWidget()
        v = QVBoxLayout(w)
        note = QLabel(
            tr('<b>Quyền riêng tư:</b> AI tắt theo mặc định. Khi bật, MiniOffice <u>chỉ</u> gửi đoạn văn bản bạn chủ động chọn gửi tới endpoint bạn cấu hình. Không có dữ liệu nào được gửi tự động. API key được lưu mã hóa (Windows DPAPI) và không bao giờ ghi vào log.'))
        note.setWordWrap(True)
        v.addWidget(note)
        f = QFormLayout()
        ai = self.cfg.ai
        self.ai_enabled = QCheckBox(tr('Bật Trợ lý AI'))
        self.ai_enabled.setChecked(ai.enabled)
        f.addRow(self.ai_enabled)
        self.ai_endpoint = QLineEdit(ai.endpoint)
        f.addRow(tr('API endpoint (tương thích OpenAI):'), self.ai_endpoint)
        self.ai_model = QLineEdit(ai.model)
        f.addRow("Model:", self.ai_model)
        self.ai_key = QLineEdit(load_api_key())
        self.ai_key.setEchoMode(QLineEdit.EchoMode.Password)
        self.ai_key.setPlaceholderText(tr('sk-... (để trống nếu máy chủ cục bộ không cần)'))
        f.addRow("API key:", self.ai_key)
        self.ai_timeout = QSpinBox()
        self.ai_timeout.setRange(5, 600)
        self.ai_timeout.setSuffix(tr(' giây'))
        self.ai_timeout.setValue(ai.timeout_s)
        f.addRow(tr('Thời gian chờ:'), self.ai_timeout)
        self.ai_max = QSpinBox()
        self.ai_max.setRange(500, 500_000)
        self.ai_max.setSingleStep(1000)
        self.ai_max.setValue(ai.max_chars)
        f.addRow(tr('Giới hạn ký tự gửi đi:'), self.ai_max)
        v.addLayout(f)
        test = QPushButton(tr('Kiểm tra kết nối'))
        test.clicked.connect(self._test_ai)
        v.addWidget(test)
        v.addStretch()
        return w

    def _modules(self) -> QWidget:
        w = QWidget()
        v = QVBoxLayout(w)
        v.addWidget(QLabel(tr('Các phân hệ chỉ được nạp khi bạn mở chúng (giảm thời gian khởi động và RAM).')))
        t = QTableWidget(0, 3)
        t.setHorizontalHeaderLabels([tr('Phân hệ'), tr('Trạng thái'), tr('Ghi chú')])
        t.verticalHeader().hide()
        t.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        lo = cm.libreoffice_available()
        rows = []
        for key, (mod, _cls, title) in MODULES.items():
            loaded = mod in sys.modules
            note = {"writer": "DOCX, TXT, HTML" + (", DOC, RTF" if lo else tr(' (DOC/RTF cần LibreOffice)')),
                    "sheet": "XLSX, XLSM, CSV, XLS", "slides": "PPTX" + (", PPT" if lo else tr(' (PPT cần LibreOffice)')),
                    "pdf": tr('Xem, sửa, nhận xét, biểu mẫu, bảo mật, chuyển đổi')}[key]
            rows.append((title, tr('Đã nạp') if loaded else tr('Chưa nạp'), note))
        rows.append(("MiniAI", tr('Bật') if self.cfg.ai.enabled else tr('Tắt'), tr('Tùy chọn, cần endpoint AI')))
        rows.append(("LibreOffice", tr('Có') if lo else tr('Không có'), tr('Bộ chuyển đổi tùy chọn')))
        for r in rows:
            i = t.rowCount()
            t.insertRow(i)
            for c, val in enumerate(r):
                t.setItem(i, c, QTableWidgetItem(val))
        t.resizeColumnsToContents()
        v.addWidget(t)
        return w

    def _data(self) -> QWidget:
        w = QWidget()
        v = QVBoxLayout(w)
        v.addWidget(QLabel(tr('Thư mục dữ liệu: {v}', v=app_data_dir())))
        v.addWidget(QLabel(tr('Thư mục sao lưu: {v}', v=backup_dir())))
        b1 = QPushButton(tr('Mở thư mục sao lưu'))
        b1.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(str(backup_dir()))))
        v.addWidget(b1)
        b2 = QPushButton(tr('Xóa lịch sử tài liệu gần đây'))
        b2.clicked.connect(self._clear_recent)
        v.addWidget(b2)
        v.addStretch()
        return w

    # ---------------------------------------------------------- actions
    def _browse_lo(self) -> None:
        flt = "soffice.exe (soffice.exe)" if sys.platform == "win32" else "soffice (*)"
        path, _ = QFileDialog.getOpenFileName(self, tr('Chọn soffice'), "", flt)
        if path:
            self.lo_path.setText(path)

    def _detect_lo(self) -> None:
        from pathlib import Path

        p = self.lo_path.text().strip()
        if p:
            self._show_lo_status(Path(p) if Path(p).is_file() else None)
        else:
            self._show_lo_status(cm.find_libreoffice(refresh=True))

    def _show_lo_status(self, path) -> None:
        if path:
            self.lo_status.setText(tr('✔ Đã tìm thấy LibreOffice: {path}', path=path))
        else:
            self.lo_status.setText(tr('✖ Chưa tìm thấy LibreOffice. Các định dạng hiện đại vẫn hoạt động bình thường.'))

    def _test_ai(self) -> None:
        from minioffice.modules.ai.client import AIError, ChatMessage, chat

        if not self.ai_enabled.isChecked():
            QMessageBox.information(self, "AI", tr('Hãy bật Trợ lý AI trước khi kiểm tra.'))
            return
        try:
            reply = chat([ChatMessage("user", tr('Trả lời đúng một từ: OK'))], endpoint=self.ai_endpoint.text(),
                         model=self.ai_model.text(), api_key=self.ai_key.text().strip(), timeout=20, max_tokens=5,
                         require_enabled=False)
            QMessageBox.information(self, "AI", tr('Kết nối thành công. Phản hồi: {v}', v=reply[:100]))
        except AIError as exc:
            QMessageBox.warning(self, "AI", str(exc))

    def _clear_recent(self) -> None:
        from minioffice.services.recent_files import clear_recent

        clear_recent()
        QMessageBox.information(self, "MiniOffice", tr('Đã xóa lịch sử (trừ mục đã ghim).'))

    def _save(self) -> None:
        from minioffice.modules.ai.client import AIError, validate_endpoint

        c = self.cfg
        c.theme = self.theme.currentData()
        self.language_changed = c.language != self.language.currentData()
        c.language = self.language.currentData()
        c.max_recent = self.max_recent.value()
        c.backup_before_overwrite = self.backup.isChecked()
        c.backups_to_keep = self.keep.value()
        c.large_file_warning_mb = self.large.value()
        c.libreoffice_path = self.lo_path.text().strip()
        if self.ai_enabled.isChecked():
            try:
                validate_endpoint(self.ai_endpoint.text())
            except AIError as exc:
                QMessageBox.warning(self, "AI", str(exc))
                self.tabs.setCurrentIndex(2)
                return
        c.ai.enabled = self.ai_enabled.isChecked()
        c.ai.endpoint = self.ai_endpoint.text().strip()
        c.ai.model = self.ai_model.text().strip()
        c.ai.timeout_s = self.ai_timeout.value()
        c.ai.max_chars = self.ai_max.value()
        save_config(c)
        save_api_key(self.ai_key.text().strip())
        cm.find_libreoffice(refresh=True)
        self.accept()
