"""Shows the compatibility report of the current document."""
from __future__ import annotations

from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QHeaderView,
    QLabel,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from minioffice.office_compatibility.compatibility_checker import HANDLING_LABEL, CompatibilityReport, capability_matrix
from minioffice.office_compatibility.format_detector import DocFormat

from minioffice.i18n import tr


def _yn(v: bool) -> str:
    return tr('Có') if v else tr('Không')


class CompatibilityDialog(QDialog):
    def __init__(self, report: CompatibilityReport | None, fmt: DocFormat, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr('Thông tin tương thích'))
        self.resize(640, 460)
        lay = QVBoxLayout(self)
        cap = capability_matrix().get(fmt)
        if cap:
            lay.addWidget(QLabel(
                tr('<b>Định dạng {v}</b> — Đọc: {v2} · Chỉnh sửa: {v3} · Lưu: {v_} · Bảo toàn: {v_2}', v=fmt.value.upper(), v2=_yn(cap.read), v3=_yn(cap.edit), v_=_yn(cap.save), v2_='đầy đủ' if cap.preserve == 'full' else 'một phần')
                + (tr('<br><i>Cần LibreOffice</i>') if cap.needs_libreoffice else "")
                + (f"<br>{cap.note}" if cap.note else "")))
        table = QTableWidget(0, 3)
        table.setHorizontalHeaderLabels([tr('Thành phần'), tr('Số lượng'), tr('Xử lý khi lưu')])
        table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        table.verticalHeader().hide()
        table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        if report:
            for f in report.features:
                r = table.rowCount()
                table.insertRow(r)
                table.setItem(r, 0, QTableWidgetItem(f.label))
                table.setItem(r, 1, QTableWidgetItem(str(f.count)))
                table.setItem(r, 2, QTableWidgetItem(HANDLING_LABEL[f.handling]))
        lay.addWidget(table)
        if report and report.notes:
            notes = QLabel("<br>".join("• " + n for n in report.notes))
            notes.setWordWrap(True)
            lay.addWidget(notes)
        lay.addWidget(QLabel(tr('<i>MiniOffice không tuyên bố tương thích 100% với Microsoft Office.</i>')))
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        bb.rejected.connect(self.reject)
        bb.accepted.connect(self.accept)
        lay.addWidget(bb)
