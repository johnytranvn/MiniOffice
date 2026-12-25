"""Backups of a workbook and the differences between two workbooks."""
from __future__ import annotations

import datetime as _dt
from pathlib import Path
from typing import Any

from PySide6.QtWidgets import QDialog, QLabel, QPushButton, QVBoxLayout

from minioffice.i18n import tr
from minioffice.modules.sheet.dialogs.common import buttons, hint, table


class VersionsDialog(QDialog):
    def __init__(self, backups: list[tuple[str, float]], tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Lịch sử phiên bản"))
        self.resize(520, 340)
        self.backups, self.tab = [Path(p) for p, _t in backups], tab
        lay = QVBoxLayout(self)
        rows = []
        for p in self.backups:
            st = p.stat()
            rows.append((_dt.datetime.fromtimestamp(st.st_mtime).strftime("%d/%m/%Y %H:%M:%S"), f"{st.st_size / 1024:,.0f} KB", p.name))
        self.table = table([tr("Thời điểm"), tr("Kích thước"), tr("Bản sao lưu")], rows)
        self.table.selectRow(0)
        lay.addWidget(self.table)
        lay.addWidget(hint(tr("MiniOffice tự giữ bản cũ mỗi khi lưu đè. Mở một bản không làm thay đổi tệp hiện tại.")))
        b = buttons(self, tr("So sánh với bản hiện tại"))
        op = QPushButton(tr("Mở bản này"))
        op.clicked.connect(self._open)
        b.addButton(op, b.ButtonRole.ActionRole)
        lay.addWidget(b)

    def path(self) -> str:
        r = self.table.currentRow()
        return str(self.backups[r]) if r >= 0 else ""

    def _open(self) -> None:
        if self.path():
            self.reject()
            self.tab.ctl.file.open_path(self.path())


class DifferencesDialog(QDialog):
    def __init__(self, rows: list[tuple[str, str, str, str]], name: str, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("So sánh với {v}", v=name))
        self.resize(680, 420)
        self.rows, self.tab = rows, tab
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(tr("{n} chỗ khác nhau", n=len(rows)) if rows else tr("Hai bảng tính có cùng nội dung ô.")))
        self.table = table([tr("Trang tính"), tr("Ô"), tr("Bảng tính này"), name], rows)
        self.table.doubleClicked.connect(self._goto)
        lay.addWidget(self.table)
        lay.addWidget(hint(tr("So sánh giá trị và công thức, không so định dạng. Nhấp đúp để đi tới ô.")))
        lay.addWidget(buttons(self, close_only=True))

    def _goto(self, i: Any) -> None:
        sheet, cell, _a, _b = self.rows[i.row()]
        if cell and sheet in self.tab.doc.wb.sheetnames:
            from minioffice.modules.sheet.objects import quote

            self.tab.ctl.fml.goto_text(f"{quote(sheet)}!{cell}")
