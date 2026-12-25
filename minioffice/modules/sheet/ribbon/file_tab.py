"""Ribbon tab: File."""
from __future__ import annotations

from pathlib import Path

from PySide6.QtWidgets import QMenu

from minioffice.i18n import tr
from minioffice.modules.sheet.controllers.file_controller import DOWNLOADS
from minioffice.modules.sheet.ribbon.base import RibbonTab


class FileTab(RibbonTab):
    key = "file"

    def build(self, page) -> None:
        f = self.ctl.file
        g = page.group(tr("Tài liệu"))
        self.large(g, "file.new")
        self.large(g, "file.open")
        self.large(g, "file.recent", self._recent())
        g = page.group(tr("Lưu"))
        self.large(g, "file.save")
        self.large(g, "file.save_as")
        self.large(g, "file.download", self.menu(*((text, lambda e=e: f.download(e)) for e, text in DOWNLOADS.items())))
        g = page.group(tr("In và xuất"))
        for cid in ("file.print", "file.preview", "file.pdf"):
            self.large(g, cid)
        g = page.group(tr("Thông tin"))
        for cid in ("file.props", "file.settings"):
            self.large(g, cid)
        g = page.group(tr("Cửa sổ"))
        self.large(g, "file.close")

    def _recent(self) -> QMenu:
        m = QMenu(self.tab)

        def fill() -> None:
            m.clear()
            for path in self.ctl.file.recent():
                m.addAction(Path(path).name.replace("&", "&&"), lambda path=path: self.ctl.file.open_path(path)).setToolTip(path)
            if not m.actions():
                m.addAction(tr("(chưa có tài liệu nào)")).setEnabled(False)
            m.setToolTipsVisible(True)

        m.aboutToShow.connect(fill)
        return m
