"""Ribbon tab: File."""
from __future__ import annotations

from pathlib import Path

from PySide6.QtWidgets import QMenu

from minioffice.i18n import tr
from minioffice.modules.slides.ribbon.base import RibbonTab


class FileTab(RibbonTab):
    key = "file"

    def build(self, page) -> None:
        g = page.group(tr("Tệp"))
        self.large(g, "file.new")
        self.large(g, "file.open")
        recent = QMenu(self.tab)
        recent.aboutToShow.connect(lambda: self._recent(recent))
        self.large(g, "file.recent", recent)
        g = page.group(tr("Lưu"))
        self.large(g, "file.save")
        self.rows(g, ["file.save_as"], ["file.save_copy"])
        g = page.group(tr("In"))
        self.large(g, "file.print")
        self.large(g, "file.preview")
        g = page.group(tr("Xuất"))
        self.large(g, "file.pdf")
        self.large(g, "file.images")
        self.large(g, "file.export", self.menu("file.export_pptx", "file.export_odp", "file.export_ppt", None, "file.pdf", "file.images"))
        g = page.group(tr("Thông tin"))
        self.large(g, "file.properties")
        self.large(g, "file.settings")
        self.large(g, "file.close")

    def _recent(self, m: QMenu) -> None:
        m.clear()
        for p in self.ctl.file.recent():
            m.addAction(Path(p).name.replace("&", "&&"), lambda p=p: self.ctl.file.open_path(p)).setToolTip(p)
        if not m.actions():
            m.addAction(tr("(chưa có bản trình chiếu nào)")).setEnabled(False)
