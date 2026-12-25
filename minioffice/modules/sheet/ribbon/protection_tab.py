"""Ribbon tab: Protection."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.sheet.ribbon.base import RibbonTab


class ProtectionTab(RibbonTab):
    key = "protect"

    def build(self, page) -> None:
        g = page.group(tr("Trang tính và sổ tính"))
        for cid in ("protect.sheet", "protect.unsheet", "protect.workbook", "protect.password"):
            self.large(g, cid)
        g = page.group(tr("Ô"))
        for cid in ("protect.lock", "protect.unlock", "protect.ranges", "protect.hide_formulas"):
            self.large(g, cid)
