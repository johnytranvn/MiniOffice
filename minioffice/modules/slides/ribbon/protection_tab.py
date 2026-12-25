"""Ribbon tab: Protection."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.slides.ribbon.base import RibbonTab


class ProtectionTab(RibbonTab):
    key = "protect"

    def build(self, page) -> None:
        for title, cids in ((tr("Trạng thái"), ("read_only", "final")), (tr("Mật khẩu"), ("protect", "unprotect", "password")), (tr("Đối tượng"), ("restrict", "lock", "unlock")),
                            (tr("Kiểm tra"), ("security",))):
            g = page.group(title)
            for cid in cids:
                self.large(g, "protect." + cid)
