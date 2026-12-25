"""Ribbon tab: AI Tools."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.slides.ribbon.base import RibbonTab


class AITab(RibbonTab):
    key = "ai"

    def build(self, page) -> None:
        for title, cids in ((tr("Tạo mới"), ("presentation", "slide", "outline", "chart", "notes")), (tr("Nội dung##content"), ("rewrite", "summarize", "translate")),
                            (tr("Thiết kế"), ("layout", "image", "improve")), (tr("Cài đặt"), ("settings",))):
            g = page.group(title)
            for cid in cids:
                self.large(g, "ai." + cid)
