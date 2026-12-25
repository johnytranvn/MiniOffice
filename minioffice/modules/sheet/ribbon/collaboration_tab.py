"""Ribbon tab: Collaboration (comments, changes, versions). Everything works offline."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.sheet.ribbon.base import RibbonTab


class CollaborationTab(RibbonTab):
    key = "review"

    def build(self, page) -> None:
        g = page.group(tr("Bình luận"))
        for cid in ("review.add", "review.edit", "review.delete", "review.reply"):
            self.large(g, cid)
        self.rows(g, ["review.show"], ["review.hide"])
        g = page.group(tr("Thay đổi"))
        for cid in ("review.track", "review.accept", "review.reject"):
            self.large(g, cid)
        g = page.group(tr("Phiên bản"))
        self.large(g, "review.history")
        self.large(g, "review.compare")
        g = page.group(tr("Trực tuyến"))
        self.large(g, "review.online")
