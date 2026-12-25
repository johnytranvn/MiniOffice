"""Ribbon tab: Collaboration."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.slides.ribbon.base import RibbonTab


class CollaborationTab(RibbonTab):
    key = "review"

    def build(self, page) -> None:
        g = page.group(tr("Bình luận"))
        self.large(g, "review.add")
        self.rows(g, ["review.edit"], ["review.delete"])
        self.rows(g, ["review.reply"], ["review.pane"])
        self.rows(g, ["review.previous"], ["review.next"])
        self.rows(g, ["review.show"], ["review.hide"])
        g = page.group(tr("Thay đổi"))
        self.large(g, "review.track")
        self.large(g, "review.changes")
        self.large(g, "review.versions")
        self.large(g, "review.compare")
        g = page.group(tr("Trực tuyến"))
        self.large(g, "review.coauthor")
