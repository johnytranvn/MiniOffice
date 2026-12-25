"""Ribbon tab: Slide Show."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.slides.ribbon.base import RibbonTab


class ShowTab(RibbonTab):
    key = "show"

    def build(self, page) -> None:
        g = page.group(tr("Bắt đầu trình chiếu"))
        for cid in ("show.start", "show.current", "show.custom"):
            self.large(g, cid)
        g = page.group(tr("Thiết lập"))
        self.large(g, "show.setup")
        self.large(g, "show.presenter")
        self.large(g, "show.rehearse")
        self.large(g, "show.record")
        self.rows(g, ["show.hide_slide"], ["show.notes"])
        self.rows(g, ["show.timings"], ["show.loop"])
        g = page.group(tr("Điều khiển"))
        self.rows(g, ["show.previous", "show.pause"], ["show.next", "show.resume"])
        self.rows(g, ["show.end", "show.black"], ["show.goto", "show.white"])
        self.large(g, "show.all")
        g = page.group(tr("Con trỏ"))
        for cid in ("show.laser", "show.pen", "show.highlighter"):
            self.large(g, cid)
