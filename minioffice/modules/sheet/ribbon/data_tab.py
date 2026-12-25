"""Ribbon tab: Data."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.sheet.ribbon.base import RibbonTab


class DataTab(RibbonTab):
    key = "data"

    def build(self, page) -> None:
        g = page.group(tr("Lấy dữ liệu"))
        self.large(g, "data.csv")
        self.rows(g, ["data.txt"], ["data.file"])
        self.large(g, "data.refresh")
        g = page.group(tr("Sắp xếp và lọc"))
        self.rows(g, ["data.sort_asc"], ["data.sort_desc"], text=False)
        self.large(g, "data.sort")
        self.large(g, "data.filter")
        self.rows(g, ["data.clear_filter", "data.adv_filter"], ["data.reapply"])
        g = page.group(tr("Công cụ dữ liệu"))
        self.rows(g, ["data.split", "data.dedupe"], ["data.validation", "data.flash"])
        self.large(g, "data.consolidate")
        g = page.group(tr("Đề cương"))
        self.large(g, "data.group")
        self.large(g, "data.ungroup")
        self.large(g, "data.subtotal")
        self.rows(g, ["data.show_detail"], ["data.hide_detail"], text=False)
        g = page.group(tr("Dự báo"))
        self.large(g, "data.whatif", self.menu("data.goal", "data.scenarios"))
