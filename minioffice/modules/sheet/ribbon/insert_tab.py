"""Ribbon tab: Insert."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.sheet.ribbon.base import RibbonTab
from minioffice.modules.writer.ribbon.gallery import ShapeGalleryMenu


class InsertTab(RibbonTab):
    key = "insert"

    def build(self, page) -> None:
        g = page.group(tr("Bảng"))
        for cid in ("insert.table", "insert.pivot", "insert.pivot_rec"):
            self.large(g, cid)
        g = page.group(tr("Minh họa"))
        self.large(g, "insert.image")
        self.large(g, "insert.shapes", ShapeGalleryMenu(self.tab, self.ctl.ins.shape))
        self.large(g, "insert.icons")
        self.large(g, "insert.textbox")
        g = page.group(tr("Biểu đồ"))
        self.large(g, "insert.chart_column")
        self.rows(g, ["insert.chart_bar", "insert.chart_line", "insert.chart_pie", "insert.chart_doughnut"],
                  ["insert.chart_area", "insert.chart_scatter", "insert.chart_combo"], text=False)
        self.rows(g, ["insert.chart_design"], ["insert.chart_format"])
        g = page.group(tr("Liên kết"))
        self.large(g, "insert.link")
        self.large(g, "insert.link_ext")
        g = page.group(tr("Ký hiệu"))
        self.large(g, "insert.equation")
        self.large(g, "insert.symbol")
        g = page.group(tr("Khác"))
        self.large(g, "insert.comment")
        self.large(g, "insert.sheet")
