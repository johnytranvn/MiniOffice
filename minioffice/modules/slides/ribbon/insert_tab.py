"""Ribbon tab: Insert."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.slides.ribbon import menus
from minioffice.modules.slides.ribbon.base import RibbonTab


class InsertTab(RibbonTab):
    key = "insert"

    def build(self, page) -> None:
        t, ins = self.tab, self.ctl.insert
        g = page.group(tr("Slide"))
        self.large(g, "home.new_slide", menus.layouts(t, self.ctl.slides.add, [None, self.cmd.action("home.dup_slide"), self.cmd.action("home.reuse")]))
        self.rows(g, ["insert.slide_number"], ["insert.header_footer"], text=False)
        g = page.group(tr("Bảng"))
        self.large(g, "insert.table", menus.table_picker(t))
        self.rows(g, ["insert.draw_table"], ["insert.table_props"], text=False)
        g = page.group(tr("Hình ảnh"))
        self.large(g, "insert.image", self.menu("insert.image", "insert.image_url"))
        self.rows(g, ["insert.image_url", "insert.image_replace"], ["insert.image_crop", "insert.image_props"], text=False)
        g = page.group(tr("Minh họa"))
        self.large(g, "insert.shapes", menus.shapes(t))
        self.large(g, "insert.icons")
        self.large(g, "insert.smartart", self.menu("insert.smartart", "insert.smartart_edit"))
        self.large(g, "insert.diagram", menus.smartart(t))
        g = page.group(tr("Biểu đồ"))
        self.rows(g, [f"insert.chart_{k}" for k in ("column", "bar", "line", "pie")], [f"insert.chart_{k}" for k in ("doughnut", "area", "scatter", "combo")], text=False)
        g = page.group(tr("Văn bản##text"))
        self.large(g, "insert.textbox")
        self.large(g, "insert.wordart", menus.wordart(t, ins.wordart))
        self.rows(g, ["insert.symbol", "insert.date"], ["insert.equation"], text=False)
        g = page.group(tr("Liên kết"))
        self.large(g, "insert.link", self.menu("insert.link", "insert.unlink"))
        self.large(g, "insert.comment")
        g = page.group(tr("Phương tiện"))
        self.large(g, "insert.video")
        self.large(g, "insert.audio")
        self.rows(g, ["insert.screen_record", "insert.object"], ["insert.voice_record"], text=False)
