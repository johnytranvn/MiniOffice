"""Ribbon tab: Draw."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.slides.ribbon import menus
from minioffice.modules.slides.ribbon.base import RibbonTab


class DrawTab(RibbonTab):
    key = "draw"

    def build(self, page) -> None:
        t, d = self.tab, self.ctl.draw
        g = page.group(tr("Công cụ"))
        for cid in ("select", "pen", "pencil", "highlighter", "eraser"):
            self.large(g, "draw." + cid)
        g = page.group(tr("Hình##shapes"))
        self.rows(g, ["draw.line", "draw.arrow", "draw.freeform"], ["draw.rect", "draw.round", "draw.textbox"])
        self.rows(g, ["draw.ellipse"], ["draw.triangle"])
        g = page.group(tr("Kiểu"))
        self.large(g, "draw.color", menus.ColorMenu(t, d.color))
        self.large(g, "draw.fill", menus.fill_menu(t))
        g.new_column()
        self.small(g, "draw.width", menus.widths(t, d.width), text=True)
        g.new_row()
        self.small(g, "draw.dash", menus.dashes(t, d.dash), text=True)
        g.new_column()
        self.small(g, "draw.alpha", menus.alphas(t, d.transparency), text=True)
        g.new_row()
        self.small(g, "draw.effects", menus.effects(t), text=True)
        g = page.group(tr("Sắp xếp##arrange"))
        self.large(g, "home.arrange", menus.arrange(t))
        g = page.group(tr("Nét vẽ tay"))
        self.large(g, "draw.clear")
