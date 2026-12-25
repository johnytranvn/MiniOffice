"""Ribbon tab: Design."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.slides.ribbon import menus
from minioffice.modules.slides.ribbon.base import RibbonTab


class DesignTab(RibbonTab):
    key = "design"

    def build(self, page) -> None:
        t = self.tab
        g = page.group(tr("Chủ đề"))
        self.large(g, "design.themes", menus.theme_gallery(t))
        self.rows(g, ["design.create"], ["design.save"])
        self.rows(g, ["design.import"], ["design.recommend"])
        g = page.group(tr("Biến thể"))
        self.large(g, "design.colors", menus.color_variants(t))
        self.large(g, "design.fonts", menus.font_variants(t))
        self.large(g, "design.effects", menus.effect_variants(t))
        g = page.group(tr("Khổ slide"))
        self.large(g, "design.size169")
        self.large(g, "design.size43")
        self.large(g, "design.size_custom")
        self.rows(g, ["design.landscape"], ["design.portrait"])
        g = page.group(tr("Nền##background"))
        self.large(g, "design.backgrounds", menus.backgrounds(t))
        self.rows(g, ["design.format_back"], ["design.back_all"])
        g = page.group(tr("Bố cục"))
        self.large(g, "design.suggest")
        self.large(g, "design.arrange")
