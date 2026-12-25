"""Ribbon tab: Plugins."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.slides.ribbon.base import RibbonTab


class PluginsTab(RibbonTab):
    key = "plugins"

    def build(self, page) -> None:
        g = page.group(tr("Tiện ích"))
        for cid in ("manager", "installed", "get"):
            self.large(g, "plugins." + cid)
        g = page.group(tr("Quản lý"))
        for cid in ("enable", "disable", "remove", "settings"):
            self.large(g, "plugins." + cid)
