"""Ribbon tab: Plugins. MiniOffice has no plugin system yet; the buttons say so instead of pretending."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.sheet.ribbon.base import RibbonTab


class PluginsTab(RibbonTab):
    key = "plugins"

    def build(self, page) -> None:
        g = page.group(tr("Tiện ích"))
        self.large(g, "plugins.manager")
        self.large(g, "plugins.installed")
        self.large(g, "plugins.get")
        g = page.group(tr("Quản lý"))
        for cid in ("plugins.enable", "plugins.disable", "plugins.remove", "plugins.settings"):
            self.large(g, cid)
