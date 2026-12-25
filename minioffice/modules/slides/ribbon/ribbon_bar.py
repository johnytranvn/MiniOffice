"""Builds the MiniPresentation ribbon: thirteen tabs and four tabs that depend on the selection. A tab is built when it is first opened."""
from __future__ import annotations

from typing import TYPE_CHECKING

from minioffice.modules.slides.ribbon.ai_tab import AITab
from minioffice.modules.slides.ribbon.animations_tab import AnimationsTab
from minioffice.modules.slides.ribbon.collaboration_tab import CollaborationTab
from minioffice.modules.slides.ribbon.context_tabs import ChartTab, PictureTab, ShapeTab, TableTab
from minioffice.modules.slides.ribbon.design_tab import DesignTab
from minioffice.modules.slides.ribbon.draw_tab import DrawTab
from minioffice.modules.slides.ribbon.file_tab import FileTab
from minioffice.modules.slides.ribbon.home_tab import HomeTab
from minioffice.modules.slides.ribbon.insert_tab import InsertTab
from minioffice.modules.slides.ribbon.plugins_tab import PluginsTab
from minioffice.modules.slides.ribbon.protection_tab import ProtectionTab
from minioffice.modules.slides.ribbon.show_tab import ShowTab
from minioffice.modules.slides.ribbon.transitions_tab import TransitionsTab
from minioffice.modules.slides.ribbon.view_tab import ViewTab

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.widget import SlidesTab

TABS = (FileTab, HomeTab, InsertTab, DrawTab, DesignTab, TransitionsTab, AnimationsTab, ShowTab, CollaborationTab, ProtectionTab, ViewTab, PluginsTab, AITab)
CONTEXT = (ShapeTab, PictureTab, TableTab, ChartTab)
CONTEXT_TABS = tuple(t.key for t in CONTEXT)
HOME_INDEX = 1


def build_ribbon(tab: "SlidesTab") -> dict[str, int]:
    """Add every tab to ``tab.ribbon``; returns key -> tab index."""
    r = tab.ribbon
    index = {}
    for cls in TABS + CONTEXT:
        t = cls(tab)
        index[t.key] = r.add_lazy_page(t.title().replace("&", "&&"), t.fill)
    r.tabs.setCurrentIndex(HOME_INDEX)
    r.page_at(HOME_INDEX)  # its font boxes follow the selection
    r.extra_height = 10
    r.lock_height()
    for key in CONTEXT_TABS:
        r.tabs.setTabVisible(index[key], False)
    r.tabs.currentChanged.connect(lambda _i: tab.canvas.viewport().update())  # effect numbers show with the Animations tab
    return index
