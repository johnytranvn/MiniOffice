"""Builds the MiniSpreadsheet ribbon from the eleven tab modules; a tab is built when it is first opened."""
from __future__ import annotations

from typing import TYPE_CHECKING

from minioffice.modules.sheet.ribbon.ai_tab import AITab
from minioffice.modules.sheet.ribbon.collaboration_tab import CollaborationTab
from minioffice.modules.sheet.ribbon.data_tab import DataTab
from minioffice.modules.sheet.ribbon.file_tab import FileTab
from minioffice.modules.sheet.ribbon.formula_tab import FormulaTab
from minioffice.modules.sheet.ribbon.home_tab import HomeTab
from minioffice.modules.sheet.ribbon.insert_tab import InsertTab
from minioffice.modules.sheet.ribbon.layout_tab import LayoutTab
from minioffice.modules.sheet.ribbon.plugins_tab import PluginsTab
from minioffice.modules.sheet.ribbon.protection_tab import ProtectionTab
from minioffice.modules.sheet.ribbon.view_tab import ViewTab

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.widget import SheetTab

TABS = (FileTab, HomeTab, InsertTab, LayoutTab, FormulaTab, DataTab, CollaborationTab, ProtectionTab, ViewTab, PluginsTab, AITab)
HOME_INDEX = 1


def build_ribbon(tab: "SheetTab") -> dict[str, int]:
    """Add every tab to ``tab.ribbon``; returns key -> tab index."""
    r = tab.ribbon
    index = {}
    for cls in TABS:
        t = cls(tab)
        index[t.key] = r.add_lazy_page(t.title().replace("&", "&&"), t.fill)
    r.tabs.setCurrentIndex(HOME_INDEX)
    r.page_at(HOME_INDEX)  # its font and number boxes follow the active cell
    r.extra_height = 10
    r.lock_height()
    return index
