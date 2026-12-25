"""Builds the MiniWriter ribbon from the tab modules. Tabs not marked ``eager`` are built on first use."""
from __future__ import annotations

from typing import TYPE_CHECKING

from minioffice.modules.writer.ribbon.ai_tab import AITab
from minioffice.modules.writer.ribbon.collaboration_tab import CollaborationTab
from minioffice.modules.writer.ribbon.draw_tab import DrawTab
from minioffice.modules.writer.ribbon.file_tab import FileTab
from minioffice.modules.writer.ribbon.header_footer_tab import HeaderFooterTab
from minioffice.modules.writer.ribbon.home_tab import HomeTab
from minioffice.modules.writer.ribbon.insert_tab import InsertTab
from minioffice.modules.writer.ribbon.layout_tab import LayoutTab
from minioffice.modules.writer.ribbon.picture_tab import PictureFormatTab
from minioffice.modules.writer.ribbon.plugins_tab import PluginsTab
from minioffice.modules.writer.ribbon.protection_tab import ProtectionTab
from minioffice.modules.writer.ribbon.references_tab import ReferencesTab
from minioffice.modules.writer.ribbon.shape_tab import ShapeFormatTab
from minioffice.modules.writer.ribbon.table_tabs import TableDesignTab, TableLayoutTab
from minioffice.modules.writer.ribbon.view_tab import ViewTab

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.writer.widget import WriterTab

TABS = (FileTab, HomeTab, InsertTab, DrawTab, LayoutTab, ReferencesTab, CollaborationTab, ProtectionTab, ViewTab,
        PluginsTab, AITab)
HOME_INDEX = 1


def build_ribbon(tab: "WriterTab") -> dict[str, int]:
    """Add every tab to ``tab.ribbon``; returns key -> tab index."""
    r = tab.ribbon
    index = {}
    tabs = [cls(tab) for cls in TABS]
    for t in tabs:
        index[t.key] = r.add_lazy_page(t.title(), t.build)
    # contextual tab, visible only while the header/footer is being edited (not part of the returned index)
    hf = HeaderFooterTab(tab)
    tab.hf_tab_index = r.add_lazy_page(hf.title().replace("&", "&&"), hf.build)
    r.tabs.setTabVisible(tab.hf_tab_index, False)
    # contextual tabs of tables (caret in a table) and of floating objects (object selected): built the first
    # time they are opened (their rows fit the ribbon height of the main tabs)
    tab.table_tab_indexes = []
    for cls in (TableDesignTab, TableLayoutTab):
        ct = cls(tab)
        i = r.add_lazy_page(ct.title(), ct.build)
        r.tabs.setTabVisible(i, False)
        tab.table_tab_indexes.append(i)
    st = ShapeFormatTab(tab)
    tab.shape_tab_index = r.add_lazy_page(st.title(), st.build)
    r.tabs.setTabVisible(tab.shape_tab_index, False)
    pt = PictureFormatTab(tab)
    tab.picture_tab_index = r.add_lazy_page(pt.title(), pt.build)
    r.tabs.setTabVisible(tab.picture_tab_index, False)
    r.tabs.setCurrentIndex(HOME_INDEX)
    for t in tabs:  # eager tabs: their actions are used outside the ribbon
        if t.eager:
            r.page_at(index[t.key])
    r.lock_height()  # all pages share one height so switching tabs never makes the window jump
    return index
