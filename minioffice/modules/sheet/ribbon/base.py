"""Base class of a MiniSpreadsheet ribbon tab: places registered commands in titled groups."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from PySide6.QtCore import Qt

from minioffice.modules.sheet.commands.catalog import TAB_TITLES
from minioffice.modules.sheet.ribbon import menus
from minioffice.ui.ribbon import RibbonGroup

if TYPE_CHECKING:  # pragma: no cover
    from PySide6.QtWidgets import QMenu, QToolButton

    from minioffice.modules.sheet.widget import SheetTab
    from minioffice.ui.ribbon import RibbonPage


class RibbonTab:
    """``build`` fills the page the first time the tab is opened. Buttons only trigger commands of the command manager."""

    key = ""

    def __init__(self, tab: "SheetTab") -> None:
        self.tab = tab
        self.cmd = tab.commands
        self.ctl = tab.ctl

    @classmethod
    def title(cls) -> str:
        return TAB_TITLES[cls.key]

    def build(self, page: "RibbonPage") -> None:  # pragma: no cover - overridden
        raise NotImplementedError

    def fill(self, page: "RibbonPage") -> None:
        """Build the page and put every group title on the same line."""
        self.build(page)
        for g in page.findChildren(RibbonGroup):
            g.caption.setAlignment(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignBottom)

    def large(self, g: "RibbonGroup", cid: str, menu: "QMenu | None" = None) -> "QToolButton":
        """A big button; a command without an action of its own only opens its menu."""
        return g.large(self.cmd.action(cid), menu, popup=self.cmd.commands[cid].handler is None)

    def small(self, g: "RibbonGroup", cid: str, menu: "QMenu | None" = None, text: bool = False) -> "QToolButton":
        return g.small(self.cmd.action(cid), menu, popup=self.cmd.commands[cid].handler is None, text=text)

    def rows(self, g: "RibbonGroup", *rows: list[str], text: bool = True) -> None:
        """A new block of small buttons, one list of command ids per row."""
        g.new_column()
        for i, row in enumerate(rows):
            if i:
                g.new_row()
            for cid in row:
                self.small(g, cid, text=text)

    def menu(self, *items: Any) -> "QMenu":
        """Entries are command ids, (text, function) pairs, menus or None (separator)."""
        return menus.menu_of(self.tab, [self.cmd.action(i) if isinstance(i, str) else i for i in items])
