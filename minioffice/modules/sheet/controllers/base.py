"""Base class of the spreadsheet controllers.

A controller carries out commands on the model. It knows nothing about ribbon buttons; the tab gives it the current
sheet, the selection and a way to talk to the user.
"""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.controllers import SpreadsheetController
    from minioffice.modules.sheet.model import SheetModel
    from minioffice.modules.sheet.widget import SheetTab
    from minioffice.modules.sheet.workbook_io import SheetDocument
    from minioffice.modules.sheet.workspace.selection import Selection


class Controller:
    def __init__(self, hub: "SpreadsheetController") -> None:
        self.hub = hub
        self.tab: "SheetTab" = hub.tab

    @property
    def doc(self) -> "SheetDocument":
        return self.tab.doc

    @property
    def ws(self) -> Any:
        return self.tab.ws

    @property
    def model(self) -> "SheetModel":
        return self.tab.model()

    @property
    def sel(self) -> "Selection":
        return self.tab.sel

    def say(self, text: str) -> None:
        self.tab.statusMessage.emit(text)
