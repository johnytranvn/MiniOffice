"""The spreadsheet controller: one object per area of work, created once per document."""
from __future__ import annotations

from typing import TYPE_CHECKING

from minioffice.modules.sheet.controllers.cells_controller import CellsController
from minioffice.modules.sheet.controllers.clipboard_controller import ClipboardController
from minioffice.modules.sheet.controllers.data_controller import DataController
from minioffice.modules.sheet.controllers.file_controller import FileController
from minioffice.modules.sheet.controllers.format_controller import FormatController
from minioffice.modules.sheet.controllers.formula_controller import FormulaController
from minioffice.modules.sheet.controllers.insert_controller import InsertController
from minioffice.modules.sheet.controllers.object_controller import ObjectController
from minioffice.modules.sheet.controllers.page_controller import PageController
from minioffice.modules.sheet.controllers.protection_controller import ProtectionController
from minioffice.modules.sheet.controllers.review_controller import ReviewController
from minioffice.modules.sheet.controllers.view_controller import ViewController

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.widget import SheetTab


class SpreadsheetController:
    def __init__(self, tab: "SheetTab") -> None:
        self.tab = tab
        self.file = FileController(self)
        self.clip = ClipboardController(self)
        self.fmt = FormatController(self)
        self.cells = CellsController(self)
        self.ins = InsertController(self)
        self.obj = ObjectController(self)
        self.page = PageController(self)
        self.fml = FormulaController(self)
        self.data = DataController(self)
        self.review = ReviewController(self)
        self.protect = ProtectionController(self)
        self.view = ViewController(self)
