"""Controllers of MiniPDF: every ribbon button, menu entry and shortcut ends in one of these methods."""
from __future__ import annotations

from typing import Any

from minioffice.modules.pdf.controllers.annot_controller import AnnotController
from minioffice.modules.pdf.controllers.convert_controller import ConvertController
from minioffice.modules.pdf.controllers.edit_controller import EditController
from minioffice.modules.pdf.controllers.file_controller import FileController
from minioffice.modules.pdf.controllers.form_controller import FormController
from minioffice.modules.pdf.controllers.page_controller import PageController
from minioffice.modules.pdf.controllers.protect_controller import ProtectController
from minioffice.modules.pdf.controllers.view_controller import ViewController


class PdfController:
    def __init__(self, tab: Any) -> None:
        self.tab = tab
        self.file = FileController(self)
        self.view = ViewController(self)
        self.edit = EditController(self)
        self.page = PageController(self)
        self.annot = AnnotController(self)
        self.form = FormController(self)
        self.protect = ProtectController(self)
        self.convert = ConvertController(self)
