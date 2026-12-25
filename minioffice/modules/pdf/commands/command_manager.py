"""Command manager of MiniPDF: ribbon button / menu / shortcut -> command -> controller -> document model -> engine."""
from __future__ import annotations

from PySide6.QtWidgets import QMessageBox

from minioffice.i18n import tr
from minioffice.modules.pdf.resources import icons  # noqa: F401 - registers the PDF icons
from minioffice.modules.sheet.commands.command_manager import SheetCommands
from minioffice.modules.writer.commands.command_manager import Command, Status


class PdfCommands(SheetCommands):
    def explain(self, cmd: Command) -> None:
        msg = tr("\"{name}\" chưa được làm trong MiniPDF.", name=cmd.text)
        if cmd.note:
            msg += "\n\n" + cmd.note
        self.controller.statusMessage.emit(tr("{name}: chưa làm", name=cmd.text))
        QMessageBox.information(self.controller, cmd.text, msg)


__all__ = ["PdfCommands", "Status"]
