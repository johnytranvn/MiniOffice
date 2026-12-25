"""Command manager of MiniSpreadsheet.

Ribbon button / menu / shortcut -> Command -> spreadsheet controller -> SheetModel.

It extends the manager shared with MiniWriter: handlers are written as "controller.method" and looked up
when the command runs, icons come from the spreadsheet icon set, and a command can offer variants
(for example "paste special > values") that go through the same controller.
"""
from __future__ import annotations

from typing import Any

from PySide6.QtGui import QAction, QKeySequence
from PySide6.QtWidgets import QMessageBox

from minioffice.i18n import tr
from minioffice.modules.sheet.resources.icons import icon
from minioffice.modules.writer.commands.command_manager import Command, CommandManager, Status


class SheetCommands(CommandManager):
    def __init__(self, tab: Any) -> None:
        super().__init__(tab, tab)
        self.icons: dict[str, str] = {}
        self.paths: dict[str, str] = {}

    def put(self, cid: str, text: str, target: str | None, icon_name: str = "", tip: str = "", *, hint: str = "",
            args: tuple = (), **kw: Any) -> QAction:
        """Register a command. *target* is "controller.method"; *hint* names a key handled elsewhere (by the grid
        or by the main window), shown in the tooltip only."""
        handler = None
        if target is not None:
            self.paths[cid] = target

            def handler(*a: Any) -> None:
                self.resolve(target)(*(args + a))
        shown = tip or text
        if hint:
            shown += f" ({QKeySequence(hint).toString(QKeySequence.SequenceFormat.NativeText)})"
        a = super().add(cid, text, handler, "", shown, **kw)
        if icon_name:
            self.icons[cid] = icon_name
            status = kw.get("status", Status.AVAILABLE)
            a.setIcon(icon(icon_name, status="" if status == Status.AVAILABLE else status.value))
        return a

    def resolve(self, target: str) -> Any:
        """The bound method of a "controller.method" path."""
        name, method = target.split(".")
        return getattr(getattr(self.controller.ctl, name), method)

    def action(self, cid: str) -> QAction:
        return self.commands[cid].action

    def explain(self, cmd: Command) -> None:
        msg = tr("\"{name}\" chưa được làm trong MiniSpreadsheet.", name=cmd.text)
        if cmd.note:
            msg += "\n\n" + cmd.note
        self.controller.statusMessage.emit(tr("{name}: chưa làm", name=cmd.text))
        QMessageBox.information(self.controller, cmd.text, msg)
