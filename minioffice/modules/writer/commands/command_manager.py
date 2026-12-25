"""Commands: one object per user action, with an honest implementation status.

Ribbon buttons, menus, the header bar and shortcuts never call the editor directly:
they trigger a :class:`Command` registered here. A command knows its handler (a
method of the editor controller, ``WriterTab``), its label, tooltip, shortcut and
:class:`Status`:

* ``AVAILABLE`` - works on the document and is saved with it;
* ``PROTOTYPE`` - works, but in a limited way described in ``note`` (the tooltip says so);
* ``NOT_IMPLEMENTED`` - visible so the layout is complete, but only explains that the
  feature is not built yet. It never pretends to do something.

The manager can list every command with its status (used for the feature report and tests).
"""
from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from typing import Callable

from PySide6.QtCore import QObject, QPointF, QRectF, Qt
from PySide6.QtGui import QAction, QColor, QIcon, QKeySequence, QPainter, QPen, QPixmap

from minioffice.i18n import tr
from minioffice.ui.ribbon import glyph_icon, literal_amp


class Status(str, Enum):
    AVAILABLE = "available"
    PROTOTYPE = "prototype"
    NOT_IMPLEMENTED = "not_implemented"

    @property
    def label(self) -> str:
        return {Status.AVAILABLE: tr("Hoạt động"), Status.PROTOTYPE: tr("Thử nghiệm"),
                Status.NOT_IMPLEMENTED: tr("Chưa làm")}[self]


BADGE = {Status.PROTOTYPE: "#E69500", Status.NOT_IMPLEMENTED: "#9AA3AF"}


@dataclass
class Command:
    cid: str
    text: str
    handler: Callable | None
    status: Status = Status.AVAILABLE
    glyph: str = ""
    tip: str = ""
    note: str = ""          # what a prototype does / why a feature is missing
    tab: str = ""           # ribbon tab title (for the report)
    checkable: bool = False
    edit: bool = True       # disabled when the document is read-only
    action: QAction | None = field(default=None, repr=False)


class _BadgeEngineIcon:
    """Icon with a small status dot in the corner (orange: prototype, grey ring: not implemented)."""

    @staticmethod
    def make(base: QIcon, status: Status) -> QIcon:
        if status == Status.AVAILABLE:
            return base
        icon = QIcon()
        for size in (18, 28, 32):
            pix = base.pixmap(size, size)
            if pix.isNull():
                pix = QPixmap(size, size)
                pix.fill(Qt.GlobalColor.transparent)
            out = QPixmap(pix.size())
            out.setDevicePixelRatio(pix.devicePixelRatio())
            out.fill(Qt.GlobalColor.transparent)
            p = QPainter(out)
            p.setRenderHint(QPainter.RenderHint.Antialiasing)
            if status == Status.NOT_IMPLEMENTED:
                p.setOpacity(0.55)
            p.drawPixmap(0, 0, pix)
            p.setOpacity(1.0)
            r = size * 0.36
            c = QPointF(size - r / 2 - 0.5, size - r / 2 - 0.5)
            color = QColor(BADGE[status])
            if status == Status.PROTOTYPE:
                p.setPen(QPen(QColor("#FFFFFF"), 1))
                p.setBrush(color)
            else:
                p.setPen(QPen(color, max(1.2, size / 14)))
                p.setBrush(QColor("#FFFFFF"))
            p.drawEllipse(QRectF(c.x() - r / 2, c.y() - r / 2, r, r))
            p.end()
            icon.addPixmap(out)
        return icon


class CommandManager(QObject):
    def __init__(self, controller, parent: QObject | None = None) -> None:
        super().__init__(parent)
        self.controller = controller
        self.commands: dict[str, Command] = {}
        self.current_tab = ""

    def add(self, cid: str, text: str, handler: Callable | None, glyph: str = "", tip: str = "", *,
            status: Status = Status.AVAILABLE, note: str = "", shortcut: str | None = None, checkable: bool = False,
            edit: bool = True, **icon_kw) -> QAction:
        """Register a command and return its QAction (one action per command, shared by every button)."""
        if cid in self.commands and self.commands[cid].action is not None:
            return self.commands[cid].action
        cmd = Command(cid, text, handler, status, glyph, tip, note, self.current_tab, checkable, edit)
        a = QAction(literal_amp(text), self.controller)
        base = glyph_icon(glyph, **icon_kw) if glyph else QIcon()
        if glyph:
            a.setIcon(_BadgeEngineIcon.make(base, status))
        tooltip = tip or text
        if shortcut:
            seq = QKeySequence(shortcut)
            a.setShortcut(seq)
            a.setShortcutContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
            tooltip += f" ({seq.toString(QKeySequence.SequenceFormat.NativeText)})"
        if status != Status.AVAILABLE:
            tooltip += f"\n[{status.label}] " + (note or "")
        a.setToolTip(tooltip.strip())
        a.setStatusTip(tooltip.strip())
        a.setCheckable(checkable and status != Status.NOT_IMPLEMENTED)
        a.setProperty("mo_command", cid)
        a.setProperty("mo_status", status.value)
        a.triggered.connect(lambda checked=False, c=cmd: self.run(c, checked))
        self.controller.addAction(a)
        cmd.action = a
        self.commands[cid] = cmd
        if edit and hasattr(self.controller, "_edit_actions") and status != Status.NOT_IMPLEMENTED:
            self.controller._edit_actions.append(a)
        return a

    def run(self, cmd: Command, checked: bool = False) -> None:
        if cmd.status == Status.NOT_IMPLEMENTED:
            self.explain(cmd)
            return
        if cmd.handler is None:  # a button that only opens its menu
            return
        if cmd.checkable:
            cmd.handler(checked)
        else:
            cmd.handler()

    def explain(self, cmd: Command) -> None:
        from PySide6.QtWidgets import QMessageBox

        msg = tr("\"{name}\" chưa được làm trong MiniWriter.", name=cmd.text)
        if cmd.note:
            msg += "\n\n" + cmd.note
        if hasattr(self.controller, "statusMessage"):
            self.controller.statusMessage.emit(tr("{name}: chưa làm", name=cmd.text))
        QMessageBox.information(self.controller, cmd.text, msg)

    def trigger(self, cid: str) -> None:
        self.commands[cid].action.trigger()

    def by_status(self, status: Status) -> list[Command]:
        return [c for c in self.commands.values() if c.status == status]

    def report(self) -> list[tuple[str, str, str, str]]:
        """(tab, command, status label, note) for every registered command."""
        return [(c.tab, c.text, c.status.label, c.note) for c in self.commands.values()]
