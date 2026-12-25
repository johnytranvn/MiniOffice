"""Base class of a MiniWriter ribbon tab."""
from __future__ import annotations

from typing import TYPE_CHECKING

from minioffice.modules.writer.commands import Status

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.writer.widget import WriterTab


class RibbonTab:
    """One ribbon tab. ``build`` fills the page; it runs when the tab is first opened unless ``eager``."""

    key = ""
    eager = False

    def __init__(self, tab: "WriterTab") -> None:
        self.tab = tab
        self.cmd = tab.commands

    @staticmethod
    def title() -> str:  # pragma: no cover - overridden
        raise NotImplementedError

    def build(self, page) -> None:  # pragma: no cover - overridden
        raise NotImplementedError

    # helpers for commands that are not (fully) built yet
    def missing(self, cid: str, text: str, glyph: str, note: str, tip: str = ""):
        return self.cmd.add(f"{self.key}.{cid}", text, None, glyph, tip, status=Status.NOT_IMPLEMENTED, note=note,
                            edit=False)

    def prototype(self, cid: str, text: str, handler, glyph: str, note: str, tip: str = "", **kw):
        return self.cmd.add(f"{self.key}.{cid}", text, handler, glyph, tip, status=Status.PROTOTYPE, note=note, **kw)
