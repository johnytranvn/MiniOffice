"""Undo and redo: each step keeps the whole document as it was before (small and medium files in memory, big ones in a temporary file)."""
from __future__ import annotations

import os
import tempfile
from contextlib import contextmanager
from pathlib import Path
from typing import TYPE_CHECKING, Any, Iterator

from PySide6.QtGui import QUndoCommand

from minioffice.core.paths import temp_dir

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.pdf.widget import PdfTab

IN_MEMORY = 8 * 1024 * 1024


class State:
    """A copy of the document."""

    def __init__(self, data: bytes) -> None:
        self.data: bytes | None = data
        self.file: Path | None = None
        if len(data) > IN_MEMORY:
            fd, name = tempfile.mkstemp(prefix="pdf_undo_", suffix=".bin", dir=temp_dir())
            with os.fdopen(fd, "wb") as fh:
                fh.write(data)
            self.data, self.file = None, Path(name)

    def read(self) -> bytes:
        return self.data if self.data is not None else self.file.read_bytes()  # type: ignore[union-attr]

    def drop(self) -> None:
        if self.file is not None:
            try:
                self.file.unlink()
            except OSError:
                pass

    def __del__(self) -> None:
        self.drop()


class Step(QUndoCommand):
    def __init__(self, tab: "PdfTab", text: str, before: State, page: int, merge: str = "") -> None:
        super().__init__(text)
        self.tab, self.before, self.page, self.merge = tab, before, page, merge
        self.after: State | None = None
        self.first = True

    def undo(self) -> None:
        if self.after is None:
            self.after = State(self.tab.pdf.snapshot())
        self.tab.restore(self.before.read(), self.page)

    def redo(self) -> None:
        if self.first:           # the change has been made already
            self.first = False
            return
        assert self.after is not None
        self.tab.restore(self.after.read(), self.page)


@contextmanager
def step(tab: "PdfTab", text: str, merge: str = "") -> Iterator[None]:
    """Everything done to the document inside is one undo step. If it fails, the document goes back to what it was."""
    before = tab.pdf.snapshot()
    try:
        yield
    except BaseException:
        tab.restore(before, tab.view.current_page() if hasattr(tab, "view") else 0)
        raise
    stack: Any = tab.undo
    top = stack.command(stack.index() - 1) if stack.index() else None
    if merge and isinstance(top, Step) and top.merge == merge and stack.index() == stack.count() and not stack.isClean():
        top.after = None
        return
    stack.push(Step(tab, text, State(before), tab.view.current_page() if hasattr(tab, "view") else 0, merge))
