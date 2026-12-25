"""Base class of the PDF controllers: they carry out commands on the document and know nothing about buttons."""
from __future__ import annotations

from pathlib import Path
from typing import TYPE_CHECKING, Any, Callable

import pymupdf
from PySide6.QtWidgets import QFileDialog

from minioffice.core.logger import get_logger
from minioffice.i18n import tr
from minioffice.modules.pdf import tasks
from minioffice.modules.pdf.pdf_io import PdfError

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.pdf.controllers import PdfController
    from minioffice.modules.pdf.widget import PdfTab

log = get_logger("pdf")


class Controller:
    def __init__(self, hub: "PdfController") -> None:
        self.hub = hub
        self.tab: "PdfTab" = hub.tab

    @property
    def doc(self) -> pymupdf.Document:
        return self.tab.pdf.doc

    @property
    def view(self) -> Any:
        return self.tab.view

    @property
    def tools(self) -> Any:
        return self.tab.view.tools

    @property
    def pno(self) -> int:
        return self.tab.view.current_page()

    def say(self, text: str) -> None:
        self.tab.statusMessage.emit(text)

    def problem(self, title: str, exc: Exception) -> None:
        """Tell the user what went wrong, in words."""
        if isinstance(exc, tasks.Cancelled):
            self.say(tr("Đã hủy, không có gì thay đổi"))
            return
        if not isinstance(exc, (PdfError, OSError, ValueError)):
            log.exception("%s failed", title, exc_info=exc)
        self.tab.warn(title, str(exc) if isinstance(exc, (PdfError, OSError, ValueError)) and str(exc) else f"{type(exc).__name__}: {exc}")

    def do(self, text: str, fn: Callable[[], Any], pages: list[int] | None = None, what: str = "modify", merge: str = "") -> bool:
        """Change the document as one undo step. *pages*: whose picture changes (None: all, or their order). False when it was refused or failed; the document is then as before."""
        if not self.tab.may_change(what):
            return False
        try:
            with self.tab.change(text, pages, merge):
                fn()
        except Exception as exc:  # noqa: BLE001 - the step has been taken back
            self.problem(text, exc)
            return False
        return True

    def work(self, title: str, fn: Callable[[Callable[[int, int], None]], Any], cancel: bool = True) -> Any | None:
        """Run *fn(progress)* in a worker thread and wait; None when it failed or was cancelled."""
        try:
            return tasks.wait(self.tab, title + "...", fn, cancel)
        except Exception as exc:  # noqa: BLE001
            self.problem(title, exc)
            return None

    # ----------------------------------------------------------- files
    def folder(self) -> str:
        return str(self.tab.path.parent) if self.tab.path else ""

    def name(self) -> str:
        return self.tab.path.stem if self.tab.path else self.tab.display_name().lstrip("● ").strip()

    def start(self, tail: str) -> str:
        """Suggested name of a new file next to the document."""
        return str(Path(self.folder()) / (self.name() + tail))

    def ask_save(self, title: str, start: str, pattern: str, ext: str) -> Path | None:
        """Where to save; never the document itself."""
        out = QFileDialog.getSaveFileName(self.tab, title, start, pattern)[0]
        if not out:
            return None
        p = Path(out if out.lower().endswith("." + ext) else f"{out}.{ext}")
        if self.tab.path is not None and p.resolve() == self.tab.path.resolve():
            self.tab.info(tr("Đây là tệp đang mở. Hãy chọn tên khác."))
            return None
        return p

    def ask_open(self, title: str, pattern: str) -> Path | None:
        got = QFileDialog.getOpenFileName(self.tab, title, self.folder(), pattern)[0]
        return Path(got) if got else None
