"""Long work on a copy of the document: in a worker thread, with progress and a Cancel button. The caller waits, the window stays alive."""
from __future__ import annotations

from typing import Any, Callable

from PySide6.QtCore import QEventLoop, QObject, Qt, QThreadPool, QTimer, Signal
from PySide6.QtWidgets import QApplication, QProgressDialog, QWidget

from minioffice.i18n import tr
from minioffice.ui.workers import Task


class Cancelled(Exception):
    """The user pressed Cancel; nothing was changed."""


class _Steps(QObject):
    moved = Signal(int, int)


def _box(parent: QWidget | None, label: str, cancel: bool) -> QProgressDialog:
    dlg = QProgressDialog(label, tr("Hủy") if cancel else "", 0, 0, parent)
    if not cancel:
        dlg.setCancelButton(None)
    dlg.setWindowTitle("MiniPDF")
    dlg.setWindowModality(Qt.WindowModality.WindowModal)
    dlg.setAutoClose(False)
    dlg.setAutoReset(False)
    dlg.setMinimumDuration(1_000_000)          # shown by the timer
    return dlg


def wait(parent: QWidget | None, label: str, fn: Callable[[Callable[[int, int], None]], Any], cancel: bool = True, show_after: int = 350) -> Any:
    """Result of ``fn(progress)``; its exceptions are raised here. ``progress(done, total)`` stops the work after Cancel."""
    stop = {"now": False}
    steps = _Steps()

    def progress(done: int, total: int) -> None:
        if stop["now"]:
            raise Cancelled
        steps.moved.emit(done, total)

    def work() -> tuple[bool, Any]:
        try:
            return True, fn(progress)
        except BaseException as exc:  # noqa: BLE001 - raised again in the caller
            return False, exc

    dlg = _box(parent, label, cancel)
    loop, got = QEventLoop(), []

    def moved(done: int, total: int) -> None:
        dlg.setMaximum(total)
        dlg.setValue(done)

    def cancelled() -> None:
        stop["now"] = True
        dlg.setLabelText(tr("Đang dừng..."))
        dlg.show()

    steps.moved.connect(moved, Qt.ConnectionType.QueuedConnection)
    dlg.canceled.connect(cancelled)
    task = Task(work)
    task.signals.done.connect(lambda r: (got.append(r), loop.quit()), Qt.ConnectionType.QueuedConnection)
    timer = QTimer()
    timer.setSingleShot(True)
    timer.timeout.connect(dlg.show)
    timer.start(show_after)
    QThreadPool.globalInstance().start(task)
    loop.exec()
    timer.stop()
    dlg.canceled.disconnect(cancelled)
    dlg.close()
    dlg.deleteLater()
    ok, value = got[0]
    if ok:
        return value
    raise value


class Steps:
    """Progress for work that must stay in the GUI thread (printing, text layout); use as a context manager and call it with (done, total)."""

    def __init__(self, parent: QWidget | None, label: str, cancel: bool = True) -> None:
        self.dlg = _box(parent, label, cancel)
        self.dlg.setMinimumDuration(500)

    def __enter__(self) -> "Steps":
        return self

    def __call__(self, done: int, total: int) -> None:
        self.dlg.setMaximum(total)
        self.dlg.setValue(done)
        QApplication.processEvents()
        if self.dlg.wasCanceled():
            raise Cancelled

    def __exit__(self, *_exc: Any) -> None:
        self.dlg.close()
        self.dlg.deleteLater()
