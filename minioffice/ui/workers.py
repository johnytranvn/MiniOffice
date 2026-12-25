"""Run heavy document work off the GUI thread, with a progress dialog."""
from __future__ import annotations

import traceback
from collections.abc import Callable
from typing import Any

from PySide6.QtCore import QObject, QRunnable, Qt, QThreadPool, QTimer, Signal
from PySide6.QtWidgets import QProgressDialog, QWidget

from minioffice.core.logger import get_logger

log = get_logger("workers")


class _Signals(QObject):
    done = Signal(object)
    failed = Signal(object, str)
    progress = Signal(int, str)


class Task(QRunnable):
    def __init__(self, fn: Callable[..., Any], with_progress: bool = False) -> None:
        super().__init__()
        self.fn = fn
        self.with_progress = with_progress
        self.signals = _Signals()
        self.setAutoDelete(False)

    def run(self) -> None:  # executed in a worker thread
        try:
            if self.with_progress:
                result = self.fn(lambda pct, msg="": self.signals.progress.emit(int(pct), msg))
            else:
                result = self.fn()
        except Exception as exc:  # noqa: BLE001 - reported to the UI
            log.exception("Background task failed")
            self.signals.failed.emit(exc, traceback.format_exc())
            return
        self.signals.done.emit(result)


_alive: set[Task] = set()


def run_task(parent: QWidget | None, label: str, fn: Callable[..., Any],
             on_done: Callable[[Any], None], on_error: Callable[[Exception], None] | None = None,
             with_progress: bool = False, show_after_ms: int = 300) -> Task:
    """Run *fn* in the thread pool; callbacks run on the GUI thread.

    A modal progress dialog appears if the task takes longer than *show_after_ms*.
    """
    task = Task(fn, with_progress)
    _alive.add(task)
    dlg = QProgressDialog(label, None, 0, 0 if not with_progress else 100, parent)
    dlg.setWindowTitle("MiniOffice")
    dlg.setWindowModality(Qt.WindowModality.WindowModal)
    dlg.setMinimumDuration(0)
    dlg.setCancelButton(None)
    dlg.setAutoClose(False)
    dlg.reset()
    dlg.hide()
    timer = QTimer(dlg)
    timer.setSingleShot(True)
    timer.timeout.connect(dlg.show)
    timer.start(show_after_ms)

    def finish() -> None:
        timer.stop()
        dlg.close()
        dlg.deleteLater()
        _alive.discard(task)

    def done(result: Any) -> None:
        finish()
        on_done(result)

    def failed(exc: Exception, _tb: str) -> None:
        finish()
        if on_error:
            on_error(exc)

    def progress(pct: int, msg: str) -> None:
        dlg.setMaximum(100)
        dlg.setValue(pct)
        if msg:
            dlg.setLabelText(msg)

    task.signals.done.connect(done, Qt.ConnectionType.QueuedConnection)
    task.signals.failed.connect(failed, Qt.ConnectionType.QueuedConnection)
    task.signals.progress.connect(progress, Qt.ConnectionType.QueuedConnection)
    QThreadPool.globalInstance().start(task)
    return task
