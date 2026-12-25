"""Base class for document tabs (Writer, Sheet, Slides, PDF)."""
from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtCore import Signal
from PySide6.QtWidgets import QFileDialog, QMessageBox, QWidget

from minioffice.core.logger import get_logger
from minioffice.office_compatibility import document_exporter as dx
from minioffice.office_compatibility.compatibility_checker import CompatibilityReport, inspect
from minioffice.office_compatibility.conversion_manager import ConversionError
from minioffice.office_compatibility.document_importer import ImportedDocument
from minioffice.office_compatibility.format_detector import DocFormat
from minioffice.office_compatibility.loss_warning import build_warning

from minioffice.i18n import tr

log = get_logger("ui.document_tab")


class DocumentTab(QWidget):
    module_key = ""
    module_title = ""
    default_ext = ""
    titleChanged = Signal()
    statusMessage = Signal(str)
    savedAs = Signal(str)

    # Save in a worker thread (Sheet/Slides). Writer saves on the GUI thread
    # because QTextDocument must not be read while the editor repaints it.
    save_in_thread = False

    def __init__(self, imported: ImportedDocument | None = None, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.imported = imported
        self.path: Path | None = imported.original_path if imported else None
        self.source_format: DocFormat = imported.source_format if imported else DocFormat.UNKNOWN
        self.report: CompatibilityReport | None = imported.report if imported else None
        self.untitled_index = 0

    # ------------------------------------------------------------ to override
    def is_modified(self) -> bool:
        return False

    def set_unmodified(self) -> None:
        pass

    def payload(self) -> Any:
        raise NotImplementedError

    def extra_save_notes(self, fmt: DocFormat) -> list[str]:
        return []

    def after_save(self, path: Path, fmt: DocFormat) -> None:
        pass

    def ai_context_text(self) -> str:
        return ""

    def ai_insert_text(self, text: str) -> bool:
        return False

    # ----------------------------------------------------------------- naming
    def display_name(self) -> str:
        if self.path is not None:
            name = self.path.name
        else:
            name = f"{self.module_title} {self.untitled_index or ''}".strip()
        return ("● " if self.is_modified() else "") + name

    def _emit_title(self, *_args: object) -> None:
        self.titleChanged.emit()

    # ------------------------------------------------------------------ save
    def save(self) -> bool:
        if self.module_key not in dx.SAVE_FORMATS:
            return False
        if self.path is None or self.source_format not in dx.SAVE_FORMATS[self.module_key]:
            return self.save_as()
        return self.save_to(self.path, self.source_format)

    def save_as(self) -> bool:
        if self.module_key not in dx.SAVE_FORMATS:
            return False
        formats = dx.SAVE_FORMATS[self.module_key]
        filters = [dx.FILTER_TEXT[f] for f in formats]
        current = self.source_format if self.source_format in formats else dx.NATIVE[self.module_key]
        start = str(self.path.with_suffix("." + current.value)) if self.path else self.display_name().lstrip("● ") + "." + current.value
        path_str, chosen = QFileDialog.getSaveFileName(self, tr('Lưu thành'), start, ";;".join(filters), dx.FILTER_TEXT[current])
        if not path_str:
            return False
        path = Path(path_str)
        fmt = next((f for f in formats if dx.FILTER_TEXT[f] == chosen), current)
        if path.suffix.lower() != "." + fmt.value and dx.format_for_path(path, fmt) not in formats:
            path = path.with_suffix(path.suffix + "." + fmt.value if path.suffix else "." + fmt.value)
        else:
            fmt = dx.format_for_path(path, fmt)
        return self.save_to(path, fmt)

    def save_to(self, path: Path, fmt: DocFormat) -> bool:
        from minioffice.ui.dialogs.loss_warning_dialog import LossWarningDialog

        warning = build_warning(self.report, self.source_format, fmt, self.extra_save_notes(fmt))
        overwriting_original = self.path is not None and path.resolve() == self.path.resolve()
        if warning.needed or (warning.severity == "info" and overwriting_original and fmt != self.source_format):
            dlg = LossWarningDialog(warning, overwriting_original, self)
            choice = dlg.exec_choice()
            if choice == "cancel":
                return False
            if choice == "copy":
                return self.save_as()
        return self._do_save(path, fmt)

    def _do_save(self, path: Path, fmt: DocFormat) -> bool:
        def work() -> list[str]:
            return dx.export(self.module_key, self.payload(), path, fmt)

        def ok(warnings: list[str]) -> None:
            self._finish_save(path, fmt, warnings)

        if self.save_in_thread:
            from PySide6.QtCore import QEventLoop

            from minioffice.ui.workers import run_task

            loop = QEventLoop()
            outcome = {"ok": False}

            def done(w: list[str]) -> None:
                outcome["ok"] = True
                loop.quit()
                ok(w)

            def err(exc: Exception) -> None:
                loop.quit()
                self._save_error(exc)

            run_task(self, tr('Đang lưu {name}...', name=path.name), work, done, err)
            loop.exec()  # wait so that callers (e.g. close prompts) get the real result
            return outcome["ok"]
        try:
            warnings = work()
        except Exception as exc:  # noqa: BLE001
            self._save_error(exc)
            return False
        ok(warnings)
        return True

    def _save_error(self, exc: Exception) -> None:
        self._save_failed = True
        log.warning("Save failed: %s", exc)
        msg = str(exc) if isinstance(exc, (ConversionError, OSError)) or exc.__class__.__name__ == "FileAccessError" \
            else f"{type(exc).__name__}: {exc}"
        QMessageBox.critical(self, tr('Lưu thất bại'), tr('Không thể lưu tài liệu.\n\n{msg}\n\nFile gốc không bị thay đổi.', msg=msg))

    def _finish_save(self, path: Path, fmt: DocFormat, warnings: list[str]) -> None:
        from minioffice.services.recent_files import add_recent

        self.path = path
        self.source_format = fmt
        self.set_unmodified()
        try:
            if fmt in (DocFormat.DOCX, DocFormat.XLSX, DocFormat.XLSM, DocFormat.PPTX):
                self.report = inspect(path, fmt)
        except Exception:  # noqa: BLE001
            pass
        try:
            add_recent(path)
        except Exception:  # noqa: BLE001
            log.warning("Could not update recent files")
        self.after_save(path, fmt)
        self.titleChanged.emit()
        self.savedAs.emit(str(path))
        self.statusMessage.emit(tr('Đã lưu: {path}', path=path))
        if warnings:
            QMessageBox.information(self, tr('Lưu xong (có lưu ý)'), "\n".join(dict.fromkeys(warnings)))

    def maybe_close(self) -> bool:
        if not self.is_modified():
            return True
        box = QMessageBox(self)
        box.setWindowTitle("MiniOffice")
        box.setIcon(QMessageBox.Icon.Question)
        box.setText(tr('Lưu thay đổi cho "{v}" trước khi đóng?', v=self.display_name().lstrip('● ')))
        save = box.addButton(tr('Lưu'), QMessageBox.ButtonRole.AcceptRole)
        discard = box.addButton(tr('Không lưu'), QMessageBox.ButtonRole.DestructiveRole)
        box.addButton(tr('Hủy'), QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(save)
        box.exec()
        clicked = box.clickedButton()
        if clicked is save:
            return self.save()
        return clicked is discard

    def close_resources(self) -> None:
        """Release file handles etc. when the tab closes."""
