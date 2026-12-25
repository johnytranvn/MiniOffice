"""File commands, printing and exporting, properties, settings, plugins and AI entry points."""
from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox, QProgressDialog

from minioffice.i18n import tr
from minioffice.modules.slides import objects, printing
from minioffice.modules.slides.controllers.base import Controller
from minioffice.office_compatibility.format_detector import DocFormat

COPIES = {"pptx": tr("PowerPoint (*.pptx)"), "odp": tr("OpenDocument (*.odp)"), "ppt": tr("PowerPoint 97-2003 (*.ppt)")}


class FileController(Controller):
    def _window(self, name: str, *args: Any) -> None:
        fn = getattr(self.tab.window(), name, None)
        if callable(fn):
            fn(*args)

    def new(self) -> None:
        self._window("new_document", "slides")

    def open(self) -> None:
        self._window("open_dialog")

    def open_path(self, path: str) -> None:
        self._window("open_path", path)

    def recent(self) -> list[str]:
        from minioffice.services.recent_files import list_recent

        out = [str(getattr(x, "path", x)) for x in list_recent()]
        return [p for p in out if Path(p).suffix.lower() in (".pptx", ".ppt", ".odp")][:12]

    def save(self) -> None:
        self.tab.finish_editing()
        self.tab.save()

    def save_as(self) -> None:
        self.tab.finish_editing()
        self.tab.save_as()

    def _start_name(self, ext: str) -> str:
        return str(self.tab.path.with_suffix("." + ext)) if self.tab.path else self.name() + "." + ext

    def name(self) -> str:
        return self.tab.path.stem if self.tab.path else self.tab.display_name().lstrip("● ").strip()

    def save_copy(self) -> None:
        """A copy as PPTX; the open presentation keeps its own file."""
        self.export("pptx")

    def export(self, ext: str) -> None:
        from minioffice.office_compatibility import document_exporter as dx
        from minioffice.ui.workers import run_task

        self.tab.finish_editing()
        start = self._start_name(ext)
        if ext == "pptx":
            start = str(Path(start).with_name(Path(start).stem + " - " + tr("bản sao") + ".pptx"))
        out = QFileDialog.getSaveFileName(self.tab, tr("Lưu bản sao"), start, COPIES[ext])[0]
        if not out:
            return
        path, fmt = Path(out if out.lower().endswith("." + ext) else f"{out}.{ext}"), DocFormat(ext)
        if self.tab.path is not None and path.resolve() == self.tab.path.resolve():
            self.tab.info(tr("Đây là tệp đang mở. Hãy dùng Lưu, hoặc chọn tên khác cho bản sao."))
            return
        doc = self.tab.payload()
        run_task(self.tab, tr("Đang lưu {name}...", name=path.name), lambda: dx.export("slides", doc, path, fmt),
                 lambda notes: (self.say(tr("Đã lưu bản sao: {path}", path=path)), self.tab.info("\n".join(notes)) if notes else None),
                 lambda e: QMessageBox.warning(self.tab, tr("Lưu thất bại"), str(e)))

    def close(self) -> None:
        tabs = getattr(self.tab.window(), "tabs", None)
        if tabs is not None:
            self._window("close_tab", tabs.indexOf(self.tab))

    # ----------------------------------------------------------- print
    def print(self, layout: str = "slides", mode: str = "color", spec: str = "", frame: bool = False) -> None:
        from PySide6.QtPrintSupport import QPrintDialog, QPrinter

        self.tab.finish_editing()
        try:
            pages = printing.Pages(self.doc, self.renderer, layout, printing.indices(self.doc, spec), mode, frame)
        except ValueError as exc:
            self.tab.info(str(exc))
            return
        if not pages.count:
            self.say(tr("Không có slide nào để in"))
            return
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        dlg = QPrintDialog(printer, self.tab)
        dlg.setWindowTitle(tr("In"))
        dlg.setOption(QPrintDialog.PrintDialogOption.PrintPageRange, True)
        if dlg.exec():
            ranged = dlg.printRange() == QPrintDialog.PrintRange.PageRange
            self.print_with(printer, pages, dlg.fromPage() if ranged else 1, dlg.toPage() if ranged else 0)

    def print_with(self, printer: Any, pages: printing.Pages, first: int = 1, last: int = 0) -> int:
        try:
            n = printing.print_to(printer, pages, first, last)
        except OSError as exc:
            self.tab.info(str(exc))
            return 0
        self.say(tr("Đã gửi {n} trang tới máy in", n=n) if n else tr("Không có slide nào để in"))
        return n

    def preview(self) -> None:
        from minioffice.modules.slides.dialogs.print_preview import PrintPreviewDialog

        self.tab.finish_editing()
        self.tab.run(PrintPreviewDialog(self.tab))

    # ---------------------------------------------------------- export
    def export_pdf(self, layout: str = "slides", mode: str = "color", spec: str = "", frame: bool = False) -> None:
        self.tab.finish_editing()
        out = QFileDialog.getSaveFileName(self.tab, tr('Xuất PDF'), self._start_name("pdf"), "PDF (*.pdf)")[0]
        if out:
            self.write_pdf(out if out.lower().endswith(".pdf") else out + ".pdf", layout, mode, spec, frame)

    def _progress(self, text: str) -> tuple[Any, Any]:
        box = QProgressDialog(text, "", 0, 0, self.tab)
        box.setCancelButton(None)
        box.setWindowModality(Qt.WindowModality.WindowModal)
        box.setMinimumDuration(600)

        def step(i: int, n: int) -> None:  # text must be laid out in the GUI thread
            box.setMaximum(n)
            box.setValue(i)
            QApplication.processEvents()
        return box, step

    def write_pdf(self, path: str, layout: str = "slides", mode: str = "color", spec: str = "", frame: bool = False) -> int:
        box, step = self._progress(tr("Đang xuất PDF..."))
        try:
            pages = printing.Pages(self.doc, self.renderer, layout, printing.indices(self.doc, spec), mode, frame)
            n = printing.write_pdf(pages, Path(path), self.name(), step)
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self.tab, tr("Xuất PDF"), str(exc))
            return 0
        finally:
            box.close()
            box.deleteLater()
        self.say(tr("Đã xuất PDF: {out}", out=path) if n else tr("Không có slide nào để in"))
        return n

    def export_images(self) -> None:
        from minioffice.modules.slides.dialogs.slide_dialogs import ImagesDialog

        self.tab.finish_editing()
        dlg = ImagesDialog(len(self.doc), self.tab)
        if self.tab.run(dlg):
            folder = QFileDialog.getExistingDirectory(self.tab, tr("Chọn thư mục để lưu ảnh"), str(self.tab.path.parent) if self.tab.path else "")
            if folder:
                ext, width, what = dlg.values()
                items = [self.tab.current_index()] if what == "current" else list(range(len(self.doc)))
                self.write_images(str(Path(folder) / self.name()) if len(items) > 1 else folder, ext, width, items)

    def write_images(self, folder: str, ext: str = "png", width: int = 1920, items: list[int] | None = None) -> list[Path]:
        items = list(range(len(self.doc))) if items is None else items
        box, step = self._progress(tr("Đang xuất ảnh..."))
        made: list[Path] = []
        try:
            for path in printing.write_images(self.doc, self.renderer, Path(folder), ext, width, items):
                made.append(path)
                step(len(made), len(items))
        except OSError as exc:
            QMessageBox.warning(self.tab, tr("Xuất ảnh"), str(exc))
        finally:
            box.close()
            box.deleteLater()
        self.say(tr("Đã xuất {n} ảnh vào {folder}", n=len(made), folder=folder))
        return made

    # ------------------------------------------------------ properties
    def statistics(self) -> list[tuple[str, str]]:
        kinds: dict[str, int] = {}
        for s in self.doc.slides:
            for e in objects.objects(s):
                k = objects.kind_of(objects.core(e))
                kinds[k] = kinds.get(k, 0) + 1
        words = sum(len(t.split()) for t in [self.tab.all_text()])
        w, h = self.doc.size
        rows = [(tr("Slide"), str(len(self.doc))), (tr("Slide ẩn"), str(sum(1 for s in self.doc.slides if self.doc.is_hidden(s)))), (tr("Khổ slide"), f"{w / 360000:.2f} × {h / 360000:.2f} cm"),
                (tr("Số từ"), f"{words:,}")]
        rows += [(objects.KIND_NAMES[k], str(n)) for k, n in kinds.items() if k in objects.KIND_NAMES]
        if self.tab.path is not None:
            rows.append((tr("Tệp"), str(self.tab.path)))
        return rows

    def properties(self) -> None:
        from minioffice.modules.writer.dialogs import PropertiesDialog

        p = self.doc.prs.core_properties
        keys = ("title", "author", "subject", "keywords", "comments")
        dlg = PropertiesDialog({k: getattr(p, k) or "" for k in keys}, self.statistics(), self.tab)
        if self.tab.run(dlg) and not self.tab.read_only:
            for k, v in dlg.values().items():
                if k in keys:
                    setattr(p, k, (v or "")[:255])
            self.tab.mark_dirty()

    def settings(self) -> None:
        from minioffice.modules.slides.dialogs.slide_dialogs import SettingsDialog

        dlg = SettingsDialog(self.tab)
        if self.tab.run(dlg):
            dlg.apply()

    def plugin_manager(self) -> None:
        from minioffice.modules.writer.dialogs import PluginDialog

        self.tab.run(PluginDialog(self.tab))

    # -------------------------------------------------------------- AI
    def ai(self, action: str) -> None:
        """Open the AI panel. Nothing is sent until AI is enabled and the user presses Send."""
        self._window("ai_run", action)

    def ai_settings(self) -> None:
        self._window("open_settings", "ai")
