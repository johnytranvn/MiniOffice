"""File commands, search, properties, settings, plugins and AI entry points."""
from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtWidgets import QFileDialog, QMessageBox

from minioffice.i18n import tr
from minioffice.modules.sheet import printing
from minioffice.modules.sheet.controllers.base import Controller
from minioffice.modules.sheet.workbook_io import cell_formula
from minioffice.office_compatibility.format_detector import DocFormat

DOWNLOADS = {"xlsx": tr("Excel (*.xlsx)"), "ods": tr("OpenDocument (*.ods)"), "xls": tr("Excel 97-2003 (*.xls)"), "csv": tr("CSV, trang tính đang mở (*.csv)"),
             "pdf": tr("PDF (*.pdf)")}


class FileController(Controller):
    def _window(self, name: str, *args: Any) -> None:
        fn = getattr(self.tab.window(), name, None)
        if callable(fn):
            fn(*args)

    def new(self) -> None:
        self._window("new_document", "sheet")

    def open(self) -> None:
        self._window("open_dialog")

    def open_path(self, path: str) -> None:
        self._window("open_path", path)

    def recent(self) -> list[str]:
        from minioffice.services.recent_files import list_recent

        out = []
        for item in list_recent():
            path = str(getattr(item, "path", item))
            if Path(path).suffix.lower() in (".xlsx", ".xlsm", ".xls", ".ods", ".csv"):
                out.append(path)
        return out[:12]

    def save(self) -> None:
        self.tab.finish_editing()
        self.tab.save()

    def save_as(self) -> None:
        self.tab.finish_editing()
        self.tab.save_as()

    def download(self, ext: str) -> None:
        """Write a copy in another format; the open document keeps its own file."""
        from minioffice.office_compatibility import document_exporter as dx
        from minioffice.ui.workers import run_task

        self.tab.finish_editing()
        if ext == "pdf":
            self.export_pdf()
            return
        start = str(self.tab.path.with_suffix("." + ext)) if self.tab.path else self.tab.display_name().lstrip("● ") + "." + ext
        out, _f = QFileDialog.getSaveFileName(self.tab, tr("Tải xuống dạng"), start, DOWNLOADS[ext])
        if not out:
            return
        path, fmt = Path(out if out.lower().endswith("." + ext) else f"{out}.{ext}"), DocFormat(ext)
        if self.tab.path is not None and path.resolve() == self.tab.path.resolve():
            self.tab.info(tr("Đây là tệp đang mở. Hãy dùng Lưu, hoặc chọn tên khác cho bản sao."))
            return
        if fmt == DocFormat.CSV:
            self.doc.wb.active = self.doc.wb.worksheets.index(self.ws)
        doc = self.tab.payload()
        run_task(self.tab, tr("Đang lưu {name}...", name=path.name), lambda: dx.export("sheet", doc, path, fmt),
                 lambda notes: (self.say(tr("Đã lưu bản sao: {path}", path=path)), self.tab.info("\n".join(notes)) if notes else None),
                 lambda e: QMessageBox.warning(self.tab, tr("Lưu thất bại"), str(e)))

    def close(self) -> None:
        tabs = getattr(self.tab.window(), "tabs", None)
        if tabs is not None:
            self._window("close_tab", tabs.indexOf(self.tab))

    # ----------------------------------------------------------- print
    def sheets_to_print(self, what: str) -> list[Any]:
        return [w for w in self.doc.wb.worksheets if w.sheet_state == "visible"] if what == "all" else [self.ws]

    def print(self) -> None:
        self.tab.finish_editing()
        from PySide6.QtPrintSupport import QPrintDialog, QPrinter

        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        dlg = QPrintDialog(printer, self.tab)
        dlg.setWindowTitle(tr("In"))
        dlg.setOption(QPrintDialog.PrintDialogOption.PrintPageRange, True)
        if dlg.exec():
            ranged = dlg.printRange() == QPrintDialog.PrintRange.PageRange
            self.print_with(printer, "sheet", dlg.fromPage() if ranged else 1, dlg.toPage() if ranged else 0)

    def print_with(self, printer: Any, what: str, first: int = 1, last: int = 0) -> int:
        try:
            n = printing.print_to(printer, self.doc, self.sheets_to_print(what), self._name(), first, last)
        except OSError as exc:
            self.tab.info(str(exc))
            return 0
        self.say(tr("Đã gửi {n} trang tới máy in", n=n) if n else tr("Trang tính trống, không có gì để in"))
        return n

    def _name(self) -> str:
        return self.tab.path.name if self.tab.path else self.tab.display_name().lstrip("● ")

    def preview(self) -> None:
        from minioffice.modules.sheet.dialogs.print_preview import PrintPreviewDialog

        self.tab.finish_editing()
        self.tab.run(PrintPreviewDialog(self.tab))

    def export_pdf(self) -> None:
        from minioffice.modules.sheet.dialogs.edit_dialogs import ChoiceDialog

        self.tab.finish_editing()
        what = "sheet"
        if len(self.sheets_to_print("all")) > 1:
            dlg = ChoiceDialog(tr("Xuất PDF"), {"sheet": tr("Trang tính đang mở"), "all": tr("Tất cả trang tính")}, self.tab)
            if not self.tab.run(dlg):
                return
            what = dlg.value()
        start = str(self.tab.path.with_suffix(".pdf")) if self.tab.path else "bang_tinh.pdf"
        out, _f = QFileDialog.getSaveFileName(self.tab, tr('Xuất PDF'), start, "PDF (*.pdf)")
        if out:
            self.write_pdf(out if out.lower().endswith(".pdf") else out + ".pdf", what)

    def write_pdf(self, path: str, what: str = "sheet") -> int:
        from PySide6.QtCore import Qt
        from PySide6.QtWidgets import QApplication, QProgressDialog

        box = QProgressDialog(tr("Đang xuất PDF..."), "", 0, 0, self.tab)
        box.setCancelButton(None)
        box.setWindowModality(Qt.WindowModality.WindowModal)
        box.setMinimumDuration(600)

        def progress(i: int, n: int) -> None:  # charts and fonts must be drawn in the GUI thread
            box.setMaximum(n)
            box.setValue(i)
            QApplication.processEvents()

        try:
            n = printing.export_pdf(path, self.doc, self.sheets_to_print(what), self._name(), progress)
        except OSError as exc:
            QMessageBox.warning(self.tab, tr("Xuất PDF"), str(exc))
            return 0
        finally:
            box.close()
            box.deleteLater()
        self.say(tr("Đã xuất PDF: {out}", out=path) if n else tr("Trang tính trống, không có gì để in"))
        return n

    # ---------------------------------------------------------- search
    def search(self) -> None:
        self.tab.left.show_page("search")

    def find(self) -> None:
        self._find(False)

    def replace(self) -> None:
        self._find(True)

    def _find(self, replace: bool) -> None:
        from minioffice.modules.sheet.dialogs.find_dialog import FindDialog

        if self.tab.find_dialog is None:
            self.tab.find_dialog = FindDialog(self.tab)
        self.tab.find_dialog.open_for(replace)

    def matches(self, needle: str, *, case: bool = False, whole: bool = False, formulas: bool = True, all_sheets: bool = False,
                limit: int = 100_000) -> list[tuple[Any, int, int]]:
        """Cells that contain *needle* in what they show or in their formula."""
        n = needle if case else needle.lower()
        fold = (lambda s: s) if case else str.lower
        test = (lambda s: fold(s) == n) if whole else (lambda s: n in fold(s))
        out = []
        for ws in self.doc.wb.worksheets if all_sheets else [self.ws]:
            m = self.tab.model_of(ws)
            for (r, c), cell in sorted(ws._cells.items()):
                if getattr(cell, "value", None) in (None, ""):
                    continue
                if test(m.display(r, c)) or (formulas and cell_formula(cell.value) and not m.formula_hidden(r, c) and test(cell.value)) or \
                        (not cell_formula(cell.value) and test(m.source_text(r, c))):
                    out.append((ws, r, c))
                    if len(out) >= limit:
                        return out
        return out

    def replace_in(self, cells: list[tuple[Any, int, int]], needle: str, new: str, *, case: bool = False, whole: bool = False) -> int:
        """Replace inside the entered content (formulas included); one undo step."""
        import re

        pat = re.compile(re.escape(needle), 0 if case else re.I)
        by_sheet: dict[int, tuple[Any, list]] = {}
        for ws, r, c in cells:
            m = self.tab.model_of(ws)
            src = m.source_text(r, c)
            out = new if whole and pat.fullmatch(src) else pat.sub(lambda _m: new, src)
            if out != src:
                by_sheet.setdefault(id(ws), (m, []))[1].append((r, c, m.parse(out, m.base_style(r, c).numfmt)))
        self.tab.undo.beginMacro(tr("Thay thế"))
        try:
            n = sum(len(items) for m, items in by_sheet.values() if m.set_values(items, tr("Thay thế")))
        finally:
            self.tab.undo.endMacro()
        return n

    # ------------------------------------------------------ properties
    def statistics(self) -> list[tuple[str, str]]:
        wb = self.doc.wb
        cells = sum(1 for w in wb.worksheets for c in w._cells.values() if getattr(c, "value", None) not in (None, ""))
        rows = [(tr("Trang tính"), str(len(wb.worksheets))), (tr("Ô có dữ liệu"), f"{cells:,}"),
                (tr("Công thức"), f"{sum(1 for _ in self.doc.all_formula_cells()):,}"), (tr("Tên đã đặt"), str(len(self.doc.names()))),
                (tr("Bảng"), str(sum(len(w.tables) for w in wb.worksheets))), (tr("Biểu đồ"), str(sum(len(w._charts) for w in wb.worksheets))),
                (tr("Hình ảnh"), str(sum(len(w._images) for w in wb.worksheets)))]
        if self.tab.path is not None:
            rows.append((tr("Tệp"), str(self.tab.path)))
        return rows

    def properties(self) -> None:
        from minioffice.modules.writer.dialogs import PropertiesDialog

        p = self.doc.wb.properties
        keys = {"title": "title", "author": "creator", "subject": "subject", "keywords": "keywords", "comments": "description"}
        dlg = PropertiesDialog({k: getattr(p, v) or "" for k, v in keys.items()}, self.statistics(), self.tab)
        if self.tab.run(dlg) and not self.tab.read_only:
            for k, v in dlg.values().items():
                if k in keys:
                    setattr(p, keys[k], v or None)
            self.tab.mark_dirty()

    def settings(self) -> None:
        from minioffice.modules.sheet.dialogs.view_dialogs import SheetSettingsDialog

        dlg = SheetSettingsDialog(self.tab)
        if self.tab.run(dlg):
            dlg.apply()

    def plugin_manager(self) -> None:
        from minioffice.modules.writer.dialogs import PluginDialog

        self.tab.run(PluginDialog(self.tab))

    # -------------------------------------------------------------- AI
    def ai(self, action: str) -> None:
        """Open the AI panel for the selection. Nothing is sent until AI is enabled and the user presses Send."""
        self._window("ai_run", action)

    def ai_settings(self) -> None:
        self._window("open_settings", "ai")
