"""File commands, printing, properties, sharing, settings, plugins and AI entry points."""
from __future__ import annotations

import sys
from pathlib import Path
from typing import Any
from urllib.parse import quote

import pymupdf
from PySide6.QtCore import QMimeData, QRectF, QUrl
from PySide6.QtGui import QDesktopServices, QGuiApplication, QPainter
from PySide6.QtWidgets import QFileDialog

from minioffice.core.file_manager import human_size, safe_save
from minioffice.i18n import tr
from minioffice.modules.pdf import outline, pdf_io, security, tasks
from minioffice.modules.pdf.controllers.base import Controller


class FileController(Controller):
    def _window(self, name: str, *args: Any) -> None:
        fn = getattr(self.tab.window(), name, None)
        if callable(fn):
            fn(*args)

    def new_blank(self) -> None:
        """One empty A4 page."""
        self.tab.open_new(pdf_io.new_pdf(), "")

    def new(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import BlankDialog

        dlg = BlankDialog(None, self.tab)
        if self.tab.run(dlg):
            (w, h), n, _b = dlg.values()
            self.tab.open_new(pdf_io.new_pdf(n, w, h), "")

    def open(self) -> None:
        self._window("open_dialog")

    def open_path(self, path: str) -> None:
        self._window("open_path", path)

    def recent(self) -> list[str]:
        from minioffice.services.recent_files import list_recent

        return [p for p in (str(getattr(x, "path", x)) for x in list_recent()) if p.lower().endswith(".pdf")][:12]

    def save(self) -> None:
        self.tools.finish_editor()
        self.tab.save()

    def save_as(self) -> None:
        self.tools.finish_editor()
        self.tab.save_as()

    def close(self) -> None:
        tabs = getattr(self.tab.window(), "tabs", None)
        if tabs is not None:
            self._window("close_tab", tabs.indexOf(self.tab))

    def save_copy(self) -> None:
        self.tools.finish_editor()
        p = self.ask_save(tr("Lưu bản sao"), self.start(" - " + tr("bản sao") + ".pdf"), "PDF (*.pdf)", "pdf")
        if p is not None and self.tab.write_file(p):
            self.say(tr("Đã lưu bản sao: {path}", path=p))

    # ----------------------------------------------------------- print
    def print(self) -> None:
        from PySide6.QtPrintSupport import QPrintDialog, QPrinter

        self.tools.finish_editor()
        if not self.tab.allowed("print"):
            return
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        printer.setDocName(self.name())
        dlg = QPrintDialog(printer, self.tab)
        dlg.setWindowTitle(tr("In"))
        dlg.setMinMax(1, self.doc.page_count)
        dlg.setOption(QPrintDialog.PrintDialogOption.PrintPageRange, True)
        if dlg.exec():
            ranged = dlg.printRange() == QPrintDialog.PrintRange.PageRange
            self.print_to(printer, dlg.fromPage() if ranged else 1, dlg.toPage() if ranged else self.doc.page_count)

    def print_to(self, printer: Any, first: int, last: int) -> int:
        """Draw the pages, fitted and centred, on a printer (or a PDF printer). Returns how many."""
        from minioffice.modules.pdf.workspace.pdf_view import qimage

        p = QPainter()
        if not p.begin(printer):
            self.tab.warn(tr("In"), tr("Không mở được máy in"))
            return 0
        n, todo = 0, list(range(max(1, first) - 1, min(last or self.doc.page_count, self.doc.page_count)))
        try:
            with tasks.Steps(self.tab, tr("Đang in...")) as step:
                for i in todo:
                    step(n, len(todo))
                    if n:
                        printer.newPage()
                    area = QRectF(p.viewport())
                    page = self.doc[i]
                    turn = 90 if (page.rect.width > page.rect.height) != (area.width() > area.height()) else 0
                    m = pymupdf.Matrix(turn) if turn else pymupdf.Matrix(1, 1)
                    r = page.rect * m
                    fit = min(area.width() / r.width, area.height() / r.height)
                    fit = min(fit, printer.resolution() / 72) if min(area.width() / r.width, area.height() / r.height) > printer.resolution() / 72 else fit
                    z = min(fit, 300 / 72)
                    im = qimage(page.get_pixmap(matrix=m * pymupdf.Matrix(z, z), alpha=False))
                    w, h = r.width * fit, r.height * fit
                    p.drawImage(QRectF((area.width() - w) / 2, (area.height() - h) / 2, w, h), im)
                    n += 1
        except tasks.Cancelled:
            printer.abort()
            self.say(tr("Đã hủy in"))
            return 0
        finally:
            p.end()
        self.say(tr("Đã gửi {n} trang tới máy in", n=n))
        return n

    # ------------------------------------------------------ properties
    def statistics(self) -> list[tuple[str, str]]:
        d, m = self.doc, self.doc.metadata or {}
        r = d[self.pno].rect
        rows = [(tr("Số trang##count"), str(d.page_count)), (tr("Khổ trang"), f"{r.width / 72 * 25.4:.0f} × {r.height / 72 * 25.4:.0f} mm"), (tr("Phiên bản##pdf"), m.get("format") or "PDF")]
        if m.get("creator") or m.get("producer"):
            rows.append((tr("Tạo bởi"), " / ".join(x for x in (m.get("creator"), m.get("producer")) if x)))
        s = self.tab.pdf.security
        rows.append((tr("Bảo vệ##security"), s.method or tr("Không##none")))
        if self.tab.path is not None and self.tab.path.exists():
            rows += [(tr("Dung lượng"), human_size(self.tab.path.stat().st_size)), (tr("Tệp"), str(self.tab.path))]
        return rows

    def properties(self) -> None:
        from minioffice.modules.writer.dialogs import PropertiesDialog

        m = self.doc.metadata or {}
        keys = ("title", "author", "subject", "keywords")
        old = {k: m.get(k) or "" for k in keys}
        dlg = PropertiesDialog(old, self.statistics(), self.tab)
        dlg.edits["comments"].setEnabled(False)          # PDF has no such entry
        for e in dlg.edits.values():
            e.setReadOnly(self.tab.read_only)
        if self.tab.run(dlg) and not self.tab.read_only:
            new = {k: v for k, v in dlg.values().items() if k in keys}
            if new != old:
                self.set_metadata(new)

    def set_metadata(self, values: dict[str, str]) -> bool:
        def work() -> None:
            m = {k: v for k, v in (self.doc.metadata or {}).items() if k not in ("format", "encryption")}
            self.doc.set_metadata({**m, **values, "modDate": pymupdf.get_pdf_now()})
            if self.doc.get_xml_metadata():
                self.doc.del_xml_metadata()            # would still show the old values
        return self.do(tr("Thuộc tính tài liệu"), work, [])

    # ------------------------------------------------------ attachments
    def attach(self) -> None:
        p = self.ask_open(tr("Đính kèm tệp"), tr("Mọi tệp") + " (*)") if self.tab.may_change("modify") else None
        if p is not None:
            try:
                data = p.read_bytes()
            except OSError as exc:
                self.problem(tr("Đính kèm tệp"), exc)
                return
            self.do(tr("Đính kèm tệp"), lambda: outline.attach(self.doc, p.name, data), [])

    def save_attachment(self, key: str) -> None:
        """Only saved, never opened: attached files can carry programs."""
        name = next((x["name"] for x in outline.files(self.doc) if x["key"] == key), key)
        name = Path(name.replace("\\", "/")).name or "tep"
        out = QFileDialog.getSaveFileName(self.tab, tr("Lưu tệp đính kèm"), str(Path(self.folder()) / name))[0]
        if out:
            try:
                data = outline.file_bytes(self.doc, key)
                safe_save(out, lambda tmp: tmp.write_bytes(data))
            except Exception as exc:  # noqa: BLE001 - damaged attachment
                self.problem(tr("Lưu tệp đính kèm"), exc)
                return
            self.say(tr("Đã lưu {path}", path=out))

    def detach(self, key: str) -> None:
        self.do(tr("Xóa tệp đính kèm"), lambda: outline.detach(self.doc, key), [])

    # ----------------------------------------------------------- share
    def _saved(self) -> bool:
        """Sharing works on the file: it must exist and be up to date."""
        if self.tab.path is None or self.tab.is_modified():
            if not self.tab.ask(tr("Chia sẻ"), tr("Cần lưu tài liệu trước. Lưu bây giờ?")):
                return False
            return self.tab.save()
        return True

    def copy_path(self) -> None:
        if self.tab.path is None:
            self.say(tr("Tài liệu chưa được lưu nên chưa có đường dẫn"))
            return
        QGuiApplication.clipboard().setText(str(self.tab.path))
        self.say(tr("Đã chép đường dẫn: {path}", path=self.tab.path))

    def share(self) -> None:
        """The file itself goes to the clipboard, to be pasted into a chat, a mail or a folder."""
        if self._saved():
            data = QMimeData()
            data.setUrls([QUrl.fromLocalFile(str(self.tab.path))])
            QGuiApplication.clipboard().setMimeData(data)
            self.tab.info(tr("Đã chép tệp vào bộ nhớ tạm. Nhấn Ctrl+V trong cửa sổ chat, email hoặc thư mục để dán tệp.\n\nMiniPDF chưa gửi tệp đi đâu."))

    def email(self) -> None:
        if self._saved():
            QDesktopServices.openUrl(QUrl(f"mailto:?subject={quote(self.tab.path.stem)}"))
            self.reveal(self.tab.path)
            self.tab.info(tr("Đã nhờ phần mềm email mở thư mới và mở thư mục chứa tệp. Hãy kéo tệp vào thư rồi tự gửi; MiniPDF không gửi thay bạn."))

    @staticmethod
    def reveal(path: Path) -> None:
        if sys.platform == "win32":
            import subprocess

            subprocess.Popen(["explorer", "/select,", str(path)])  # noqa: S603, S607
        else:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(path.parent)))

    def compress(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import CompressDialog

        dlg = CompressDialog(self.tab)
        if not self.tab.run(dlg):
            return
        p = self.ask_save(tr("Lưu bản nén"), self.start("_nen.pdf"), "PDF (*.pdf)", "pdf")
        if p is not None:
            got = self.write_compressed(p, dlg.level())
            if got:
                a, b = got
                self.tab.info(tr("Đã lưu {path}\n\nTrước: {a}\nSau: {b} (giảm {c}%)", path=p, a=human_size(a), b=human_size(b), c=round(100 - 100 * b / a)) if b < a * 0.99
                              else tr("Tài liệu này đã gọn sẵn, nén thêm không nhỏ đi nên không tạo tệp mới."))

    def write_compressed(self, path: Path, level: str) -> tuple[int, int] | None:
        """(size before, size after); nothing is written when it does not get smaller."""
        data, opts = self.tab.pdf.snapshot(), self.tab.pdf.security.save_options()

        def work(_progress: Any) -> tuple[int, int]:
            before = self.tab.path.stat().st_size if self.tab.path is not None and self.tab.path.exists() and not self.tab.is_modified() else len(self.tab.pdf.final_bytes(data))
            out = security.compress(data, level, opts)
            if len(out) < before * 0.99:
                safe_save(path, lambda tmp: tmp.write_bytes(out))
            return before, len(out)
        return self.work(tr("Đang nén"), work, False)

    # -------------------------------------------------- settings, plugins
    def settings(self) -> None:
        from minioffice.modules.pdf.dialogs.edit_dialogs import SettingsDialog

        dlg = SettingsDialog(self.tab)
        if self.tab.run(dlg):
            dlg.apply()

    def plugins(self) -> None:
        from minioffice.modules.pdf.dialogs.edit_dialogs import PartsDialog

        self.tab.run(PartsDialog(self.tab))

    # -------------------------------------------------------------- AI
    def ai(self, action: str) -> None:
        """Open the AI panel. Nothing is sent until AI is enabled and the user presses Send."""
        from minioffice.modules.pdf import engines

        if not engines.enabled("ai"):
            self.tab.info(tr("Trợ lý AI đang tắt ở thẻ Tiện ích."))
        elif not self.tab.allowed("copy"):
            return
        elif action == "explain" and not self.tools.text_parts():
            self.tab.info(tr("Hãy chọn đoạn chữ cần giải thích trước."))
        else:
            self._window("ai_run", action)

    def ai_settings(self) -> None:
        self._window("open_settings", "ai")
