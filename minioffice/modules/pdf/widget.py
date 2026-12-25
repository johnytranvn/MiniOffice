"""MiniPDF: the PDF editor tab. It puts the parts together; commands live in the controllers."""
from __future__ import annotations

from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator

from PySide6.QtCore import QEvent, Qt, QTimer
from PySide6.QtGui import QUndoStack
from PySide6.QtWidgets import QDialog, QDialogButtonBox, QFileDialog, QGridLayout, QLabel, QMessageBox, QPushButton, QSplitter, QVBoxLayout, QWidget

from minioffice.i18n import tr
from minioffice.modules.pdf import engines, history, pdf_io, signatures, tasks
from minioffice.modules.pdf.commands.catalog import register
from minioffice.modules.pdf.commands.command_manager import PdfCommands
from minioffice.modules.pdf.controllers import PdfController
from minioffice.modules.pdf.header.header_bar import FindBar, HeaderBar
from minioffice.modules.pdf.navigation.panel import NavPanel
from minioffice.modules.pdf.pdf_io import PdfDocument, PdfError
from minioffice.modules.pdf.properties.panel import RightPanel
from minioffice.modules.pdf.ribbon.menus import ContextMenus
from minioffice.modules.pdf.ribbon.ribbon_bar import build_ribbon
from minioffice.modules.pdf.statusbar.status_bar import StatusBar
from minioffice.modules.pdf.workspace.pdf_view import PdfView
from minioffice.modules.pdf.workspace.rulers import Ruler
from minioffice.office_compatibility.document_importer import ImportedDocument
from minioffice.office_compatibility.format_detector import DocFormat
from minioffice.ui.document_tab import DocumentTab
from minioffice.ui.ribbon import Ribbon

UNDO_BYTES = 600 * 1024 * 1024       # what all undo steps together may take (big ones are kept on disk)


class PdfTab(DocumentTab):
    module_key = "pdf"
    module_title = "PDF"
    default_ext = "pdf"

    def __init__(self, imported: ImportedDocument | None = None, parent: QWidget | None = None, payload: PdfDocument | None = None) -> None:
        super().__init__(imported, parent)
        self.setObjectName("PdfRoot")
        self.pdf: PdfDocument = imported.payload if imported is not None else payload or pdf_io.new_pdf()
        self.source_format = DocFormat.PDF
        self.name = ""                       # shown while the document has no file
        self.file_size = self.path.stat().st_size if self.path is not None and self.path.exists() else 0
        self._ready = False
        self._loading = True
        self._in_step = False
        self._dirty = False                  # changes outside the undo list (protection), or a document that was never saved
        self._signed: bool | None = None     # has signatures that the user has not agreed to lose
        self._full: dict[str, Any] | None = None
        self.read_only = False
        self.show_fields = True
        self.last_line: Any = None
        self.last_point: Any = None
        self._edit_actions: list[Any] = []
        self.right: Any = None
        self.lay = QVBoxLayout(self)
        self.lay.setContentsMargins(0, 0, 0, 0)
        self.lay.setSpacing(0)
        if self.pdf.needs_password and not self.ask_password(self.pdf):
            self._locked()
        else:
            self._start()

    def _locked(self) -> None:
        self.lock_box = QWidget()
        v = QVBoxLayout(self.lock_box)
        v.addStretch(1)
        lab = QLabel(tr("PDF được bảo vệ bằng mật khẩu."))
        lab.setAlignment(Qt.AlignmentFlag.AlignCenter)
        v.addWidget(lab)
        b = QPushButton(tr("Nhập mật khẩu..."))
        b.clicked.connect(self._try_again)
        v.addWidget(b, 0, Qt.AlignmentFlag.AlignCenter)
        v.addStretch(1)
        self.lay.addWidget(self.lock_box)

    def _try_again(self) -> None:
        if self.ask_password(self.pdf):
            self.lock_box.hide()
            self.lock_box.deleteLater()
            self._start()

    def _start(self) -> None:
        self.undo = QUndoStack(self)
        size = max(1, self.file_size)
        self.undo.setUndoLimit(max(5, min(60, UNDO_BYTES // size)))
        self.ctl = PdfController(self)
        self.commands = PdfCommands(self)
        register(self.commands)
        self.menus = ContextMenus(self)
        self._build()
        self._loading = False
        self._ready = True
        self.undo.indexChanged.connect(lambda _i: self._sync_undo())
        self.undo.cleanChanged.connect(lambda _c: self._emit_title())
        self.view.pageChanged.connect(self._page_changed)
        self.view.zoomChanged.connect(self.status.set_zoom)
        self.right.show_page("auto")
        self.mode_changed()
        self.status.sync()
        self.status.set_zoom(self.view.zoom)
        QTimer.singleShot(0, self.view.refit)
        if self.pdf.security.encrypted and not self.pdf.security.owner:
            QTimer.singleShot(0, lambda: self.statusMessage.emit(tr("Tài liệu giới hạn quyền; một số lệnh cần mật khẩu chủ sở hữu")))

    # ---------------------------------------------------------- layout
    def _build(self) -> None:
        self.header = HeaderBar(self)
        self.ribbon = Ribbon(self)
        self.view = PdfView(self)
        self.tab_index = build_ribbon(self)
        self.find_bar = FindBar(self)
        self.search_box = self.find_bar.box
        self.center = QWidget()
        g = QGridLayout(self.center)
        g.setContentsMargins(0, 0, 0, 0)
        g.setSpacing(0)
        self.rulers = [Ruler(self, True), Ruler(self, False)]
        self.corner = QWidget()
        self.corner.setFixedSize(self.rulers[1].width(), self.rulers[0].height())
        g.addWidget(self.find_bar, 0, 0, 1, 2)
        g.addWidget(self.corner, 1, 0)
        g.addWidget(self.rulers[0], 1, 1)
        g.addWidget(self.rulers[1], 2, 0)
        g.addWidget(self.view, 2, 1)
        for w in (*self.rulers, self.corner):
            w.hide()
        self.nav = NavPanel(self)
        self.right = RightPanel(self)
        self.split = QSplitter()
        self.split.setChildrenCollapsible(False)
        for w in (self.nav, self.center, self.right):
            self.split.addWidget(w)
        self.split.setStretchFactor(1, 1)
        self.split.setSizes([210, 900, 290])
        self.status = StatusBar(self)
        for w, k in ((self.header, 0), (self.ribbon, 0), (self.split, 1), (self.status, 0)):
            self.lay.addWidget(w, k)

    # ----------------------------------------------------------- words
    def warn(self, title: str, text: str) -> None:
        QMessageBox.warning(self, title, text)

    def info(self, text: str) -> None:
        QMessageBox.information(self, "MiniPDF", text)

    def ask(self, title: str, text: str) -> bool:
        return QMessageBox.question(self, title, text) == QMessageBox.StandardButton.Yes

    def run(self, dlg: QDialog) -> bool:
        for b in dlg.findChildren(QPushButton):         # Enter means OK, not "Choose a file"
            if not isinstance(b.parent(), QDialogButtonBox):
                b.setAutoDefault(False)
        return dlg.exec() == QDialog.DialogCode.Accepted

    def user_name(self) -> str:
        import getpass

        try:
            return getpass.getuser()
        except (OSError, KeyError, ImportError):
            return "MiniOffice"

    # ------------------------------------------------- passwords, rights
    def ask_password(self, pdf: PdfDocument) -> bool:
        """The password to open *pdf*; three tries."""
        from minioffice.modules.pdf.dialogs.protect_dialogs import PasswordDialog

        text = tr("Nhập mật khẩu cho {name}:", name=pdf.path.name)
        for _ in range(3):
            dlg = PasswordDialog(tr("PDF có mật khẩu"), text, False, self)
            if not self.run(dlg):
                return False
            if pdf.authenticate(dlg.password()):
                return True
            text = tr("Mật khẩu không đúng.") + " " + tr("Nhập mật khẩu cho {name}:", name=pdf.path.name)
        return False

    def owner_needed(self) -> bool:
        """Full rights: at once, or after the owner password was given."""
        s = self.pdf.security
        if not s.encrypted or s.owner:
            return True
        from minioffice.modules.pdf.dialogs.protect_dialogs import PasswordDialog

        dlg = PasswordDialog(tr("Cần quyền chủ sở hữu"), tr("Người tạo tài liệu không cho phép việc này. Nếu là chủ tài liệu, hãy nhập mật khẩu chủ sở hữu:"), False, self)
        if self.run(dlg):
            if self.pdf.unlock(dlg.password()):
                self.right.sync()
                self.sync_actions()
                return True
            self.warn(tr("Cần quyền chủ sở hữu"), tr("Mật khẩu không đúng."))
        return False

    def allowed(self, what: str) -> bool:
        s = self.pdf.security
        return s.allows(what) or what == "form" and s.allows("annotate") or self.owner_needed()

    def may_change(self, what: str = "modify") -> bool:
        """May the document be changed? Says why not, and warns once before the signatures of a signed document are lost."""
        if self.read_only:
            self.statusMessage.emit(tr("Tài liệu đang ở chế độ chỉ xem. Chọn Chỉnh sửa ở thanh tiêu đề để sửa."))
            return False
        if not self.allowed(what):
            return False
        if self._signed is None:
            self._signed = signatures.has_signatures(self.pdf.doc)
        if self._signed:
            if not self.ask(tr("Tài liệu đã ký số"), tr("Tài liệu này có chữ ký số. Sửa và lưu lại sẽ làm chữ ký không còn hợp lệ. Vẫn sửa?")):
                return False
            self._signed = False
        return True

    def set_read_only(self, on: bool) -> None:
        self.view.tools.finish_editor()
        self.read_only = on
        self.mode_changed()

    # --------------------------------------------------------- changes
    @contextmanager
    def change(self, text: str, pages: list[int] | None = None, merge: str = "") -> Iterator[None]:
        """Everything done to the document inside is one undo step; afterwards the window follows. *pages*: see PdfView.reload."""
        if self._in_step:
            yield
            return
        self._in_step = True
        try:
            with history.step(self, text, merge):
                yield
        finally:
            self._in_step = False
        self.pdf.modified = True
        self._follow(None if pages is None else [i for i in pages if i < self.pdf.page_count])

    def _follow(self, pages: list[int] | None) -> None:
        v = self.view
        v.tools.forget(pages)
        if pages is None or pages:
            v.reload(pages)
        v.tools.recheck()
        if self.last_line is not None and (pages is None or self.last_line.page in pages):
            self.last_line = None
        self.ctl.view.document_changed()
        self.nav.reload(pages)
        self.right.sync()
        self.status.sync()
        self.sync_actions()
        self._emit_title()

    def restore(self, data: bytes, page: int) -> None:
        """Undo and redo end here, and changes that failed."""
        self.view.tools.editor, ed = None, self.view.tools.editor
        if ed is not None:
            ed.hide()
            ed.deleteLater()
        self.view._timer.stop()
        self.pdf.restore(data)
        self._follow(None)
        self.view.go_to(min(page, self.pdf.page_count - 1))
        self.pdf.modified = self.is_modified()

    def mark_dirty(self) -> None:
        self._dirty = self.pdf.modified = True
        self.right.sync()
        self.status.sync()
        self.sync_actions()
        self._emit_title()

    # -------------------------------------------------- state of the UI
    def chosen_pages(self) -> list[int]:
        """Pages chosen among the thumbnails; the current page when there is no such choice."""
        i = self.view.current_page()
        got = self.nav.thumbs.rows() if self.nav.isVisibleTo(self.split) else []
        return got if i in got else [i]

    def pages_chosen(self) -> None:
        if not self._loading and self.right is not None and self.right.current == "page":
            self.right.sync()

    def selection_changed(self) -> None:
        if not self._loading:
            self.right.follow()
            self.sync_actions()

    def tool_changed(self, tip: str = "") -> None:
        if not self._loading:
            if tip:
                self.statusMessage.emit(tip)
            self.right.follow()
            self.sync_actions()

    def view_moved(self) -> None:
        if not self._loading:
            for r in self.rulers:
                if r.isVisible():
                    r.update()

    def _page_changed(self, i: int) -> None:
        self.nav.thumbs.show_current(i)
        self.status.sync()
        if self.right.current in ("page", "doc"):
            self.right.sync()

    def sync_actions(self) -> None:
        if self._loading:
            return
        t, a = self.view.tools, self.commands.action
        states = {
            "forms.highlight": self.show_fields, "protect.no_print": self.ctl.protect.forbids("print"), "protect.no_edit": self.ctl.protect.forbids("modify"), "view.single": self.view.mode == "single",
            "view.continuous": self.view.mode == "continuous", "view.two": self.view.mode == "two", "view.two_cont": self.view.mode == "two_cont", "view.full": self.is_full,
            "view.rulers": self.rulers[0].isVisibleTo(self.center), "view.nav": self.nav.isVisibleTo(self.split), "view.right_panel": self.right.is_open(), "view.collapse": self.ribbon.collapsed,
        }
        tools = {"home.select": "select", "home.hand": "hand", "home.snapshot": "snapshot", "edit.text": "edit_text", "edit.images": "object", "edit.object": "object", "edit.add_text": "text",
                 "edit.link": "link", "review.note": "note", "review.text": "textnote", "review.ink": "ink", "forms.select": "field", "protect.mark": "redact",
                 **{f"review.{k}": k for k in ("highlight", "underline", "strikeout", "squiggly", "rect", "ellipse", "line", "arrow", "polygon", "polyline")}}
        for cid, name in tools.items():
            states[cid] = t.name == name
        for k in ("text", "check", "radio", "combo", "list", "button", "signature"):
            states["forms." + k] = t.name == "new_field" and t.option == k
        for cid, on in states.items():
            a(cid).setChecked(bool(on))
        self._sync_undo()

    def _sync_undo(self) -> None:
        for cid, can, text in (("home.undo", self.undo.canUndo(), self.undo.undoText()), ("home.redo", self.undo.canRedo(), self.undo.redoText())):
            a = self.commands.action(cid)
            a.setEnabled(can and not self.read_only)
            a.setToolTip(self.commands.commands[cid].text + (f": {text}" if can and text else ""))

    def mode_changed(self) -> None:
        """Read-only was switched on or off."""
        for a in self._edit_actions:
            a.setEnabled(not self.read_only)
        if self.read_only:
            self.view.tools.use("select")
        self.header.sync()
        self.right.sync()
        self.sync_actions()
        self.view.viewport().update()

    def show_rulers(self, on: bool) -> None:
        for w in (*self.rulers, self.corner):
            w.setVisible(on)
        self.sync_actions()

    @property
    def is_full(self) -> bool:
        return self._full is not None

    def full_screen(self, on: bool) -> None:
        """Only the pages, on the whole screen; Esc or F11 leads back."""
        parts = {"header": self.header, "ribbon": self.ribbon, "nav": self.nav, "right": self.right}
        win = self.window()
        if on and self._full is None:
            self._full = {k: w.isVisibleTo(self) for k, w in parts.items()} | {"state": win.windowState()}
            for w in parts.values():
                w.hide()
            win.showFullScreen()
            self.statusMessage.emit(tr("Nhấn Esc hoặc F11 để thoát toàn màn hình"))
        elif not on and self._full is not None:
            old, self._full = self._full, None
            for k, w in parts.items():
                w.setVisible(old[k])
            win.setWindowState(old["state"])
        self.sync_actions()

    def show_find(self) -> None:
        self.find_bar.show()
        text = self.view.tools.selected_text().strip()
        if text and "\n" not in text and len(text) < 80:
            self.search_box.setText(text)
        self.search_box.setFocus()
        self.search_box.selectAll()

    def changeEvent(self, e: QEvent) -> None:  # noqa: N802 - Qt API
        super().changeEvent(e)
        if e.type() == QEvent.Type.StyleChange and self._ready:
            self.view.viewport().update()

    def open_new(self, pdf: PdfDocument, name: str = "") -> bool:
        """Show another document in a tab of its own."""
        fn = getattr(self.window(), "add_document", None)
        if fn is None:
            pdf.close()
            return False
        tab = PdfTab(payload=pdf)
        tab.name = name
        tab._dirty = pdf.modified = bool(name)
        tab.header.sync()
        fn("pdf", tab)
        return True

    # ----------------------------------------------- short names for all
    def search_next(self) -> None:
        self.ctl.view.find_next()

    def search_prev(self) -> None:
        self.ctl.view.find_prev()

    def rotate(self, degrees: int, all_pages: bool = False) -> None:
        self.ctl.page.rotate_pages(list(range(self.pdf.page_count)) if all_pages else self.chosen_pages(), degrees)

    def print_document(self) -> None:
        if self._ready:
            self.ctl.file.print()

    def export_pdf(self) -> None:
        if self._ready:
            self.ctl.file.save_copy()

    # -------------------------------------------------------- document
    def display_name(self) -> str:
        if self.path is None and self.name:
            return ("● " if self.is_modified() else "") + self.name
        return super().display_name()

    def _emit_title(self, *a: object) -> None:
        super()._emit_title(*a)
        if not self._loading:
            self.header.name.setText(self.display_name())

    def is_modified(self) -> bool:
        return self._ready and (self._dirty or not self.undo.isClean())

    def set_unmodified(self) -> None:
        self.undo.setClean()
        self._dirty = self.pdf.modified = False

    def payload(self) -> PdfDocument:
        return self.pdf

    def _bytes(self) -> bytes:
        """What to write. A file that was not changed stays as it is, byte for byte: its signatures remain valid."""
        if not self.is_modified() and self.path is not None and self.path.exists():
            return self.path.read_bytes()
        snap = self.pdf.snapshot()
        return tasks.wait(self, tr("Đang lưu..."), lambda _p: self.pdf.final_bytes(snap), False)

    def write_file(self, path: Path) -> bool:
        """Write the document as it is now; the original stays untouched when that fails."""
        try:
            data = self._bytes()
            self.pdf.write(path, data)
        except (PdfError, OSError, ValueError, RuntimeError) as exc:
            self._save_error(exc)
            return False
        self._last_size = len(data)
        return True

    def save(self) -> bool:
        if not self._ready:
            return False
        self.view.tools.finish_editor()
        if self.path is None:
            return self.save_as()
        if not self.is_modified():
            self.statusMessage.emit(tr("Không có thay đổi để lưu"))
            return True
        s = self.pdf.security
        if s.encrypted and not s.owner:
            self.info(tr("Bạn không có mật khẩu chủ sở hữu, nên bản đã điền hoặc nhận xét sẽ được lưu thành tệp mới, vẫn giữ các giới hạn cũ."))
            return self.save_as()
        return self._store(self.path)

    def _store(self, path: Path) -> bool:
        if not self.write_file(path):
            return False
        self.pdf.path = path
        self.file_size = self._last_size
        self._finish_save(path, DocFormat.PDF, [])
        self.right.sync()
        self.status.sync()
        self.header.sync()
        return True

    def save_as(self) -> bool:
        if not self._ready:
            return False
        self.view.tools.finish_editor()
        start = str(self.path) if self.path is not None else self.display_name().lstrip("● ").strip() + ".pdf"
        out = QFileDialog.getSaveFileName(self, tr("Lưu PDF thành"), start, "PDF (*.pdf)")[0]
        if not out:
            return False
        p = Path(out if out.lower().endswith(".pdf") else out + ".pdf")
        s = self.pdf.security
        if s.encrypted and not s.owner and self.path is not None and p.resolve() == self.path.resolve():
            self.info(tr("Hãy chọn tên khác để giữ tệp gốc của chủ tài liệu."))
            return False
        return self._store(p)

    # -------------------------------------------------------------- AI
    def ai_context_text(self) -> str:
        """The selected text, or the text of the document; nothing when copying is not allowed."""
        if not self._ready or not self.pdf.security.allows("copy") or not engines.enabled("ai"):
            return ""
        return self.view.tools.selected_text().strip() or self.pdf.text()

    def close_resources(self) -> None:
        if self._ready:
            self.view.forget()
            self.nav.thumbs.stop()
            self.ctl.view._timer.stop()
            self._loading = True
            self.undo.clear()
        self.pdf.close()
