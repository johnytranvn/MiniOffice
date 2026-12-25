"""MiniSpreadsheet: the spreadsheet tab.

This class only puts the parts together and keeps them in step:

    ribbon / menus / shortcuts -> commands -> controllers (``ctl``) -> SheetModel / SheetDocument

It owns the open workbook, the undo stack, one table model per sheet and the state of the formula being typed.
"""
from __future__ import annotations

from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator

from PySide6.QtCore import QEvent, QSize, Qt, QTimer
from PySide6.QtGui import QUndoStack
from PySide6.QtWidgets import QAbstractItemDelegate, QApplication, QDialog, QHBoxLayout, QMessageBox, QPushButton, QVBoxLayout, QWidget

from minioffice.i18n import tr
from minioffice.modules.sheet import formula as fx
from minioffice.modules.sheet import history, objects, printing, workbook_io
from minioffice.modules.sheet.commands.catalog import register
from minioffice.modules.sheet.commands.command_manager import SheetCommands
from minioffice.modules.sheet.condfmt import ConditionalFormats
from minioffice.modules.sheet.controllers import SpreadsheetController
from minioffice.modules.sheet.formula_bar.formula_bar import FormulaBar
from minioffice.modules.sheet.formula_bar.references import ReferenceEdit
from minioffice.modules.sheet.header.header_bar import HeaderBar
from minioffice.modules.sheet.model import SheetModel, format_value
from minioffice.modules.sheet.resources.icons import icon
from minioffice.modules.sheet.ribbon.ribbon_bar import build_ribbon
from minioffice.modules.sheet.sidebar.left_sidebar import LeftSidebar
from minioffice.modules.sheet.sidebar.properties_panel import PropertiesPanel
from minioffice.modules.sheet.statusbar.status_bar import StatusBar
from minioffice.modules.sheet.styles import format_key
from minioffice.modules.sheet.workbook_io import SheetDocument, cell_formula
from minioffice.modules.sheet.workspace.cell_delegate import CellEditor
from minioffice.modules.sheet.workspace.context_menu import ContextMenus
from minioffice.modules.sheet.workspace.fit import row_need
from minioffice.modules.sheet.workspace.selection import Area, Selection, area_text
from minioffice.modules.sheet.workspace.sheet_tabs import SheetTabRow
from minioffice.modules.sheet.workspace.workspace import Workspace
from minioffice.office_compatibility.document_importer import ImportedDocument
from minioffice.office_compatibility.format_detector import DocFormat
from minioffice.ui.document_tab import DocumentTab
from minioffice.ui.ribbon import Ribbon

ALIGN_H = {"left": "home.left", "center": "home.center", "right": "home.right"}
ALIGN_V = {"top": "home.top", "center": "home.middle", "bottom": "home.bottom"}


class SheetTab(DocumentTab):
    module_key = "sheet"
    module_title = tr("Bảng tính")
    default_ext = ".xlsx"
    save_in_thread = True

    def __init__(self, imported: ImportedDocument | None = None, parent: QWidget | None = None,
                 payload: SheetDocument | None = None) -> None:
        super().__init__(imported, parent)
        if payload is not None:
            self.doc = payload
        else:
            self.doc = imported.payload if imported else workbook_io.new_workbook()
        if self.source_format == DocFormat.UNKNOWN:
            self.source_format = DocFormat.XLSX
        shown = [w for w in self.doc.wb.worksheets if w.sheet_state == "visible"] or self.doc.wb.worksheets
        active = self.doc.wb.active
        self.ws = active if any(w is active for w in shown) else shown[0]
        # --- state shared with the views and controllers
        self.models: dict[int, SheetModel] = {}     # id(worksheet) -> model; kept, as undo steps refer to them
        self.zoom = 1.0
        self.view_mode = "normal"
        self.read_only = False
        self.revision = 0
        self.arrows: list[tuple] = []
        self.ref_spans: list[tuple] = []
        self.show_comments = False
        self.chart_cache: dict[int, tuple] = {}
        self.find_dialog: QDialog | None = None
        self.edit_widgets: list[QWidget] = []
        self._edit_actions: list[Any] = []
        self._structural_dirty = False
        self._editing: ReferenceEdit | None = None
        self._edit_ws: Any = None
        self._edit_pos = (1, 1)
        self._places: dict[int, tuple] = {}         # id(worksheet) -> selection and scroll position
        self._pages: tuple | None = None
        self._author: str | None = None
        self._ready = False
        self.undo = QUndoStack(self)
        self.sel = Selection(self)
        self.ctl = SpreadsheetController(self)
        self.commands = SheetCommands(self)
        register(self.commands)
        self.menus = ContextMenus(self)
        self._sync_timer = self._timer(40, self._sync_now)
        self._stats_timer = self._timer(120, self._update_stats)
        self._panel_timer = self._timer(250, lambda: self.left.refresh())
        self._build()
        self.undo.cleanChanged.connect(self._emit_title)
        self.undo.indexChanged.connect(self._history_changed)
        self.titleChanged.connect(self.header.sync)
        self._ready = True
        self._load_sheet(self.ws)

    def _timer(self, ms: int, fn: Any) -> QTimer:
        t = QTimer(self)
        t.setSingleShot(True)
        t.setInterval(ms)
        t.timeout.connect(fn)
        return t

    def _build(self) -> None:
        self.setObjectName("SheetRoot")
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(0)
        self.header = HeaderBar(self)
        self.ribbon = Ribbon(self)
        self.formula_bar = FormulaBar(self)
        self.formula, self.name_box = self.formula_bar.edit, self.formula_bar.name_box
        self.left = LeftSidebar(self)
        self.workspace = Workspace(self)
        self.view = self.workspace.main
        self.tab_row = SheetTabRow(self)
        self.sheet_tabs = self.tab_row.bar
        self.sheet_tabs.currentChanged.connect(self._tab_picked)
        self.sheet_tabs.tabBarDoubleClicked.connect(lambda i: i >= 0 and self.ctl.cells.rename_sheet(self.doc.wb.worksheets[i]))
        self.sheet_tabs.customContextMenuRequested.connect(self._tab_menu)
        self.right = PropertiesPanel(self)
        self.status = StatusBar(self)
        self.tab_index = build_ribbon(self)
        self.ribbon.collapsedChanged.connect(lambda on: self.commands.action("view.collapse").setChecked(on))
        middle = QWidget()
        m = QVBoxLayout(middle)
        m.setContentsMargins(0, 0, 0, 0)
        m.setSpacing(0)
        m.addWidget(self.workspace, 1)
        m.addWidget(self.tab_row)
        body = QHBoxLayout()
        body.setSpacing(0)
        body.addWidget(self.left)
        body.addWidget(middle, 1)
        body.addWidget(self.right)
        for w in (self.header, self.ribbon, self.formula_bar):
            v.addWidget(w)
        v.addLayout(body, 1)
        v.addWidget(self.status)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)

    # ---------------------------------------------------------- sheets
    def model(self) -> SheetModel:
        return self.model_of(self.ws)

    def model_of(self, ws: Any) -> SheetModel:
        m = self.models.get(id(ws))
        if m is None:
            m = self.models[id(ws)] = SheetModel(self.doc, ws, self.undo, self.read_only)
            m.zoom = self.zoom
            m.denied_cb = self.info
            m.edited_cb = lambda items, ws=ws: self.ctl.review.record(ws, items)
            m.layout_cb = self._edited
        return m

    def show_sheet(self, ws: Any) -> None:
        if ws is self.ws:
            return
        ed = self._editing
        if ed is not None:
            if ed.text().startswith("="):  # keep typing the formula while pointing at another sheet
                if isinstance(ed, CellEditor):
                    text = ed.text()
                    self._close_cell_editor(ed)
                    self._editing, self.ref_spans = self.formula, []
                    self.formula.setText(text)
                    self.formula_bar.set_editing(True)
            else:
                self.finish_editing()
        self._places[id(self.ws)] = (self.sel.raw(), self.sel.current(), self.view.horizontalScrollBar().value(), self.view.verticalScrollBar().value())
        self.ctl.obj.select([])
        self.arrows = []
        self._load_sheet(ws)
        if self._editing is not None:
            self.formula.setFocus()

    def _load_sheet(self, ws: Any) -> None:
        self.ws = ws
        m = self.model()
        z = ws.sheet_view.zoomScale
        self.zoom = max(0.25, min(4.0, (z or 100) / 100))
        m.zoom = self.zoom
        self.sel.changed()
        self.workspace.set_model(m)
        self.workspace.load_sizes()
        place = self._places.get(id(ws))
        if place is None:
            a = _active_area(ws)
            place = ([a], a[:2], 0, 0)
        self.sel.select_many(place[0], place[1], scroll=False)
        self.view.horizontalScrollBar().setValue(place[2])
        self.view.verticalScrollBar().setValue(place[3])
        self.sheet_tabs.reload()
        self.status.set_zoom(self.zoom)
        if self.view_mode == "page":
            self.set_view_mode("page")
        self.current_changed()
        self.sync_view_actions()
        self.header.sync()
        self._panel_timer.start()

    def _tab_picked(self, i: int) -> None:
        if 0 <= i < len(self.doc.wb.worksheets):
            self.show_sheet(self.doc.wb.worksheets[i])
            (self.formula if self._editing is not None else self.view).setFocus()

    def _tab_menu(self, pos: Any) -> None:
        i = self.sheet_tabs.tabAt(pos)
        if i >= 0:
            self.show_sheet(self.doc.wb.worksheets[i])
            self.menus.sheet(i).exec(self.sheet_tabs.mapToGlobal(pos))

    def metrics(self) -> objects.Metrics:
        return objects.Metrics(self.ws, self.model().auto_rows)

    def pages(self) -> printing.Layout:
        key = (id(self.ws), self.revision)
        if self._pages is None or self._pages[0] != key:
            self._pages = (key, printing.layout(self.ws, self.model().auto_rows))
        return self._pages[1]

    def frozen(self) -> tuple[int, int]:
        ref = self.ws.freeze_panes
        if not ref:
            return 0, 0
        a = fx.parse_area(ref, 1, 1)
        return (a[0] - 1, a[1] - 1) if a else (0, 0)

    # --------------------------------------------------------- changes
    @contextmanager
    def change(self, text: str, whole: bool = False, cells: bool = True, layout: bool | str = True) -> Iterator[None]:
        """One undoable structural change. *layout*: True (cells and sizes), "sizes", "sheets" or False (repaint only)."""
        with history.step(self, text, whole=whole, cells=cells):
            yield
        self._refresh_after(layout, cells)

    def _refresh_after(self, layout: bool | str, cells: bool = True) -> None:
        models = [m for m in self.models.values() if any(w is m.ws for w in self.doc.wb.worksheets)] if layout == "sheets" else [self.model()]
        if cells and layout:
            self.doc.invalidate(force=True)
        elif layout:
            self.doc.rows_hidden_changed()
        for m in models:
            m.load_tables()
            m.ensure_size(m.ws.max_row + 20, m.ws.max_column + 3)
            if layout:
                m.refit_rows()
            m.refresh_all()
        if layout:
            self.workspace.load_sizes()
        if layout == "sheets":
            self.sheet_tabs.reload()
        self.workspace.refresh()
        self.revision += 1
        self._stats_timer.start()
        self.sync_format()
        self._panel_timer.start()
        if not self.undo.count():
            self._emit_title()

    def after_restore(self, sheet: Any) -> None:
        """After undo/redo of a structural change: go to the sheet it was made on."""
        sheets = self.doc.wb.worksheets
        target = sheet if any(w is sheet for w in sheets) else (self.ws if any(w is self.ws for w in sheets) else sheets[0])
        for m in self.models.values():
            m.rules = ConditionalFormats(self.doc, m.ws)
        self.chart_cache.clear()
        if target is not self.ws or target.sheet_state != "visible":
            if target.sheet_state != "visible":
                target = next((w for w in sheets if w.sheet_state == "visible"), target)
        if target is not self.ws:
            self.ctl.obj.selected = []
            self._load_sheet(target)
        self._refresh_after("sheets")
        self.ctl.obj.alive()
        self.objects_changed()
        self.sync_view_actions()
        self.current_changed()

    def _edited(self, model: SheetModel, changes: list, everything: bool) -> None:
        """After every cell edit (also undo/redo): follow it, and fit the height of the edited rows."""
        if model.ws is not self.ws and any(w is model.ws for w in self.doc.wb.worksheets) and self._undoing:
            self.show_sheet(model.ws)
        rows = {ch.row for ch in changes}
        if everything or len(rows) > 200:
            before = dict(model.auto_rows)
            model.refit_rows()
            if model.ws is self.ws and (everything or before != model.auto_rows):
                self.workspace.load_sizes()
        else:
            base = objects.default_row_px(model.ws)
            for r in rows:
                if r in model.ws.row_dimensions and model.ws.row_dimensions[r].height:
                    continue
                h = row_need(model, r)
                if h != model.auto_rows.get(r, base):
                    model.auto_rows[r] = h
                    if h == base:
                        del model.auto_rows[r]
                    if model.ws is self.ws:
                        for v in self.workspace.views():
                            v.verticalHeader().resizeSection(r - 1, max(2, round(h * self.zoom)))
                            v._custom[0].add(r)
        for m in self.models.values():
            if m is not model:
                m.refresh_all()
        self.workspace.refresh()
        self._stats_timer.start()
        if model.ws is self.ws and any((ch.row, ch.col) == self.sel.current() for ch in changes):
            self.current_changed()

    _undoing = False

    def _history_changed(self, _i: int) -> None:
        self.revision += 1
        self._emit_title()
        self._sync_undo()
        if self.workspace.preview is not None:
            self.workspace.preview.reload()

    def _sync_undo(self) -> None:
        for cid, can, text in (("home.undo", self.undo.canUndo(), self.undo.undoText()), ("home.redo", self.undo.canRedo(), self.undo.redoText())):
            a = self.commands.action(cid)
            a.setEnabled(can and not self.read_only)
            base = tr("Hoàn tác (Ctrl+Z)") if cid == "home.undo" else tr("Làm lại (Ctrl+Y)")
            a.setToolTip(f"{base}: {text}" if can and text else base)

    def history(self, back: bool) -> None:
        self._undoing = True
        try:
            self.undo.undo() if back else self.undo.redo()
        finally:
            self._undoing = False
        self.sync_format()

    def mark_dirty(self) -> None:
        """A change that is saved with the file but is not an undo step (view settings, properties)."""
        self._structural_dirty = True
        self.revision += 1
        self._emit_title()

    def recalculated(self) -> None:
        self.revision += 1
        for m in self.models.values():
            m.refresh_all()
        self.workspace.refresh()
        self._stats_timer.start()

    def names_changed(self) -> None:
        self.recalculated()
        self.sync_name_box()
        self._panel_timer.start()

    def comments_changed(self) -> None:
        self.workspace.refresh()
        self._panel_timer.start()

    def objects_changed(self) -> None:
        self.workspace.refresh()
        self.sync_format()

    def page_changed(self) -> None:
        self._pages = None
        self.workspace.refresh()
        self.sync_view_actions()
        if self.workspace.preview is not None:
            self.workspace.preview.reload()

    def protection_changed(self) -> None:
        self.sync_view_actions()
        self.sync_format()

    # ------------------------------------------------------- questions
    def info(self, text: str) -> None:
        self.statusMessage.emit(text)
        QMessageBox.information(self, "MiniSpreadsheet", text)

    def ask(self, title: str, text: str) -> bool:
        return QMessageBox.question(self, title, text) == QMessageBox.StandardButton.Yes

    def run(self, dlg: QDialog) -> bool:
        """Show a dialog and wait for the answer; True when it was accepted."""
        for b in dlg.findChildren(QPushButton):
            if not b.isDefault():
                b.setAutoDefault(False)   # Enter always means the main button
        ok = dlg.exec() == QDialog.DialogCode.Accepted
        dlg.deleteLater()
        return ok

    def can_change(self) -> bool:
        return not self.read_only and not self.ws.protection.sheet

    def can_edit_objects(self) -> bool:
        return self.can_change()

    def may_change(self) -> bool:
        if self.read_only:
            self.info(tr("Bảng tính đang ở chế độ chỉ xem."))
        elif self.ws.protection.sheet:
            self.info(tr("Trang tính đang được bảo vệ. Vào thẻ Bảo vệ → Bỏ bảo vệ trang tính để sửa."))
        return self.can_change()

    def may_edit(self, r: int, c: int) -> bool:
        return not self.model()._refuse([(r, c)])

    def author(self) -> str:
        if self._author is None:
            import getpass

            try:
                self._author = getpass.getuser()
            except Exception:  # noqa: BLE001 - no user name available
                self._author = "MiniOffice"
        return self._author

    def set_author(self, name: str) -> None:
        self._author = name

    # --------------------------------------------------------- editing
    def active_editor(self) -> ReferenceEdit | None:
        return self._editing

    def edit_sheet(self) -> str:
        return (self._edit_ws if self._editing is not None and self._edit_ws is not None else self.ws).title

    def edit_started(self, ed: ReferenceEdit) -> None:
        if self._editing is ed:
            return
        if ed is self.formula and (self.read_only or not self.model().editable(*self.sel.current())):
            return
        self._editing, self._edit_ws, self._edit_pos = ed, self.ws, self.sel.current()
        self.formula_bar.set_editing(True)
        self.status.state.setText(tr("Đang nhập"))
        if ed is not self.formula:
            ed.textChanged.connect(self.formula.setText)
        else:
            self.references_changed(ed.spans())

    def edit_finished(self, ed: ReferenceEdit) -> None:
        """The in-cell editor has closed."""
        if self._editing is ed:
            self._end_edit()

    def _end_edit(self) -> None:
        self._editing, self._edit_ws, self.ref_spans = None, None, []
        self.formula_bar.set_editing(False)
        self.status.state.setText(tr("Chỉ xem") if self.read_only else tr("Sẵn sàng"))
        self._show_source()
        self.workspace.refresh()

    def _show_source(self) -> None:
        self.formula.setText(self.model().source_text(*self.sel.current()))
        self.formula.setCursorPosition(0)

    def references_changed(self, spans: list[tuple]) -> None:
        if self._editing is None:
            return
        self.ref_spans = spans
        self.workspace.refresh()

    def pick_text(self, area: Area) -> str:
        text = area_text(self.sel.grow_merged(area) if area[:2] != area[2:] else area)
        return text if self._edit_ws is None or self._edit_ws is self.ws else f"{objects.quote(self.ws.title)}!{text}"

    def keep_editing(self, ed: ReferenceEdit) -> bool:
        """The editor lost the focus: stay open while a reference can be pointed at or a popup is open?"""
        return ed.can_pick() or QApplication.activePopupWidget() is not None or QApplication.activeModalWidget() is not None or \
            QApplication.activeWindow() is None

    def complete(self, text: str) -> str | None:
        """*text* ready to be stored; None when it is a formula that cannot be read."""
        if not text.startswith("=") or len(text) < 2:
            return text
        fixed = _commas(text)
        for tail in ("", ")", "))", ")))"):
            try:
                fx.parse(fixed + tail)
                return fixed + tail
            except Exception:  # noqa: BLE001 - try closing brackets
                continue
        return None

    def check_formula(self, text: str, quiet: bool = False) -> bool:
        if self.complete(text) is not None:
            return True
        if not quiet:
            self.info(tr("Công thức chưa đúng. Hãy kiểm tra dấu ngoặc, dấu phẩy và tên hàm."))
        return False

    def commit_text(self, r: int, c: int, text: str) -> bool:
        """What typing does: parse, validate, format and store as one undo step."""
        text = self.complete(text)
        if text is None:
            return False
        m = self.model()
        m.ensure_size(r, c)
        return m.setData(m.index(r - 1, c - 1), text)

    def _delegate_of(self, ed: ReferenceEdit) -> Any:
        return next((v.cells for v in self.workspace.views() if v.cells.editor is ed), None)

    def _close_cell_editor(self, ed: ReferenceEdit) -> None:
        d = self._delegate_of(ed)
        if d is not None:
            ws, pos = self._edit_ws, self._edit_pos
            self._editing = None
            d.closeEditor.emit(ed, QAbstractItemDelegate.EndEditHint.RevertModelCache)
            self._edit_ws, self._edit_pos = ws, pos

    def commit_formula(self, dr: int = 0, dc: int = 0) -> bool:
        """Store the formula line (or the open cell editor) and move by (dr, dc)."""
        ed = self._editing
        if ed is not None and ed is not self.formula:
            d = self._delegate_of(ed)
            return d.finish(ed, dr, dc) if d is not None else False
        text = self.formula.text()
        if not self.check_formula(text):
            return False
        ws, pos = (self._edit_ws or self.ws, self._edit_pos) if ed is not None else (self.ws, self.sel.current())
        self._editing, self.ref_spans = None, []
        if ws is not self.ws:
            self.show_sheet(ws)
        ok = True
        if text != self.model().source_text(*pos):
            ok = self.may_edit(*pos) and self.commit_text(*pos, text)
        self._end_edit()
        self.view.setFocus()
        if dr or dc:
            self.view.step(dr, dc)
        return ok

    def _commit_formula(self) -> None:
        self.commit_formula(1, 0)

    def cancel_formula(self) -> None:
        ed = self._editing
        if ed is not None and ed is not self.formula:
            d = self._delegate_of(ed)
            if d is not None:
                d.closeEditor.emit(ed, QAbstractItemDelegate.EndEditHint.RevertModelCache)
        ws = self._edit_ws
        self._editing = None
        if ws is not None and ws is not self.ws:
            self.show_sheet(ws)
        self._end_edit()
        self.view.setFocus()

    def finish_editing(self) -> bool:
        """Store what is being typed before another command runs."""
        ed = self._editing
        if ed is None:
            return True
        if self.complete(ed.text()) is None:
            self.cancel_formula()
            return False
        return self.commit_formula(0, 0)

    # ------------------------------------------------------- selection
    def selection_changed(self, *_a: Any) -> None:
        self.sel.changed()
        self.sync_name_box()
        self.sync_format()
        self._stats_timer.start()
        a = self.sel.raw()
        kind = self.sel.kind()
        if len(a) > 1:
            text = tr("{n} vùng", n=len(a))
        elif kind == "cell":
            text = area_text(self.sel.current() * 2)
        else:
            text = tr("{ref}: {r} hàng × {c} cột", ref=area_text(a[0]), r=a[0][2] - a[0][0] + 1, c=a[0][3] - a[0][1] + 1)
        self.status.selection.setText(text)

    def current_changed(self, *_a: Any) -> None:
        self.sel.changed()
        if self._editing is None:
            self._show_source()
        self.sync_name_box()
        self.sync_format()

    def selection_done(self) -> None:
        self.ctl.clip.apply_painter()

    def sync_name_box(self) -> None:
        a = self.sel.areas()
        ref = f"{objects.quote(self.ws.title)}!{area_text(a[0], absolute=True)}".upper()
        name = next((k for k, v in self.doc.names().items() if v.lstrip("=").replace("'", "").upper() == ref.replace("'", "")), "") if len(a) == 1 else ""
        if not self.name_box.hasFocus() or not self.name_box.isModified():
            self.name_box.setText(name or area_text(self.sel.current() * 2 if self.sel.kind() != "cell" else a[0][:2] * 2))

    def sync_format(self) -> None:
        """Ribbon and properties panel follow the active cell (a little later, so that moving quickly stays smooth)."""
        if self._ready:
            self._sync_timer.start()

    def _sync_now(self) -> None:
        st = self.ctl.fmt.current()
        check = lambda cid, on: self.commands.action(cid).setChecked(bool(on))  # noqa: E731
        for cid, on in (("bold", st.bold), ("italic", st.italic), ("underline", st.underline == "single"), ("underline2", st.underline == "double"),
                        ("strike", st.strike), ("wrap", st.wrap)):
            check("home." + cid, on)
        for table, now in ((ALIGN_H, st.h), (ALIGN_V, st.v)):
            for k, cid in table.items():
                check(cid, k == now)
        ref, _t = self.ctl.data._owner()
        check("data.filter", ref)
        check("protect.hide_formulas", st.hidden)
        check("protect.workbook", self.doc.wb.security is not None and self.doc.wb.security.lockStructure)
        if not self.font_box.lineEdit().hasFocus():
            self.font_box.setEditText(st.family)
        if not self.size_box.lineEdit().hasFocus():
            self.size_box.setEditText(f"{st.size:g}")
        self.format_box.setCurrentIndex(self.format_box.findData(format_key(st.numfmt)))
        for cid, name, rgb in (("home.font_color", "fontcolor", self.ctl.fmt.font_rgb), ("home.fill_color", "fillcolor", self.ctl.fmt.fill_rgb)):
            self.commands.action(cid).setIcon(icon(name, accent="#" + rgb))
        self.right.sync()

    def sync_view_actions(self) -> None:
        if not self._ready:
            return
        check = lambda cid, on: self.commands.action(cid).setChecked(bool(on))  # noqa: E731
        v, po = self.ws.sheet_view, self.ws.print_options
        for k, cid in (("normal", "view.normal"), ("page", "view.page"), ("breaks", "view.breaks")):
            check(cid, self.view_mode == k)
        for area in ("view", "layout"):
            check(area + ".gridlines", v.showGridLines is not False)
            check(area + ".headings", v.showRowColHeaders is not False)
        check("layout.print_grid", po.gridLines)
        check("layout.print_heads", po.headings)
        check("view.formula_bar", not self.formula_bar.isHidden())
        check("view.nav", self.left.current is not None)
        check("view.right_panel", self.right.is_open())
        check("view.collapse", self.ribbon.collapsed)
        check("view.freeze", self.frozen() != (0, 0))
        check("view.split", self.workspace.second is not None)
        check("view.full", self.window().isFullScreen())
        check("formula.show", self.model().show_formulas)
        check("formula.auto", not self.doc.manual_calc)
        check("formula.manual", self.doc.manual_calc)
        check("review.track", self.ctl.review.tracking)

    def _update_stats(self) -> None:
        count, nums = 0, []
        seen: set[tuple[int, int]] | None = set() if len(self.sel.raw()) > 1 else None
        for a in self.sel.raw():
            size = (a[2] - a[0] + 1) * (a[3] - a[1] + 1)
            keys = ((r, c) for r in range(a[0], a[2] + 1) for c in range(a[1], a[3] + 1)) if size < len(self.ws._cells) else \
                [k for k in list(self.ws._cells) if a[0] <= k[0] <= a[2] and a[1] <= k[1] <= a[3]]
            for k in keys:
                cell = self.ws._cells.get(k)
                if cell is None or getattr(cell, "value", None) in (None, "") or (seen is not None and k in seen):
                    continue
                if seen is not None:
                    seen.add(k)
                count += 1
                val = self.doc.value(self.ws, *k)
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    nums.append(val)
        out: dict[str, str] = {}
        if count > 1:
            out["count"] = f"{count:,}"
        if len(nums) > 1:
            fmt = self.model().base_style(*self.sel.current()).numfmt
            show = lambda x: format_value(x, fmt if format_key(fmt) not in ("date", "time", "text") else "General")  # noqa: E731
            out.update(average=show(sum(nums) / len(nums)), sum=show(sum(nums)), min=show(min(nums)), max=show(max(nums)))
        self.status.set_stats(out)

    # ------------------------------------------------------------ view
    def set_view_mode(self, mode: str) -> None:
        from minioffice.modules.sheet.workspace.page_view import PageView

        self.finish_editing()
        self.view_mode = mode
        self.workspace.show_preview(PageView(self) if mode == "page" else None)
        self.workspace.refresh()
        self.sync_view_actions()

    def zoom_changed(self) -> None:
        self.workspace.load_sizes()
        self.status.set_zoom(self.zoom)
        if self.workspace.preview is not None:
            self.workspace.preview.reload()

    def show_properties(self, kind: str) -> None:
        self.right.show_page(kind)
        self.sync_view_actions()

    def set_read_only(self, on: bool) -> None:
        self.finish_editing()
        self.read_only = on
        for m in self.models.values():
            m.read_only = on
        for a in self._edit_actions:
            a.setEnabled(not on)
        for w in self.edit_widgets:
            w.setEnabled(not on)
        self.formula.setReadOnly(on)
        self.formula_bar.fx.setEnabled(not on)
        self.status.state.setText(tr("Chỉ xem") if on else tr("Sẵn sàng"))
        self.header.sync()
        self._sync_undo()
        self.sync_format()

    def focusInEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().focusInEvent(e)
        self.view.setFocus(e.reason())

    def changeEvent(self, e: QEvent) -> None:  # noqa: N802 - Qt API
        super().changeEvent(e)
        if e.type() == QEvent.Type.StyleChange and getattr(self, "_ready", False):
            self.workspace.refresh()

    def sizeHint(self) -> QSize:  # noqa: N802 - Qt API
        return QSize(1200, 760)

    # ------------------------------------------------- document tab API
    def is_modified(self) -> bool:
        return self._structural_dirty or not self.undo.isClean()

    def set_unmodified(self) -> None:
        self._structural_dirty = False
        self.undo.setClean()

    def payload(self) -> SheetDocument:
        """The document, prepared for saving: open sheet, active cells, pictures that can be written again."""
        wb = self.doc.wb
        wb.active = wb.worksheets.index(self.ws)
        for ws in wb.worksheets:
            ws.sheet_view.tabSelected = ws is self.ws
            for img in ws._images:
                objects.keep_bytes(img)
        return self.doc

    def save(self) -> bool:
        self.finish_editing()
        return super().save()

    def extra_save_notes(self, fmt: DocFormat) -> list[str]:
        notes = []
        if fmt == DocFormat.CSV:
            formulas = sum(1 for _ in self.doc.all_formula_cells())
            if len(self.doc.wb.worksheets) > 1:
                notes.append(tr('CSV chỉ lưu sheet đang mở ({title}); các sheet khác không được lưu.', title=self.ws.title))
            if formulas:
                notes.append(tr('CSV lưu kết quả tính, không lưu công thức.'))
            notes.append(tr('CSV không lưu định dạng, ô gộp, biểu đồ.'))
        if fmt == DocFormat.XLSX and self.doc.has_vba:
            notes.append(tr('Tài liệu có macro VBA: định dạng XLSX sẽ loại bỏ macro. Hãy chọn XLSM để giữ macro.'))
        if fmt == DocFormat.XLSM and not self.doc.has_vba:
            notes.append(tr('Bảng tính không có macro; nên lưu dạng XLSX.'))
        if self.doc.unsupported_cells:
            notes.append(tr('{v} ô dùng hàm chưa hỗ trợ tính: công thức gốc vẫn được lưu, Excel sẽ tính lại khi mở.', v=len(self.doc.unsupported_cells)))
        return notes

    def after_save(self, path: Path, fmt: DocFormat) -> None:
        self.doc.fmt = fmt

    def print_document(self) -> None:
        self.ctl.file.print()

    def export_pdf(self) -> None:
        self.ctl.file.export_pdf()

    def show_find(self) -> None:
        self.ctl.file.find()

    def add_sheet(self) -> None:
        self.ctl.cells.add_sheet()

    def close_resources(self) -> None:
        for t in (self._sync_timer, self._stats_timer, self._panel_timer):
            t.stop()
        self.ctl.view.close_windows()
        if self.find_dialog is not None:
            self.find_dialog.close()

    # -------------------------------------------------------------- AI
    def ai_context_text(self) -> str:
        a = self.sel.used(self.sel.bounds())
        if self.sel.kind() == "cell":
            a = (1, 1, self.ws.max_row, self.ws.max_column)
        lines = [tr("Vùng {v}", v=area_text(a))]
        for r in range(a[0], min(a[2], a[0] + 500) + 1):
            lines.append(",".join(format_value(self.doc.value(self.ws, r, c)) for c in range(a[1], min(a[3], a[1] + 40) + 1)))
        cell = self.ws._cells.get(self.sel.current())
        if cell is not None and cell_formula(cell.value) and not self.model().formula_hidden(*self.sel.current()):
            lines.append(tr('\nCông thức tại ô hiện tại: {value}', value=cell.value).strip("\n"))
        return "\n".join(lines)

    def ai_insert_text(self, text: str) -> bool:
        candidate = text.strip().splitlines()[0].strip("` ") if text.strip() else ""
        if not candidate or not self.may_edit(*self.sel.current()):
            return False
        if candidate.startswith("="):  # shown in the formula line; the user presses Enter to accept it
            self.formula.setFocus()
            self.edit_started(self.formula)
            self.formula.setText(candidate)
            return True
        rows = [line.split("\t") for line in text.strip().splitlines()]
        if len(rows) > 1 and any(len(r) > 1 for r in rows):
            return self.ctl.clip.paste_text(text.strip())
        return self.commit_text(*self.sel.current(), text.strip())


def _active_area(ws: Any) -> Area:
    """The selection stored in the file (its first range)."""
    for s in ws.sheet_view.selection or []:
        try:
            a = fx.parse_area(str(s.sqref).split()[0], 1, 1)
        except Exception:  # noqa: BLE001 - odd selections in files are ignored
            continue
        if a and a[2] <= max(ws.max_row, 100) and a[3] <= max(ws.max_column, 26):
            return a
    return 1, 1, 1, 1


def _commas(text: str) -> str:
    """Accept ';' between arguments, as typed in Vietnamese Excel."""
    out, quoted, braces = [], False, 0
    for ch in text:
        if ch == '"':
            quoted = not quoted
        elif not quoted:
            braces += (ch == "{") - (ch == "}")
            if ch == ";" and not braces:
                ch = ","
        out.append(ch)
    return "".join(out)


