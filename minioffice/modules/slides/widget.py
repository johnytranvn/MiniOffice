"""MiniPresentation: the presentation editor tab. It puts the parts together; commands live in the controllers."""
from __future__ import annotations

from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator

from PySide6.QtCore import QEvent, QPointF, Qt, QTimer
from PySide6.QtGui import QUndoStack
from PySide6.QtWidgets import QApplication, QDialog, QGridLayout, QMessageBox, QPushButton, QSplitter, QStackedWidget, QVBoxLayout, QWidget

from minioffice.i18n import tr
from minioffice.modules.slides import history, objects, pptx_io, printing, showprops
from minioffice.modules.slides.animation import effects
from minioffice.modules.slides.commands.catalog import register
from minioffice.modules.slides.commands.command_manager import SlideCommands
from minioffice.modules.slides.controllers import PresentationController
from minioffice.modules.slides.header.header_bar import HeaderBar
from minioffice.modules.slides.navigation.slide_list import SlideList, SlidePanel
from minioffice.modules.slides.navigation.views import ReadingView
from minioffice.modules.slides.notes.notes_panel import NotesPage, NotesPanel
from minioffice.modules.slides.oox import child, tag
from minioffice.modules.slides.pptx_io import SlidesDocument
from minioffice.modules.slides.properties.panel import RightPanel
from minioffice.modules.slides.render import SlideRenderer, shape_id
from minioffice.modules.slides.ribbon.context_menus import ContextMenus
from minioffice.modules.slides.ribbon.ribbon_bar import CONTEXT_TABS, build_ribbon
from minioffice.modules.slides.selection import Selection
from minioffice.modules.slides.statusbar.status_bar import StatusBar
from minioffice.modules.slides.workspace.rulers import Ruler
from minioffice.modules.slides.workspace.scene import SlideScene
from minioffice.modules.slides.workspace.slide_view import SlideView
from minioffice.office_compatibility.document_importer import ImportedDocument
from minioffice.office_compatibility.format_detector import DocFormat
from minioffice.ui.document_tab import DocumentTab
from minioffice.ui.ribbon import Ribbon

VIEWS = ("normal", "sorter", "notes", "reading")


class SlidesTab(DocumentTab):
    module_key = "slides"
    module_title = tr('Trình chiếu')
    default_ext = "pptx"
    save_in_thread = True

    def __init__(self, imported: ImportedDocument | None = None, parent: QWidget | None = None, payload: Any = None) -> None:
        super().__init__(imported, parent)
        self.setObjectName("SlidesRoot")
        self.doc: SlidesDocument = imported.payload if imported else (payload or pptx_io.new_presentation())
        if imported is None:
            self.source_format = DocFormat.PPTX
        self.renderer = SlideRenderer(self.doc.prs)
        self._dirty = False                 # changes outside the undo list (properties)
        self._index = 0 if len(self.doc) else -1
        self._loading = True
        self._in_step = False
        self._author: str | None = None
        self.read_only = False
        self.view_mode = "normal"
        self.color_mode = "color"
        self.opts: dict[str, bool] = {"smart": True, "guides": False, "grid": False, "snap_grid": False, "comments": True, "ruler": False}
        self.guides: list[tuple[str, float]] = []
        self.grid = 96 / 2.54               # 1 cm
        self.windows: list[Any] = []
        self.find_dialog: Any = None
        self.sorter: SlideList | None = None
        self.notes_page: NotesPage | None = None
        self.reading: ReadingView | None = None
        self.edit_widgets: list[QWidget] = []
        self._edit_actions: list[Any] = []
        self.syncers: list[Any] = []        # ribbon tabs with boxes that follow the selection
        self.undo = QUndoStack(self)
        self.undo.setUndoLimit(100)
        self.sel = Selection(self)
        self.ctl = PresentationController(self)
        self.right: Any = None
        self.commands = SlideCommands(self)
        register(self.commands)
        self.menus = ContextMenus(self)
        self.scene = SlideScene(self)
        self.canvas = SlideView(self)
        self._build()
        self._loading = False
        self.sel.changed.connect(self._selection_changed)
        self.undo.indexChanged.connect(lambda _i: self._sync_undo())
        self.undo.cleanChanged.connect(lambda _c: self._emit_title())
        self.ctl.protect.opened()
        self.panel.reload()
        self._show_slide()
        self.mode_changed()

    # ---------------------------------------------------------- layout
    def _build(self) -> None:
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        self.header = HeaderBar(self)
        lay.addWidget(self.header)
        self.ribbon = Ribbon(self)
        self.tab_index = build_ribbon(self)
        lay.addWidget(self.ribbon)
        self.center = QWidget()
        g = QGridLayout(self.center)
        g.setContentsMargins(0, 0, 0, 0)
        g.setSpacing(0)
        self.rulers = [Ruler(self, True), Ruler(self, False)]
        self.corner = QWidget()
        self.corner.setFixedSize(self.rulers[1].width(), self.rulers[0].height())
        g.addWidget(self.corner, 0, 0)
        g.addWidget(self.rulers[0], 0, 1)
        g.addWidget(self.rulers[1], 1, 0)
        g.addWidget(self.canvas, 1, 1)
        self.notes = NotesPanel(self)
        self.middle = QSplitter(Qt.Orientation.Vertical)
        self.middle.setChildrenCollapsible(False)
        self.middle.addWidget(self.center)
        self.middle.addWidget(self.notes)
        self.middle.setStretchFactor(0, 1)
        self.middle.setSizes([600, 90])
        self.views = QStackedWidget()
        self.views.addWidget(self.middle)
        self.panel = SlidePanel(self)
        self.thumbs = self.panel.list
        self.thumbs.currentRowChanged.connect(self._row_changed)
        self.thumbs.itemSelectionChanged.connect(self.sync_actions)
        self.right = RightPanel(self)
        self.split = QSplitter()
        self.split.setChildrenCollapsible(False)
        for w in (self.panel, self.views, self.right):
            self.split.addWidget(w)
        self.split.setStretchFactor(1, 1)
        self.split.setSizes([200, 900, 296])
        lay.addWidget(self.split, 1)
        self.status = StatusBar(self)
        lay.addWidget(self.status)
        for r in self.rulers:
            r.hide()
        self.corner.hide()

    @property
    def title_edit(self) -> Any:
        return self.right.page("slide").title_edit

    @property
    def body_edit(self) -> Any:
        return self.right.page("slide").body_edit

    # ---------------------------------------------------------- slides
    def current_index(self) -> int:
        return max(0, self._index)

    def current_slide(self) -> Any | None:
        return self.doc.slides[self._index] if 0 <= self._index < len(self.doc) else None

    def go_to(self, i: int) -> None:
        if not len(self.doc):
            self._index = -1
            self._show_slide()
            return
        i = max(0, min(len(self.doc) - 1, i))
        if i != self._index:
            self.finish_editing()
            self._index = i
            self.sel.ids, self.sel.cells = [], None
        self.panel.select([i])
        for x in self.panel.lists():
            x.blockSignals(True)
            x.setCurrentRow(i)
            x.blockSignals(False)
            x.scrollToItem(x.item(i))
        self._show_slide()

    def _row_changed(self, i: int) -> None:
        if self._loading or i < 0 or i == self._index:
            return
        self.finish_editing()
        self._index = i
        self.sel.ids, self.sel.cells = [], None
        src = self.sender()
        for x in self.panel.lists():
            if x is not src and x.currentRow() != i:
                x.blockSignals(True)
                x.setCurrentRow(i)
                x.blockSignals(False)
        self._show_slide()

    def _show_slide(self) -> None:
        self.scene.paper.forget()
        self.refresh()
        if self.canvas.fit:
            self.canvas.fit_slide()

    def selected_slides(self) -> list[int]:
        """Positions of the slides chosen in the panel; the current one when there is no such choice."""
        if not len(self.doc):
            return []
        got = (self.sorter if self.view_mode == "sorter" and self.sorter is not None else self.thumbs).rows()
        return got if self._index in got else [self._index]

    def chosen_slides(self) -> list[Any]:
        return [self.doc.slides[i] for i in self.selected_slides()]

    def panel_focused(self) -> bool:
        w = QApplication.focusWidget()
        return w is not None and (w is self.thumbs or w is self.sorter)

    def wheel_slides(self, delta: int) -> None:
        i = self._index + (1 if delta < 0 else -1)
        if 0 <= i < len(self.doc):
            self.go_to(i)

    def reload_thumbs(self, select: int | None = None) -> None:
        self.panel.reload()
        self.panel.mark_all()
        self.go_to(self._index if select is None else select)

    # --------------------------------------------------------- objects
    def selected(self) -> list[Any]:
        s = self.current_slide()
        if s is None or not self.sel.ids:
            return []
        want = set(self.sel.ids)
        return [e for e in objects.objects(s) if shape_id(objects.core(e)) in want]

    def _selection_changed(self) -> None:
        self.canvas.viewport().update()
        self._sync_context()
        self.format_changed()

    def open_object(self, item: Any, pos: QPointF) -> None:
        """Double click on an object."""
        from minioffice.modules.slides import smartart
        from minioffice.modules.slides.controllers.insert_controller import EQ
        from minioffice.modules.slides.render import nv

        if item.kind == "chart":
            self.ctl.chart.edit_data()
        elif item.kind == "group" and smartart.spec_of(item.el) is not None:
            self.ctl.insert.edit_smartart()
        elif item.kind == "picture" and (nv(objects.core(item.el)).get("descr") or "").startswith(EQ):
            self.ctl.insert.equation()
        elif item.kind in ("picture", "video", "audio", "object", "smartart"):
            self.right.show_page("object")
        elif self.read_only:
            self.may_change()
        else:
            cell = item.table().cell_at(item.mapFromScene(pos)) if item.kind == "table" else None
            self.canvas.edit_text(item, pos, cell)

    # --------------------------------------------------------- editing
    def may_edit(self) -> bool:
        return not self.read_only

    def may_change(self) -> bool:
        if self.read_only:
            self.statusMessage.emit(tr("Bản trình chiếu đang ở chế độ chỉ xem. Chọn Chỉnh sửa ở thanh tiêu đề để sửa."))
        return not self.read_only

    def finish_editing(self, select: bool = False) -> None:
        """Take over the text being typed. The object stays selected."""
        ed = self.canvas.editor
        if ed is not None:
            sid = ed.host.sid
            self.canvas.finish_text()
            if select:
                self.sel.set([sid])
        if self.canvas.crop is not None:
            self.ctl.picture.finish_crop()

    @contextmanager
    def change(self, text: str, whole: bool = False, merge: str = "", slides: list[Any] | None = None, slides_changed: bool = False) -> Iterator[None]:
        """Everything done to the presentation inside becomes one undo step; afterwards the window follows."""
        if self._in_step:
            yield
            return
        before = [id(s.part) for s in self.doc.slides]
        at = self.current_slide()
        with history.step(self, text, whole, merge, slides):
            yield
        self.ctl.review.record(text)
        after = [id(s.part) for s in self.doc.slides]
        moved = before != after
        if moved or slides_changed:
            if at is not None and id(at.part) in after:
                self._index = after.index(id(at.part))
            else:
                self._index = min(max(0, self._index), len(after) - 1)
            self._tidy_effects()
            self.panel.reload()
        if whole:
            self.panel.mark_all()
        else:
            self.panel.mark([*(slides or []), *([self.current_slide()] if self.current_slide() is not None else [])])
            if moved:
                self.panel.mark_all()      # slide numbers
        self.refresh(everything=whole or moved)

    def _tidy_effects(self) -> None:
        """Kept for slides that were pasted: effects of objects that do not exist would confuse PowerPoint."""
        s = self.current_slide()
        if s is not None:
            effects.prune(s)

    def place(self) -> tuple[int, list[str]]:
        return self._index, list(self.sel.ids)

    def after_restore(self, index: int, ids: list[str]) -> None:
        """Undo and redo end here."""
        self.canvas.editor = None if self.canvas.editor is None else self._drop_editor()
        self.canvas.crop = None
        self._index = min(index, len(self.doc) - 1)
        self.sel.ids, self.sel.cells = list(ids), None
        self.panel.reload()
        self.panel.mark_all()
        self.panel.select([self._index])
        for x in self.panel.lists():
            x.blockSignals(True)
            x.setCurrentRow(self._index)
            x.blockSignals(False)
        self.refresh(everything=True)
        if self.canvas.fit:
            self.canvas.fit_slide()

    def _drop_editor(self) -> None:
        ed = self.canvas.editor
        self.scene.removeItem(ed)
        ed.host.hide_text = None

    def refresh(self, everything: bool = False) -> None:
        """Show the present state of the current slide."""
        if everything:
            self.renderer.reset()
            self.scene.resize_paper()
        self.ctl.review.forget()
        self.scene.sync(everything)
        s = self.current_slide()
        look = None if s is None else (id(s.slide_layout.part), _background_xml(s), s._element.get("showMasterSp"), self.color_mode)
        if look != getattr(self, "_look", None):
            self._look = look
            self.scene.paper.forget()
        ids = {i.sid for i in self.scene.shapes}
        left = [i for i in self.sel.ids if i in ids]
        if left != self.sel.ids:
            self.sel.ids, self.sel.cells = left, None
        self.notes.edit.sync()
        if self.view_mode == "notes" and self.notes_page is not None:
            self.notes_page.sync()
        for w in self.windows:
            w.forget()
        self._sync_context()
        self.status.sync()
        self.format_changed()
        self.canvas.viewport().update()
        self._emit_title()

    def mark_dirty(self) -> None:
        self._dirty = True
        self._emit_title()

    # -------------------------------------------------- state of the UI
    def _sync_context(self) -> None:
        """Show the ribbon tab that belongs to the selected object."""
        kinds = {objects.kind_of(e) for e in self.selected()}
        show = set()
        if kinds:
            only = next(iter(kinds)) if len(kinds) == 1 else ""
            show = {{"picture": "picture", "video": "picture", "table": "table", "chart": "chart"}.get(only, "shape")}
        tabs = self.ribbon.tabs
        for key in CONTEXT_TABS:
            i = self.tab_index[key]
            if tabs.isTabVisible(i) != (key in show):
                if key not in show and tabs.currentIndex() == i:
                    tabs.setCurrentIndex(self.tab_index["home"])
                tabs.setTabVisible(i, key in show)

    def format_changed(self) -> None:
        """Buttons, boxes and the right panel follow the selection."""
        if self._loading:
            return
        timer = getattr(self, "_fmt_timer", None)
        if timer is None:
            timer = self._fmt_timer = QTimer(self)
            timer.setSingleShot(True)
            timer.setInterval(0)
            timer.timeout.connect(self.sync_format)
        timer.start()

    def sync_format(self) -> None:
        if self._loading or self.right is None:
            return
        st = self.ctl.txt.state()
        a = self.commands.action
        if st is not None:
            r, p, _x = st
            for cid, on in (("home.bold", r.bold), ("home.italic", r.italic), ("home.underline", r.underline not in ("", "none")), ("home.strike", r.strike), ("home.superscript", r.baseline > 0),
                            ("home.subscript", r.baseline < 0), ("home.left", p.align == "l"), ("home.center", p.align == "ctr"), ("home.right", p.align == "r"), ("home.justify", p.align == "just")):
                a(cid).setChecked(bool(on))
            box = getattr(self, "font_box", None)
            if box is not None:
                for w, text in ((box, r.family), (self.size_box, f"{r.size:g}")):
                    w.blockSignals(True)
                    w.setCurrentText(text)
                    w.blockSignals(False)
        self.right.sync()
        for fn in self.syncers:
            fn()
        self.sync_actions()

    def sync_actions(self) -> None:
        if self._loading or self.right is None:
            return
        a, o = self.commands.action, self.opts
        s = self.current_slide()
        t = self.ctl.trans.current()
        tool = self.canvas.tool
        kind = tool[0] if tool else ""
        fx = [e for e in self.ctl.anim.list() if e.sid in self.sel.ids and e.cls != "exit"]
        p = showprops.read(self.doc)
        run = self.ctl.show.running
        states = {
            "home.hide_slide": s is not None and self.doc.is_hidden(s), "show.hide_slide": s is not None and self.doc.is_hidden(s), "home.align_slide": self.ctl.arrange.to_slide,
            "home.painter": self.ctl.edit.painter_data is not None, "insert.image_crop": self.canvas.crop is not None, "home.sel_pane": self.right.current == "objects",
            "draw.select": tool is None, "draw.eraser": kind == "eraser", **{f"draw.{k}": kind == "pen" and tool[1] == k for k in ("pen", "pencil", "highlighter")},
            **{f"draw.{c}": kind == "shape" and tool[1] == k for c, k in (("line", "line"), ("arrow", "arrow_line"), ("rect", "rect"), ("round", "rounded"), ("ellipse", "ellipse"),
                                                                       ("triangle", "triangle"), ("textbox", "textbox"))},
            "trans.on_click": t.on_click, "anim.pane": self.right.current == "animation", "review.pane": self.right.current == "comments", "review.track": self.ctl.review.tracking,
            "show.presenter": self.ctl.show.presenter, "show.timings": p.timings, "show.loop": p.loop, "show.notes": self.notes.isVisibleTo(self.middle), "view.notes": self.notes.isVisibleTo(self.middle),
            "protect.read_only": self.read_only, "protect.final": self.ctl.protect.is_final(), "protect.restrict": self.ctl.protect.is_restricted(), "view.normal": self.view_mode == "normal",
            "view.sorter": self.view_mode == "sorter", "view.notes_page": self.view_mode == "notes", "view.reading": self.view_mode == "reading", "view.ruler": o["ruler"], "view.grid": o["grid"],
            "view.guides": o["guides"], "view.snap_grid": o["snap_grid"], "view.smart": o["smart"], "view.nav": self.panel.isVisibleTo(self.split), "view.right_panel": self.right.is_open(),
            "view.collapse": self.ribbon.collapsed, "view.full": self.window().isFullScreen(),
        }
        for cid, on in states.items():
            a(cid).setChecked(bool(on))
        for cid, cmd in self.commands.commands.items():
            if cid.startswith("trans.") and cmd.checkable and cid != "trans.on_click":
                cmd.action.setChecked(cid == "trans." + t.kind)
            elif cid.startswith("anim.") and cmd.checkable and cid != "anim.pane":
                cmd.action.setChecked(any(cid == "anim." + e.kind for e in fx))
        tbl = next((objects.core(e) for e in self.selected() if objects.kind_of(e) == "table"), None)
        if tbl is not None:
            pr = child(next(tbl.iter(tag("a:tbl"))), "tblPr")
            for cid, name in (("first_row", "firstRow"), ("last_row", "lastRow"), ("band_rows", "bandRow"), ("first_col", "firstCol"), ("last_col", "lastCol"), ("band_cols", "bandCol")):
                a("table." + cid).setChecked(pr is not None and pr.get(name) in ("1", "true"))
        for cid in ("show.pause", "show.resume", "show.previous", "show.next", "show.end", "show.black", "show.white", "show.laser", "show.pen", "show.highlighter"):
            a(cid).setEnabled(run is not None)
        self._sync_undo()

    def _sync_undo(self) -> None:
        for cid, can, text in (("home.undo", self.undo.canUndo(), self.undo.undoText()), ("home.redo", self.undo.canRedo(), self.undo.redoText())):
            a = self.commands.action(cid)
            a.setEnabled(can and not self.read_only)
            a.setToolTip(self.commands.commands[cid].text + (f": {text}" if can and text else ""))

    def tool_changed(self) -> None:
        self.sync_actions()

    def options_changed(self) -> None:
        for r in self.rulers:
            r.setVisible(self.opts["ruler"])
        self.corner.setVisible(self.opts["ruler"])
        self.canvas.viewport().update()
        self.sync_actions()

    def mode_changed(self) -> None:
        """Read-only was switched on or off."""
        for a in self._edit_actions:
            a.setEnabled(not self.read_only)
        for w in self.edit_widgets:
            w.setEnabled(not self.read_only)
        if self.read_only:
            self.canvas.set_tool(None)
        self.notes.edit.sync()
        self.header.sync()
        self.sync_format()
        self.canvas.viewport().update()

    def zoom_changed(self, z: float) -> None:
        if hasattr(self, "status"):
            self.status.set_zoom(z)
            self.rulers_moved()

    def rulers_moved(self) -> None:
        for r in getattr(self, "rulers", []):
            r.update()

    def mouse_at(self, pos: QPointF | None) -> None:
        for r in self.rulers if self.opts["ruler"] else []:
            r.mark = None if pos is None else (pos.x() if r.horizontal else pos.y())
            r.update()

    def show_effects(self) -> bool:
        """Are the numbers of the effects shown on the slide?"""
        return self.right is not None and (self.right.current == "animation" or self.ribbon.tabs.currentIndex() == self.tab_index["animations"])

    def show_notes(self, on: bool) -> None:
        if on and self.view_mode != "normal":
            self.set_view_mode("normal")
        self.notes.setVisible(on)
        self.sync_actions()

    def set_view_mode(self, mode: str) -> None:
        self.finish_editing()
        if self.view_mode == "reading" and self.reading is not None and mode != "reading":
            self.reading.end()
        self.view_mode = mode
        if mode == "sorter":
            if self.sorter is None:
                self.sorter = SlideList(self, grid=True)
                self.views.addWidget(self.sorter)
                self.sorter.currentRowChanged.connect(self._row_changed)
                self.sorter.itemSelectionChanged.connect(self.sync_actions)
            self.sorter.reload()
            self.sorter.blockSignals(True)
            self.sorter.setCurrentRow(self._index)
            self.sorter.blockSignals(False)
            self.views.setCurrentWidget(self.sorter)
            self.sorter.setFocus()
        elif mode == "notes":
            if self.notes_page is None:
                self.notes_page = NotesPage(self)
                self.views.addWidget(self.notes_page)
            self.notes_page.sync()
            self.views.setCurrentWidget(self.notes_page)
        elif mode == "reading" and len(self.doc):
            if self.reading is None:
                self.reading = ReadingView(self)
                self.views.addWidget(self.reading)
            self.views.setCurrentWidget(self.reading)
            self.reading.begin()
        else:
            self.view_mode = "normal"
            self.views.setCurrentWidget(self.middle)
            self.canvas.setFocus()
        self.sync_actions()

    def set_read_only(self, on: bool) -> None:
        if on != self.read_only:
            self.ctl.protect.read_only(on)
            self.header.sync()

    # --------------------------------------------------------- dialogs
    def info(self, text: str) -> None:
        self.statusMessage.emit(text)
        QMessageBox.information(self, "MiniPresentation", text)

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

    def author(self) -> str:
        if self._author is None:
            import getpass

            try:
                self._author = getpass.getuser()
            except Exception:  # noqa: BLE001 - no user name available
                self._author = "MiniOffice"
        return self._author

    def set_author(self, name: str) -> None:
        self._author = name.strip() or None

    @staticmethod
    def length(px: float) -> str:
        return f"{px / 96 * 2.54:.2f} cm"

    # -------------------------------------------------------- document
    def is_modified(self) -> bool:
        ed = self.canvas.editor if hasattr(self, "canvas") else None
        return self._dirty or not self.undo.isClean() or (ed is not None and ed.modified())

    def set_unmodified(self) -> None:
        self._dirty = False
        self.undo.setClean()

    def payload(self) -> SlidesDocument:
        self.finish_editing()
        return self.doc

    def _emit_title(self, *args: object) -> None:
        super()._emit_title(*args)
        if hasattr(self, "header"):
            self.header.sync()

    def all_text(self) -> str:
        return self.doc.all_text()

    def close_resources(self) -> None:
        self.undo.blockSignals(True)     # it reports a last change while the window is taken apart
        self.ctl.show.end()
        if self.reading is not None:
            self.reading.end()
        for w in list(self.windows):
            w.close()
        super().close_resources()

    def changeEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().changeEvent(e)
        if e.type() in (QEvent.Type.PaletteChange, QEvent.Type.StyleChange) and hasattr(self, "canvas"):
            self.canvas.apply_theme()

    def showEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().showEvent(e)
        if self.canvas.fit:
            QTimer.singleShot(0, lambda: self.canvas.fit_slide() if self.canvas.fit else None)

    # ----------------------------------- entry points used by the window
    def add_slide(self, layout_index: int | None = None) -> None:
        self.ctl.slides.add(layout_index)

    def duplicate_slide(self) -> None:
        self.ctl.slides.duplicate()

    def delete_slide(self) -> None:
        self.ctl.slides.delete()

    def move_slide(self, delta: int) -> None:
        self.ctl.slides.move_down() if delta > 0 else self.ctl.slides.move_up()

    def add_shape(self, kind: str) -> None:
        """A shape of the usual size in the middle of the slide."""
        if self.current_slide() is not None and self.may_change():
            r = self.scene.paper.rect().center()
            self.ctl.insert.finish_tool(("shape", kind), _point(r), r, r)

    def start_show(self, start: int = 0) -> None:
        self.ctl.show.from_start() if start == 0 else self.ctl.show.from_current()

    def export_pdf(self) -> None:
        self.ctl.file.export_pdf()

    def print_document(self) -> None:
        self.ctl.file.print()

    def ai_context_text(self) -> str:
        """What an AI command works on: the selected text, the current slide for commands about one slide, else everything."""
        ed = self.canvas.editor
        if ed is not None and ed.textCursor().hasSelection():
            return ed.textCursor().selection().toPlainText()
        s = self.current_slide()
        if s is not None and self._ai_action() in ("rewrite_slide", "speaker_notes", "translate_slides"):
            return "\n".join(t for t in (self.doc.shape_text(x) for x in s.shapes if x.has_text_frame) if t.strip())
        return self.doc.all_text()

    def _ai_action(self) -> str:
        """The command chosen in the AI panel of the main window."""
        dock = getattr(self.window(), "ai_dock", None)
        return dock.widget().action.currentData() or "" if dock is not None else ""

    def ai_insert_text(self, text: str) -> bool:
        """Text from the AI panel: an outline becomes slides, anything else a text box or, for notes, the notes."""
        from minioffice.modules.ai.prompts import parse_slide_outline

        if not self.may_change():
            return False
        self.finish_editing()
        if self._ai_action() == "speaker_notes" and self.current_slide() is not None:
            with self.change(tr("Ghi chú")):
                self.doc.set_notes_text(self.current_slide(), text.strip())
            self.show_notes(True)
            return True
        outline = parse_slide_outline(text)
        if outline:
            with self.change(tr("Tạo slide từ nội dung AI"), slides_changed=True):
                n = self.doc.add_outline(outline)
            self.go_to(len(self.doc) - n)
            self.statusMessage.emit(tr('Đã tạo {n} slide từ nội dung AI', n=n))
            return True
        if self.current_slide() is None:
            return False
        self.ctl.insert.textbox_with(text[:2000])
        return True


def _background_xml(slide: Any) -> bytes:
    """What the paper of a slide depends on in the slide itself: its background."""
    from lxml import etree

    bg = child(slide._element.cSld, "bg")
    return etree.tostring(bg) if bg is not None else b""


def _point(p: QPointF) -> Any:
    from PySide6.QtCore import QRectF, QSizeF

    return QRectF(p, QSizeF(0, 0))


def export_pdf_builtin(doc: SlidesDocument, renderer: SlideRenderer, path: Path) -> None:
    """Every slide on a PDF page, drawn by MiniPresentation itself (no LibreOffice needed)."""
    printing.write_pdf(printing.Pages(doc, renderer, items=list(range(len(doc)))), Path(path))
