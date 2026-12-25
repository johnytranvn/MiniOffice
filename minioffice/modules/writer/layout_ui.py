"""MiniWriter Layout tab features: text columns, line numbers and hyphenation (mixed into WriterTab)."""
from __future__ import annotations

from PySide6.QtCore import QTimer
from PySide6.QtGui import QTextBlockFormat, QTextCursor
from PySide6.QtWidgets import QMessageBox

from minioffice.i18n import tr
from minioffice.modules.writer import columns as co
from minioffice.modules.writer import hyphenation as hy
from minioffice.modules.writer import line_numbers as lnum
from minioffice.modules.writer.docx_session import mm_to_px


class LayoutUIMixin:
    # ================================================================ commands
    def _register_layout_commands(self) -> None:
        add = self.commands.add
        self.commands.current_tab = tr("Bố cục")
        labels = co.preset_labels()
        tips = {"one": tr("Bỏ chia cột: văn bản về một cột"), "two": tr("Chia văn bản thành hai cột bằng nhau"),
                "three": tr("Chia văn bản thành ba cột bằng nhau"), "left": tr("Hai cột, cột trái hẹp hơn"),
                "right": tr("Hai cột, cột phải hẹp hơn")}
        for key in ("one", "two", "three", "left", "right"):
            add(f"layout.columns_{key}", labels[key], lambda k=key: self.set_columns(k), "▥", tips[key])
        add("layout.columns_more", tr("Thêm cột..."), self.columns_dialog, "▥",
            tr("Số cột, độ rộng, khoảng cách, đường kẻ giữa các cột"))
        ml = lnum.mode_labels()
        for key in lnum.MODES:
            add(f"layout.ln_{key}", ml[key], lambda on=False, k=key: self.set_line_numbers(k), "≣",
                checkable=True)
        add("layout.ln_suppress", tr("Bỏ đánh số đoạn hiện tại"), lambda on=False: self.suppress_line_numbers(on),
            "≣", tr("Các dòng của đoạn đang chọn không được đánh số"), checkable=True)
        add("layout.ln_options", tr("Tùy chọn đánh số dòng..."), self.line_numbers_dialog, "≣")
        add("layout.hyph_none", tr("Không ngắt"), lambda on=False: self.set_hyphenation(False), "‐",
            tr("Bỏ ngắt từ tự động"), checkable=True)
        add("layout.hyph_auto", tr("Tự động"), lambda on=False: self.set_hyphenation(True), "‐",
            tr("Tự ngắt các từ dài ở cuối dòng (dấu gạch nối chỉ hiện khi từ bị ngắt)"), checkable=True)
        add("layout.hyph_manual", tr("Thủ công..."), self.manual_hyphenation, "‐",
            tr("Chọn chỗ ngắt cho từng từ ở đầu dòng"))
        add("layout.hyph_options", tr("Tùy chọn ngắt từ..."), self.hyphenation_dialog, "‐")

    def _init_layout_features(self) -> None:
        doc = self.data.qdoc
        self._columns_timer = QTimer(self)
        self._columns_timer.setSingleShot(True)
        self._columns_timer.setInterval(60)
        self._columns_timer.timeout.connect(self.reflow_columns)
        self._reflowing = False
        doc.contentsChanged.connect(self._schedule_columns)
        self._hyph_dirty: set[int] = set()
        self._hyph_busy = False
        self._hyph_timer = QTimer(self)
        self._hyph_timer.setSingleShot(True)
        self._hyph_timer.setInterval(350)
        self._hyph_timer.timeout.connect(self._hyphenate_dirty)
        doc.contentsChange.connect(self._hyph_changed)
        self._ln_cache = None
        self._auto_steps: list[tuple[int, int]] = []   # (undo steps before, after) of automatic re-layouts
        self._auto_quiet = False
        doc.undoCommandAdded.connect(self._prune_auto_steps)
        self._on_load_layout()
        self.sync_layout_actions()

    def _on_load_layout(self) -> None:
        """Columns and hyphenation read from the file: laid out at once, not an undo step."""
        doc = self.data.qdoc
        if not (co.column_tables(doc) or (self.data.session.hyph_auto and hy.available())):
            return
        self._settle_load()
        QTimer.singleShot(0, self._settle_load)      # once more when the page has its final size

    def _settle_load(self) -> None:
        doc = self.data.qdoc
        fresh = doc.availableUndoSteps() == 0
        if not fresh:
            return
        modified = doc.isModified()
        if self.data.session.hyph_auto and hy.available() and not getattr(self, "_hyph_loaded", False):
            self._hyph_loaded = True
            self._hyph_busy = True
            try:
                hy.hyphenate_blocks(doc, self.hyph_settings())
            finally:
                self._hyph_busy = False
        self.reflow_columns()
        self._columns_timer.stop()
        doc.clearUndoRedoStacks()
        self._auto_steps.clear()
        doc.setModified(modified)

    # ================================================================ columns
    def _schedule_columns(self) -> None:
        if not self._reflowing and co.column_tables(self.data.qdoc):
            self._columns_timer.start()

    def column_metrics(self) -> dict:
        page = self.data.session.page
        z = self.zoom
        ph = 0.0 if self.web_layout else self.data.qdoc.pageSize().height()
        return {"ph": ph, "top": mm_to_px(page.top_mm) * z, "bottom": mm_to_px(page.bottom_mm) * z, "z": z,
                "device": self._zoom_device, "min_line": 14 * z}

    def reflow_columns(self) -> bool:
        """Re-balance every block of columns (after an edit, a page setup change or opening a file)."""
        if self._reflowing:
            return False
        tables = co.column_tables(self.data.qdoc)
        if not tables:
            return False
        if self._auto_quiet:
            return False
        self._reflowing = True
        changed = False
        before = self.data.qdoc.availableUndoSteps()
        try:
            cur = self.editor.textCursor()
            m = self.column_metrics()
            for t in tables:
                for _ in range(3):           # rows change the room of the next rows: settle quickly
                    if not co.rebalance(t, m, cur):
                        break
                    changed = True
            if changed:
                self.editor.setTextCursor(cur)
                self._record_auto(before)
        finally:
            self._reflowing = False
        return changed

    # ================================================================ undo of automatic re-layouts
    def _record_auto(self, before: int) -> None:
        doc = self.data.qdoc
        if doc.availableUndoSteps() > before:
            # a format command closes the step: the next typed letters cannot merge into the re-layout
            bar = QTextCursor(doc)
            bar.joinPreviousEditBlock()
            bar.setBlockFormat(bar.blockFormat())
            bar.endEditBlock()
        after = doc.availableUndoSteps()
        if after > before:
            self._auto_steps = [m for m in self._auto_steps if m[1] <= before]
            self._auto_steps.append((before, after))

    def _prune_auto_steps(self) -> None:
        doc = self.data.qdoc
        if not doc.isRedoAvailable():
            now = doc.availableUndoSteps()
            self._auto_steps = [m for m in self._auto_steps if m[1] <= now]

    def smart_undo(self) -> None:
        """Undo the user's last edit together with the re-flow of the columns / re-hyphenation it caused."""
        doc = self.data.qdoc
        self._auto_quiet = True
        try:
            ends = {a for _b, a in self._auto_steps}
            while doc.isUndoAvailable() and doc.availableUndoSteps() in ends:
                self.editor.undo()
            if doc.isUndoAvailable():
                self.editor.undo()
        finally:
            self._columns_timer.stop()
            self._hyph_timer.stop()
            self._hyph_dirty.clear()
            QTimer.singleShot(0, self._end_quiet)

    def smart_redo(self) -> None:
        doc = self.data.qdoc
        self._auto_quiet = True
        try:
            if doc.isRedoAvailable():
                self.editor.redo()
            starts = {b for b, _a in self._auto_steps}
            while doc.isRedoAvailable() and doc.availableUndoSteps() in starts:
                self.editor.redo()
        finally:
            self._columns_timer.stop()
            self._hyph_timer.stop()
            self._hyph_dirty.clear()
            QTimer.singleShot(0, self._end_quiet)

    def _end_quiet(self) -> None:
        self._columns_timer.stop()
        self._hyph_timer.stop()
        self._hyph_dirty.clear()
        self._auto_quiet = False

    def _body_w(self) -> float:
        return self.data.session.page.body_width_px

    def _top_level_range(self, cur: QTextCursor) -> tuple[int, int] | None:
        """(start, end) of the whole top-level paragraphs covered by *cur*, or None inside a table."""
        doc = self.data.qdoc
        a, b = sorted((cur.anchor(), cur.position()))
        ca, cb = QTextCursor(doc), QTextCursor(doc)
        ca.setPosition(a)
        cb.setPosition(b)
        for c in (ca, cb):
            if c.currentFrame() is not doc.rootFrame():
                return None
        return a, b

    def set_columns(self, key, scope: str | None = None) -> None:
        """Layout > Columns: *key* is a preset name or a ColumnSettings."""
        if self.editor.isReadOnly():
            return
        st = key if isinstance(key, co.ColumnSettings) else (co.PRESETS.get(key) or co.ColumnSettings(1))
        doc = self.data.qdoc
        cur = self.editor.textCursor()
        here = co.column_table_at(cur)
        if scope is None:
            scope = "this" if here is not None and not cur.hasSelection() else \
                ("selection" if cur.hasSelection() else "all")
        edit = QTextCursor(doc)
        edit.beginEditBlock()
        try:
            self._reflowing = True
            if scope == "this" and here is not None:
                if st.n <= 1:
                    start, end = co.remove_columns(here)
                    self._caret_to(start)
                else:
                    co.apply_settings(here, st, self._body_w())
                msg = tr("Đã đổi số cột thành {n}", n=st.n)
            else:
                if scope == "selection":
                    rng = self._top_level_range(cur)
                    if rng is None:
                        QMessageBox.information(self, tr("Cột"), tr("Hãy chọn các đoạn văn nằm ngoài bảng để chia "
                                                                    "cột."))
                        return
                    a, b = rng
                    a, b = self._unwrap_columns_in(a, b)
                elif scope == "forward":
                    start = cur.block().position() if here is None else here.firstPosition() - 1
                    if here is not None:
                        co.remove_columns(here)
                    a, b = self._unwrap_columns_in(start, doc.characterCount() - 1)
                else:  # whole document
                    a, b = self._unwrap_columns_in(0, doc.characterCount() - 1)
                if st.n <= 1:
                    msg = tr("Văn bản đã về một cột")
                else:
                    if a > b or not self._range_has_text(a, b):
                        QMessageBox.information(self, tr("Cột"), tr("Không có văn bản để chia cột."))
                        return
                    t = co.make_columns(doc, a, b, st, self._body_w())
                    self._caret_to(t.cellAt(0, 0).firstPosition())
                    msg = tr("Đã chia văn bản thành {n} cột", n=st.n)
        finally:
            self._reflowing = False
            edit.endEditBlock()
        self.reflow_columns()
        self.sync_layout_actions()
        self.statusMessage.emit(msg)

    def _range_has_text(self, a: int, b: int) -> bool:
        c = QTextCursor(self.data.qdoc)
        c.setPosition(a)
        c.setPosition(b, QTextCursor.MoveMode.KeepAnchor)
        return bool(c.selectedText().strip()) or b > a

    def _unwrap_columns_in(self, a: int, b: int) -> tuple[int, int]:
        """Remove the column blocks that touch a..b (their text stays); returns the updated range."""
        doc = self.data.qdoc
        while True:
            hit = None
            for t in co.column_tables(doc):
                ts, te = t.firstPosition() - 1, t.lastPosition() + 1
                if ts <= b and te >= a:
                    hit = t
                    break
            if hit is None:
                break
            before = doc.characterCount()
            ts = hit.firstPosition() - 1
            co.remove_columns(hit)
            delta = doc.characterCount() - before
            a = min(a, ts)
            b = max(a, b + delta)
        b = min(b, doc.characterCount() - 1)
        return a, b

    def _caret_to(self, pos: int) -> None:
        c = self.editor.textCursor()
        c.setPosition(max(0, min(pos, self.data.qdoc.characterCount() - 1)))
        self.editor.setTextCursor(c)

    def columns_dialog(self) -> None:
        if self.editor.isReadOnly():
            return
        cur = self.editor.textCursor()
        here = co.column_table_at(cur)
        dlg = co.ColumnsDialog(co.settings_of(here) if here is not None else co.ColumnSettings(1), self._body_w(),
                               cur.hasSelection() and here is None, here is not None, self)
        if dlg.exec():
            self.set_columns(dlg.settings(), dlg.scope())

    def columns_page_changed(self) -> None:
        """The text width changed (margins, paper): re-size and re-flow the columns."""
        tables = co.column_tables(self.data.qdoc)
        if not tables:
            return
        had = self.data.qdoc.availableUndoSteps()
        self._reflowing = True
        try:
            for t in tables:
                fmt = co.table_format(co.settings_of(t), self._body_w(), t.format())
                t.setFormat(fmt)
        finally:
            self._reflowing = False
        self.reflow_columns()
        if not had:
            self.data.qdoc.clearUndoRedoStacks()

    def column_key(self, e) -> bool:
        """Keys that cross from one column to the next (the columns are one flow of text)."""
        from PySide6.QtCore import Qt

        if self.editor.isReadOnly():
            return False
        cur = self.editor.textCursor()
        table = co.column_table_at(cur)
        if table is None or cur.currentTable() is not table:
            return False
        cell = table.cellAt(cur)
        if not cell.isValid():
            return False
        key, mods = e.key(), e.modifiers()
        plain = not (mods & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier))
        if key == Qt.Key.Key_Tab and plain and not (mods & Qt.KeyboardModifier.ShiftModifier):
            cur.insertText("\t")
            return True
        if key == Qt.Key.Key_Backspace and plain and not cur.hasSelection() \
                and cur.position() == cell.firstPosition():
            if co.join_with_previous(table, cell):
                return True
            return True                      # never merge table cells
        if key == Qt.Key.Key_Delete and plain and not cur.hasSelection() and cur.position() == cell.lastPosition():
            co.delete_at_end(table, cell)
            return True
        if key in (Qt.Key.Key_Down, Qt.Key.Key_Up) and plain:
            mode = QTextCursor.MoveMode.KeepAnchor if mods & Qt.KeyboardModifier.ShiftModifier else \
                QTextCursor.MoveMode.MoveAnchor
            if mode == QTextCursor.MoveMode.KeepAnchor:
                return False
            probe = QTextCursor(cur)
            step = 1 if key == Qt.Key.Key_Down else -1
            moved = probe.movePosition(QTextCursor.MoveOperation.Down if step > 0 else QTextCursor.MoveOperation.Up)
            if moved and table.cellAt(probe).isValid() and table.cellAt(probe).row() == cell.row() \
                    and table.cellAt(probe).column() == cell.column():
                return False                 # still in the same column: normal movement
            other = co.next_cell(table, cell, step)
            if other is None:
                return False
            c = other.firstCursorPosition() if step > 0 else other.lastCursorPosition()
            self.editor.setTextCursor(c)
            return True
        return False

    # ================================================================ line numbers
    def line_numbering(self) -> lnum.LineNumbering:
        return lnum.get(self.data.session.page)

    def set_line_numbers(self, mode: str) -> None:
        if self.editor.isReadOnly():
            self.sync_layout_actions()
            return
        ln = self.line_numbering()
        ln.mode = mode
        lnum.put(self.data.session.page, ln)
        self._line_numbers_changed(tr("Đã tắt số dòng") if mode == "none" else
                                   tr("Số dòng: {v}", v=lnum.mode_labels()[mode]))

    def line_numbers_dialog(self) -> None:
        if self.editor.isReadOnly():
            return
        dlg = lnum.LineNumbersDialog(self.line_numbering(), self)
        if dlg.exec():
            lnum.put(self.data.session.page, dlg.value())
            self._line_numbers_changed(tr("Đã đổi cách đánh số dòng"))

    def _line_numbers_changed(self, msg: str) -> None:
        self._ln_cache = None
        self.data.qdoc.setModified(True)
        self.sync_layout_actions()
        self.editor.overlay.update()
        self.statusMessage.emit(msg)

    def suppress_line_numbers(self, on: bool) -> None:
        if self.editor.isReadOnly():
            return
        bf = QTextBlockFormat()
        if on:
            bf.setProperty(lnum.PROP_NO_LN, True)
            self.editor.textCursor().mergeBlockFormat(bf)
        else:
            cur = self.editor.textCursor()
            cur.beginEditBlock()
            a, b = sorted((cur.anchor(), cur.position()))
            blk = self.data.qdoc.findBlock(a)
            while blk.isValid() and blk.position() <= b:
                c = QTextCursor(blk)
                f = blk.blockFormat()
                f.clearProperty(lnum.PROP_NO_LN)
                c.setBlockFormat(f)
                blk = blk.next()
            cur.endEditBlock()
        self._ln_cache = None
        self.editor.overlay.update()

    def line_number_marks(self) -> list:
        """Numbers to draw in the editor (cached per text revision, page size and zoom)."""
        ln = self.line_numbering()
        if not ln.on or self.web_layout:
            return []
        doc = self.data.qdoc
        key = (doc.revision(), doc.pageSize().height(), self.zoom, ln.mode, ln.start, ln.count_by,
               ln.distance_mm, doc.documentLayout().documentSize().height())
        if self._ln_cache is None or self._ln_cache[0] != key:
            self._ln_cache = (key, lnum.marks(doc, ln, doc.pageSize().height(), self.zoom))
        return self._ln_cache[1]

    # ================================================================ hyphenation
    def hyph_settings(self) -> hy.HyphenSettings:
        s = self.data.session
        return hy.HyphenSettings(s.hyph_auto, s.hyph_caps, s.hyph_min_len, s.hyph_lang)

    def _put_hyph(self, st: hy.HyphenSettings) -> None:
        s = self.data.session
        s.hyph_auto, s.hyph_caps, s.hyph_min_len, s.hyph_lang = st.auto, st.caps, st.min_len, st.lang
        s.hyph_changed = True

    def _need_pyphen(self) -> bool:
        if hy.available():
            return True
        QMessageBox.information(self, tr("Ngắt từ"), tr("Thiếu thư viện ngắt từ Pyphen trong bản cài đặt này nên "
                                                       "không ngắt từ được. Cài lại MiniOffice hoặc chạy "
                                                       "\"pip install pyphen\"."))
        self.sync_layout_actions()
        return False

    def set_hyphenation(self, auto: bool) -> None:
        if self.editor.isReadOnly():
            self.sync_layout_actions()
            return
        if auto and not self._need_pyphen():
            return
        st = self.hyph_settings()
        st.auto = auto
        self._apply_hyph(st)

    def _apply_hyph(self, st: hy.HyphenSettings) -> None:
        doc = self.data.qdoc
        self._put_hyph(st)
        cur = QTextCursor(doc)
        self._hyph_busy = True
        cur.beginEditBlock()
        try:
            if st.auto:
                n = hy.hyphenate_blocks(doc, st)
            else:
                n = hy.clear_all(doc)
        finally:
            cur.endEditBlock()
            self._hyph_busy = False
        doc.setModified(True)
        self.sync_layout_actions()
        self.statusMessage.emit(tr("Đã bật ngắt từ tự động ({n} chỗ ngắt)", n=n) if st.auto
                                else tr("Đã tắt ngắt từ tự động"))

    def hyphenation_dialog(self) -> None:
        if self.editor.isReadOnly() or not self._need_pyphen():
            return
        dlg = hy.HyphenationDialog(self.hyph_settings(), self)
        if dlg.exec():
            self._apply_hyph(dlg.value())

    def manual_hyphenation(self) -> None:
        if self.editor.isReadOnly() or not self._need_pyphen():
            return
        doc = self.data.qdoc
        cur = self.editor.textCursor()
        st = self.hyph_settings()
        a, b = (sorted((cur.anchor(), cur.position())) if cur.hasSelection() else (0, doc.characterCount()))
        done = 0
        asked = set()
        while True:
            words = [w for w in hy.line_start_words(doc, st, a, b) if w[0] not in asked]
            if not words:
                break
            pos, word = words[0]
            asked.add(pos)
            sel = QTextCursor(doc)
            sel.setPosition(pos)
            sel.setPosition(pos + len(word), QTextCursor.MoveMode.KeepAnchor)
            self.editor.setTextCursor(sel)
            dlg = hy.ManualHyphenDialog(word, hy.points(word, st), self)
            dlg.exec()
            if dlg.result_code == "cancel":
                break
            if dlg.result_code == "yes":
                ins = QTextCursor(doc)
                ins.setPosition(pos + dlg.point())
                ins.insertText(hy.SHY)
                done += 1
                b += 1
        self.statusMessage.emit(tr("Đã ngắt thủ công {n} từ", n=done))

    def _hyph_changed(self, pos: int, removed: int, added: int) -> None:
        if self._hyph_busy or not self.data.session.hyph_auto:
            return
        doc = self.data.qdoc
        first = doc.findBlock(pos)
        last = doc.findBlock(pos + max(added, 0))
        if not first.isValid():
            return
        end = last.blockNumber() if last.isValid() else first.blockNumber()
        self._hyph_dirty.update(range(first.blockNumber(), end + 1))
        self._hyph_timer.start()

    def _hyphenate_dirty(self) -> None:
        if not self._hyph_dirty or not self.data.session.hyph_auto or not hy.available():
            self._hyph_dirty.clear()
            return
        doc = self.data.qdoc
        st = self.hyph_settings()
        numbers = sorted(self._hyph_dirty)
        self._hyph_dirty.clear()
        if self._auto_quiet:
            return
        caret = self.editor.textCursor()
        cur = QTextCursor(doc)
        before = doc.availableUndoSteps()
        self._hyph_busy = True
        cur.beginEditBlock()
        try:
            for n in numbers:
                b = doc.findBlockByNumber(n)
                if b.isValid():
                    hy.hyphenate_block(b, st)
        finally:
            cur.endEditBlock()
            self._hyph_busy = False
        self.editor.setTextCursor(caret)
        self._record_auto(before)

    # ================================================================ ribbon state
    def sync_layout_actions(self) -> None:
        cmds = self.commands.commands
        ln = self.line_numbering()
        for key in lnum.MODES:
            a = cmds.get(f"layout.ln_{key}")
            if a is not None and a.action is not None:
                a.action.blockSignals(True)
                a.action.setChecked(ln.mode == key)
                a.action.blockSignals(False)
        auto = self.data.session.hyph_auto
        for cid, val in (("layout.hyph_auto", auto), ("layout.hyph_none", not auto),
                         ("layout.ln_suppress",
                          bool(self.editor.textCursor().blockFormat().property(lnum.PROP_NO_LN)))):
            a = cmds.get(cid)
            if a is not None and a.action is not None:
                a.action.blockSignals(True)
                a.action.setChecked(val)
                a.action.blockSignals(False)
