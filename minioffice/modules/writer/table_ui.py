"""Commands of the contextual table tabs "Thiết kế bảng" (Table Design) and "Bố cục bảng" (Table Layout).

Mixed into WriterTab: uses ``self.editor``, ``self.commands``, ``self.layer`` and ``self.data``."""
from __future__ import annotations

from PySide6.QtCore import QPointF, QRectF, Qt, QTimer
from PySide6.QtGui import QColor, QTextCursor
from PySide6.QtWidgets import QMessageBox

from minioffice.i18n import tr
from minioffice.modules.writer.columns import user_table
from minioffice.modules.writer import table_advanced as ta
from minioffice.modules.writer.commands import Status

SHADES = ("#FFFFFF", "#F2F2F2", "#D9D9D9", "#BFBFBF", "#DCE5F4", "#B4C7E7", "#3B6BC2", "#1F3864", "#FBE4D5",
          "#F8CBAD", "#D9692A", "#E2EFDA", "#C5E0B4", "#5A9A3A", "#FFF2CC", "#FFE699", "#BF9000", "#E0F2F1",
          "#7FC6C0", "#0F6B63", "#FCE4EC", "#C00000")
PEN_COLORS = ("#000000", "#404040", "#7F7F7F", "#BFBFBF", "#FFFFFF", "#C00000", "#FF0000", "#ED7D31", "#FFC000",
              "#70AD47", "#00B050", "#3B6BC2", "#0070C0", "#1F3864", "#7030A0")


class TableUIMixin:
    # ------------------------------------------------------------ commands
    def _register_table_advanced_commands(self) -> None:
        add = self.commands.add
        t = self._in_table
        self.table_pen = ta.Pen("single", 0.5, "#000000")
        self.table_border_choice = "all"
        self.table_shade = "#DCE5F4"
        self.border_painter = False
        self.table_gridlines = False
        self.commands.current_tab = tr("Thiết kế bảng")
        labels = {"header": tr("Hàng tiêu đề"), "total": tr("Hàng tổng"), "band_rows": tr("Hàng xen kẽ"),
                  "first_col": tr("Cột đầu tiên"), "last_col": tr("Cột cuối cùng"), "band_cols": tr("Cột xen kẽ")}
        tips = {"header": tr("Định dạng đặc biệt cho hàng đầu của bảng"),
                "total": tr("Định dạng đặc biệt cho hàng cuối (hàng tổng)"),
                "band_rows": tr("Tô màu xen kẽ các hàng để dễ đọc"),
                "first_col": tr("Chữ đậm ở cột đầu tiên"), "last_col": tr("Chữ đậm ở cột cuối cùng"),
                "band_cols": tr("Tô màu xen kẽ các cột")}
        for key, bit in ta.LOOK_OPTIONS:
            add(f"tbl.look_{key}", labels[key], lambda on=False, b=bit: self.table_look_toggled(b, on), "☑",
                tips[key], checkable=True)
        for key, st in ta.styles().items():
            add(f"tbl.style_{key}", st["label"], t(lambda k=key: self.apply_table_style(k)), "▦",
                tr("Áp dụng kiểu bảng: {v}", v=st["label"]))
        add("tbl.style_clear", tr("Xóa kiểu bảng"), t(self.clear_table_style), "⊘",
            tr("Bỏ màu nền và kiểu chữ của kiểu bảng, giữ lưới mảnh màu đen"))
        add("tbl.shading", tr("Tô nền ô"), t(lambda: self.shade_table_cells(QColor(self.table_shade))), "▧",
            tr("Tô màu nền cho các ô đang chọn"))
        add("tbl.shading_none", tr("Không tô nền"), t(lambda: self.shade_table_cells(None)), "▢")
        for key, label in ta.border_choice_labels().items():
            add(f"tbl.border_{key}", label, t(lambda k=key: self.apply_table_borders(k)), "▦",
                tr("Áp dụng nét viền hiện tại cho: {v}", v=label))
        add("tbl.borders", tr("Đường viền"), t(lambda: self.apply_table_borders(self.table_border_choice)), "▦",
            tr("Kẻ viền cho các ô đang chọn bằng kiểu nét, độ dày và màu bút hiện tại"))
        add("tbl.pen_color", tr("Màu bút"), None, "✎", tr("Màu của đường viền sẽ kẻ"), edit=False)
        add("tbl.border_painter", tr("Chổi kẻ viền"), self.set_border_painter, "🖌",
            tr("Bấm gần một cạnh ô để kẻ cạnh đó bằng nét hiện tại. Esc để thoát."), checkable=True)
        add("tbl.border_styles", tr("Kiểu viền"), None, "═", tr("Chọn nhanh một kiểu nét viền"), edit=False)
        self.commands.current_tab = tr("Bố cục bảng")
        add("tbl.gridlines", tr("Xem đường lưới"), self.set_table_gridlines, "⊞",
            tr("Hiện đường lưới chấm cho các ô không có viền (không in ra)"), checkable=True, edit=False)
        add("tbl.properties", tr("Thuộc tính"), t(lambda: self.table_properties()), "⚙",
            tr("Thuộc tính bảng: kích thước, hàng, cột, ô, viền & nền, văn bản thay thế"))
        add("tbl.split_table", tr("Tách bảng"), t(self.split_table_here), "⫶",
            tr("Tách bảng thành hai bảng, bắt đầu từ hàng có con trỏ"))
        for key, label in (("content", tr("Tự khớp theo nội dung")), ("window", tr("Tự khớp theo cửa sổ")),
                           ("fixed", tr("Độ rộng cột cố định"))):
            add(f"tbl.autofit_{key}", label, t(lambda k=key: self.table_autofit(k)), "↔")
        for v in ("top", "middle", "bottom"):
            for h in ("left", "center", "right"):
                add(f"tbl.align_{v}_{h}", self._align_label(v, h), t(lambda v=v, h=h: self.table_align(h, v)),
                    "≡")
        add("tbl.cell_margins", tr("Lề ô"), t(self.table_cell_margins), "⬚",
            tr("Lề mặc định trong các ô và khoảng cách giữa các ô"))
        add("tbl.sort", tr("Sắp xếp"), t(self.table_sort), "⇅", tr("Sắp xếp các hàng theo một cột"))
        add("tbl.repeat_header", tr("Lặp lại hàng tiêu đề"), self.table_repeat_header, "⤒",
            tr("Lặp lại các hàng đầu (đến hàng có con trỏ) ở đầu mỗi trang"), checkable=True)
        add("tbl.formula", tr("Công thức"), t(self.table_formula), "ƒx",
            tr("Tính tổng, trung bình, nhỏ nhất, lớn nhất... của các ô phía trên hoặc bên trái"),
            status=Status.PROTOTYPE, note=tr("Kết quả được ghi thành chữ trong ô, không tự cập nhật như trường "
                                             "công thức của Word; bấm lại Công thức để tính lại."))

    @staticmethod
    def _align_label(v: str, h: str) -> str:
        vv = {"top": tr("Trên"), "middle": tr("Giữa"), "bottom": tr("Dưới")}[v]
        hh = {"left": tr("trái"), "center": tr("giữa"), "right": tr("phải")}[h]
        return tr("Căn {v} {h}", v=vv, h=hh)

    # ------------------------------------------------------------ helpers
    def _table_ctx(self):
        cur = self.editor.textCursor()
        table = user_table(cur)
        if table is None:
            return None, None
        return table, ta.cell_span(table, cur)

    def _table_edit(self, fn) -> bool:
        """Run *fn(table, span)* as one undo step. False when there is no table or the text is read-only."""
        table, span = self._table_ctx()
        if table is None or self.editor.isReadOnly():
            return False
        cur = QTextCursor(self.editor.textCursor())
        cur.beginEditBlock()
        try:
            fn(table, span)
        finally:
            cur.endEditBlock()
        self.data.qdoc.setModified(True)
        self.editor.overlay.update()
        self.sync_table_tabs()
        return True

    def table_widths(self, table) -> list[float]:
        xs = self.layer.tables.boundaries(table)
        z = self.zoom
        return [(xs[i + 1] - xs[i]) / z for i in range(len(xs) - 1)] if xs else []

    # ------------------------------------------------------------ design
    def table_look_toggled(self, bit: int, on: bool) -> None:
        if not self._table_edit(lambda t, _s: ta.set_look(t, bit, bool(on))):
            self.sync_table_tabs()

    def apply_table_style(self, key: str) -> None:
        if self._table_edit(lambda t, _s: ta.apply_style(t, key)):
            self.statusMessage.emit(tr("Đã áp dụng kiểu bảng: {v}", v=ta.styles()[key]["label"]))

    def clear_table_style(self) -> None:
        self._table_edit(lambda t, _s: ta.clear_style(t))

    def shade_table_cells(self, color: QColor | None) -> None:
        if color is not None:
            self.table_shade = color.name()
            self._refresh_shade_icon()
        self._table_edit(lambda t, s: ta.shade_cells(t, s, color))

    def apply_table_borders(self, which: str) -> None:
        self.table_border_choice = which
        act = self.commands.commands["tbl.borders"].action
        act.setText(ta.border_choice_labels()[which])
        self._table_edit(lambda t, s: ta.apply_borders(t, s, which, self.table_pen))

    def set_table_pen(self, style: str | None = None, width: float | None = None, color: str | None = None) -> None:
        p = self.table_pen
        self.table_pen = ta.Pen(style or p.style, width if width is not None else p.width, color or p.color)
        self._refresh_shade_icon()
        combo = getattr(self, "tbl_style_combo", None)
        if combo is not None:
            combo.blockSignals(True)
            combo.setCurrentIndex(max(0, combo.findData(self.table_pen.style)))
            combo.blockSignals(False)
        combo = getattr(self, "tbl_width_combo", None)
        if combo is not None:
            combo.blockSignals(True)
            combo.setCurrentIndex(max(0, combo.findData(self.table_pen.width)))
            combo.blockSignals(False)

    def _refresh_shade_icon(self) -> None:
        from minioffice.ui.ribbon import glyph_icon

        cmd = self.commands.commands.get("tbl.pen_color")
        if cmd is not None:
            cmd.action.setIcon(glyph_icon("✎", self.table_pen.color))
        cmd = self.commands.commands.get("tbl.shading")
        if cmd is not None:
            cmd.action.setIcon(glyph_icon("▧", self.table_shade))

    def set_border_painter(self, on: bool) -> None:
        self.border_painter = bool(on)
        act = self.commands.commands["tbl.border_painter"].action
        if act.isChecked() != self.border_painter:
            act.setChecked(self.border_painter)
        if self.border_painter:
            if getattr(self, "table_eraser", False):
                self.set_table_eraser(False)
            self.editor.viewport().setCursor(Qt.CursorShape.CrossCursor)
            self.statusMessage.emit(tr("Chổi kẻ viền: bấm gần cạnh ô để kẻ. Esc để thoát."))
        else:
            self.editor.viewport().unsetCursor()

    def paint_border_at(self, pt: QPointF) -> bool:
        """Border painter click: give the cell side nearest to *pt* the current pen."""
        cur = self.editor.cursorForPosition(pt.toPoint())
        table = user_table(cur)
        if table is None or self.editor.isReadOnly():
            return False
        cell = table.cellAt(cur)
        rect = self.layer.tables.cell_rect(table, cell.row(), cell.column())
        if rect is None:
            return False
        d = {"left": abs(pt.x() - rect.left()), "right": abs(pt.x() - rect.right()),
             "top": abs(pt.y() - rect.top()), "bottom": abs(pt.y() - rect.bottom())}
        side = min(d, key=d.get)
        edit = QTextCursor(cur)
        edit.beginEditBlock()
        try:
            ta.ensure_cell_borders(table)
            ta.set_edge(table, table.cellAt(cell.row(), cell.column()), side, self.table_pen)
            ta.mark(table)
        finally:
            edit.endEditBlock()
        self.data.qdoc.setModified(True)
        return True

    # ------------------------------------------------------------ layout
    def set_table_gridlines(self, on: bool) -> None:
        self.table_gridlines = bool(on)
        self.editor.overlay.update()

    def table_properties(self, start: str = "table") -> None:
        table, span = self._table_ctx()
        if table is None:
            return
        widths = self.table_widths(table)
        dlg = ta.TableAdvancedDialog(table, span, widths, self.zoom, self.data.session.page.body_width_px, self,
                                     start=start)
        if not dlg.exec() or self.editor.isReadOnly():
            return
        out = {}
        self._table_edit(lambda t, _s: out.update(dlg.apply()))
        col = out.get("col_width")
        if col and widths:
            widths = self.table_widths(table)
            if widths:
                for c in range(span[2], min(len(widths), span[2] + span[3])):
                    widths[c] = col
                self._table_edit(lambda t, _s: self.layer.tables.set_widths(t, widths))
        self._apply_row_heights_now()

    def split_table_here(self) -> None:
        table, span = self._table_ctx()
        if table is None or self.editor.isReadOnly():
            return
        row = span[0]
        if row == 0:
            QMessageBox.information(self, tr("Tách bảng"), tr("Hãy đặt con trỏ ở hàng thứ hai trở đi: bảng được "
                                                               "tách ngay phía trên hàng đó."))
            return
        result = {}
        self._table_edit(lambda t, _s: result.update(new=ta.split_table(t, row)))
        new = result.get("new")
        if new is None:
            QMessageBox.information(self, tr("Tách bảng"), tr("Không tách được: có ô gộp nằm vắt qua đường tách."))
            return
        self.editor.setTextCursor(new.cellAt(0, 0).firstCursorPosition())
        self.statusMessage.emit(tr("Đã tách bảng"))

    def table_autofit(self, mode: str) -> None:
        table, _span = self._table_ctx()
        if table is None:
            return
        widths = self.table_widths(table)
        self._table_edit(lambda t, _s: ta.autofit(t, mode, widths))

    def table_align(self, h: str, v: str) -> None:
        self._table_edit(lambda t, s: ta.align_cells(t, s, h, v))

    def table_cell_margins(self) -> None:
        table, _span = self._table_ctx()
        if table is None:
            return
        dlg = ta.CellMarginsDialog(table, self)
        if dlg.exec():
            self._table_edit(lambda t, _s: dlg.apply(t))
            self._apply_row_heights_now()

    def table_sort(self) -> None:
        table, span = self._table_ctx()
        if table is None or self.editor.isReadOnly():
            return
        if ta.has_merges(table):
            QMessageBox.information(self, tr("Sắp xếp"), tr("Bảng có ô gộp nên không sắp xếp được. Hãy tách các "
                                                             "ô gộp trước."))
            return
        dlg = ta.SortDialog(table, span[2], self)
        if not dlg.exec():
            return
        self._table_edit(lambda t, _s: ta.sort_rows(t, dlg.column.currentData(), dlg.desc.isChecked(),
                                                   dlg.kind.currentData() == "number", dlg.header.isChecked()))
        self.statusMessage.emit(tr("Đã sắp xếp bảng"))

    def table_repeat_header(self, on: bool) -> None:
        table, span = self._table_ctx()
        if table is None or self.editor.isReadOnly():
            self.sync_table_tabs()
            return

        def run(t, s):
            fmt = t.format()
            fmt.setHeaderRowCount(max(1, s[0] + s[1]) if on else 0)
            t.setFormat(fmt)
            ta.mark(t)
        self._table_edit(run)

    def table_formula(self) -> None:
        table, span = self._table_ctx()
        if table is None or self.editor.isReadOnly():
            return
        r, c = span[0], span[2]
        above = any(ta.parse_number(ta.cell_text(table.cellAt(rr, c))) is not None for rr in range(r))
        dlg = ta.FormulaDialog("=SUM(ABOVE)" if above or c == 0 else "=SUM(LEFT)", self)
        if not dlg.exec():
            return
        value = ta.evaluate_formula(table, r, c, dlg.formula.text())
        if value is None:
            QMessageBox.warning(self, tr("Công thức"), tr("Công thức chưa được hỗ trợ. Hãy dùng dạng =HÀM(ABOVE) "
                                                          "hoặc =HÀM(LEFT) với HÀM là SUM, AVERAGE, MIN, MAX, "
                                                          "COUNT, PRODUCT."))
            return
        text = ta.format_number(value, dlg.decimals.currentData(), dlg.vn.isChecked())

        def run(t, _s):
            cell = t.cellAt(r, c)
            cur = QTextCursor(cell.firstCursorPosition())
            cur.setPosition(cell.lastPosition(), QTextCursor.MoveMode.KeepAnchor)
            cur.insertText(text)
        self._table_edit(run)
        self.statusMessage.emit(tr("Kết quả: {v}", v=text))

    def table_distribute_rows(self) -> None:
        table, span = self._table_ctx()
        if table is None:
            return
        rows = list(range(span[0], span[0] + span[1])) if span[1] > 1 else list(range(table.rows()))
        self._table_edit(lambda t, _s: ta.distribute_rows(t, rows, self.zoom))
        self._apply_row_heights_now()

    def set_row_height_cm(self, cm: float) -> None:
        table, span = self._table_ctx()
        if table is None or self.editor.isReadOnly() or getattr(self, "_syncing_table", False):
            return
        rows = range(span[0], span[0] + span[1])
        self._table_edit(lambda t, _s: ta.set_row_height(t, rows, ta.cm_px(cm)))
        self._apply_row_heights_now()

    def set_column_width_cm(self, cm: float) -> None:
        table, span = self._table_ctx()
        if table is None or self.editor.isReadOnly() or getattr(self, "_syncing_table", False):
            return
        widths = self.table_widths(table)
        if not widths:
            return
        for c in range(span[2], min(len(widths), span[2] + span[3])):
            widths[c] = ta.cm_px(cm)
        self._table_edit(lambda t, _s: self.layer.tables.set_widths(t, widths))

    # ------------------------------------------------------------ row heights on screen
    def _schedule_row_heights(self) -> None:
        if getattr(self, "_row_h_busy", False):
            return
        timer = getattr(self, "_row_h_timer", None)
        if timer is None:
            self._row_h_timer = timer = QTimer(self)
            timer.setSingleShot(True)
            timer.setInterval(0)
            timer.timeout.connect(self._apply_row_heights_now)
        timer.start()

    def _apply_row_heights_now(self) -> None:
        """Keep the minimum row heights on screen after the text changed (joined to the last undo step)."""
        if getattr(self, "_row_h_busy", False):
            return
        doc = self.data.qdoc
        tables = self._tables_with_row_heights()
        if not tables:
            return
        self._row_h_busy = True
        was = doc.isModified()
        cur = QTextCursor(doc)
        try:
            cur.joinPreviousEditBlock()
            for table in tables:
                ta.apply_row_heights(table, self.zoom)
        finally:
            cur.endEditBlock()
            doc.setModified(was)
            self._row_h_busy = False

    def _apply_row_heights_on_load(self) -> None:
        """Minimum row heights read from the file: shown right away, not an undo step."""
        doc = self.data.qdoc
        if not self._tables_with_row_heights():
            return
        fresh = doc.availableUndoSteps() == 0
        self._apply_row_heights_now()
        if fresh:
            doc.clearUndoRedoStacks()

    def _tables_with_row_heights(self) -> list:
        from PySide6.QtGui import QTextTable

        out = []
        for frame in self.data.qdoc.rootFrame().childFrames():
            stack = [frame]
            while stack:
                f = stack.pop()
                if isinstance(f, QTextTable):
                    if any(c.format().property(ta.PROP_ROW_H) or c.format().property(ta.PROP_ROW_EXTRA)
                           for c in ta.origins(f)):
                        out.append(f)
                stack.extend(f.childFrames())
        return out

    # ------------------------------------------------------------ contextual tabs
    def sync_table_tabs(self) -> None:
        """Show the table tabs while the caret is in a table and bring their buttons up to date."""
        table, span = self._table_ctx()
        idx = getattr(self, "table_tab_indexes", None)
        if idx:
            r = self.ribbon
            show = table is not None
            for i in idx:
                if r.tabs.isTabVisible(i) != show:
                    if not show and r.tabs.currentIndex() == i:
                        r.tabs.setCurrentIndex(self.ribbon_index.get("home", 1))
                    r.tabs.setTabVisible(i, show)
        if table is None:
            return
        self._syncing_table = True
        try:
            look = ta.table_look(table)
            for key, bit in ta.LOOK_OPTIONS:
                a = self.commands.commands[f"tbl.look_{key}"].action
                a.blockSignals(True)
                a.setChecked(bool(look & bit))
                a.blockSignals(False)
            a = self.commands.commands["tbl.repeat_header"].action
            a.blockSignals(True)
            a.setChecked(table.format().headerRowCount() > 0)
            a.blockSignals(False)
            spin = getattr(self, "tbl_height_spin", None)
            if spin is not None and not spin.hasFocus():
                h = ta.row_height(table, span[0]) or ta.natural_row_height(table, span[0], self.zoom)
                spin.blockSignals(True)
                spin.setValue(h * 2.54 / 96)
                spin.blockSignals(False)
            spin = getattr(self, "tbl_width_spin", None)
            if spin is not None and not spin.hasFocus():
                widths = self.table_widths(table)
                if widths and span[2] < len(widths):
                    spin.blockSignals(True)
                    spin.setValue(widths[span[2]] * 2.54 / 96)
                    spin.blockSignals(False)
        finally:
            self._syncing_table = False


def cell_rect_in(tools, table, row: int, col: int) -> QRectF | None:
    """Viewport rectangle of the cell (row, col) of *table* (merged cells: the whole cell)."""
    xs = tools.boundaries(table)
    if not xs:
        return None
    tab = tools.tab
    lay = tab.data.qdoc.documentLayout()
    vs = tab.editor.verticalScrollBar().value()
    tops = []
    for r in range(table.rows()):
        best = None
        for c in range(table.columns()):
            cell = table.cellAt(r, c)
            if cell.row() != r:
                continue
            fmt = cell.format().toTableCellFormat()
            from PySide6.QtGui import QTextFormat

            pad = fmt.topPadding() if fmt.hasProperty(QTextFormat.Property.TableCellTopPadding) \
                else table.format().cellPadding()
            y = lay.blockBoundingRect(cell.firstCursorPosition().block()).top() - (pad + table.format().border()) * \
                tab.zoom - vs
            best = y if best is None else min(best, y)
        tops.append(best)
    frame = lay.frameBoundingRect(table)
    bottom = frame.bottom() - vs
    cell = table.cellAt(row, col)
    r0, r1 = cell.row(), cell.row() + cell.rowSpan()
    c0, c1 = cell.column(), cell.column() + cell.columnSpan()
    top = tops[r0] if tops[r0] is not None else frame.top() - vs
    nxt = next((tops[r] for r in range(r1, len(tops)) if tops[r] is not None), bottom)
    return QRectF(QPointF(xs[c0], top), QPointF(xs[min(c1, len(xs) - 1)], nxt))
