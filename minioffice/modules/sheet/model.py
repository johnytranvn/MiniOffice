"""Qt table model over an openpyxl worksheet (virtual: only visible cells are rendered)."""
from __future__ import annotations

import datetime as _dt
from copy import copy
from typing import Any

from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.worksheet.worksheet import Worksheet
from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt
from PySide6.QtGui import QBrush, QColor, QUndoCommand, QUndoStack

from minioffice.modules.sheet import formula as fx
from minioffice.modules.sheet import numfmt, styles
from minioffice.modules.sheet.condfmt import ConditionalFormats
from minioffice.modules.sheet.history import guarded
from minioffice.modules.sheet.objects import column_of
from minioffice.modules.sheet.workbook_io import SheetDocument, cell_formula, parse_input

from minioffice.i18n import tr

MAX_ROWS = 1_048_576
MAX_COLS = 16_384

def format_value(v: Any, number_format: str = "General") -> str:
    """The text shown in a cell for value *v*."""
    if v is None:
        return ""
    if isinstance(v, fx.XlError):
        return str(v)
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    nf = number_format or "General"
    if isinstance(v, (_dt.datetime, _dt.date, _dt.time)):
        if nf not in ("General", "@"):
            try:
                return numfmt.format_date(v, nf) if numfmt.is_date_format(nf) else numfmt.format_number(fx.to_serial(v), nf)
            except (ValueError, OverflowError):
                pass
        if isinstance(v, _dt.datetime):
            return v.strftime("%d/%m/%Y %H:%M") if (v.hour or v.minute) else v.strftime("%d/%m/%Y")
        if isinstance(v, _dt.date):
            return v.strftime("%d/%m/%Y")
        return v.strftime("%H:%M:%S")
    if isinstance(v, (int, float)):
        return numfmt.format_number(v, nf)
    return numfmt.format_text(str(v), nf)


def edit_text(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, (_dt.datetime,)):
        return v.strftime("%Y-%m-%d %H:%M:%S") if (v.hour or v.minute or v.second) else v.strftime("%Y-%m-%d")
    if isinstance(v, _dt.date):
        return v.isoformat()
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return str(int(v))
    if hasattr(v, "text") and not isinstance(v, str):  # ArrayFormula
        return str(v.text)
    if isinstance(v, str) and not v.startswith("=") and parse_input(v) != v:
        return "'" + v  # keep text that looks like a number as text
    return fx.plain(v) if isinstance(v, str) and v.startswith("=") else str(v)


class CellChange:
    __slots__ = ("row", "col", "old_value", "new_value", "old_style", "new_style")

    def __init__(self, row: int, col: int, old_value: Any, new_value: Any, old_style: Any, new_style: Any) -> None:
        self.row, self.col = row, col
        self.old_value, self.new_value = old_value, new_value
        self.old_style, self.new_style = old_style, new_style


class CellsCommand(QUndoCommand):
    def __init__(self, model: "SheetModel", changes: list[CellChange], text: str,
                 dims: list[tuple[Any, Any, Any]] | None = None) -> None:
        super().__init__(text)
        self.dims = dims or []  # (row/column dimension, old style, new style)
        self.model = model
        self.changes = changes
        self.widths: dict[str, tuple[float | None, float]] = {}   # columns widened to show numbers: old, new width
        self._first = True

    def _apply(self, use_new: bool) -> None:
        ws = self.model.ws
        for ch in self.changes:
            cell = ws.cell(row=ch.row, column=ch.col)
            if not isinstance(cell, MergedCell) and ch.old_value is not ch.new_value:
                cell.value = ch.new_value if use_new else ch.old_value
                self.model.doc.cached.pop((ws.title, ch.row, ch.col), None)
            style = ch.new_style if use_new else ch.old_style
            if style is not None:
                cell._style = copy(style)
        for dim, old, new in self.dims:
            dim._style = copy(new if use_new else old)
        self.model.set_widths({k: w[use_new] for k, w in self.widths.items()})
        self.model.after_edit(self.changes, bool(self.dims or self.widths))

    @guarded
    def redo(self) -> None:
        if self._first:
            self._first = False  # already applied when created
            return
        self._apply(True)

    @guarded
    def undo(self) -> None:
        self._apply(False)


class SheetModel(QAbstractTableModel):
    def __init__(self, doc: SheetDocument, ws: Worksheet, undo: QUndoStack | None, read_only: bool = False) -> None:
        super().__init__()
        self.doc = doc
        self.ws = ws
        self.undo_stack = undo
        self.read_only = read_only
        self.zoom = 1.0
        self.show_formulas = False
        self.cache = styles.StyleCache(doc.wb)
        self.rules = ConditionalFormats(doc, ws)
        self._tables: list[tuple[tuple[int, int, int, int], Any]] = []
        self.denied_cb = None    # called with a message when an edit is refused
        self.edited_cb = None    # called with [(row, col, old, new)] after a value edit (change tracking)
        self.load_tables()
        self._rows = min(MAX_ROWS, max(ws.max_row + 30, 100))
        self._cols = min(MAX_COLS, max(ws.max_column + 5, 26))
        self.modified_cb = None
        self.layout_cb = None    # called with (model, changes, everything) after every edit, undo and redo
        self.auto_cols: set[str] = set()      # columns widened by typing; they may grow again, unlike sizes set by hand
        self.auto_rows: dict[int, int] = {}   # heights (px) of rows that grow with their text; not stored in the file
        self.refit_rows()

    def refit_rows(self) -> None:
        from minioffice.modules.sheet.workspace.fit import auto_rows

        self.auto_rows = auto_rows(self)

    # ----------------------------------------------------------- shape
    def rowCount(self, parent: QModelIndex = QModelIndex()) -> int:  # noqa: B008
        return 0 if parent.isValid() else self._rows

    def columnCount(self, parent: QModelIndex = QModelIndex()) -> int:  # noqa: B008
        return 0 if parent.isValid() else self._cols

    def canFetchMore(self, parent: QModelIndex) -> bool:
        return not parent.isValid() and self._rows < MAX_ROWS

    def fetchMore(self, parent: QModelIndex) -> None:
        add = min(500, MAX_ROWS - self._rows)
        if add <= 0:
            return
        self.beginInsertRows(QModelIndex(), self._rows, self._rows + add - 1)
        self._rows += add
        self.endInsertRows()

    def ensure_size(self, rows: int, cols: int) -> None:
        if rows > self._rows:
            self.beginInsertRows(QModelIndex(), self._rows, rows - 1)
            self._rows = min(MAX_ROWS, rows)
            self.endInsertRows()
        if cols > self._cols:
            self.beginInsertColumns(QModelIndex(), self._cols, cols - 1)
            self._cols = min(MAX_COLS, cols)
            self.endInsertColumns()

    def add_columns(self, n: int = 10) -> None:
        self.ensure_size(self._rows, self._cols + n)

    def reset_shape(self) -> None:
        self.beginResetModel()
        self.load_tables()
        self._rows = min(MAX_ROWS, max(self.ws.max_row + 30, 100, self._rows))
        self._cols = min(MAX_COLS, max(self.ws.max_column + 5, 26, self._cols))
        self.endResetModel()

    # ------------------------------------------------------------ data
    def load_tables(self) -> None:
        self._tables = []
        for t in self.ws.tables.values():
            c1, r1, c2, r2 = range_boundaries(t.ref)
            self._tables.append(((r1, c1, r2, c2), t))

    def table_at(self, r: int, c: int) -> Any | None:
        return next((t for (r1, c1, r2, c2), t in self._tables if r1 <= r <= r2 and c1 <= c <= c2), None)

    def base_style(self, r: int, c: int) -> styles.CellStyle:
        """The cell's own style; an empty cell takes its row's or column's style."""
        cell = self.ws._cells.get((r, c))
        if cell is not None:
            return self.cache.of(cell)
        row = self.ws.row_dimensions.get(r) if r in self.ws.row_dimensions else None
        if row is not None and row.has_style:
            return self.cache.of(row)
        letter = get_column_letter(c)
        col = self.ws.column_dimensions.get(letter) if letter in self.ws.column_dimensions else None
        return self.cache.of(col) if col is not None and col.has_style else styles.PLAIN

    def look(self, r: int, c: int) -> styles.CellStyle:
        """What to draw: own style + table style + conditional formats."""
        st = self.base_style(r, c)
        for (r1, c1, r2, c2), t in self._tables:
            if r1 <= r <= r2 and c1 <= c <= c2:
                st = styles.table_cell(st, t, r, c, (r1, c1, r2, c2), styles.theme_of(self.doc.wb))
        if self.rules:
            st = self.rules.apply(r, c, self.doc.value(self.ws, r, c), st)
        return st

    def headerData(self, section: int, orientation: Qt.Orientation, role: int = Qt.ItemDataRole.DisplayRole) -> Any:
        if role != Qt.ItemDataRole.DisplayRole:
            return None
        return get_column_letter(section + 1) if orientation == Qt.Orientation.Horizontal else str(section + 1)

    def editable(self, r: int, c: int) -> bool:
        if self.read_only:
            return False
        return not (self.ws.protection.sheet and self.base_style(r, c).locked)

    def flags(self, index: QModelIndex) -> Qt.ItemFlag:
        f = Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
        if index.isValid() and self.editable(index.row() + 1, index.column() + 1):
            f |= Qt.ItemFlag.ItemIsEditable
        return f

    def display(self, r: int, c: int) -> str:
        cell = self.ws._cells.get((r, c))
        if cell is None:
            return ""
        if self.show_formulas and cell_formula(cell.value) and not self.formula_hidden(r, c):
            return fx.plain(cell.value)
        return format_value(self.doc.value(self.ws, r, c), cell.number_format)

    def formula_hidden(self, r: int, c: int) -> bool:
        return bool(self.ws.protection.sheet) and self.base_style(r, c).hidden

    def source_text(self, r: int, c: int) -> str:
        """Text for the formula bar / cell editor (the formula, not its result)."""
        cell = self.ws._cells.get((r, c))
        if cell is None or self.formula_hidden(r, c):
            return ""
        v = cell.value
        if isinstance(v, float) and "%" in (cell.number_format or ""):
            return f"{v * 100:.10g}%"
        return edit_text(v)

    def data(self, index: QModelIndex, role: int = Qt.ItemDataRole.DisplayRole) -> Any:
        if not index.isValid():
            return None
        r, c = index.row() + 1, index.column() + 1
        if role == Qt.ItemDataRole.DisplayRole:
            return self.display(r, c) if (r, c) in self.ws._cells else None
        if role == Qt.ItemDataRole.EditRole:
            return self.source_text(r, c)
        if role == Qt.ItemDataRole.ToolTipRole:
            cell = self.ws._cells.get((r, c))
            if cell is None:
                return None
            if (self.ws.title, r, c) in self.doc.unsupported_cells:
                return tr('Công thức dùng hàm chưa hỗ trợ: hiển thị giá trị đã lưu trong file. Công thức gốc được giữ nguyên.')
            if cell.comment is not None:
                return f"{cell.comment.author}:\n{cell.comment.text}" if cell.comment.author else cell.comment.text
            if cell.hyperlink is not None:
                target = cell.hyperlink.target or cell.hyperlink.location or ""
                return tr("{v}\nCtrl + bấm chuột để mở liên kết", v=target)
            return None
        if role in (Qt.ItemDataRole.FontRole, Qt.ItemDataRole.ForegroundRole, Qt.ItemDataRole.BackgroundRole,
                    Qt.ItemDataRole.TextAlignmentRole):
            st = self.look(r, c)
            if role == Qt.ItemDataRole.FontRole:
                return st.qfont(self.zoom)
            if role == Qt.ItemDataRole.ForegroundRole:
                return QBrush(st.color or QColor("#000000"))
            if role == Qt.ItemDataRole.BackgroundRole:
                return QBrush(st.fill) if st.fill is not None else None
            return self.alignment(r, c, st)
        return None

    def alignment(self, r: int, c: int, st: styles.CellStyle) -> Qt.AlignmentFlag:
        if st.h in ("general", "fill") or self.show_formulas:
            v = self.doc.value(self.ws, r, c) if not self.show_formulas else ""
            if isinstance(v, (bool, fx.XlError)):
                flag = Qt.AlignmentFlag.AlignHCenter
            elif isinstance(v, (int, float, _dt.date, _dt.time)):
                flag = Qt.AlignmentFlag.AlignRight
            else:
                flag = Qt.AlignmentFlag.AlignLeft
        else:
            flag = {"center": Qt.AlignmentFlag.AlignHCenter, "centerContinuous": Qt.AlignmentFlag.AlignHCenter,
                    "right": Qt.AlignmentFlag.AlignRight, "justify": Qt.AlignmentFlag.AlignJustify,
                    "distributed": Qt.AlignmentFlag.AlignJustify}.get(st.h, Qt.AlignmentFlag.AlignLeft)
        return flag | {"top": Qt.AlignmentFlag.AlignTop, "center": Qt.AlignmentFlag.AlignVCenter}.get(
            st.v, Qt.AlignmentFlag.AlignBottom)

    def setData(self, index: QModelIndex, value: Any, role: int = Qt.ItemDataRole.EditRole) -> bool:
        if role != Qt.ItemDataRole.EditRole or not index.isValid() or self.read_only:
            return False
        r, c = index.row() + 1, index.column() + 1
        text = value if isinstance(value, str) else str(value)
        if text == self.source_text(r, c):
            return False  # the editor was opened and closed without a change
        new = self.parse(text, self.base_style(r, c).numfmt)
        bad = self.validate(r, c, new)
        if bad:
            if self.denied_cb:
                self.denied_cb(bad)
            return False
        ok = self.set_values([(r, c, new)], tr('Sửa ô'))
        if ok:
            self._auto_format(r, c, new, text)
        return ok

    @staticmethod
    def parse(text: str, number_format: str = "General") -> Any:
        if number_format == "@" and not text.startswith("="):
            return text or None
        return parse_input(text)

    def _auto_format(self, r: int, c: int, new: Any, text: str) -> None:
        """Typing 12% or a date into an unformatted cell also sets a matching number format."""
        cell = self.ws._cells.get((r, c))
        if cell is None or self.base_style(r, c).numfmt != "General":
            return
        if isinstance(new, float) and text.strip().endswith("%"):
            cell.number_format = "0.00%" if "." in text or "," in text else "0%"
        elif isinstance(new, _dt.datetime):
            cell.number_format = "dd/mm/yyyy hh:mm" if new.hour or new.minute else "dd/mm/yyyy"

    def validate(self, r: int, c: int, value: Any) -> str:
        """Error message if the sheet's data validation rejects *value*, else ''."""
        from minioffice.modules.sheet import validation

        return validation.check(self.doc, self.ws, r, c, value)

    # ----------------------------------------------------------- editing
    def _refuse(self, cells) -> bool:
        """True (with a message) if any of *cells* is locked by sheet protection."""
        if self.read_only or (self.ws.protection.sheet and any(not self.editable(r, c) for r, c in cells)):
            if self.denied_cb:
                self.denied_cb(tr("Bảng tính đang ở chế độ chỉ xem.") if self.read_only else
                               tr("Ô đang được bảo vệ. Vào thẻ Bảo vệ → Bỏ bảo vệ trang tính để sửa."))
            return True
        return False

    def set_values(self, items: list[tuple[int, int, Any]], text: str, styles_for: dict | None = None) -> bool:
        """Write values (one undo step). *styles_for* optionally maps (row, col) to a new style record."""
        styles_for = styles_for or {}
        if self._refuse((r, c) for r, c, _v in items):
            return False
        changes = []
        for r, c, new in items:
            cell = self.ws._cells.get((r, c))
            if isinstance(cell, MergedCell):
                continue
            old = cell.value if cell is not None else None
            new = fx.stored(new) if cell_formula(new) else new
            style = styles_for.get((r, c))
            if old == new and type(old) is type(new) and style is None:
                continue
            fresh = cell is None
            target = self.ws.cell(row=r, column=c)
            before = styles.record(target)
            if fresh:
                self._inherit(target, r, c)
            target.value = new
            if style is not None:
                target._style = copy(style)
            after = styles.record(target)
            changed = before != after
            changes.append(CellChange(r, c, old, new, before if changed else None, after if changed else None))
            self.doc.cached.pop((self.ws.title, r, c), None)
        if not changes:
            return False
        cmd = CellsCommand(self, changes, text)
        self.undo_stack.push(cmd)
        self.ensure_size(max(ch.row for ch in changes) + 20, max(ch.col for ch in changes) + 3)
        self.after_edit(changes)
        self._widen(cmd)
        if self.edited_cb:
            self.edited_cb([(ch.row, ch.col, ch.old_value, ch.new_value) for ch in changes if ch.old_value != ch.new_value])
        return True

    def _inherit(self, cell: Any, r: int, c: int) -> None:
        """A new cell starts with the style of its row or column."""
        row = self.ws.row_dimensions[r] if r in self.ws.row_dimensions else None
        letter = get_column_letter(c)
        col = self.ws.column_dimensions[letter] if letter in self.ws.column_dimensions else None
        for dim in (row, col):
            if dim is not None and dim.has_style:
                cell._style = styles.record(dim)
                return

    def apply_style(self, cells: list[tuple[int, int]], fn, text: str, columns: tuple[int, ...] = ()) -> None:
        """Apply *fn(cell)* to cells (and to whole *columns*), recording old/new styles for undo."""
        if self.read_only or (self.ws.protection.sheet and not self.ws.protection.formatCells is False
                              and self._refuse(cells)):
            return
        changes, dims = [], []
        for r, c in cells:
            fresh = (r, c) not in self.ws._cells
            cell = self.ws.cell(row=r, column=c)
            old_style = styles.record(cell)
            if fresh:
                self._inherit(cell, r, c)
            fn(cell)
            changes.append(CellChange(r, c, None, None, old_style, styles.record(cell)))
        for c in columns:
            dim = column_of(self.ws, get_column_letter(c))
            old = styles.record(dim)
            fn(dim)
            dims.append((dim, old, styles.record(dim)))
        if not changes and not dims:
            return
        cmd = CellsCommand(self, changes, text, dims)
        self.undo_stack.push(cmd)
        self.after_edit(changes, bool(dims))
        self._widen(cmd)

    def set_widths(self, widths: dict[str, float | None]) -> None:
        for letter, w in widths.items():
            if w is None:
                self.ws.column_dimensions.pop(letter, None)
                self.auto_cols.discard(letter)
            else:
                column_of(self.ws, letter).width = w
                self.auto_cols.add(letter)

    def _widen(self, cmd: CellsCommand) -> None:
        """Make columns of default width wide enough for the numbers just entered or formatted, as part of *cmd*."""
        from minioffice.modules.sheet.workspace.fit import number_widths

        need = number_widths(self, [(ch.row, ch.col) for ch in cmd.changes])
        for letter, w in need.items():
            dims = self.ws.column_dimensions
            cmd.widths[letter] = (dims[letter].width if letter in dims else None, w)
        if need:
            self.set_widths(need)
            if self.layout_cb:
                self.layout_cb(self, cmd.changes, True)

    def after_edit(self, changes: list[CellChange], everything: bool = False) -> None:
        """Recompute what depends on *changes* and repaint only those cells when they are known."""
        valued = [ch for ch in changes if ch.old_value is not ch.new_value]
        if valued:
            formulas = any(cell_formula(v) for ch in valued for v in (ch.old_value, ch.new_value))
            keys = self.doc.cells_changed({(self.ws.title, ch.row, ch.col) for ch in valued}, formulas)
        else:
            keys = set()
        if everything or keys is None or len(keys) + len(changes) > 2000 or self.rules:
            self.refresh_all()
        else:
            cells = {(r, c) for t, r, c in keys if t == self.ws.title} | {(ch.row, ch.col) for ch in changes}
            for r, c in cells:
                idx = self.index(r - 1, c - 1)
                self.dataChanged.emit(idx, idx)
        if self.layout_cb:
            self.layout_cb(self, changes, everything)
        if self.modified_cb:
            self.modified_cb()

    def refresh_all(self) -> None:
        self.load_tables()
        self.dataChanged.emit(self.index(0, 0), self.index(self._rows - 1, self._cols - 1))


# Style helpers ------------------------------------------------------------
def with_font(cell, **kw) -> None:
    f = copy(cell.font) if cell.font is not None else Font()
    for k, v in kw.items():
        setattr(f, k, v)
    cell.font = f


def with_fill(cell, rgb: str | None) -> None:
    if rgb is None:
        cell.fill = PatternFill(fill_type=None)
    else:
        cell.fill = PatternFill(fill_type="solid", fgColor="FF" + rgb, bgColor="FF" + rgb)


def with_alignment(cell, **kw) -> None:
    a = copy(cell.alignment) if cell.alignment is not None else Alignment()
    for k, v in kw.items():
        setattr(a, k, v)
    cell.alignment = a
