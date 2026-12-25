"""MiniSpreadsheet document model on top of openpyxl, plus load/save for XLSX/XLSM/XLS/CSV.

The openpyxl workbook *is* the model: edits are applied to it directly, so
everything openpyxl understands (formulas, styles, data validation,
conditional formatting, defined names, charts, images, VBA with keep_vba) is
written back on save. Formulas are always saved as formulas.
"""
from __future__ import annotations

import csv
import datetime as _dt
import io
import re
import warnings
from collections.abc import Callable
from copy import copy
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.worksheet import Worksheet

from minioffice.core.logger import get_logger
from minioffice.modules.sheet import formula as fx
from minioffice.office_compatibility.format_detector import DocFormat
from minioffice.modules.writer.writer_io import decode_text

from minioffice.i18n import tr

log = get_logger("sheet.io")
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

INVALID_SHEET_CHARS = re.compile(r"[\[\]\:\*\?\/\\]")
_NUM_RE = re.compile(r"^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$")
_DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%d/%m/%Y %H:%M")


def parse_input(text: str) -> Any:
    """Convert text typed by the user (or read from CSV) into a cell value."""
    if text is None:
        return None
    s = str(text)
    if s == "":
        return None
    if s.startswith("="):
        return s if len(s) > 1 else s
    if s.startswith("'"):
        return s[1:]
    t = s.strip()
    up = t.upper()
    if up in ("TRUE", "FALSE"):
        return up == "TRUE"
    if _NUM_RE.match(t):
        # keep identifiers such as phone numbers / codes with leading zeros as text
        if len(t) > 1 and t[0] == "0" and t[1].isdigit():
            return s
        return int(t) if re.fullmatch(r"[+-]?\d+", t) and len(t.lstrip("+-")) <= 15 else float(t)
    if re.fullmatch(r"[+-]?\d+,\d+", t):
        return float(t.replace(",", "."))
    if re.fullmatch(r"[+-]?\d+(\.\d+)?%", t):
        return float(t[:-1]) / 100
    for fmt in _DATE_FORMATS:
        try:
            return _dt.datetime.strptime(t, fmt)
        except ValueError:
            continue
    return s


def cell_formula(value: Any) -> str | None:
    if isinstance(value, str) and value.startswith("=") and len(value) > 1:
        return value
    return None


def split_column_groups(ws: Worksheet) -> None:
    """openpyxl keeps ``<col min=2 max=5>`` as one entry named "B": give every column its own entry."""
    for letter, dim in list(ws.column_dimensions.items()):
        lo, hi = dim.min, dim.max
        if not lo or not hi or hi <= lo or hi - lo > 256:
            continue
        for c in range(lo, hi + 1):
            new = copy(dim)
            new.index = get_column_letter(c)
            new.min = new.max = c
            ws.column_dimensions[new.index] = new


class SheetDocument:
    def __init__(self, wb: openpyxl.Workbook, fmt: DocFormat, source: Path | None = None) -> None:
        self.wb = wb
        self.fmt = fmt
        self.source = source
        self.cached: dict[tuple[str, int, int], Any] = {}
        self.csv_delimiter = ","
        self.csv_encoding = "utf-8-sig"
        self.values_only_source = False  # e.g. XLS read without LibreOffice
        self._memo: dict[tuple[str, int, int], Any] = {}
        self._busy: set[tuple[str, int, int]] = set()
        self.unsupported_cells: set[tuple[str, int, int]] = set()
        self.epoch = 0           # grows whenever computed values may have changed
        self.manual_calc = False
        self._precedents: dict[tuple[str, int, int], list[tuple] | None] | None = None
        self.engine = fx.Evaluator(self._get_value, self._dims, lambda s: s in self.wb.sheetnames, {})
        self.engine.is_formula = lambda s, r, c: cell_formula(self.raw(self.wb[s], r, c)) is not None
        self.engine.subtotal_cells = self._subtotal_cells
        self.refresh_names()
        self.has_formulas = any(cell_formula(c.value) for ws in wb.worksheets for c in ws._cells.values())
        for ws in wb.worksheets:
            split_column_groups(ws)

    # -------------------------------------------------------- subtotals
    def _subtotal_cells(self, area: tuple[str, int, int, int, int], every_hidden: bool) -> list[tuple[int, int]]:
        """Cells of *area* that SUBTOTAL counts: not other SUBTOTALs, not rows hidden by a filter (or hidden at all)."""
        ws, (r1, c1, r2, c2) = self.wb[area[0]], area[1:]
        boxes = [range_boundaries(f.ref) for f in (ws.auto_filter, *(t.autoFilter for t in ws.tables.values() if t.autoFilter is not None))
                 if f.ref and f.filterColumn]
        out = []
        if (r2 - r1 + 1) * (c2 - c1 + 1) > len(ws._cells):
            keys = [k for k in ws._cells if r1 <= k[0] <= r2 and c1 <= k[1] <= c2]
        else:
            keys = [(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
        for r, c in keys:
            cell = ws._cells.get((r, c))
            if cell is None or (isinstance(cell.value, str) and cell.value[:10].upper() == "=SUBTOTAL("):
                continue
            if r in ws.row_dimensions and ws.row_dimensions[r].hidden and (every_hidden or any(b[1] < r <= b[3] for b in boxes)):
                continue
            out.append((r, c))
        return out

    def rows_hidden_changed(self) -> bool:
        """Rows were hidden or shown: SUBTOTAL results depend on that. True when there are such formulas."""
        keys = {(ws.title, c.row, c.column) for ws, c in self.all_formula_cells() if "SUBTOTAL(" in c.value.upper()} if self.has_formulas else set()
        if keys:
            self.cells_changed(keys, False)
        return bool(keys)

    # ------------------------------------------------------------ names
    def names(self) -> dict[str, str]:
        """Workbook-level defined names -> reference text."""
        out: dict[str, str] = {}
        try:
            for name, dn in self.wb.defined_names.items():
                if dn.attr_text and dn.localSheetId is None and not name.startswith("_xlnm"):
                    out[name] = dn.attr_text
        except Exception:  # noqa: BLE001
            pass
        return out

    def refresh_names(self) -> None:
        self.engine.set_names(self.names())
        self._precedents = None

    # ----------------------------------------------------------- values
    @staticmethod
    def raw(ws: Worksheet, row: int, col: int) -> Any:
        cell = ws._cells.get((row, col))
        return None if cell is None else cell.value

    def _dims(self, sheet: str) -> tuple[int, int]:
        ws = self.wb[sheet]
        return ws.max_row, ws.max_column

    def _get_value(self, sheet: str, row: int, col: int) -> Any:
        key = (sheet, row, col)
        if key in self._memo:
            return self._memo[key]
        ws = self.wb[sheet]
        raw = self.raw(ws, row, col)
        if isinstance(raw, str) and raw.startswith("=") and len(raw) > 1:
            if key in self._busy:
                return fx.CIRC
            self._busy.add(key)
            before, self.engine.current = self.engine.current, (row, col)
            try:
                try:
                    val = self.engine.evaluate(raw, sheet)
                    self.unsupported_cells.discard(key)
                except fx.Unsupported:
                    self.unsupported_cells.add(key)
                    val = self.cached.get(key)
                    val = fx.NAME if val is None else val
            finally:
                self._busy.discard(key)
                self.engine.current = before
            self._memo[key] = val
            return val
        if raw is not None and not isinstance(raw, (str, int, float, bool, _dt.datetime, _dt.date, _dt.time)):
            # ArrayFormula / DataTableFormula objects
            self.unsupported_cells.add(key)
            val = self.cached.get(key)
            self._memo[key] = val
            return val
        return raw

    def value(self, ws: Worksheet, row: int, col: int) -> Any:
        try:
            return self._get_value(ws.title, row, col)
        except RecursionError:
            self._warm(ws, row)
            try:
                return self._get_value(ws.title, row, col)
            except RecursionError:
                return fx.XlError("#DEPTH!")

    def _warm(self, ws: Worksheet, upto_row: int) -> None:
        """Evaluate formulas top-down so long dependency chains don't overflow the stack."""
        for (r, c), cell in sorted(ws._cells.items()):
            if r > upto_row:
                break
            if cell_formula(cell.value):
                try:
                    self._get_value(ws.title, r, c)
                except RecursionError:
                    continue

    def invalidate(self, force: bool = False) -> None:
        """Forget computed values (in manual calculation mode only when *force* is set)."""
        self.epoch += 1
        self._precedents = None
        if force or not self.manual_calc:
            self._memo.clear()

    def set_manual(self, manual: bool) -> None:
        if manual:  # freeze what is on screen now: every formula keeps its current value until recalculated
            for ws, cell in self.all_formula_cells():
                self.value(ws, cell.row, cell.column)
        self.manual_calc = manual
        if not manual:
            self.invalidate()

    # ----------------------------------------------------- dependencies
    MAX_TRACKED = 5000

    def precedents(self, sheet: str, formula: str) -> list[tuple] | None:
        """Areas read by *formula* as (sheet, r1, c1, r2, c2); None when they cannot be known."""
        from minioffice.modules.sheet.functions import VOLATILE

        up = formula.upper()
        if any(v + "(" in up for v in VOLATILE) or "OFFSET(" in up or "INDIRECT(" in up:
            return None
        out = []
        for ref, _a, _b in fx.references(formula):
            try:
                target, addr = fx.split_sheet(ref)
                names = self.engine.names
                if addr.upper() in names:
                    target, addr = fx.split_sheet(names[addr.upper()])
                area = fx.parse_area(addr, 1_048_576, 16_384)
            except Exception:  # noqa: BLE001
                return None
            if area is None:
                return None
            out.append((target or sheet, *area))
        return out

    def _precedent_index(self) -> dict[tuple[str, int, int], list[tuple] | None]:
        if self._precedents is None:
            self._precedents = {(ws.title, c.row, c.column): self.precedents(ws.title, c.value)
                                for ws, c in self.all_formula_cells()}
        return self._precedents

    def dependents(self, keys: set[tuple[str, int, int]]) -> set[tuple[str, int, int]] | None:
        """Formula cells whose value depends on *keys*, directly or not. None: too many to track, assume all."""
        if not self.has_formulas:
            return set()
        index = self._precedent_index()
        if len(index) > self.MAX_TRACKED or len(keys) > 2000:
            return None
        found: set[tuple[str, int, int]] = {k for k, areas in index.items() if areas is None}
        todo = set(keys) | found
        while todo:
            boxes: dict[str, tuple[int, int, int, int]] = {}
            for s, r, c in todo:
                b = boxes.get(s, (r, c, r, c))
                boxes[s] = (min(b[0], r), min(b[1], c), max(b[2], r), max(b[3], c))
            nxt = set()
            for k, areas in index.items():
                if k in found or areas is None:
                    continue
                for s, r1, c1, r2, c2 in areas:
                    b = boxes.get(s)
                    if b is None or b[0] > r2 or b[2] < r1 or b[1] > c2 or b[3] < c1:
                        continue
                    if any(ks == s and r1 <= kr <= r2 and c1 <= kc <= c2 for ks, kr, kc in todo):
                        nxt.add(k)
                        break
            found |= nxt
            todo = nxt
        return found

    def cells_changed(self, keys: set[tuple[str, int, int]], formulas_changed: bool) -> set[tuple[str, int, int]] | None:
        """Update computed values after editing *keys*. Returns the cells to repaint (None: everything)."""
        self.epoch += 1
        if formulas_changed:
            self._precedents = None
            self.has_formulas = True
        for k in keys:
            self._memo.pop(k, None)
        if self.manual_calc:
            return set(keys)
        dep = self.dependents(keys)
        if dep is None:
            self._memo.clear()
            return None
        for k in dep:
            self._memo.pop(k, None)
        return set(keys) | dep

    # ------------------------------------------------------------ edits
    def set_value(self, ws: Worksheet, row: int, col: int, value: Any) -> None:
        cell = ws.cell(row=row, column=col)
        if isinstance(cell, MergedCell):
            return
        cell.value = value
        self.cached.pop((ws.title, row, col), None)
        self.invalidate()

    def all_formula_cells(self):
        for ws in self.wb.worksheets:
            for (r, c), cell in list(ws._cells.items()):
                if cell_formula(cell.value):
                    yield ws, cell

    def _shift_structure(self, ws: Worksheet, axis: str, index: int, count: int) -> None:
        # formulas everywhere in the workbook
        for fws, cell in self.all_formula_cells():
            new = fx.adjust_formula(cell.value, fws.title, ws.title, axis, index, count)
            if new != cell.value:
                cell.value = new
        # merged cells
        new_ranges = []
        for mr in list(ws.merged_cells.ranges):
            ws.merged_cells.remove(mr)
            ref = fx._shift_ref(mr.coord, axis, index, count)
            if ref and ":" in ref:
                cr = CellRange(ref)
                if cr.size["rows"] * cr.size["columns"] > 1:
                    new_ranges.append(cr.coord)
        for coord in new_ranges:
            ws.merged_cells.add(CellRange(coord))
        self._shift_ranges(ws, axis, index, count)
        # move cached (Excel-computed) values with their cells
        moved: dict[tuple[str, int, int], Any] = {}
        for (t, r, c), v in self.cached.items():
            if t == ws.title:
                pos = r if axis == "row" else c
                if count > 0:
                    pos = pos + count if pos >= index else pos
                elif pos >= index:
                    pos = None if pos < index - count else pos + count
                if pos is None:
                    continue
                r, c = (pos, c) if axis == "row" else (r, pos)
            moved[(t, r, c)] = v
        self.cached = moved
        self.invalidate()

    def _shift_ranges(self, ws: Worksheet, axis: str, index: int, count: int) -> None:
        """Conditional formats, validations, tables, filter, print area and names follow their cells."""
        from openpyxl.formatting.formatting import ConditionalFormattingList
        from openpyxl.worksheet.cell_range import MultiCellRange

        def move(ref: str) -> str:
            parts = [fx._shift_ref(p, axis, index, count) for p in str(ref).split()]
            return " ".join(p for p in parts if p)

        old = ws.conditional_formatting
        ws.conditional_formatting = ConditionalFormattingList()
        for cf in old:
            ref = move(cf.sqref)
            for rule in cf.rules if ref else ():
                priority = rule.priority
                ws.conditional_formatting.add(ref, rule)
                rule.priority = priority
        for dv in list(ws.data_validations.dataValidation):
            ref = move(dv.sqref)
            if ref:
                dv.sqref = MultiCellRange(ref)
            else:
                ws.data_validations.dataValidation.remove(dv)
        for name, t in list(ws.tables.items()):
            ref = move(t.ref)
            if not ref or ":" not in ref:
                del ws.tables[name]
                continue
            t.ref = ref
            if t.autoFilter is not None:
                t.autoFilter.ref = ref
        if ws.auto_filter.ref:
            ws.auto_filter.ref = move(ws.auto_filter.ref) or None
        for cell in ws._cells.values():
            if getattr(cell, "_hyperlink", None) is not None:
                cell._hyperlink.ref = cell.coordinate
        for _name, dn in list(self.wb.defined_names.items()):
            if dn.attr_text:
                dn.attr_text = fx.adjust_formula("=" + dn.attr_text, "", ws.title, axis, index, count)[1:]
        self.refresh_names()

    @staticmethod
    def _shift_dims(ws: Worksheet, axis: str, index: int, count: int) -> None:
        """Move row heights / column widths after inserting (count>0) or deleting (count<0)."""
        from openpyxl.utils.cell import column_index_from_string

        holder = ws.row_dimensions if axis == "row" else ws.column_dimensions
        moved = []
        for key, d in list(holder.items()):
            pos = key if axis == "row" else column_index_from_string(key)
            if pos < index:
                continue
            del holder[key]
            if count < 0 and pos < index - count:
                continue
            moved.append((pos + count, d))
        for pos, d in moved:
            if axis == "row":
                d.index = pos
                holder[pos] = d
            else:
                d.index = get_column_letter(pos)
                d.min = d.max = pos
                holder[d.index] = d

    @staticmethod
    def _clean_merged(ws: Worksheet) -> None:
        """Turn placeholder cells that no longer lie inside a merged range back into plain cells."""
        inside = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in ws.merged_cells.ranges]
        for key, cell in list(ws._cells.items()):
            if isinstance(cell, MergedCell) and not any(a <= key[0] <= c and b <= key[1] <= d for a, b, c, d in inside):
                del ws._cells[key]
        for a, b, c, d in inside:
            if (c - a + 1) * (d - b + 1) > 100_000:
                continue
            for r in range(a, c + 1):
                for k in range(b, d + 1):
                    if (r, k) != (a, b) and not isinstance(ws._cells.get((r, k)), MergedCell):
                        ws._cells[(r, k)] = MergedCell(ws, r, k)

    def insert_rows(self, ws: Worksheet, index: int, count: int = 1) -> None:
        ws.insert_rows(index, count)
        self._shift_dims(ws, "row", index, count)
        self._shift_structure(ws, "row", index, count)
        self._clean_merged(ws)

    def delete_rows(self, ws: Worksheet, index: int, count: int = 1) -> None:
        ws.delete_rows(index, count)
        self._shift_dims(ws, "row", index, -count)
        self._shift_structure(ws, "row", index, -count)
        self._clean_merged(ws)

    def insert_cols(self, ws: Worksheet, index: int, count: int = 1) -> None:
        ws.insert_cols(index, count)
        self._shift_dims(ws, "col", index, count)
        self._shift_structure(ws, "col", index, count)
        self._clean_merged(ws)

    def delete_cols(self, ws: Worksheet, index: int, count: int = 1) -> None:
        ws.delete_cols(index, count)
        self._shift_dims(ws, "col", index, -count)
        self._shift_structure(ws, "col", index, -count)
        self._clean_merged(ws)

    def merge(self, ws: Worksheet, r1: int, c1: int, r2: int, c2: int) -> None:
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
        self.invalidate()

    def unmerge_at(self, ws: Worksheet, row: int, col: int) -> bool:
        for mr in list(ws.merged_cells.ranges):
            if mr.min_row <= row <= mr.max_row and mr.min_col <= col <= mr.max_col:
                ws.unmerge_cells(mr.coord)
                self.invalidate()
                return True
        return False

    def sort_rows(self, ws: Worksheet, r1: int, r2: int, c1: int, c2: int, key_col: int | list[tuple[int, bool]],
                  descending: bool = False) -> None:
        """Sort rows r1..r2 (columns c1..c2), moving values, formulas, styles, links and comments.

        *key_col* is a column number, or a list of (column, descending) for a multi-level sort."""
        levels = [(key_col, descending)] if isinstance(key_col, int) else key_col
        rows = []
        for r in range(r1, r2 + 1):
            cells = []
            for c in range(c1, c2 + 1):
                cell = ws._cells.get((r, c))
                cells.append((cell.value, cell._style, cell._hyperlink, cell._comment)
                             if cell is not None and not isinstance(cell, MergedCell) else (None, None, None, None))
            rows.append((r, {c: self.value(ws, r, c) for c, _d in levels}, cells))

        def sort_key(v):
            if isinstance(v, bool):
                return (2, int(v))
            if isinstance(v, (int, float)):
                return (0, v)
            if isinstance(v, (_dt.datetime, _dt.date)):
                return (0, fx.to_serial(v))
            return (1, str(v).lower())

        ordered = rows
        for c, desc in reversed(levels):  # stable: the first level is applied last; blanks always go to the end
            filled = [x for x in ordered if x[1][c] not in (None, "")]
            blanks = [x for x in ordered if x[1][c] in (None, "")]
            ordered = sorted(filled, key=lambda x: sort_key(x[1][c]), reverse=desc) + blanks
        old_cached: dict[int, list] = {}
        for k in [k for k in self.cached if k[0] == ws.title and r1 <= k[1] <= r2 and c1 <= k[2] <= c2]:
            old_cached.setdefault(k[1], []).append((k[2], self.cached.pop(k)))
        for r in range(r1, r2 + 1):  # detach links/comments first: an object belongs to one cell
            for c in range(c1, c2 + 1):
                cell = ws._cells.get((r, c))
                if cell is not None and not isinstance(cell, MergedCell):
                    cell._hyperlink = None
                    if cell._comment is not None:
                        cell.comment = None
        for new_r, (old_r, _key, cells) in zip(range(r1, r2 + 1), ordered):
            for c, v in old_cached.get(old_r, ()):
                self.cached[(ws.title, new_r, c)] = v
            for offset, (value, style, link, comment) in enumerate(cells):
                c = c1 + offset
                if style is None and (new_r, c) not in ws._cells:
                    continue
                if cell_formula(value) and old_r != new_r:
                    origin = f"{get_column_letter(c)}{old_r}"
                    dest = f"{get_column_letter(c)}{new_r}"
                    try:
                        value = Translator(value, origin=origin).translate_formula(dest)
                    except Exception:  # noqa: BLE001
                        pass
                cell = ws.cell(row=new_r, column=c)
                cell.value = value
                if style is not None:
                    cell._style = copy(style)
                if link is not None:
                    link.ref = cell.coordinate
                    cell._hyperlink = link
                if comment is not None:
                    cell.comment = comment
        self.invalidate()

    # ----------------------------------------------------------- sheets
    @staticmethod
    def validate_sheet_name(name: str, existing: list[str]) -> str | None:
        if not name.strip():
            return tr('Tên sheet không được để trống')
        if len(name) > 31:
            return tr('Tên sheet tối đa 31 ký tự')
        if INVALID_SHEET_CHARS.search(name) or name.startswith("'") or name.endswith("'"):
            return tr("Tên sheet không được chứa các ký tự [ ] : * ? / \\ hoặc bắt đầu/kết thúc bằng '")
        if name.lower() in (n.lower() for n in existing):
            return tr('Tên sheet đã tồn tại')
        return None

    def rename_sheet(self, ws: Worksheet, new: str) -> None:
        old = ws.title
        ws.title = new
        for _fws, cell in self.all_formula_cells():
            cell.value = fx.rename_sheet_in_formula(cell.value, old, new)
        for dn in self.wb.defined_names.values():
            if dn.attr_text:
                dn.attr_text = fx.rename_sheet_in_formula("=" + dn.attr_text, old, new)[1:]
        self.refresh_names()
        self.cached = {((new if k[0] == old else k[0]), k[1], k[2]): v for k, v in self.cached.items()}
        self.invalidate()

    def add_sheet(self, name: str | None = None) -> Worksheet:
        if name is None:
            i = len(self.wb.sheetnames) + 1
            while f"Sheet{i}" in self.wb.sheetnames:
                i += 1
            name = f"Sheet{i}"
        ws = self.wb.create_sheet(name)
        self.invalidate()
        return ws

    def remove_sheet(self, ws: Worksheet) -> None:
        self.wb.remove(ws)
        self.invalidate()

    # ------------------------------------------------------------- misc
    @property
    def has_vba(self) -> bool:
        return bool(getattr(self.wb, "vba_archive", None))

    def used_range_values(self, ws: Worksheet, max_cells: int = 200_000) -> list[list[Any]]:
        rows = []
        n = 0
        for r in range(1, ws.max_row + 1):
            row = [self.value(ws, r, c) for c in range(1, ws.max_column + 1)]
            n += len(row)
            rows.append(row)
            if n > max_cells:
                break
        return rows


# -------------------------------------------------------------- loading
def _load_cached_values(path: Path, doc: SheetDocument) -> None:
    formula_sheets = {ws.title for ws in doc.wb.worksheets
                      if any(cell_formula(c.value) or not isinstance(c.value, (str, int, float, bool, type(None),
                                                                                  _dt.datetime, _dt.date, _dt.time))
                             for c in ws._cells.values())}
    if not formula_sheets:
        return
    vals = openpyxl.load_workbook(io.BytesIO(path.read_bytes()), data_only=True, read_only=True)
    try:
        for title in formula_sheets:
            ws_f = doc.wb[title]
            if title not in vals.sheetnames:
                continue
            ws_v = vals[title]
            wanted = {k for k, c in ws_f._cells.items()
                      if not isinstance(c.value, (int, float, bool, type(None), _dt.datetime, _dt.date, _dt.time))
                      and (not isinstance(c.value, str) or c.value.startswith("="))}
            if not wanted:
                continue
            max_r = max(r for r, _ in wanted)
            for r_idx, row in enumerate(ws_v.iter_rows(max_row=max_r, values_only=True), start=1):
                for c_idx, v in enumerate(row, start=1):
                    if (r_idx, c_idx) in wanted:
                        doc.cached[(title, r_idx, c_idx)] = v
    finally:
        vals.close()


def _load_csv(path: Path) -> SheetDocument:
    raw = path.read_bytes()
    text, enc = decode_text(raw)
    sample = text[:20000]
    delim = ","
    try:
        delim = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        if sample.count(";") > sample.count(","):
            delim = ";"
        elif sample.count("\t") > sample.count(","):
            delim = "\t"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = path.stem[:31] if not INVALID_SHEET_CHARS.search(path.stem) and path.stem.strip() else "Sheet1"
    for r, row in enumerate(csv.reader(io.StringIO(text), delimiter=delim), start=1):
        for c, v in enumerate(row, start=1):
            if v != "":
                val = parse_input(v)
                if isinstance(val, str) and val.startswith("="):
                    val = v  # never treat CSV content as a formula
                    ws.cell(row=r, column=c).value = val
                    ws.cell(row=r, column=c).data_type = "s"
                else:
                    ws.cell(row=r, column=c).value = val
    doc = SheetDocument(wb, DocFormat.CSV, path)
    doc.csv_delimiter = delim
    doc.csv_encoding = "utf-8-sig" if enc in ("utf-8-sig", "utf-8") else enc
    return doc


def _load_xls_values(path: Path) -> SheetDocument:
    """Values of an XLS file, for computers without LibreOffice. Cells holding an error (#N/A...) come out empty."""
    from python_calamine import CalamineWorkbook

    book = CalamineWorkbook.from_path(str(path))
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    try:
        for name in book.sheet_names:
            sh = book.get_sheet_by_name(name)
            ws = wb.create_sheet(name[:31])
            for r, row in enumerate(sh.to_python(skip_empty_area=False), start=1):
                for c, v in enumerate(row, start=1):
                    if v == "":
                        continue
                    if isinstance(v, float) and v.is_integer():
                        v = int(v)
                    ws.cell(row=r, column=c).value = v
            for (r1, c1), (r2, c2) in sh.merged_cell_ranges or []:
                if (r1, c1) != (r2, c2):
                    ws.merge_cells(start_row=r1 + 1, start_column=c1 + 1, end_row=r2 + 1, end_column=c2 + 1)
    finally:
        book.close()
    if not wb.worksheets:
        wb.create_sheet("Sheet1")
    doc = SheetDocument(wb, DocFormat.XLS, path)
    doc.values_only_source = True
    return doc


def new_workbook() -> SheetDocument:
    wb = openpyxl.Workbook()
    wb.active.title = "Sheet1"
    return SheetDocument(wb, DocFormat.XLSX)


def load(path: Path, fmt: DocFormat, progress: Callable[[int, str], None] | None = None) -> SheetDocument:
    progress = progress or (lambda p, m="": None)
    if fmt == DocFormat.CSV:
        return _load_csv(path)
    if fmt == DocFormat.XLS:
        return _load_xls_values(path)
    progress(10, tr('Đang đọc bảng tính...'))
    # A file object (not a path) so that openpyxl does not reject files whose extension is wrong.
    with path.open("rb") as fh:
        wb = openpyxl.load_workbook(io.BytesIO(fh.read()), keep_vba=(fmt == DocFormat.XLSM), keep_links=True,
                                    rich_text=False)
    doc = SheetDocument(wb, fmt, path)
    progress(70, tr('Đang đọc giá trị đã tính...'))
    try:
        _load_cached_values(path, doc)
    except Exception as exc:  # noqa: BLE001 - cached values are optional
        log.warning("Cached values unavailable: %s", exc)
    progress(100, "")
    return doc


# --------------------------------------------------------------- saving
def _csv_text(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        return repr(v) if not v.is_integer() else str(int(v))
    if isinstance(v, (_dt.datetime,)):
        return v.strftime("%Y-%m-%d %H:%M:%S") if (v.hour or v.minute or v.second) else v.strftime("%Y-%m-%d")
    if isinstance(v, _dt.date):
        return v.isoformat()
    return str(v)


def save(doc: SheetDocument, path: Path, fmt: DocFormat, sheet: str | None = None) -> list[str]:
    warnings_out: list[str] = []
    if fmt == DocFormat.CSV:
        ws = doc.wb[sheet] if sheet and sheet in doc.wb.sheetnames else doc.wb.active
        enc = doc.csv_encoding if doc.csv_encoding in ("utf-8-sig", "utf-16", "cp1258", "cp1252") else "utf-8-sig"
        buf = io.StringIO()
        writer = csv.writer(buf, delimiter=doc.csv_delimiter or ",", lineterminator="\r\n")
        for r in range(1, ws.max_row + 1):
            row = [_csv_text(doc.value(ws, r, c)) for c in range(1, ws.max_column + 1)]
            writer.writerow(row)
        path.write_bytes(buf.getvalue().encode(enc, "replace"))
        if len(doc.wb.worksheets) > 1:
            warnings_out.append(tr('CSV chỉ lưu sheet "{title}".', title=ws.title))
        return warnings_out
    if fmt not in (DocFormat.XLSX, DocFormat.XLSM):
        raise ValueError(tr('Định dạng {value} không được lưu trực tiếp', value=fmt.value))
    vba = getattr(doc.wb, "vba_archive", None)
    try:
        if fmt == DocFormat.XLSX and vba is not None:
            doc.wb.vba_archive = None
            warnings_out.append(tr('Macro VBA không được lưu trong định dạng XLSX.'))
        doc.wb.save(str(path))
    finally:
        doc.wb.vba_archive = vba
    return warnings_out


def bounds(ref: str) -> tuple[int, int, int, int]:
    min_col, min_row, max_col, max_row = range_boundaries(ref)
    return min_row, min_col, max_row, max_col
