"""Import, sort, filter, data tools, outline and what-if analysis."""
from __future__ import annotations

import csv
import io
import re
from copy import copy
from pathlib import Path
from typing import Any

from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.worksheet.filters import AutoFilter
from PySide6.QtWidgets import QFileDialog

from minioffice.i18n import tr
from minioffice.modules.sheet import filters
from minioffice.modules.sheet import formula as fx
from minioffice.modules.sheet.controllers.base import Controller
from minioffice.modules.sheet.functions import solve
from minioffice.modules.sheet.model import with_font
from minioffice.modules.sheet.objects import column_of
from minioffice.modules.sheet.workbook_io import cell_formula, parse_input
from minioffice.modules.sheet.workspace.selection import Area, area_text

L = get_column_letter


class DataController(Controller):
    def __init__(self, hub: Any) -> None:
        super().__init__(hub)
        self.sources: dict[str, dict] = {}    # sheet title -> how it was imported (this session)

    # ---------------------------------------------------------- import
    def import_csv(self) -> None:
        path, _f = QFileDialog.getOpenFileName(self.tab, tr("Nhập CSV"), "", tr("CSV (*.csv);;Tất cả (*.*)"))
        if path:
            self.load_text(Path(path))

    def import_text(self) -> None:
        path, _f = QFileDialog.getOpenFileName(self.tab, tr("Nhập văn bản"), "", tr("Văn bản (*.txt *.tsv *.csv);;Tất cả (*.*)"))
        if not path:
            return
        from minioffice.modules.sheet.dialogs.data_dialogs import SplitDialog

        raw = decode(Path(path).read_bytes())
        dlg = SplitDialog(raw.splitlines()[:50], tr("Nhập văn bản"), self.tab)
        if self.tab.run(dlg):
            self.load_text(Path(path), dlg.delimiter())

    def load_text(self, path: Path, delimiter: str = "") -> Any | None:
        """Read a text file into a new sheet; the delimiter is detected when not given."""
        if not self.tab.may_change() or self.hub.cells._locked():
            return None
        try:
            rows = read_text(path, delimiter)
        except (OSError, csv.Error) as exc:
            self.tab.info(tr("Không đọc được tệp: {exc}", exc=exc))
            return None
        with self.tab.change(tr("Nhập dữ liệu"), whole=True, layout="sheets"):
            ws = self.doc.add_sheet(self.hub.ins._free_name(sheet_title(path.stem)))
            self._fill(ws, rows)
        self.sources[ws.title] = {"kind": "text", "path": path, "delimiter": delimiter}
        self.tab.show_sheet(ws)
        self.say(tr("Đã nhập {n} dòng từ {v}", n=len(rows), v=path.name))
        return ws

    @staticmethod
    def _fill(ws: Any, rows: list[list[str]]) -> None:
        for r, line in enumerate(rows, 1):
            for c, text in enumerate(line, 1):
                v = parse_input(text)
                if v not in (None, ""):
                    cell = ws.cell(r, c)
                    cell.value = v
                    if hasattr(v, "year"):
                        cell.number_format = "dd/mm/yyyy"

    def import_file(self) -> None:
        path, _f = QFileDialog.getOpenFileName(self.tab, tr("Nhập từ bảng tính"), "", tr("Bảng tính (*.xlsx *.xlsm *.xls *.ods)"))
        if path and self.tab.may_change() and not self.hub.cells._locked():
            from minioffice.office_compatibility.document_importer import import_document
            from minioffice.ui.workers import run_task

            run_task(self.tab, tr("Đang đọc bảng tính..."), lambda: import_document(Path(path)),
                     lambda got: self.add_sheets_of(got.payload, Path(path)), lambda e: self.tab.info(tr("Không đọc được tệp: {exc}", exc=e)))

    def add_sheets_of(self, other: Any, path: Path) -> int:
        """Copy every sheet of another workbook to the end of this one."""
        from minioffice.modules.sheet.sheet_copy import copy_sheet

        renamed = {}
        with self.tab.change(tr("Nhập từ bảng tính"), whole=True, layout="sheets"):
            for ws in other.wb.worksheets:
                name = self.hub.ins._free_name(ws.title)
                renamed[ws.title] = name
                new = copy_sheet(ws, self.doc.wb, name)
                self.sources[name] = {"kind": "book", "path": path, "sheet": ws.title}
                for (r, c), cell in new._cells.items():
                    if cell_formula(getattr(cell, "value", None)) and (ws.title, r, c) in other.cached:
                        self.doc.cached[(name, r, c)] = other.cached[(ws.title, r, c)]
            for old, name in renamed.items():
                if old != name:  # formulas between the imported sheets follow the new names
                    for t in renamed.values():
                        for cell in self.doc.wb[t]._cells.values():
                            f = cell_formula(getattr(cell, "value", None))
                            if f:
                                cell.value = fx.rename_sheet_in_formula(f, old, name)
            self.doc.has_formulas = True
            self.doc.invalidate(force=True)
        self.tab.show_sheet(self.doc.wb[next(iter(renamed.values()))])
        self.say(tr("Đã nhập {n} trang tính từ {v}", n=len(renamed), v=path.name))
        return len(renamed)

    def refresh(self) -> None:
        todo = {k: v for k, v in self.sources.items() if k in self.doc.wb.sheetnames and v["kind"] == "text"}
        if not todo:
            self.tab.info(tr("Chưa có trang tính nào được nhập từ CSV hoặc văn bản trong phiên làm việc này."))
            return
        if not self.tab.may_change():
            return
        done = 0
        for name, src in todo.items():
            try:
                rows = read_text(src["path"], src["delimiter"])
            except OSError as exc:
                self.tab.info(tr("Không đọc được tệp: {exc}", exc=exc))
                continue
            self.tab.show_sheet(self.doc.wb[name])
            with self.tab.change(tr("Làm mới dữ liệu")):
                self.ws._cells.clear()
                self._fill(self.ws, rows)
            done += 1
        self.say(tr("Đã làm mới {n} trang tính", n=done))

    # ------------------------------------------------------------ sort
    def _area_and_header(self, ask: bool = True) -> tuple[Area, bool]:
        a = self.sel.data_area()
        t = self.model.table_at(*self.sel.current())
        if t is not None:
            c1, r1, c2, r2 = range_boundaries(t.ref)
            return (r1, c1, r2 - (1 if t.totalsRowCount else 0), c2), t.headerRowCount != 0
        ref = self.ws.auto_filter.ref
        if ref:
            c1, r1, c2, r2 = range_boundaries(ref)
            r, c = self.sel.current()
            if r1 <= r <= r2 and c1 <= c <= c2:
                return (r1, c1, r2, c2), True
        return a, self.has_header(a)

    def has_header(self, a: Area) -> bool:
        """The first row is text over a column with numbers or dates, or it is formatted differently."""
        if a[2] <= a[0]:
            return False
        first = [self.doc.value(self.ws, a[0], c) for c in range(a[1], a[3] + 1)]
        if not all(isinstance(v, str) and v for v in first):
            return False
        for c in range(a[1], a[3] + 1):
            if any(isinstance(self.doc.value(self.ws, r, c), (int, float)) or hasattr(self.doc.value(self.ws, r, c), "year")
                   for r in range(a[0] + 1, min(a[2], a[0] + 50) + 1)):
                return True
        s1, s2 = self.model.base_style(a[0], a[1]), self.model.base_style(a[0] + 1, a[1])
        return (s1.bold and not s2.bold) or (s1.fill is not None and s1.fill != s2.fill)

    def sort_asc(self) -> None:
        self._quick_sort(False)

    def sort_desc(self) -> None:
        self._quick_sort(True)

    def _quick_sort(self, desc: bool) -> None:
        a, header = self._area_and_header()
        c = self.sel.current()[1]
        self.sort_area(a, [(c if a[1] <= c <= a[3] else a[1], desc)], header)

    def sort_area(self, a: Area, levels: list[tuple[int, bool]], header: bool) -> bool:
        if not self.tab.may_change():
            return False
        r1 = a[0] + (1 if header else 0)
        if any(m.max_row >= r1 and m.min_row <= a[2] and m.max_col >= a[1] and m.min_col <= a[3] for m in self.ws.merged_cells.ranges):
            self.tab.info(tr('Không thể sắp xếp vùng có ô gộp. Hãy bỏ gộp trước.'))
            return False
        if a[2] <= r1:
            return False
        with self.tab.change(tr("Sắp xếp")):
            self.doc.sort_rows(self.ws, r1, a[2], a[1], a[3], levels)
            self.doc.invalidate(force=True)
        if self.any_filter():
            self.reapply()
        self.say(tr('Đã sắp xếp hàng {r1}-{r2} theo cột {v}', r1=r1, r2=a[2], v=", ".join(L(c) for c, _d in levels)))
        return True

    def custom_sort(self) -> None:
        from minioffice.modules.sheet.dialogs.data_dialogs import SortDialog

        a, header = self._area_and_header()
        names = {c: self.model.display(a[0], c) for c in range(a[1], a[3] + 1)}
        dlg = SortDialog(names, header, self.sel.current()[1], self.tab)
        if self.tab.run(dlg):
            self.sort_area(a, dlg.levels(), dlg.header())

    # ---------------------------------------------------------- filter
    def _owner(self) -> tuple[str, Any]:
        """The filter at the active cell: (range, table or None)."""
        t = self.model.table_at(*self.sel.current())
        if t is not None and t.autoFilter is not None:
            return t.autoFilter.ref or t.ref, t
        return self.ws.auto_filter.ref or "", None

    @staticmethod
    def _holder(ws: Any, table: Any) -> AutoFilter:
        return table.autoFilter if table is not None else ws.auto_filter

    def any_filter(self) -> bool:
        return bool(self.ws.auto_filter.filterColumn) or any(t.autoFilter is not None and t.autoFilter.filterColumn for t in self.ws.tables.values())

    def is_filtered(self, ref: str, table: Any, col: int) -> bool:
        c1 = range_boundaries(ref)[0]
        return any(f.colId == col - c1 for f in self._holder(self.ws, table).filterColumn)

    def toggle_filter(self, _on: bool = False) -> None:
        if not self.tab.may_change():
            self.tab.sync_format()
            return
        t = self.model.table_at(*self.sel.current())
        if t is not None:
            self.hub.ins.table_option("filter", t.autoFilter is None)
        elif self.ws.auto_filter.ref:
            with self.tab.change(tr("Bỏ bộ lọc"), cells=False, layout="sizes"):
                self._show_rows(self.ws.auto_filter.ref)
                self.ws.auto_filter = AutoFilter()
        else:
            a = self.sel.data_area()
            if a[:2] == a[2:]:
                self.tab.info(tr("Hãy chọn một ô trong vùng dữ liệu cần lọc."))
                self.tab.sync_format()
                return
            with self.tab.change(tr("Bật bộ lọc"), cells=False, layout=False):
                self.ws.auto_filter = AutoFilter(ref=area_text(a))
        self.tab.sync_format()

    def _show_rows(self, ref: str) -> None:
        _c1, r1, _c2, r2 = range_boundaries(ref)
        for r in list(self.ws.row_dimensions):
            if r1 < r <= r2 and self.ws.row_dimensions[r].hidden:
                self.ws.row_dimensions[r].hidden = False

    def set_filter(self, ref: str, table_name: str | None, col: int, column: Any | None) -> None:
        """Set (or with None remove) the criteria of one column and hide the rows that do not match."""
        if not self.tab.may_change():
            return
        c1 = range_boundaries(ref)[0]
        with self.tab.change(tr("Lọc"), cells=False, layout="sizes"):
            holder = self._holder(self.ws, self.ws.tables[table_name] if table_name else None)
            holder.filterColumn = [f for f in holder.filterColumn if f.colId != col - c1] + ([column] if column is not None else [])
            hidden = self._apply(holder)
        self.say(tr('Đã lọc: ẩn {hidden} hàng', hidden=hidden))

    def _apply(self, holder: AutoFilter) -> int:
        ws = self.ws
        c1, r1, _c2, r2 = range_boundaries(holder.ref)
        cols = [(f, c1 + f.colId) for f in holder.filterColumn]
        ranks = {c: filters.rank_limits(f, [self.doc.value(ws, r, c) for r in range(r1 + 1, r2 + 1)]) for f, c in cols}
        hidden = 0
        for r in range(r1 + 1, r2 + 1):
            show = all(filters.passes(f, self.doc.value(ws, r, c), self.model.display(r, c), ranks[c]) for f, c in cols)
            if not show:
                ws.row_dimensions[r].hidden = True
                hidden += 1
            elif r in ws.row_dimensions and ws.row_dimensions[r].hidden:
                ws.row_dimensions[r].hidden = False
        return hidden

    def clear_filter(self) -> None:
        holders = [h for h in [self.ws.auto_filter, *(t.autoFilter for t in self.ws.tables.values() if t.autoFilter is not None)] if h.ref and h.filterColumn]
        if not holders:
            hidden = [r for r, d in self.ws.row_dimensions.items() if d.hidden] if self.ws.auto_filter.ref else []
            if not hidden:
                self.say(tr("Không có điều kiện lọc nào"))
                return
        if not self.tab.may_change():
            return
        with self.tab.change(tr("Bỏ lọc"), cells=False, layout="sizes"):
            for t in [None, *self.ws.tables.values()]:
                h = self._holder(self.ws, t)
                if h is not None and h.ref:
                    h.filterColumn = []
                    self._show_rows(h.ref)
        self.say(tr("Đã hiện lại mọi hàng"))

    def reapply(self) -> None:
        if not self.any_filter():
            self.say(tr("Không có điều kiện lọc nào"))
            return
        if not self.tab.may_change():
            return
        n = 0
        with self.tab.change(tr("Áp dụng lại bộ lọc"), cells=False, layout="sizes"):
            for t in [None, *self.ws.tables.values()]:
                h = self._holder(self.ws, t)
                if h is not None and h.ref and h.filterColumn:
                    n += self._apply(h)
        self.say(tr('Đã lọc: ẩn {hidden} hàng', hidden=n))

    def distinct(self, ref: str, table: Any, col: int, limit: int = 5000) -> list[str]:
        """Texts of a filter column, for rows that pass the other columns' criteria."""
        holder = self._holder(self.ws, table)
        c1, r1, _c2, r2 = range_boundaries(ref)
        others = [(f, c1 + f.colId) for f in holder.filterColumn if c1 + f.colId != col]
        seen: dict[str, Any] = {}
        for r in range(r1 + 1, r2 + 1):
            if all(filters.passes(f, self.doc.value(self.ws, r, c), self.model.display(r, c), None) for f, c in others):
                seen.setdefault(self.model.display(r, col), self.doc.value(self.ws, r, col))
                if len(seen) >= limit:
                    break

        def order(t: str) -> tuple:
            v = seen[t]
            if t == "":
                return (3, 0, "")
            if hasattr(v, "year") or hasattr(v, "hour"):
                return (0, fx.to_serial(v), "")
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                return (0, float(v), "")
            return (1, 0, t.lower())

        return sorted(seen, key=order)

    def filter_popup(self, col: int, ref: str, table: Any, pos: Any) -> None:
        from minioffice.modules.sheet.dialogs.filter_popup import FilterPopup

        c1 = range_boundaries(ref)[0]
        now = next((f for f in self._holder(self.ws, table).filterColumn if f.colId == col - c1), None)
        values = self.distinct(ref, table, col)
        dlg = FilterPopup(self.model.display(range_boundaries(ref)[1], col) or L(col), values, now, self.tab)
        dlg.move(pos)
        if not self.tab.run(dlg):
            return
        name = table.name if table is not None else None
        if dlg.action in ("asc", "desc"):
            r1, r2 = range_boundaries(ref)[1], range_boundaries(ref)[3]
            self.sort_area((r1, c1, r2, range_boundaries(ref)[2]), [(col, dlg.action == "desc")], True)
        elif dlg.action == "clear":
            self.set_filter(ref, name, col, None)
        else:
            self.set_filter(ref, name, col, dlg.criteria(col - c1))

    def filter_by_value(self) -> None:
        """Keep only the rows whose value equals the active cell's."""
        r, c = self.sel.current()
        ref, table = self._owner()
        if not ref:
            self.toggle_filter()
            ref, table = self._owner()
        if ref:
            c1, r1, c2, r2 = range_boundaries(ref)
            if c1 <= c <= c2 and r1 < r <= r2:
                self.set_filter(ref, table.name if table is not None else None, c, filters.by_values(c - c1, {self.model.display(r, c)}))

    def advanced_filter(self) -> None:
        from minioffice.modules.sheet.dialogs.data_dialogs import AdvancedFilterDialog

        dlg = AdvancedFilterDialog(area_text(self.sel.data_area()), self.tab)
        if self.tab.run(dlg):
            v = dlg.values()
            areas = [fx.parse_area(v[k].replace("$", ""), self.ws.max_row, self.ws.max_column) if v[k] else None for k in ("data", "criteria", "target")]
            if areas[0] is None or areas[1] is None or (v["copy"] and areas[2] is None):
                self.tab.info(tr("Hãy nhập đủ các vùng, ví dụ A1:D20."))
                return
            self.run_advanced(areas[0], areas[1], areas[2][:2] if v["copy"] and areas[2] else None, v["unique"])

    def run_advanced(self, data: Area, crit: Area, target: tuple[int, int] | None, unique: bool = False) -> int:
        """Rows of *data* that match the criteria block (columns: and, rows: or); hide the others or copy the matches."""
        ws, val = self.ws, lambda r, c: self.doc.value(self.ws, r, c)
        heads = {str(val(data[0], c)).strip().lower(): c for c in range(data[1], data[3] + 1)}
        rules = []
        for r in range(crit[0] + 1, crit[2] + 1):
            line = []
            for c in range(crit[1], crit[3] + 1):
                v = val(r, c)
                if v in (None, ""):
                    continue
                col = heads.get(str(val(crit[0], c)).strip().lower())
                if col is None:
                    self.tab.info(tr("Tiêu đề \"{v}\" của vùng điều kiện không có trong dữ liệu.", v=val(crit[0], c)))
                    return -1
                line.append((col, fx._criteria(v if not isinstance(v, str) or v[:1] in "<>=" else v + "*")))
            rules.append(line)
        seen, keep = set(), []
        for r in range(data[0] + 1, data[2] + 1):
            if any(all(test(val(r, c)) for c, test in line) for line in rules or [[]]):
                key = tuple(val(r, c) for c in range(data[1], data[3] + 1))
                if not unique or key not in seen:
                    seen.add(key)
                    keep.append(r)
        if not self.tab.may_change():
            return -1
        if target is None:
            want = set(keep)
            with self.tab.change(tr("Lọc nâng cao"), cells=False, layout="sizes"):
                for r in range(data[0] + 1, data[2] + 1):
                    if r not in want or r in ws.row_dimensions:
                        ws.row_dimensions[r].hidden = r not in want
        else:
            items, recs = [], {}
            for i, r in enumerate([data[0], *keep]):
                for j, c in enumerate(range(data[1], data[3] + 1)):
                    items.append((target[0] + i, target[1] + j, val(r, c)))
                    if (r, c) in ws._cells:
                        recs[(target[0] + i, target[1] + j)] = copy(ws._cells[(r, c)]._style)
            self.model.set_values(items, tr("Lọc nâng cao"), recs)
        self.say(tr("{n} hàng phù hợp", n=len(keep)))
        return len(keep)

    # ------------------------------------------------------ data tools
    def text_to_columns(self) -> None:
        from minioffice.modules.sheet.dialogs.data_dialogs import SplitDialog

        a = self.sel.used(self.sel.bounds())
        lines = [self.model.source_text(r, a[1]) for r in range(a[0], a[2] + 1)]
        if not any(lines):
            self.tab.info(tr("Hãy chọn một cột có văn bản cần tách."))
            return
        dlg = SplitDialog(lines[:50], tr("Tách văn bản thành cột"), self.tab)
        if self.tab.run(dlg):
            self.split_column(a[1], a[0], a[2], dlg.delimiter(), dlg.widths())

    def split_column(self, col: int, r1: int, r2: int, delimiter: str, widths: list[int] | None = None) -> bool:
        items = []
        for r in range(r1, r2 + 1):
            text = self.model.source_text(r, col).lstrip("'")
            if text:
                items += [(r, col + j, parse_input(p)) for j, p in enumerate(split_line(text, delimiter, widths))]
        over = [i for i in items if i[1] > col and self.doc.raw(self.ws, i[0], i[1]) not in (None, "")]
        if over and not self.tab.ask(tr("Tách văn bản thành cột"), tr("Các cột bên phải đã có dữ liệu. Ghi đè?")):
            return False
        return self.model.set_values(items, tr("Tách văn bản thành cột"))

    def remove_duplicates(self) -> None:
        from minioffice.modules.sheet.dialogs.data_dialogs import DuplicatesDialog

        a, header = self._area_and_header()
        if a[2] <= a[0]:
            self.tab.info(tr("Hãy chọn vùng dữ liệu có nhiều hàng."))
            return
        dlg = DuplicatesDialog({c: self.model.display(a[0], c) for c in range(a[1], a[3] + 1)}, header, self.tab)
        if self.tab.run(dlg):
            self.dedupe(a, dlg.columns(), dlg.header())

    def dedupe(self, a: Area, cols: list[int], header: bool) -> int:
        """Remove rows whose values in *cols* repeat an earlier row; the rows below move up inside the block."""
        r1 = a[0] + (1 if header else 0)
        seen, keep = set(), []
        for r in range(r1, a[2] + 1):
            key = tuple(v.lower() if isinstance(v := self.doc.value(self.ws, r, c), str) else v for c in cols)
            if key not in seen:
                seen.add(key)
                keep.append(r)
        gone = a[2] - r1 + 1 - len(keep)
        if gone and self.tab.may_change():
            items, recs = [], {}
            blank = copy(self.ws.parent._cell_styles[0])
            for i, r in enumerate(range(r1, a[2] + 1)):
                src = keep[i] if i < len(keep) else None
                for c in range(a[1], a[3] + 1):
                    cell = self.ws._cells.get((src, c)) if src else None
                    v = cell.value if cell is not None else None
                    if src and src != r and cell_formula(v):
                        from minioffice.modules.sheet.controllers.clipboard_controller import shift_formula

                        v = shift_formula(v, (src, c), (r, c))
                    items.append((r, c, v))
                    if src != r:
                        recs[(r, c)] = copy(cell._style) if cell is not None else blank
            self.model.set_values(items, tr("Xóa trùng lặp"), recs)
        self.tab.info(tr("Đã xóa {n} hàng trùng lặp, còn lại {m} hàng.", n=gone, m=len(keep)))
        return gone

    def validation(self) -> None:
        from minioffice.modules.sheet.dialogs.data_dialogs import ValidationDialog
        from minioffice.modules.sheet.validation import rule_at

        dlg = ValidationDialog(rule_at(self.ws, *self.sel.current()), self.tab)
        if self.tab.run(dlg):
            self.set_validation(dlg.rule())

    def set_validation(self, rule: Any | None) -> None:
        """Replace the validation of the selected cells (None removes it)."""
        from openpyxl.worksheet.cell_range import MultiCellRange

        if not self.tab.may_change():
            return
        refs = [area_text(self.sel.used(a)) for a in self.sel.areas()]
        with self.tab.change(tr("Kiểm tra dữ liệu"), cells=False, layout=False):
            dvs = self.ws.data_validations
            for dv in list(dvs.dataValidation):
                dv.sqref = MultiCellRange(" ".join(cut_ranges(dv.sqref.ranges, [self.sel.used(a) for a in self.sel.areas()])))
                if not dv.sqref.ranges:
                    dvs.dataValidation.remove(dv)
            if rule is not None:
                rule.sqref = MultiCellRange(" ".join(refs))
                dvs.dataValidation.append(rule)

    def flash_fill(self) -> None:
        r, c = self.sel.current()
        n = self.run_flash(r, c)
        if n <= 0:
            self.tab.info(tr("Chưa nhận ra quy luật. Hãy gõ một hoặc hai kết quả mẫu ở đầu cột cạnh dữ liệu rồi thử lại."))
        else:
            self.say(tr("Đã điền {n} ô theo mẫu", n=n))

    def run_flash(self, r: int, c: int) -> int:
        from minioffice.modules.sheet.flash_fill import infer

        a = self.sel.region(r, c)
        texts = lambda row: [self.model.display(row, k) for k in range(a[1], a[3] + 1) if k != c]  # noqa: E731
        examples = [(texts(row), self.model.display(row, c)) for row in range(a[0], a[2] + 1) if self.model.display(row, c) != ""]
        head = self.has_header(a) or (len(examples) > 1 and infer(examples) is None)
        if head:
            examples = [(texts(row), self.model.display(row, c)) for row in range(a[0] + 1, a[2] + 1) if self.model.display(row, c) != ""]
        rule = infer(examples) if examples else None
        if rule is None:
            return 0
        items = []
        for row in range(a[0] + (1 if head else 0), a[2] + 1):
            if self.doc.raw(self.ws, row, c) in (None, ""):
                v = rule(texts(row))
                if v:
                    items.append((row, c, parse_input(v)))
        return len(items) if items and self.model.set_values(items, tr("Điền thông minh")) else 0

    def consolidate(self) -> None:
        from minioffice.modules.sheet.dialogs.data_dialogs import ConsolidateDialog

        dlg = ConsolidateDialog(f"{self.ws.title}!{area_text(self.sel.data_area())}", self.tab)
        if self.tab.run(dlg):
            self.run_consolidate(*dlg.values())

    def run_consolidate(self, refs: list[str], how: str, labels: bool) -> bool:
        """Combine blocks at the active cell, by position or by their row/column labels."""
        from minioffice.modules.sheet.controllers.insert_controller import aggregate

        blocks = []
        for ref in refs:
            try:
                sheet, addr = fx.split_sheet(ref.strip())
                ws = self.doc.wb[sheet] if sheet else self.ws
                a = fx.parse_area(addr.replace("$", ""), ws.max_row, ws.max_column)
            except Exception:  # noqa: BLE001
                a = None
            if a is None:
                self.tab.info(tr("Không hiểu địa chỉ \"{v}\".", v=ref))
                return False
            blocks.append((ws, a))
        r0, c0 = self.sel.current()
        items: list[tuple[int, int, Any]] = []
        if labels:
            rows: dict[Any, dict[Any, list]] = {}
            cols: dict[Any, None] = {}
            for ws, a in blocks:
                for c in range(a[1] + 1, a[3] + 1):
                    cols[self.doc.value(ws, a[0], c)] = None
                for r in range(a[0] + 1, a[2] + 1):
                    line = rows.setdefault(self.doc.value(ws, r, a[1]), {})
                    for c in range(a[1] + 1, a[3] + 1):
                        line.setdefault(self.doc.value(ws, a[0], c), []).append(self.doc.value(ws, r, c))
            items = [(r0, c0 + 1 + j, h) for j, h in enumerate(cols)]
            for i, (name, line) in enumerate(rows.items(), 1):
                items.append((r0 + i, c0, name))
                items += [(r0 + i, c0 + 1 + j, aggregate(line[h], how)) for j, h in enumerate(cols) if h in line]
        else:
            h, w = max(a[2] - a[0] for _w, a in blocks) + 1, max(a[3] - a[1] for _w, a in blocks) + 1
            for i in range(h):
                for j in range(w):
                    vals = [self.doc.value(ws, a[0] + i, a[1] + j) for ws, a in blocks if a[0] + i <= a[2] and a[1] + j <= a[3]]
                    got = aggregate(vals, how)
                    items.append((r0 + i, c0 + j, got if got is not None else next((v for v in vals if v not in (None, "")), None)))
        if any(self.doc.raw(self.ws, r, c) not in (None, "") for r, c, _v in items) and \
                not self.tab.ask(tr("Hợp nhất"), tr("Kết quả sẽ ghi đè lên dữ liệu tại {v}. Tiếp tục?", v=area_text((r0, c0, r0, c0)))):
            return False
        return self.model.set_values(items, tr("Hợp nhất"))

    # --------------------------------------------------------- outline
    def _by_rows(self) -> bool:
        kind = self.sel.kind()
        a = self.sel.bounds()
        return kind != "cols" and (kind == "rows" or a[2] - a[0] >= a[3] - a[1])

    def _outline(self, d: int, rows: bool | None = None, nums: list[int] | None = None) -> None:
        if not self.tab.may_change():
            return
        rows = self._by_rows() if rows is None else rows
        nums = nums or (self.sel.rows() if rows else self.sel.cols())
        dims = self.ws.row_dimensions if rows else self.ws.column_dimensions
        with self.tab.change(tr("Nhóm") if d > 0 else tr("Bỏ nhóm"), cells=False, layout="sizes"):
            for n in nums[:50_000]:
                dim = dims[n] if rows else column_of(self.ws, L(n))
                dim.outlineLevel = max(0, min(7, int(dim.outlineLevel or 0) + d))
                if d < 0 and dim.hidden and not dim.outlineLevel:
                    dim.hidden = False

    def group(self) -> None:
        self._outline(1)

    def ungroup(self) -> None:
        self._outline(-1)

    def _detail(self, show: bool) -> None:
        """Show or hide the grouped rows/columns in or next to the selection."""
        for rows in (True, False):
            dims = self.ws.row_dimensions if rows else self.ws.column_dimensions
            key = (lambda n: n) if rows else L
            level = lambda n: int(dims[key(n)].outlineLevel or 0) if n >= 1 and key(n) in dims else 0  # noqa: E731,B023
            nums = {n for n in (self.sel.rows() if rows else self.sel.cols())[:50_000] if level(n)}
            if not nums:
                last = (self.sel.rows() if rows else self.sel.cols())[0]
                n = last - 1   # the summary row is below its details
                if level(n):
                    nums = {n}
                elif level(last + 1):
                    nums = {last + 1}
            if not nums:
                continue
            deep = max(level(n) for n in nums)
            for start in list(nums):
                for d in (1, -1):
                    n = start + d
                    while level(n) >= deep:
                        nums.add(n)
                        n += d
            if not self.tab.may_change():
                return
            with self.tab.change(tr("Hiện chi tiết") if show else tr("Ẩn chi tiết"), cells=False, layout="sizes"):
                for n in nums:
                    dims[key(n)].hidden = not show
            return
        self.say(tr("Vùng chọn chưa có nhóm nào"))

    def show_detail(self) -> None:
        self._detail(True)

    def hide_detail(self) -> None:
        self._detail(False)

    def subtotal(self) -> None:
        from minioffice.modules.sheet.dialogs.data_dialogs import SubtotalDialog

        a, header = self._area_and_header()
        if not header or a[2] <= a[0]:
            self.tab.info(tr("Hãy chọn một ô trong vùng dữ liệu có dòng tiêu đề."))
            return
        if self.model.table_at(*self.sel.current()) is not None:
            self.tab.info(tr("Không thể thêm tổng phụ trong bảng. Hãy chuyển bảng thành vùng thường trước."))
            return
        dlg = SubtotalDialog({c: self.model.display(a[0], c) for c in range(a[1], a[3] + 1)}, self.hub.ins._numeric(a), self.tab)
        if self.tab.run(dlg):
            self.run_subtotal(a, *dlg.values())

    def run_subtotal(self, a: Area, by: int, how: str, cols: list[int]) -> int:
        """Insert a SUBTOTAL row after each group of equal values in column *by*, plus a grand total."""
        if not cols or not self.tab.may_change():
            return 0
        code = {"sum": 9, "count": 3, "average": 1, "max": 4, "min": 5}[how]
        groups = []
        start = a[0] + 1
        for r in range(a[0] + 1, a[2] + 1):
            if r == a[2] or self.doc.value(self.ws, r + 1, by) != self.doc.value(self.ws, r, by):
                groups.append((start, r, self.model.display(r, by)))
                start = r + 1
        with self.tab.change(tr("Tổng phụ"), whole=True):
            self.doc.insert_rows(self.ws, a[2] + 1, 1)
            for g1, g2, name in reversed(groups):
                self.doc.insert_rows(self.ws, g2 + 1, 1)
                self._total_line(g2 + 1, by, tr("Tổng {v}", v=name or tr("(Trống)")), cols, code, g1, g2)
                for r in range(g1, g2 + 1):
                    self.ws.row_dimensions[r].outlineLevel = 1
            last = a[2] + 1 + len(groups)
            self._total_line(last, by, tr("Tổng cộng"), cols, code, a[0] + 1, last - 1)
            self.doc.has_formulas = True
            self.doc.invalidate(force=True)
        return len(groups)

    def _total_line(self, r: int, by: int, text: str, cols: list[int], code: int, r1: int, r2: int) -> None:
        self.ws.cell(r, by).value = text
        with_font(self.ws.cell(r, by), b=True)
        for c in cols:
            if c != by:
                cell = self.ws.cell(r, c)
                cell.value = f"=SUBTOTAL({code},{L(c)}{r1}:{L(c)}{r2})"
                cell.number_format = self.ws.cell(r2, c).number_format
                with_font(cell, b=True)

    # --------------------------------------------------------- what-if
    def goal_seek(self) -> None:
        from minioffice.modules.sheet.dialogs.data_dialogs import GoalSeekDialog

        r, c = self.sel.current()
        dlg = GoalSeekDialog(area_text((r, c, r, c)), self.tab)
        if not self.tab.run(dlg):
            return
        target, goal, source = dlg.values()
        cells = [fx.parse_area(t.replace("$", ""), self.ws.max_row, self.ws.max_column) for t in (target, source) if t]
        if len(cells) != 2 or goal is None or None in cells:
            self.tab.info(tr("Hãy nhập ô công thức, giá trị cần đạt và ô thay đổi."))
            return
        got = self.seek(cells[0][:2], goal, cells[1][:2])
        if got is None:
            self.tab.info(tr("Không tìm được giá trị thỏa mãn. Hãy thử giá trị ban đầu khác."))
        else:
            self.tab.info(tr("Đã tìm được: {v}", v=f"{got:.10g}"))

    def seek(self, target: tuple[int, int], goal: float, source: tuple[int, int]) -> float | None:
        ws, title = self.ws, self.ws.title
        if not cell_formula(self.doc.raw(ws, *target)) or cell_formula(self.doc.raw(ws, *source)):
            return None
        cell = ws.cell(*source)
        old = cell.value

        def f(x: float) -> float:
            cell.value = x
            self.doc.cells_changed({(title, *source)}, False)
            v = self.doc.value(ws, *target)
            if isinstance(v, bool) or not isinstance(v, (int, float)):
                raise ValueError
            return float(v) - goal

        try:
            guess = float(old) if isinstance(old, (int, float)) else 1.0
            try:
                x = solve(f, guess, -1e12, 1e12)
                ok = abs(f(x)) <= max(1e-6, abs(goal) * 1e-7)
            except Exception:  # noqa: BLE001 - no solution
                x, ok = 0.0, False
        finally:
            cell.value = old
            self.doc.cells_changed({(title, *source)}, False)
        if not ok:
            return None
        x = round(x) if abs(x - round(x)) < 1e-7 else round(x, 10)
        self.model.set_values([(*source, x)], tr("Tìm mục tiêu"))
        return float(x)

    def scenarios(self) -> None:
        from minioffice.modules.sheet.dialogs.data_dialogs import ScenarioDialog

        self.tab.run(ScenarioDialog(self, self.tab))

    def scenario_list(self) -> list[Any]:
        return list(self.ws.scenarios.scenario) if self.ws.scenarios is not None else []

    def add_scenario(self, name: str, cells: list[tuple[int, int]]) -> None:
        """Remember the current values of *cells* under a name (saved in the file as an Excel scenario)."""
        from openpyxl.worksheet.scenario import InputCells, Scenario, ScenarioList

        if not self.tab.may_change():
            return
        with self.tab.change(tr("Kịch bản"), cells=False, layout=False):
            if self.ws.scenarios is None:
                self.ws.scenarios = ScenarioList()
            keep = [s for s in self.ws.scenarios.scenario if s.name != name]
            keep.append(Scenario(name=name, inputCells=[InputCells(r=f"{L(c)}{r}", val=str(self.doc.value(self.ws, r, c) if self.doc.value(self.ws, r, c) is not None else ""))
                                                        for r, c in cells], locked=True))
            self.ws.scenarios.scenario = keep

    def apply_scenario(self, name: str) -> None:
        s = next((s for s in self.scenario_list() if s.name == name), None)
        if s is None:
            return
        items = []
        for i in s.inputCells:
            a = fx.parse_area(i.r, 1, 1)
            items.append((a[0], a[1], parse_input(str(i.val))))
        self.model.set_values(items, tr("Kịch bản: {v}", v=name))

    def delete_scenario(self, name: str) -> None:
        if self.tab.may_change():
            with self.tab.change(tr("Kịch bản"), cells=False, layout=False):
                self.ws.scenarios.scenario = [s for s in self.ws.scenarios.scenario if s.name != name]


# ----------------------------------------------------------------- helpers
def decode(data: bytes) -> str:
    for enc in ("utf-8-sig", "utf-16") if data[:2] in (b"\xff\xfe", b"\xfe\xff") else ("utf-8-sig", "cp1258", "latin-1"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-16", "replace")


def read_text(path: Path, delimiter: str = "") -> list[list[str]]:
    text = decode(Path(path).read_bytes())
    if not delimiter:
        sample = text[:20_000]
        try:
            delimiter = csv.Sniffer().sniff(sample, ",;\t|").delimiter
        except csv.Error:
            delimiter = max(",;\t|", key=sample.count)
    if delimiter == " ":
        return [line.split() for line in text.splitlines()]
    return list(csv.reader(io.StringIO(text), delimiter=delimiter[0]))


def sheet_title(name: str) -> str:
    return re.sub(r"[\\/*?:\[\]]", "_", name).strip("'")[:28] or "Data"


def split_line(text: str, delimiter: str, widths: list[int] | None = None) -> list[str]:
    if widths:
        cuts = [0, *widths, len(text)]
        return [text[a:b].strip() for a, b in zip(cuts, cuts[1:]) if a < len(text)]
    if delimiter == " ":
        return text.split()
    if len(delimiter) == 1:
        return [p.strip() for p in next(csv.reader([text], delimiter=delimiter))]
    return [p.strip() for p in text.split(delimiter)]


def cut_ranges(ranges: Any, areas: list[Area]) -> list[str]:
    """Cell ranges (openpyxl) minus some areas, as addresses."""
    left = [(x.min_row, x.min_col, x.max_row, x.max_col) for x in ranges]
    for a in areas:
        nxt = []
        for r1, c1, r2, c2 in left:
            if r1 > a[2] or r2 < a[0] or c1 > a[3] or c2 < a[1]:
                nxt.append((r1, c1, r2, c2))
                continue
            if r1 < a[0]:
                nxt.append((r1, c1, a[0] - 1, c2))
            if r2 > a[2]:
                nxt.append((a[2] + 1, c1, r2, c2))
            t, b = max(r1, a[0]), min(r2, a[2])
            if c1 < a[1]:
                nxt.append((t, c1, b, a[1] - 1))
            if c2 > a[3]:
                nxt.append((t, a[3] + 1, b, c2))
        left = nxt
    return [area_text(x) for x in left]


__all__ = ["DataController", "decode", "read_text", "split_line"]
