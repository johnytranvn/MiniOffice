"""Rows, columns, cells and sheets: insert, delete, sizes, hide, merge, and the sheet tabs."""
from __future__ import annotations


from typing import Any

from openpyxl.utils.cell import get_column_letter
from PySide6.QtWidgets import QInputDialog, QMessageBox

from minioffice.i18n import tr
from minioffice.modules.sheet.controllers.base import Controller
from minioffice.modules.sheet.objects import column_of, default_col_px, px_to_width
from minioffice.modules.sheet.workbook_io import SheetDocument
from minioffice.modules.sheet.workspace.fit import col_need

L = get_column_letter


class CellsController(Controller):
    # ---------------------------------------------------- insert/delete
    def _span(self, rows: bool) -> tuple[int, int]:
        b = self.sel.bounds()
        return (b[0], b[2] - b[0] + 1) if rows else (b[1], b[3] - b[1] + 1)

    def _structure(self, method: str, index: int, count: int, text: str) -> bool:
        if not self.tab.may_change():
            return False
        with self.tab.change(text, whole=True):
            getattr(self.doc, method)(self.ws, index, count)
        return True

    def insert_rows(self, below: bool = False) -> None:
        i, n = self._span(True)
        self._structure("insert_rows", i + n if below else i, n, tr("Chèn hàng"))

    def insert_rows_below(self) -> None:
        self.insert_rows(True)

    def delete_rows(self) -> None:
        self._delete_groups(True)

    def insert_cols(self, right: bool = False) -> None:
        i, n = self._span(False)
        self._structure("insert_cols", i + n if right else i, n, tr("Chèn cột"))

    def insert_cols_right(self) -> None:
        self.insert_cols(True)

    def delete_cols(self) -> None:
        self._delete_groups(False)

    def _delete_groups(self, rows: bool) -> None:
        """Delete the selected rows/columns; separate blocks are removed from the end."""
        if not self.tab.may_change():
            return
        nums = self.sel.rows() if rows else self.sel.cols()
        groups: list[list[int]] = []
        for n in nums:
            if groups and groups[-1][1] == n - 1:
                groups[-1][1] = n
            else:
                groups.append([n, n])
        with self.tab.change(tr("Xóa hàng") if rows else tr("Xóa cột"), whole=True):
            for a, b in reversed(groups):
                (self.doc.delete_rows if rows else self.doc.delete_cols)(self.ws, a, b - a + 1)
        first = groups[0][0]
        c = self.sel.current()
        self.sel.select((first, c[1]) * 2 if rows else (c[0], first) * 2)

    def shift_cells(self, insert: bool, vertical: bool) -> bool:
        """Insert empty cells (moving the others right/down) or delete cells (moving them left/up).

        Formulas elsewhere that point to moved cells follow them."""
        if not self.tab.may_change():
            return False
        r1, c1, r2, c2 = self.sel.used(self.sel.bounds())
        ws = self.ws
        n = r2 - r1 + 1 if vertical else c2 - c1 + 1

        def inside(r: int, c: int) -> bool:
            return (c1 <= c <= c2 and r >= r1) if vertical else (r1 <= r <= r2 and c >= c1)

        if any(inside(m.max_row, m.max_col) or inside(m.min_row, m.min_col) for m in ws.merged_cells.ranges):
            self.tab.info(tr("Không thể dịch chuyển ô vì có ô gộp trong phần bị dịch. Hãy bỏ gộp trước."))
            return False
        if any(inside(t.max_row, t.max_col) for t in self._table_boxes()):
            self.tab.info(tr("Không thể dịch chuyển ô qua một bảng. Hãy chèn hoặc xóa cả hàng/cột."))
            return False
        d = n if insert else -n

        def move(r: int, c: int) -> tuple[int, int] | None:
            """New place of a cell (None: deleted)."""
            if not inside(r, c):
                return r, c
            pos, start = (r, r1) if vertical else (c, c1)
            if not insert and pos < start + n:
                return None
            return (r + d, c) if vertical else (r, c + d)

        with self.tab.change(tr("Chèn ô") if insert else tr("Xóa ô"), whole=True):
            taken = {k: ws._cells.pop(k) for k in [k for k in ws._cells if inside(*k)]}
            for (r, c), cell in taken.items():
                to = move(r, c)
                if to is None or to[0] > 1_048_576 or to[1] > 16_384:
                    continue
                cell.row, cell.column = to
                if getattr(cell, "_hyperlink", None) is not None:
                    cell._hyperlink.ref = cell.coordinate
                ws._cells[to] = cell
            for other, cell in list(self.doc.all_formula_cells()):
                new = _move_refs(cell.value, other.title, ws.title, move)
                if new != cell.value:
                    cell.value = new
            self.doc.cached = {k: v for k, v in self.doc.cached.items() if k[0] != ws.title}
        return True

    def _table_boxes(self) -> list[Any]:
        from openpyxl.worksheet.cell_range import CellRange

        return [CellRange(t.ref) for t in self.ws.tables.values()]

    def insert_dialog(self) -> None:
        self._cells_dialog(True)

    def delete_dialog(self) -> None:
        self._cells_dialog(False)

    def _cells_dialog(self, insert: bool) -> None:
        kind = self.sel.kind()
        if kind in ("rows", "cols"):
            {(True, "rows"): self.insert_rows, (True, "cols"): self.insert_cols, (False, "rows"): self.delete_rows,
             (False, "cols"): self.delete_cols}[(insert, kind)]()
            return
        from minioffice.modules.sheet.dialogs.edit_dialogs import ChoiceDialog

        opts = {"right": tr("Đẩy các ô sang phải"), "down": tr("Đẩy các ô xuống dưới"), "row": tr("Cả hàng"), "col": tr("Cả cột")} if insert else \
            {"left": tr("Dồn các ô sang trái"), "up": tr("Dồn các ô lên trên"), "row": tr("Cả hàng"), "col": tr("Cả cột")}
        dlg = ChoiceDialog(tr("Chèn ô") if insert else tr("Xóa ô"), opts, self.tab, "down" if insert else "up")
        if self.tab.run(dlg):
            v = dlg.value()
            if v == "row":
                self.insert_rows() if insert else self.delete_rows()
            elif v == "col":
                self.insert_cols() if insert else self.delete_cols()
            else:
                self.shift_cells(insert, v in ("down", "up"))

    # ----------------------------------------------------------- sizes
    def set_widths(self, widths: dict[int, float], text: str) -> None:
        if not self.tab.may_change():
            return
        with self.tab.change(text, cells=False, layout="sizes"):
            for c, px in widths.items():
                d = self.ws.column_dimensions[L(c)]
                d.width = px_to_width(px)
                self.model.auto_cols.discard(L(c))
                if px > 0:
                    d.hidden = False

    def set_heights(self, heights: dict[int, float | None], text: str) -> None:
        """Row heights in pixels at 100 % (None: automatic)."""
        if not self.tab.may_change():
            return
        with self.tab.change(text, cells=False, layout="sizes"):
            for r, px in heights.items():
                self.ws.row_dimensions[r].height = round(px * 72 / 96, 2) if px else None
        self.model.refit_rows()
        self.tab.workspace.load_sizes()

    def header_resized(self, horizontal: bool, index: int, px: float) -> None:
        """A header edge was dragged; every selected column/row takes the new size."""
        sel = self.sel
        full = [a for a in sel.raw() if (sel.is_full_cols(a) if horizontal else sel.is_full_rows(a))]
        nums = {n for a in full for n in (range(a[1], a[3] + 1) if horizontal else range(a[0], a[2] + 1))}
        targets = nums if index in nums and len(nums) < 5000 else {index}
        if horizontal:
            self.set_widths({c: px for c in targets}, tr("Độ rộng cột"))
        else:
            self.set_heights({r: px for r in targets}, tr("Chiều cao hàng"))
        if not self.tab.can_change():
            self.tab.workspace.load_sizes()

    def header_fit(self, horizontal: bool, index: int) -> None:
        nums = self.sel.cols() if horizontal else self.sel.rows()
        targets = nums if index in nums and self.sel.kind() in ("cols", "rows") else [index]
        self._fit(targets, horizontal)

    def fit_cols(self) -> None:
        self._fit([c for c in self.sel.cols() if c <= max(self.ws.max_column, 1)], True, self.sel.kind() == "range")

    def fit_rows(self) -> None:
        self._fit([r for r in self.sel.rows() if r <= max(self.ws.max_row, 1)], False)

    def _fit(self, nums: list[int], horizontal: bool, only_selected: bool = False) -> None:
        if horizontal:
            b = self.sel.bounds()
            rows = range(b[0], b[2] + 1) if only_selected else None
            self.set_widths({c: col_need(self.model, c, rows) or default_col_px(self.ws) for c in nums[:500]}, tr("Tự khớp độ rộng cột"))
        else:
            self.set_heights({r: None for r in nums[:20_000]}, tr("Tự khớp chiều cao hàng"))

    def row_height(self) -> None:
        r = self.sel.current()[0]
        now = self.tab.metrics().row_height(r) * 72 / 96
        v, ok = QInputDialog.getDouble(self.tab, tr("Chiều cao hàng"), tr("Chiều cao (điểm):"), now, 0, 409, 2)
        if ok:
            self.set_row_height(v)

    def set_row_height(self, points: float) -> None:
        rows = self.sel.rows()
        if points == 0:
            self.hide_rows()
        else:
            self.set_heights({r: points * 96 / 72 for r in rows[:20_000]}, tr("Chiều cao hàng"))

    def col_width(self) -> None:
        c = self.sel.current()[1]
        now = px_to_width(self.tab.metrics().col_width(c))
        v, ok = QInputDialog.getDouble(self.tab, tr("Độ rộng cột"), tr("Độ rộng (số ký tự):"), now, 0, 255, 2)
        if ok:
            self.set_col_width(v)

    def set_col_width(self, chars: float) -> None:
        if chars == 0:
            self.hide_cols()
        else:
            self.set_widths({c: chars * 7 + 5 for c in self.sel.cols()}, tr("Độ rộng cột"))

    # ------------------------------------------------------ hide/unhide
    def _hide(self, rows: bool, hide: bool) -> None:
        if not self.tab.may_change():
            return
        nums = self.sel.rows() if rows else self.sel.cols()
        dims = self.ws.row_dimensions if rows else self.ws.column_dimensions
        text = {(True, True): tr("Ẩn hàng"), (True, False): tr("Hiện hàng"), (False, True): tr("Ẩn cột"), (False, False): tr("Hiện cột")}[(rows, hide)]
        if not hide and len(nums) == 1:   # a single cell next to hidden rows/columns unhides its neighbours
            lo = hi = nums[0]
            key = (lambda n: n) if rows else L
            while lo > 1 and key(lo - 1) in dims and dims[key(lo - 1)].hidden:
                lo -= 1
            while key(hi + 1) in dims and dims[key(hi + 1)].hidden:
                hi += 1
            nums = list(range(lo, hi + 1))
        with self.tab.change(text, cells=False, layout="sizes"):
            for n in nums[:100_000]:
                key_ = n if rows else L(n)
                if hide or key_ in dims:
                    (dims[n] if rows else column_of(self.ws, L(n))).hidden = hide

    def hide_rows(self) -> None:
        self._hide(True, True)

    def unhide_rows(self) -> None:
        self._hide(True, False)

    def hide_cols(self) -> None:
        self._hide(False, True)

    def unhide_cols(self) -> None:
        self._hide(False, False)

    # ----------------------------------------------------------- merge
    def unmerge_area(self, a: tuple[int, int, int, int]) -> int:
        hit = [m for m in list(self.ws.merged_cells.ranges) if m.min_row <= a[2] and m.max_row >= a[0] and m.min_col <= a[3] and m.max_col >= a[1]]
        for m in hit:
            self.ws.unmerge_cells(m.coord)
        return len(hit)

    def merge(self, center: bool = False, across: bool = False) -> None:
        """Merge the selection; a selection that already contains merged cells is unmerged."""
        if not self.tab.may_change():
            return
        a = self.sel.used(self.sel.bounds())
        hit = [m for m in self.ws.merged_cells.ranges if m.min_row <= a[2] and m.max_row >= a[0] and m.min_col <= a[3] and m.max_col >= a[1]]
        if hit:
            self.unmerge()
            return
        if a[:2] == a[2:]:
            self.say(tr("Hãy chọn từ hai ô trở lên để gộp"))
            return
        blocks = [(r, a[1], r, a[3]) for r in range(a[0], a[2] + 1)] if across else [a]
        lost = any((r, c) != b[:2] and (r, c) in self.ws._cells and self.ws._cells[(r, c)].value not in (None, "")
                   for b in blocks for r in range(b[0], b[2] + 1) for c in range(b[1], b[3] + 1))
        if lost and QMessageBox.question(self.tab, tr('Gộp ô'), tr('Gộp ô chỉ giữ giá trị của ô trên cùng bên trái. Các giá trị khác sẽ bị xóa. Tiếp tục?')) \
                != QMessageBox.StandardButton.Yes:
            return
        with self.tab.change(tr("Gộp ô")):
            for b in blocks:
                self.doc.merge(self.ws, *b)
                if center:
                    from minioffice.modules.sheet.model import with_alignment

                    with_alignment(self.ws.cell(b[0], b[1]), horizontal="center")

    def merge_only(self) -> None:
        self.merge()

    def merge_center(self) -> None:
        self.merge(center=True)

    def merge_across(self) -> None:
        self.merge(across=True)

    def unmerge(self) -> None:
        if not self.tab.may_change():
            return
        with self.tab.change(tr("Bỏ gộp ô")):
            for a in self.sel.areas():
                self.unmerge_area(a)

    # ---------------------------------------------------------- sheets
    def _locked(self) -> bool:
        if self.tab.read_only:
            self.say(tr("Bảng tính đang ở chế độ chỉ xem."))
            return True
        if self.doc.wb.security is not None and self.doc.wb.security.lockStructure:
            self.tab.info(tr("Cấu trúc sổ tính đang được bảo vệ. Vào thẻ Bảo vệ → Bảo vệ sổ tính để bỏ khóa."))
            return True
        return False

    def add_sheet(self) -> None:
        if self._locked():
            return
        at = self.doc.wb.worksheets.index(self.ws) + 1
        with self.tab.change(tr("Thêm trang tính"), whole=True, layout="sheets"):
            new = self.doc.add_sheet()
            self.doc.wb.move_sheet(new, at - self.doc.wb.index(new))
        self.tab.show_sheet(new)

    def delete_sheet(self, ws: Any = None) -> None:
        ws = ws or self.ws
        if self._locked():
            return
        visible = [s for s in self.doc.wb.worksheets if s.sheet_state == "visible" and s is not ws]
        if not visible:
            self.tab.info(tr("Bảng tính phải có ít nhất một trang tính đang hiện."))
            return
        if any(c.value not in (None, "") for c in ws._cells.values()) or ws._charts or ws._images:
            if QMessageBox.question(self.tab, tr("Xóa trang tính"), tr("Xóa trang tính \"{v}\" cùng dữ liệu của nó?", v=ws.title)) \
                    != QMessageBox.StandardButton.Yes:
                return
        order = self.doc.wb.worksheets
        i = order.index(ws)
        near = min(visible, key=lambda s: abs(order.index(s) - i))
        back = near if ws is self.ws else self.ws
        with self.tab.change(tr("Xóa trang tính"), whole=True, layout="sheets"):
            self.doc.remove_sheet(ws)
            self.tab.ws = back
        self.tab.show_sheet(back)

    def rename_sheet(self, ws: Any = None, name: str = "") -> bool:
        ws = ws or self.ws
        if self._locked():
            return False
        if not name:
            name, ok = QInputDialog.getText(self.tab, tr("Đổi tên trang tính"), tr("Tên mới:"), text=ws.title)
            if not ok:
                return False
        if name == ws.title:
            return False
        err = SheetDocument.validate_sheet_name(name, [n for n in self.doc.wb.sheetnames if n != ws.title])
        if err:
            QMessageBox.warning(self.tab, tr("Đổi tên trang tính"), err)
            return False
        with self.tab.change(tr("Đổi tên trang tính"), whole=True, layout="sheets"):
            self.doc.rename_sheet(ws, name)
        return True

    def duplicate_sheet(self, ws: Any = None) -> Any:
        ws = ws or self.ws
        if self._locked():
            return None
        from minioffice.modules.sheet.sheet_copy import copy_sheet

        base = tr("{v} (bản sao)", v=ws.title[:20])
        name, i = base, 2
        while name in self.doc.wb.sheetnames:
            name, i = f"{base[:27]} {i}", i + 1
        with self.tab.change(tr("Nhân đôi trang tính"), whole=True, layout="sheets"):
            new = copy_sheet(ws, self.doc.wb, name)
            self.doc.wb.move_sheet(new, self.doc.wb.index(ws) + 1 - self.doc.wb.index(new))
            self.doc.has_formulas = True
            self.doc.invalidate(force=True)
        self.tab.show_sheet(new)
        return new

    def move_sheet(self, step: int, ws: Any = None) -> None:
        ws = ws or self.ws
        order = self.doc.wb.worksheets
        i = order.index(ws)
        if self._locked() or not 0 <= i + step < len(order):
            return
        with self.tab.change(tr("Di chuyển trang tính"), whole=True, cells=False, layout="sheets"):
            self.doc.wb.move_sheet(ws, step)
        self.tab.show_sheet(ws)

    def tabs_reordered(self, names: list[str]) -> None:
        if self._locked():
            self.tab.sheet_tabs.reload()
            return
        with self.tab.change(tr("Di chuyển trang tính"), whole=True, cells=False, layout="sheets"):
            self.doc.wb._sheets.sort(key=lambda s: names.index(s.title) if s.title in names else 10_000)

    def hide_sheet(self, ws: Any = None) -> None:
        ws = ws or self.ws
        if self._locked():
            return
        visible = [s for s in self.doc.wb.worksheets if s.sheet_state == "visible" and s is not ws]
        if not visible:
            self.tab.info(tr("Bảng tính phải có ít nhất một trang tính đang hiện."))
            return
        order = self.doc.wb.worksheets
        near = min(visible, key=lambda s: abs(order.index(s) - order.index(ws)))
        with self.tab.change(tr("Ẩn trang tính"), whole=True, cells=False, layout="sheets"):
            ws.sheet_state = "hidden"
        if ws is self.ws:
            self.tab.show_sheet(near)

    def unhide_sheet(self, name: str = "") -> None:
        hidden = [s.title for s in self.doc.wb.worksheets if s.sheet_state != "visible"]
        if self._locked():
            return
        if not hidden:
            self.say(tr("Không có trang tính nào đang ẩn"))
            return
        if not name:
            name, ok = QInputDialog.getItem(self.tab, tr("Hiện trang tính"), tr("Trang tính đang ẩn:"), hidden, 0, False)
            if not ok:
                return
        ws = self.doc.wb[name]
        with self.tab.change(tr("Hiện trang tính"), whole=True, cells=False, layout="sheets"):
            ws.sheet_state = "visible"
        self.tab.show_sheet(ws)

    def tab_color(self, rgb: str | None, ws: Any = None) -> None:
        ws = ws or self.ws
        if self._locked():
            return
        from openpyxl.styles.colors import Color

        with self.tab.change(tr("Màu tab"), whole=True, cells=False, layout="sheets"):
            ws.sheet_properties.tabColor = Color(rgb="FF" + rgb) if rgb else None

    def step_sheet(self, d: int) -> None:
        shown = [s for s in self.doc.wb.worksheets if s.sheet_state == "visible" or s is self.ws]
        i = shown.index(self.ws) + d
        if 0 <= i < len(shown):
            self.tab.show_sheet(shown[i])


def _move_refs(formula: str, formula_sheet: str, target: str, move: Any) -> str:
    """Formula text after some cells of sheet *target* moved (cells and ranges whose corners move alike)."""
    from minioffice.modules.sheet import formula as fx

    out, last = [], 0
    for ref, a, b in fx.references(formula):
        sheet, addr = fx.split_sheet(ref)
        if (sheet or formula_sheet) != target:
            continue
        area = fx.parse_area(addr.replace("$", ""), 1_048_576, 16_384)
        if area is None or (area[2] - area[0] > 1_000_000 or area[3] - area[1] > 16_000):
            continue
        p, q = move(area[0], area[1]), move(area[2], area[3])
        if (p, q) == (area[:2], area[2:]):
            continue
        prefix = ref[:len(ref) - len(addr)]
        if p is None and q is None:
            new = "#REF!"
        elif p is None or q is None:
            continue  # a range that is only partly deleted keeps its address
        else:
            parts = addr.split(":")
            new = prefix + ":".join(_like(t, cell) for t, cell in zip(parts, (p, q)))
        out.append(formula[last:a] + new)
        last = b
    return "".join(out) + formula[last:] if out else formula


def _like(text: str, cell: tuple[int, int]) -> str:
    """Address of *cell* with the $ signs of *text*."""
    return f"{'$' if text.startswith('$') else ''}{L(cell[1])}{'$' if '$' in text[1:] else ''}{cell[0]}"


