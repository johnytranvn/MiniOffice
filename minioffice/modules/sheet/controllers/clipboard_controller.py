"""Copy, cut, paste, fill, clear, selection commands and undo."""
from __future__ import annotations

import datetime as _dt
import html
import re
from copy import copy
from typing import Any

from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.formula.translate import Translator
from PySide6.QtCore import QMimeData
from PySide6.QtWidgets import QApplication

from minioffice.i18n import tr
from minioffice.modules.sheet import formula as fx
from minioffice.modules.sheet.controllers.base import Controller
from minioffice.modules.sheet.styles import record
from minioffice.modules.sheet.workbook_io import cell_formula, parse_input
from minioffice.modules.sheet.workspace.selection import area_text

LISTS = [["Thứ Hai", "Thứ Ba", "Thứ Tư", "Thứ Năm", "Thứ Sáu", "Thứ Bảy", "Chủ Nhật"], ["T2", "T3", "T4", "T5", "T6", "T7", "CN"],
         ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"], ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"],
         ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
         ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]]
SPECIAL = {"blanks": tr("Ô trống"), "constants": tr("Hằng số"), "formulas": tr("Công thức"), "errors": tr("Ô lỗi"),
           "comments": tr("Ô có bình luận"), "numbers": tr("Ô chứa số"), "texts": tr("Ô chứa chữ"),
           "condfmt": tr("Ô có định dạng có điều kiện"), "validation": tr("Ô có kiểm tra dữ liệu"),
           "visible": tr("Chỉ ô đang hiện"), "last": tr("Ô cuối cùng")}


def shift_formula(text: str, src: tuple[int, int], dst: tuple[int, int]) -> str:
    """A copied formula with its relative references moved."""
    from openpyxl.utils.cell import get_column_letter as L

    try:
        return Translator(text, origin=f"{L(src[1])}{src[0]}").translate_formula(f"{L(dst[1])}{dst[0]}")
    except Exception:  # noqa: BLE001 - a reference left of column A or above row 1
        return "=#REF!"


def series(values: list[Any], n: int, *, copy_only: bool = False) -> list[Any]:
    """The next *n* values after *values* (numbers, dates, names of days/months, text ending in a number)."""
    k = len(values)
    if copy_only or not values:
        return [values[i % k] for i in range(n)] if values else [None] * n
    if all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in values) and k > 1:
        slope = (values[-1] - values[0]) / (k - 1)
        out = [values[-1] + slope * (i + 1) for i in range(n)]
        return [round(v) if all(isinstance(x, int) for x in values) and float(v).is_integer() else round(v, 12) for v in out]
    if all(isinstance(v, _dt.datetime) for v in values):
        if k > 1 and all(v.day == values[0].day for v in values):   # same day of consecutive months
            months = [v.year * 12 + v.month for v in values]
            step = months[1] - months[0]
            if step and all(b - a == step for a, b in zip(months, months[1:])):
                out = []
                for i in range(n):
                    m = months[-1] + step * (i + 1) - 1
                    day = values[0].day
                    while True:
                        try:
                            out.append(values[-1].replace(year=m // 12, month=m % 12 + 1, day=day))
                            break
                        except ValueError:
                            day -= 1
                return out
        gap = values[-1] - values[-2] if k > 1 else _dt.timedelta(days=1)
        return [values[-1] + gap * (i + 1) for i in range(n)]
    if all(isinstance(v, str) for v in values):
        for names in LISTS:
            low = [x.lower() for x in names]
            if all(v.lower() in low for v in values):
                gap = low.index(values[-1].lower()) - low.index(values[-2].lower()) if k > 1 else 1
                at = low.index(values[-1].lower())
                return [names[(at + gap * (i + 1)) % len(names)] for i in range(n)]
        ms = [re.match(r"^(.*?)(\d+)$", v, re.S) for v in values]
        if all(ms) and len({m.group(1) for m in ms}) == 1:
            nums = [int(m.group(2)) for m in ms]
            gap = nums[-1] - nums[-2] if k > 1 else 1
            width = len(ms[0].group(2)) if ms[0].group(2).startswith("0") else 0
            return [f"{ms[0].group(1)}{max(0, nums[-1] + gap * (i + 1)):0{width}d}" for i in range(n)]
    return [values[i % k] for i in range(n)]


class ClipboardController(Controller):
    shared: dict[str, Any] | None = None   # shared by all spreadsheets, so cells can be pasted into another file

    def __init__(self, hub: Any) -> None:
        super().__init__(hub)
        self.painting: dict | None = None

    # ------------------------------------------------------- undo/redo
    def undo(self) -> None:
        if self.tab.undo.canUndo() and not self.tab.read_only:
            self.tab.history(back=True)

    def redo(self) -> None:
        if self.tab.undo.canRedo() and not self.tab.read_only:
            self.tab.history(back=False)

    # ------------------------------------------------------------ copy
    def _visible_rows(self, a: tuple[int, int, int, int]) -> list[int]:
        dims = self.ws.row_dimensions
        return [r for r in range(a[0], a[2] + 1) if not (r in dims and dims[r].hidden)] or [a[0]]

    def copy(self, cut: bool = False) -> bool:
        if self.hub.obj.selected:
            return self.hub.obj.copy()
        areas = self.sel.areas()
        if len(areas) > 1:
            self.tab.info(tr("Không thể sao chép nhiều vùng rời nhau cùng lúc. Hãy chọn một vùng."))
            return False
        a = self.sel.used(areas[0])
        if (a[2] - a[0] + 1) * (a[3] - a[1] + 1) > 200_000:
            self.tab.info(tr("Vùng chọn quá lớn (tối đa 200.000 ô cho thao tác này)."))
            return False
        filtered = self.hub.data.any_filter()
        rows = self._visible_rows(a) if filtered else list(range(a[0], a[2] + 1))
        cols = list(range(a[1], a[3] + 1))
        cells, lines = {}, []
        for i, r in enumerate(rows):
            line = []
            for j, c in enumerate(cols):
                cell = self.ws._cells.get((r, c))
                if cell is not None:
                    merged = isinstance(cell, MergedCell)
                    cells[(i, j)] = (None if merged else cell.value, record(cell), (r, c), self.doc.value(self.ws, r, c))
                line.append(self.model.display(r, c).replace("\t", " ").replace("\n", " "))
            lines.append("\t".join(line))
        text = "\n".join(lines)
        merges = [(m.min_row - a[0], m.min_col - a[1], m.max_row - a[0], m.max_col - a[1]) for m in self.ws.merged_cells.ranges
                  if a[0] <= m.min_row and m.max_row <= a[2] and a[1] <= m.min_col and m.max_col <= a[3]] if not filtered else []
        ClipboardController.shared = {"tab": self.tab, "ws": self.ws, "area": a, "size": (len(rows), len(cols)), "cells": cells, "text": text,
                                      "cut": cut, "merges": merges, "wb": self.doc.wb,
                                      "widths": [self.tab.metrics().col_width(c) for c in cols]}
        mime = QMimeData()
        mime.setText(text)
        if len(rows) * len(cols) <= 5000:
            mime.setHtml(self._html(rows, cols))
        QApplication.clipboard().setMimeData(mime)
        self.tab.workspace.refresh()
        self.say(tr("Đã sao chép {v}", v=area_text(a)))
        return True

    def _html(self, rows: list[int], cols: list[int]) -> str:
        out = ["<table>"]
        for r in rows:
            out.append("<tr>")
            for c in cols:
                st = self.model.look(r, c)
                css = "".join((f"color:{st.color.name()};" if st.color else "", f"background:{st.fill.name()};" if st.fill else "",
                               "font-weight:bold;" if st.bold else "", "font-style:italic;" if st.italic else ""))
                out.append(f'<td style="{css}">{html.escape(self.model.display(r, c))}</td>')
            out.append("</tr>")
        return "".join(out) + "</table>"

    def cut(self) -> None:
        if self.hub.obj.selected:
            if self.hub.obj.copy():
                self.hub.obj.delete()
            return
        if self.tab.read_only:
            self.copy()
            return
        self.copy(cut=True)

    def marked(self) -> list[tuple[int, int, int, int]]:
        c = ClipboardController.shared
        return [c["area"]] if c and "area" in c and c["ws"] is self.ws else []

    def cancel(self) -> None:
        c = ClipboardController.shared
        if c and c.get("tab") is self.tab:
            ClipboardController.shared = None
        self.painting = None
        self.tab.commands.action("home.painter").setChecked(False)
        self.tab.arrows = []
        self.tab.workspace.refresh()

    # ----------------------------------------------------------- paste
    def _clip(self) -> dict | None:
        """The copied cells, unless something else has been copied since."""
        c = ClipboardController.shared
        return c if c and c["text"] == QApplication.clipboard().text() else None

    def paste(self, mode: str = "all", op: str = "", transpose: bool = False, skip_blanks: bool = False) -> bool:
        mime = QApplication.clipboard().mimeData() or QMimeData()   # an empty clipboard may have no data object
        clip = ClipboardController.shared
        if clip and "object" in clip and mime.hasImage():
            return self.hub.obj.paste(clip)
        if mime.hasImage() and not mime.hasText():
            return self.hub.ins.image_from_clipboard()
        clip = self._clip()
        if clip is None:
            return self.paste_text(QApplication.clipboard().text(), transpose)
        rows, cols = clip["size"]
        if transpose:
            rows, cols = cols, rows
        a = self.sel.used(self.sel.bounds())
        r0, c0 = a[0], a[1]
        tall, wide = a[2] - a[0] + 1, a[3] - a[1] + 1
        reps_r = tall // rows if tall % rows == 0 and tall >= rows else 1
        reps_c = wide // cols if wide % cols == 0 and wide >= cols else 1
        if rows * cols * reps_r * reps_c > 200_000:
            self.tab.info(tr("Dữ liệu dán quá lớn."))
            return False
        if mode == "widths":
            self.hub.cells.set_widths({c0 + j: w for j, w in enumerate(clip["widths"])}, tr("Dán độ rộng cột"))
            return True
        same_wb = clip["wb"] is self.doc.wb
        items, recs = [], {}
        for br in range(reps_r):
            for bc in range(reps_c):
                for i in range(rows):
                    for j in range(cols):
                        src = clip["cells"].get((j, i) if transpose else (i, j))
                        dst = (r0 + br * rows + i, c0 + bc * cols + j)
                        if src is None:
                            if not skip_blanks and mode in ("all", "formulas", "values", "noborder") and not op:
                                items.append((*dst, None))
                                if mode in ("all", "noborder"):
                                    recs[dst] = copy(self.ws.parent._cell_styles[0])
                            continue
                        value, style, origin, shown = src
                        if value is None and skip_blanks:
                            continue
                        new = value
                        if mode in ("values", "values_fmt"):
                            new = str(shown) if isinstance(shown, fx.XlError) else shown
                        elif cell_formula(value) and not clip["cut"]:
                            new = shift_formula(value, origin, dst)
                        if op:
                            new = self._combine(self.model.ws._cells.get(dst), shown, op)
                        if mode != "formats":
                            items.append((*dst, new))
                        if mode in ("all", "formats", "noborder", "values_fmt"):
                            rec = style if same_wb else self._import_style(clip["ws"], style)
                            if mode == "noborder":
                                rec = copy(rec)
                                rec.borderId = 0
                            if mode == "values_fmt":
                                keep = self.ws._cells.get(dst)
                                base = record(keep) if keep is not None else copy(self.ws.parent._cell_styles[0])
                                base.numFmtId = rec.numFmtId
                                rec = base
                            recs[dst] = rec
        moved = clip["cut"] and mode == "all" and same_wb and not transpose
        area = clip["area"]
        if moved:
            follow = lambda f, home, now: fx.move_references(f, home, now, clip["ws"].title, area, self.ws.title, r0 - area[0], c0 - area[1])  # noqa: E731
            items = [(r, c, follow(v, clip["ws"].title, self.ws.title) if cell_formula(v) else v) for r, c, v in items]
        und = self.tab.undo
        und.beginMacro(tr("Dán"))
        try:
            if clip["cut"] and mode == "all":
                src_tab = clip["tab"]
                old = [(r, c, None) for r in range(area[0], area[2] + 1) for c in range(area[1], area[3] + 1) if (r, c) in clip["ws"]._cells]
                targets = {(r, c) for r, c, _v in items} if clip["ws"] is self.ws else set()
                default = copy(clip["wb"]._cell_styles[0])
                src_tab.model_of(clip["ws"]).set_values([x for x in old if x[:2] not in targets], tr("Cắt"),
                                                        {x[:2]: default for x in old if x[:2] not in targets})
            if mode == "formats":
                self.model.apply_style(list(recs), lambda cell: setattr(cell, "_style", copy(recs[(cell.row, cell.column)])), tr("Dán định dạng"))
                ok = True
            else:
                ok = self.model.set_values(items, tr("Dán"), recs)
            if ok and moved:
                done = {(self.ws.title, r, c) for r, c, _v in items}
                others: dict[str, tuple[Any, list]] = {}
                for ws, cell in self.doc.all_formula_cells():
                    if (ws.title, cell.row, cell.column) not in done:
                        new = follow(cell.value, ws.title, ws.title)
                        if new != cell.value:
                            others.setdefault(ws.title, (ws, []))[1].append((cell.row, cell.column, new))
                for ws, cells in others.values():
                    self.tab.model_of(ws).set_values(cells, tr("Dán"))
            if ok and clip["merges"] and mode in ("all", "noborder") and not transpose:
                with self.tab.change(tr("Dán")):
                    for br in range(reps_r):
                        for bc in range(reps_c):
                            for m in clip["merges"]:
                                y, x = r0 + br * rows, c0 + bc * cols
                                self.hub.cells.unmerge_area((y + m[0], x + m[1], y + m[2], x + m[3]))
                                self.doc.merge(self.ws, y + m[0], x + m[1], y + m[2], x + m[3])
        finally:
            und.endMacro()
        if clip["cut"]:
            ClipboardController.shared = None
        self.sel.select((r0, c0, r0 + rows * reps_r - 1, c0 + cols * reps_c - 1), scroll=False)
        return ok

    def _combine(self, cell: Any, value: Any, op: str) -> Any:
        old = self.doc.value(self.ws, cell.row, cell.column) if cell is not None else 0
        num = lambda v: float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else (0.0 if v in (None, "") else None)  # noqa: E731
        a, b = num(old), num(value)
        if a is None or b is None:
            return cell.value if cell is not None else None
        if op == "div" and b == 0:
            return "=1/0"
        out = {"add": a + b, "sub": a - b, "mul": a * b, "div": a / b if b else 0}[op]
        return int(out) if float(out).is_integer() and abs(out) < 1e15 else out

    def _import_style(self, ws: Any, rec: Any) -> Any:
        """A style record of another workbook, registered in this one."""
        src, dst = Cell(ws, row=1, column=1), Cell(self.ws, row=1, column=1)
        src._style = copy(rec)
        for k in ("font", "fill", "border", "alignment", "protection", "number_format"):
            setattr(dst, k, copy(getattr(src, k)))
        return record(dst)

    def paste_text(self, text: str, transpose: bool = False) -> bool:
        if not text:
            return False
        rows = [line.rstrip("\r").split("\t") for line in text.rstrip("\r\n").split("\n")]
        if transpose:
            w = max(map(len, rows))
            rows = [[r[i] if i < len(r) else "" for r in rows] for i in range(w)]
        if sum(map(len, rows)) > 200_000:
            self.tab.info(tr("Dữ liệu dán quá lớn."))
            return False
        a = self.sel.bounds()
        items = [(a[0] + i, a[1] + j, parse_input(v)) for i, line in enumerate(rows) for j, v in enumerate(line)]
        if len(items) == 1 and self.sel.kind() == "range":
            items = [(r, c, items[0][2]) for r, c in self.sel.cells()]
        ok = self.model.set_values(items, tr("Dán"))
        if ok:
            self.sel.select((a[0], a[1], max(i[0] for i in items), max(i[1] for i in items)), scroll=False)
        return ok

    def paste_values(self) -> None:
        self.paste("values")

    def paste_formulas(self) -> None:
        self.paste("formulas")

    def paste_formats(self) -> None:
        self.paste("formats")

    def paste_transpose(self) -> None:
        self.paste(transpose=True)

    def paste_link(self) -> None:
        """Formulas that point at the copied cells."""
        from openpyxl.utils.cell import get_column_letter as L

        from minioffice.modules.sheet.objects import quote

        clip = self._clip()
        if clip is None or clip["wb"] is not self.doc.wb:
            self.tab.info(tr("Hãy sao chép các ô trong bảng tính này trước."))
            return
        r0, c0 = self.sel.current()
        prefix = "" if clip["ws"] is self.ws else quote(clip["ws"].title) + "!"
        self.model.set_values([(r0 + i, c0 + j, f"={prefix}{L(o[1])}{o[0]}") for (i, j), (_v, _s, o, _d) in clip["cells"].items()], tr("Dán liên kết"))

    def paste_special(self) -> None:
        from minioffice.modules.sheet.dialogs.edit_dialogs import PasteSpecialDialog

        dlg = PasteSpecialDialog(self._clip() is not None, self.tab)
        if self.tab.run(dlg):
            v = dlg.values()
            if v["mode"] == "link":
                self.paste_link()
            else:
                self.paste(**v)

    # --------------------------------------------------- format painter
    def painter(self, on: bool) -> None:
        self.painting = None
        if on:
            a = self.sel.used(self.sel.bounds())
            self.painting = {"size": (a[2] - a[0] + 1, a[3] - a[1] + 1),
                             "recs": {(r - a[0], c - a[1]): record(self.ws.cell(r, c)) for r in range(a[0], min(a[2], a[0] + 200) + 1)
                                      for c in range(a[1], min(a[3], a[1] + 100) + 1)}}
            self.say(tr("Bôi vùng cần áp dụng định dạng (Esc để hủy)"))

    def apply_painter(self) -> None:
        """Called after a mouse selection while the painter is on."""
        if self.painting is None:
            return
        h, w = self.painting["size"]
        recs, a = self.painting["recs"], self.sel.bounds()
        self.painting = None
        self.tab.commands.action("home.painter").setChecked(False)
        area = (a[0], a[1], a[0] + h - 1, a[1] + w - 1) if self.sel.kind() == "cell" else self.sel.used(a)
        cells = [(r, c) for r in range(area[0], area[2] + 1) for c in range(area[1], area[3] + 1)]
        self.model.apply_style(cells, lambda cell: setattr(cell, "_style", copy(recs[((cell.row - area[0]) % h, (cell.column - area[1]) % w)])),
                               tr("Sao chép định dạng"))

    # ----------------------------------------------------------- clear
    def clear_contents(self) -> None:
        cells = [(r, c, None) for a in map(self.sel.used, self.sel.areas()) for (r, c) in self._filled(a)]
        if cells:
            self.model.set_values(cells, tr("Xóa nội dung"))

    def _filled(self, a: tuple[int, int, int, int]) -> list[tuple[int, int]]:
        size = (a[2] - a[0] + 1) * (a[3] - a[1] + 1)
        if size > 5000:
            return [k for k in self.ws._cells if a[0] <= k[0] <= a[2] and a[1] <= k[1] <= a[3]]
        return [(r, c) for r in range(a[0], a[2] + 1) for c in range(a[1], a[3] + 1) if (r, c) in self.ws._cells]

    def clear_formats(self) -> None:
        self.hub.fmt.apply(lambda cell: setattr(cell, "_style", copy(self.ws.parent._cell_styles[0])), tr("Xóa định dạng"))

    def clear_all(self) -> None:
        self.tab.undo.beginMacro(tr("Xóa tất cả"))
        try:
            self.clear_contents()
            self.clear_formats()
            self.clear_comments()
            self.clear_links()
        finally:
            self.tab.undo.endMacro()

    def clear_comments(self) -> None:
        cells = [k for a in self.sel.areas() for k in self._filled(a) if getattr(self.ws._cells[k], "comment", None) is not None]
        if cells and self.tab.may_change():
            with self.tab.change(tr("Xóa bình luận"), layout=False):
                for k in cells:
                    self.ws._cells[k].comment = None

    def clear_links(self) -> None:
        cells = [k for a in self.sel.areas() for k in self._filled(a) if getattr(self.ws._cells[k], "hyperlink", None) is not None]
        if cells and self.tab.may_change():
            with self.tab.change(tr("Xóa liên kết"), layout=False):
                for k in cells:
                    self.ws._cells[k]._hyperlink = None

    # ------------------------------------------------------------ fill
    def fill_down(self) -> None:
        self._fill_edge("down")

    def fill_right(self) -> None:
        self._fill_edge("right")

    def fill_up(self) -> None:
        self._fill_edge("up")

    def fill_left(self) -> None:
        self._fill_edge("left")

    def _fill_edge(self, where: str) -> None:
        r1, c1, r2, c2 = self.sel.used(self.sel.bounds())
        if where == "down" and r1 == r2 and r1 > 1:
            r1 -= 1
        if where == "right" and c1 == c2 and c1 > 1:
            c1 -= 1
        src = {"down": (r1, c1, r1, c2), "right": (r1, c1, r2, c1), "up": (r2, c1, r2, c2), "left": (r1, c2, r2, c2)}[where]
        self.fill_to(src, (r1, c1, r2, c2), copy_only=True, keep_selection=True)

    def fill_series(self) -> None:
        """Continue the series that starts at the top (or left) of the selection."""
        r1, c1, r2, c2 = self.sel.used(self.sel.bounds())
        vertical = r2 - r1 >= c2 - c1
        filled = 0
        for i in range((r2 - r1 if vertical else c2 - c1) + 1):
            cells = [(r1 + i, c) for c in range(c1, c2 + 1)] if vertical else [(r, c1 + i) for r in range(r1, r2 + 1)]
            if not any(self.ws._cells.get(k) is not None and self.ws._cells[k].value not in (None, "") for k in cells):
                break
            filled += 1
        if not filled:
            return
        src = (r1, c1, r1 + filled - 1, c2) if vertical else (r1, c1, r2, c1 + filled - 1)
        if filled == 1 and all(isinstance(self.doc.raw(self.ws, r, c), (int, float)) for r in range(src[0], src[2] + 1) for c in range(src[1], src[3] + 1)):
            items = [(r1 + i, c, self.doc.raw(self.ws, r1, c) + i) for c in range(c1, c2 + 1) for i in range(1, r2 - r1 + 1)] if vertical else \
                [(r, c1 + i, self.doc.raw(self.ws, r, c1) + i) for r in range(r1, r2 + 1) for i in range(1, c2 - c1 + 1)]
            self.model.set_values(items, tr("Điền chuỗi"))
            return
        self.fill_to(src, (r1, c1, r2, c2))

    def fill_to(self, src: tuple[int, int, int, int], dst: tuple[int, int, int, int], copy_only: bool = False, keep_selection: bool = False) -> None:
        """Extend the block *src* over *dst* (which contains it), continuing series line by line."""
        ws = self.ws
        vertical = dst[0] < src[0] or dst[2] > src[2]
        items, recs = [], {}
        lines = range(src[1], src[3] + 1) if vertical else range(src[0], src[2] + 1)
        lo, hi = (src[0], src[2]) if vertical else (src[1], src[3])
        before, after = ((src[0] - dst[0]), (dst[2] - src[2])) if vertical else ((src[1] - dst[1]), (dst[3] - src[3]))
        k = hi - lo + 1
        for line in lines:
            at = (lambda i: (i, line)) if vertical else (lambda i: (line, i))  # noqa: B023
            cells = [ws._cells.get(at(i)) for i in range(lo, hi + 1)]
            raw = [None if x is None or isinstance(x, MergedCell) else x.value for x in cells]
            for count, direction in ((after, 1), (before, -1)):
                if not count:
                    continue
                vals = raw if direction > 0 else raw[::-1]
                has_formula = any(cell_formula(v) for v in vals)
                new = [None] * count if has_formula else series(vals, count, copy_only=copy_only)
                for i in range(count):
                    pos = hi + 1 + i if direction > 0 else lo - 1 - i
                    j = i % k if direction > 0 else k - 1 - i % k
                    v = new[i]
                    if has_formula:
                        v = raw[j]
                        if cell_formula(v):
                            v = shift_formula(v, at(lo + j), at(pos))
                    items.append((*at(pos), v))
                    if cells[j] is not None:
                        recs[at(pos)] = record(cells[j])
        if self.model.set_values(items, tr("Điền"), recs) and not keep_selection:
            self.sel.select(dst, scroll=False)

    def fill_auto(self) -> None:
        """Double click on the fill handle: fill down as far as the neighbouring column goes."""
        a = self.sel.bounds()
        for c in (a[1] - 1, a[3] + 1):
            r = a[2]
            while c >= 1 and self.ws._cells.get((r + 1, c)) is not None and self.ws._cells[(r + 1, c)].value not in (None, ""):
                r += 1
            if r > a[2]:
                self.fill_to(a, (a[0], a[1], r, a[3]))
                return

    def fill_selection(self, text: str) -> None:
        """Ctrl+Enter: the same entry in every selected cell."""
        value = parse_input(text)
        r0, c0 = self.sel.current()
        self.model.set_values([(r, c, shift_formula(value, (r0, c0), (r, c)) if cell_formula(value) else value) for r, c in self.sel.cells()], tr("Điền"))

    def insert_now(self, time: bool = False) -> None:
        now = _dt.datetime.now().replace(microsecond=0)
        r, c = self.sel.current()
        cell = Cell(self.ws, row=1, column=1)
        cell._style = record(self.ws.cell(r, c))
        cell.number_format = "hh:mm" if time else "dd/mm/yyyy"
        value = now.time().replace(second=0) if time else now.replace(hour=0, minute=0, second=0)
        self.model.set_values([(r, c, value)], tr("Chèn ngày giờ"), {(r, c): cell._style})

    # ------------------------------------------------------- selecting
    def select_all(self) -> None:
        """The region around the cell first, then the whole sheet."""
        region = self.sel.region()
        whole = (1, 1, self.model.rowCount(), self.model.columnCount())
        self.sel.select(region if self.sel.bounds() != region and region[:2] != region[2:] else whole, self.sel.current(), scroll=False)

    def goto(self) -> None:
        from minioffice.modules.sheet.dialogs.edit_dialogs import GotoDialog

        dlg = GotoDialog(self.doc.names(), area_text(self.sel.bounds()), self.tab)
        if self.tab.run(dlg):
            if dlg.special:
                self.select_special()
            elif not self.hub.fml.goto_text(dlg.target()):
                self.tab.info(tr("Không hiểu địa chỉ \"{v}\".", v=dlg.target()))

    def select_special(self, kind: str = "") -> int:
        """Select the cells of one kind within the selection (or the used range); returns how many."""
        if not kind:
            from minioffice.modules.sheet.dialogs.edit_dialogs import ChoiceDialog

            dlg = ChoiceDialog(tr("Chọn đặc biệt"), SPECIAL, self.tab)
            if not self.tab.run(dlg):
                return 0
            kind = dlg.value()
        ws = self.ws
        a = (1, 1, ws.max_row, ws.max_column) if self.sel.kind() == "cell" else self.sel.used(self.sel.bounds())
        rows, cols = ws.row_dimensions, ws.column_dimensions
        from openpyxl.utils.cell import get_column_letter as L

        hidden_c = {c for c in range(a[1], a[3] + 1) if L(c) in cols and cols[L(c)].hidden}

        def match(r: int, c: int) -> bool:
            cell = ws._cells.get((r, c))
            v = cell.value if cell is not None else None
            if kind == "blanks":
                return v in (None, "")
            if kind == "visible":
                return not (r in rows and rows[r].hidden) and c not in hidden_c
            if cell is None:
                return False
            is_f = bool(cell_formula(v))
            return {"constants": v not in (None, "") and not is_f, "formulas": is_f,
                    "errors": isinstance(self.doc.value(ws, r, c), fx.XlError), "comments": getattr(cell, "comment", None) is not None,
                    "numbers": isinstance(v, (int, float)) and not isinstance(v, bool), "texts": isinstance(v, str) and v != "" and not is_f}[kind]

        if kind == "last":
            found = [(ws.max_row, ws.max_column)]
        elif kind in ("condfmt", "validation"):
            ranges = [x for f in ws.conditional_formatting for x in f.sqref.ranges] if kind == "condfmt" else \
                [x for d in ws.data_validations.dataValidation for x in d.sqref.ranges]
            areas = [(x.min_row, x.min_col, x.max_row, x.max_col) for x in ranges]
            if not areas:
                self.say(tr("Không có ô nào phù hợp"))
                return 0
            self.sel.select_many(areas)
            return len(areas)
        else:
            if (a[2] - a[0] + 1) * (a[3] - a[1] + 1) > 200_000:
                self.tab.info(tr("Vùng chọn quá lớn (tối đa 200.000 ô cho thao tác này)."))
                return 0
            found = [(r, c) for r in range(a[0], a[2] + 1) for c in range(a[1], a[3] + 1) if match(r, c)]
        if not found:
            self.say(tr("Không có ô nào phù hợp"))
            return 0
        areas = runs(found)
        if len(areas) > 3000:
            self.tab.info(tr("Có quá nhiều vùng rời nhau để chọn cùng lúc."))
            return 0
        self.sel.select_many(areas)
        self.say(tr("Đã chọn {n} ô", n=len(found)))
        return len(found)


def runs(cells: list[tuple[int, int]]) -> list[tuple[int, int, int, int]]:
    """Join cells into rectangles: runs in a row, then equal runs in consecutive rows."""
    by_row: dict[int, list[int]] = {}
    for r, c in cells:
        by_row.setdefault(r, []).append(c)
    open_: dict[tuple[int, int], list[int]] = {}
    out = []
    for r in sorted(by_row):
        spans = []
        for c in sorted(by_row[r]):
            if spans and spans[-1][1] == c - 1:
                spans[-1][1] = c
            else:
                spans.append([c, c])
        now = {}
        for a, b in spans:
            top = open_.pop((a, b), None)
            now[(a, b)] = [top[0], r] if top and top[1] == r - 1 else [r, r]
            if top and top[1] != r - 1:
                out.append((top[0], a, top[1], b))
        out += [(t, a, e, b) for (a, b), (t, e) in open_.items()]
        open_ = now
    return out + [(t, a, e, b) for (a, b), (t, e) in open_.items()]


__all__ = ["ClipboardController", "runs", "series", "shift_formula"]
