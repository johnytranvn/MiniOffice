"""Fonts, colours, borders, alignment, number formats, cell styles and conditional formats."""
from __future__ import annotations

from copy import copy
from typing import Any, Callable

from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.styles.colors import Color
from openpyxl.utils.cell import get_column_letter

from minioffice.i18n import tr
from minioffice.modules.sheet import condfmt, numfmt, styles
from minioffice.modules.sheet.controllers.base import Controller
from minioffice.modules.sheet.model import with_alignment, with_fill, with_font

SIZES = (6, 8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72)
BORDERS = {"all": tr("Tất cả đường viền"), "outside": tr("Viền ngoài"), "thick": tr("Viền ngoài dày"), "inside": tr("Viền trong"),
           "top": tr("Viền trên"), "bottom": tr("Viền dưới"), "left": tr("Viền trái"), "right": tr("Viền phải"),
           "horizontal": tr("Viền ngang bên trong"), "vertical": tr("Viền dọc bên trong"),
           "topbottom": tr("Viền trên và dưới"), "double": tr("Viền đôi dưới"), "none": tr("Không viền")}


class FormatController(Controller):
    def __init__(self, hub: Any) -> None:
        super().__init__(hub)
        self.font_rgb, self.fill_rgb = "C00000", "FFFF00"
        self.line_style, self.line_rgb, self.last_border = "thin", "000000", "all"

    def current(self) -> styles.CellStyle:
        return self.model.base_style(*self.sel.current())

    def apply(self, fn: Callable[[Any], None], text: str) -> None:
        """Apply *fn* to the selected cells; whole columns also change the style of their empty cells."""
        columns: tuple[int, ...] = ()
        for a in self.sel.areas():
            if self.sel.is_full_cols(a) and not self.sel.is_full_rows(a):
                columns += tuple(range(a[1], a[3] + 1))
        cells = self.sel.cells()
        if self.sel.kind() in ("cols", "all"):
            cells = [k for k in cells if k in self.ws._cells]
        if cells or columns:
            self.model.apply_style(cells, fn, text, columns)
            self.tab.sync_format()

    # ------------------------------------------------------------ font
    def _font(self, text: str, **kw: Any) -> None:
        self.apply(lambda c: with_font(c, **kw), text)

    def family(self, name: str) -> None:
        self._font(tr("Phông chữ"), name=name, scheme=None)

    def size(self, value: Any) -> None:
        try:
            pt = float(str(value).replace(",", "."))
        except ValueError:
            return
        if 1 <= pt <= 409:
            self._font(tr("Cỡ chữ"), sz=pt)

    def font_up(self) -> None:
        self.size(next((s for s in SIZES if s > self.current().size), min(409, self.current().size + 10)))

    def font_down(self) -> None:
        self.size(next((s for s in reversed(SIZES) if s < self.current().size), max(1, self.current().size - 1)))

    def bold(self, _on: bool = False) -> None:
        self._font(tr("In đậm"), b=not self.current().bold)

    def italic(self, _on: bool = False) -> None:
        self._font(tr("In nghiêng"), i=not self.current().italic)

    def underline(self, _on: bool = False) -> None:
        self._font(tr("Gạch chân"), u=None if self.current().underline == "single" else "single")

    def double_underline(self, _on: bool = False) -> None:
        self._font(tr("Gạch chân đôi"), u=None if self.current().underline == "double" else "double")

    def strike(self, _on: bool = False) -> None:
        self._font(tr("Gạch ngang"), strike=not self.current().strike)

    def font_color(self, rgb: str | None) -> None:
        """*rgb* is RRGGBB; None is automatic."""
        if rgb:
            self.font_rgb = rgb
        self._font(tr("Màu chữ"), color=Color(rgb="FF" + rgb) if rgb else None)

    def font_color_last(self) -> None:
        self.font_color(self.font_rgb)

    def fill_color(self, rgb: str | None) -> None:
        if rgb:
            self.fill_rgb = rgb
        self.apply(lambda c: with_fill(c, rgb), tr("Màu nền"))

    def fill_color_last(self) -> None:
        self.fill_color(self.fill_rgb)

    # --------------------------------------------------------- borders
    def border_last(self) -> None:
        self.border(self.last_border)

    def set_line(self, style: str | None = None, rgb: str | None = None) -> None:
        self.line_style, self.line_rgb = style or self.line_style, rgb or self.line_rgb

    def border(self, kind: str) -> None:
        """Draw borders around/inside each selected block with the current line style and colour."""
        if kind != "none":
            self.last_border = kind
        side = Side(style=self.line_style, color="FF" + self.line_rgb)
        areas = [self.sel.used(a) for a in self.sel.areas()]
        edits: dict[tuple[int, int], dict[str, Any]] = {}

        def put(r: int, c: int, name: str, s: Any) -> None:
            if r >= 1 and c >= 1:
                edits.setdefault((r, c), {})[name] = s

        for r1, c1, r2, c2 in areas:
            if (r2 - r1 + 1) * (c2 - c1 + 1) > 200_000:
                self.tab.info(tr("Vùng chọn quá lớn (tối đa 200.000 ô cho thao tác này)."))
                return
            outer = Side(style="medium", color="FF" + self.line_rgb) if kind == "thick" else side
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    if kind == "none":
                        for n in ("left", "right", "top", "bottom"):
                            put(r, c, n, None)
                        continue
                    if kind in ("all", "outside", "thick", "left") and c == c1:
                        put(r, c, "left", outer)
                    if kind in ("all", "outside", "thick", "right") and c == c2:
                        put(r, c, "right", outer)
                    if kind in ("all", "outside", "thick", "top", "topbottom") and r == r1:
                        put(r, c, "top", outer)
                    if kind in ("all", "outside", "thick", "bottom", "topbottom", "double") and r == r2:
                        put(r, c, "bottom", Side(style="double", color="FF" + self.line_rgb) if kind == "double" else outer)
                    if kind in ("all", "inside", "vertical") and c < c2:
                        put(r, c, "right", side)
                    if kind in ("all", "inside", "vertical") and c > c1:
                        put(r, c, "left", side)
                    if kind in ("all", "inside", "horizontal") and r < r2:
                        put(r, c, "bottom", side)
                    if kind in ("all", "inside", "horizontal") and r > r1:
                        put(r, c, "top", side)
            if kind == "none":  # lines stored on the neighbouring cells of the block
                for c in range(c1, c2 + 1):
                    for r, n in ((r1 - 1, "bottom"), (r2 + 1, "top")):
                        if (r, c) in self.ws._cells:
                            put(r, c, n, None)
                for r in range(r1, r2 + 1):
                    for c, n in ((c1 - 1, "right"), (c2 + 1, "left")):
                        if (r, c) in self.ws._cells:
                            put(r, c, n, None)

        def fn(cell: Any) -> None:
            b = copy(cell.border)
            for name, s in edits[(cell.row, cell.column)].items():
                setattr(b, name, s or Side())
            cell.border = b

        if edits:
            self.model.apply_style(list(edits), fn, tr("Đường viền"))

    # ------------------------------------------------------- alignment
    def align(self, h: str | None = None, v: str | None = None) -> None:
        st = self.current()
        if h is not None:
            self.apply(lambda c: with_alignment(c, horizontal=None if st.h == h else h), tr("Căn lề"))
        if v is not None:
            self.apply(lambda c: with_alignment(c, vertical=v), tr("Căn lề"))

    def align_left(self, _on: bool = False) -> None:
        self.align("left")

    def align_center(self, _on: bool = False) -> None:
        self.align("center")

    def align_right(self, _on: bool = False) -> None:
        self.align("right")

    def align_top(self, _on: bool = False) -> None:
        self.align(v="top")

    def align_middle(self, _on: bool = False) -> None:
        self.align(v="center")

    def align_bottom(self, _on: bool = False) -> None:
        self.align(v="bottom")

    def wrap(self, _on: bool = False) -> None:
        on = not self.current().wrap
        self.apply(lambda c: with_alignment(c, wrap_text=on or None), tr("Xuống dòng tự động"))

    def rotate(self, degrees: int) -> None:
        """0-90 up, 91-180 down (as stored in the file), 255 stacked."""
        self.apply(lambda c: with_alignment(c, textRotation=degrees), tr("Hướng chữ"))

    def indent_more(self) -> None:
        self._indent(1)

    def indent_less(self) -> None:
        self._indent(-1)

    def _indent(self, d: int) -> None:
        def fn(c: Any) -> None:
            n = max(0, min(15, int(c.alignment.indent or 0) + d))
            h = c.alignment.horizontal
            with_alignment(c, indent=n, horizontal="left" if h in (None, "general", "center") and n else h)

        self.apply(fn, tr("Thụt lề"))

    # --------------------------------------------------- number format
    def number_format(self, key_or_code: str) -> None:
        code = styles.NUMBER_FORMATS[key_or_code][1] if key_or_code in styles.NUMBER_FORMATS else key_or_code
        self.apply(lambda c: setattr(c, "number_format", code), tr("Định dạng số"))

    def decimals_more(self) -> None:
        self._decimals(1)

    def decimals_less(self) -> None:
        self._decimals(-1)

    def _decimals(self, d: int) -> None:
        def fn(c: Any) -> None:
            sample = self.doc.value(self.ws, c.row, c.column) if hasattr(c, "row") else None
            c.number_format = numfmt.change_decimals(c.number_format, d, sample)

        self.apply(fn, tr("Số chữ số lẻ"))

    # ---------------------------------------------------------- styles
    def cell_style(self, key: str) -> None:
        _label, color, fill, extra = styles.CELL_STYLES[key]
        if key == "normal":
            self.apply(lambda c: setattr(c, "_style", copy(self.ws.parent._cell_styles[0])), tr("Kiểu ô"))
            return

        def side(spec: tuple[str, str] | None) -> Side:
            return Side(style=spec[0], color="FF" + spec[1]) if spec else Side()

        def fn(c: Any) -> None:
            f = copy(c.font)
            c.font = Font(name=f.name, sz=extra.get("size", 11), b=extra.get("bold", False), color=Color(rgb="FF" + color) if color else None)
            c.fill = PatternFill("solid", fgColor="FF" + fill, bgColor="FF" + fill) if fill else PatternFill(fill_type=None)
            box = extra.get("border")
            c.border = Border(left=side(box), right=side(box), top=side(extra.get("top", box)), bottom=side(extra.get("bottom", box)))

        self.apply(fn, tr("Kiểu ô"))

    def table_style(self, name: str) -> None:
        t = self.model.table_at(*self.sel.current())
        if t is None:
            self.tab.info(tr("Hãy chọn một ô trong bảng (Trang đầu → Định dạng thành bảng để tạo bảng)."))
            return
        self.hub.ins.table_option("style", name)

    def format_cells(self, page: int = 0) -> None:
        from minioffice.modules.sheet.dialogs.format_cells import FormatCellsDialog

        dlg = FormatCellsDialog(self.current(), self.doc.value(self.ws, *self.sel.current()), page, self.tab)
        if not self.tab.run(dlg):
            return
        fn = dlg.changes()
        und = self.tab.undo
        und.beginMacro(tr("Định dạng ô"))
        try:
            if fn is not None:
                self.apply(fn, tr("Định dạng ô"))
            keep = (self.line_style, self.line_rgb)
            for kind, style, rgb in dlg.borders():
                self.line_style, self.line_rgb = style, rgb
                self.border(kind)
            self.line_style, self.line_rgb = keep
        finally:
            und.endMacro()

    # ----------------------------------------------------- conditional
    def add_rule(self, kind: str, args: list[str] | None = None, look: str = "red") -> None:
        if not self.tab.may_change():
            return
        areas = [self.sel.used(a) for a in self.sel.areas()]
        L = get_column_letter
        ref = " ".join(f"{L(a[1])}{a[0]}:{L(a[3])}{a[2]}" for a in areas)
        rule = condfmt.make_rule(kind, args or [], look, f"{L(areas[0][1])}{areas[0][0]}")
        with self.tab.change(tr("Định dạng có điều kiện"), layout=False, cells=False):
            for cf in self.ws.conditional_formatting:  # the newest rule comes first
                for r in cf.rules:
                    r.priority = (r.priority or 0) + 1
            self.ws.conditional_formatting.add(ref, rule)
            rule.priority = 1
        self.model.rules = condfmt.ConditionalFormats(self.doc, self.ws)
        self.model.refresh_all()

    def rule_dialog(self, kind: str) -> None:
        from minioffice.modules.sheet.dialogs.edit_dialogs import RuleDialog

        dlg = RuleDialog(kind, self.tab)
        if self.tab.run(dlg):
            self.add_rule(dlg.kind(), dlg.args(), dlg.look())

    def clear_rules(self, whole_sheet: bool = False) -> None:
        from openpyxl.formatting.formatting import ConditionalFormattingList

        if not self.tab.may_change():
            return
        areas = [self.sel.used(a) for a in self.sel.areas()]
        with self.tab.change(tr("Xóa quy tắc"), layout=False, cells=False):
            old = list(self.ws.conditional_formatting)
            self.ws.conditional_formatting = ConditionalFormattingList()
            for cf in old:
                hit = any(x.min_row <= a[2] and x.max_row >= a[0] and x.min_col <= a[3] and x.max_col >= a[1] for x in cf.sqref.ranges for a in areas)
                if not whole_sheet and not hit:
                    for r in cf.rules:
                        self.ws.conditional_formatting.add(str(cf.sqref), r)
        self.reload_rules()

    def reload_rules(self) -> None:
        self.model.rules = condfmt.ConditionalFormats(self.doc, self.ws)
        self.model.refresh_all()

    def manage_rules(self) -> None:
        from minioffice.modules.sheet.dialogs.edit_dialogs import RulesDialog

        rows = [(str(cf.sqref), condfmt.describe(r), (cf, r)) for cf in self.ws.conditional_formatting for r in cf.rules]
        dlg = RulesDialog(rows, self.tab)
        if self.tab.run(dlg) and dlg.removed and self.tab.may_change():
            from openpyxl.formatting.formatting import ConditionalFormattingList

            gone = {id(r) for _cf, r in dlg.removed}
            with self.tab.change(tr("Xóa quy tắc"), layout=False, cells=False):
                old = [(str(cf.sqref), r) for cf in self.ws.conditional_formatting for r in cf.rules if id(r) not in gone]
                self.ws.conditional_formatting = ConditionalFormattingList()
                for ref, r in old:
                    p = r.priority
                    self.ws.conditional_formatting.add(ref, r)
                    r.priority = p
            self.reload_rules()
