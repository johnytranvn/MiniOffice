"""Page setup: paper, margins, scale, print area, titles, breaks."""
from __future__ import annotations

from typing import Any

from openpyxl.utils.cell import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.properties import PageSetupProperties

from minioffice.i18n import tr
from minioffice.modules.sheet import printing
from minioffice.modules.sheet.controllers.base import Controller


class PageController(Controller):
    def _change(self, text: str, fn: Any) -> None:
        if not self.tab.may_change():
            return
        with self.tab.change(text, cells=False, layout=False):
            fn()
        self.tab.page_changed()

    def margins(self, key: str) -> None:
        self.set_margins(*printing.MARGINS[key][1])

    def set_margins(self, left: float, right: float, top: float, bottom: float, header: float, footer: float) -> None:
        def fn() -> None:
            m = self.ws.page_margins
            m.left, m.right, m.top, m.bottom, m.header, m.footer = left, right, top, bottom, header, footer
        self._change(tr("Lề trang"), fn)

    def orientation(self, value: str) -> None:
        self._change(tr("Hướng giấy"), lambda: setattr(self.ws.page_setup, "orientation", value))

    def paper(self, code: int) -> None:
        self._change(tr("Khổ giấy"), lambda: setattr(self.ws.page_setup, "paperSize", code))

    def set_area(self) -> None:
        L = get_column_letter
        areas = [self.sel.used(a) for a in self.sel.areas()]
        self._change(tr("Vùng in"), lambda: setattr(self.ws, "print_area", [f"{L(a[1])}{a[0]}:{L(a[3])}{a[2]}" for a in areas]))
        self.say(tr("Đã đặt vùng in"))

    def clear_area(self) -> None:
        self._change(tr("Bỏ vùng in"), lambda: setattr(self.ws, "print_area", None))

    def print_titles(self) -> None:
        from minioffice.modules.sheet.dialogs.page_dialogs import PrintTitlesDialog

        dlg = PrintTitlesDialog(self.ws.print_title_rows, self.ws.print_title_cols, self.sel.bounds(), self.tab)
        if self.tab.run(dlg):
            self.set_titles(*dlg.values())

    def set_titles(self, rows: str | None, cols: str | None) -> None:
        def fn() -> None:
            self.ws.print_title_rows, self.ws.print_title_cols = rows or None, cols or None
        self._change(tr("Tiêu đề in"), fn)

    # ---------------------------------------------------------- breaks
    def insert_break(self) -> None:
        r, c = self.sel.current()
        kind = self.sel.kind()

        def fn() -> None:
            if r > 1 and kind != "cols" and r - 1 not in {b.id for b in self.ws.row_breaks.brk}:
                self.ws.row_breaks.append(Break(id=r - 1))
            if c > 1 and kind != "rows" and c - 1 not in {b.id for b in self.ws.col_breaks.brk}:
                self.ws.col_breaks.append(Break(id=c - 1))
        if r == 1 and c == 1:
            self.say(tr("Chọn ô bắt đầu trang mới (không phải A1)"))
            return
        self._change(tr("Ngắt trang"), fn)

    def remove_break(self) -> None:
        r, c = self.sel.current()

        def fn() -> None:
            self.ws.row_breaks.brk = [b for b in self.ws.row_breaks.brk if b.id != r - 1]
            self.ws.col_breaks.brk = [b for b in self.ws.col_breaks.brk if b.id != c - 1]
        self._change(tr("Bỏ ngắt trang"), fn)

    def reset_breaks(self) -> None:
        def fn() -> None:
            self.ws.row_breaks.brk, self.ws.col_breaks.brk = [], []
        self._change(tr("Bỏ mọi ngắt trang"), fn)

    # ----------------------------------------------------------- scale
    def fit(self, width: int | None = None, height: int | None = None) -> None:
        """Pages across/down; 0 is automatic, None keeps the current value."""
        ps = self.ws.page_setup
        props = self.ws.sheet_properties.pageSetUpPr
        on = bool(props and props.fitToPage)
        w = (int(1 if ps.fitToWidth is None else ps.fitToWidth) if on else 0) if width is None else width
        h = (int(1 if ps.fitToHeight is None else ps.fitToHeight) if on else 0) if height is None else height

        def fn() -> None:
            self.ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=bool(w or h))
            ps.fitToWidth, ps.fitToHeight = w, h
            if w or h:
                ps.scale = None
        self._change(tr("Vừa trang"), fn)

    def scale(self, percent: int) -> None:
        def fn() -> None:
            self.ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=False)
            self.ws.page_setup.scale = max(10, min(400, int(percent)))
        self._change(tr("Tỷ lệ in"), fn)

    def print_gridlines(self, on: bool) -> None:
        self._change(tr("In đường lưới"), lambda: setattr(self.ws.print_options, "gridLines", on or None))

    def print_headings(self, on: bool) -> None:
        self._change(tr("In tiêu đề hàng/cột"), lambda: setattr(self.ws.print_options, "headings", on or None))

    def header_footer(self) -> None:
        from minioffice.modules.sheet.dialogs.page_dialogs import HeaderFooterDialog

        dlg = HeaderFooterDialog(self.ws, self.tab)
        if self.tab.run(dlg):
            self._change(tr("Đầu trang và chân trang"), lambda: dlg.apply_to(self.ws))

    def dialog(self) -> None:
        from minioffice.modules.sheet.dialogs.page_dialogs import PageSetupDialog

        dlg = PageSetupDialog(self.ws, self.tab)
        if self.tab.run(dlg):
            self._change(tr("Thiết lập trang"), lambda: dlg.apply_to(self.ws))
