"""Ribbon tab: Home."""
from __future__ import annotations

from PySide6.QtWidgets import QComboBox, QFontComboBox

from minioffice.i18n import tr
from minioffice.modules.sheet import styles
from minioffice.modules.sheet.controllers.format_controller import SIZES
from minioffice.modules.sheet.ribbon import menus
from minioffice.modules.sheet.ribbon.base import RibbonTab


class HomeTab(RibbonTab):
    key = "home"

    def build(self, page) -> None:
        for part in (self._clipboard, self._font, self._alignment, self._number, self._cells, self._editing, self._styles):
            part(page)

    def _clipboard(self, page) -> None:
        g = page.group(tr("Bộ nhớ tạm"))
        self.large(g, "home.paste", menus.paste(self.tab))
        self.rows(g, ["home.cut", "home.copy"], ["home.painter", "home.paste_special"], text=False)

    def _font(self, page) -> None:
        t, f = self.tab, self.ctl.fmt
        g = page.group(tr("Phông chữ"))
        t.font_box = QFontComboBox()
        t.font_box.setMaximumWidth(150)
        t.font_box.setToolTip(tr("Phông chữ"))
        t.font_box.textActivated.connect(f.family)
        g.widget(t.font_box, 5)
        t.size_box = QComboBox()
        t.size_box.setEditable(True)
        t.size_box.addItems([str(s) for s in SIZES])
        t.size_box.setFixedWidth(58)
        t.size_box.setToolTip(tr("Cỡ chữ"))
        t.size_box.textActivated.connect(f.size)
        g.widget(t.size_box, 2)
        self.small(g, "home.font_up")
        self.small(g, "home.font_down")
        g.new_row()
        for cid in ("home.bold", "home.italic", "home.underline", "home.underline2", "home.strike"):
            self.small(g, cid)
        self.small(g, "home.font_color", menus.ColorMenu(t, f.font_color, tr("Tự động (đen)")))
        self.small(g, "home.fill_color", menus.ColorMenu(t, f.fill_color, tr("Không tô")))
        self.small(g, "home.borders", menus.borders(t))
        self.small(g, "home.border_style", menus.line_style(t))
        t.edit_widgets += [t.font_box, t.size_box]

    def _alignment(self, page) -> None:
        g = page.group(tr("Căn lề"))
        self.rows(g, ["home.top", "home.middle", "home.bottom", "home.indent_less", "home.indent_more"], ["home.left", "home.center", "home.right"], text=False)
        self.small(g, "home.orientation", menus.rotations(self.tab))
        g.new_column()
        self.small(g, "home.wrap", text=True)
        g.new_row()
        self.small(g, "home.merge_center", menus.merge(self.tab), text=True)

    def _number(self, page) -> None:
        t, f = self.tab, self.ctl.fmt
        g = page.group(tr("Số"))
        g.new_column()
        t.format_box = QComboBox()
        t.format_box.setToolTip(tr("Định dạng số"))
        for k, (text, _code) in styles.NUMBER_FORMATS.items():
            t.format_box.addItem(text, k)
        t.format_box.addItem(tr("Định dạng khác..."), "more")
        t.format_box.activated.connect(lambda _i: f.format_cells(0) if t.format_box.currentData() == "more" else f.number_format(t.format_box.currentData()))
        t.format_box.setMinimumWidth(130)
        g.widget(t.format_box, 6)
        t.edit_widgets.append(t.format_box)
        g.new_row()
        for cid in ("home.nf_currency", "home.nf_percent", "home.nf_number", "home.nf_date", "home.dec_less", "home.dec_more"):
            self.small(g, cid)

    def _cells(self, page) -> None:
        c = self.ctl.cells
        g = page.group(tr("Ô"))
        self.large(g, "home.insert_cells", self.menu("home.insert_cells", "home.insert_rows", (tr("Chèn hàng bên dưới"), c.insert_rows_below), "home.insert_cols",
                                                     (tr("Chèn cột bên phải"), c.insert_cols_right), None, "insert.sheet"))
        self.large(g, "home.delete_cells", self.menu("home.delete_cells", "home.delete_rows", "home.delete_cols", None, (tr("Xóa trang tính"), c.delete_sheet)))
        self.large(g, "home.format_cells", self.menu("home.format_cells", None, "home.row_height", "home.fit_rows", "home.col_width", "home.fit_cols", None,
                                                     "home.hide_rows", "home.unhide_rows", "home.hide_cols", "home.unhide_cols"))

    def _editing(self, page) -> None:
        g = page.group(tr("Chỉnh sửa"))
        self.large(g, "home.autosum", menus.autosum(self.tab))
        g.new_column()
        self.small(g, "home.fill", menus.fill(self.tab), text=True)
        self.small(g, "home.sort_asc")
        self.small(g, "home.sort_desc")
        self.small(g, "data.filter")
        g.new_row()
        self.small(g, "home.clear", menus.clear(self.tab), text=True)
        self.small(g, "home.find")
        self.small(g, "home.replace")
        self.small(g, "home.goto")
        g.new_column()
        self.small(g, "home.select_all")
        g.new_row()
        self.small(g, "home.select_special")

    def _styles(self, page) -> None:
        g = page.group(tr("Kiểu"))
        self.large(g, "home.condfmt", menus.conditional(self.tab))
        self.large(g, "home.as_table", menus.table_styles(self.tab, self._as_table))
        self.large(g, "home.cell_styles", menus.cell_styles(self.tab))

    def _as_table(self, name: str | None) -> None:
        """A style picked from the gallery changes the current table, or turns the data block into a table."""
        ins = self.ctl.ins
        if self.tab.model().table_at(*self.tab.sel.current()) is not None:
            self.ctl.fmt.table_style(name)
        elif name:
            a = self.tab.sel.data_area()
            if self.tab.may_change():
                ins.make_table(a, ins._looks_like_header(a), name)
