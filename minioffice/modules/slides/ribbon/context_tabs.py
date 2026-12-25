"""Ribbon tabs that appear while an object is selected: shape, picture, table, chart."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.slides.ribbon import menus
from minioffice.modules.slides.ribbon.base import RibbonTab


class ShapeTab(RibbonTab):
    key = "shape"

    def build(self, page) -> None:
        t = self.tab
        g = page.group(tr("Kiểu hình"))
        self.large(g, "shape.styles", menus.quick_styles(t))
        self.large(g, "shape.fill", menus.fill_menu(t))
        self.large(g, "shape.outline", menus.outline_menu(t))
        self.large(g, "shape.effects", menus.effects(t))
        self.large(g, "shape.change", menus.shapes(t, self.ctl.fmt.change_shape))
        self.rows(g, ["shape.default"], ["shape.clear"])
        g = page.group(tr("Chữ trong hình"))
        self.large(g, "shape.wordart", menus.wordart(t, self.ctl.insert.wordart_style))
        g.new_column()
        self.small(g, "home.anchor", menus.anchors(t), text=True)
        g.new_row()
        self.small(g, "home.direction", menus.directions(t), text=True)
        g = page.group(tr("Sắp xếp##arrange"))
        self.large(g, "home.arrange", menus.arrange(t))
        self.rows(g, ["home.front", "home.forward", "home.group"], ["home.back", "home.backward", "home.ungroup"], text=False)
        self.large(g, "home.align", menus.align(t))
        self.large(g, "home.rotate", menus.rotate(t))
        g = page.group(tr("Thuộc tính"))
        self.large(g, "shape.pane")


class PictureTab(RibbonTab):
    key = "picture"

    def build(self, page) -> None:
        t, c = self.tab, self.ctl.picture
        g = page.group(tr("Điều chỉnh"))
        self.large(g, "pic.light", menus.light(t))
        self.large(g, "pic.recolor", menus.recolor(t))
        self.large(g, "pic.alpha", menus.alphas(t, self.ctl.fmt.alpha))
        self.rows(g, ["insert.image_replace"], ["pic.reset"])
        g = page.group(tr("Kiểu ảnh"))
        self.large(g, "shape.outline", menus.outline_menu(t))
        self.large(g, "shape.effects", menus.effects(t))
        g = page.group(tr("Cắt và cỡ"))
        self.large(g, "insert.image_crop")
        g.new_column()
        self.small(g, "pic.crop_ratio", menus.crop_ratios(t), text=True)
        g.new_row()
        self.small(g, "pic.crop_shape", menus.shapes(t, c.crop_shape), text=True)
        self.large(g, "pic.original")
        g = page.group(tr("Sắp xếp##arrange"))
        self.large(g, "home.arrange", menus.arrange(t))
        self.large(g, "home.align", menus.align(t))
        self.large(g, "home.rotate", menus.rotate(t))
        g = page.group(tr("Thuộc tính"))
        self.large(g, "shape.pane")
        self.rows(g, ["pic.alt"], ["pic.save"])


class TableTab(RibbonTab):
    key = "table"

    def build(self, page) -> None:
        t = self.tab
        g = page.group(tr("Tùy chọn kiểu"))
        self.rows(g, ["table.first_row", "table.last_row", "table.band_rows"], ["table.first_col", "table.last_col", "table.band_cols"])
        g = page.group(tr("Kiểu bảng"))
        self.large(g, "table.styles", menus.table_styles(t))
        self.large(g, "table.fill", menus.fill_menu(t))
        self.large(g, "table.borders", menus.borders(t))
        g = page.group(tr("Hàng và cột"))
        self.rows(g, ["table.row_above", "table.col_left", "table.delete_rows"], ["table.row_below", "table.col_right", "table.delete_cols"])
        g = page.group(tr("Ô"))
        self.large(g, "table.select", menus.table_select(t))
        self.rows(g, ["table.merge", "table.even_rows"], ["table.split", "table.even_cols"])
        g = page.group(tr("Căn lề"))
        self.rows(g, ["home.left", "home.center", "home.right"], [], text=False)
        self.small(g, "home.anchor", menus.anchors(t), text=True)
        g = page.group(tr("Bảng"))
        self.large(g, "shape.pane")
        self.rows(g, ["table.clear_cells"], ["table.delete_table"])


class ChartTab(RibbonTab):
    key = "chart"

    def build(self, page) -> None:
        t, c = self.tab, self.ctl.chart
        g = page.group(tr("Dữ liệu"))
        self.large(g, "chart.data")
        self.large(g, "chart.type", menus.chart_kinds(t, c.set_kind))
        g = page.group(tr("Kiểu"))
        self.large(g, "chart.elements", menus.chart_elements(t))
        self.large(g, "chart.colors", menus.chart_palettes(t))
        self.large(g, "chart.style", menus.chart_styles(t))
        g = page.group(tr("Sắp xếp##arrange"))
        self.large(g, "home.arrange", menus.arrange(t))
        self.large(g, "home.align", menus.align(t))
        g = page.group(tr("Thuộc tính"))
        self.large(g, "shape.pane")
