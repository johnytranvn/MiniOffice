"""Ribbon tab: Home."""
from __future__ import annotations

from PySide6.QtWidgets import QComboBox, QFontComboBox

from minioffice.i18n import tr
from minioffice.modules.slides.controllers.text_controller import SIZES
from minioffice.modules.slides.ribbon import menus
from minioffice.modules.slides.ribbon.base import RibbonTab


class HomeTab(RibbonTab):
    key = "home"

    def build(self, page) -> None:
        for part in (self._clipboard, self._slides, self._font, self._paragraph, self._drawing, self._editing):
            part(page)

    def _clipboard(self, page) -> None:
        g = page.group(tr("Bộ nhớ tạm"))
        self.large(g, "home.paste", self.menu("home.paste", "home.paste_special"))
        self.rows(g, ["home.cut", "home.copy"], ["home.painter", "home.duplicate"], text=False)

    def _slides(self, page) -> None:
        s = self.ctl.slides
        g = page.group(tr("Slide"))
        self.large(g, "home.new_slide", menus.layouts(self.tab, s.add, [None, self.cmd.action("home.dup_slide"), self.cmd.action("home.reuse")]))
        g.new_column()
        self.small(g, "home.layout", menus.layouts(self.tab, s.set_layout), text=True)
        g.new_row()
        self.small(g, "home.reset", text=True)
        g.new_column()
        self.small(g, "home.section", menus.section(self.tab), text=True)
        g.new_row()
        for cid in ("home.dup_slide", "home.del_slide", "home.hide_slide"):
            self.small(g, cid)

    def _font(self, page) -> None:
        t, x = self.tab, self.ctl.txt
        g = page.group(tr("Phông chữ"))
        g.new_column()
        t.font_box = QFontComboBox()
        t.font_box.setMaximumWidth(150)
        t.font_box.setToolTip(tr("Phông chữ"))
        t.font_box.textActivated.connect(x.family)
        g.widget(t.font_box, 6)
        t.size_box = QComboBox()
        t.size_box.setEditable(True)
        t.size_box.addItems([f"{s:g}" for s in SIZES])
        t.size_box.setFixedWidth(58)
        t.size_box.setToolTip(tr("Cỡ chữ"))
        t.size_box.textActivated.connect(self._size)
        g.widget(t.size_box, 2)
        self.small(g, "home.font_up")
        self.small(g, "home.font_down")
        g.new_row()
        for cid in ("home.bold", "home.italic", "home.underline", "home.strike", "home.superscript", "home.subscript"):
            self.small(g, cid)
        self.small(g, "home.font_color", menus.ColorMenu(t, x.color, tr("Theo chủ đề")))
        self.small(g, "home.highlight", menus.ColorMenu(t, x.highlight, tr("Không tô")))
        self.small(g, "home.case", menus.cases(t))
        self.small(g, "home.clear_format")
        t.edit_widgets += [t.font_box, t.size_box]

    def _size(self, text: str) -> None:
        try:
            self.ctl.txt.size(float(text.replace(",", ".")))
        except ValueError:
            self.tab.format_changed()

    def _paragraph(self, page) -> None:
        g = page.group(tr("Đoạn văn"))
        g.new_column()
        self.small(g, "home.bullets", menus.bullets(self.tab))
        self.small(g, "home.numbering", menus.numbering(self.tab))
        for cid in ("home.indent_less", "home.indent_more"):
            self.small(g, cid)
        self.small(g, "home.direction", menus.directions(self.tab))
        g.new_row()
        for cid in ("home.left", "home.center", "home.right", "home.justify"):
            self.small(g, cid)
        self.small(g, "home.line_spacing", menus.line_spacing(self.tab))
        self.small(g, "home.para_spacing", menus.para_spacing(self.tab))
        self.small(g, "home.anchor", menus.anchors(self.tab))

    def _drawing(self, page) -> None:
        g = page.group(tr("Vẽ và sắp xếp"))
        self.large(g, "home.shapes", menus.shapes(self.tab))
        self.large(g, "home.arrange", menus.arrange(self.tab))
        g.new_column()
        self.small(g, "home.fill", menus.fill_menu(self.tab))
        self.small(g, "home.outline", menus.outline_menu(self.tab))
        self.small(g, "home.align", menus.align(self.tab))
        self.small(g, "home.group")
        g.new_row()
        self.small(g, "home.effects", menus.effects(self.tab))
        self.small(g, "home.quick_style", menus.quick_styles(self.tab))
        self.small(g, "home.rotate", menus.rotate(self.tab))
        self.small(g, "home.ungroup")

    def _editing(self, page) -> None:
        g = page.group(tr("Chỉnh sửa"))
        self.rows(g, ["home.find", "home.select_all", "home.sel_pane"], ["home.replace", "home.select_objects", "home.delete"], text=False)
