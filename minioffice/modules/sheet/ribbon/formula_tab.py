"""Ribbon tab: Formulas."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.sheet.functions import CATEGORIES
from minioffice.modules.sheet.ribbon import menus
from minioffice.modules.sheet.ribbon.base import RibbonTab


class FormulaTab(RibbonTab):
    key = "formula"

    def build(self, page) -> None:
        g = page.group(tr("Thư viện hàm"))
        self.large(g, "formula.insert")
        self.large(g, "formula.autosum", menus.autosum(self.tab))
        cats = list(CATEGORIES)
        half = (len(cats) + 1) // 2
        g.new_column()
        for i, c in enumerate(cats):
            if i == half:
                g.new_row()
            self.small(g, f"formula.cat_{c}", menus.function_menu(self.tab, c), text=True)
        self.rows(g, ["formula.args"], ["formula.builder"])
        g = page.group(tr("Tên đã đặt"))
        self.large(g, "formula.names")
        g.new_column()
        self.small(g, "formula.define", text=True)
        self.small(g, "formula.names_sel", text=True)
        g.new_row()
        self.small(g, "formula.use_name", menus.names_menu(self.tab), text=True)
        g = page.group(tr("Kiểm tra công thức"))
        self.rows(g, ["formula.precedents", "formula.show"], ["formula.dependents", "formula.errors"])
        self.rows(g, ["formula.no_arrows"], ["formula.evaluate"])
        g = page.group(tr("Tính toán"))
        self.large(g, "formula.calc_now")
        g.new_column()
        self.small(g, "formula.calc_options", self.menu("formula.auto", "formula.manual"), text=True)
        g.new_row()
        self.small(g, "formula.calc_sheet", text=True)
