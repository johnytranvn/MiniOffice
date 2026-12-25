"""Ribbon tab: View."""
from __future__ import annotations

from PySide6.QtWidgets import QMenu

from minioffice.i18n import tr
from minioffice.modules.sheet.ribbon.base import RibbonTab


class ViewTab(RibbonTab):
    key = "view"

    def build(self, page) -> None:
        g = page.group(tr("Chế độ xem"))
        for cid in ("view.normal", "view.page", "view.breaks", "view.custom"):
            self.large(g, cid)
        g = page.group(tr("Hiển thị"))
        self.rows(g, ["view.formula_bar", "view.gridlines", "view.headings"], ["view.nav", "view.right_panel", "view.ruler"])
        g = page.group(tr("Thu phóng"))
        for cid in ("view.zoom", "view.zoom100"):
            self.large(g, cid)
        self.rows(g, ["view.zoom_in"], ["view.zoom_out"], text=False)
        self.large(g, "view.zoom_sel")
        g = page.group(tr("Cửa sổ"))
        self.large(g, "view.new_window")
        self.large(g, "view.freeze", self.menu("view.freeze", "view.freeze_row", "view.freeze_col"))
        self.large(g, "view.split")
        self.rows(g, ["view.hide_window"], ["view.unhide_window"])
        self.large(g, "view.switch", self._windows())
        g = page.group(tr("Trang tính"))
        self.rows(g, ["view.show_sheet"], ["view.hide_sheet"])
        g = page.group(tr("Giao diện"))
        self.large(g, "view.full")
        self.large(g, "view.theme")
        self.large(g, "view.collapse")

    def _windows(self) -> QMenu:
        m = QMenu(self.tab)

        def fill() -> None:
            m.clear()
            for text, i in self.ctl.view.open_windows():
                m.addAction(text.replace("&", "&&"), lambda i=i: self.ctl.view.switch_to(i))
            if not m.actions():
                m.addAction(tr("(không có cửa sổ khác)")).setEnabled(False)

        m.aboutToShow.connect(fill)
        return m
