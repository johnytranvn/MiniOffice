"""Ribbon tab: View."""
from __future__ import annotations

from PySide6.QtWidgets import QMenu

from minioffice.i18n import tr
from minioffice.modules.slides.ribbon.base import RibbonTab


class ViewTab(RibbonTab):
    key = "view"

    def build(self, page) -> None:
        g = page.group(tr("Chế độ xem"))
        for cid in ("normal", "sorter", "notes_page", "reading", "show"):
            self.large(g, "view." + cid)
        g = page.group(tr("Hiện"))
        self.large(g, "view.nav")
        self.large(g, "view.notes")
        self.large(g, "view.right_panel")
        self.rows(g, ["view.ruler", "view.snap_grid"], ["view.grid"])
        g.new_column()
        self.small(g, "view.guides", self.menu("view.guides", "view.smart", None, "view.guide_v", "view.guide_h", "view.guide_clear", None, "view.snap_grid", "view.grid_size"), text=True)
        g.new_row()
        self.small(g, "view.smart", text=True)
        g = page.group(tr("Thu phóng"))
        self.large(g, "view.zoom")
        self.large(g, "view.fit")
        self.rows(g, ["view.zoom100", "view.zoom_in"], ["view.zoom_sel", "view.zoom_out"])
        g = page.group(tr("Màu / Thang xám"))
        self.rows(g, ["view.color", "view.bw"], ["view.gray"])
        g = page.group(tr("Cửa sổ"))
        self.large(g, "view.new_window")
        g.new_column()
        self.small(g, "view.arrange_all", text=True)
        g.new_row()
        windows = QMenu(self.tab)
        windows.aboutToShow.connect(lambda: self._windows(windows))
        self.small(g, "view.switch", windows, text=True)
        g = page.group(tr("Giao diện"))
        self.large(g, "view.theme")
        self.rows(g, ["view.full"], ["view.collapse"])

    def _windows(self, m: QMenu) -> None:
        m.clear()
        for name, i in self.ctl.view.open_windows():
            m.addAction(name.replace("&", "&&"), lambda i=i: self.ctl.view.switch_to(i))
        if not m.actions():
            m.addAction(tr("(không có cửa sổ nào khác)")).setEnabled(False)
