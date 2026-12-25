"""Ribbon tab: Animations."""
from __future__ import annotations

from PySide6.QtWidgets import QComboBox

from minioffice.i18n import tr
from minioffice.modules.slides.animation.effects import EFFECTS
from minioffice.modules.slides.ribbon import menus
from minioffice.modules.slides.ribbon.base import RibbonTab, show_value

STARTS = {"click": tr("Khi nhấp chuột"), "with": tr("Cùng hiệu ứng trước"), "after": tr("Sau hiệu ứng trước")}


class AnimationsTab(RibbonTab):
    key = "animations"

    def build(self, page) -> None:
        t, c = self.tab, self.ctl.anim
        g = page.group(tr("Xem trước"))
        self.large(g, "anim.preview")
        g = page.group(tr("Hoạt ảnh"))
        cids = ["anim.none", *("anim." + key for key, e in EFFECTS.items() if e[1] != "path")]
        half = (len(cids) + 1) // 2
        self.rows(g, cids[:half], cids[half:])
        self.large(g, "anim.path", menus.motion_paths(t))
        self.large(g, "anim.options", menus.effect_options(t))
        g = page.group(tr("Nâng cao"))
        self.large(g, "anim.add", menus.add_effect(t))
        self.rows(g, ["anim.pane"], ["anim.painter"])
        g.new_column()
        self.small(g, "anim.trigger", menus.triggers(t), text=True)
        g.new_row()
        self.small(g, "anim.remove", text=True)
        g = page.group(tr("Thời gian##timing"))
        g.new_column()
        self.start = QComboBox()
        for k, text in STARTS.items():
            self.start.addItem(text, k)
        self.start.setToolTip(tr("Khi nào hiệu ứng bắt đầu"))
        self.start.activated.connect(lambda _i: c.start(self.start.currentData()))
        g.widget(self.start, 6)
        g.new_row()
        self.small(g, "anim.earlier", text=True)
        self.small(g, "anim.later", text=True)
        g.new_column()
        self.duration = self.spin(g, tr("Thời lượng:"), 60, c.duration)
        g.new_row()
        self.delay = self.spin(g, tr("Trễ:"), 60, c.delay)
        t.edit_widgets.append(self.start)
        t.syncers.append(self.sync)
        self.sync()

    def sync(self) -> None:
        items, rows = self.ctl.anim.list(), self.ctl.anim.chosen()
        e = items[rows[0]] if rows and rows[0] < len(items) else None
        for w in (self.start, self.duration, self.delay):
            w.setEnabled(e is not None and not self.tab.read_only)
        if e is not None:
            self.start.setCurrentIndex(self.start.findData(e.start))
            show_value(self.duration, e.duration)
            show_value(self.delay, e.delay)
