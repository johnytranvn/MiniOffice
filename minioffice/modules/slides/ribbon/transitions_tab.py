"""Ribbon tab: Transitions."""
from __future__ import annotations

from PySide6.QtWidgets import QCheckBox

from minioffice.i18n import tr
from minioffice.modules.slides.animation.transitions import TRANSITIONS
from minioffice.modules.slides.ribbon import menus
from minioffice.modules.slides.ribbon.base import RibbonTab, show_value


class TransitionsTab(RibbonTab):
    key = "transitions"

    def build(self, page) -> None:
        t, c = self.tab, self.ctl.trans
        g = page.group(tr("Xem trước"))
        self.large(g, "trans.preview")
        g = page.group(tr("Chuyển tới slide này"))
        for key in TRANSITIONS:
            self.large(g, "trans." + key)
        self.large(g, "trans.options", menus.transition_options(t))
        g = page.group(tr("Thời gian##timing"))
        g.new_column()
        self.small(g, "trans.sound", menus.sounds(t), text=True)
        g.new_row()
        self.duration = self.spin(g, tr("Thời lượng:"), 20, c.duration)
        g.new_column()
        self.small(g, "trans.on_click", text=True)
        g.new_row()
        self.auto = QCheckBox(tr("Sau:"))
        self.auto.setToolTip(tr("Tự chuyển sang slide tiếp theo sau số giây này"))
        self.after = self.spin(g, "", 3600, lambda v: self.auto.isChecked() and c.after(v), extra=self.auto)
        self.auto.toggled.connect(lambda on: c.after(self.after.value() if on else None))
        t.edit_widgets.append(self.auto)
        self.large(g, "trans.all")
        t.syncers.append(self.sync)
        self.sync()

    def sync(self) -> None:
        cur = self.ctl.trans.current()
        show_value(self.duration, cur.duration)
        self.auto.blockSignals(True)
        self.auto.setChecked(cur.after is not None)
        self.auto.blockSignals(False)
        if cur.after is not None:
            show_value(self.after, cur.after)
