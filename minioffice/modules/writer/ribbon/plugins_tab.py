"""Ribbon tab: Plugins. MiniOffice never downloads or runs plugins automatically."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.writer.ribbon.base import RibbonTab

NOTE = tr("MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài.")


class PluginsTab(RibbonTab):
    key = "plugins"

    @staticmethod
    def title() -> str:
        return tr("Tiện ích")

    def build(self, page) -> None:
        t = self.tab
        self.cmd.current_tab = self.title()
        g = page.group(tr("Tiện ích mở rộng"))
        g.large(self.prototype("manager", tr("Quản lý tiện ích"), t.plugin_manager, "🧩",
                               tr("Mở được danh sách (hiện trống); chưa cài được tiện ích.") + " " + NOTE, edit=False))
        g.large(self.prototype("installed", tr("Đã cài đặt"), t.plugin_manager, "📦",
                               tr("Danh sách tiện ích đã cài (hiện trống).") + " " + NOTE, edit=False))
        g.large(self.missing("toggle", tr("Bật/Tắt"), "⏻", NOTE))
        g.large(self.missing("settings", tr("Cài đặt tiện ích"), "⚙", NOTE))
