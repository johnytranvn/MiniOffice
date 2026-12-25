"""Ribbon tab: Protection (read only, restrict editing, password, security overview)."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.writer.ribbon.base import RibbonTab


class ProtectionTab(RibbonTab):
    key = "protection"
    eager = True  # act_lock is used by the header bar's mode switch

    @staticmethod
    def title() -> str:
        return tr("Bảo vệ")

    def build(self, page) -> None:
        t = self.tab
        self.cmd.current_tab = self.title()
        g = page.group(tr("Bảo vệ"))
        t.act_lock = t._act(tr("Chỉ đọc"), t.set_locked, "🔒",
                            tr("Tạm khóa không cho sửa văn bản trong phiên này"), checkable=True, edit=False)
        g.large(t.act_lock)
        t.act_restrict = t._act(tr("Hạn chế chỉnh sửa"), t.set_restrict_editing, "⛔",
                                tr("Lưu cờ \"chỉ đọc\" vào DOCX: Word mở file ở chế độ chỉ đọc "
                                   "(không mật khẩu, người dùng Word có thể tắt)"), checkable=True)
        g.large(t.act_restrict)
        g.large(self.missing("password", tr("Đặt mật khẩu"), "🔑",
                             tr("Mã hóa DOCX bằng mật khẩu cần thư viện mã hóa Office (chưa tích hợp). "
                                "MiniOffice không giả vờ khóa file.")))
        g = page.group(tr("An toàn"))
        g.large(t._act(tr("Bảo mật tài liệu"), t.security_info, "🛡",
                       tr("Tóm tắt những gì MiniOffice làm để giữ an toàn cho tài liệu này"), edit=False))
