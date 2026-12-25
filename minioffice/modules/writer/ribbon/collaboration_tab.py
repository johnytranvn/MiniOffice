"""Ribbon tab: Collaboration (comments, track changes, compare)."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.writer.ribbon.base import RibbonTab


class CollaborationTab(RibbonTab):
    key = "collaboration"

    @staticmethod
    def title() -> str:
        return tr("Cộng tác")

    def build(self, page) -> None:
        t = self.tab
        self.cmd.current_tab = self.title()
        g = page.group(tr("Nhận xét"))
        g.large(t._act(tr("Thêm nhận xét"), t.add_comment, "💬", tr("Thêm nhận xét cho đoạn đang chọn")))
        g.large(self.prototype("reply", tr("Trả lời"), t.reply_comment, "↩",
                               tr("Câu trả lời được ghi nối vào cuối nhận xét (tên người trả lời + nội dung). "
                                  "Chưa tạo luồng trả lời riêng như Word 2016+.")))
        g.large(t._act(tr("Xóa nhận xét"), t.delete_current_comment, "🗑",
                       tr("Xóa nhận xét tại vị trí con trỏ (văn bản giữ nguyên)")))
        g.small(t._act(tr("Xóa tất cả nhận xét"), t.delete_all_comments, "✕"), text=True)
        g.new_row()
        g.small(t._act(tr("Khung nhận xét"), lambda: t.show_left("comments"), "☰", edit=False), text=True)
        g = page.group(tr("Theo dõi thay đổi"))
        note = tr("Cần bộ máy lưu từng thao tác chèn/xóa (w:ins, w:del) - chưa có. Thay đổi đã theo dõi trong file "
                  "Word được giữ nguyên khi lưu.")
        g.large(self.missing("track", tr("Theo dõi thay đổi"), "✎", note))
        g.large(self.missing("accept", tr("Chấp nhận"), "✔", note))
        g.large(self.missing("reject", tr("Từ chối"), "✘", note))
        g = page.group(tr("So sánh"))
        g.large(t._act(tr("So sánh văn bản"), t.compare_documents, "⇄",
                       tr("So sánh văn bản đang mở với một file khác"), edit=False))
        g.large(t._act(tr("Đếm từ"), t.word_count, "🔢", edit=False))
