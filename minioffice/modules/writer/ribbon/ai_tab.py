"""Ribbon tab: AI tools (MiniAI, off by default; nothing is sent until the user presses Send)."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.writer.ribbon.base import RibbonTab


class AITab(RibbonTab):
    key = "ai"

    @staticmethod
    def title() -> str:
        return tr("Công cụ AI")

    def build(self, page) -> None:
        t = self.tab
        self.cmd.current_tab = self.title()
        tip = tr("Mở bảng Trợ lý AI với tác vụ này và lấy đoạn đang chọn (hoặc cả văn bản). "
                 "Chưa gửi gì cho đến khi bạn bấm Gửi và xác nhận. AI mặc định tắt.")
        g = page.group(tr("Tác vụ"))
        for key, text, glyph in (("summarize", tr("Tóm tắt"), "∑"), ("rewrite", tr("Viết lại"), "✎"),
                                 ("translate", tr("Dịch"), "文"), ("explain", tr("Giải thích"), "?"),
                                 ("generate", tr("Tạo văn bản"), "✦")):
            g.large(t._act(text, lambda k=key: t.ai_action(k), glyph, tip, edit=False))
        g = page.group(tr("Trợ lý"))
        g.large(t._act(tr("Bảng Trợ lý AI"), t._toggle_ai, "✦", tr("Mở/đóng bảng Trợ lý AI"), edit=False))
        g.large(t._act(tr("Cài đặt AI"), lambda: t.window_call("open_settings", "ai"), "⚙", edit=False))
