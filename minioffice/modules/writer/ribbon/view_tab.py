"""Ribbon tab: view."""
from __future__ import annotations

from PySide6.QtGui import QActionGroup

from minioffice.i18n import tr
from minioffice.modules.writer.ribbon.base import RibbonTab


class ViewTab(RibbonTab):
    key = "view"
    eager = True  # its actions are shared with the status bar

    @staticmethod
    def title() -> str:
        return tr("Xem")

    def build(self, page) -> None:
        t = self.tab
        self.cmd.current_tab = self.title()
        g = page.group(tr("Chế độ xem"))
        vg = QActionGroup(t)
        t.act_page_view = t._act(tr("Bố cục trang"), lambda _c: t.set_web_layout(False), "🗏",
                                       checkable=True, edit=False)
        t.act_web_view = t._act(tr("Bố cục web"), lambda _c: t.set_web_layout(True), "🌐",
                                      checkable=True, edit=False)
        t.act_page_view.setChecked(True)
        vg.addAction(t.act_page_view)
        vg.addAction(t.act_web_view)
        g.large(t.act_page_view)
        g.large(t.act_web_view)
        t.act_draft = self.prototype("draft", tr("Bản nháp"), t.set_draft, "≡",
                                     tr("Văn bản chạy liền theo chiều rộng cửa sổ, không chia trang, không thước. "
                                        "Chưa có kiểu chữ nháp riêng."), checkable=True, edit=False)
        vg.addAction(t.act_draft)
        g.large(t.act_draft)
        t.act_read = t._act(tr("Chế độ đọc"), t.set_read_mode, "📖", tr("Chỉ đọc, thu gọn thanh công cụ"),
                                  checkable=True, edit=False)
        g.large(t.act_read)
        t.act_full = t._act(tr("Toàn màn hình"), t.set_full_screen, "⛶", shortcut="F11", checkable=True,
                                  edit=False)
        g.large(t.act_full)
        g = page.group(tr("Hiển thị"))
        t.act_nav = t._act(tr("Ngăn điều hướng"), t.set_nav_visible, "☰", checkable=True, edit=False)
        g.small(t.act_nav, text=True)
        g.new_row()
        g.small(t.act_marks, text=True)
        g.new_row()
        t.act_rulers = t._act(tr("Thước kẻ"), lambda _c: t.apply_page_view(), "📏", checkable=True, edit=False)
        t.act_rulers.setChecked(True)
        g.small(t.act_rulers, text=True)
        g.new_column()
        t.act_grid = t._act(tr("Đường lưới"), t.set_gridlines, "▦", tr("Hiện lưới căn chỉnh trên trang (không in)"),
                            checkable=True, edit=False)
        g.small(t.act_grid, text=True)
        g.new_row()
        t.act_hide_ribbon = t._act(tr("Ẩn ribbon"), t.set_ribbon_hidden, "⌃",
                                   tr("Thu gọn ribbon (bấm đúp tên thẻ để mở lại)"), checkable=True, edit=False)
        g.small(t.act_hide_ribbon, text=True)
        g = page.group(tr("Thu phóng"))
        g.large(t._act(tr("Phóng to"), lambda: t.zoom_step(1), "🔍", shortcut="Ctrl+Alt+=", edit=False))
        g.large(t._act(tr("Thu nhỏ"), lambda: t.zoom_step(-1), "🔎", shortcut="Ctrl+Alt+-", edit=False))
        g.small(t._act(tr("100%"), lambda: t.set_zoom(1.0), "1:1", shortcut="Ctrl+0", edit=False), text=True)
        g.new_row()
        g.small(t._act(tr("Vừa chiều rộng"), t.zoom_fit_width, "↔", edit=False), text=True)
        g.new_row()
        g.small(t._act(tr("Vừa trang"), t.zoom_fit_page, "⤢", tr("Một trang: thấy trọn một trang"), edit=False), text=True)
        g.new_column()
        g.small(self.missing("multi", tr("Nhiều trang"), "⧉",
                             tr("Xếp nhiều trang cạnh nhau chưa được hỗ trợ; các trang hiển thị nối tiếp theo chiều dọc.")),
                text=True)
        g = page.group(tr("Bảo vệ mắt"))
        t.act_eye = t._act(tr("Chế độ bảo vệ mắt"), t.set_eye_care, "👁",
                                 tr("Nền trang xanh dịu khi xem (không lưu vào file)"), checkable=True, edit=False)
        g.large(t.act_eye)

