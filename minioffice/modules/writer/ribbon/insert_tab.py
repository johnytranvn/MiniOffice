"""Ribbon tab: insert."""
from __future__ import annotations

from PySide6.QtWidgets import QMenu

from minioffice.i18n import tr
from minioffice.modules.writer import dialogs as wd
from minioffice.modules.writer import insert_objects as iobj
from minioffice.modules.writer.ribbon import gallery
from minioffice.modules.writer.ribbon.base import RibbonTab


class InsertTab(RibbonTab):
    key = "insert"

    @staticmethod
    def title() -> str:
        return tr("Chèn")

    def build(self, page) -> None:
        t = self.tab
        self.cmd.current_tab = self.title()
        g = page.group(tr("Trang"))
        g.small(t._act(tr("Trang trống"), t.insert_blank_page, "🗋"), text=True)
        g.new_row()
        brk = t._act(tr("Ngắt"), t._page_break, "⤓", tr("Ngắt trang (Ctrl+Enter)"), shortcut="Ctrl+Return")
        g.small(brk, t._menu([(tr("Ngắt trang") + "\tCtrl+Enter", t._page_break),
                                 (tr("Ngắt dòng") + "\tShift+Enter", t.insert_line_break),
                                 (tr("Trang trống"), t.insert_blank_page)]), text=True)
        g = page.group(tr("Bảng"))
        picker = wd.TableGridPicker()
        menu = QMenu(t)
        menu.addAction(picker.as_action(menu))
        picker.chosen.connect(lambda r_, c_: (menu.close(), t.insert_table_size(r_, c_)))
        menu.addSeparator()
        for key in ("custom", "draw", "erase", None, "text_to_table", "table_to_text", None, "spreadsheet"):
            if key is None:
                menu.addSeparator()
            else:
                menu.addAction(t.table_action(key))
        g.large(t._act(tr("Bảng"), t.insert_table, "▦"), menu, popup=True)
        g = page.group(tr("Minh họa"))
        g.large(t._act(tr("Hình ảnh"), t.insert_image, "🖼"),
                t._menu([(tr("Ảnh từ file..."), t.insert_image),
                         (tr("Ảnh từ bộ nhớ tạm"), t.insert_image_clipboard),
                         None,
                         (tr("Cắt ảnh đang chọn"), lambda: t.crop_selected("crop")),
                         (tr("Lấp đầy khung"), lambda: t.crop_selected("fill")),
                         (tr("Vừa khít khung"), lambda: t.crop_selected("fit")),
                         None,
                         (tr("Đặt ảnh nổi trước chữ"), lambda: t.float_selected(False)),
                         (tr("Đặt ảnh nổi sau chữ"), lambda: t.float_selected(True))]))
        shape_menu = gallery.ShapeGalleryMenu(t, lambda k: t.insert_object("shape", k),
                                              [(tr("Đường kẻ ngang (toàn dòng)"), t.insert_hr)])
        g.large(t._act(tr("Hình vẽ"), lambda: t.insert_object("shape", "rect"), "⬠"), shape_menu, popup=True)
        g.large(t._act(tr("SmartArt"), lambda: t.insert_object("smartart", "process"), "⧉"),
                gallery.smartart_menu(t, lambda k: t.insert_object("smartart", k)), popup=True)
        g.large(t._act(tr("Biểu đồ"), lambda: t.insert_object("chart", "column"), "📊"),
                gallery.chart_menu(t, lambda k: t.insert_object("chart", k)), popup=True)
        g = page.group(tr("Nhận xét & liên kết"))
        g.large(t._act(tr("Nhận xét"), t.add_comment, "💬", tr("Thêm nhận xét cho đoạn đang chọn"),
                          shortcut="Ctrl+Alt+M"))
        g.large(t._act(tr("Liên kết"), t.insert_link, "🔗", shortcut="Ctrl+K"))
        g = page.group(tr("Đầu & chân trang"))
        g.large(t._act(tr("Đầu & chân trang"), lambda: t.edit_header_footer("header"), "▤",
                       tr("Sửa đầu/chân trang ngay trên trang (hoặc nhấp đúp vào lề trên/dưới của trang)")),
                t._menu([(tr("Sửa đầu trang"), lambda: t.edit_header_footer("header")),
                         (tr("Sửa chân trang"), lambda: t.edit_header_footer("footer")),
                         None,
                         (tr("Xóa đầu trang"), lambda: t.remove_header_footer("header")),
                         (tr("Xóa chân trang"), lambda: t.remove_header_footer("footer")),
                         None,
                         (tr("Hộp thoại đầu & chân trang..."), t.header_footer_dialog)]))
        num = t._act(tr("Số trang"), None, "#")
        g.large(num, t._page_number_menu(), popup=True)
        g = page.group(tr("Văn bản chèn"))
        g.large(t._act(tr("Hộp chữ"), lambda: t.insert_floating_textbox("border"), "▭",
                       tr("Hộp chữ nổi trên trang: gõ chữ, kéo để di chuyển, kéo ô vuông để phóng to/thu nhỏ, "
                          "chấm tròn để xoay")),
                t._menu([(tr("Hộp chữ có viền"), lambda: t.insert_floating_textbox("border")),
                         (tr("Hộp chữ tô nền"), lambda: t.insert_floating_textbox("shade")),
                         (tr("Hộp chữ nhấn mạnh"), lambda: t.insert_floating_textbox("accent")),
                         (tr("Hộp chữ không viền"), lambda: t.insert_floating_textbox("plain")),
                         None,
                         (tr("Khung chữ trong dòng (bảng 1 ô)"), lambda: t.insert_text_box("border")),
                         (tr("Khung chữ trong dòng tô nền"), lambda: t.insert_text_box("shade"))]))
        g.large(t._act(tr("Chữ nghệ thuật"), lambda: t.insert_floating_textart(0), "𝒜",
                       tr("Chữ nghệ thuật nổi trên trang: kéo để di chuyển, kéo ô vuông để phóng to/thu nhỏ")),
                t._menu([(v, lambda i=i: t.insert_floating_textart(i)) for i, v in enumerate(iobj.TEXT_ART)]
                        + [None, (tr("Chữ nghệ thuật cùng dòng chữ..."), lambda: t.insert_object("textart", 0))]),
                popup=True)
        g.small(t._act(tr("Ngày giờ"), t.insert_datetime, "📅"), text=True)
        g.new_row()
        g.small(t._act(tr("Văn bản từ file"), t.insert_text_from_file, "📄"), text=True)
        g.new_row()
        g.small(t._act(tr("Trường"), t.insert_field, "{}"),
                t._menu([(f"{code} — {label}", lambda c=code: t.insert_field(c))
                            for code, label in iobj.FIELDS.items()] + [None, (tr("Chọn trường..."), t.insert_field)]),
                text=True)
        g = page.group(tr("Ký hiệu"))
        eq_menu = t._menu([(tr("Phương trình mới..."), t.insert_equation), None]
                             + [(name, lambda s=src: t.insert_equation(s)) for name, src in iobj.EQUATION_PRESETS])
        g.large(t._act(tr("Phương trình"), t.insert_equation, "π", shortcut="Alt+="), eq_menu)
        sym_menu = QMenu(t)
        for ch in "©®™°±×÷≈≠≤≥∞√∑πΩµ€₫→✓★":
            sym_menu.addAction(ch, lambda c=ch: t.insert_text_at_cursor(c))
        sym_menu.addSeparator()
        sym_menu.addAction(tr("Ký hiệu khác..."), t.insert_symbol)
        g.large(t._act(tr("Ký hiệu"), t.insert_symbol, "Ω"), sym_menu)
        g = page.group(tr("Biểu mẫu"))
        g.large(t._act(tr("Điều khiển nội dung"), lambda: t.insert_control("text"), "☑"),
                t._menu([(v, lambda k=k: t.insert_control(k)) for k, v in iobj.CONTROLS.items()]), popup=True)

