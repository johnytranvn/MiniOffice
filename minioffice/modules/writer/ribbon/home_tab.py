"""Ribbon tab: home."""
from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtGui import QActionGroup, QColor, QTextListFormat
from PySide6.QtWidgets import QComboBox, QFontComboBox

from minioffice.i18n import tr
from minioffice.modules.writer import chrome as wc
from minioffice.modules.writer import dialogs as wd
from minioffice.modules.writer.constants import FONT_SIZES, HIGHLIGHTS, SHADES, TEXT_COLORS
from minioffice.modules.writer.ribbon.base import RibbonTab


class HomeTab(RibbonTab):
    key = "home"
    eager = True  # font/bold/style controls are kept in sync with the caret

    @staticmethod
    def title() -> str:
        return tr("Trang đầu")

    def build(self, page) -> None:
        t = self.tab
        self.cmd.current_tab = self.title()
        g = page.group(tr("Bộ nhớ tạm"))
        paste = t._act(tr("Dán"), lambda: t.editor.paste(), "📋", shortcut=None)
        g.large(paste, t._menu([(tr("Dán (giữ định dạng)"), lambda: t.editor.paste()),
                                   (tr("Dán chỉ văn bản"), t.paste_plain)]))
        g.small(t._act(tr("Cắt"), lambda: t.editor.cut(), "✂"), text=True)
        g.new_row()
        g.small(t._act(tr("Sao chép"), lambda: t.editor.copy(), "⧉", edit=False), text=True)
        g.new_row()
        t.act_painter = t._act(tr("Chổi định dạng"), t.toggle_format_painter, "🖌",
                                     tr("Sao chép định dạng: bấm rồi bôi đen chữ cần áp dụng (Esc để hủy)"),
                                     checkable=True)
        g.small(t.act_painter, text=True)

        g = page.group(tr("Phông chữ"))
        t.font_box = QFontComboBox()
        t.font_box.setMaximumWidth(170)
        t.font_box.setToolTip(tr('Phông chữ'))
        t.font_box.currentFontChanged.connect(lambda f: t._merge(family=f.family()))
        g.widget(t.font_box, 4)
        t.size_box = QComboBox()
        t.size_box.setEditable(True)
        for s in FONT_SIZES:
            t.size_box.addItem(f"{s:g}")
        t.size_box.setMaximumWidth(62)
        t.size_box.setToolTip(tr('Cỡ chữ'))
        t.size_box.textActivated.connect(t._set_size)
        g.widget(t.size_box, 1)
        t._edit_widgets += [t.font_box, t.size_box]
        g.small(t._act(tr("Tăng cỡ chữ"), lambda: t._grow(1), "A⁺", shortcut="Ctrl+]"))
        g.small(t._act(tr("Giảm cỡ chữ"), lambda: t._grow(-1), "A⁻", shortcut="Ctrl+["))
        case_btn = t._act(tr("Đổi kiểu chữ hoa/thường"), None, "Aa")
        g.small(case_btn, t._case_menu(), popup=True)
        g.small(t._act(tr("Xóa định dạng"), t.clear_formatting, "⌫", tr("Xóa định dạng ký tự của phần chọn"),
                          shortcut="Ctrl+Space"))
        g.new_row()
        t.act_bold = t._act(tr("In đậm"), lambda c: t._merge(bold=c), "B", shortcut="Ctrl+B",
                                  checkable=True, bold=True)
        t.act_italic = t._act(tr("In nghiêng"), lambda c: t._merge(italic=c), "I", shortcut="Ctrl+I",
                                    checkable=True, italic=True)
        t.act_under = t._act(tr("Gạch chân"), lambda c: t._merge(underline=c), "U", shortcut="Ctrl+U",
                                   checkable=True, underline=True)
        t.act_strike = t._act(tr("Gạch ngang"), lambda c: t._merge(strike=c), "S̶", shortcut="Ctrl+Shift+X",
                                    checkable=True)
        t.act_sup = t._act(tr("Chỉ số trên"), lambda c: t._valign("sup" if c else ""), "x²",
                                 shortcut="Ctrl+Shift+=", checkable=True)
        t.act_sub = t._act(tr("Chỉ số dưới"), lambda c: t._valign("sub" if c else ""), "x₂",
                                 shortcut="Ctrl+=", checkable=True)
        for a in (t.act_bold, t.act_italic, t.act_under, t.act_strike, t.act_sup, t.act_sub):
            g.small(a)
        hl = t._act(tr("Màu tô sáng"), lambda: t._merge(background=QColor(HIGHLIGHTS[0])), "🖍")
        g.small(hl, t._color_menu(HIGHLIGHTS, lambda c: t._merge(background=c, clear_background=c is None),
                                     tr("Không tô sáng"), tr('Màu tô sáng')))
        fc = t._act(tr("Màu chữ"), lambda: t._merge(color=QColor("#C00000")), "A", underline=True)
        g.small(fc, t._color_menu(TEXT_COLORS, lambda c: t._merge(color=c or QColor("#000000")),
                                     tr("Tự động (đen)"), tr('Màu chữ')))

        g = page.group(tr("Đoạn văn"))
        bul = t._act(tr("Danh sách dấu chấm"), lambda: t._list(QTextListFormat.Style.ListDisc), "•≡")
        g.small(bul, t._menu([("•  " + tr("Chấm tròn"), lambda: t._list(QTextListFormat.Style.ListDisc)),
                                 ("◦  " + tr("Vòng tròn"), lambda: t._list(QTextListFormat.Style.ListCircle)),
                                 ("▪  " + tr("Ô vuông"), lambda: t._list(QTextListFormat.Style.ListSquare))]))
        num = t._act(tr("Danh sách đánh số"), lambda: t._list(QTextListFormat.Style.ListDecimal), "1≡")
        g.small(num, t._menu([("1. 2. 3.", lambda: t._list(QTextListFormat.Style.ListDecimal)),
                                 ("a. b. c.", lambda: t._list(QTextListFormat.Style.ListLowerAlpha)),
                                 ("A. B. C.", lambda: t._list(QTextListFormat.Style.ListUpperAlpha)),
                                 ("i. ii. iii.", lambda: t._list(QTextListFormat.Style.ListLowerRoman)),
                                 ("I. II. III.", lambda: t._list(QTextListFormat.Style.ListUpperRoman))]))
        g.small(t._act(tr("Giảm thụt lề"), lambda: t._indent(-1), "⇤"))
        g.small(t._act(tr("Tăng thụt lề"), lambda: t._indent(1), "⇥"))
        ls = t._act(tr("Giãn dòng"), None, "↕")
        g.small(ls, t._menu([(f"{v / 100:g}", lambda v=v: t._line_spacing(v)) for v in wd.LINE_SPACINGS]
                               + [None, (tr("Thêm khoảng cách trước đoạn"), lambda: t._para_space(before=12)),
                                     (tr("Thêm khoảng cách sau đoạn"), lambda: t._para_space(after=12)),
                                     (tr("Bỏ khoảng cách trước/sau đoạn"), lambda: t._para_space(0, 0))]),
                popup=True)
        srt = t._act(tr("Sắp xếp đoạn"), None, "⇅")
        g.small(srt, t._menu([(tr("Sắp xếp A → Z"), lambda: t.sort_paragraphs(False)),
                                 (tr("Sắp xếp Z → A"), lambda: t.sort_paragraphs(True))]), popup=True)
        g.new_row()
        grp = QActionGroup(t)
        t.align_actions = {}
        for text, glyph, al, sc in ((tr('Căn trái'), "⫷", Qt.AlignmentFlag.AlignLeft, "Ctrl+L"),
                                    (tr('Căn giữa'), "☰", Qt.AlignmentFlag.AlignHCenter, "Ctrl+E"),
                                    (tr('Căn phải'), "⫸", Qt.AlignmentFlag.AlignRight, "Ctrl+R"),
                                    (tr('Căn đều'), "≣", Qt.AlignmentFlag.AlignJustify, "Ctrl+J")):
            a = t._act(text, lambda _c=False, al=al: t._align(al), glyph, shortcut=sc, checkable=True)
            grp.addAction(a)
            t.align_actions[al] = a
            g.small(a)
        shade = t._act(tr("Tô nền đoạn"), lambda: t._shade(QColor(SHADES[2])), "▨")
        g.small(shade, t._color_menu(SHADES, t._shade, tr("Không tô nền"), tr("Tô nền đoạn")))
        borders = self.prototype("borders", tr("Đường viền"), None, "▢",
                                 tr("Có: đường kẻ dưới đoạn, bật/tắt viền bảng. Chưa có: viền bốn phía quanh đoạn văn."))
        g.small(borders, t._menu([(tr("Đường kẻ dưới đoạn"), t.insert_hr),
                                  (tr("Viền bảng: bật"), lambda: t.set_table_borders(True)),
                                  (tr("Viền bảng: tắt"), lambda: t.set_table_borders(False))]), popup=True)
        t.act_marks = t._act(tr("Hiện ký tự định dạng"), t.show_marks, "¶", shortcut="Ctrl+Shift+8",
                                   checkable=True, edit=False)
        g.small(t.act_marks)
        g.new_column()
        g.large(t._act(tr("Đoạn văn..."), t.paragraph_dialog, "¶", tr("Thụt lề, khoảng cách, giãn dòng")))

        g = page.group(tr("Kiểu"))
        t.style_actions = {}
        for level, sc in ((0, "Ctrl+Alt+0"), (1, "Ctrl+Alt+1"), (2, "Ctrl+Alt+2"), (3, "Ctrl+Alt+3")):
            text = tr("Thường") if level == 0 else tr("Tiêu đề {n}", n=level)
            t.style_actions[level] = t._act(text, lambda level=level: t._set_heading(level), shortcut=sc)
        t.gallery = wc.StyleGallery(t.style_actions)
        g.widget(t.gallery)

        g = page.group(tr("Chỉnh sửa"))
        g.small(t._act(tr("Tìm"), t.show_find, "🔍", tr("Tìm trong văn bản") + " (Ctrl+F)", edit=False), text=True)
        g.new_row()
        g.small(t._act(tr("Thay thế"), t.show_replace, "⇆", tr("Tìm và thay thế"), shortcut="Ctrl+H", edit=False),
                text=True)
        g.new_row()
        g.small(t._act(tr("Chọn tất cả"), lambda: t.editor.selectAll(), "⬚", edit=False), text=True)
        g.new_column()
        g.small(t._act(tr("Dọn văn bản"), None, "⌧"),
                t._menu([(tr("Xóa đoạn trống"), t.remove_empty_paragraphs),
                         (tr("Xóa khoảng trắng thừa"), t.collapse_spaces),
                         (tr("Ngắt dòng → ngắt đoạn"), t.line_breaks_to_paragraphs)]), popup=True, text=True)

