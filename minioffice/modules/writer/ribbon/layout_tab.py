"""Ribbon tab: layout."""
from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QDoubleSpinBox, QHBoxLayout, QLabel, QWidget

from minioffice.i18n import tr
from minioffice.modules.writer import dialogs as wd
from minioffice.modules.writer.constants import PAGE_COLORS
from minioffice.modules.writer.docx_session import PAPER_SIZES_MM
from minioffice.modules.writer.ribbon.base import RibbonTab


class LayoutTab(RibbonTab):
    key = "layout"

    @staticmethod
    def title() -> str:
        return tr("Bố cục")

    def build(self, page) -> None:
        t = self.tab
        self.cmd.current_tab = self.title()
        g = page.group(tr("Thiết lập trang"))
        g.large(t._act(tr("Lề"), None, "▭"),
                t._menu([(wd.margin_preset_label(k), lambda k=k: t.set_margins(*wd.MARGIN_PRESETS[k]))
                            for k in wd.MARGIN_PRESETS] + [None, (tr("Lề tùy chỉnh..."), t.page_setup_dialog)]),
                popup=True)
        t.margin_spins = {}
        for key, label in (("top", tr("Trên:")), ("bottom", tr("Dưới:")), ("left", tr("Trái:")), ("right", tr("Phải:"))):
            box = QWidget()
            bl = QHBoxLayout(box)
            bl.setContentsMargins(0, 0, 0, 0)
            bl.setSpacing(2)
            lab = QLabel(label)
            lab.setMinimumWidth(36)
            bl.addWidget(lab)
            spin = QDoubleSpinBox()
            spin.setRange(0, 10)
            spin.setDecimals(2)
            spin.setSingleStep(0.1)
            spin.setSuffix(" cm")
            spin.setKeyboardTracking(False)
            spin.valueChanged.connect(lambda _v, key=key: t._margin_spin_changed(key))
            bl.addWidget(spin)
            t.margin_spins[key] = spin
            t._edit_widgets.append(spin)
            g.widget(box)
            if key == "bottom":
                g.new_row()
        g.new_column()
        g.small(t._act(tr("Hướng giấy"), None, "⟲"),
                t._menu([(tr("Dọc"), lambda: t.set_orientation(False)),
                            (tr("Ngang"), lambda: t.set_orientation(True))]), popup=True, text=True)
        g.new_row()
        g.small(t._act(tr("Khổ giấy"), None, "🗎"),
                t._menu([(f"{n} ({w:g} × {h:g} mm)", lambda n=n: t.set_paper(n)) for n, (w, h) in PAPER_SIZES_MM.items()]
                           + [None, (tr("Khổ tùy chỉnh..."), t.page_setup_dialog)]), popup=True, text=True)
        g.new_column()
        g.large(t._act(tr("Thiết lập trang..."), t.page_setup_dialog, "⚙"))
        g = page.group(tr("Nền trang"))
        g.large(t._act(tr("Màu trang"), None, "🎨"),
                t._color_menu(PAGE_COLORS[1:], t.set_page_color, tr("Không màu"), tr("Màu trang")), popup=True)
        g = page.group(tr("Ngắt"))
        g.large(t._act(tr("Ngắt"), t._page_break, "⤓", tr("Ngắt trang")),
                t._menu([(tr("Ngắt trang"), t._page_break), (tr("Ngắt dòng"), t.insert_line_break),
                         (tr("Trang trống"), t.insert_blank_page)]))
        g.small(t._act(tr("Cột"), None, "▥", tr("Chia văn bản thành nhiều cột")),
                self._menu(["layout.columns_one", "layout.columns_two", "layout.columns_three", "layout.columns_left",
                            "layout.columns_right", None, "layout.columns_more"]), popup=True, text=True)
        g.new_row()
        g.small(t._act(tr("Số dòng"), None, "≣", tr("Đánh số dòng ở lề trái")),
                self._menu(["layout.ln_none", "layout.ln_continuous", "layout.ln_page", "layout.ln_section", None,
                            "layout.ln_suppress", None, "layout.ln_options"]), popup=True, text=True)
        g.new_row()
        g.small(t._act(tr("Ngắt từ"), None, "‐", tr("Ngắt từ dài ở cuối dòng bằng dấu gạch nối")),
                self._menu(["layout.hyph_none", "layout.hyph_auto", "layout.hyph_manual", None,
                            "layout.hyph_options"]), popup=True, text=True)
        g = page.group(tr("Đoạn văn"))
        t.para_spins = {}
        for key, label, suffix, hi in (("left", tr("Thụt trái:"), " cm", 20), ("right", tr("Thụt phải:"), " cm", 20),
                                       ("before", tr("Trước:"), " pt", 200), ("after", tr("Sau:"), " pt", 200)):
            box = QWidget()
            bl = QHBoxLayout(box)
            bl.setContentsMargins(0, 0, 0, 0)
            bl.setSpacing(2)
            lab = QLabel(label)
            lab.setMinimumWidth(62)
            bl.addWidget(lab)
            spin = QDoubleSpinBox()
            spin.setRange(0, hi)
            spin.setDecimals(2 if suffix == " cm" else 0)
            spin.setSingleStep(0.25 if suffix == " cm" else 6)
            spin.setSuffix(suffix)
            spin.setKeyboardTracking(False)
            spin.valueChanged.connect(lambda v, key=key: t.set_paragraph_value(key, v))
            bl.addWidget(spin)
            t.para_spins[key] = spin
            t._edit_widgets.append(spin)
            g.widget(box)
            if key == "right":
                g.new_column()
            else:
                g.new_row()
        g = page.group(tr("Sắp xếp"))
        inline = tr("Hình, ảnh, biểu đồ của MiniWriter nằm cùng dòng chữ (inline); chưa có đối tượng trôi nổi nên "
                    "chưa có chữ chạy quanh và thứ tự lớp. Đối tượng trôi nổi trong file Word được giữ nguyên.")
        g.small(self.missing("wrap", tr("Ngắt dòng quanh hình"), "⊡", inline), text=True)
        g.new_row()
        g.small(self.missing("group", tr("Nhóm"), "⧈", inline), text=True)
        g.new_column()
        g.small(self.missing("forward", tr("Đưa lên trên"), "⬒", inline), text=True)
        g.new_row()
        g.small(self.missing("backward", tr("Đưa xuống dưới"), "⬓", inline), text=True)
        g.new_column()
        g.small(t._act(tr("Căn đối tượng"), None, "⫶", tr("Căn đoạn chứa hình/ảnh đang chọn")),
                t._menu([(tr("Căn trái"), lambda: t._align(Qt.AlignmentFlag.AlignLeft)),
                         (tr("Căn giữa"), lambda: t._align(Qt.AlignmentFlag.AlignHCenter)),
                         (tr("Căn phải"), lambda: t._align(Qt.AlignmentFlag.AlignRight))]), popup=True, text=True)
        g.new_row()
        g.small(t._act(tr("Xoay"), None, "⟳", tr("Xoay/lật ảnh đang chọn")),
                t._menu([(tr("Xoay phải 90°"), lambda: t.rotate_picture(90)),
                         (tr("Xoay trái 90°"), lambda: t.rotate_picture(-90)),
                         (tr("Lật ngang"), lambda: t.rotate_picture("h")),
                         (tr("Lật dọc"), lambda: t.rotate_picture("v"))]), popup=True, text=True)
        t.apply_page_view()
        t._sync_block()

    def _menu(self, ids):
        from PySide6.QtWidgets import QMenu

        menu = QMenu(self.tab)
        for cid in ids:
            if cid is None:
                menu.addSeparator()
            else:
                menu.addAction(self.cmd.commands[cid].action)
        return menu
