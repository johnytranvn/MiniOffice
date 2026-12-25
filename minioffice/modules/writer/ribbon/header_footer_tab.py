"""Contextual ribbon tab "Header & Footer": shown while the header/footer is edited on the page."""
from __future__ import annotations

from PySide6.QtWidgets import QDoubleSpinBox, QHBoxLayout, QLabel, QWidget

from minioffice.i18n import tr
from minioffice.modules.writer.ribbon.base import RibbonTab


class HeaderFooterTab(RibbonTab):
    key = "headerfooter"

    @staticmethod
    def title() -> str:
        return tr("Đầu trang & Chân trang")

    def build(self, page) -> None:
        t = self.tab
        c = self.cmd.commands
        a = lambda cid: c[cid].action  # noqa: E731 - short alias
        g = page.group(tr("Đầu & chân trang"))
        g.large(a("hf.edit_header"), t._menu([(tr("Sửa đầu trang"), lambda: t.edit_header_footer("header")),
                                              (tr("Sửa chân trang"), lambda: t.edit_header_footer("footer")),
                                              None,
                                              (tr("Xóa đầu trang"), lambda: t.remove_header_footer("header")),
                                              (tr("Xóa chân trang"), lambda: t.remove_header_footer("footer")),
                                              None,
                                              (tr("Hộp thoại đầu & chân trang..."), t.header_footer_dialog)]))
        g = page.group(tr("Chèn"))
        g.large(t._act(tr("Số trang"), None, "#", cid="hf.page_number"), t._page_number_menu(), popup=True)
        dt = t._menu([])
        for cid in ("hf.date", "hf.time", "hf.today"):
            dt.addAction(a(cid))
        g.large(t._act(tr("Ngày & giờ"), lambda: t.hf_insert("{DATE}"), "📅", cid="hf.datetime"), dt)
        fields = t._menu([])
        for code, _label in t.HF_FIELD_LABELS:
            fields.addAction(a(f"hf.field_{code.lower()}"))
        g.large(t._act(tr("Trường"), lambda: t.hf_insert("{PAGE}"), "{}", cid="hf.field"), fields, popup=True)
        g.large(a("hf.image"))
        g = page.group(tr("Vị trí"))
        t.hf_spins = {}
        for key, label in (("header", tr("Đầu trang cách mép trên:")), ("footer", tr("Chân trang cách mép dưới:"))):
            box = QWidget()
            bl = QHBoxLayout(box)
            bl.setContentsMargins(0, 0, 0, 0)
            bl.setSpacing(4)
            bl.addWidget(QLabel(label))
            spin = QDoubleSpinBox()
            spin.setObjectName(f"hf_{key}_distance")
            spin.setRange(0, 10)
            spin.setDecimals(2)
            spin.setSingleStep(0.1)
            spin.setSuffix(" cm")
            spin.setKeyboardTracking(False)
            spin.setValue(getattr(t.data.session.page, f"{key}_mm") / 10)
            spin.valueChanged.connect(lambda v, key=key: t.set_hf_distance(key, v))
            bl.addWidget(spin)
            t.hf_spins[key] = spin
            t._edit_widgets.append(spin)
            g.widget(box)
            g.new_row()
        g = page.group(tr("Tùy chọn"))
        g.small(a("hf.odd_even"), text=True)
        g.new_row()
        g.small(a("hf.first_page"), text=True)
        g.new_row()
        g.small(a("hf.link_previous"), text=True)
        g = page.group(tr("Đóng"))
        g.large(a("hf.close"))
