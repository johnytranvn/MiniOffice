"""Ribbon tab: Draw (free-hand ink and simple drawing tools)."""
from __future__ import annotations

from PySide6.QtGui import QActionGroup, QColor

from minioffice.i18n import tr
from minioffice.modules.writer import drawing
from minioffice.modules.writer.ribbon.base import RibbonTab


class DrawTab(RibbonTab):
    key = "draw"

    @staticmethod
    def title() -> str:
        return tr("Vẽ")

    def build(self, page) -> None:
        t = self.tab
        self.cmd.current_tab = self.title()
        g = page.group(tr("Công cụ"))
        grp = QActionGroup(t)
        t.draw_actions = {}
        for key in drawing.TOOLS:
            label, glyph = drawing.TOOLS[key]
            tip = tr("Chọn văn bản/đối tượng như bình thường") if key == "select" else \
                tr("Mở khung vẽ với công cụ {v}; bấm \"Chèn\" để đặt hình vẽ vào văn bản", v=label)
            a = t._act(label, lambda _c=False, k=key: t.draw_tool(k), glyph, tip, checkable=True,
                       edit=key != "select")
            grp.addAction(a)
            t.draw_actions[key] = a
            if key in ("select", "pen", "pencil", "highlighter", "eraser"):
                g.large(a)
            else:
                g.small(a, text=True)
                if key in ("line", "circle"):
                    g.new_row()
                elif key == "rect":
                    g.new_column()
        t.draw_actions["select"].setChecked(True)
        g = page.group(tr("Màu và nét"))
        g.small(t._act(tr("Màu bút"), None, "●", tr("Màu dùng khi vẽ")),
                t._color_menu(drawing.PEN_COLORS, lambda c: t.set_draw_color(c or QColor("#000000")), None,
                              tr("Màu bút")), popup=True, text=True)
        g.new_row()
        g.small(t._act(tr("Độ dày nét"), None, "━"),
                t._menu([(f"{w:g} px", lambda w=w: t.set_draw_width(w)) for w in drawing.WIDTHS]), popup=True, text=True)
