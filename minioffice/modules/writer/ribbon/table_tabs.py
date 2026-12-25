"""Contextual ribbon tabs shown while the caret is in a table: "Thiết kế bảng" and "Bố cục bảng"."""
from __future__ import annotations

from PySide6.QtCore import QSize, Qt
from PySide6.QtWidgets import QComboBox, QDoubleSpinBox, QGridLayout, QHBoxLayout, QLabel, QMenu, QToolButton, QWidget

from minioffice.i18n import tr
from minioffice.modules.writer import table_advanced as ta
from minioffice.modules.writer.ribbon.base import RibbonTab
from minioffice.modules.writer.table_ui import PEN_COLORS, SHADES


class TableDesignTab(RibbonTab):
    key = "tabledesign"

    @staticmethod
    def title() -> str:
        return tr("Thiết kế bảng")

    def build(self, page) -> None:
        t = self.tab
        c = self.cmd.commands
        a = lambda cid: c[cid].action  # noqa: E731 - short alias
        g = page.group(tr("Tùy chọn kiểu bảng"))
        for i, (key, _bit) in enumerate(ta.LOOK_OPTIONS):
            g.small(a(f"tbl.look_{key}"), text=True)
            if i % 3 == 2:
                g.new_column()
            else:
                g.new_row()
        g = page.group(tr("Kiểu bảng"))
        box = QWidget()
        grid = QGridLayout(box)
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setSpacing(2)
        keys = list(ta.styles())
        t.table_style_buttons = {}
        for i, key in enumerate(keys[:6]):
            b = QToolButton(box)
            b.setDefaultAction(a(f"tbl.style_{key}"))
            b.setIcon(ta.style_icon(key))
            b.setIconSize(QSize(46, 30))
            b.setAutoRaise(True)
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
            b.setObjectName(f"table_style_{key}")
            grid.addWidget(b, i // 3, i % 3)
            t.table_style_buttons[key] = b
        g.widget(box)
        more = QMenu(t)
        for key in keys:
            act = more.addAction(ta.style_icon(key), ta.styles()[key]["label"])
            act.triggered.connect(lambda _c=False, k=key: c[f"tbl.style_{k}"].action.trigger())
        more.addSeparator()
        more.addAction(a("tbl.style_clear"))
        g.new_column()
        g.large(t._act(tr("Tất cả kiểu"), None, "▤", cid="tbl.style_more", edit=False), more, popup=True)
        g = page.group(tr("Tô nền"))
        t._refresh_shade_icon()
        g.large(a("tbl.shading"), t._color_menu(SHADES, t.shade_table_cells, tr("Không tô nền"), tr("Tô nền ô")))
        g = page.group(tr("Đường viền"))
        styles_menu = QMenu(t)
        for style, label in ta.line_style_labels().items():
            for w in (0.5, 1.5):
                styles_menu.addAction(f"{label} {w:g} pt", lambda s=style, w=w: t.set_table_pen(s, w))
        g.large(a("tbl.border_styles"), styles_menu, popup=True)
        g.new_column()
        combo = QComboBox()
        combo.setObjectName("table_pen_style")
        for key, label in ta.line_style_labels().items():
            combo.addItem(label, key)
        combo.currentIndexChanged.connect(lambda _i: t.set_table_pen(style=combo.currentData()))
        combo.setToolTip(tr("Kiểu nét viền"))
        t.tbl_style_combo = combo
        g.widget(combo)
        g.new_row()
        wcombo = QComboBox()
        wcombo.setObjectName("table_pen_width")
        for pt in ta.PEN_WIDTHS:
            wcombo.addItem(f"{pt:g} pt", pt)
        wcombo.setCurrentIndex(1)
        wcombo.currentIndexChanged.connect(lambda _i: t.set_table_pen(width=float(wcombo.currentData())))
        wcombo.setToolTip(tr("Độ dày nét viền"))
        t.tbl_width_combo = wcombo
        g.widget(wcombo)
        g.new_row()
        g.small(a("tbl.pen_color"), t._color_menu(PEN_COLORS, lambda col: t.set_table_pen(
            color=col.name() if col is not None else "#000000"), None, tr("Màu bút")), popup=True, text=True)
        g.new_column()
        bmenu = QMenu(t)
        for key in ta.BORDER_CHOICES:
            bmenu.addAction(a(f"tbl.border_{key}"))
        g.large(a("tbl.borders"), bmenu)
        g.large(a("tbl.border_painter"))
        g = page.group(tr("Thuộc tính"))
        g.large(t._act(tr("Viền & nền..."), lambda: t.table_properties("borders"), "▣", cid="tbl.borders_dialog",
                       tip=tr("Mở thẻ Viền & nền của Thuộc tính bảng")))


class TableLayoutTab(RibbonTab):
    key = "tablelayout"

    @staticmethod
    def title() -> str:
        return tr("Bố cục bảng")

    def build(self, page) -> None:
        t = self.tab
        c = self.cmd.commands
        a = lambda cid: c[cid].action  # noqa: E731 - short alias
        ta_ = t.table_action
        g = page.group(tr("Bảng"))
        sel = QMenu(t)
        for k in ("select_cell", "select_row", "select_column", "select_table"):
            sel.addAction(ta_(k))
        g.small(t._act(tr("Chọn"), None, "⬚", cid="tbl.select", edit=False), sel, popup=True, text=True)
        g.new_row()
        g.small(a("tbl.gridlines"), text=True)
        g.new_row()
        g.small(a("tbl.properties"), text=True)
        g = page.group(tr("Vẽ"))
        g.small(ta_("draw"), text=True)
        g.new_row()
        g.small(ta_("erase"), text=True)
        g = page.group(tr("Hàng & cột"))
        dmenu = QMenu(t)
        for k in ("del_row", "del_col", "del_table"):
            dmenu.addAction(ta_(k))
        g.large(t._act(tr("Xóa"), None, "✕", cid="tbl.delete"), dmenu, popup=True)
        g.large(ta_("row_above"))
        g.new_column()
        g.small(ta_("row_below"), text=True)
        g.new_row()
        g.small(ta_("col_left"), text=True)
        g.new_row()
        g.small(ta_("col_right"), text=True)
        g = page.group(tr("Gộp"))
        g.small(ta_("merge"), text=True)
        g.new_row()
        g.small(ta_("split"), text=True)
        g.new_row()
        g.small(a("tbl.split_table"), text=True)
        g = page.group(tr("Kích thước ô"))
        t.tbl_height_spin = self._spin("table_row_height", tr("Chiều cao hàng tối thiểu"), t.set_row_height_cm)
        t.tbl_width_spin = self._spin("table_col_width", tr("Chiều rộng cột"), t.set_column_width_cm)
        for glyph, spin in (("↕", t.tbl_height_spin), ("↔", t.tbl_width_spin)):
            row = QWidget()
            rl = QHBoxLayout(row)
            rl.setContentsMargins(0, 0, 0, 0)
            rl.setSpacing(3)
            lab = QLabel(glyph)
            lab.setToolTip(spin.toolTip())
            rl.addWidget(lab)
            rl.addWidget(spin)
            g.widget(row)
            g.new_row()
        amenu = QMenu(t)
        for k in ("content", "window", "fixed"):
            amenu.addAction(a(f"tbl.autofit_{k}"))
        g.small(t._act(tr("Tự khớp"), None, "↔", cid="tbl.autofit"), amenu, popup=True, text=True)
        g.new_column()
        g.small(ta_("distribute_rows"), text=False)
        g.new_row()
        g.small(ta_("distribute_cols"), text=False)
        g = page.group(tr("Căn lề"))
        box = QWidget()
        grid = QGridLayout(box)
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setSpacing(1)
        for i, v in enumerate(("top", "middle", "bottom")):
            for j, h in enumerate(("left", "center", "right")):
                b = QToolButton(box)
                b.setDefaultAction(a(f"tbl.align_{v}_{h}"))
                b.setIcon(_align_icon(v, h))
                b.setIconSize(QSize(18, 18))
                b.setAutoRaise(True)
                b.setObjectName(f"table_align_{v}_{h}")
                grid.addWidget(b, i, j)
        g.widget(box)
        g.new_column()
        dir_menu = QMenu(t)
        dir_menu.addAction(ta_("textdir_90"))
        dir_menu.addAction(ta_("textdir_270"))
        g.large(t._act(tr("Hướng chữ"), None, "⤾", cid="tbl.textdir", edit=False), dir_menu, popup=True)
        g.large(a("tbl.cell_margins"))
        g = page.group(tr("Dữ liệu"))
        g.small(a("tbl.sort"), text=True)
        g.new_row()
        g.small(a("tbl.repeat_header"), text=True)
        g.new_row()
        g.small(ta_("table_to_text"), text=True)
        g.new_column()
        g.large(a("tbl.formula"))
        t.sync_table_tabs()

    def _spin(self, name: str, tip: str, slot) -> QDoubleSpinBox:
        s = QDoubleSpinBox()
        s.setObjectName(name)
        s.setRange(0.1, 50)
        s.setDecimals(2)
        s.setSingleStep(0.1)
        s.setSuffix(" cm")
        s.setKeyboardTracking(False)
        s.setToolTip(tip)
        s.setFixedWidth(82)
        s.valueChanged.connect(slot)
        self.tab._edit_widgets.append(s)
        return s


def _align_icon(v: str, h: str):
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QColor, QIcon, QPainter, QPen, QPixmap

    pm = QPixmap(18, 18)
    pm.fill(QColor(0, 0, 0, 0))
    p = QPainter(pm)
    p.setPen(QPen(QColor("#9AA4B2"), 1))
    p.drawRect(QRectF(0.5, 0.5, 17, 17))
    p.setPen(QPen(QColor("#2F5597"), 1.6))
    y0 = {"top": 4, "middle": 7, "bottom": 10}[v]
    for k, w in enumerate((10, 7)):
        x0 = {"left": 3, "center": (18 - w) / 2, "right": 15 - w}[h]
        y = y0 + k * 3
        p.drawLine(int(x0), y, int(x0 + w), y)
    p.end()
    return QIcon(pm)
