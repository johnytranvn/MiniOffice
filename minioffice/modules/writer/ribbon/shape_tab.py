"""Contextual ribbon tab "Định dạng hình": shown while a text box, text art, shape or floating picture is selected."""
from __future__ import annotations

from PySide6.QtCore import QSize, Qt
from PySide6.QtWidgets import QDoubleSpinBox, QGridLayout, QHBoxLayout, QLabel, QMenu, QToolButton, QWidget

from minioffice.i18n import tr
from minioffice.modules.writer import shape_advanced as sa
from minioffice.modules.writer.ribbon.base import RibbonTab
from minioffice.modules.writer.shape_ui import FILL_COLORS, LINE_COLORS, LINE_WIDTHS_PT


class ShapeFormatTab(RibbonTab):
    key = "shapeformat"

    @staticmethod
    def title() -> str:
        return tr("Định dạng hình")

    def build(self, page) -> None:
        t = self.tab
        c = self.cmd.commands
        a = lambda cid: c[cid].action  # noqa: E731 - short alias
        # ---- shape styles
        g = page.group(tr("Kiểu hình"))
        styles = sa.quick_styles()
        g.widget(self._gallery([(f"shp.style_{i}", sa.style_icon(d)) for i, (_l, d) in enumerate(styles[:8])],
                               4, QSize(30, 21)))
        more = QMenu(t)
        for i, (label, d) in enumerate(styles):
            act = more.addAction(sa.style_icon(d), label)
            act.triggered.connect(lambda _c=False, i=i: c[f"shp.style_{i}"].action.trigger())
        g.new_column()
        g.small(t._act(tr("Thêm kiểu"), None, "▤", cid="shp.style_more", edit=False), more, popup=True)
        g.new_column()
        fill = t._color_menu(FILL_COLORS, t.shape_fill, tr("Không tô"), tr("Tô hình"))
        fill.addSeparator()
        grad = fill.addMenu(tr("Chuyển màu"))
        for key, label in (("linear_v", tr("Từ trên xuống")), ("linear_h", tr("Từ trái sang")),
                           ("radial", tr("Tỏa tròn"))):
            grad.addAction(label, lambda k=key: t.shape_gradient(k))
        trans = fill.addMenu(tr("Độ trong suốt"))
        for pct in (0, 25, 50, 75):
            trans.addAction(f"{pct} %", lambda p=pct: t.shape_transparency(p))
        fill.addAction(a("shp.fill_more"))
        g.small(a("shp.fill"), fill, popup=True, text=True)
        g.new_row()
        line = t._color_menu(LINE_COLORS, t.shape_line, tr("Không viền"), tr("Viền hình"))
        line.addSeparator()
        wm = line.addMenu(tr("Độ dày"))
        for pt in LINE_WIDTHS_PT:
            wm.addAction(f"{pt:g} pt", lambda p=pt: t.shape_line_width(p))
        dm = line.addMenu(tr("Nét đứt"))
        for key, label in (("solid", tr("Nét liền")), ("dash", tr("Nét gạch")), ("dot", tr("Nét chấm")),
                           ("dashdot", tr("Gạch chấm"))):
            dm.addAction(label, lambda k=key: t.shape_dash(k))
        g.small(a("shp.outline"), line, popup=True, text=True)
        g.new_row()
        eff = QMenu(t)
        sm = eff.addMenu(tr("Bóng đổ"))
        for key, label in sa.shadow_labels().items():
            sm.addAction(label, lambda k=key: t.shape_shadow(k))
        eff.addAction(tr("Bo tròn góc (bật/tắt)"), t.shape_round)
        g.small(a("shp.effects"), eff, popup=True, text=True)
        # ---- text styles
        g = page.group(tr("Kiểu chữ nghệ thuật"))
        g.widget(self._gallery([(f"shp.text_style_{i}", sa.text_style_icon(d))
                                for i, (_l, d) in enumerate(sa.text_styles())], 3, QSize(24, 20)))
        g.new_column()
        g.small(a("shp.text_fill"), t._color_menu(LINE_COLORS, t.shape_text_color, None, tr("Màu chữ")), popup=True)
        g.new_row()
        g.small(a("shp.text_outline"), t._color_menu(LINE_COLORS, t.shape_text_outline, tr("Không viền chữ"),
                                                     tr("Viền chữ")), popup=True)
        g.new_row()
        g.small(a("shp.text_shadow"))
        # ---- text
        g = page.group(tr("Chữ"))
        dmenu = QMenu(t)
        for key in sa.vert_labels():
            dmenu.addAction(a(f"shp.vert_{key}"))
        g.small(a("shp.text_dir"), dmenu, popup=True, text=True)
        g.new_row()
        vmenu = QMenu(t)
        for key in ("top", "middle", "bottom"):
            vmenu.addAction(a(f"shp.valign_{key}"))
        vmenu.addSeparator()
        vmenu.addAction(a("shp.margins"))
        g.small(a("shp.align_text"), vmenu, popup=True, text=True)
        g.new_row()
        g.small(a("shp.link"), text=True)
        g.new_column()
        g.small(a("shp.autofit"), text=True)
        g.new_row()
        g.small(a("shp.margins"), text=True)
        # ---- accessibility
        g = page.group(tr("Trợ năng"))
        g.large(a("shp.alt_text"))
        # ---- arrange
        g = page.group(tr("Sắp xếp"))
        pos = QMenu(t)
        box = QWidget()
        grid = QGridLayout(box)
        grid.setContentsMargins(6, 6, 6, 6)
        for i, v in enumerate(("top", "middle", "bottom")):
            for j, h in enumerate(("left", "center", "right")):
                b = QToolButton(box)
                b.setDefaultAction(a(f"shp.pos_{v}_{h}"))
                b.setIcon(_pos_icon(v, h))
                b.setIconSize(QSize(26, 30))
                b.setAutoRaise(True)
                b.clicked.connect(pos.close)
                grid.addWidget(b, i, j)
        from PySide6.QtWidgets import QWidgetAction

        wa = QWidgetAction(pos)
        wa.setDefaultWidget(box)
        pos.addAction(wa)
        pos.addSeparator()
        pos.addAction(a("shp.position_more"))
        g.large(a("shp.position"), pos, popup=True)
        wrap = QMenu(t)
        for cid in ("obj.wrap_inline", "shp.wrap_square", "shp.wrap_tight", "shp.wrap_topbottom", "obj.wrap_behind",
                    "obj.wrap_front"):
            wrap.addAction(a(cid))
        wrap.addSeparator()
        wrap.addAction(a("shp.wrap_more"))
        g.large(a("shp.wrap"), wrap, popup=True)
        g.new_column()
        fwd = QMenu(t)
        fwd.addAction(a("obj.arrange_forward"))
        fwd.addAction(a("obj.arrange_front"))
        g.small(a("obj.arrange_forward"), fwd, text=True)
        g.new_row()
        back = QMenu(t)
        back.addAction(a("obj.arrange_backward"))
        back.addAction(a("obj.arrange_back"))
        g.small(a("obj.arrange_backward"), back, text=True)
        g.new_row()
        g.small(a("shp.selection_pane"), text=True)
        g.new_column()
        al = QMenu(t)
        for k in ("left", "center", "right", None, "top", "middle", "bottom"):
            if k is None:
                al.addSeparator()
            else:
                al.addAction(a(f"obj.align_{k}"))
        g.small(t._act(tr("Căn"), None, "⫷", cid="shp.align", edit=False), al, popup=True)
        g.new_row()
        g.small(a("shp.group"))
        g.new_row()
        rot = QMenu(t)
        for cid in ("obj.rotate_cw", "obj.rotate_ccw", None, "obj.flip_h", "obj.flip_v", None, "shp.rotate_more"):
            if cid is None:
                rot.addSeparator()
            else:
                rot.addAction(a(cid))
        g.small(t._act(tr("Xoay"), None, "↻", cid="shp.rotate", edit=False), rot, popup=True)
        # ---- size
        g = page.group(tr("Kích thước"))
        for name, glyph, tip, which in (("shp_h_spin", "↕", tr("Chiều cao"), "h"),
                                        ("shp_w_spin", "↔", tr("Chiều rộng"), "w")):
            spin = QDoubleSpinBox()
            spin.setObjectName(name)
            spin.setRange(0.2, 60)
            spin.setDecimals(2)
            spin.setSingleStep(0.1)
            spin.setSuffix(" cm")
            spin.setKeyboardTracking(False)
            spin.setToolTip(tip)
            spin.setFixedWidth(82)
            spin.valueChanged.connect(lambda v, w=which: t.set_float_size_cm(w, v))
            t._edit_widgets.append(spin)
            setattr(t, name, spin)
            row = QWidget()
            rl = QHBoxLayout(row)
            rl.setContentsMargins(0, 0, 0, 0)
            rl.setSpacing(3)
            lab = QLabel(glyph)
            lab.setToolTip(tip)
            rl.addWidget(lab)
            rl.addWidget(spin)
            g.widget(row)
            g.new_row()
        g.small(a("shp.size_more"), text=True)
        t.sync_shape_tab()

    def _gallery(self, items, per_row: int, icon: QSize) -> QWidget:
        box = QWidget()
        grid = QGridLayout(box)
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setSpacing(1)
        for i, (cid, ico) in enumerate(items):
            b = QToolButton(box)
            b.setDefaultAction(self.cmd.commands[cid].action)
            b.setIcon(ico)
            b.setIconSize(icon)
            b.setAutoRaise(True)
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
            b.setObjectName(cid.replace(".", "_"))
            grid.addWidget(b, i // per_row, i % per_row)
        return box


def _pos_icon(v: str, h: str):
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QColor, QIcon, QPainter, QPen, QPixmap

    pm = QPixmap(26, 30)
    pm.fill(QColor("#FFFFFF"))
    p = QPainter(pm)
    p.setPen(QPen(QColor("#9AA4B2"), 1))
    p.drawRect(QRectF(0.5, 0.5, 25, 29))
    p.setPen(QPen(QColor("#C8CED8"), 1))
    for y in range(5, 28, 3):
        p.drawLine(4, y, 22, y)
    x = {"left": 3, "center": 9, "right": 15}[h]
    y = {"top": 3, "middle": 11, "bottom": 19}[v]
    p.fillRect(QRectF(x, y, 8, 8), QColor("#3B6BC2"))
    p.end()
    return QIcon(pm)
