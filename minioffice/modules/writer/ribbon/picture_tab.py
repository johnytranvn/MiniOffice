"""Contextual ribbon tab "Định dạng ảnh" (Picture Format): shown while a picture is selected, inline or floating."""
from __future__ import annotations

from PySide6.QtCore import QSize, Qt
from PySide6.QtWidgets import (QDoubleSpinBox, QGridLayout, QHBoxLayout, QLabel, QMenu, QToolButton, QWidget,
                               QWidgetAction)

from minioffice.i18n import tr
from minioffice.modules.writer import picture_fx as pf
from minioffice.modules.writer.picture_ui import (BC_STEPS, BORDER_COLORS, BORDER_WIDTHS, GLOW_COLORS,
                                                  SAT_PRESETS, SHARP_PRESETS, TEMP_PRESETS, TRANS_PRESETS)
from minioffice.modules.writer.ribbon.base import RibbonTab
from minioffice.modules.writer.ribbon.shape_tab import _pos_icon


class PictureFormatTab(RibbonTab):
    key = "pictureformat"

    @staticmethod
    def title() -> str:
        return tr("Định dạng ảnh")

    def build(self, page) -> None:
        t = self.tab
        c = self.cmd.commands
        a = lambda cid: c[cid].action  # noqa: E731 - short alias

        def menu(cids) -> QMenu:
            m = QMenu(t)
            for cid in cids:
                if cid is None:
                    m.addSeparator()
                else:
                    m.addAction(a(cid))
            return m

        # ---- adjust
        g = page.group(tr("Điều chỉnh"))
        g.large(a("pic.remove_bg"), menu(["pic.remove_bg_15", "pic.remove_bg_35", "pic.remove_bg_60", None,
                                          "pic.keep_bg"]), popup=True)
        corr = QMenu(t)
        sh = corr.addMenu(tr("Làm nét / làm mềm"))
        for v in SHARP_PRESETS:
            sh.addAction(a(f"pic.sharpen_{v}"))
        corr.addSection(tr("Độ sáng / Độ tương phản"))
        corr.addAction(self._grid_action(corr, [[f"pic.bc_{b}_{cc}" for cc in BC_STEPS] for b in BC_STEPS]))
        corr.addSeparator()
        corr.addAction(a("pic.format_dialog"))
        g.large(a("pic.corrections"), corr, popup=True)
        col = QMenu(t)
        sm = col.addMenu(tr("Độ bão hòa"))
        for v in SAT_PRESETS:
            sm.addAction(a(f"pic.sat_{v}"))
        tm = col.addMenu(tr("Nhiệt độ màu"))
        for v in TEMP_PRESETS:
            tm.addAction(a(f"pic.temp_{v}"))
        col.addSection(tr("Tô màu lại"))
        for i in range(len(pf.recolor_labels())):
            col.addAction(a(f"pic.recolor_{i}"))
        col.addSeparator()
        col.addAction(a("pic.format_dialog"))
        g.large(a("pic.color"), col, popup=True)
        art = menu([f"pic.art_{k}" for k in pf.artistic_labels()] + [None, "pic.format_dialog"])
        g.new_column()
        g.small(a("pic.artistic"), art, popup=True, text=True)
        g.new_row()
        g.small(a("pic.transparency"), menu([f"pic.trans_{v}" for v in TRANS_PRESETS]), popup=True, text=True)
        g.new_row()
        g.small(a("pic.compress"), text=True)
        g.new_column()
        g.small(a("pic.change"), menu(["pic.change_file", "pic.change_clipboard"]), popup=True, text=True)
        g.new_row()
        g.small(a("pic.reset"), menu(["pic.reset", "pic.reset_size"]), text=True)
        # ---- border and effects (the picture style gallery was removed in 1.9.1)
        g = page.group(tr("Viền và hiệu ứng"))
        border = t._color_menu(BORDER_COLORS, lambda q: t.pic_border_color(q.name() if q is not None else None),
                               tr("Không viền"), tr("Viền ảnh"))
        border.addSeparator()
        wm = border.addMenu(tr("Độ dày"))
        for w in BORDER_WIDTHS:
            wm.addAction(tr("{v} %", v=f"{w:g}"), t._on_pic(lambda w=w: t.pic_border_width(w)))
        dm = border.addMenu(tr("Nét đứt"))
        for key, label in (("solid", tr("Nét liền")), ("dash", tr("Nét gạch")), ("dot", tr("Nét chấm")),
                           ("dashdot", tr("Gạch chấm"))):
            dm.addAction(label, t._on_pic(lambda k=key: t.pic_border_dash(k)))
        g.small(a("pic.border"), border, popup=True, text=True)
        g.new_row()
        eff = QMenu(t)
        shm = eff.addMenu(tr("Bóng đổ"))
        for key, label in pf.shadow_labels().items():
            shm.addAction(label, t._on_pic(lambda k=key: t.pic_fx({"shadow": k})))
        rm = eff.addMenu(tr("Phản chiếu"))
        for v, label in ((0.0, tr("Không phản chiếu")), (0.2, tr("Phản chiếu ngắn")), (0.35, tr("Phản chiếu vừa")),
                         (0.5, tr("Phản chiếu dài"))):
            rm.addAction(label, t._on_pic(lambda v=v: t.pic_fx({"reflection": v})))
        gm = eff.addMenu(tr("Phát sáng"))
        gm.addAction(tr("Không phát sáng"), t._on_pic(lambda: t.pic_fx({"glow": 0.0})))
        for colr in GLOW_COLORS:
            for size in (3.0, 6.0):
                gm.addAction(tr("{c}, {n} %", c=colr, n=f"{size:g}"),
                             t._on_pic(lambda cl=colr, s=size: t.pic_fx({"glow": s, "glow_color": cl})))
        som = eff.addMenu(tr("Cạnh mềm"))
        for v in (0.0, 2.0, 4.0, 8.0, 12.0):
            som.addAction(tr("Không cạnh mềm") if not v else tr("Cạnh mềm {v} %", v=f"{v:g}"),
                          t._on_pic(lambda v=v: t.pic_fx({"soft": v})))
        shp = eff.addMenu(tr("Hình dạng"))
        for label, change in ((tr("Chữ nhật"), {"round": 0.0, "oval": False}),
                              (tr("Bo góc nhẹ"), {"round": 0.06, "oval": False}),
                              (tr("Bo góc nhiều"), {"round": 0.15, "oval": False}),
                              (tr("Hình elip"), {"oval": True})):
            shp.addAction(label, t._on_pic(lambda ch=change: t.pic_fx(dict(ch))))
        g.small(a("pic.effects"), eff, popup=True, text=True)
        g.new_row()
        g.small(a("pic.layout"), text=True)
        # ---- accessibility
        g = page.group(tr("Trợ năng"))
        g.large(a("pic.alt_text"))
        # ---- arrange
        g = page.group(tr("Sắp xếp"))
        pos = QMenu(t)
        box = QWidget()
        grid = QGridLayout(box)
        grid.setContentsMargins(6, 6, 6, 6)
        for i, v in enumerate(("top", "middle", "bottom")):
            for j, h in enumerate(("left", "center", "right")):
                b = QToolButton(box)
                b.setDefaultAction(a(f"pic.pos_{v}_{h}"))
                b.setIcon(_pos_icon(v, h))
                b.setIconSize(QSize(26, 30))
                b.setAutoRaise(True)
                b.clicked.connect(pos.close)
                grid.addWidget(b, i, j)
        wa = QWidgetAction(pos)
        wa.setDefaultWidget(box)
        pos.addAction(wa)
        g.large(a("pic.position"), pos, popup=True)
        g.large(a("pic.wrap"), menu(["pic.wrap_inline", "pic.wrap_front", "pic.wrap_behind"]), popup=True)
        g.new_column()
        g.small(a("pic.arrange_forward"), menu(["pic.arrange_forward", "pic.arrange_front"]), text=True)
        g.new_row()
        g.small(a("pic.arrange_backward"), menu(["pic.arrange_backward", "pic.arrange_back"]), text=True)
        g.new_row()
        g.small(a("shp.selection_pane"), text=True)
        g.new_column()
        g.small(a("pic.align"), menu(["pic.align_left", "pic.align_center", "pic.align_right", None,
                                      "pic.align_top", "pic.align_middle", "pic.align_bottom"]), popup=True)
        g.new_row()
        g.small(a("pic.rotate"), menu(["pic.rotate_cw", "pic.rotate_ccw", None, "pic.rotate_flip_h",
                                       "pic.rotate_flip_v"]), popup=True)
        # ---- size
        g = page.group(tr("Kích thước"))
        g.large(a("pic.crop"), menu(["pic.crop", "pic.crop_fill", "pic.crop_fit", None, "pic.crop_1:1",
                                     "pic.crop_4:3", "pic.crop_16:9", "pic.crop_3:4", "pic.crop_oval", None,
                                     "pic.size_more"]))
        g.new_column()
        for name, glyph, tip, which in (("pic_h_spin", "↕", tr("Chiều cao"), "h"),
                                        ("pic_w_spin", "↔", tr("Chiều rộng"), "w")):
            spin = QDoubleSpinBox()
            spin.setObjectName(name)
            spin.setRange(0.2, 60)
            spin.setDecimals(2)
            spin.setSingleStep(0.1)
            spin.setSuffix(" cm")
            spin.setKeyboardTracking(False)
            spin.setToolTip(tip)
            spin.setFixedWidth(82)
            spin.valueChanged.connect(lambda v, w=which: t.set_picture_size_cm(w, v))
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
        g.small(a("pic.lock_ratio"), text=True)
        t.sync_picture_tab()

    def _grid_action(self, menu: QMenu, rows) -> QWidgetAction:
        """5×5 brightness/contrast grid (rows = brightness, columns = contrast), each cell a command button."""
        box = QWidget()
        grid = QGridLayout(box)
        grid.setContentsMargins(6, 2, 6, 2)
        grid.setSpacing(2)
        for i, row in enumerate(rows):
            for j, cid in enumerate(row):
                b = QToolButton(box)
                b.setDefaultAction(self.cmd.commands[cid].action)
                b.setIcon(_bc_icon(BC_STEPS[i], BC_STEPS[j]))
                b.setIconSize(QSize(34, 24))
                b.setAutoRaise(True)
                b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
                b.clicked.connect(menu.close)
                grid.addWidget(b, i, j)
        wa = QWidgetAction(menu)
        wa.setDefaultWidget(box)
        return wa


def _bc_icon(brightness: int, contrast: int):
    """Small sample swatch showing a brightness/contrast step."""
    from PySide6.QtGui import QColor, QIcon, QPainter, QPixmap

    pm = QPixmap(34, 24)
    p = QPainter(pm)
    base = (70, 120, 190, 235)
    for k, v in enumerate(base):
        x = 128 + (v - 128) * (1 + contrast / 100)
        x = x + 255 * brightness / 100
        g = int(max(0, min(255, x)))
        p.fillRect(k * 34 // 4, 0, 34 // 4 + 1, 24, QColor(g, g, min(255, g + 20)))
    p.end()
    return QIcon(pm)
