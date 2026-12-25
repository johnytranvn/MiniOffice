"""Menus shared by the ribbon, the context menus and the properties panel."""
from __future__ import annotations

import re

from typing import TYPE_CHECKING, Any, Callable

from PySide6.QtCore import QRectF, QSize, Qt
from PySide6.QtGui import QColor, QIcon, QLinearGradient, QPainter, QPainterPath, QPen, QPixmap
from PySide6.QtWidgets import QColorDialog, QGridLayout, QLabel, QMenu, QSlider, QToolButton, QVBoxLayout, QWidget, QWidgetAction

from minioffice.i18n import tr
from minioffice.modules.slides import charts, tables, themes
from minioffice.modules.slides.animation import effects as fx
from minioffice.modules.slides.animation import transitions as trn
from minioffice.modules.slides.controllers import format_controller as fc
from minioffice.modules.slides.controllers import text_controller as tc
from minioffice.modules.slides.controllers.insert_controller import WORDART
from minioffice.modules.slides.controllers.picture_controller import RECOLOR
from minioffice.modules.slides.controllers.table_controller import BORDERS
from minioffice.modules.slides.oox import to_qcolor
from minioffice.modules.slides.render import RenderOptions
from minioffice.modules.slides.resources.icons import icon
from minioffice.ui.ribbon import literal_amp

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.widget import SlidesTab

BASE = ("bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6")
STANDARD = ("C00000", "FF0000", "FFC000", "FFFF00", "92D050", "00B050", "00B0F0", "0070C0", "002060", "7030A0")


def menu_of(parent: QWidget, items: list[Any]) -> QMenu:
    """(text, function[, icon name]) entries; None is a separator, a QAction or QMenu is added as it is."""
    m = QMenu(parent)
    for it in items:
        if it is None:
            m.addSeparator()
        elif isinstance(it, QMenu):
            m.addMenu(it)
        elif isinstance(it, tuple):
            a = m.addAction(literal_amp(it[0]))
            if len(it) > 2 and it[2]:
                a.setIcon(it[2] if isinstance(it[2], QIcon) else icon(it[2]))
            a.triggered.connect(lambda _c=False, fn=it[1]: fn())
        else:
            m.addAction(it)
    return m


def titled(m: QMenu, title: str, ic: str = "") -> QMenu:
    m.setTitle(title)
    if ic:
        m.setIcon(icon(ic))
    return m


def swatch(c: QColor | None, w: int = 16, h: int = 16) -> QIcon:
    pm = QPixmap(w, h)
    pm.fill(c if c is not None else Qt.GlobalColor.transparent)
    return QIcon(pm)


def color_name(value: str) -> str:
    """"accent1+40" as people say it."""
    m = re.fullmatch(r"(bg|tx|lt|dk|accent)(\d)(?:([+-])(\d+))?", value)
    if m is None:
        return "#" + value if re.fullmatch("[0-9A-Fa-f]{6}", value) else value
    kind, n = {"lt": "bg", "dk": "tx"}.get(m[1], m[1]), m[2]
    name = {"bg": tr("Nền {n}", n=n), "tx": tr("Chữ {n}", n=n)}.get(kind) or tr("Màu nhấn {n}", n=n)
    return name if not m[3] else tr("{name}, sáng hơn {v}%", name=name, v=m[4]) if m[3] == "+" else tr("{name}, đậm hơn {v}%", name=name, v=m[4])


class ColorMenu(QMenu):
    """Theme colours with tints, standard colours, "none" and any other colour. Hands over names such as "accent1+40"."""

    def __init__(self, tab: "SlidesTab", pick: Callable[[str | None], None], none_text: str = "", extra: list[Any] | None = None) -> None:
        super().__init__(tab)
        self.tab, self.pick = tab, pick
        self.cells: list[tuple[QToolButton, str]] = []
        if none_text:
            self.addAction(none_text, lambda: pick(None))
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(6, 4, 6, 4)
        v.addWidget(QLabel(tr("Màu chủ đề")))
        g = QGridLayout()
        g.setSpacing(2)
        for c, key in enumerate(BASE):
            light = key in ("bg1", "bg2")
            for r, t in enumerate(("", "-5", "-15", "-25", "-35", "-50") if light else ("", "+80", "+60", "+40", "-25", "-50")):
                g.addWidget(self._cell(key + t), r, c)
        v.addLayout(g)
        v.addWidget(QLabel(tr("Màu chuẩn")))
        g = QGridLayout()
        g.setSpacing(2)
        for c, rgb in enumerate(STANDARD):
            g.addWidget(self._cell(rgb), 0, c)
        v.addLayout(g)
        a = QWidgetAction(self)
        a.setDefaultWidget(w)
        self.addAction(a)
        self.addAction(tr("Màu khác..."), self._more)
        for it in extra or []:
            if it is None:
                self.addSeparator()
            elif isinstance(it, QMenu):
                self.addMenu(it)
            else:
                self.addAction(it[0], it[1])
        self.aboutToShow.connect(self.refresh)

    def refresh(self) -> None:
        th = self.tab.scene.own.theme if self.tab.scene.own is not None else self.tab.renderer.theme_of(self.tab.doc.prs.slide_master)
        for b, value in self.cells:
            b.setIcon(swatch(to_qcolor(value, th)))

    def _cell(self, value: str) -> QToolButton:
        b = QToolButton()
        b.setAutoRaise(True)
        b.setIconSize(QSize(16, 16))
        b.setFixedSize(20, 20)
        b.setToolTip(color_name(value))
        b.clicked.connect(lambda: (self.close(), self.pick(value)))
        self.cells.append((b, value))
        return b

    def _more(self) -> None:
        c = QColorDialog.getColor(QColor("#4472C4"), self.tab, tr("Chọn màu"))
        if c.isValid():
            self.pick(c.name()[1:].upper())


def grid_menu(tab: QWidget, items: Callable[[], list[tuple[str, QIcon, Callable[[], Any]]]], cols: int, size: QSize, text: bool = False, extra: list[Any] | None = None,
              fresh: bool = True) -> QMenu:
    """A gallery of pictures, filled when it is opened. *items* gives (name, picture, function)."""
    m = QMenu(tab)

    def fill() -> None:
        if m.actions() and not fresh:
            return
        m.clear()
        w = QWidget()
        g = QGridLayout(w)
        g.setContentsMargins(6, 6, 6, 6)
        g.setSpacing(4)
        for i, (name, ic, fn) in enumerate(items()):
            b = QToolButton()
            b.setAutoRaise(True)
            b.setIcon(ic)
            b.setIconSize(size)
            b.setToolTip(name)
            if text:
                b.setText(name)
                b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
                b.setFixedWidth(size.width() + 22)
            b.clicked.connect(lambda _c=False, fn=fn: (m.close(), fn()))
            g.addWidget(b, i // cols, i % cols)
        a = QWidgetAction(m)
        a.setDefaultWidget(w)
        m.addAction(a)
        for it in extra or []:
            if it is None:
                m.addSeparator()
            elif isinstance(it, tuple):
                m.addAction(it[0], it[1])
            else:
                m.addAction(it)

    m.aboutToShow.connect(fill)
    return m


# ------------------------------------------------------------- slides
def layouts(tab: "SlidesTab", pick: Callable[[int], Any], extra: list[Any] | None = None) -> QMenu:
    def items() -> list[tuple[str, QIcon, Any]]:
        out = []
        for i, lay in enumerate(tab.doc.prs.slide_layouts):
            pm = QPixmap.fromImage(tab.renderer.render_image(lay, 224, RenderOptions(edit_mode=True)))
            pm.setDevicePixelRatio(2)
            out.append((lay.name, QIcon(pm), lambda i=i: pick(i)))
        return out
    return grid_menu(tab, items, 3, QSize(112, 63), True, extra)


def section(tab: "SlidesTab") -> QMenu:
    a = tab.commands.action
    return menu_of(tab, [a("home.section_add"), a("home.section_rename"), None, a("home.section_remove"), a("home.section_remove_all"), None, a("home.section_collapse"), a("home.section_expand")])


# --------------------------------------------------------------- text
def bullets(tab: "SlidesTab") -> QMenu:
    t = tab.ctl.txt
    return menu_of(tab, [(tr("Không"), lambda: t.bullets(False)), *((f"  {c}   " + tr("Văn bản##text"), lambda c=c: t.bullets(c)) for c in tc.BULLETS)])


def numbering(tab: "SlidesTab") -> QMenu:
    t = tab.ctl.txt
    return menu_of(tab, [(tr("Không"), lambda: t.numbering(False)), *((text, lambda k=k: t.numbering(k)) for k, text in tc.NUMBERS.items())])


def line_spacing(tab: "SlidesTab") -> QMenu:
    t = tab.ctl.txt
    return menu_of(tab, [*((f"{v:.1f}" if v != 1.15 else "1.15", lambda v=v: t.line_spacing(v)) for v in (0.8, 0.9, 1.0, 1.15, 1.5, 2.0, 2.5, 3.0)), None, tab.commands.action("home.paragraph")])


def para_spacing(tab: "SlidesTab") -> QMenu:
    t = tab.ctl.txt
    return menu_of(tab, [*((tr("Trước đoạn: {v} pt", v=v), lambda v=v: t.para_spacing(before=v)) for v in (0, 6, 12, 18, 24)), None,
                         *((tr("Sau đoạn: {v} pt", v=v), lambda v=v: t.para_spacing(after=v)) for v in (0, 6, 12, 18, 24)), None, tab.commands.action("home.paragraph")])


def cases(tab: "SlidesTab") -> QMenu:
    return menu_of(tab, [(text, lambda k=k: tab.ctl.txt.case(k)) for k, text in tc.CASES.items()])


def directions(tab: "SlidesTab") -> QMenu:
    return menu_of(tab, [(text, lambda k=k: tab.ctl.txt.direction(k)) for k, text in tc.DIRECTIONS.items()])


def anchors(tab: "SlidesTab") -> QMenu:
    return menu_of(tab, [(text, lambda k=k: tab.ctl.txt.anchor(k), ic) for k, text, ic in (("t", tr("Trên"), "top"), ("ctr", tr("Giữa"), "middle"), ("b", tr("Dưới"), "bottom"))])


# ------------------------------------------------------------ arranging
def align(tab: "SlidesTab") -> QMenu:
    a = tab.commands.action
    return menu_of(tab, [*(a("home.align_" + k) for k in ("left", "center", "right")), None, *(a("home.align_" + k) for k in ("top", "middle", "bottom")), None, a("home.dist_h"), a("home.dist_v"), None,
                         a("home.same_w"), a("home.same_h"), None, a("home.align_slide")])


def rotate(tab: "SlidesTab") -> QMenu:
    a = tab.commands.action
    return menu_of(tab, [a("home.rotate_r"), a("home.rotate_l"), a("home.flip_v"), a("home.flip_h"), None, (tr("Góc khác..."), tab.ctl.arrange.rotate_dialog)])


def arrange(tab: "SlidesTab") -> QMenu:
    a = tab.commands.action
    return menu_of(tab, [a("home.front"), a("home.back"), a("home.forward"), a("home.backward"), None, titled(align(tab), tr("Căn chỉnh"), "alignobj"), titled(rotate(tab), tr("Xoay"), "rotate"), None,
                         a("home.group"), a("home.ungroup"), None, a("home.sel_pane")])


# --------------------------------------------------------------- shapes
def shapes(tab: "SlidesTab", pick: Callable[[str], Any] | None = None) -> QMenu:
    """The categories of shapes; built when first opened."""
    m = QMenu(tab)

    def fill() -> None:
        if m.actions():
            return
        from minioffice.modules.writer.ribbon.gallery import ShapeGalleryMenu

        inner = ShapeGalleryMenu(tab, lambda k: (m.close(), (pick or tab.ctl.insert.shape)(k)))
        for a in inner.actions():
            inner.removeAction(a)       # an action with a widget shows it in one menu only
            m.addAction(a)
        m.inner = inner
        m.aboutToShow.connect(inner.refresh_recent)
    m.aboutToShow.connect(fill)
    return m


def fill_menu(tab: "SlidesTab") -> ColorMenu:
    f = tab.ctl.fmt
    grads = titled(menu_of(tab, [*((text, lambda k=k: _gradient(tab, k)) for k, (text, _d) in fc.GRADIENTS.items()), (tr("Màu nhấn 1 và 2"), lambda: f.fill_gradient("accent1", "accent2")),
                                 (tr("Tỏa tròn"), lambda: f.fill_gradient("accent1+60", "accent1", radial=True))]), tr("Chuyển màu"))
    pats = titled(grid_menu(tab, lambda: [(text, _pattern_icon(tab, k), lambda k=k: f.fill_pattern(k)) for k, text in fc.PATTERNS.items()], 5, QSize(30, 22), fresh=False), tr("Hoa văn"))
    return ColorMenu(tab, f.fill, tr("Không tô"), [None, grads, pats, (tr("Ảnh từ tệp..."), f.fill_picture)])


def _gradient(tab: "SlidesTab", key: str) -> None:
    _k, col, _a = tab.ctl.fmt.fill_info()
    base = (col or "accent1").split("+")[0].split("-")[0]
    d = fc.GRADIENTS[key][1]
    tab.ctl.fmt.fill_gradient(f"{base}{d:+d}", base)


def _pattern_icon(tab: "SlidesTab", key: str) -> QIcon:
    from minioffice.modules.slides.render import pattern_pixmap

    pm = QPixmap(30, 22)
    p = QPainter(pm)
    p.fillRect(pm.rect(), Qt.GlobalColor.white)
    p.fillRect(pm.rect(), pattern_pixmap(key, QColor("#44546A"), QColor("white")))
    p.end()
    return QIcon(pm)


def dash_icon(key: str, width: float = 2) -> QIcon:
    from minioffice.modules.slides.render import DASH_PATTERNS

    pm = QPixmap(56, 14)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    pen = QPen(QColor("#8A93A3"), width)
    if key in DASH_PATTERNS:
        pen.setDashPattern([float(v) for v in DASH_PATTERNS[key]])
    p.setPen(pen)
    p.drawLine(3, 7, 53, 7)
    p.end()
    return QIcon(pm)


def widths(tab: "SlidesTab", pick: Callable[[float], Any] | None = None) -> QMenu:
    fn = pick or tab.ctl.fmt.line_width
    return menu_of(tab, [(f"{w:g} pt", lambda w=w: fn(w), dash_icon("solid", max(1.0, w * 1.33))) for w in fc.WIDTHS])


def dashes(tab: "SlidesTab", pick: Callable[[str], Any] | None = None) -> QMenu:
    fn = pick or tab.ctl.fmt.line_dash
    return menu_of(tab, [(text, lambda k=k: fn(k), dash_icon(k)) for k, text in fc.DASHES.items()])


def arrows(tab: "SlidesTab") -> QMenu:
    f = tab.ctl.fmt
    return menu_of(tab, [(tr("Không có mũi tên"), lambda: f.line_arrows("none", "none")), (tr("Mũi tên ở cuối"), lambda: f.line_arrows("none", "triangle")),
                         (tr("Mũi tên ở đầu"), lambda: f.line_arrows("triangle", "none")), (tr("Mũi tên hai đầu"), lambda: f.line_arrows("triangle", "triangle")),
                         (tr("Tròn hai đầu"), lambda: f.line_arrows("oval", "oval"))])


def outline_menu(tab: "SlidesTab") -> ColorMenu:
    f = tab.ctl.fmt
    return ColorMenu(tab, f.line, tr("Không viền"), [None, titled(widths(tab), tr("Độ dày")), titled(dashes(tab), tr("Kiểu nét")), titled(arrows(tab), tr("Mũi tên"))])


def effects(tab: "SlidesTab") -> QMenu:
    f = tab.ctl.fmt
    sh = titled(menu_of(tab, [(text, lambda k=k: f.shadow(k)) for k, text in fc.SHADOWS.items()]), tr("Đổ bóng"))
    gl = titled(menu_of(tab, [(tr("Không phát sáng"), lambda: f.glow(None)), *((tr("Màu nhấn {n}", n=n), lambda n=n: f.glow(f"accent{n}")) for n in range(1, 7))]), tr("Phát sáng"))
    so = titled(menu_of(tab, [(tr("Không làm mềm") if not v else f"{v} pt", lambda v=v: f.soft_edge(v)) for v in (0, 2.5, 5, 10, 25)]), tr("Làm mềm cạnh"))
    return menu_of(tab, [sh, gl, so])


def quick_styles(tab: "SlidesTab") -> QMenu:
    def items() -> list[tuple[str, QIcon, Any]]:
        th = tab.renderer.theme_of(tab.doc.prs.slide_master)
        out = []
        for i, (c, how) in enumerate(fc.STYLES):
            pm = QPixmap(52, 32)
            pm.fill(Qt.GlobalColor.transparent)
            p = QPainter(pm)
            p.setRenderHint(QPainter.RenderHint.Antialiasing)
            col, box = to_qcolor(c, th), QRectF(2, 2, 48, 28)
            brush = {"fill": col, "line": QColor("white"), "soft": to_qcolor(c + ("+80" if c != "dk1" else "+90"), th)}.get(how)
            if brush is None:
                brush = QLinearGradient(box.topLeft(), box.bottomLeft())
                brush.setColorAt(0, to_qcolor(c + "+30", th))
                brush.setColorAt(1, col)
            p.setPen(QPen(col, 1.6) if how in ("line", "soft") else Qt.PenStyle.NoPen)
            p.setBrush(brush)
            p.drawRoundedRect(box, 3, 3)
            p.setPen(QColor("white") if how in ("fill", "grad") else QColor("#222"))
            p.drawText(pm.rect(), Qt.AlignmentFlag.AlignCenter, "Abc")
            p.end()
            out.append((tr("Kiểu {n}", n=i + 1), QIcon(pm), lambda i=i: tab.ctl.fmt.style(i)))
        return out
    return grid_menu(tab, items, 7, QSize(52, 32))


def wordart_icon(tab: "SlidesTab", key: str) -> QIcon:
    th = tab.renderer.theme_of(tab.doc.prs.slide_master)
    fill, line, shadow = WORDART[key]
    pm = QPixmap(52, 44)
    pm.fill(QColor("#F4F5F7"))
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    f = p.font()
    f.setPixelSize(34)
    f.setBold(True)
    path = QPainterPath()
    path.addText(13, 35, f, "A")
    if shadow:
        p.fillPath(path.translated(2, 2), QColor(0, 0, 0, 90))
    if isinstance(fill, list):
        g = QLinearGradient(0, 8, 0, 36)
        for at, c in fill:
            g.setColorAt(at, to_qcolor(c, th))
        p.fillPath(path, g)
    else:
        p.fillPath(path, to_qcolor(fill, th))
    if line:
        p.strokePath(path, QPen(to_qcolor(line, th), 1.3))
    p.end()
    return QIcon(pm)


def wordart(tab: "SlidesTab", pick: Callable[[str], Any]) -> QMenu:
    names = {k: tr("Kiểu {n}", n=i + 1) for i, k in enumerate(WORDART)}
    return grid_menu(tab, lambda: [(names[k], wordart_icon(tab, k), lambda k=k: pick(k)) for k in WORDART], 5, QSize(52, 44))


def alphas(tab: "SlidesTab", pick: Callable[[float], Any]) -> QMenu:
    m = menu_of(tab, [(f"{v}%", lambda v=v: pick(v)) for v in (0, 15, 30, 50, 65, 80)])
    s = QSlider(Qt.Orientation.Horizontal)
    s.setRange(0, 100)
    s.setFixedWidth(150)
    s.valueChanged.connect(lambda v: pick(v))
    a = QWidgetAction(m)
    a.setDefaultWidget(s)
    m.addSeparator()
    m.addAction(a)
    return m


# ------------------------------------------------------------- insert
def smartart(tab: "SlidesTab") -> QMenu:
    m = QMenu(tab)

    def fill() -> None:
        if not m.actions():
            from minioffice.modules.writer.ribbon.gallery import smartart_menu

            inner = smartart_menu(tab, tab.ctl.insert.smartart)
            for a in inner.actions():
                m.addAction(a)
            m.inner = inner
    m.aboutToShow.connect(fill)
    return m


def table_picker(tab: "SlidesTab") -> QMenu:
    from minioffice.modules.writer.dialogs import TableGridPicker

    m = QMenu(tab)
    pick = TableGridPicker()
    pick.chosen.connect(lambda r, c: (m.close(), tab.ctl.table.insert(r, c)))
    m.addAction(pick.as_action(m))
    m.addSeparator()
    m.addAction(tab.commands.action("insert.draw_table"))
    m.addAction(tr("Số hàng và cột khác..."), tab.ctl.table.insert_dialog)
    return m


def chart_kinds(tab: "SlidesTab", pick: Callable[[str], Any]) -> QMenu:
    return menu_of(tab, [(name, lambda k=k: pick(k), ic) for k, (name, _t, ic) in charts.KINDS.items()])


# ------------------------------------------------------------- design
def theme_icon(t: themes.Theme, w: int = 128) -> QIcon:
    pm = QPixmap(w, round(w * 9 / 16))
    c = {k: QColor("#" + v) for k, v in zip(themes.SLOTS, t.colors)}
    light, dark = (c["dk1"], c["lt1"]) if t.dark else (c["lt1"], c["dk1"])
    back = {"bg2": c["dk2"] if t.dark else c["lt2"]}.get(t.back, light)
    pm.fill(back)
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    h = pm.height()
    if t.deco == "bar":
        p.fillRect(0, 0, 5, h, c["accent1"])
    elif t.deco == "band":
        p.fillRect(0, h - 5, w, 5, c["accent1"])
    elif t.deco == "line":
        p.fillRect(0, 0, w, 3, c["accent1"])
    elif t.deco == "corner":
        p.fillRect(w - 24, 0, 24, 5, c["accent1"])
    elif t.deco == "frame":
        p.setPen(c["accent1"])
        p.drawRect(3, 3, w - 7, h - 7)
    f = p.font()
    f.setFamily(t.major)
    f.setPixelSize(round(h * 0.4))
    p.setFont(f)
    p.setPen(dark)
    p.drawText(QRectF(12, 4, w - 16, h * 0.55), Qt.AlignmentFlag.AlignVCenter, "Aa")
    for i in range(6):
        p.fillRect(QRectF(12 + i * (w - 26) / 6, h * 0.68, (w - 26) / 6 - 2, h * 0.14), c[f"accent{i + 1}"])
    p.end()
    return QIcon(pm)


def theme_gallery(tab: "SlidesTab") -> QMenu:
    a = tab.commands.action
    return grid_menu(tab, lambda: [(t.name, theme_icon(t), lambda k=k: tab.ctl.design.theme(k)) for k, t in themes.THEMES.items()], 4, QSize(112, 63), True,
                     [None, a("design.import"), a("design.save"), a("design.create")], fresh=True)


def color_variants(tab: "SlidesTab") -> QMenu:
    def strip(t: themes.Theme) -> QIcon:
        pm = QPixmap(96, 16)
        p = QPainter(pm)
        for i, v in enumerate(t.colors[2:10]):
            p.fillRect(i * 12, 0, 12, 16, QColor("#" + v))
        p.end()
        return QIcon(pm)
    m = menu_of(tab, [(t.name, lambda k=k: tab.ctl.design.colors(k), strip(t)) for k, t in themes.THEMES.items()])
    m.setStyleSheet("QMenu{icon-size:96px}")
    m.addSeparator()
    m.addAction(tab.commands.action("design.create"))
    return m


def font_variants(tab: "SlidesTab") -> QMenu:
    return menu_of(tab, [(a if a == b else f"{a} / {b}", lambda k=k: tab.ctl.design.fonts(k)) for k, (a, b) in themes.FONTS.items()])


def effect_variants(tab: "SlidesTab") -> QMenu:
    return menu_of(tab, [(text, lambda k=k: tab.ctl.design.effects(k)) for k, (text, _x, _l) in themes.EFFECTS.items()])


BACKS = [("bg1",), ("bg2",), ("tx2",), ("tx1",), ("bg1", "bg2"), ("accent1+80", "bg1"), ("accent1", "accent1-50"), ("accent2+60", "accent2"), ("tx2+25", "tx1"), ("accent5+80", "accent6+80")]


def backgrounds(tab: "SlidesTab") -> QMenu:
    d = tab.ctl.design

    def items() -> list[tuple[str, QIcon, Any]]:
        th = tab.renderer.theme_of(tab.doc.prs.slide_master)
        out = []
        for i, b in enumerate(BACKS):
            pm = QPixmap(80, 45)
            p = QPainter(pm)
            g = QLinearGradient(0, 0, 0, 45)
            g.setColorAt(0, to_qcolor(b[0], th))
            g.setColorAt(1, to_qcolor(b[-1], th))
            p.fillRect(pm.rect(), g)
            p.setPen(QColor("#B8BEC8"))
            p.drawRect(0, 0, 79, 44)
            p.end()
            out.append((tr("Nền {n}", n=i + 1), QIcon(pm), lambda b=b: d.back_color(b[0]) if len(b) == 1 else d.back_gradient(*b)))
        return out
    a = tab.commands.action
    return grid_menu(tab, items, 5, QSize(80, 45), extra=[None, (tr("Ảnh nền từ tệp..."), d.back_picture), (tr("Dùng nền của chủ đề"), d.back_reset), a("design.back_all"), a("design.format_back")])


# -------------------------------------------------------------- motion
def transition_options(tab: "SlidesTab") -> QMenu:
    m = QMenu(tab)

    def fill() -> None:
        m.clear()
        t = tab.ctl.trans.current()
        for k, text in (trn.TRANSITIONS[t.kind][1] if t.kind in trn.TRANSITIONS else {}).items():
            a = m.addAction(text, lambda k=k: tab.ctl.trans.option(k))
            a.setCheckable(True)
            a.setChecked(k == t.option)
        if not m.actions():
            m.addAction(tr("(hiệu ứng này không có tùy chọn)")).setEnabled(False)
    m.aboutToShow.connect(fill)
    return m


def sounds(tab: "SlidesTab") -> QMenu:
    m = QMenu(tab)

    def fill() -> None:
        m.clear()
        now = tab.ctl.trans.current().sound
        for k, text in {"": tr("Không có âm thanh"), **trn.SOUNDS}.items():
            a = m.addAction(text, lambda k=k: tab.ctl.trans.sound(k))
            a.setCheckable(True)
            a.setChecked(now == (text if k else ""))
        if now and now not in trn.SOUNDS.values():
            a = m.addAction(now)
            a.setCheckable(True)
            a.setChecked(True)
        m.addSeparator()
        m.addAction(tr("Âm thanh khác (WAV)..."), lambda: tab.ctl.trans.sound("file"))
    m.aboutToShow.connect(fill)
    return m


def add_effect(tab: "SlidesTab") -> QMenu:
    c = tab.ctl.anim
    groups = {"entr": tr("Xuất hiện"), "emph": tr("Nhấn mạnh")}
    ms = [titled(menu_of(tab, [(e[0], lambda k=k: c.add(k), "p_a") for k, e in fx.EFFECTS.items() if e[1] == g]), text) for g, text in groups.items()]
    out = titled(menu_of(tab, [tab.commands.action(f"anim.exit_{k}") for k in fx.EXITS]), tr("Thoát"))
    return menu_of(tab, [*ms, out, titled(motion_paths(tab), tr("Đường chuyển động"))])


def motion_paths(tab: "SlidesTab") -> QMenu:
    return menu_of(tab, [*((text, lambda k=k: tab.ctl.anim.motion_path(k)) for k, text in fx.EFFECTS["path"][2].items()), None, tab.commands.action("anim.path_draw")])


def effect_options(tab: "SlidesTab") -> QMenu:
    m = QMenu(tab)

    def fill() -> None:
        m.clear()
        items, rows = tab.ctl.anim.list(), tab.ctl.anim.chosen()
        e = items[rows[0]] if rows else None
        for k, text in (fx.EFFECTS[e.kind][2] if e is not None and e.kind in fx.EFFECTS else {}).items():
            a = m.addAction(text, lambda k=k: tab.ctl.anim.option(k))
            a.setCheckable(True)
            a.setChecked(k == e.option)
        if m.actions():
            m.addSeparator()
        m.addAction(tab.commands.action("anim.paragraphs"))
    m.aboutToShow.connect(fill)
    return m


def triggers(tab: "SlidesTab") -> QMenu:
    m = QMenu(tab)

    def fill() -> None:
        from minioffice.modules.slides import objects
        from minioffice.modules.slides.render import shape_id

        m.clear()
        m.addAction(tr("Theo thứ tự bình thường"), lambda: tab.ctl.anim.trigger(""))
        m.addSeparator()
        for e in objects.objects(tab.current_slide()) if tab.current_slide() is not None else []:
            sid = shape_id(objects.core(e))
            m.addAction(tr("Khi nhấp vào: {name}", name=objects.name_of(e)), lambda sid=sid: tab.ctl.anim.trigger(sid))
    m.aboutToShow.connect(fill)
    return m


# ------------------------------------------------- picture, table, chart
def light(tab: "SlidesTab") -> QMenu:
    c = tab.ctl.picture
    return menu_of(tab, [*((tr("Độ sáng: {v}%", v=f"{v:+d}"), lambda v=v: c.light(bright=v)) for v in (-40, -20, 0, 20, 40)), None,
                         *((tr("Tương phản: {v}%", v=f"{v:+d}"), lambda v=v: c.light(contrast=v)) for v in (-40, -20, 0, 20, 40))])


def recolor(tab: "SlidesTab") -> QMenu:
    return menu_of(tab, [(text, lambda k=k: tab.ctl.picture.recolor(k)) for k, text in RECOLOR.items()])


def crop_ratios(tab: "SlidesTab") -> QMenu:
    return menu_of(tab, [(f"{a}:{b}", lambda a=a, b=b: tab.ctl.picture.crop_ratio(a / b)) for a, b in ((1, 1), (4, 3), (3, 2), (16, 9), (3, 4), (2, 3), (9, 16))])


def table_styles(tab: "SlidesTab") -> QMenu:
    def items() -> list[tuple[str, QIcon, Any]]:
        th = tab.renderer.theme_of(tab.doc.prs.slide_master)
        return [(name, tables.style_icon(sid, th), lambda sid=sid: tab.ctl.table.style(sid)) for sid, name in tables.style_names()]
    return grid_menu(tab, items, 7, QSize(60, 40))


def borders(tab: "SlidesTab") -> QMenu:
    t = tab.ctl.table
    names = {"all": "border_all", "outside": "border_out"}
    pen = titled(ColorMenu(tab, lambda v: t.set_pen(color=v or "tx1"), tr("Đen")), tr("Màu viền"))
    return menu_of(tab, [*((text, lambda k=k: t.border(k), names.get(k, "")) for k, text in BORDERS.items()), None, pen, titled(widths(tab, lambda w: t.set_pen(width=w)), tr("Độ dày")),
                         titled(dashes(tab, lambda d: t.set_pen(dash=d)), tr("Kiểu nét"))])


def table_select(tab: "SlidesTab") -> QMenu:
    return menu_of(tab, [(text, lambda k=k: tab.ctl.table.select(k)) for k, text in (("row", tr("Chọn hàng")), ("col", tr("Chọn cột")), ("all", tr("Chọn cả bảng")))])


def chart_palettes(tab: "SlidesTab") -> QMenu:
    def strip(colors: list[str]) -> QIcon:
        th = tab.renderer.theme_of(tab.doc.prs.slide_master)
        pm = QPixmap(96, 16)
        p = QPainter(pm)
        for i, v in enumerate(colors):
            p.fillRect(i * 16, 0, 16, 16, to_qcolor(v, th))
        p.end()
        return QIcon(pm)
    return grid_menu(tab, lambda: [(name, strip(cs), lambda k=k: tab.ctl.chart.palette(k)) for k, (name, cs) in charts.PALETTES.items()], 1, QSize(96, 16))


def chart_styles(tab: "SlidesTab") -> QMenu:
    return menu_of(tab, [(text, lambda k=k: tab.ctl.chart.style(k)) for k, text in charts.STYLES.items()])


def chart_elements(tab: "SlidesTab") -> QMenu:
    c = tab.ctl.chart
    m = QMenu(tab)

    def toggle(key: str) -> None:
        s = c.spec()
        if s is not None:
            c.option(**{key: not getattr(s, key)})

    def fill() -> None:
        m.clear()
        s = c.spec()
        for key, text in (("labels", tr("Nhãn số liệu")), ("grid", tr("Đường lưới"))):
            a = m.addAction(text, lambda k=key: toggle(k))
            a.setCheckable(True)
            a.setChecked(s is not None and getattr(s, key))
        sub = m.addMenu(tr("Chú giải"))
        for k, text in charts.LEGENDS.items():
            a = sub.addAction(text, lambda k=k: c.option(legend=k))
            a.setCheckable(True)
            a.setChecked(s is not None and s.legend == k)
        m.addAction(tr("Tiêu đề và trục..."), lambda: tab.right.show_page("object"))
    m.aboutToShow.connect(fill)
    return m
