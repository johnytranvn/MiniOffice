"""Menus shared by the ribbon, the context menus and the properties panel."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any, Callable

from PySide6.QtCore import QRectF, QSize, Qt
from PySide6.QtGui import QColor, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import QColorDialog, QGridLayout, QMenu, QToolButton, QVBoxLayout, QWidget, QWidgetAction

from minioffice.i18n import tr
from minioffice.modules.sheet import condfmt, functions, styles
from minioffice.modules.sheet.controllers.format_controller import BORDERS
from minioffice.modules.sheet.dialogs.common import swatch
from minioffice.modules.sheet.resources.icons import icon
from minioffice.ui.ribbon import literal_amp

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.widget import SheetTab

ROTATIONS = {0: tr("Nằm ngang"), 45: tr("Nghiêng lên 45°"), 135: tr("Nghiêng xuống 45°"), 90: tr("Dọc, đọc từ dưới lên"),
             180: tr("Dọc, đọc từ trên xuống"), 255: tr("Xếp chữ dọc")}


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
                a.setIcon(icon(it[2]))
            a.triggered.connect(lambda _c=False, fn=it[1]: fn())
        else:
            m.addAction(it)
    return m


class ColorMenu(QMenu):
    """Theme colours with tints, standard colours, automatic and any other colour."""

    def __init__(self, parent: QWidget, pick: Callable[[str | None], None], none_text: str = "", theme: tuple[str, ...] = styles.THEME) -> None:
        super().__init__(parent)
        self.pick = pick
        if none_text:
            self.addAction(none_text, lambda: pick(None))
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(6, 4, 6, 4)
        g = QGridLayout()
        g.setSpacing(2)
        for c, rgb in enumerate(theme[:10]):
            for r, t in enumerate((0, 0.8, 0.6, 0.4, -0.25, -0.5)):
                g.addWidget(self._cell(styles.tint(rgb, t if rgb != "FFFFFF" else -abs(t) / 2)), r, c)
        for c, rgb in enumerate(styles.STANDARD_COLORS):
            g.addWidget(self._cell(rgb[1:]), 7, c)
        g.setRowMinimumHeight(6, 6)
        v.addLayout(g)
        a = QWidgetAction(self)
        a.setDefaultWidget(w)
        self.addAction(a)
        self.addAction(tr("Màu khác..."), self._more)

    def _cell(self, rgb: str) -> QToolButton:
        b = QToolButton()
        b.setAutoRaise(True)
        b.setIcon(swatch(rgb, 16))
        b.setIconSize(QSize(16, 16))
        b.setFixedSize(20, 20)
        b.setToolTip("#" + rgb)
        b.clicked.connect(lambda: (self.close(), self.pick(rgb)))
        return b

    def _more(self) -> None:
        c = QColorDialog.getColor(QColor("#FFFFFF"), self.parentWidget(), tr("Chọn màu"))
        if c.isValid():
            self.pick(c.name()[1:].upper())


def borders(tab: "SheetTab") -> QMenu:
    names = {"all": "border_all", "outside": "border_out"}
    return menu_of(tab, [(text, lambda k=k: tab.ctl.fmt.border(k), names.get(k, "")) for k, text in BORDERS.items()])


def line_style(tab: "SheetTab") -> QMenu:
    f = tab.ctl.fmt
    m = QMenu(tab)
    for k, text in styles.BORDER_STYLES.items():
        a = m.addAction(_line(k), text, lambda k=k: f.set_line(k))
        a.setData(k)
        a.setCheckable(True)
    colors = ColorMenu(tab, lambda rgb: f.set_line(rgb=rgb or "000000"), tr("Đen"))
    colors.setTitle(tr("Màu đường viền"))
    m.addSeparator()
    m.addMenu(colors)
    m.aboutToShow.connect(lambda: [a.setChecked(a.data() == f.line_style) for a in m.actions() if a.data()])
    return m


def _line(style: str) -> QIcon:
    from minioffice.ui.theme import current_theme

    pm = QPixmap(44, 14)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setPen(styles.border_pen((style, QColor("#E6E8EC" if current_theme() == "dark" else "#20242A"))))
    for y in (5, 8) if style == "double" else (7,):
        p.drawLine(2, y, 42, y)
    p.end()
    return QIcon(pm)


def rotations(tab: "SheetTab") -> QMenu:
    m = menu_of(tab, [(text, lambda d=d: tab.ctl.fmt.rotate(d)) for d, text in ROTATIONS.items()])
    m.addSeparator()
    m.addAction(tr("Góc khác..."), lambda: tab.ctl.fmt.format_cells(1))
    return m


def conditional(tab: "SheetTab") -> QMenu:
    f = tab.ctl.fmt
    rule = lambda *ks: [(text, lambda k=k: f.rule_dialog(k)) for k, text in ks]  # noqa: E731
    high = menu_of(tab, [*((condfmt.OPS[k] + "...", lambda k=k: f.rule_dialog(k)) for k in ("greaterThan", "lessThan", "between", "equal")),
                         *rule(("contains", tr("Chứa chữ...")), ("duplicate", tr("Giá trị trùng lặp...")), ("unique", tr("Giá trị duy nhất...")))])
    high.setTitle(tr("Tô sáng ô"))
    top = menu_of(tab, rule(("top", tr("Các giá trị lớn nhất...")), ("bottom", tr("Các giá trị nhỏ nhất...")), ("above", tr("Trên trung bình...")),
                            ("below", tr("Dưới trung bình..."))))
    top.setTitle(tr("Đầu / cuối danh sách"))
    bars = QMenu(tr("Thanh dữ liệu"), tab)
    for rgb in ("638EC6", "63C384", "FF555A", "FFB628", "D6007B"):
        bars.addAction(swatch(rgb), "#" + rgb, lambda rgb=rgb: f.add_rule("bar", [rgb]))
    scales = QMenu(tr("Thang màu"), tab)
    for text, cs in ((tr("Đỏ - Vàng - Xanh"), ["F8696B", "FFEB84", "63BE7B"]), (tr("Xanh - Vàng - Đỏ"), ["63BE7B", "FFEB84", "F8696B"]),
                     (tr("Trắng - Xanh dương"), ["FFFFFF", "BDD7EE", "5B9BD5"]), (tr("Trắng - Đỏ"), ["FFFFFF", "F8CBAD", "F8696B"])):
        scales.addAction(_gradient(cs), text, lambda cs=cs: f.add_rule("scale", cs))
    return menu_of(tab, [high, top, bars, scales, None, (tr("Quy tắc theo công thức..."), lambda: f.rule_dialog("formula")),
                         (tr("Xóa quy tắc ở vùng chọn"), lambda: f.clear_rules(False)), (tr("Xóa quy tắc cả trang tính"), lambda: f.clear_rules(True)),
                         (tr("Quản lý quy tắc..."), f.manage_rules)])


def _gradient(colors: list[str]) -> QIcon:
    pm = QPixmap(18, 18)
    p = QPainter(pm)
    for i, c in enumerate(colors):
        p.fillRect(QRectF(0, i * 6, 18, 6), QColor("#" + c))
    p.end()
    return QIcon(pm)


def cell_styles(tab: "SheetTab") -> QMenu:
    m = QMenu(tab)
    w = QWidget()
    g = QGridLayout(w)
    g.setContentsMargins(6, 6, 6, 6)
    g.setSpacing(4)
    for i, (k, (text, color, fill, extra)) in enumerate(styles.CELL_STYLES.items()):
        b = QToolButton()
        b.setText(text)
        b.setObjectName(f"cellstyle_{k}")
        b.setFixedSize(108, 26)
        css = f"background:#{fill or 'FFFFFF'}; color:#{color or '000000'}; border:1px solid #C9CDD3; font-weight:{600 if extra.get('bold') else 400};"
        if "bottom" in extra:
            css += f"border-bottom:2px solid #{extra['bottom'][1]};"
        b.setStyleSheet("QToolButton{" + css + "} QToolButton:hover{border:1px solid #2F6FED;}")
        b.clicked.connect(lambda _c=False, k=k: (m.close(), tab.ctl.fmt.cell_style(k)))
        g.addWidget(b, i // 4, i % 4)
    a = QWidgetAction(m)
    a.setDefaultWidget(w)
    m.addAction(a)
    return m


def table_icon(name: str, theme: tuple[str, ...], size: QSize = QSize(56, 38)) -> QIcon:
    look = styles.table_look(name, theme)
    pm = QPixmap(size)
    pm.fill(QColor("#FFFFFF"))
    p = QPainter(pm)
    h = size.height() / 5
    for r in range(5):
        fill = look["head"] if r == 0 else (look["band"] if r % 2 else look["body"])
        if fill is not None:
            p.fillRect(QRectF(0, r * h, size.width(), h), fill)
        p.setPen(QColor("#FFFFFF") if r == 0 and look["head"] is not None else QColor("#8A919C"))
        for c in range(4):
            x = c * size.width() / 4
            p.drawLine(int(x + 4), int(r * h + h / 2), int(x + size.width() / 4 - 4), int(r * h + h / 2))
    if look["line"] is not None:
        p.setPen(look["line"])
        p.drawRect(0, 0, size.width() - 1, size.height() - 1)
        p.drawLine(0, int(h), size.width(), int(h))
    p.end()
    return QIcon(pm)


def table_styles(tab: "SheetTab", pick: Callable[[str], None] | None = None) -> QMenu:
    """Gallery of the built-in table styles, filled when it is first opened."""
    m = QMenu(tab)
    choose = pick or tab.ctl.fmt.table_style

    def fill() -> None:
        if m.actions():
            return
        theme = styles.theme_of(tab.doc.wb)
        w = QWidget()
        g = QGridLayout(w)
        g.setContentsMargins(6, 6, 6, 6)
        g.setSpacing(3)
        for i, name in enumerate([*(f"TableStyleLight{n}" for n in range(1, 15)), *(f"TableStyleMedium{n}" for n in range(1, 15)),
                                  *(f"TableStyleDark{n}" for n in range(1, 8))]):
            b = QToolButton()
            b.setAutoRaise(True)
            b.setIcon(table_icon(name, theme))
            b.setIconSize(QSize(56, 38))
            b.setToolTip(name.replace("TableStyle", ""))
            b.clicked.connect(lambda _c=False, name=name: (m.close(), choose(name)))
            g.addWidget(b, i // 7, i % 7)
        a = QWidgetAction(m)
        a.setDefaultWidget(w)
        m.addAction(a)
        m.addAction(tr("Bỏ kiểu bảng"), lambda: choose(None))

    m.aboutToShow.connect(fill)
    return m


def function_menu(tab: "SheetTab", category: str) -> QMenu:
    m = QMenu(tab)
    m.setStyleSheet("QMenu{menu-scrollable:1;}")

    def fill() -> None:
        if not m.actions():
            for name in functions.by_category(category):
                a = m.addAction(name, lambda name=name: tab.ctl.fml.insert_named(name))
                a.setToolTip(functions.signature(name) + ("\n" + functions.HELP[name] if name in functions.HELP else ""))
            m.setToolTipsVisible(True)

    m.aboutToShow.connect(fill)
    return m


def autosum(tab: "SheetTab") -> QMenu:
    f = tab.ctl.fml
    return menu_of(tab, [*((text, lambda k=k: f.autosum(k)) for k, text in (("SUM", tr("Tổng")), ("AVERAGE", tr("Trung bình")), ("COUNT", tr("Đếm số")),
                                                                            ("MAX", tr("Lớn nhất")), ("MIN", tr("Nhỏ nhất")))),
                         None, (tr("Hàm khác..."), f.insert_function)])


def names_menu(tab: "SheetTab") -> QMenu:
    m = QMenu(tab)

    def fill() -> None:
        m.clear()
        for n in sorted(tab.doc.names(), key=str.lower):
            m.addAction(literal_amp(n), lambda n=n: tab.ctl.fml.use_name(n))
        if not m.actions():
            m.addAction(tr("(chưa có tên nào)")).setEnabled(False)

    m.aboutToShow.connect(fill)
    return m


def paste(tab: "SheetTab") -> QMenu:
    c = tab.ctl.clip
    return menu_of(tab, [(tr("Dán"), c.paste, "paste"), (tr("Dán giá trị"), c.paste_values), (tr("Dán công thức"), c.paste_formulas),
                         (tr("Dán định dạng"), c.paste_formats), (tr("Chuyển vị"), c.paste_transpose), (tr("Dán liên kết"), c.paste_link), None,
                         tab.commands.action("home.paste_special")])


def clear(tab: "SheetTab") -> QMenu:
    c = tab.ctl.clip
    return menu_of(tab, [(tr("Xóa tất cả"), c.clear_all), (tr("Xóa định dạng"), c.clear_formats), (tr("Xóa nội dung (Delete)"), c.clear_contents),
                         (tr("Xóa bình luận"), c.clear_comments), (tr("Xóa liên kết"), c.clear_links)])


def fill(tab: "SheetTab") -> QMenu:
    c, a = tab.ctl.clip, tab.commands.action
    return menu_of(tab, [a("home.fill_down"), a("home.fill_right"), (tr("Điền lên trên"), c.fill_up), (tr("Điền sang trái"), c.fill_left), None,
                         (tr("Điền chuỗi..."), c.fill_series)])


def merge(tab: "SheetTab") -> QMenu:
    c = tab.ctl.cells
    return menu_of(tab, [(tr("Gộp và căn giữa"), c.merge_center, "mergecenter"), (tr("Gộp ô"), c.merge_only, "merge"),
                         (tr("Gộp theo từng hàng"), c.merge_across), (tr("Bỏ gộp"), c.unmerge)])
