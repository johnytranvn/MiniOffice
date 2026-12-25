"""Right panel: properties of the selected cell, table, chart, picture or shape. Pages are built on first use."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any, Callable

from PySide6.QtCore import QRectF, QSize, Qt
from PySide6.QtWidgets import (QAbstractSpinBox, QCheckBox, QComboBox, QDoubleSpinBox, QFontComboBox, QFormLayout, QFrame, QHBoxLayout, QLabel, QLineEdit, QListWidget,
                               QPushButton, QScrollArea, QSpinBox, QStackedWidget, QToolButton, QVBoxLayout, QWidget)

from minioffice.i18n import tr
from minioffice.modules.sheet import objects as ob
from minioffice.modules.sheet import styles
from minioffice.modules.sheet.controllers.format_controller import SIZES
from minioffice.modules.sheet.dialogs.common import combo, hint, swatch
from minioffice.modules.sheet.resources.icons import icon
from minioffice.modules.sheet.ribbon import menus
from minioffice.modules.writer import chart_lib

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.widget import SheetTab

PLACEMENT = {"move": tr("Di chuyển theo ô"), "size": tr("Di chuyển và co giãn theo ô"), "free": tr("Cố định, không theo ô")}


class ColorTool(QToolButton):
    """Shows a colour and opens the colour menu."""

    def __init__(self, pick: Callable[[str | None], None], none_text: str) -> None:
        super().__init__()
        self.setIconSize(QSize(18, 14))
        self.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        self.setMenu(menus.ColorMenu(self, pick, none_text))
        self.none_text = none_text

    def show_color(self, rgb: str | None) -> None:
        self.setIcon(swatch(rgb))
        self.setText("#" + rgb.upper() if rgb else self.none_text)


class _Page(QWidget):
    title = ""

    def __init__(self, tab: "SheetTab") -> None:
        super().__init__()
        self.tab, self.ctl = tab, tab.ctl
        self.busy = False       # True while the page shows new values (its widgets must not send commands)
        self.v = QVBoxLayout(self)
        self.v.setContentsMargins(10, 8, 10, 8)
        self.v.setSpacing(6)
        head = QHBoxLayout()
        lab = QLabel(self.title)
        lab.setObjectName("PanelTitle")
        head.addWidget(lab, 1)
        close = QToolButton()
        close.setAutoRaise(True)
        close.setIcon(icon("close"))
        close.setIconSize(QSize(13, 13))
        close.setToolTip(tr("Đóng bảng thuộc tính"))
        close.clicked.connect(lambda: tab.ctl.view.right_panel(False))
        head.addWidget(close)
        self.v.addLayout(head)
        self.build()
        self.v.addStretch(1)

    def build(self) -> None:
        raise NotImplementedError

    def sync(self) -> None:
        raise NotImplementedError

    def section(self, text: str) -> QFormLayout:
        lab = QLabel(text)
        lab.setObjectName("PropertySection")
        self.v.addWidget(lab)
        f = QFormLayout()
        f.setSpacing(5)
        f.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        self.v.addLayout(f)
        return f

    def row(self, *cids: str) -> QWidget:
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(1)
        for cid in cids:
            b = QToolButton()
            b.setDefaultAction(self.tab.commands.action(cid))
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
            b.setIconSize(QSize(17, 17))
            b.setAutoRaise(True)
            h.addWidget(b)
        h.addStretch(1)
        return w

    def user(self, fn: Callable[..., Any]) -> Callable[..., None]:
        """A slot that ignores changes made by :meth:`sync`."""
        def slot(*a: Any) -> None:
            if not self.busy:
                fn(*a)
        return slot

    def check(self, text: str, fn: Callable[[bool], Any]) -> QCheckBox:
        b = QCheckBox(text)
        b.toggled.connect(self.user(fn))
        return b

    def spin(self, lo: float, hi: float, fn: Callable[[], Any], suffix: str = "", decimals: int = 0) -> QDoubleSpinBox:
        s = QDoubleSpinBox()
        s.setRange(lo, hi)
        s.setDecimals(decimals)
        s.setSuffix(suffix)
        s.setKeyboardTracking(False)
        s.valueChanged.connect(self.user(lambda _v: fn()))
        return s


class CellPage(_Page):
    title = tr("Ô")

    def build(self) -> None:
        fmt, a = self.ctl.fmt, self.tab.commands.action
        f = self.section(tr("Phông chữ"))
        self.family = QFontComboBox()
        self.family.setMinimumWidth(60)
        self.family.textActivated.connect(fmt.family)
        self.size = QComboBox()
        self.size.setEditable(True)
        self.size.addItems([str(s) for s in SIZES])
        self.size.textActivated.connect(fmt.size)
        self.color = ColorTool(fmt.font_color, tr("Tự động"))
        f.addRow(self.family)
        f.addRow(tr("Cỡ chữ:"), self.size)
        f.addRow(self.row("home.bold", "home.italic", "home.underline", "home.underline2", "home.strike", "home.clear_format"))
        f.addRow(tr("Màu chữ:"), self.color)
        f = self.section(tr("Nền và viền"))
        self.fill = ColorTool(fmt.fill_color, tr("Không tô"))
        f.addRow(tr("Màu nền:"), self.fill)
        edge = QToolButton()
        edge.setDefaultAction(a("home.borders"))
        edge.setMenu(menus.borders(self.tab))
        edge.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        style = QToolButton()
        style.setDefaultAction(a("home.border_style"))
        style.setMenu(menus.line_style(self.tab))
        style.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        for b in (edge, style):
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
            h.addWidget(b)
        h.addStretch(1)
        f.addRow(tr("Đường viền:"), w)
        f = self.section(tr("Căn lề"))
        f.addRow(self.row("home.left", "home.center", "home.right", "home.indent_less", "home.indent_more"))
        f.addRow(self.row("home.top", "home.middle", "home.bottom", "home.wrap", "home.merge_center"))
        self.angle = QSpinBox()
        self.angle.setRange(-90, 90)
        self.angle.setSuffix("°")
        self.angle.setKeyboardTracking(False)
        self.angle.valueChanged.connect(self.user(lambda v: fmt.rotate(90 - v if v < 0 else v)))
        f.addRow(tr("Góc chữ:"), self.angle)
        f = self.section(tr("Định dạng số"))
        self.number = combo({k: v[0] for k, v in styles.NUMBER_FORMATS.items()})
        self.number.activated.connect(lambda _i: fmt.number_format(self.number.currentData()))
        f.addRow(self.number)
        f.addRow(self.row("home.nf_percent", "home.nf_currency", "home.dec_less", "home.dec_more"))
        f = self.section(tr("Bảo vệ"))
        self.locked = self.check(tr("Khóa ô"), lambda on: self.ctl.protect.lock_cells() if on else self.ctl.protect.unlock_cells())
        self.hidden = self.check(tr("Ẩn công thức"), lambda _on: self.ctl.protect.hide_formulas())
        f.addRow(self.locked)
        f.addRow(self.hidden)
        b = QPushButton(tr("Thêm tùy chọn..."))
        b.clicked.connect(lambda: fmt.format_cells())
        self.v.addWidget(b)

    def sync(self) -> None:
        st = self.ctl.fmt.current()
        self.family.setEditText(st.family)
        self.size.setEditText(f"{st.size:g}")
        self.color.show_color(st.color.name()[1:] if st.color else None)
        self.fill.show_color(st.fill.name()[1:] if st.fill else None)
        self.angle.setValue(0 if st.rotation == 255 else (90 - st.rotation if st.rotation > 90 else st.rotation))
        self.number.setCurrentIndex(self.number.findData(styles.format_key(st.numfmt)))
        self.locked.setChecked(st.locked)
        self.hidden.setChecked(st.hidden)


class TablePage(_Page):
    title = tr("Bảng")

    def build(self) -> None:
        opt = self.ctl.ins.table_option
        f = self.section(tr("Thông tin"))
        self.name = QLabel()
        self.name.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        f.addRow(self.name)
        f = self.section(tr("Kiểu bảng"))
        self.style_button = QToolButton()
        self.style_button.setIconSize(QSize(56, 38))
        self.style_button.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        self.style_button.setMenu(menus.table_styles(self.tab, lambda n: opt("style", n)))
        self.style_button.setToolTip(tr("Chọn kiểu bảng"))
        f.addRow(self.style_button)
        f = self.section(tr("Tùy chọn"))
        self.boxes = {}
        for key, text in (("header", tr("Dòng tiêu đề")), ("total", tr("Dòng tổng")), ("rows", tr("Kẻ sọc hàng")), ("columns", tr("Kẻ sọc cột")),
                          ("first", tr("Nhấn cột đầu")), ("last", tr("Nhấn cột cuối")), ("filter", tr("Nút lọc"))):
            self.boxes[key] = self.check(text, lambda on, key=key: opt(key, on))
            f.addRow(self.boxes[key])
        b = QPushButton(tr("Chuyển thành vùng thường"))
        b.clicked.connect(self.ctl.ins.table_to_range)
        self.v.addWidget(b)

    def sync(self) -> None:
        t = self.tab.model().table_at(*self.tab.sel.current())
        if t is None:
            return
        i = t.tableStyleInfo
        self.name.setText(f"{t.name}  ({t.ref})")
        self.style_button.setIcon(menus.table_icon(i.name if i else "", styles.theme_of(self.tab.doc.wb)))
        for key, on in (("header", t.headerRowCount != 0), ("total", bool(t.totalsRowCount)), ("rows", bool(i and i.showRowStripes)),
                        ("columns", bool(i and i.showColumnStripes)), ("first", bool(i and i.showFirstColumn)), ("last", bool(i and i.showLastColumn)),
                        ("filter", t.autoFilter is not None)):
            self.boxes[key].setChecked(on)
        self.boxes["filter"].setEnabled(t.headerRowCount != 0)


class _ObjectPage(_Page):
    """Size, position, order and rotation, shared by charts, pictures and shapes."""

    ratio = False
    turn = True

    def geometry_part(self) -> None:
        o = self.ctl.obj
        f = self.section(tr("Kích thước và vị trí"))
        self.w, self.h = self.spin(8, 8000, lambda: self._resize("w"), " px"), self.spin(8, 8000, lambda: self._resize("h"), " px")
        self.keep = QCheckBox(tr("Giữ tỷ lệ"))
        self.keep.setChecked(self.ratio)
        self.x, self.y = self.spin(0, 500_000, self._move, " px"), self.spin(0, 5_000_000, self._move, " px")
        f.addRow(tr("Rộng:"), self.w)
        f.addRow(tr("Cao:"), self.h)
        f.addRow(self.keep)
        f.addRow(tr("Từ trái:"), self.x)
        f.addRow(tr("Từ trên:"), self.y)
        self.place = combo(PLACEMENT)
        self.place.activated.connect(lambda _i: o.placement(self.place.currentData()))
        f.addRow(tr("Bám theo:"), self.place)
        if self.turn:
            self.rot = self.spin(0, 359, lambda: o.rotate(self.rot.value(), absolute=True), "°")
            self.rot.setWrapping(True)
            f.addRow(tr("Xoay:"), self.rot)
        f = self.section(tr("Sắp xếp"))
        f.addRow(self.row("layout.forward", "layout.backward", "layout.group", "layout.ungroup"))
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(1)
        for key, ic, tip in (("left", "left", tr("Căn trái")), ("center", "center", tr("Căn giữa")), ("right", "right", tr("Căn phải")),
                             ("top", "top", tr("Căn trên")), ("middle", "middle", tr("Căn giữa theo chiều dọc")), ("bottom", "bottom", tr("Căn dưới"))):
            b = QToolButton()
            b.setIcon(icon(ic))
            b.setIconSize(QSize(17, 17))
            b.setAutoRaise(True)
            b.setToolTip(tip)
            b.clicked.connect(lambda _c=False, key=key: o.align(key))
            h.addWidget(b)
        h.addStretch(1)
        f.addRow(w)

    def _resize(self, which: str) -> None:
        r = self.ctl.obj.rect()
        w, h = self.w.value(), self.h.value()
        if self.keep.isChecked() and r.width() and r.height():
            if which == "w":
                h = w * r.height() / r.width()
            else:
                w = h * r.width() / r.height()
        self.ctl.obj.set_rect(QRectF(r.x(), r.y(), w, h))

    def _move(self) -> None:
        r = self.ctl.obj.rect()
        self.ctl.obj.set_rect(QRectF(self.x.value(), self.y.value(), r.width(), r.height()), tr("Di chuyển"))

    def sync(self) -> None:
        obj = self.ctl.obj.selected[0]
        r = self.ctl.obj.rect(obj)
        for s, v in ((self.w, r.width()), (self.h, r.height()), (self.x, r.x()), (self.y, r.y())):
            s.setValue(round(v))
        self.place.setCurrentIndex(self.place.findData(ob.placement(obj)))
        if self.turn:
            self.rot.setValue(round(ob.rotation(obj)) % 360)


class ChartPage(_ObjectPage):
    title = tr("Biểu đồ")
    turn = False

    def build(self) -> None:
        ch = self.ctl.obj.change_chart
        f = self.section(tr("Loại và kiểu"))
        self.kind = combo({k: v[0] for k, v in ob.KINDS.items()})
        self.kind.activated.connect(lambda _i: ch(kind=self.kind.currentData()))
        self.palette_box = combo(chart_lib.PALETTE_NAMES)
        self.palette_box.activated.connect(lambda _i: ch(palette=self.palette_box.currentData()))
        f.addRow(tr("Loại:"), self.kind)
        f.addRow(tr("Bộ màu:"), self.palette_box)
        f = self.section(tr("Tiêu đề và chú giải"))
        self.text = {}
        for key, label in (("title", tr("Tiêu đề:")), ("x_title", tr("Trục ngang:")), ("y_title", tr("Trục dọc:"))):
            e = QLineEdit()
            e.editingFinished.connect(lambda key=key, e=e: self._text(key, e))
            self.text[key] = e
            f.addRow(label, e)
        self.legend = combo(ob.LEGEND)
        self.legend.activated.connect(lambda _i: ch(legend=self.legend.currentData()))
        f.addRow(tr("Chú giải:"), self.legend)
        self.boxes = {}
        for key, label in (("axes", tr("Hiện trục")), ("grid", tr("Đường lưới biểu đồ")), ("labels", tr("Hiện giá trị"))):
            self.boxes[key] = self.check(label, lambda on, key=key: ch(**{key: on}))
            f.addRow(self.boxes[key])
        f = self.section(tr("Chuỗi dữ liệu"))
        self.series = QListWidget()
        self.series.setMaximumHeight(90)
        f.addRow(self.series)
        b = QPushButton(tr("Sửa dữ liệu..."))
        b.clicked.connect(self.ctl.obj.chart_design)
        f.addRow(b)
        self.note = hint(tr("Loại biểu đồ này chỉ được giữ nguyên, chưa sửa được trong MiniSpreadsheet."))
        self.v.addWidget(self.note)
        self.geometry_part()

    def _text(self, key: str, e: QLineEdit) -> None:
        sel = self.ctl.obj.selected
        info = ob.chart_info(sel[0]) if sel and ob.kind_of(sel[0]) == "chart" else None
        if not self.busy and info is not None and getattr(info, key) != e.text().strip():
            self.ctl.obj.change_chart(**{key: e.text().strip()})

    def sync(self) -> None:
        super().sync()
        info = ob.chart_info(self.ctl.obj.selected[0])
        self.note.setVisible(info is None)
        for w in (self.kind, self.palette_box, self.legend, self.series, *self.text.values(), *self.boxes.values()):
            w.setEnabled(info is not None)
        if info is None:
            return
        self.kind.setCurrentIndex(self.kind.findData(info.kind))
        self.palette_box.setCurrentIndex(self.palette_box.findData(info.palette or "office"))
        self.legend.setCurrentIndex(self.legend.findData(info.legend))
        for key, e in self.text.items():
            if not e.hasFocus():
                e.setText(getattr(info, key))
        for key, b in self.boxes.items():
            b.setChecked(getattr(info, key))
        self.series.clear()
        for name, ref in info.series:
            v = ob.read_ref(self.tab.doc, self.tab.ws, name.lstrip("=")) if name.startswith("=") else [name]
            self.series.addItem(f"{v[0] if v else ''}  {ref}")


class ImagePage(_ObjectPage):
    title = tr("Hình ảnh")
    ratio = True

    def build(self) -> None:
        self.geometry_part()


class ShapePage(_ObjectPage):
    title = tr("Hình dạng")
    DASH = {"solid": tr("Nét liền"), "dash": tr("Gạch"), "dot": tr("Chấm"), "dashdot": tr("Gạch chấm")}

    def build(self) -> None:
        c = self.ctl.obj.change_spec
        rgb = lambda v: "#" + v if v else None  # noqa: E731
        f = self.section(tr("Nền và viền"))
        self.fill = ColorTool(lambda v: c(fill=rgb(v)), tr("Không tô"))
        self.line = ColorTool(lambda v: c(line=rgb(v)), tr("Không viền"))
        self.width_box = self.spin(0, 20, lambda: c(line_w=self.width_box.value()), " px", 1)
        self.dash = combo(self.DASH)
        self.dash.activated.connect(lambda _i: c(dash=self.dash.currentData()))
        f.addRow(tr("Màu nền:"), self.fill)
        f.addRow(tr("Màu viền:"), self.line)
        f.addRow(tr("Độ dày:"), self.width_box)
        f.addRow(tr("Kiểu nét:"), self.dash)
        self.form = f
        b = QPushButton(tr("Sửa nội dung..."))
        b.clicked.connect(lambda: self.ctl.obj.edit(self.ctl.obj.selected[0]))
        self.edit = b
        self.v.addWidget(b)
        self.geometry_part()

    def sync(self) -> None:
        super().sync()
        spec = ob.spec_of(self.ctl.obj.selected[0]) or {}
        name = lambda v: str(v)[1:7] if v else None  # noqa: E731
        self.fill.show_color(name(spec.get("fill")))
        self.line.show_color(name(spec.get("line")))
        self.width_box.setValue(float(spec.get("line_w", 0) or 0))
        self.dash.setCurrentIndex(max(0, self.dash.findData(spec.get("dash") or "solid")))
        drawn = spec.get("kind") in ("shape", "textbox")
        self.form.setRowVisible(self.fill, drawn or spec.get("kind") == "icon")
        for w in (self.line, self.width_box, self.dash):
            self.form.setRowVisible(w, drawn)
        self.edit.setVisible(spec.get("kind") != "icon")


class PropertiesPanel(QWidget):
    PAGES = (("cell", "format", tr("Thuộc tính ô"), CellPage), ("table", "table", tr("Thuộc tính bảng"), TablePage),
             ("chart", "c_column", tr("Thuộc tính biểu đồ"), ChartPage), ("image", "image", tr("Thuộc tính hình ảnh"), ImagePage),
             ("shape", "shapes", tr("Thuộc tính hình"), ShapePage))

    def __init__(self, tab: "SheetTab") -> None:
        super().__init__()
        self.tab = tab
        self.current = "cell"
        self.pages: dict[str, _Page] = {}
        h = QHBoxLayout(self)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(0)
        self.panel = QFrame()
        self.panel.setObjectName("SidePanel")
        self.panel.setFixedWidth(250)
        v = QVBoxLayout(self.panel)
        v.setContentsMargins(0, 0, 0, 0)
        self.stack = QStackedWidget()
        v.addWidget(self.stack)
        h.addWidget(self.panel)
        rail = QWidget()
        rail.setObjectName("SideRail")
        rail.setFixedWidth(40)
        v = QVBoxLayout(rail)
        v.setContentsMargins(3, 6, 3, 6)
        v.setSpacing(4)
        self.rail: dict[str, QToolButton] = {}
        for key, ic, tip, _cls in self.PAGES:
            b = QToolButton()
            b.setObjectName("SideRailButton")
            b.setIcon(icon(ic))
            b.setIconSize(QSize(20, 20))
            b.setFixedSize(34, 34)
            b.setCheckable(True)
            b.setAutoRaise(True)
            b.setToolTip(tip)
            b.clicked.connect(lambda _c=False, key=key: self._toggle(key))
            v.addWidget(b)
            self.rail[key] = b
        v.addStretch(1)
        h.addWidget(rail)

    def _toggle(self, key: str) -> None:
        if self.is_open() and key == self.current:
            self.set_open(False)
        else:
            self.show_page(key)
        self.tab.sync_view_actions()

    def is_open(self) -> bool:
        return not self.panel.isHidden()

    def set_open(self, on: bool) -> None:
        self.panel.setVisible(on)
        self.sync()

    def context(self) -> str:
        """The page that fits the selection."""
        sel = self.tab.ctl.obj.selected
        return ob.kind_of(sel[0]) if sel else "cell"

    def possible(self) -> set[str]:
        sel = self.tab.ctl.obj.selected
        if sel:
            return {ob.kind_of(sel[0])}
        return {"cell"} | ({"table"} if self.tab.model().table_at(*self.tab.sel.current()) is not None else set())

    def show_page(self, key: str) -> None:
        self.current = key
        self.panel.show()
        self.sync()

    def sync(self) -> None:
        """Follow the selection and show its current values."""
        can = self.possible()
        if self.current not in can:
            self.current = self.context()
        for k, b in self.rail.items():
            b.setEnabled(k in can)
            b.setChecked(self.is_open() and k == self.current)
        if not self.is_open():
            return
        if self.current not in self.pages:
            page = next(cls for k, _i, _t, cls in self.PAGES if k == self.current)(self.tab)
            for w in page.findChildren(QWidget):
                if isinstance(w, (QComboBox, QAbstractSpinBox, QLineEdit)):
                    w.setMinimumWidth(50)   # long list entries must not make the page wider than the panel
            area = QScrollArea()
            area.setWidgetResizable(True)
            area.setFrameShape(QScrollArea.Shape.NoFrame)
            area.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
            area.setWidget(page)
            page.area = area
            self.stack.addWidget(area)
            self.pages[self.current] = page
        page = self.pages[self.current]
        self.stack.setCurrentWidget(page.area)
        page.busy = True
        try:
            page.sync()
        finally:
            page.busy = False
        page.setEnabled(self.tab.can_change())


