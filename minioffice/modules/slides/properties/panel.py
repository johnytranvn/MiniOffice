"""Right panel: properties of the slide or the selected object, effects, transition, comments and the object list."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any, Callable

from PySide6.QtCore import QSize, Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (QButtonGroup, QComboBox, QDoubleSpinBox, QFrame, QHBoxLayout, QLabel, QLineEdit, QListWidget, QListWidgetItem, QMenu, QPlainTextEdit,
                               QPushButton, QScrollArea, QSlider, QStackedWidget, QToolButton, QVBoxLayout, QWidget)

from minioffice.i18n import tr
from minioffice.modules.sheet.dialogs.common import combo, hint
from minioffice.modules.sheet.sidebar.properties_panel import _Page as _SheetPage
from minioffice.modules.slides import charts, objects, tables
from minioffice.modules.slides.animation.effects import EFFECTS
from minioffice.modules.slides.animation.transitions import TRANSITIONS
from minioffice.modules.slides.controllers import format_controller as fc
from minioffice.modules.slides.controllers.picture_controller import RECOLOR
from minioffice.modules.slides.controllers.text_controller import SIZES
from minioffice.modules.slides.oox import child, to_qcolor
from minioffice.modules.slides.render import shape_id
from minioffice.modules.slides.resources.icons import icon
from minioffice.modules.slides.ribbon import menus
from minioffice.modules.slides.ribbon.animations_tab import STARTS

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.widget import SlidesTab

CM = 96 / 2.54


class ColorTool(QToolButton):
    """Shows a colour and opens the colour menu."""

    def __init__(self, tab: "SlidesTab", pick: Callable[[str | None], None], none_text: str = "", menu: QMenu | None = None) -> None:
        super().__init__()
        self.tab, self.none_text = tab, none_text
        self.setIconSize(QSize(18, 14))
        self.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        self.setMenu(menu or menus.ColorMenu(tab, pick, none_text))

    def show_color(self, value: str | QColor | None, text: str = "") -> None:
        if isinstance(value, QColor):
            value = value.name()[1:].upper()
        own = self.tab.scene.own
        self.setIcon(menus.swatch(to_qcolor(value, own.theme) if value and own is not None else None, 18, 14))
        self.setText(text or (menus.color_name(value) if value else self.none_text or tr("Tự động")))


class _Page(_SheetPage):
    needs_edit = True

    def __init__(self, tab: "SlidesTab") -> None:
        super().__init__(tab)
        for w in self.findChildren(QComboBox):      # long entries must not make the panel wider
            w.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
            w.setMinimumContentsLength(6)
        for w in self.findChildren(QDoubleSpinBox):
            w.setMinimumWidth(64)

    def button(self, text: str, fn: Callable[[], Any], tip: str = "") -> QPushButton:
        b = QPushButton(text)
        b.setToolTip(tip)
        b.clicked.connect(lambda _c=False: fn())
        return b

    def pick(self, text: str, menu: QMenu, ic: str = "") -> QToolButton:
        b = QToolButton()
        b.setText(text)
        if ic:
            b.setIcon(icon(ic))
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        b.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        b.setMenu(menu)
        return b

    def pair(self, *ws: QWidget) -> QWidget:
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(4)
        for x in ws:
            h.addWidget(x)
        return w

    def percent(self, fn: Callable[[int], Any]) -> tuple[QWidget, QSlider, QLabel]:
        s, lab = QSlider(Qt.Orientation.Horizontal), QLabel("0%")
        lab.setMinimumWidth(38)
        s.setRange(0, 100)
        s.valueChanged.connect(lambda v: lab.setText(f"{v}%"))
        s.valueChanged.connect(self.user(fn))
        return self.pair(s, lab), s, lab


class SlidePage(_Page):
    title = tr("Slide")

    def build(self) -> None:
        d, t = self.ctl.design, self.tab
        f = self.section(tr("Nội dung##content"))
        self.title_edit, self.body_edit = QPlainTextEdit(), QPlainTextEdit()
        self.title_edit.setFixedHeight(48)
        self.body_edit.setFixedHeight(110)
        self.body_edit.setTabStopDistance(24)
        self.title_edit.setPlaceholderText(tr("Tiêu đề"))
        self.body_edit.setPlaceholderText(tr("Nội dung, mỗi dòng một ý; phím Tab để thụt vào"))
        self.title_edit.textChanged.connect(self.user(lambda: self._write(t.doc.title_shape, self.title_edit, "title")))
        self.body_edit.textChanged.connect(self.user(lambda: self._write(t.doc.body_shape, self.body_edit, "body")))
        f.addRow(self.title_edit)
        f.addRow(self.body_edit)
        f = self.section(tr("Slide"))
        self.name = QLineEdit()
        self.name.setPlaceholderText(tr("Tên slide"))
        self.name.editingFinished.connect(self.user(self._rename))
        f.addRow(tr("Tên:"), self.name)
        self.layout_name = self.pick("", menus.layouts(t, self.ctl.slides.set_layout), "p_layout")
        f.addRow(tr("Bố cục:"), self.layout_name)
        self.size = self.pick("", menus.menu_of(t, [t.commands.action("design." + k) for k in ("size169", "size43", "size_custom")]), "p_size169")
        f.addRow(tr("Khổ:"), self.size)
        self.hidden = self.check(tr("Ẩn khi trình chiếu"), lambda _on: self.ctl.slides.hide())
        f.addRow(self.hidden)
        f = self.section(tr("Nền"))
        self.back = ColorTool(t, lambda v: d.back_color(v) if v else d.back_reset(), tr("Theo chủ đề"))
        f.addRow(tr("Màu nền:"), self.back)
        f.addRow(self.pair(self.pick(tr("Kiểu nền"), menus.backgrounds(t)), self.button(tr("Ảnh..."), d.back_picture)))
        pats = menus.grid_menu(t, lambda: [(text, menus._pattern_icon(t, k), lambda k=k: d.back_pattern(k, "accent1+60")) for k, text in fc.PATTERNS.items()], 5, QSize(30, 22))
        f.addRow(tr("Hoa văn:"), self.pick(tr("Chọn..."), pats))
        w, self.alpha, _l = self.percent(lambda v: d.back_alpha(1 - v / 100))
        f.addRow(tr("Trong suốt:"), w)
        self.graphics = self.check(tr("Ẩn hình trang trí của chủ đề"), d.hide_graphics)
        f.addRow(self.graphics)
        f.addRow(self.pair(self.button(tr("Đặt lại"), d.back_reset), self.button(tr("Áp cho tất cả"), d.back_to_all)))

    def _rename(self) -> None:
        s = self.tab.current_slide()
        if s is not None and self.name.text().strip() != (s._element.cSld.get("name") or ""):
            self.ctl.slides.set_name(self.name.text().strip())

    def _write(self, find: Callable[[Any], Any], edit: QPlainTextEdit, key: str) -> None:
        t, s = self.tab, self.tab.current_slide()
        sh = find(s) if s is not None else None
        if sh is None or t.read_only:
            return
        t.finish_editing()
        with t.change(tr("Sửa chữ"), merge=f"{key}{s.slide_id}"):
            t.doc.set_shape_text(sh, edit.toPlainText())

    def sync(self) -> None:
        t, s = self.tab, self.tab.current_slide()
        doc, ro = t.doc, t.read_only
        for edit, find in ((self.title_edit, doc.title_shape), (self.body_edit, doc.body_shape)):
            sh = find(s) if s is not None else None
            text = doc.shape_text(sh) if sh is not None else ""
            if edit.toPlainText() != text:
                edit.setPlainText(text)
            edit.setEnabled(sh is not None)
            edit.setReadOnly(ro)
        if s is None:
            return
        self.name.setText(s._element.cSld.get("name") or "")
        self.name.setPlaceholderText(doc.slide_title(s) or tr("Tên slide"))
        self.layout_name.setText(s.slide_layout.name)
        w, h = doc.size
        self.size.setText(f"{w / 360000:.4g} × {h / 360000:.4g} cm")
        self.hidden.setChecked(doc.is_hidden(s))
        kind, col, a = self.ctl.design.back_info()
        self.back.show_color(col, {"gradient": tr("Chuyển màu"), "picture": tr("Ảnh"), "pattern": tr("Hoa văn")}.get(kind, ""))
        self.alpha.setValue(round(a))
        self.graphics.setChecked(s._element.get("showMasterSp") == "0")


class FramePart:
    """Position, size, rotation and proportions; shared by the object pages."""

    def __init__(self, page: _Page) -> None:
        self.page = page
        ar = page.ctl.arrange
        f = page.section(tr("Vị trí và kích thước"))
        cm = lambda k: page.spin(-200 if k in "xy" else 0.05, 300, lambda: ar.set_values(**{k: self.boxes[k].value() * CM}), " cm", 2)  # noqa: E731
        self.boxes: dict[str, QDoubleSpinBox] = {k: cm(k) for k in ("x", "y", "w", "h")}
        self.boxes["rot"] = page.spin(0, 360, lambda: ar.set_values(rot=self.boxes["rot"].value() % 360), "°")
        for k in "xywh":
            self.boxes[k].setSingleStep(0.1)
        self.boxes["rot"].setSingleStep(15)
        for a, b, text in (("x", "y", tr("Vị trí:")), ("w", "h", tr("Cỡ (rộng, cao):"))):
            lab = QLabel(text)
            f.addRow(lab)
            f.addRow(page.pair(self.boxes[a], self.boxes[b]))
        f.addRow(tr("Xoay:"), self.boxes["rot"])
        self.ratio = page.check(tr("Khóa tỷ lệ"), ar.keep_ratio)
        f.addRow(self.ratio)
        f.addRow(page.row("home.front", "home.forward", "home.backward", "home.back", "home.group", "home.ungroup"))

    def sync(self) -> None:
        els = self.page.tab.selected()
        if not els:
            return
        f = self.page.ctl.arrange.frame(els[0])
        for k, v in (("x", f.x / CM), ("y", f.y / CM), ("w", f.w / CM), ("h", f.h / CM), ("rot", f.rot % 360)):
            self.boxes[k].setValue(v)
        self.ratio.setChecked(objects.keeps_ratio(els[0]))


class LookPart:
    """Outline, shadow, glow and soft edges."""

    def __init__(self, page: _Page, title: str) -> None:
        self.page, fmt, t = page, page.ctl.fmt, page.tab
        f = page.section(title)
        self.line = ColorTool(t, fmt.line, tr("Không viền"))
        f.addRow(tr("Màu:"), self.line)
        self.width = page.spin(0, 40, lambda: fmt.line_width(self.width.value()), " pt", 2)
        self.width.setSingleStep(0.5)
        f.addRow(tr("Độ dày:"), self.width)
        self.dash = combo(fc.DASHES)
        self.dash.activated.connect(page.user(lambda _i: fmt.line_dash(self.dash.currentData())))
        f.addRow(tr("Kiểu nét:"), self.dash)
        f = page.section(tr("Hiệu ứng"))
        self.shadow = combo(fc.SHADOWS)
        self.shadow.activated.connect(page.user(lambda _i: fmt.shadow(self.shadow.currentData())))
        f.addRow(tr("Đổ bóng:"), self.shadow)
        f.addRow(page.pick(tr("Hiệu ứng khác"), menus.effects(t), "p_effects"))

    def sync(self) -> None:
        col, w, dash = self.page.ctl.fmt.line_info()
        self.line.show_color(col)
        self.width.setValue(w)
        self.dash.setCurrentIndex(self.dash.findData(dash))
        self.shadow.setCurrentIndex(max(0, self.shadow.findData(self.page.ctl.fmt.shadow_info())))


class ShapePage(_Page):
    title = tr("Hình##shape")

    def build(self) -> None:
        fmt, t = self.ctl.fmt, self.tab
        f = self.section(tr("Nền"))
        self.fill = ColorTool(t, fmt.fill, tr("Không tô"), menus.fill_menu(t))
        f.addRow(tr("Màu nền:"), self.fill)
        w, self.alpha, _l = self.percent(fmt.alpha)
        f.addRow(tr("Trong suốt:"), w)
        f.addRow(self.pair(self.pick(tr("Kiểu nhanh"), menus.quick_styles(t)), self.pick(tr("Đổi hình"), menus.shapes(t, fmt.change_shape))))
        self.look = LookPart(self, tr("Đường viền##line"))
        self.frame = FramePart(self)

    def sync(self) -> None:
        kind, col, a = self.ctl.fmt.fill_info()
        self.fill.show_color(col if kind != "none" else None, {"gradient": tr("Chuyển màu"), "picture": tr("Ảnh"), "pattern": tr("Hoa văn"), "none": tr("Không tô")}.get(kind, ""))
        self.alpha.setValue(round(a))
        self.look.sync()
        self.frame.sync()


class PicturePage(_Page):
    title = tr("Hình ảnh")

    def build(self) -> None:
        c, t = self.ctl.picture, self.tab
        f = self.section(tr("Ảnh"))
        f.addRow(self.pair(self.button(tr("Thay ảnh..."), c.replace), self.button(tr("Cắt ảnh"), c.crop)))
        f.addRow(self.pair(self.button(tr("Kích thước gốc"), c.original_size), self.button(tr("Đặt lại"), c.reset)))
        f = self.section(tr("Hiệu chỉnh"))
        self.bright = self.spin(-100, 100, lambda: c.light(bright=self.bright.value()), "%")
        self.contrast = self.spin(-100, 100, lambda: c.light(contrast=self.contrast.value()), "%")
        f.addRow(tr("Độ sáng:"), self.bright)
        f.addRow(tr("Tương phản:"), self.contrast)
        self.recolor = combo(RECOLOR)
        self.recolor.activated.connect(self.user(lambda _i: c.recolor(self.recolor.currentData())))
        f.addRow(tr("Màu ảnh:"), self.recolor)
        w, self.alpha, _l = self.percent(self.ctl.fmt.alpha)
        f.addRow(tr("Trong suốt:"), w)
        f = self.section(tr("Ảnh và chữ"))
        self.wrap = combo({"front": tr("Trước chữ"), "back": tr("Sau chữ")})
        self.wrap.setToolTip(tr("Tệp trình chiếu không có kiểu chữ chạy quanh ảnh; ảnh nằm trước hoặc sau các đối tượng khác."))
        self.wrap.activated.connect(self.user(lambda _i: getattr(self.ctl.arrange, self.wrap.currentData())()))
        f.addRow(tr("Vị trí:"), self.wrap)
        f.addRow(self.button(tr("Văn bản thay thế..."), c.alt_text))
        self.look = LookPart(self, tr("Đường viền##line"))
        self.frame = FramePart(self)
        self.pick_shape = self.pick(tr("Cắt theo hình"), menus.shapes(t, c.crop_shape))
        self.v.addWidget(self.pick_shape)

    def sync(self) -> None:
        b, c = self.ctl.picture.light_info()
        self.bright.setValue(b)
        self.contrast.setValue(c)
        self.alpha.setValue(round(self.ctl.fmt.fill_info()[2]))
        self.recolor.setCurrentIndex(max(0, self.recolor.findData(self.ctl.picture.recolor_info())))
        els = objects.objects(self.tab.current_slide())
        sel = self.tab.selected()
        self.wrap.setCurrentIndex(1 if sel and len(els) > 1 and els[0] is sel[0] else 0)
        self.look.sync()
        self.frame.sync()


class TablePage(_Page):
    title = tr("Bảng")

    def build(self) -> None:
        c, t = self.ctl.table, self.tab
        f = self.section(tr("Kiểu bảng"))
        self.info = QLabel()
        f.addRow(self.info)
        self.style_button = self.pick("", menus.table_styles(t))
        self.style_button.setIconSize(QSize(60, 40))
        self.style_button.setToolTip(tr("Chọn kiểu bảng"))
        f.addRow(self.style_button)
        self.boxes = {}
        for key, text in (("firstRow", tr("Hàng tiêu đề")), ("lastRow", tr("Hàng tổng")), ("bandRow", tr("Hàng xen kẽ")), ("firstCol", tr("Cột đầu")), ("lastCol", tr("Cột cuối")), ("bandCol", tr("Cột xen kẽ"))):
            self.boxes[key] = self.check(text, lambda on, key=key: c.option(key, on))
        keys = list(self.boxes)
        for a, b in zip(keys[::2], keys[1::2]):
            f.addRow(self.pair(self.boxes[a], self.boxes[b]))
        f = self.section(tr("Ô đang chọn"))
        self.fill = ColorTool(t, self.ctl.fmt.fill, tr("Không tô"), menus.fill_menu(t))
        f.addRow(tr("Màu nền:"), self.fill)
        f.addRow(tr("Đường viền:"), self.pick(tr("Chọn..."), menus.borders(t), "border_all"))
        self.w = self.spin(0.3, 100, lambda: c.cell_size(w=self.w.value() * CM), " cm", 2)
        self.h = self.spin(0.3, 100, lambda: c.cell_size(h=self.h.value() * CM), " cm", 2)
        f.addRow(tr("Rộng cột:"), self.w)
        f.addRow(tr("Cao hàng:"), self.h)
        f.addRow(self.row("table.row_above", "table.row_below", "table.col_left", "table.col_right", "table.merge", "table.split"))
        self.frame = FramePart(self)

    def sync(self) -> None:
        el = objects.core(self.tab.selected()[0])
        tbl = tables.tbl_of(el)
        if tbl is None:
            return
        rows, grid = tables.rows_of(tbl), list(child(tbl, "tblGrid"))
        self.info.setText(tr("{r} hàng × {c} cột", r=len(rows), c=len(grid)))
        sid = tables.style_id(tbl)
        self.style_button.setIcon(tables.style_icon(sid if sid in tables.STYLES else "{2D5ABB26-0587-4C30-8999-92F81FD0307C}", self.tab.scene.own.theme))
        for k, b in self.boxes.items():
            b.setChecked(tables.flag(tbl, k))
        a = self.tab.sel.cells or (0, 0, 0, 0)
        i, j = min(a[0], len(rows) - 1), min(a[1], len(grid) - 1)
        self.w.setValue(int(grid[j].get("w")) / 360000)
        self.h.setValue(int(rows[i].get("h")) / 360000)
        self.fill.show_color(tables.TableLayout(self.tab.renderer, el, self.tab.scene.own).fill(i, j))
        self.frame.sync()


class ChartPage(_Page):
    title = tr("Biểu đồ")

    def build(self) -> None:
        c, t = self.ctl.chart, self.tab
        f = self.section(tr("Loại và dữ liệu"))
        self.kind = combo({k: v[0] for k, v in charts.KINDS.items()})
        self.kind.activated.connect(self.user(lambda _i: c.set_kind(self.kind.currentData())))
        f.addRow(self.kind)
        f.addRow(self.button(tr("Sửa dữ liệu..."), c.edit_data))
        f = self.section(tr("Thành phần"))
        self.edits: dict[str, QLineEdit] = {}
        for key, text in (("title", tr("Tiêu đề:")), ("x_title", tr("Trục ngang:")), ("y_title", tr("Trục dọc:"))):
            e = self.edits[key] = QLineEdit()
            e.editingFinished.connect(self.user(lambda key=key: self._text(key)))
            f.addRow(text, e)
        self.legend = combo(charts.LEGENDS)
        self.legend.activated.connect(self.user(lambda _i: c.option(legend=self.legend.currentData())))
        f.addRow(tr("Chú giải:"), self.legend)
        self.labels = self.check(tr("Nhãn số liệu"), lambda on: c.option(labels=on))
        self.grid = self.check(tr("Đường lưới"), lambda on: c.option(grid=on))
        f.addRow(self.labels)
        f.addRow(self.grid)
        f = self.section(tr("Màu và kiểu"))
        f.addRow(self.pair(self.pick(tr("Bộ màu"), menus.chart_palettes(t), "p_colors"), self.pick(tr("Kiểu"), menus.chart_styles(t), "chartdesign")))
        self.series = QComboBox()
        f.addRow(tr("Chuỗi:"), self.series)
        f.addRow(tr("Màu chuỗi:"), self.pick(tr("Chọn..."), menus.ColorMenu(t, lambda v: c.series_color(self.series.currentIndex(), v)), "fillcolor"))
        self.frame = FramePart(self)

    def _text(self, key: str) -> None:
        s = self.ctl.chart.spec()
        if s is not None and getattr(s, key) != self.edits[key].text():
            self.ctl.chart.option(**{key: self.edits[key].text()})

    def sync(self) -> None:
        s = self.ctl.chart.spec()
        if s is None:
            return
        self.kind.setCurrentIndex(self.kind.findData(s.kind))
        for k, e in self.edits.items():
            e.setText(getattr(s, k))
            e.setEnabled(k == "title" or s.kind not in ("pie", "doughnut"))
        self.legend.setCurrentIndex(max(0, self.legend.findData(s.legend)))
        self.labels.setChecked(s.labels)
        self.grid.setChecked(s.grid)
        names = [n or tr("Chuỗi {n}", n=i + 1) for i, (n, _v) in enumerate(s.series)]
        if s.kind in ("pie", "doughnut"):
            names = list(map(str, s.cats))
        if [self.series.itemText(i) for i in range(self.series.count())] != names:
            self.series.clear()
            self.series.addItems(names)
        self.frame.sync()


class TextPage(_Page):
    title = tr("Văn bản##text")

    def build(self) -> None:
        x, t = self.ctl.txt, self.tab
        f = self.section(tr("Phông chữ"))
        from PySide6.QtWidgets import QFontComboBox

        self.family = QFontComboBox()
        self.family.setMinimumWidth(60)
        self.family.textActivated.connect(x.family)
        self.size = QComboBox()
        self.size.setEditable(True)
        self.size.addItems([f"{s:g}" for s in SIZES])
        self.size.textActivated.connect(self._size)
        f.addRow(self.family)
        f.addRow(tr("Cỡ chữ:"), self.size)
        f.addRow(self.row("home.bold", "home.italic", "home.underline", "home.strike", "home.superscript", "home.subscript", "home.clear_format"))
        self.color = ColorTool(t, x.color, tr("Theo chủ đề"))
        self.mark = ColorTool(t, x.highlight, tr("Không tô"))
        f.addRow(tr("Màu chữ:"), self.color)
        f.addRow(tr("Tô nền chữ:"), self.mark)
        self.spacing = self.spin(-10, 50, lambda: x.spacing(self.spacing.value()), " pt", 1)
        f.addRow(tr("Giãn ký tự:"), self.spacing)
        f = self.section(tr("Đoạn văn"))
        f.addRow(self.row("home.left", "home.center", "home.right", "home.justify", "home.indent_less", "home.indent_more"))
        self.line = self.spin(0.5, 5, lambda: x.line_spacing(self.line.value()), "", 2)
        self.line.setSingleStep(0.1)
        self.before = self.spin(0, 200, lambda: x.para_spacing(before=self.before.value()), " pt", 1)
        self.after = self.spin(0, 200, lambda: x.para_spacing(after=self.after.value()), " pt", 1)
        f.addRow(tr("Giãn dòng:"), self.line)
        f.addRow(tr("Trước đoạn:"), self.before)
        f.addRow(tr("Sau đoạn:"), self.after)
        f = self.section(tr("Khung chữ"))
        self.anchor = combo({"t": tr("Trên"), "ctr": tr("Giữa"), "b": tr("Dưới")})
        self.anchor.activated.connect(self.user(lambda _i: x.anchor(self.anchor.currentData())))
        self.vert = combo({"horz": tr("Nằm ngang"), "vert": tr("Xoay 90°"), "vert270": tr("Xoay 270°")})
        self.vert.activated.connect(self.user(lambda _i: x.direction(self.vert.currentData())))
        self.fit = combo({"noAutofit": tr("Không tự vừa"), "normAutofit": tr("Thu nhỏ chữ khi tràn"), "spAutoFit": tr("Co giãn hình theo chữ")})
        self.fit.activated.connect(self.user(lambda _i: x.autofit(self.fit.currentData())))
        f.addRow(tr("Căn dọc:"), self.anchor)
        f.addRow(tr("Hướng chữ:"), self.vert)
        f.addRow(tr("Tự vừa:"), self.fit)
        self.v.addWidget(self.button(tr("Thêm tùy chọn đoạn văn..."), x.paragraph_dialog))

    def _size(self, text: str) -> None:
        try:
            self.ctl.txt.size(float(text.replace(",", ".")))
        except ValueError:
            self.tab.format_changed()

    def sync(self) -> None:
        st = self.ctl.txt.state()
        if st is None:
            return
        r, p, x = st
        self.family.setEditText(r.family)
        self.size.setEditText(f"{r.size:g}")
        self.color.show_color(r.color)
        self.mark.show_color(r.highlight)
        self.spacing.setValue(r.spacing)
        if p.line[0] == "pct":
            self.line.setValue(p.line[1] / 100)
        self.before.setValue(p.before * 0.75)
        self.after.setValue(p.after * 0.75)
        for w, v in ((self.anchor, x["anchor"]), (self.vert, x["vert"]), (self.fit, x["fit"])):
            w.setCurrentIndex(max(0, w.findData(v)))


class AnimationPage(_Page):
    title = tr("Hoạt ảnh")

    def build(self) -> None:
        c, t = self.ctl.anim, self.tab
        f = self.section(tr("Trên slide này"))
        self.list = QListWidget()
        self.list.setMinimumHeight(170)
        self.list.setSelectionMode(QListWidget.SelectionMode.ExtendedSelection)
        self.list.itemSelectionChanged.connect(self.user(self._picked))
        f.addRow(self.list)
        f.addRow(self.row("anim.earlier", "anim.later", "anim.remove", "anim.preview"))
        f.addRow(self.pick(tr("Thêm hoạt ảnh"), menus.add_effect(t), "p_addanim"))
        f = self.section(tr("Hiệu ứng đang chọn"))
        self.start = combo(STARTS)
        self.start.activated.connect(self.user(lambda _i: c.start(self.start.currentData())))
        self.duration = self.spin(0, 60, lambda: c.duration(self.duration.value()), " s", 2)
        self.delay = self.spin(0, 60, lambda: c.delay(self.delay.value()), " s", 2)
        for w in (self.duration, self.delay):
            w.setSingleStep(0.25)
        self.option = QComboBox()
        self.option.activated.connect(self.user(lambda _i: c.option(self.option.currentData())))
        f.addRow(tr("Bắt đầu:"), self.start)
        f.addRow(tr("Thời lượng:"), self.duration)
        f.addRow(tr("Trễ:"), self.delay)
        f.addRow(tr("Tùy chọn:"), self.option)
        f.addRow(tr("Kích hoạt:"), self.pick(tr("Chọn..."), menus.triggers(t), "p_trigger"))

    def rows(self) -> list[int]:
        return sorted(self.list.row(i) for i in self.list.selectedItems())

    def _picked(self) -> None:
        """Choosing an effect also selects its object."""
        items = self.ctl.anim.list()
        ids = {items[r].sid for r in self.rows() if r < len(items)}
        if ids:
            self.tab.sel.set([i for i in ids if objects.find(self.tab.current_slide(), i) is not None])
        self.values()

    def sync(self) -> None:
        items, keep = self.ctl.anim.list(), self.rows()
        s = self.tab.current_slide()
        texts = []
        n = 0
        for e in items:
            n += e.start == "click" and not e.trigger
            el = objects.find(s, e.sid) if s is not None else None
            head = tr("Nhấp") if e.trigger else (str(n) if e.start == "click" else "  ·")
            texts.append(f"{head}  {e.label()} - {objects.name_of(el) if el is not None else '?'}" + (tr(" (đoạn {n})", n=e.para + 1) if e.para is not None else ""))
        if texts != [self.list.item(i).text() for i in range(self.list.count())]:
            self.list.clear()
            self.list.addItems(texts)
        chosen = [r for r in keep if r < len(items)]
        if self.tab.sel.ids and not any(items[r].sid in self.tab.sel.ids for r in chosen):
            chosen = [i for i, e in enumerate(items) if e.sid in self.tab.sel.ids][:1]
        for i in range(self.list.count()):
            self.list.item(i).setSelected(i in chosen)
        self.values()

    def values(self) -> None:
        busy, self.busy = self.busy, True
        items, rows = self.ctl.anim.list(), self.rows()
        e = items[rows[0]] if rows and rows[0] < len(items) else None
        for w in (self.start, self.duration, self.delay, self.option):
            w.setEnabled(e is not None and not self.tab.read_only)
        self.option.clear()
        if e is not None:
            self.start.setCurrentIndex(self.start.findData(e.start))
            self.duration.setValue(e.duration)
            self.delay.setValue(e.delay)
            for k, text in (EFFECTS[e.kind][2] if e.kind in EFFECTS else {}).items():
                self.option.addItem(text, k)
            self.option.setCurrentIndex(self.option.findData(e.option))
        self.option.setEnabled(self.option.count() > 0 and not self.tab.read_only)
        self.busy = busy


class TransitionPage(_Page):
    title = tr("Chuyển slide")

    def build(self) -> None:
        c, t = self.ctl.trans, self.tab
        f = self.section(tr("Hiệu ứng"))
        self.kind = combo({k: v[0] for k, v in TRANSITIONS.items()})
        self.kind.activated.connect(self.user(lambda _i: c.apply(self.kind.currentData())))
        self.option = QComboBox()
        self.option.activated.connect(self.user(lambda _i: c.option(self.option.currentData())))
        self.duration = self.spin(0, 20, lambda: c.duration(self.duration.value()), " s", 2)
        self.duration.setSingleStep(0.25)
        f.addRow(tr("Kiểu:"), self.kind)
        f.addRow(tr("Tùy chọn:"), self.option)
        f.addRow(tr("Thời lượng:"), self.duration)
        self.sound = self.pick("", menus.sounds(t), "p_sound")
        f.addRow(tr("Âm thanh:"), self.sound)
        f = self.section(tr("Chuyển sang slide tiếp theo"))
        self.click = self.check(tr("Khi nhấp chuột"), c.on_click)
        self.auto = self.check(tr("Tự động sau:"), lambda on: c.after(self.after.value() if on else None))
        self.after = self.spin(0, 3600, lambda: self.auto.isChecked() and c.after(self.after.value()), " s", 2)
        f.addRow(self.click)
        f.addRow(self.auto, self.after)
        self.v.addWidget(self.button(tr("Áp dụng cho tất cả"), c.to_all))
        self.v.addWidget(self.button(tr("Xem trước"), c.preview))

    def sync(self) -> None:
        cur = self.ctl.trans.current()
        self.kind.setCurrentIndex(self.kind.findData(cur.kind))
        opts = TRANSITIONS[cur.kind][1] if cur.kind in TRANSITIONS else {}
        self.option.clear()
        for k, text in opts.items():
            self.option.addItem(text, k)
        self.option.setCurrentIndex(self.option.findData(cur.option))
        self.option.setEnabled(bool(opts))
        self.duration.setValue(cur.duration)
        self.sound.setText(cur.sound or tr("Không có"))
        self.click.setChecked(cur.on_click)
        self.auto.setChecked(cur.after is not None)
        if cur.after is not None:
            self.after.setValue(cur.after)


class CommentsPage(_Page):
    title = tr("Bình luận")

    def build(self) -> None:
        w = self.row("review.add", "review.previous", "review.next", "review.show", "review.hide")
        self.v.addWidget(w)
        self.box = QVBoxLayout()
        self.box.setSpacing(6)
        self.v.addLayout(self.box)
        self.state: Any = None
        self.cards: list[QFrame] = []

    def sync(self) -> None:
        r = self.ctl.review
        items = [m.comment for m in r.comments()]
        state = (self.tab.current_index(), r.current, self.tab.read_only, [(c.key, c.text, [(x.key, x.text) for x in c.replies]) for c in items])
        if state == self.state:
            return
        self.state = state
        while self.box.count():
            w = self.box.takeAt(0).widget()
            w.hide()
            w.deleteLater()
        self.cards = []
        if not items:
            self.box.addWidget(hint(tr("Slide này chưa có bình luận. Nhấn nút đầu tiên phía trên để thêm.")))
        for c in items:
            self.box.addWidget(self._card(c))

    def _card(self, c: Any) -> QFrame:
        r = self.ctl.review
        f = QFrame()
        f.setObjectName("CommentCard")
        f.setFrameShape(QFrame.Shape.StyledPanel)
        v = QVBoxLayout(f)
        v.setContentsMargins(8, 6, 8, 6)
        v.setSpacing(3)
        for x in [c, *c.replies]:
            head = QLabel(f"<b>{objects.esc(x.author)}</b> <span style='color:gray'>{x.when()}</span>")
            head.setTextFormat(Qt.TextFormat.RichText)
            text = QLabel(x.text)
            text.setTextFormat(Qt.TextFormat.PlainText)
            text.setWordWrap(True)
            text.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            if x is not c:
                head.setIndent(14)
                text.setIndent(14)
            v.addWidget(head)
            v.addWidget(text)
        if c.key == r.current:
            f.setStyleSheet("#CommentCard{border:1px solid palette(highlight);border-radius:4px}")
        h = QHBoxLayout()
        for ic, tip, cid in (("creply", tr("Trả lời"), "review.reply"), ("cedit", tr("Sửa"), "review.edit"), ("cdelete", tr("Xóa"), "review.delete")):
            b = QToolButton()
            b.setAutoRaise(True)
            b.setIcon(icon(ic))
            b.setToolTip(tip)
            b.setEnabled(not self.tab.read_only)
            b.clicked.connect(lambda _c=False, cid=cid: self._do(c, cid))
            h.addWidget(b)
        h.addStretch(1)
        v.addLayout(h)
        self.cards.append(f)
        return f

    def _do(self, c: Any, cid: str) -> None:
        self.ctl.review.current = c.key
        self.tab.commands.action(cid).trigger()


class ObjectsPage(_Page):
    title = tr("Bảng chọn")

    def build(self) -> None:
        self.v.addWidget(self.row("home.front", "home.forward", "home.backward", "home.back", "home.delete"))
        self.list = QListWidget()
        self.list.setMinimumHeight(260)
        self.list.setSelectionMode(QListWidget.SelectionMode.ExtendedSelection)
        self.list.itemSelectionChanged.connect(self.user(self._picked))
        self.list.itemChanged.connect(self.user(self._edited))
        self.v.addWidget(self.list)
        self.v.addWidget(hint(tr("Đối tượng trên cùng đứng đầu danh sách. Bỏ dấu chọn để ẩn; nhấp đúp để đổi tên.")))

    def _picked(self) -> None:
        self.tab.finish_editing()
        self.tab.sel.set([i.data(Qt.ItemDataRole.UserRole) for i in self.list.selectedItems()])

    def _edited(self, it: QListWidgetItem) -> None:
        sid = it.data(Qt.ItemDataRole.UserRole)
        el = objects.find(self.tab.current_slide(), sid)
        if el is None or not self.tab.may_change():
            return
        if (it.checkState() == Qt.CheckState.Checked) == objects.is_hidden(el):
            self.ctl.arrange.set_visible(sid, it.checkState() == Qt.CheckState.Checked)
        elif it.text().strip() and it.text() != objects.name_of(el):
            self.ctl.arrange.rename(sid, it.text().strip())

    def sync(self) -> None:
        s = self.tab.current_slide()
        rows = [] if s is None else [(shape_id(objects.core(e)), objects.name_of(e), objects.is_hidden(e)) for e in reversed(objects.objects(s))]
        now = [(i.data(Qt.ItemDataRole.UserRole), i.text(), i.checkState() != Qt.CheckState.Checked) for i in (self.list.item(k) for k in range(self.list.count()))]
        if rows != now:
            self.list.clear()
            for sid, name, hidden in rows:
                it = QListWidgetItem(name)
                it.setData(Qt.ItemDataRole.UserRole, sid)
                it.setFlags(it.flags() | Qt.ItemFlag.ItemIsEditable | Qt.ItemFlag.ItemIsUserCheckable)
                it.setCheckState(Qt.CheckState.Unchecked if hidden else Qt.CheckState.Checked)
                self.list.addItem(it)
        for i in range(self.list.count()):
            self.list.item(i).setSelected(self.list.item(i).data(Qt.ItemDataRole.UserRole) in self.tab.sel.ids)


PAGES = {"slide": SlidePage, "shape": ShapePage, "picture": PicturePage, "table": TablePage, "chart": ChartPage, "text": TextPage, "animation": AnimationPage, "transition": TransitionPage,
         "comments": CommentsPage, "objects": ObjectsPage}
OBJECT = ("shape", "picture", "table", "chart")


class RightPanel(QWidget):
    """A page and, at the right edge, the buttons to change it. ``current`` is the key of the page shown, None when closed."""

    def __init__(self, tab: "SlidesTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("SheetProperties")
        self.setMinimumWidth(280)
        self.setMaximumWidth(400)
        self.current: str | None = "slide"
        self.wish = "auto"
        self.pages: dict[str, QScrollArea] = {}
        h = QHBoxLayout(self)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(0)
        self.stack = QStackedWidget()
        h.addWidget(self.stack, 1)
        rail = QVBoxLayout()
        rail.setContentsMargins(2, 6, 2, 6)
        rail.setSpacing(2)
        self.group = QButtonGroup(self)
        self.group.setExclusive(False)
        self.tools: dict[str, QToolButton] = {}
        for key, ic, tip in (("slide", "p_v_normal", tr("Thuộc tính slide")), ("object", "shapes", tr("Thuộc tính đối tượng")), ("text", "textbox", tr("Thuộc tính văn bản")),
                             ("transition", "p_t_push", tr("Chuyển slide")), ("animation", "p_animpane", tr("Bảng hoạt ảnh")), ("comments", "comment", tr("Bình luận")), ("objects", "p_selpane", tr("Bảng chọn"))):
            b = QToolButton()
            b.setAutoRaise(True)
            b.setCheckable(True)
            b.setIcon(icon(ic))
            b.setIconSize(QSize(18, 18))
            b.setToolTip(tip)
            b.clicked.connect(lambda _c=False, key=key: self._click(key))
            self.tools[key] = b
            rail.addWidget(b)
        rail.addStretch(1)
        h.addLayout(rail)
        self.page("slide")

    def page(self, key: str) -> Any:
        """The page, built when it is needed for the first time."""
        if key not in self.pages:
            p = PAGES[key](self.tab)
            a = QScrollArea()
            a.setWidgetResizable(True)
            a.setFrameShape(QFrame.Shape.NoFrame)
            a.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
            a.setWidget(p)
            self.pages[key] = a
            self.stack.addWidget(a)
        return self.pages[key].widget()

    def is_open(self) -> bool:
        return self.current is not None

    def _click(self, key: str) -> None:
        self.show_page("auto" if key == "object" and self.tab.selected() else key)

    def show_page(self, key: str | None) -> None:
        """A page key, "object" or "auto" (follows the selection), or None to close the panel."""
        if key is None:
            self.current = None
            self.hide()
            self.tab.sync_actions()
            return
        self.wish = "auto" if key in ("object", "auto", *OBJECT) else key
        self.current = self._key()
        self.show()
        self.sync()
        self.tab.sync_actions()
        self.tab.canvas.viewport().update()

    def toggle_page(self, key: str) -> None:
        self.show_page("auto" if self.current == key else key)

    def _key(self) -> str:
        sel = self.tab.selected()
        if self.wish != "auto":
            return self.wish if self.wish != "text" or sel else "slide"
        if not sel:
            return "slide"
        kinds = {objects.kind_of(e) for e in sel}
        only = next(iter(kinds)) if len(kinds) == 1 else ""
        return {"picture": "picture", "video": "picture", "table": "table", "chart": "chart"}.get(only, "shape") if len(sel) == 1 or only != "chart" else "shape"

    def sync(self) -> None:
        """Show the page that fits and its present values."""
        if self.current is None:
            return
        self.current = self._key()
        p = self.page(self.current)
        self.stack.setCurrentWidget(self.pages[self.current])
        for key, b in self.tools.items():
            b.setChecked(key == self.current or (key == "object" and self.current in OBJECT))
        self.tools["object"].setEnabled(bool(self.tab.selected()))
        self.tools["text"].setEnabled(bool(self.tab.selected()))
        for x in {p, self.page("slide")}:
            x.busy = True
            try:
                x.sync()
            finally:
                x.busy = False
        if self.current not in ("comments", "slide", "animation"):
            p.setEnabled(not self.tab.read_only)

    # --------------------------------------------- the list of effects
    def effect_rows(self) -> list[int]:
        return self.page("animation").rows() if self.current == "animation" else []

    def select_effect(self, i: int) -> None:
        if self.current == "animation":
            p = self.page("animation")
            p.list.clearSelection()
            if i < p.list.count():
                p.list.item(i).setSelected(True)
