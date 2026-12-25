"""Right panel: properties of the document, the page or what is selected. Pages are built when first shown."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any, Callable

from PySide6.QtCore import QSize, Qt
from PySide6.QtWidgets import (QButtonGroup, QCheckBox, QComboBox, QFrame, QHBoxLayout, QLabel, QLineEdit, QPlainTextEdit, QPushButton, QScrollArea, QSlider, QStackedWidget, QToolButton,
                               QVBoxLayout, QWidget)

from minioffice.i18n import tr
from minioffice.modules.pdf import annots, fonts, forms, security, signatures
from minioffice.modules.pdf.pages import MM, PAPERS
from minioffice.modules.pdf.pdf_io import PERMISSIONS
from minioffice.modules.pdf.resources.icons import icon
from minioffice.modules.pdf.textbox import TextStyle
from minioffice.modules.sheet.dialogs.common import combo, hint
from minioffice.modules.sheet.sidebar.properties_panel import ColorTool, _Page as _SheetPage

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.pdf.widget import PdfTab

ALIGN = {"left": tr("Trái"), "center": tr("Giữa"), "right": tr("Phải")}
LINES = {"line", "arrow", "rect", "ellipse", "polygon", "polyline", "ink"}


class _Page(_SheetPage):
    def button(self, text: str, fn: Callable[[], Any], tip: str = "") -> QPushButton:
        b = QPushButton(text)
        b.setToolTip(tip)
        b.clicked.connect(lambda _c=False: fn())
        return b

    def pair(self, *ws: QWidget) -> QWidget:
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(4)
        for x in ws:
            h.addWidget(x)
        return w

    def percent(self, fn: Callable[[float], Any]) -> tuple[QWidget, QSlider]:
        """A slider for 5..100 %; tells *fn* the new value when it is let go."""
        s, lab = QSlider(Qt.Orientation.Horizontal), QLabel("100%")
        lab.setMinimumWidth(38)
        s.setRange(5, 100)
        s.setValue(100)         # before anything listens: building the panel must not change the document
        s.valueChanged.connect(lambda v: lab.setText(f"{v}%"))
        s.valueChanged.connect(self.user(lambda v: None if s.isSliderDown() else fn(v / 100)))
        s.sliderReleased.connect(self.user(lambda: fn(s.value() / 100)))
        return self.pair(s, lab), s

    def line(self, fn: Callable[[str], Any]) -> QLineEdit:
        e = QLineEdit()
        e.setProperty("old", "")

        def done() -> None:
            if e.text() != e.property("old"):
                e.setProperty("old", e.text())
                fn(e.text())
        e.editingFinished.connect(self.user(done))
        return e

    @staticmethod
    def show_text(e: QLineEdit, text: str) -> None:
        e.setText(text)
        e.setProperty("old", text)

    def label(self) -> QLabel:
        lab = QLabel()
        lab.setWordWrap(True)
        lab.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        return lab


class DocPage(_Page):
    title = tr("Tài liệu")

    def build(self) -> None:
        f = self.section(tr("Thông tin"))
        self.edits = {}
        for k, t in (("title", tr("Tiêu đề:")), ("author", tr("Tác giả:")), ("subject", tr("Chủ đề:")), ("keywords", tr("Từ khóa:"))):
            self.edits[k] = self.line(lambda v, k=k: self.ctl.file.set_metadata({k: v}))
            f.addRow(t, self.edits[k])
        self.stats = self.section(tr("Thống kê"))
        self.labels: dict[str, QLabel] = {}

    def sync(self) -> None:
        m = self.tab.pdf.doc.metadata or {}
        for k, e in self.edits.items():
            self.show_text(e, m.get(k) or "")
            e.setReadOnly(self.tab.read_only)
        for k, v in self.ctl.file.statistics():
            if k not in self.labels:
                self.labels[k] = self.label()
                self.stats.addRow(k + ":", self.labels[k])
            self.labels[k].setText(v)


class PagePage(_Page):
    title = tr("Trang##pages")

    def build(self) -> None:
        f = self.section(tr("Trang đang chọn"))
        self.info = self.label()
        f.addRow(self.info)
        f.addRow(self.row("pages.rotate_left", "pages.rotate_right", "pages.up", "pages.down", "pages.duplicate", "pages.delete"))
        f = self.section(tr("Công cụ##tools"))
        for cid in ("pages.resize", "pages.crop", "pages.numbers", "pages.header", "pages.watermark", "pages.background", "pages.remove_layers", "pages.extract"):
            b = QToolButton()
            b.setDefaultAction(self.tab.commands.action(cid))
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
            b.setIconSize(QSize(16, 16))
            b.setAutoRaise(True)
            f.addRow(b)

    def sync(self) -> None:
        got = self.tab.chosen_pages()
        i = got[0]
        p = self.tab.pdf.doc[i]
        w, h = p.rect.width, p.rect.height
        name = next((k for k, (a, b) in PAPERS.items() if abs(min(w, h) - a) < 3 and abs(max(w, h) - b) < 3), tr("khổ riêng"))
        text = tr("{n} trang được chọn", n=len(got)) if len(got) > 1 else tr("Trang {n}", n=i + 1)
        self.info.setText(f"{text}\n{name}: {w / MM:.1f} × {h / MM:.1f} mm\n" + tr("Góc xoay: {n}°", n=p.rotation) + "\n" + tr("{a} hình ảnh, {b} chú thích, {c} trường", a=len(p.get_images()), b=len(self.tab.view.tools.annots(i)),
                                                                                                                                 c=len(self.tab.view.tools.fields(i))))


class _TextLook(_Page):
    """Font, size, style, colour: shared by page text, text boxes and text comments."""

    def font_rows(self, f: Any, change: Callable[..., Any]) -> None:
        self.family = QComboBox()
        self.family.addItems(fonts.families())
        self.family.setMinimumWidth(60)
        self.family.textActivated.connect(self.user(lambda t: change(family=t)))
        self.size = self.spin(1, 400, lambda: change(size=self.size.value()), " pt", 1)
        self.bold, self.italic = self.check(tr("Đậm"), lambda on: change(bold=on)), self.check(tr("Nghiêng"), lambda on: change(italic=on))
        self.under, self.strike = self.check(tr("Gạch chân"), lambda on: change(underline=on)), self.check(tr("Gạch ngang"), lambda on: change(strike=on))
        self.color = ColorTool(lambda c: change(color=c or "000000"), tr("Đen"))
        f.addRow(self.family)
        f.addRow(tr("Cỡ chữ:"), self.size)
        f.addRow(self.pair(self.bold, self.italic))
        f.addRow(self.pair(self.under, self.strike))
        f.addRow(tr("Màu chữ:"), self.color)

    def box_rows(self, f: Any, change: Callable[..., Any]) -> list[QWidget]:
        self.align = combo(ALIGN)
        self.align.activated.connect(self.user(lambda _i: change(align=self.align.currentData())))
        self.fill = ColorTool(lambda c: change(fill=c or ""), tr("Không tô"))
        self.border = ColorTool(lambda c: change(border=c or ""), tr("Không viền"))
        f.addRow(tr("Căn lề:"), self.align)
        f.addRow(tr("Màu nền:"), self.fill)
        f.addRow(tr("Màu viền:"), self.border)
        return [self.align, self.fill, self.border]

    def show_style(self, st: TextStyle) -> None:
        name = st.family or fonts.default_family()
        if self.family.findText(name) < 0:
            self.family.addItem(name)
        self.family.setCurrentText(name)
        self.size.setValue(st.size)
        for b, on in ((self.bold, st.bold), (self.italic, st.italic), (self.under, st.underline), (self.strike, st.strike)):
            b.setChecked(on)
        self.color.show_color(st.color)
        if hasattr(self, "align"):
            self.align.setCurrentIndex(max(0, self.align.findData(st.align)))
            self.fill.show_color(st.fill or None)
            self.border.show_color(st.border or None)


class TextPage(_TextLook):
    title = tr("Văn bản##text")

    def build(self) -> None:
        self.what = hint("")
        self.v.addWidget(self.what)
        self.font_rows(self.section(tr("Phông chữ")), self._change)
        self.box = QWidget()
        from PySide6.QtWidgets import QFormLayout

        f = QFormLayout(self.box)
        f.setContentsMargins(0, 0, 0, 0)
        self.box_rows(f, self._change)
        self.v.addWidget(self.box)
        self.whole = self.check(tr("Sửa cả đoạn thay vì từng dòng"), lambda on: setattr(self.ctl.edit, "whole", on))
        self.v.addWidget(self.whole)

    def _on_page(self) -> bool:
        """The text of the page itself is meant, not a box added later."""
        return self.tab.view.tools.name == "edit_text" and self.ctl.edit.own_text() is None

    def _change(self, **kw: Any) -> None:
        if self._on_page():
            if self.tab.last_line is None:
                self.ctl.edit.say(tr("Hãy nhấn vào dòng chữ cần sửa trước"))
            else:
                self.tab.view.tools.finish_editor()
                self.ctl.edit.restyle_line(**kw)
        else:
            self.ctl.edit.restyle_own(**kw)

    def sync(self) -> None:
        page_text = self._on_page()
        own = self.ctl.edit.own_text()
        line = self.tab.last_line if page_text else None
        self.what.setText(tr("Chữ gốc của trang, phông \"{name}\"", name=line.font.split("+")[-1]) if line is not None else tr("Nhấn vào dòng chữ cần sửa") if page_text
                          else tr("Hộp chữ đang chọn") if own else tr("Kiểu của hộp chữ sẽ thêm"))
        self.show_style(line.style if line is not None else own[2] if own else self.ctl.edit.style)
        self.box.setVisible(not page_text)
        self.whole.setVisible(page_text)
        self.whole.setChecked(self.ctl.edit.whole)


class ObjectPage(_Page):
    title = tr("Hình ảnh và đối tượng")

    def build(self) -> None:
        f = self.section(tr("Đang chọn"))
        self.info = self.label()
        f.addRow(self.info)
        f = self.section(tr("Vị trí và cỡ"))
        self.box = {k: self.spin(-2000, 5000, self._place, " mm", 1) for k in "xywh"}
        self.ratio = QCheckBox(tr("Giữ tỉ lệ"))
        self.ratio.setChecked(True)
        for k, t in (("x", tr("Từ trái:")), ("y", tr("Từ trên:")), ("w", tr("Rộng:")), ("h", tr("Cao:"))):
            f.addRow(t, self.box[k])
        f.addRow(self.ratio)
        f = self.section(tr("Chỉnh"))
        f.addRow(self.row("edit.rotate_left", "edit.rotate_right", "edit.flip_h", "edit.flip_v", "edit.front", "edit.back", "edit.delete"))
        f.addRow(self.row("edit.replace_image", "edit.save_image", "home.copy"))

    def _shown(self) -> Any:
        """The selected thing as the reader sees it."""
        t = self.tab.view.tools
        x = t.items()
        if len(x) != 1:
            return None
        return (t.rect_of(x[0]) * self.tab.pdf.doc[t.sel.page].rotation_matrix).normalize()

    def _place(self) -> None:
        import pymupdf

        r = self._shown()
        if r is None:
            return
        x, y, w, h = (self.box[k].value() * MM for k in "xywh")
        if self.ratio.isChecked() and r.width and r.height:
            if abs(w - r.width) > 0.2:
                h = w * r.height / r.width
            elif abs(h - r.height) > 0.2:
                w = h * r.width / r.height
        if w > 1 and h > 1:
            page = self.tab.pdf.doc[self.tab.view.tools.sel.page]
            self.ctl.edit.set_rect((pymupdf.Rect(x, y, x + w, y + h) * page.derotation_matrix).normalize())

    def sync(self) -> None:
        x = self.tab.view.tools.items() if self.tab.view.tools.sel.kind == "object" else []
        if not x:
            self.info.setText(tr("Nhấn vào một hình ảnh trên trang để chọn."))
        elif len(x) > 1:
            self.info.setText(tr("{n} đối tượng", n=len(x)))
        else:
            o = x[0]
            names = {"text": tr("Hộp chữ"), "image": tr("Hình ảnh đã thêm"), "watermark": tr("Hình mờ"), "header": tr("Đầu và chân trang"), "number": tr("Số trang"), "background": tr("Nền trang")}
            text = names.get(o.tag) or (tr("Hình ảnh của tài liệu gốc") if o.kind == "image" else tr("Khối nội dung của tài liệu gốc"))
            if o.size[0]:
                dpi = o.size[0] / max(0.1, abs(o.rect.width) / 72)
                text += f"\n{o.size[0]} × {o.size[1]} px" + (f", {dpi:.0f} dpi" if o.kind == "image" else "")
            self.info.setText(text)
        r = self._shown() if len(x) == 1 else None
        for k, v in zip("xywh", (r.x0, r.y0, r.width, r.height) if r is not None else (0, 0, 0, 0)):
            self.box[k].setValue(v / MM)
            self.box[k].setEnabled(r is not None and not self.tab.read_only)


class AnnotPage(_TextLook):
    title = tr("Chú thích##annotation")

    def build(self) -> None:
        a = self.ctl.annot
        self.what = self.label()
        self.v.addWidget(self.what)
        f = self.section(tr("Kiểu##look"))
        self.line_color = ColorTool(lambda c: a.set_props(color=c or "000000"), tr("Đen"))
        self.inside = ColorTool(lambda c: a.set_props(fill=c or ""), tr("Không tô"))
        self.thick = self.spin(0.2, 40, lambda: a.set_props(width=self.thick.value()), " pt", 1)
        box, self.opacity = self.percent(lambda v: a.set_props(opacity=v))
        f.addRow(tr("Màu:"), self.line_color)
        f.addRow(tr("Màu trong:"), self.inside)
        f.addRow(tr("Độ dày nét:"), self.thick)
        f.addRow(tr("Độ đậm:"), box)
        self.look_form, self.opacity_box = f, box
        self.text_box = QWidget()
        from PySide6.QtWidgets import QFormLayout

        g = QFormLayout(self.text_box)
        g.setContentsMargins(0, 0, 0, 0)
        self.font_rows(g, a.set_style)
        self.box_rows(g, a.set_style)
        self.v.addWidget(self.text_box)
        f = self.section(tr("Nội dung##content"))
        self.author = self.line(lambda t: a.set_props(author=t))
        f.addRow(tr("Người viết:"), self.author)
        self.text = QPlainTextEdit()
        self.text.setFixedHeight(90)
        f.addRow(self.text)
        self.apply = self.button(tr("Lưu nội dung"), self._save)
        f.addRow(self.pair(self.apply, self.button(tr("Trả lời"), a.reply), self.button(tr("Xóa"), a.delete)))

    def _save(self) -> None:
        x = self.ctl.annot.chosen()
        if x and self.text.toPlainText() != x[0].text:
            self.ctl.annot.set_text(x[0].page, x[0].xref, self.text.toPlainText())

    def sync(self) -> None:
        import pymupdf

        t, a = self.tab.view.tools, self.ctl.annot
        x = a.chosen(False)
        one = x[0] if x else None
        k = a.look
        if one is not None:
            self.what.setText((one.name if len(x) == 1 else tr("{n} chú thích", n=len(x))) + (f"\n{one.author} · {one.when}" if one.author else ""))
            color, fill, width, opacity = one.color, one.fill, one.width, one.opacity
        else:
            self.what.setText(tr("Chưa chọn chú thích nào. Các lựa chọn dưới đây dùng cho hình vẽ sẽ thêm."))
            color = k.get(t.name, k["ink_color"] if t.name == "ink" else k["color"])
            fill, width, opacity = k["fill"], k["ink_width"] if t.name == "ink" else k["width"], k["opacity"]
        free = one is not None and one.type == pymupdf.PDF_ANNOT_FREE_TEXT or one is None and t.name == "textnote"
        shape = one is None and not free or one is not None and one.type in (pymupdf.PDF_ANNOT_SQUARE, pymupdf.PDF_ANNOT_CIRCLE, pymupdf.PDF_ANNOT_LINE, pymupdf.PDF_ANNOT_INK, pymupdf.PDF_ANNOT_POLYGON,
                                                                          pymupdf.PDF_ANNOT_POLY_LINE)
        closed = one is None and shape or one is not None and one.type in (pymupdf.PDF_ANNOT_SQUARE, pymupdf.PDF_ANNOT_CIRCLE, pymupdf.PDF_ANNOT_POLYGON)
        stamp = one is not None and one.type == pymupdf.PDF_ANNOT_STAMP
        for w, on in ((self.line_color, not free and not stamp), (self.inside, closed), (self.thick, shape), (self.opacity_box, not free)):
            self.look_form.setRowVisible(w, on)
        self.text_box.setVisible(free)
        self.line_color.show_color(color or None)
        self.inside.show_color(fill or None)
        self.thick.setValue(width or 1)
        self.opacity.setValue(round((opacity if opacity >= 0 else 1) * 100))
        if free:
            self.show_style(annots.style_of(one) if one is not None else a.text_style)
        self.show_text(self.author, one.author if one is not None else a.author())
        self.author.setEnabled(one is not None)
        self.text.setPlainText(one.text if one is not None else "")
        for w in (self.text, self.apply):
            w.setEnabled(one is not None and len(x) == 1)


class FieldPage(_Page):
    title = tr("Trường biểu mẫu")

    def build(self) -> None:
        c = self.ctl.form
        self.what = self.label()
        self.v.addWidget(self.what)
        f = self.form = self.section(tr("Thuộc tính"))
        self.name = self.line(lambda t: t.strip() and c.change(name=t.strip()))
        self.tip = self.line(lambda t: c.change(label=t))
        self.option = self.line(lambda t: t.strip() and c.change(option=t.strip()))
        self.caption = self.line(lambda t: c.change(caption=t))
        self.action = self.line(self._url)
        self.choices = QPlainTextEdit()
        self.choices.setFixedHeight(80)
        self.use = self.button(tr("Áp dụng danh sách"), lambda: c.change(choices=[x.strip() for x in self.choices.toPlainText().splitlines() if x.strip()]))
        self.size = self.spin(0, 72, lambda: c.change(size=self.size.value()), " pt", 1)
        self.size.setSpecialValueText(tr("Tự động"))
        self.color = ColorTool(lambda v: c.change(color=v or "000000"), tr("Đen"))
        self.fill = ColorTool(lambda v: c.change(fill=v or ""), tr("Không tô"))
        self.border = ColorTool(lambda v: c.change(border=v or ""), tr("Không viền"))
        self.maxlen = self.spin(0, 10000, lambda: c.change(maxlen=int(self.maxlen.value())))
        self.maxlen.setSpecialValueText(tr("Không giới hạn"))
        for t, w in ((tr("Tên trường:"), self.name), (tr("Gợi ý:"), self.tip), (tr("Giá trị khi chọn:"), self.option), (tr("Chữ trên nút:"), self.caption), (tr("Mở địa chỉ web:"), self.action),
                     (tr("Lựa chọn:"), self.choices), ("", self.use), (tr("Cỡ chữ:"), self.size), (tr("Màu chữ:"), self.color), (tr("Màu nền:"), self.fill), (tr("Màu viền:"), self.border),
                     (tr("Số ký tự tối đa:"), self.maxlen)):
            f.addRow(t, w)
        self.flags = {}
        for bit, t in ((forms.READ_ONLY, tr("Chỉ đọc")), (forms.REQUIRED, tr("Bắt buộc")), (forms.MULTILINE, tr("Nhiều dòng")), (forms.PASSWORD, tr("Che ký tự"))):
            self.flags[bit] = self.check(t, lambda on, bit=bit: self._flag(bit, on))
            f.addRow(self.flags[bit])
        self.v.addWidget(self.button(tr("Xóa trường"), c.delete))

    def _url(self, t: str) -> None:
        from minioffice.modules.pdf import outline

        if t.strip() and not outline.clean_url(t):
            self.ctl.form.say(tr("Địa chỉ liên kết không hợp lệ"))
            return
        self.ctl.form.change(action=outline.clean_url(t) if t.strip() else "")

    def _flag(self, bit: int, on: bool) -> None:
        x = self.ctl.form.chosen()
        if len(x) == 1:
            self.ctl.form.change(flags=x[0].flags | bit if on else x[0].flags & ~bit)

    def sync(self) -> None:
        x = self.ctl.form.chosen()
        one = x[0] if len(x) == 1 else None
        self.what.setText(forms.NAMES[one.kind] + (tr(" (đã ký)") if one.signed else "") if one else tr("{n} trường", n=len(x)) if x else tr("Chọn một trường bằng công cụ Chọn trường ở thẻ Biểu mẫu."))
        for i in range(self.v.count()):
            w = self.v.itemAt(i).widget()
            if w is not None and i > 1:
                w.setVisible(one is not None)
        if one is None:
            for r in range(self.form.rowCount()):
                self.form.setRowVisible(r, False)
            return
        k = one.kind
        for w, on in ((self.name, True), (self.tip, True), (self.option, k in ("radio", "check")), (self.caption, k == "button"), (self.action, k == "button"), (self.choices, k in ("combo", "list")),
                      (self.use, k in ("combo", "list")), (self.size, k in ("text", "combo", "list", "button")), (self.color, k != "signature"), (self.fill, True), (self.border, True), (self.maxlen, k == "text"),
                      (self.flags[forms.READ_ONLY], k != "button"), (self.flags[forms.REQUIRED], k not in ("button", "signature")), (self.flags[forms.MULTILINE], k == "text"),
                      (self.flags[forms.PASSWORD], k == "text")):
            self.form.setRowVisible(w, on)
        for e, t in ((self.name, one.name), (self.tip, one.label), (self.option, one.option), (self.caption, one.caption), (self.action, one.action)):
            self.show_text(e, t)
        self.choices.setPlainText("\n".join(one.choices))
        self.size.setValue(one.size)
        self.maxlen.setValue(one.maxlen)
        self.color.show_color(one.color)
        self.fill.show_color(one.fill or None)
        self.border.show_color(one.border or None)
        for bit, b in self.flags.items():
            b.setChecked(bool(one.flags & bit))


class SecurityPage(_Page):
    title = tr("Bảo mật")

    def build(self) -> None:
        from minioffice.modules.pdf.dialogs.protect_dialogs import ALLOWED

        self.names = ALLOWED
        f = self.section(tr("Mật khẩu và quyền"))
        self.state = self.label()
        f.addRow(self.state)
        f.addRow(self.row("protect.encrypt", "protect.password", "protect.remove"))
        f = self.section(tr("Chữ ký số"))
        self.signed = self.label()
        f.addRow(self.signed)
        f.addRow(self.row("protect.sign", "protect.verify", "protect.make_cert"))
        f = self.section(tr("Xóa nội dung nhạy cảm"))
        self.marks = self.label()
        f.addRow(self.marks)
        f.addRow(self.row("protect.mark", "protect.mark_find", "protect.redact", "protect.clean"))

    def sync(self) -> None:
        s = self.tab.pdf.security
        if not s.encrypted:
            text = tr("Tài liệu không có mật khẩu.")
        else:
            no = [t for k, t in self.names.items() if not s.permissions & PERMISSIONS[k]]
            text = tr("Mã hóa: {x}", x=s.method) + "\n" + (tr("Cần mật khẩu để mở.") if s.user_pw else tr("Mở được không cần mật khẩu.")) + "\n" + \
                (tr("Không cho phép: {x}", x=", ".join(no)) if no else tr("Không giới hạn quyền.")) + ("" if s.owner else "\n" + tr("Bạn đang mở với quyền giới hạn."))
        self.state.setText(text)
        self.signed.setText(tr("Tài liệu có chữ ký số. Nhấn Kiểm tra chữ ký để xem.") if signatures.has_signatures(self.tab.pdf.doc) else tr("Tài liệu chưa được ký."))
        n = sum(len(r) for r in security.marks(self.tab.pdf.doc).values())
        self.marks.setText(tr("{n} vùng đang chờ xóa. Nội dung vẫn còn trong tệp cho đến khi chọn Áp dụng xóa.", n=n) if n else tr("Chưa đánh dấu vùng nào."))


PAGES = {"doc": (DocPage, "props", tr("Thuộc tính tài liệu")), "page": (PagePage, "v_single", tr("Thuộc tính trang")), "text": (TextPage, "textbox", tr("Thuộc tính văn bản")),
         "object": (ObjectPage, "image", tr("Thuộc tính hình ảnh và đối tượng")), "annot": (AnnotPage, "comment", tr("Thuộc tính chú thích")), "field": (FieldPage, "v_f_text", tr("Thuộc tính trường")),
         "security": (SecurityPage, "lock", tr("Bảo mật"))}


class RightPanel(QWidget):
    """A page and, at the right edge, the buttons to change it. ``current`` is the key shown, None when closed."""

    def __init__(self, tab: "PdfTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("SheetProperties")
        self.setMinimumWidth(270)
        self.setMaximumWidth(400)
        self.current: str | None = "doc"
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
        self.buttons: dict[str, QToolButton] = {}
        for key, (_cls, ic, tip) in PAGES.items():
            b = QToolButton()
            b.setAutoRaise(True)
            b.setCheckable(True)
            b.setIcon(icon(ic))
            b.setIconSize(QSize(18, 18))
            b.setToolTip(tip)
            b.clicked.connect(lambda _c=False, key=key: self.show_page(key))
            self.group.addButton(b)
            self.buttons[key] = b
            rail.addWidget(b)
        rail.addStretch(1)
        h.addLayout(rail)

    def page(self, key: str) -> Any:
        if key not in self.pages:
            a = QScrollArea()
            a.setWidgetResizable(True)
            a.setFrameShape(QFrame.Shape.NoFrame)
            a.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
            a.setWidget(PAGES[key][0](self.tab))
            self.pages[key] = a
            self.stack.addWidget(a)
        return self.pages[key].widget()

    def is_open(self) -> bool:
        return self.current is not None

    def show_page(self, key: str | None) -> None:
        """A page, "auto" (follows the selection and the tool), or None to close the panel."""
        if key is None:
            self.current = None
            self.hide()
            self.tab.sync_actions()
            return
        self.wish = key
        self.current = self._key()
        self.show()
        self.sync()
        self.tab.sync_actions()

    def _key(self) -> str:
        t = self.tab.view.tools
        s = t.sel.kind
        fits = "text" if s == "object" and self.tab.ctl.edit.own_text() else {"object": "object", "annot": "annot", "field": "field"}.get(s, "")
        if not fits:
            fits = "text" if t.name in ("edit_text", "text") else "annot" if t.name in LINES or t.name in annots.MARKUP or t.name == "textnote" else "object" if t.name == "object" else \
                "field" if t.name in ("field", "new_field") else "security" if t.name == "redact" else ""
        if self.wish == "auto":
            return fits or "doc"
        return self.wish

    def follow(self) -> None:
        """Something was selected or another tool chosen: back to the page that fits."""
        if self.current is None:
            return
        if self.tab.view.tools.sel.kind or self.tab.view.tools.name not in ("select", "hand"):
            self.wish = "auto"
        self.sync()

    def sync(self) -> None:
        if self.current is None:
            return
        self.current = self._key()
        p = self.page(self.current)
        self.stack.setCurrentWidget(self.pages[self.current])
        self.buttons[self.current].setChecked(True)
        p.busy = True
        try:
            p.sync()
        finally:
            p.busy = False
        if self.current in ("text", "annot", "field"):
            p.setEnabled(not self.tab.read_only)
