"""MiniWriter window furniture: rulers, styles gallery, side rails and settings panels."""
from __future__ import annotations

from typing import TYPE_CHECKING

from PySide6.QtCore import QEvent, QPoint, QPointF, QRectF, QSize, Qt
from PySide6.QtGui import QBrush, QColor, QFont, QPainter, QPen, QPolygonF, QTextBlockFormat, QTextCursor
from PySide6.QtWidgets import (
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDoubleSpinBox,
    QFormLayout,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSpinBox,
    QStackedWidget,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from minioffice.i18n import tr
from minioffice.modules.writer.columns import user_table
from minioffice.modules.writer import text_tools
from minioffice.modules.writer.docx_session import PAPER_SIZES_MM, mm_to_px
from minioffice.ui.icons import line_icon
from minioffice.ui.theme import current_theme

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.writer.widget import WriterTab

PX_PER_CM = 96 / 2.54
RULER = 18  # ruler thickness in pixels


def _colors() -> dict[str, QColor]:
    dark = current_theme() == "dark"
    return {
        "bg": QColor("#252933" if dark else "#F4F5F7"),
        "page": QColor("#2E3340" if dark else "#FFFFFF"),
        "margin": QColor("#3A4050" if dark else "#D9DDE3"),
        "tick": QColor("#9CA3AF" if dark else "#7A818C"),
        "text": QColor("#C9D2E3" if dark else "#4B5563"),
        "marker": QColor("#4C8DFF" if dark else "#2F6FED"),
    }


# ======================================================================= rulers
class HRuler(QWidget):
    """Horizontal ruler over the page: drag the margin edges or the paragraph indent markers."""

    def __init__(self, tab: "WriterTab") -> None:
        super().__init__()
        self.tab = tab
        self.setFixedHeight(RULER + 4)
        self.setMouseTracking(True)
        self._drag: str | None = None
        self._drag_x = 0.0
        self.setToolTip(tr("Kéo mép vùng trắng để đổi lề trang; kéo tam giác để đổi thụt lề đoạn; trong bảng, kéo mốc cột để đổi độ rộng cột"))

    # geometry in this widget's coordinates
    def geometry_info(self) -> dict[str, float] | None:
        tab = self.tab
        if tab.web_layout:
            return None
        ed = tab.editor
        page = tab.data.session.page
        z = tab.zoom
        origin = ed.mapTo(self.parentWidget(), ed.rect().topLeft()).x() - self.x() + ed.frameWidth()
        unit = mm_to_px(1) * z
        left = origin + page.left_mm * unit
        right = origin + (page.width_mm - page.right_mm) * unit
        bf = ed.textCursor().blockFormat()
        indent = left + bf.leftMargin() * z
        first = indent + bf.textIndent() * z
        right_indent = right - bf.rightMargin() * z
        return {"origin": origin, "end": origin + page.width_mm * unit, "left": left, "right": right,
                "indent": indent, "first": first, "right_indent": right_indent, "unit": unit}

    def paintEvent(self, _e) -> None:
        c = _colors()
        p = QPainter(self)
        p.fillRect(self.rect(), c["bg"])
        g = self.geometry_info()
        if g is None:
            p.end()
            return
        top, h = 2.0, float(RULER)
        p.fillRect(QRectF(g["origin"], top, g["end"] - g["origin"], h), c["margin"])
        p.fillRect(QRectF(g["left"], top, g["right"] - g["left"], h), c["page"])
        f = QFont(self.font())
        f.setPixelSize(9)
        p.setFont(f)
        cm = g["unit"] * 10
        # ticks: 0 at the left margin, every 0.25 cm, numbers every cm
        step = cm / 4
        start = g["left"] - int((g["left"] - g["origin"]) / step) * step
        i = round((start - g["left"]) / step)
        x = start
        while x <= g["end"] + 0.5:
            if i % 4 == 0:
                n = abs(i // 4)
                if n:
                    p.setPen(c["text"])
                    p.drawText(QRectF(x - 10, top, 20, h), Qt.AlignmentFlag.AlignCenter, str(n))
            else:
                p.setPen(c["tick"])
                length = 5 if i % 2 == 0 else 3
                p.drawLine(QPointF(x, top + h / 2 - length / 2), QPointF(x, top + h / 2 + length / 2))
            x += step
            i += 1
        # indent markers (first line on top, left indent below, right indent)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setPen(QPen(c["marker"], 1))
        p.setBrush(QBrush(c["page"]))
        fx, ix, rx = g["first"], g["indent"], g["right_indent"]
        p.drawPolygon(QPolygonF([QPointF(fx - 4, top), QPointF(fx + 4, top), QPointF(fx, top + 6)]))
        p.drawPolygon(QPolygonF([QPointF(ix - 4, top + h), QPointF(ix + 4, top + h), QPointF(ix, top + h - 6)]))
        p.drawPolygon(QPolygonF([QPointF(rx - 4, top + h), QPointF(rx + 4, top + h), QPointF(rx, top + h - 6)]))
        # table column markers (caret in a table): drag to make columns wider / narrower
        p.setRenderHint(QPainter.RenderHint.Antialiasing, False)
        for i, x in enumerate(self.table_marks()):
            box = QRectF(x - 3.5, top + 2, 7, h - 4)
            p.setPen(QPen(c["marker"], 1))
            p.setBrush(QBrush(c["margin"] if i == 0 else c["page"]))
            p.drawRect(box)
            p.drawLine(QPointF(x - 1, top + 5), QPointF(x - 1, top + h - 5))
            p.drawLine(QPointF(x + 1, top + 5), QPointF(x + 1, top + h - 5))
        if self._drag:
            p.setPen(QPen(c["marker"], 1, Qt.PenStyle.DashLine))
            p.drawLine(QPointF(self._drag_x, 0), QPointF(self._drag_x, self.height()))
        p.end()

    def _to_ruler(self, vx: float) -> float:
        vp = self.tab.editor.viewport()
        return self.mapFromGlobal(vp.mapToGlobal(QPoint(0, 0))).x() + vx

    def _to_viewport(self, rx: float) -> float:
        vp = self.tab.editor.viewport()
        return rx - self.mapFromGlobal(vp.mapToGlobal(QPoint(0, 0))).x()

    def table_marks(self) -> list[float]:
        """Ruler x of the column edges of the table at the caret (left edge, inner edges, right edge)."""
        layer = getattr(self.tab, "layer", None)
        if layer is None or self.tab.web_layout:
            return []
        table = layer.tables.table()
        if table is None:
            return []
        return [self._to_ruler(x) for x in layer.tables.boundaries(table)]

    def _hit(self, pos: QPointF) -> str | None:
        g = self.geometry_info()
        if g is None:
            return None
        x, y = pos.x(), pos.y()
        marks = self.table_marks()
        for i, mx in enumerate(marks):
            if i and abs(x - mx) <= 4:
                return f"col:{i}"
        if y <= 9 and abs(x - g["first"]) <= 5:
            return "first"
        if y >= 11 and abs(x - g["indent"]) <= 5:
            return "indent"
        if y >= 11 and abs(x - g["right_indent"]) <= 5:
            return "right_indent"
        if abs(x - g["left"]) <= 4:
            return "left"
        if abs(x - g["right"]) <= 4:
            return "right"
        return None

    def mouseMoveEvent(self, e) -> None:
        if self._drag:
            self._drag_x = e.position().x()
            self.update()
            return
        hit = self._hit(e.position())
        self.setCursor(Qt.CursorShape.SizeHorCursor if hit else Qt.CursorShape.ArrowCursor)

    def mousePressEvent(self, e) -> None:
        if e.button() != Qt.MouseButton.LeftButton or self.tab.editor.isReadOnly():
            return
        self._drag = self._hit(e.position())
        self._drag_x = e.position().x()
        self.update()

    def mouseReleaseEvent(self, e) -> None:
        if not self._drag:
            return
        kind, self._drag = self._drag, None
        self.apply_drag(kind, e.position().x())
        self.update()

    def apply_drag(self, kind: str, x: float) -> None:
        """Apply a drag of marker *kind* that ended at widget x coordinate *x*."""
        g = self.geometry_info()
        if g is None:
            return
        tab = self.tab
        page = tab.data.session.page
        unit = g["unit"]
        if kind.startswith("col:"):
            if tab.layer.tables.move_boundary(int(kind[4:]), self._to_viewport(x)):
                tab.statusMessage.emit(tr("Đã đổi độ rộng cột"))
            return
        if kind in ("left", "right"):
            mm = (x - g["origin"]) / unit
            if kind == "left":
                left = min(max(0.0, mm), page.width_mm - page.right_mm - 20)
                tab.set_margins(page.top_mm, page.bottom_mm, round(left, 1), page.right_mm)
            else:
                right = min(max(0.0, page.width_mm - mm), page.width_mm - page.left_mm - 20)
                tab.set_margins(page.top_mm, page.bottom_mm, page.left_mm, round(right, 1))
            return
        z = tab.zoom
        cur = tab.editor.textCursor()
        cur.beginEditBlock()
        for b in text_tools.selected_blocks(cur):
            bf = b.blockFormat()
            if kind == "indent":
                old_first = bf.leftMargin() + bf.textIndent()
                left = max(0.0, (x - g["left"]) / z)
                bf.setLeftMargin(left)
                bf.setTextIndent(old_first - left)  # the first line stays where it was
            elif kind == "first":
                bf.setTextIndent((x - g["left"]) / z - bf.leftMargin())
            else:
                bf.setRightMargin(max(0.0, (g["right"] - x) / z))
            QTextCursor(b).setBlockFormat(bf)
        cur.endEditBlock()


class VRuler(QWidget):
    """Vertical ruler beside the page; follows scrolling (0 = top of the text area)."""

    def __init__(self, tab: "WriterTab") -> None:
        super().__init__()
        self.tab = tab
        self.setFixedWidth(RULER + 4)

    def paintEvent(self, _e) -> None:
        c = _colors()
        p = QPainter(self)
        p.fillRect(self.rect(), c["bg"])
        tab = self.tab
        if tab.web_layout:
            p.end()
            return
        ed = tab.editor
        z = tab.zoom
        vp = ed.viewport()
        vp_top = vp.mapTo(self.parentWidget(), vp.rect().topLeft()).y() - self.y()
        vp_bottom = vp_top + vp.height()
        page_top = vp_top - ed.verticalScrollBar().value()
        text_top = page_top + mm_to_px(tab.data.session.page.top_mm) * z
        left, w = 2.0, float(RULER)
        p.fillRect(QRectF(left, max(0.0, vp_top), w, vp_bottom - max(0.0, vp_top)), c["page"])
        if text_top > vp_top:
            p.fillRect(QRectF(left, max(page_top, vp_top), w, text_top - max(page_top, vp_top)), c["margin"])
        cm = PX_PER_CM * z
        step = cm / 4
        f = QFont(self.font())
        f.setPixelSize(9)
        p.setFont(f)
        i = max(0, int((vp_top - text_top) / step))
        y = text_top + i * step
        while y <= vp_bottom:
            if y >= vp_top:
                if i % 4 == 0 and i:
                    p.setPen(c["text"])
                    p.drawText(QRectF(left, y - 8, w, 16), Qt.AlignmentFlag.AlignCenter, str(i // 4))
                elif i % 4:
                    p.setPen(c["tick"])
                    length = 5 if i % 2 == 0 else 3
                    p.drawLine(QPointF(left + w / 2 - length / 2, y), QPointF(left + w / 2 + length / 2, y))
            y += step
            i += 1
        p.end()


# ================================================================ styles gallery
GALLERY_STYLES = (  # (level, font point size, bold, colour)
    (0, 10, False, None),
    (1, 13, True, "#1F3864"),
    (2, 11.5, True, "#1F3864"),
    (3, 10.5, True, "#1F3864"),
)


class StyleGallery(QWidget):
    """Paragraph styles shown as previews; the current paragraph's style is highlighted."""

    def __init__(self, actions: dict[int, object]) -> None:
        super().__init__()
        self.setObjectName("StyleGallery")
        h = QHBoxLayout(self)
        h.setContentsMargins(2, 2, 2, 2)
        h.setSpacing(0)
        # not a QButtonGroup: exclusivity is kept by set_level, so a chosen heading can be clicked again to undo it
        self.buttons: dict[int, QToolButton] = {}
        for level, size, bold, color in GALLERY_STYLES:
            b = QToolButton()
            b.setObjectName("StyleItem")
            b.setDefaultAction(actions[level])
            b.setCheckable(True)
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextOnly)
            b.setFixedSize(QSize(94, 46))
            f = QFont(b.font())
            f.setPointSizeF(size)
            f.setBold(bold)
            b.setFont(f)
            b.setProperty("mo_color", color or "")
            h.addWidget(b)
            self.buttons[level] = b
        self._recolor()

    def _recolor(self) -> None:
        dark = current_theme() == "dark"
        for b in self.buttons.values():
            color = b.property("mo_color")
            if color:
                # the dark-blue heading colour is unreadable on a dark ribbon
                b.setStyleSheet(f"QToolButton {{ color: {'#8FB3FF' if dark else color}; }}")

    def changeEvent(self, e) -> None:  # noqa: N802 - Qt API
        super().changeEvent(e)
        if e.type() == QEvent.Type.StyleChange and not getattr(self, "_recoloring", False):
            self._recoloring = True
            try:
                self._recolor()
            finally:
                self._recoloring = False

    def set_level(self, level: int) -> None:
        """Highlight the style of the current paragraph (only that one). Never fires the style actions."""
        level = level if level in self.buttons else 0
        blocked = [b.defaultAction() for b in self.buttons.values() if b.defaultAction()] + list(self.buttons.values())
        for obj in blocked:
            obj.blockSignals(True)
        try:
            for lv, b in self.buttons.items():
                if b.isChecked() != (lv == level):
                    b.setChecked(lv == level)
        finally:
            for obj in blocked:
                obj.blockSignals(False)

    def current(self) -> int:
        return next((lv for lv, b in self.buttons.items() if b.isChecked()), 0)


# ===================================================================== side rails
def rail_button(icon: str, tip: str, checkable: bool = True) -> QToolButton:
    b = QToolButton()
    b.setObjectName("SideRailButton")
    b.setIcon(line_icon(icon))
    b.setIconSize(QSize(20, 20))
    b.setToolTip(tip)
    b.setCheckable(checkable)
    b.setAutoRaise(True)
    b.setFixedSize(QSize(34, 34))
    return b


def _section(title: str) -> QLabel:
    lab = QLabel(title)
    lab.setObjectName("PanelTitle")
    return lab


class _Panel(QWidget):
    def __init__(self, tab: "WriterTab", title: str) -> None:
        super().__init__()
        self.tab = tab
        self.v = QVBoxLayout(self)
        self.v.setContentsMargins(12, 10, 12, 10)
        self.v.setSpacing(8)
        self.v.addWidget(_section(title))
        self._loading = False

    def edit_widget(self, w: QWidget) -> QWidget:
        self.tab._edit_widgets.append(w)
        return w

    def sync(self) -> None:  # pragma: no cover - overridden
        pass


def _cm_spin(lo: float = -10, hi: float = 30) -> QDoubleSpinBox:
    s = QDoubleSpinBox()
    s.setRange(lo, hi)
    s.setDecimals(2)
    s.setSingleStep(0.1)
    s.setSuffix(" cm")
    s.setKeyboardTracking(False)
    return s


class ParagraphPanel(_Panel):
    def __init__(self, tab: "WriterTab") -> None:
        super().__init__(tab, tr("Cài đặt đoạn văn"))
        from minioffice.modules.writer.dialogs import LINE_SPACINGS

        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignmentFlag.AlignLeft)
        self.line = self.edit_widget(QComboBox())
        for v in LINE_SPACINGS:
            self.line.addItem(f"{v / 100:.2f}".rstrip("0").rstrip("."), v)
        self.line.activated.connect(lambda _i: self._apply("line"))
        form.addRow(tr("Giãn dòng:"), self.line)
        self.before = self.edit_widget(QDoubleSpinBox())
        self.after = self.edit_widget(QDoubleSpinBox())
        for s in (self.before, self.after):
            s.setRange(0, 200)
            s.setDecimals(0)
            s.setSuffix(" pt")
            s.setKeyboardTracking(False)
        self.before.valueChanged.connect(lambda _v: self._apply("before"))
        self.after.valueChanged.connect(lambda _v: self._apply("after"))
        form.addRow(tr("Trước đoạn:"), self.before)
        form.addRow(tr("Sau đoạn:"), self.after)
        self.left = self.edit_widget(_cm_spin(0, 30))
        self.right = self.edit_widget(_cm_spin(0, 30))
        self.first = self.edit_widget(_cm_spin(-10, 10))
        self.left.valueChanged.connect(lambda _v: self._apply("left"))
        self.right.valueChanged.connect(lambda _v: self._apply("right"))
        self.first.valueChanged.connect(lambda _v: self._apply("first"))
        form.addRow(tr("Thụt trái:"), self.left)
        form.addRow(tr("Thụt phải:"), self.right)
        form.addRow(tr("Dòng đầu:"), self.first)
        self.v.addLayout(form)
        row = QHBoxLayout()
        for act in tab.align_actions.values():
            b = QToolButton()
            b.setDefaultAction(act)
            b.setAutoRaise(True)
            row.addWidget(b)
        row.addStretch(1)
        self.v.addLayout(row)
        more = QPushButton(tr("Thiết lập nâng cao..."))
        more.clicked.connect(tab.paragraph_dialog)
        self.v.addWidget(more)
        self.v.addStretch(1)

    def sync(self) -> None:
        bf = self.tab.editor.textCursor().blockFormat()
        self._loading = True
        try:
            lh = bf.lineHeight() if bf.lineHeightType() == QTextBlockFormat.LineHeightTypes.ProportionalHeight.value else 100
            idx = self.line.findData(int(round(lh)))
            self.line.setCurrentIndex(idx if idx >= 0 else 0)
            self.before.setValue(bf.topMargin() * 72 / 96)
            self.after.setValue(bf.bottomMargin() * 72 / 96)
            self.left.setValue(bf.leftMargin() / PX_PER_CM)
            self.right.setValue(bf.rightMargin() / PX_PER_CM)
            self.first.setValue(bf.textIndent() / PX_PER_CM)
        finally:
            self._loading = False

    def _apply(self, what: str) -> None:
        if self._loading or self.tab.editor.isReadOnly():
            return
        cur = self.tab.editor.textCursor()
        cur.beginEditBlock()
        for b in text_tools.selected_blocks(cur):
            bf = b.blockFormat()
            if what == "line":
                bf.setLineHeight(float(self.line.currentData()), QTextBlockFormat.LineHeightTypes.ProportionalHeight.value)
            elif what == "before":
                bf.setTopMargin(self.before.value() * 96 / 72)
            elif what == "after":
                bf.setBottomMargin(self.after.value() * 96 / 72)
            elif what == "left":
                bf.setLeftMargin(self.left.value() * PX_PER_CM)
            elif what == "right":
                bf.setRightMargin(self.right.value() * PX_PER_CM)
            elif what == "first":
                bf.setTextIndent(self.first.value() * PX_PER_CM)
            QTextCursor(b).setBlockFormat(bf)
        cur.endEditBlock()
        self.tab.hruler.update()


class TablePanel(_Panel):
    def __init__(self, tab: "WriterTab") -> None:
        ops = (("row_above", tr("Chèn hàng phía trên")), ("row_below", tr("Chèn hàng phía dưới")),
               ("col_left", tr("Chèn cột bên trái")), ("col_right", tr("Chèn cột bên phải")),
               ("del_row", tr("Xóa hàng")), ("del_col", tr("Xóa cột")), ("merge", tr("Gộp ô đã chọn")),
               ("bg", tr("Màu nền ô...")))
        super().__init__(tab, tr("Cài đặt bảng"))
        self.info = QLabel()
        self.info.setWordWrap(True)
        self.info.setObjectName("Muted")
        self.v.addWidget(self.info)
        grid = QGridLayout()
        grid.setSpacing(4)
        self.op_buttons: list[QPushButton] = []
        for i, (op, text) in enumerate(ops):
            b = self.edit_widget(QPushButton(text))
            b.clicked.connect(lambda _=False, op=op: (self.tab.table_op(op), self.sync()))
            grid.addWidget(b, i, 0)
            self.op_buttons.append(b)
        self.v.addLayout(grid)
        self.more: list[QPushButton] = []
        for key in ("select_table", "distribute_cols", "valign_middle", "split", "settings", "caption"):
            act = tab.table_action(key)
            b = QPushButton(act.text())
            b.clicked.connect(lambda _=False, a=act: (a.trigger(), self.sync()))
            self.v.addWidget(b)
            self.more.append(b)
        self.insert_btn = self.edit_widget(QPushButton(line_icon("table"), tr("Chèn bảng...")))
        self.insert_btn.clicked.connect(lambda: (self.tab.insert_table(), self.sync()))
        self.v.addWidget(self.insert_btn)
        self.v.addStretch(1)

    def sync(self) -> None:
        table = user_table(self.tab.editor.textCursor())
        in_table = table is not None
        if in_table:
            self.info.setText(tr("Bảng {rows} hàng × {cols} cột", rows=table.rows(), cols=table.columns()))
        else:
            self.info.setText(tr("Đặt con trỏ vào một bảng để chỉnh sửa bảng."))
        editable = not self.tab.editor.isReadOnly()
        for b in self.op_buttons:
            b.setVisible(in_table)
            b.setEnabled(editable)
        for b in self.more:
            b.setVisible(in_table)
            b.setEnabled(editable or b is self.more[0])


class ImagePanel(_Panel):
    def __init__(self, tab: "WriterTab") -> None:
        super().__init__(tab, tr("Cài đặt hình ảnh"))
        self.info = QLabel()
        self.info.setWordWrap(True)
        self.info.setObjectName("Muted")
        self.v.addWidget(self.info)
        form = QFormLayout()
        self.width = self.edit_widget(QSpinBox())
        self.height = self.edit_widget(QSpinBox())
        for s in (self.width, self.height):
            s.setRange(8, 4000)
            s.setSuffix(" px")
            s.setKeyboardTracking(False)
        self.keep = QCheckBox(tr("Giữ tỷ lệ"))
        self.keep.setChecked(True)
        self.width.valueChanged.connect(lambda v: self._changed("w", v))
        self.height.valueChanged.connect(lambda v: self._changed("h", v))
        form.addRow(tr('Rộng:'), self.width)
        form.addRow(tr('Cao:'), self.height)
        form.addRow("", self.keep)
        self.form_box = QWidget()
        self.form_box.setLayout(form)
        self.v.addWidget(self.form_box)
        crop_row = QHBoxLayout()
        for mode, text, tip in (("crop", tr("Cắt"), tr("Cắt ngay trên ảnh: kéo các vạch đen, Enter để áp dụng")),
                                ("fill", tr("Lấp đầy"), tr("Ảnh phủ kín khung, phần thừa bị cắt")),
                                ("fit", tr("Vừa khít"), tr("Cả ảnh nằm gọn trong khung"))):
            b = self.edit_widget(QPushButton(text))
            b.setToolTip(tip)
            b.clicked.connect(lambda _c=False, m=mode: self.tab.crop_selected(m))
            crop_row.addWidget(b)
        self.crop_box = QWidget()
        self.crop_box.setLayout(crop_row)
        crop_row.setContentsMargins(0, 0, 0, 0)
        self.v.addWidget(self.crop_box)
        self.insert_btn = self.edit_widget(QPushButton(line_icon("image"), tr("Chèn hình ảnh...")))
        self.insert_btn.clicked.connect(lambda: (self.tab.insert_image(), self.sync()))
        self.v.addWidget(self.insert_btn)
        self.v.addStretch(1)
        self._ratio = 1.0

    def image_cursor(self) -> QTextCursor | None:
        """Cursor selecting the image just before or just after the text cursor, or None."""
        doc = self.tab.data.qdoc
        pos = self.tab.editor.textCursor().position()
        for start in (pos - 1, pos):
            if 0 <= start < doc.characterCount() - 1:
                cur = QTextCursor(doc)
                cur.setPosition(start)
                cur.setPosition(start + 1, QTextCursor.MoveMode.KeepAnchor)
                if cur.charFormat().isImageFormat():
                    return cur
        return None

    def sync(self) -> None:
        cur = self.image_cursor()
        fmt = cur.charFormat().toImageFormat() if cur is not None else None
        preserved = fmt is not None and fmt.name() in self.tab.data.session.objects
        self.form_box.setVisible(fmt is not None and not preserved)
        self.crop_box.setVisible(fmt is not None and not preserved and fmt.name() not in self.tab.data.session.specs)
        if fmt is None:
            self.info.setText(tr("Đặt con trỏ ngay trước hoặc sau một hình ảnh để đổi kích thước."))
            return
        if preserved:
            self.info.setText(tr("Đối tượng này được giữ nguyên khi lưu DOCX nhưng chưa chỉnh sửa được."))
            return
        self.info.setText(tr("Hình ảnh tại con trỏ"))
        self._loading = True
        try:
            w, h = int(fmt.width() or 100), int(fmt.height() or 100)
            self._ratio = h / w if w else 1.0
            self.width.setValue(w)
            self.height.setValue(h)
        finally:
            self._loading = False

    def _changed(self, which: str, value: int) -> None:
        if self._loading or self.tab.editor.isReadOnly():
            return
        cur = self.image_cursor()
        if cur is None:
            return
        fmt = cur.charFormat().toImageFormat()
        self._loading = True
        try:
            if which == "w":
                fmt.setWidth(value)
                if self.keep.isChecked():
                    self.height.setValue(int(value * self._ratio))
                    fmt.setHeight(self.height.value())
            else:
                fmt.setHeight(value)
                if self.keep.isChecked() and self._ratio:
                    self.width.setValue(int(value / self._ratio))
                    fmt.setWidth(self.width.value())
        finally:
            self._loading = False
        cur.setCharFormat(fmt)


class TextPanel(_Panel):
    """Character properties of the selection: font, size, style, colours."""

    def __init__(self, tab: "WriterTab") -> None:
        super().__init__(tab, tr("Cài đặt chữ"))
        from PySide6.QtWidgets import QFontComboBox

        form = QFormLayout()
        self.font = self.edit_widget(QFontComboBox())
        self.font.currentFontChanged.connect(lambda f: not self._loading and self.tab._merge(family=f.family()))
        form.addRow(tr("Phông:"), self.font)
        self.size = self.edit_widget(QDoubleSpinBox())
        self.size.setRange(1, 400)
        self.size.setDecimals(1)
        self.size.setSuffix(" pt")
        self.size.setKeyboardTracking(False)
        self.size.valueChanged.connect(lambda v: not self._loading and self.tab._merge(size=v))
        form.addRow(tr("Cỡ:"), self.size)
        self.v.addLayout(form)
        row = QHBoxLayout()
        self.toggles = {}
        for key, text in (("bold", "B"), ("italic", "I"), ("underline", "U"), ("strike", "S")):
            b = self.edit_widget(QToolButton())
            b.setText(text)
            b.setCheckable(True)
            b.setFixedSize(30, 28)
            f = b.font()
            f.setBold(key == "bold")
            f.setItalic(key == "italic")
            f.setUnderline(key == "underline")
            f.setStrikeOut(key == "strike")
            b.setFont(f)
            b.toggled.connect(lambda on, k=key: not self._loading and self.tab._merge(**{k: on}))
            row.addWidget(b)
            self.toggles[key] = b
        row.addStretch(1)
        self.v.addLayout(row)
        row2 = QHBoxLayout()
        color = self.edit_widget(QPushButton(tr("Màu chữ...")))
        color.clicked.connect(self._color)
        hl = self.edit_widget(QPushButton(tr("Tô sáng...")))
        hl.clicked.connect(self._highlight)
        row2.addWidget(color)
        row2.addWidget(hl)
        self.v.addLayout(row2)
        clear = self.edit_widget(QPushButton(tr("Xóa định dạng")))
        clear.clicked.connect(self.tab.clear_formatting)
        self.v.addWidget(clear)
        self.v.addStretch(1)

    def _color(self) -> None:
        col = QColorDialog.getColor(self.tab.editor.currentCharFormat().foreground().color(), self, tr("Màu chữ"))
        if col.isValid():
            self.tab._merge(color=col)

    def _highlight(self) -> None:
        col = QColorDialog.getColor(QColor("#FFFF00"), self, tr("Màu tô sáng"))
        if col.isValid():
            self.tab._merge(background=col)

    def sync(self) -> None:
        cf = self.tab.editor.currentCharFormat()
        self._loading = True
        try:
            fams = cf.fontFamilies()
            if fams:
                self.font.setCurrentFont(QFont(str(fams[0])))
            self.size.setValue(cf.fontPointSize() or self.tab.data.qdoc.defaultFont().pointSizeF() or 11)
            self.toggles["bold"].setChecked(cf.fontWeight() >= QFont.Weight.DemiBold)
            self.toggles["italic"].setChecked(cf.fontItalic())
            self.toggles["underline"].setChecked(cf.fontUnderline())
            self.toggles["strike"].setChecked(cf.fontStrikeOut())
        finally:
            self._loading = False


class ShapePanel(_Panel):
    """Properties of a MiniWriter drawing (shape, SmartArt, chart, text art, ink) at the caret."""

    def __init__(self, tab: "WriterTab") -> None:
        super().__init__(tab, tr("Cài đặt hình vẽ"))
        self.info = QLabel()
        self.info.setWordWrap(True)
        self.v.addWidget(self.info)
        self.edit = self.edit_widget(QPushButton(tr("Sửa hình vẽ...")))
        self.edit.clicked.connect(self._edit)
        self.v.addWidget(self.edit)
        hint = QLabel(tr("Kích thước hiển thị: dùng \"Cài đặt hình ảnh\". Nhấp đúp vào hình để sửa nội dung."))
        hint.setWordWrap(True)
        hint.setObjectName("Muted")
        self.v.addWidget(hint)
        menu_row = QGridLayout()
        for i, (kind, sub, text) in enumerate((("shape", "rect", tr("Hình vẽ")), ("smartart", "process", tr("SmartArt")),
                                                ("chart", "bar", tr("Biểu đồ")), ("textart", 0, tr("Chữ nghệ thuật")))):
            b = self.edit_widget(QPushButton(text))
            b.clicked.connect(lambda _c=False, k=kind, s=sub: self.tab.insert_object(k, s))
            menu_row.addWidget(b, i // 2, i % 2)
        self.v.addWidget(_section(tr("Chèn mới")))
        self.v.addLayout(menu_row)
        self.v.addStretch(1)
        self.name = None

    def sync(self) -> None:
        cur = self.tab.panels.panels["image"].image_cursor()
        name = cur.charFormat().toImageFormat().name() if cur is not None else None
        spec = self.tab.data.session.specs.get(name) if name else None
        self.name = name if spec is not None else None
        self.edit.setEnabled(self.name is not None and not self.tab.editor.isReadOnly())
        self.info.setText(self.tab.describe_object(name) if self.name else
                          tr("Đặt con trỏ cạnh một hình vẽ, SmartArt, biểu đồ hoặc chữ nghệ thuật."))

    def _edit(self) -> None:
        if self.name:
            self.tab.edit_object(self.name)
            self.sync()


class PagePanel(_Panel):
    def __init__(self, tab: "WriterTab") -> None:
        super().__init__(tab, tr("Cài đặt trang"))
        form = QFormLayout()
        self.paper = self.edit_widget(QComboBox())
        for name, (w, h) in PAPER_SIZES_MM.items():
            self.paper.addItem(f"{name} ({w:g} × {h:g} mm)", name)
        self.paper.addItem(tr("Tùy chỉnh"), "")
        self.paper.activated.connect(self._paper)
        form.addRow(tr("Khổ giấy:"), self.paper)
        self.orient = self.edit_widget(QComboBox())
        self.orient.addItem(tr("Dọc"), False)
        self.orient.addItem(tr("Ngang"), True)
        self.orient.activated.connect(lambda _i: self.tab.set_orientation(bool(self.orient.currentData())))
        form.addRow(tr("Hướng giấy:"), self.orient)
        self.spins = {}
        for key, label in (("top", tr("Lề trên:")), ("bottom", tr("Lề dưới:")), ("left", tr("Lề trái:")),
                           ("right", tr("Lề phải:"))):
            s = self.edit_widget(_cm_spin(0, 10))
            s.valueChanged.connect(lambda _v: self._margins())
            self.spins[key] = s
            form.addRow(label, s)
        self.v.addLayout(form)
        color = self.edit_widget(QPushButton(tr("Màu trang...")))
        color.clicked.connect(self._color)
        self.v.addWidget(color)
        hf = self.edit_widget(QPushButton(tr("Đầu trang và chân trang...")))
        hf.clicked.connect(self.tab.header_footer_dialog)
        self.v.addWidget(hf)
        more = self.edit_widget(QPushButton(tr("Thiết lập trang...")))
        more.clicked.connect(self.tab.page_setup_dialog)
        self.v.addWidget(more)
        self.v.addStretch(1)

    def sync(self) -> None:
        page = self.tab.data.session.page
        self._loading = True
        try:
            idx = self.paper.findData(page.paper_name() or "")
            self.paper.setCurrentIndex(idx if idx >= 0 else self.paper.count() - 1)
            self.orient.setCurrentIndex(1 if page.landscape else 0)
            for key, s in self.spins.items():
                s.setValue(getattr(page, f"{key}_mm") / 10)
        finally:
            self._loading = False

    def _paper(self, _i: int) -> None:
        name = self.paper.currentData()
        if name:
            self.tab.set_paper(name)
        else:
            self.tab.page_setup_dialog()
        self.sync()

    def _margins(self) -> None:
        if self._loading:
            return
        s = self.spins
        self.tab.set_margins(s["top"].value() * 10, s["bottom"].value() * 10, s["left"].value() * 10,
                             s["right"].value() * 10)

    def _color(self) -> None:
        page = self.tab.data.session.page
        col = QColorDialog.getColor(QColor(page.color or "#FFFFFF"), self, tr("Màu trang"))
        if col.isValid():
            self.tab.set_page_color(col)


def _local_time(iso: str) -> str:
    """ISO 8601 time (as stored in DOCX, usually UTC) shown in the computer's time zone."""
    import datetime as _dt

    if not iso:
        return ""
    try:
        t = _dt.datetime.fromisoformat(iso.replace("Z", "+00:00"))
    except ValueError:
        return iso[:16].replace("T", " ")
    if t.tzinfo is not None:
        t = t.astimezone()
    return t.strftime("%d/%m/%Y %H:%M")


class CommentsPanel(_Panel):
    """List of the document's comments: add, edit, delete, jump to the commented text."""

    def __init__(self, tab: "WriterTab") -> None:
        super().__init__(tab, tr("Nhận xét"))
        from PySide6.QtWidgets import QListWidget

        self.list = QListWidget()
        self.list.setObjectName("CommentList")
        self.list.setWordWrap(True)
        self.list.setMinimumHeight(260)
        self.list.itemClicked.connect(lambda it: self.tab.goto_comment(it.data(Qt.ItemDataRole.UserRole)))
        self.list.itemDoubleClicked.connect(lambda it: self.tab.edit_comment(it.data(Qt.ItemDataRole.UserRole)))
        self.v.addWidget(self.list, 1)
        grid = QGridLayout()
        add = self.edit_widget(QPushButton(tr("Thêm nhận xét")))
        add.clicked.connect(self.tab.add_comment)
        edit = self.edit_widget(QPushButton(tr("Sửa")))
        edit.clicked.connect(lambda: self._current(self.tab.edit_comment))
        delete = self.edit_widget(QPushButton(tr("Xóa")))
        delete.clicked.connect(lambda: self._current(self.tab.delete_comment))
        clear = self.edit_widget(QPushButton(tr("Xóa tất cả")))
        clear.clicked.connect(self.tab.delete_all_comments)
        grid.addWidget(add, 0, 0, 1, 2)
        grid.addWidget(edit, 1, 0)
        grid.addWidget(delete, 1, 1)
        grid.addWidget(clear, 2, 0, 1, 2)
        self.v.addLayout(grid)
        self.empty = QLabel(tr("Chưa có nhận xét. Chọn đoạn văn bản rồi bấm \"Thêm nhận xét\"."))
        self.empty.setObjectName("Muted")
        self.empty.setWordWrap(True)
        self.v.addWidget(self.empty)

    def _current(self, fn) -> None:
        it = self.list.currentItem()
        if it is not None:
            fn(it.data(Qt.ItemDataRole.UserRole))

    def sync(self) -> None:
        from PySide6.QtWidgets import QListWidgetItem

        selected = self.list.currentItem().data(Qt.ItemDataRole.UserRole) if self.list.currentItem() else None
        self.list.clear()
        doc = self.tab.editor.document()
        spans = text_tools.comment_spans(doc)
        for cid, ranges in sorted(spans.items(), key=lambda kv: kv[1][0][0]):
            c = self.tab.data.session.comments.get(cid)
            if c is None:
                continue
            cur = QTextCursor(doc)
            cur.setPosition(ranges[0][0])
            cur.setPosition(ranges[-1][1], QTextCursor.MoveMode.KeepAnchor)
            quote = cur.selectedText().replace("\u2029", " ").replace("\ufffc", "").strip()
            date = _local_time(c.date)
            head = " · ".join(x for x in (c.author, date) if x)
            item = QListWidgetItem(f"{head}\n“{quote[:60]}{'…' if len(quote) > 60 else ''}”\n{c.text}")
            item.setData(Qt.ItemDataRole.UserRole, cid)
            self.list.addItem(item)
            if cid == selected:
                self.list.setCurrentItem(item)
        self.empty.setVisible(self.list.count() == 0)


class SettingsPanels(QScrollArea):
    """The right-hand panel: one page per settings kind, opened from the right rail."""

    KINDS = ("text", "paragraph", "table", "image", "shape", "page")

    def __init__(self, tab: "WriterTab") -> None:
        super().__init__()
        self.setObjectName("SidePanel")
        self.setWidgetResizable(True)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setFixedWidth(290)
        self.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Expanding)
        self.stack = QStackedWidget()
        self.panels = {"text": TextPanel(tab), "paragraph": ParagraphPanel(tab), "table": TablePanel(tab),
                       "image": ImagePanel(tab), "shape": ShapePanel(tab), "page": PagePanel(tab)}
        for k in self.KINDS:
            panel = self.panels[k]
            for form in panel.findChildren(QFormLayout):
                form.setRowWrapPolicy(QFormLayout.RowWrapPolicy.WrapLongRows)
            for w in panel.findChildren(QWidget):
                if isinstance(w, (QComboBox, QDoubleSpinBox, QSpinBox)):
                    w.setMinimumWidth(90)
                    w.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
            self.stack.addWidget(panel)
        self.setWidget(self.stack)
        self.current: str | None = None

    def show_kind(self, kind: str | None) -> None:
        self.current = kind
        self.setVisible(kind is not None)
        if kind is not None:
            self.stack.setCurrentWidget(self.panels[kind])
            self.panels[kind].sync()

    def sync(self) -> None:
        if self.current is not None and self.isVisible():
            self.panels[self.current].sync()
