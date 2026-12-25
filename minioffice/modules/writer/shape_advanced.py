"""Advanced settings of floating objects (text box, shape, text art, picture) - MiniWriter 1.8.

* ShapeAdvancedDialog: tabs Kích thước, Vị trí, Bao quanh chữ, Xoay, Nền & đường viền, Hộp chữ, Văn bản thay thế.
* SelectionPane: list of the floating objects of the document: select, show/hide, change the stacking order.
* QUICK_STYLES / TEXT_STYLES: original MiniOffice presets for the "Định dạng hình" tab.
"""
from __future__ import annotations

from PySide6.QtCore import QSize, Qt
from PySide6.QtGui import QColor, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFormLayout,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPlainTextEdit,
    QPushButton,
    QRadioButton,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from minioffice.i18n import tr
from minioffice.modules.writer import insert_objects as iobj
from minioffice.modules.writer.table_advanced import _ColorButton

CM = 2.54 / 96


def quick_styles() -> list[tuple[str, dict]]:
    """Shape styles (fill, line, text colour, extras) - MiniOffice's own colour sets."""
    def s(label, fill, line, color, **extra):
        d = {"fill": fill, "line": line, "color": color, "grad": None, "fill2": None, "shadow": "none",
             "round": False, "dash": "solid", "line_w": 1.0 if line else 1.0, "fill_alpha": 100}
        d.update(extra)
        return label, d
    return [
        s(tr("Viền đen"), "#FFFFFF", "#404040", "#000000"),
        s(tr("Viền xanh"), "#FFFFFF", "#2F5597", "#1F3864", line_w=1.5),
        s(tr("Nền xanh nhạt"), "#DCE5F4", "#3B6BC2", "#1F3864"),
        s(tr("Nền cam nhạt"), "#FBE4D5", "#D9692A", "#843C0C"),
        s(tr("Nền xanh lá nhạt"), "#E2EFDA", "#5A9A3A", "#375623"),
        s(tr("Nền vàng nhạt"), "#FFF2CC", "#BF9000", "#7F6000"),
        s(tr("Xanh đậm"), "#3B6BC2", None, "#FFFFFF"),
        s(tr("Cam đậm"), "#D9692A", None, "#FFFFFF"),
        s(tr("Xanh lá đậm"), "#5A9A3A", None, "#FFFFFF"),
        s(tr("Xám đậm"), "#404040", None, "#FFFFFF"),
        s(tr("Chuyển màu xanh"), "#DCE5F4", "#3B6BC2", "#1F3864", grad="linear_v", fill2="#8EA9DB"),
        s(tr("Bo góc, đổ bóng"), "#FFFFFF", "#7F7F7F", "#262626", round=True, shadow="br"),
    ]


def text_styles() -> list[tuple[str, dict]]:
    """Text effects for the text of a text box: fill colour, outline, shadow."""
    def s(label, color, outline=None, shadow=False):
        return label, {"color": color, "text_outline": outline, "text_shadow": shadow}
    return [
        s(tr("Chữ đen"), "#000000"),
        s(tr("Xanh, bóng đổ"), "#2F5597", None, True),
        s(tr("Trắng viền xanh"), "#FFFFFF", "#2F5597", True),
        s(tr("Cam viền nâu"), "#ED7D31", "#843C0C"),
        s(tr("Xám, bóng đổ"), "#595959", None, True),
        s(tr("Vàng viền đen"), "#FFC000", "#000000"),
    ]


def style_icon(d: dict, size: QSize = QSize(34, 24)) -> QIcon:
    pm = QPixmap(size)
    pm.fill(QColor(0, 0, 0, 0))
    spec = {"kind": "textbox", "w": size.width() - 2, "h": size.height() - 2, "text": "Aa", "size": 8,
            "font": "Arial", "align": "center", "valign": "middle", "pad": [1, 1, 1, 1]}
    spec.update({k: v for k, v in d.items()})
    img = iobj.render_spec(spec)
    p = QPainter(pm)
    p.drawImage(pm.rect().adjusted(1, 1, -1, -1), img)
    p.end()
    return QIcon(pm)


def text_style_icon(d: dict, size: QSize = QSize(30, 24)) -> QIcon:
    spec = {"kind": "textbox", "w": size.width(), "h": size.height(), "text": "A", "size": 13, "bold": True,
            "font": "Arial", "align": "center", "valign": "middle", "fill": None, "line": None,
            "pad": [0, 0, 0, 0], "text_outline_w": 0.8}
    spec.update(d)
    return QIcon(QPixmap.fromImage(iobj.render_spec(spec)))


def apply_text_color(spec: dict, color: str) -> None:
    """Colour of all the text of a text box (run colours are dropped)."""
    spec["color"] = color
    for para in spec.get("rich") or []:
        for run in para.get("runs") or []:
            run.pop("color", None)


def _spin(v, lo, hi, suffix, dec=2, step=0.1):
    s = QDoubleSpinBox()
    s.setDecimals(dec)
    s.setRange(lo, hi)
    s.setSingleStep(step)
    s.setSuffix(suffix)
    s.setValue(v)
    return s


class ShapeAdvancedDialog(QDialog):
    """"Cài đặt nâng cao của hình" for a floating object."""

    def __init__(self, f, spec: dict | None, entry, parent: QWidget | None = None, start: str = "size") -> None:
        super().__init__(parent)
        self.f = f
        self.spec = spec
        self.entry = entry
        kind = (spec or {}).get("kind")
        self.kind = kind
        self.setWindowTitle(tr("Hộp chữ - Cài đặt nâng cao") if kind == "textbox"
                            else tr("Cài đặt nâng cao của hình"))
        lay = QVBoxLayout(self)
        self.tabs = QTabWidget()
        lay.addWidget(self.tabs)
        self.setMinimumWidth(640)
        self.keys = []
        self._size_tab()
        self._position_tab()
        self._wrap_tab()
        self._rotation_tab()
        if kind in ("textbox", "shape"):
            self._fill_tab()
        if kind == "textbox":
            self._text_tab()
        self._alt_tab()
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        if start in self.keys:
            self.tabs.setCurrentIndex(self.keys.index(start))

    def _add(self, key: str, w: QWidget, title: str) -> None:
        self.keys.append(key)
        self.tabs.addTab(w, title.replace("&", "&&"))

    # ---- tabs
    def _size_tab(self) -> None:
        f = self.f
        w = QWidget()
        form = QFormLayout(w)
        self.w = _spin(f.w * CM, 0.2, 60, " cm")
        self.h = _spin(f.h * CM, 0.2, 60, " cm")
        self.keep = QCheckBox(tr("Khóa tỷ lệ"))
        self._ratio = f.h / f.w if f.w else 1.0
        self.w.valueChanged.connect(self._w_changed)
        self.h.valueChanged.connect(self._h_changed)
        form.addRow(tr("Chiều rộng:"), self.w)
        form.addRow(tr("Chiều cao:"), self.h)
        form.addRow("", self.keep)
        if self.kind == "textbox":
            self.autofit = QCheckBox(tr("Tự giãn chiều cao hộp theo chữ"))
            self.autofit.setChecked((self.spec or {}).get("autofit") == "shape")
            form.addRow("", self.autofit)
        self._add("size", w, tr("Kích thước"))

    def _w_changed(self, v: float) -> None:
        if self.keep.isChecked():
            self.h.blockSignals(True)
            self.h.setValue(v * self._ratio)
            self.h.blockSignals(False)

    def _h_changed(self, v: float) -> None:
        if self.keep.isChecked() and self._ratio:
            self.w.blockSignals(True)
            self.w.setValue(v / self._ratio)
            self.w.blockSignals(False)

    def _position_tab(self) -> None:
        f = self.f
        w = QWidget()
        form = QFormLayout(w)
        self.x = _spin(f.x * CM, -60, 60, " cm")
        self.h_rel = QComboBox()
        for key, label in (("column", tr("lề trái")), ("page", tr("mép trái trang"))):
            self.h_rel.addItem(label, key)
        self.h_rel.setCurrentIndex(max(0, self.h_rel.findData(f.h_rel)))
        self.y = _spin(f.y * CM, -60, 60, " cm")
        self.v_rel = QComboBox()
        for key, label in (("paragraph", tr("đoạn văn (di chuyển theo chữ)")), ("margin", tr("lề trên")),
                           ("page", tr("mép trên trang"))):
            self.v_rel.addItem(label, key)
        self.v_rel.setCurrentIndex(max(0, self.v_rel.findData(f.v_rel)))
        form.addRow(tr("Vị trí ngang:"), self.x)
        form.addRow(tr("tính từ"), self.h_rel)
        form.addRow(tr("Vị trí dọc:"), self.y)
        form.addRow(tr("tính từ"), self.v_rel)
        self._add("position", w, tr("Vị trí"))

    def _wrap_tab(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        self.wrap_inline = QRadioButton(tr("Cùng dòng với chữ"))
        self.wrap_front = QRadioButton(tr("Trước chữ"))
        self.wrap_behind = QRadioButton(tr("Sau chữ"))
        (self.wrap_behind if self.f.behind else self.wrap_front).setChecked(True)
        for b in (self.wrap_inline, self.wrap_front, self.wrap_behind):
            lay.addWidget(b)
        for label in (tr("Vuông"), tr("Sát"), tr("Xuyên qua"), tr("Trên và dưới")):
            b = QRadioButton(label + " — " + tr("Chưa làm"))
            b.setEnabled(False)
            b.setToolTip(tr("Chữ chạy vòng quanh hình chưa được khung soạn thảo hỗ trợ; kiểu này trong file Word "
                            "được giữ nguyên khi lưu nếu không sửa hình."))
            lay.addWidget(b)
        lay.addStretch(1)
        self._add("wrap", w, tr("Bao quanh chữ"))

    def _rotation_tab(self) -> None:
        w = QWidget()
        form = QFormLayout(w)
        self.rot = _spin(self.f.rot % 360, 0, 359.9, "°", 1, 15)
        form.addRow(tr("Góc xoay:"), self.rot)
        self._add("rotation", w, tr("Xoay"))

    def _fill_tab(self) -> None:
        spec = self.spec
        w = QWidget()
        form = QFormLayout(w)
        self.fill_type = QComboBox()
        self.fill_type.addItem(tr("Không tô"), "none")
        self.fill_type.addItem(tr("Màu đơn"), "solid")
        self.fill_type.addItem(tr("Chuyển màu"), "gradient")
        ftype = "none" if not spec.get("fill") else "gradient" if spec.get("grad") and spec.get("fill2") else "solid"
        self.fill_type.setCurrentIndex(self.fill_type.findData(ftype))
        self.fill1 = _ColorButton(spec.get("fill") or "#FFFFFF")
        self.fill2 = _ColorButton(spec.get("fill2") or "#8EA9DB")
        self.grad = QComboBox()
        for key, label in (("linear_v", tr("Từ trên xuống")), ("linear_h", tr("Từ trái sang")),
                           ("radial", tr("Tỏa tròn"))):
            self.grad.addItem(label, key)
        self.grad.setCurrentIndex(max(0, self.grad.findData(spec.get("grad"))))
        self.alpha = QSpinBox()
        self.alpha.setRange(0, 100)
        self.alpha.setSuffix(" %")
        self.alpha.setValue(100 - int(spec.get("fill_alpha", 100)))
        form.addRow(tr("Kiểu tô:"), self.fill_type)
        form.addRow(tr("Màu:"), self.fill1)
        form.addRow(tr("Màu thứ hai:"), self.fill2)
        form.addRow(tr("Hướng chuyển màu:"), self.grad)
        form.addRow(tr("Độ trong suốt:"), self.alpha)
        self.line_on = QCheckBox(tr("Có đường viền"))
        self.line_on.setChecked(bool(spec.get("line")))
        self.line_color = _ColorButton(spec.get("line") or "#404040")
        self.line_w = _spin(float(spec.get("line_w", 1.0)) * 0.75, 0.25, 12, " pt", 2, 0.25)
        self.dash = QComboBox()
        for key, label in (("solid", tr("Nét liền")), ("dash", tr("Nét gạch")), ("dot", tr("Nét chấm")),
                           ("dashdot", tr("Gạch chấm"))):
            self.dash.addItem(label, key)
        self.dash.setCurrentIndex(max(0, self.dash.findData(spec.get("dash") or "solid")))
        form.addRow(self.line_on)
        form.addRow(tr("Màu viền:"), self.line_color)
        form.addRow(tr("Độ dày viền:"), self.line_w)
        form.addRow(tr("Kiểu nét:"), self.dash)
        self.shadow = QComboBox()
        for key, label in shadow_labels().items():
            self.shadow.addItem(label, key)
        self.shadow.setCurrentIndex(max(0, self.shadow.findData(spec.get("shadow") or "none")))
        form.addRow(tr("Bóng đổ:"), self.shadow)
        if self.kind == "textbox":
            self.round = QCheckBox(tr("Bo tròn góc"))
            self.round.setChecked(bool(spec.get("round")))
            form.addRow("", self.round)
        self._add("fill", w, tr("Nền & đường viền"))

    def _text_tab(self) -> None:
        spec = self.spec
        w = QWidget()
        form = QFormLayout(w)
        box = QGroupBox(tr("Lề chữ trong hộp"))
        g = QGridLayout(box)
        self.pads = {}
        for i, (key, label, v) in enumerate(zip(("left", "top", "right", "bottom"),
                                                (tr("Trái:"), tr("Trên:"), tr("Phải:"), tr("Dưới:")),
                                                iobj.textbox_pads(spec))):
            g.addWidget(QLabel(label), i // 2, (i % 2) * 2)
            self.pads[key] = _spin(v * CM, 0, 5, " cm", 2, 0.05)
            g.addWidget(self.pads[key], i // 2, (i % 2) * 2 + 1)
        form.addRow(box)
        self.vert = QComboBox()
        for key, label in vert_labels().items():
            self.vert.addItem(label, key)
        self.vert.setCurrentIndex(max(0, self.vert.findData(spec.get("vert") or "horz")))
        form.addRow(tr("Hướng chữ:"), self.vert)
        self.valign = QComboBox()
        for key, label in (("top", tr("Trên")), ("middle", tr("Giữa")), ("bottom", tr("Dưới"))):
            self.valign.addItem(label, key)
        self.valign.setCurrentIndex(max(0, self.valign.findData(spec.get("valign") or "top")))
        form.addRow(tr("Căn chữ theo chiều dọc:"), self.valign)
        self._add("text", w, tr("Hộp chữ"))

    def _alt_tab(self) -> None:
        w = QWidget()
        form = QFormLayout(w)
        self.alt_title = QLineEdit((self.entry.title or "") if self.entry is not None else "")
        self.alt_descr = QPlainTextEdit((self.entry.descr or "") if self.entry is not None else "")
        self.alt_descr.setMaximumHeight(110)
        form.addRow(tr("Tiêu đề:"), self.alt_title)
        form.addRow(tr("Mô tả:"), self.alt_descr)
        hint = QLabel(tr("Văn bản thay thế giúp người dùng trình đọc màn hình hiểu nội dung của hình."))
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #6B7280;")
        form.addRow(hint)
        self._add("alt", w, tr("Văn bản thay thế"))

    # ---- result
    def wrap(self) -> str:
        return "inline" if self.wrap_inline.isChecked() else "behind" if self.wrap_behind.isChecked() else "front"

    def apply(self) -> None:
        """Write geometry, position, rotation, wrap (front/behind), spec and alternative text to the object.
        "Cùng dòng với chữ" is done by the caller (it moves the object into the text)."""
        f = self.f
        f.w, f.h = self.w.value() / CM, self.h.value() / CM
        f.x, f.y = self.x.value() / CM, self.y.value() / CM
        f.h_rel, f.v_rel = self.h_rel.currentData(), self.v_rel.currentData()
        f.rot = self.rot.value()
        if self.wrap() != "inline":
            f.behind = self.wrap() == "behind"
        spec = self.spec
        if spec is not None and self.kind in ("textbox", "shape"):
            ftype = self.fill_type.currentData()
            spec["fill"] = None if ftype == "none" else self.fill1.color
            spec["grad"] = self.grad.currentData() if ftype == "gradient" else None
            spec["fill2"] = self.fill2.color if ftype == "gradient" else None
            spec["fill_alpha"] = 100 - self.alpha.value()
            spec["line"] = self.line_color.color if self.line_on.isChecked() else None
            spec["line_w"] = round(self.line_w.value() / 0.75, 2)
            spec["dash"] = self.dash.currentData()
            spec["shadow"] = self.shadow.currentData()
            if self.kind == "textbox":
                spec["round"] = self.round.isChecked()
        if spec is not None and self.kind == "textbox":
            spec["pad"] = [round(self.pads[k].value() / CM, 2) for k in ("left", "top", "right", "bottom")]
            spec["vert"] = self.vert.currentData()
            spec["valign"] = self.valign.currentData()
            spec["autofit"] = "shape" if self.autofit.isChecked() else "none"
        if self.entry is not None:
            self.entry.title = self.alt_title.text().strip()
            self.entry.descr = self.alt_descr.toPlainText().strip()


def shadow_labels() -> dict[str, str]:
    return {"none": tr("Không có bóng"), "br": tr("Bóng đổ góc dưới phải"), "b": tr("Bóng đổ phía dưới"),
            "glow": tr("Bóng mờ xung quanh")}


def vert_labels() -> dict[str, str]:
    return {"horz": tr("Ngang"), "vert": tr("Xoay chữ 90°"), "vert270": tr("Xoay chữ 270°")}


class SelectionPane(QDialog):
    """"Ngăn chọn": every floating object, front first. Tick = visible."""

    def __init__(self, tab, parent: QWidget | None = None) -> None:
        super().__init__(parent or tab)
        self.tab = tab
        self.setWindowTitle(tr("Ngăn chọn"))
        self.resize(300, 380)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(tr("Đối tượng trên trang (trên cùng đứng đầu). Bỏ dấu để ẩn:")))
        self.list = QListWidget()
        self.list.itemChanged.connect(self._toggled)
        self.list.currentRowChanged.connect(self._picked)
        lay.addWidget(self.list, 1)
        row = QHBoxLayout()
        for text, slot, name in ((tr("Hiện tất cả"), lambda: self._all(False), "show_all"),
                                 (tr("Ẩn tất cả"), lambda: self._all(True), "hide_all"),
                                 ("▲", lambda: self._move("forward"), "up"),
                                 ("▼", lambda: self._move("backward"), "down")):
            b = QPushButton(text)
            b.setObjectName(f"pane_{name}")
            b.clicked.connect(slot)
            row.addWidget(b)
        lay.addLayout(row)
        close = QPushButton(tr("Đóng"))
        close.clicked.connect(self.close)
        lay.addWidget(close)
        self.refresh()

    @property
    def layer(self):
        return self.tab.layer

    def refresh(self) -> None:
        self.list.blockSignals(True)
        self.list.clear()
        for f in reversed(self.layer.floats):
            item = QListWidgetItem(self._label(f))
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(Qt.CheckState.Unchecked if f.hidden else Qt.CheckState.Checked)
            self.list.addItem(item)
            if f is self.layer.sel:
                self.list.setCurrentItem(item)
        self.list.blockSignals(False)

    def _label(self, f) -> str:
        spec = self.tab.data.session.specs.get(f.name)
        text = iobj.spec_label(spec) if spec else tr("Ảnh")
        return text + ("  " + tr("(sau chữ)") if f.behind else "")

    def _float(self, row: int):
        floats = list(reversed(self.layer.floats))
        return floats[row] if 0 <= row < len(floats) else None

    def _toggled(self, item: QListWidgetItem) -> None:
        f = self._float(self.list.row(item))
        if f is None:
            return
        hide = item.checkState() != Qt.CheckState.Checked
        if f.hidden != hide:
            self.layer.remember()
            f.hidden = hide
            if hide and self.layer.sel is f:
                self.layer.sel = None
                self.tab.object_selection_changed()
            self.layer.changed()

    def _picked(self, row: int) -> None:
        f = self._float(row)
        if f is not None and not f.hidden and self.layer.sel is not f:
            self.layer.select(f)

    def _all(self, hide: bool) -> None:
        if not any(f.hidden != hide for f in self.layer.floats):
            return
        self.layer.remember()
        for f in self.layer.floats:
            f.hidden = hide
        if hide:
            self.layer.sel = None
            self.tab.object_selection_changed()
        self.layer.changed()
        self.refresh()

    def _move(self, how: str) -> None:
        f = self._float(self.list.currentRow())
        if f is None:
            return
        self.layer.sel = f
        self.layer.arrange(how)
        self.refresh()

