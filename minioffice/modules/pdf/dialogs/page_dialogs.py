"""Dialogs about pages: which pages, inserting, splitting, cropping, sizes, numbers, watermark, combining, converting."""
from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtCore import QSize, Qt
from PySide6.QtWidgets import (QAbstractItemView, QCheckBox, QComboBox, QDialog, QDoubleSpinBox, QFileDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit, QListWidget, QListWidgetItem,
                               QMessageBox, QPushButton, QRadioButton, QSlider, QSpinBox, QVBoxLayout, QWidget)

from minioffice.i18n import tr
from minioffice.modules.pdf import convert_in, engines, fonts, ocr, security
from minioffice.modules.pdf.pages import MM, PAPERS, POSITIONS
from minioffice.modules.pdf.pdf_io import PdfError, parse_ranges
from minioffice.modules.pdf.textbox import TextStyle
from minioffice.modules.sheet.dialogs.common import ColorButton, buttons, combo, hint


def spin(value: float, lo: float, hi: float, suffix: str = "", decimals: int = 0) -> QDoubleSpinBox:
    s = QDoubleSpinBox()
    s.setDecimals(decimals)
    s.setRange(lo, hi)
    s.setSuffix(suffix)
    s.setValue(value)
    return s


def spec_of(pages: list[int]) -> str:
    """[0, 1, 2, 4] -> "1-3, 5" """
    out: list[list[int]] = []
    for i in sorted(pages):
        if out and out[-1][1] == i - 1:
            out[-1][1] = i
        else:
            out.append([i, i])
    return ", ".join(str(a + 1) if a == b else f"{a + 1}-{b + 1}" for a, b in out)


class PageDialog(QDialog):
    """Base: a form, an optional choice of pages, and OK / Cancel that checks the input."""

    def __init__(self, title: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setMinimumWidth(400)
        self.lay = QVBoxLayout(self)
        self.form = QFormLayout()
        self.lay.addLayout(self.form)
        self.count = 0

    def finish(self, ok: str = "") -> None:
        self.lay.addWidget(buttons(self, ok))

    def add_pages(self, count: int, chosen: list[int]) -> None:
        self.count, self._chosen = count, chosen
        self.all = QRadioButton(tr("Mọi trang ({n})", n=count))
        self.range = QRadioButton(tr("Các trang:"))
        self.spec = QLineEdit(spec_of(chosen))
        self.spec.setPlaceholderText(tr("Ví dụ: 1-3, 5, 8-"))
        self.spec.textEdited.connect(lambda _t: self.range.setChecked(True))
        self.parity = combo({"": tr("Trang chẵn và lẻ"), "odd": tr("Chỉ trang lẻ"), "even": tr("Chỉ trang chẵn")})
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        h.addWidget(self.range)
        h.addWidget(self.spec, 1)
        self.lay.addWidget(self.all)
        self.lay.addWidget(w)
        self.lay.addWidget(self.parity)
        # both buttons have different parents, so they are tied together by hand
        for a, b in ((self.all, self.range), (self.range, self.all)):
            a.setAutoExclusive(False)
            a.toggled.connect(lambda on, b=b: b.setChecked(not on))
        (self.all if len(chosen) == count else self.range).setChecked(True)

    def pages(self) -> list[int]:
        if self.all.isChecked():
            got = list(range(self.count))
        else:
            got = list(dict.fromkeys(p for g in parse_ranges(self.spec.text(), self.count) for p in g))
        want = self.parity.currentData()
        got = [p for p in got if not want or (p % 2 == 0) == (want == "odd")]
        if not got:
            raise PdfError(tr("Không có trang nào phù hợp"))
        return got

    def check(self) -> None:
        """Raise PdfError when something typed cannot be used."""
        if self.count:
            self.pages()

    def accept(self) -> None:
        try:
            self.check()
        except (PdfError, ValueError) as exc:
            QMessageBox.warning(self, self.windowTitle(), str(exc))
            return
        super().accept()


class PaperBox(QWidget):
    """Paper size: a list, or width and height in millimetres."""

    def __init__(self, size: tuple[float, float] | None = None) -> None:
        super().__init__()
        h = QHBoxLayout(self)
        h.setContentsMargins(0, 0, 0, 0)
        items = {k: k for k in PAPERS} | {"own": tr("Tự chọn")}
        self.paper = combo({"same": tr("Như trang hiện tại"), **items} if size else items, "same" if size else "A4")
        self._same = size
        self.w, self.h = spin(210, 10, 5000, " mm", 1), spin(297, 10, 5000, " mm", 1)
        self.wide = QCheckBox(tr("Nằm ngang##paper"))
        for x in (self.paper, self.w, QLabel("×"), self.h, self.wide):
            h.addWidget(x)
        h.addStretch(1)
        self.paper.currentIndexChanged.connect(self._show)
        self._show()

    def _show(self) -> None:
        k = self.paper.currentData()
        if k != "own":
            w, h = self._same if k == "same" else PAPERS[k]
            self.w.setValue(w / MM)
            self.h.setValue(h / MM)
        self.w.setEnabled(k == "own")
        self.h.setEnabled(k == "own")
        self.wide.setVisible(k not in ("own", "same"))

    def size(self) -> tuple[float, float]:  # type: ignore[override]
        k = self.paper.currentData()
        if k == "same":
            return self._same  # type: ignore[return-value]
        w, h = (self.w.value() * MM, self.h.value() * MM) if k == "own" else PAPERS[k]
        return (h, w) if k != "own" and self.wide.isChecked() else (w, h)


class BlankDialog(PageDialog):
    """Size and number of new empty pages; with *size* of the current page also where to insert them."""

    def __init__(self, size: tuple[float, float] | None, parent: QWidget | None = None) -> None:
        super().__init__(tr("Chèn trang trống") if size else tr("PDF trống mới"), parent)
        self.box = PaperBox(size)
        self.n = QSpinBox()
        self.n.setRange(1, 500)
        self.where = combo({False: tr("Sau trang hiện tại"), True: tr("Trước trang hiện tại")})
        self.form.addRow(tr("Khổ giấy:"), self.box)
        self.form.addRow(tr("Số trang:##count"), self.n)
        if size:
            self.form.addRow(tr("Vị trí:"), self.where)
        self.finish(tr("Chèn") if size else tr("Tạo"))

    def values(self) -> tuple[tuple[float, float], int, bool]:
        return self.box.size(), self.n.value(), self.where.currentData()


class InsertDialog(PageDialog):
    """Which pages of another file, and where they go."""

    def __init__(self, name: str, count: int, parent: QWidget | None = None, replacing: list[int] | None = None) -> None:
        super().__init__(tr("Thay trang") if replacing else tr("Chèn trang từ tệp"), parent)
        self.form.addRow(tr("Tệp:"), QLabel(tr("{name} ({n} trang)", name=name, n=count)))
        self.where = combo({False: tr("Sau trang hiện tại"), True: tr("Trước trang hiện tại")})
        if replacing:
            self.form.addRow(tr("Trang bị thay:"), QLabel(spec_of(replacing)))
        else:
            self.form.addRow(tr("Vị trí:"), self.where)
        self.add_pages(count, list(range(count)))
        self.finish(tr("Thay") if replacing else tr("Chèn"))

    def values(self) -> tuple[list[int], bool]:
        return self.pages(), self.where.currentData()


class RangeDialog(PageDialog):
    def __init__(self, title: str, count: int, chosen: list[int], parent: QWidget | None = None, option: str = "") -> None:
        super().__init__(title, parent)
        self.add_pages(count, chosen)
        self.option = QCheckBox(option)
        self.option.setChecked(True)
        self.lay.addWidget(self.option)
        self.finish(tr("Tiếp tục"))


class SplitDialog(PageDialog):
    def __init__(self, count: int, parent: QWidget | None = None) -> None:
        super().__init__(tr("Tách tệp"), parent)
        self.total = count
        self.lay.insertWidget(0, QLabel(tr("Tài liệu có {page_count} trang.", page_count=count)))
        self.each = QRadioButton(tr("Tách mỗi trang thành một file"))
        self.every = QRadioButton(tr("Cứ số trang sau thành một file:"))
        self.ranges = QRadioButton(tr("Tách theo khoảng (mỗi khoảng một file):"))
        self.n = QSpinBox()
        self.n.setRange(1, max(1, count))
        self.n.setValue(min(10, count))
        self.spec = QLineEdit()
        self.spec.setPlaceholderText(tr("Ví dụ: 1-3, 5, 8-"))
        self.ranges.setChecked(True)
        self.spec.textEdited.connect(lambda _t: self.ranges.setChecked(True))
        self.n.valueChanged.connect(lambda _v: self.every.setChecked(True))
        for w in (self.each, self.every, self.n, self.ranges, self.spec):
            self.lay.addWidget(w)
        self.finish(tr("Tách..."))

    def groups(self) -> list[list[int]]:
        step = 1 if self.each.isChecked() else self.n.value() if self.every.isChecked() else 0
        if step:
            return [list(range(a, min(a + step, self.total))) for a in range(0, self.total, step)]
        return parse_ranges(self.spec.text(), self.total)

    def check(self) -> None:
        self.groups()


class CropDialog(PageDialog):
    def __init__(self, count: int, chosen: list[int], parent: QWidget | None = None) -> None:
        super().__init__(tr("Cắt trang"), parent)
        self.m = [spin(0, 0, 2000, " mm", 1) for _ in range(4)]
        for text, s in zip((tr("Bỏ bên trái:"), tr("Bỏ phía trên:"), tr("Bỏ bên phải:"), tr("Bỏ phía dưới:")), self.m):
            self.form.addRow(text, s)
        self.undo_crop = QCheckBox(tr("Khôi phục phần đã cắt trước đây"))
        self.undo_crop.toggled.connect(lambda on: [s.setEnabled(not on) for s in self.m])
        self.form.addRow(self.undo_crop)
        self.lay.addWidget(hint(tr("Phần bị cắt chỉ được ẩn đi và có thể khôi phục. Muốn xóa hẳn nội dung, dùng thẻ Bảo vệ, Đánh dấu xóa.")))
        self.add_pages(count, chosen)
        self.finish(tr("Cắt##pages"))

    def margins(self) -> tuple[float, float, float, float]:
        return tuple(s.value() * MM for s in self.m)  # type: ignore[return-value]


class ResizeDialog(PageDialog):
    def __init__(self, count: int, chosen: list[int], size: tuple[float, float], parent: QWidget | None = None) -> None:
        super().__init__(tr("Đổi khổ trang"), parent)
        self.box = PaperBox()
        self.form.addRow(tr("Đang là:"), QLabel(f"{size[0] / MM:.0f} × {size[1] / MM:.0f} mm"))
        self.form.addRow(tr("Khổ mới:"), self.box)
        self.fit = QCheckBox(tr("Co giãn nội dung cho vừa khổ mới"))
        self.fit.setChecked(True)
        self.form.addRow(self.fit)
        self.box.wide.hide()
        self.lay.addWidget(hint(tr("Trang nằm ngang vẫn giữ nằm ngang.")))
        self.add_pages(count, chosen)
        self.finish()

    def size(self) -> tuple[float, float]:  # type: ignore[override]
        return self.box.size()


# -------------------------------------------------------------- layers
class FontRow(QWidget):
    def __init__(self, size: float, color: str = "000000", bold: bool = False) -> None:
        super().__init__()
        h = QHBoxLayout(self)
        h.setContentsMargins(0, 0, 0, 0)
        self.family = QComboBox()
        self.family.setMinimumWidth(150)
        self.family.addItems(fonts.families() or [""])
        self.family.setCurrentText(fonts.default_family())
        self.fs = spin(size, 4, 300, " pt", 1)
        self.bold, self.italic = QCheckBox(tr("Đậm")), QCheckBox(tr("Nghiêng"))
        self.bold.setChecked(bold)
        self.color = ColorButton(color)
        for w in (self.family, self.fs, self.bold, self.italic, self.color):
            h.addWidget(w)

    def style(self) -> TextStyle:  # type: ignore[override]
        return TextStyle(family=self.family.currentText(), size=self.fs.value(), bold=self.bold.isChecked(), italic=self.italic.isChecked(), color=self.color.rgb or "000000", pad=0)


class _Texts(PageDialog):
    """Shared by page numbers and header / footer."""

    def tail(self, count: int, chosen: list[int], size: float) -> None:
        self.font_row = FontRow(size)
        self.form.addRow(tr("Phông chữ:"), self.font_row)
        self.start = QSpinBox()
        self.start.setRange(0, 100000)
        self.start.setValue(1)
        self.form.addRow(tr("Số bắt đầu:"), self.start)
        self.mx, self.my = spin(12, 0, 200, " mm", 1), spin(9, 0, 200, " mm", 1)
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        for x in (QLabel(tr("ngang")), self.mx, QLabel(tr("dọc")), self.my):
            h.addWidget(x)
        h.addStretch(1)
        self.form.addRow(tr("Cách mép:"), w)
        self.fresh = QCheckBox(tr("Thay phần cùng loại đã thêm trước đây"))
        self.fresh.setChecked(True)
        self.form.addRow(self.fresh)
        self.add_pages(count, chosen)
        self.finish(tr("Thêm"))

    def style(self) -> TextStyle:  # type: ignore[override]
        return self.font_row.style()

    def first(self) -> int:
        return self.start.value()

    def margin(self) -> tuple[float, float]:
        return self.mx.value() * MM, self.my.value() * MM


class NumbersDialog(_Texts):
    FORMS = ("{n}", "{n} / {total}", tr("Trang {n}"), tr("Trang {n} / {total}"), "- {n} -")

    def __init__(self, count: int, _chosen: list[int], parent: QWidget | None = None) -> None:
        super().__init__(tr("Đánh số trang"), parent)
        self.pattern = QComboBox()
        self.pattern.setEditable(True)
        self.pattern.addItems(list(self.FORMS))
        self.pos = combo(POSITIONS, "bc")
        self.form.addRow(tr("Kiểu:"), self.pattern)
        self.form.addRow(tr("Vị trí:"), self.pos)
        self.tail(count, list(range(count)), 11)

    def texts(self) -> dict[str, str]:
        return {self.pos.currentData(): self.pattern.currentText()}

    def check(self) -> None:
        super().check()
        if "{n}" not in self.pattern.currentText():
            raise PdfError(tr("Kiểu số phải có {n}", n="{n}"))


class HeaderDialog(_Texts):
    def __init__(self, count: int, _chosen: list[int], parent: QWidget | None = None) -> None:
        super().__init__(tr("Đầu và chân trang"), parent)
        self.edits = {}
        for k, text in POSITIONS.items():
            self.edits[k] = QLineEdit()
            self.form.addRow(text + ":", self.edits[k])
        self.lay.addWidget(hint(tr("Có thể dùng: {n} số trang, {total} tổng số trang, {date} ngày hôm nay, {file} tên tệp", n="{n}", total="{total}", date="{date}", file="{file}")))
        self.tail(count, list(range(count)), 10)

    def texts(self) -> dict[str, str]:
        return {k: e.text() for k, e in self.edits.items() if e.text().strip()}

    def check(self) -> None:
        super().check()
        if not self.texts():
            raise PdfError(tr("Hãy nhập ít nhất một ô"))


class PictureRow(QWidget):
    def __init__(self) -> None:
        super().__init__()
        h = QHBoxLayout(self)
        h.setContentsMargins(0, 0, 0, 0)
        self.path = QLineEdit()
        b = QPushButton(tr("Chọn..."))
        b.clicked.connect(self._pick)
        h.addWidget(self.path, 1)
        h.addWidget(b)

    def _pick(self) -> None:
        p = QFileDialog.getOpenFileName(self, tr("Chọn hình ảnh"), "", tr("Hình ảnh") + f" ({convert_in.pattern(convert_in.IMAGES)})")[0]
        if p:
            self.path.setText(p)

    def data(self) -> bytes | None:
        if not self.path.text().strip():
            return None
        from minioffice.modules.pdf.textbox import image_page

        try:
            raw = Path(self.path.text().strip()).read_bytes()
            image_page(raw)
        except Exception as exc:  # noqa: BLE001 - not a picture
            raise PdfError(tr("Không đọc được hình ảnh: {exc}", exc=exc)) from exc
        return raw


def percent(value: int) -> tuple[QWidget, QSlider]:
    w = QWidget()
    h = QHBoxLayout(w)
    h.setContentsMargins(0, 0, 0, 0)
    s = QSlider(Qt.Orientation.Horizontal)
    s.setRange(5, 100)
    lab = QLabel()
    lab.setMinimumWidth(40)
    s.valueChanged.connect(lambda v: lab.setText(f"{v}%"))
    s.setValue(value)
    h.addWidget(s, 1)
    h.addWidget(lab)
    return w, s


class WatermarkDialog(PageDialog):
    def __init__(self, count: int, _chosen: list[int], parent: QWidget | None = None) -> None:
        super().__init__(tr("Hình mờ"), parent)
        self.text = QComboBox()
        self.text.setEditable(True)
        self.text.addItems([tr("BẢN NHÁP"), tr("TUYỆT MẬT"), tr("KHÔNG SAO CHÉP"), tr("BẢN SAO")])
        self.picture = PictureRow()
        self.font_row = FontRow(60, "808080", True)
        self.font_row.fs.hide()
        self.angle = spin(45, -180, 180, "°")
        self.scale = spin(60, 5, 100, "%")
        box, self.opacity = percent(25)
        self.under = QCheckBox(tr("Đặt dưới nội dung trang"))
        self.fresh = QCheckBox(tr("Thay phần cùng loại đã thêm trước đây"))
        self.fresh.setChecked(True)
        self.form.addRow(tr("Chữ:"), self.text)
        self.form.addRow(tr("Phông chữ:"), self.font_row)
        self.form.addRow(tr("Hoặc hình ảnh:"), self.picture)
        self.form.addRow(tr("Góc nghiêng:"), self.angle)
        self.form.addRow(tr("Cỡ so với trang:"), self.scale)
        self.form.addRow(tr("Độ đậm:"), box)
        self.form.addRow(self.under)
        self.form.addRow(self.fresh)
        self.add_pages(count, list(range(count)))
        self.finish(tr("Thêm"))

    def values(self) -> dict[str, Any]:
        return {"text": self.text.currentText(), "style": self.font_row.style(), "image": self.picture.data(), "angle": self.angle.value(), "scale": self.scale.value() / 100,
                "opacity": self.opacity.value() / 100, "under": self.under.isChecked()}

    def check(self) -> None:
        super().check()
        if not self.picture.data() and not self.text.currentText().strip():
            raise PdfError(tr("Hãy nhập chữ hoặc chọn hình ảnh"))


class BackgroundDialog(PageDialog):
    def __init__(self, count: int, _chosen: list[int], parent: QWidget | None = None) -> None:
        super().__init__(tr("Nền trang"), parent)
        self.color = ColorButton("FFF8E1")
        self.picture = PictureRow()
        box, self.opacity = percent(100)
        self.fresh = QCheckBox()               # a new background always takes the place of the old one
        self.form.addRow(tr("Màu:"), self.color)
        self.form.addRow(tr("Hoặc hình ảnh:"), self.picture)
        self.form.addRow(tr("Độ đậm:"), box)
        self.lay.addWidget(hint(tr("Nền nằm dưới nội dung. Trang quét là một tấm ảnh kín nên sẽ che nền.")))
        self.add_pages(count, list(range(count)))
        self.finish(tr("Thêm"))

    def values(self) -> dict[str, Any]:
        return {"color": self.color.rgb or "FFFFFF", "image": self.picture.data(), "opacity": self.opacity.value() / 100}

    def check(self) -> None:
        super().check()
        self.picture.data()


class LayersDialog(PageDialog):
    def __init__(self, count: int, chosen: list[int], parent: QWidget | None = None) -> None:
        super().__init__(tr("Gỡ lớp đã thêm"), parent)
        self.boxes = {k: QCheckBox(t) for k, t in (("number", tr("Số trang")), ("header", tr("Đầu và chân trang")), ("watermark", tr("Hình mờ")), ("background", tr("Nền trang")))}
        for b in self.boxes.values():
            b.setChecked(True)
            self.form.addRow(b)
        self.lay.addWidget(hint(tr("Chỉ gỡ được những gì MiniPDF đã thêm, không gỡ hình mờ có sẵn của tài liệu gốc.")))
        self.add_pages(count, chosen)
        self.finish(tr("Gỡ"))

    def tags(self) -> set[str]:
        return {k for k, b in self.boxes.items() if b.isChecked()}


# --------------------------------------------------------------- lists
class ReorderDialog(PageDialog):
    """All pages as small pictures; drag them, or use the buttons."""

    def __init__(self, tab: Any) -> None:
        super().__init__(tr("Sắp xếp trang"), tab)
        self.resize(760, 560)
        self.list = QListWidget()
        self.list.setViewMode(QListWidget.ViewMode.IconMode)
        self.list.setIconSize(QSize(110, 140))
        self.list.setGridSize(QSize(130, 172))
        self.list.setResizeMode(QListWidget.ResizeMode.Adjust)
        self.list.setMovement(QListWidget.Movement.Snap)
        self.list.setDragDropMode(QAbstractItemView.DragDropMode.InternalMove)
        self.list.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        for i in range(tab.pdf.page_count):
            it = QListWidgetItem(tab.nav.thumb(i, tab.pdf.page_count <= 200), str(i + 1))
            it.setData(Qt.ItemDataRole.UserRole, i)
            self.list.addItem(it)
        self.lay.addWidget(hint(tr("Kéo trang tới chỗ mới, hoặc dùng các nút bên dưới.")))
        self.lay.addWidget(self.list, 1)
        row = QHBoxLayout()
        for text, fn in ((tr("Lên trước"), lambda: self.shift(-1)), (tr("Ra sau"), lambda: self.shift(1)), (tr("Đảo ngược"), self.reverse)):
            b = QPushButton(text)
            b.clicked.connect(fn)
            row.addWidget(b)
        row.addStretch(1)
        self.lay.addLayout(row)
        self.finish()

    def shift(self, d: int) -> None:
        rows = sorted(self.list.row(x) for x in self.list.selectedItems())
        if not rows or rows[0] + d < 0 or rows[-1] + d >= self.list.count():
            return
        for r in rows if d < 0 else reversed(rows):
            it = self.list.takeItem(r)
            self.list.insertItem(r + d, it)
            it.setSelected(True)

    def reverse(self) -> None:
        for i in range(self.list.count()):
            self.list.insertItem(i, self.list.takeItem(self.list.count() - 1))

    def order(self) -> list[int]:
        return [self.list.item(i).data(Qt.ItemDataRole.UserRole) for i in range(self.list.count())]


class FileList(QWidget):
    """Files in an order that can be changed."""

    def __init__(self, files: list[Path], kinds: set[str]) -> None:
        super().__init__()
        self.kinds = kinds
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        self.list = QListWidget()
        self.list.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.list.setDragDropMode(QAbstractItemView.DragDropMode.InternalMove)
        v.addWidget(self.list)
        row = QHBoxLayout()
        for text, fn in ((tr("Thêm file..."), self._ask), (tr("Bỏ##list"), self._remove), (tr("Lên"), lambda: self._move(-1)), (tr("Xuống"), lambda: self._move(1))):
            b = QPushButton(text)
            b.clicked.connect(fn)
            row.addWidget(b)
        v.addLayout(row)
        self.add(files)

    def add(self, files: list[Path]) -> None:
        for p in files:
            it = QListWidgetItem(p.name)
            it.setToolTip(str(p))
            it.setData(Qt.ItemDataRole.UserRole, str(p))
            self.list.addItem(it)

    def _ask(self) -> None:
        self.add([Path(p) for p in QFileDialog.getOpenFileNames(self, tr("Chọn tệp"), "", tr("Tệp hỗ trợ") + f" ({convert_in.pattern(self.kinds)})")[0]])

    def _remove(self) -> None:
        for it in self.list.selectedItems():
            self.list.takeItem(self.list.row(it))

    def _move(self, d: int) -> None:
        r = self.list.currentRow()
        if r >= 0 and 0 <= r + d < self.list.count():
            self.list.insertItem(r + d, self.list.takeItem(r))
            self.list.setCurrentRow(r + d)

    def files(self) -> list[Path]:
        return [Path(self.list.item(i).data(Qt.ItemDataRole.UserRole)) for i in range(self.list.count())]


class CombineDialog(PageDialog):
    def __init__(self, files: list[Path], parent: QWidget | None = None) -> None:
        super().__init__(tr("Ghép tệp"), parent)
        self.resize(540, 420)
        self.box = FileList(files, convert_in.ALL)
        self.marks = QCheckBox(tr("Thêm dấu trang cho từng tệp"))
        self.marks.setChecked(True)
        self.lay.addWidget(QLabel(tr("Các file sẽ được ghép theo thứ tự dưới đây:")))
        self.lay.addWidget(self.box, 1)
        self.lay.addWidget(self.marks)
        self.lay.addWidget(hint(tr("Nhận PDF, hình ảnh, Word, Excel và PowerPoint. Kết quả mở thành tài liệu mới, tệp gốc giữ nguyên.")))
        self.finish(tr("Ghép..."))

    def files(self) -> list[Path]:
        return self.box.files()

    def check(self) -> None:
        if len(self.files()) < 2:
            raise PdfError(tr("Cần ít nhất 2 tệp để ghép"))


class FromImagesDialog(PageDialog):
    def __init__(self, files: list[Path], parent: QWidget | None = None) -> None:
        super().__init__(tr("Tạo PDF từ hình ảnh"), parent)
        self.box = FileList(files, convert_in.IMAGES)
        self.lay.insertWidget(0, self.box, 1)
        self.paper = combo({"": tr("Bằng cỡ ảnh"), **{k: k for k in PAPERS}}, "A4")
        self.margin = spin(10, 0, 80, " mm")
        self.form.addRow(tr("Khổ trang:"), self.paper)
        self.form.addRow(tr("Lề:"), self.margin)
        self.finish(tr("Tạo"))

    def files(self) -> list[Path]:
        return self.box.files()

    def values(self) -> tuple[tuple[float, float] | None, float]:
        k = self.paper.currentData()
        return (PAPERS[k], self.margin.value() * MM) if k else (None, 0)

    def check(self) -> None:
        if not self.files():
            raise PdfError(tr("Không có hình ảnh nào"))


class ImagesDialog(PageDialog):
    def __init__(self, count: int, chosen: list[int], parent: QWidget | None = None) -> None:
        super().__init__(tr("Xuất trang thành ảnh"), parent)
        self.ext = combo({"png": "PNG", "jpg": "JPEG"})
        self.dpi = combo({96: "96 dpi", 150: "150 dpi", 200: "200 dpi", 300: "300 dpi", 600: "600 dpi"}, 150)
        self.form.addRow(tr("Định dạng:"), self.ext)
        self.form.addRow(tr("Độ phân giải:"), self.dpi)
        self.add_pages(count, chosen)
        self.finish(tr("Xuất..."))

    def values(self) -> tuple[str, int]:
        return self.ext.currentData(), self.dpi.currentData()


class OcrDialog(PageDialog):
    def __init__(self, count: int, chosen: list[int], langs: list[str], scans: bool, parent: QWidget | None = None) -> None:
        super().__init__(tr("Nhận dạng chữ (OCR)"), parent)
        use = set(engines.setting("ocr_lang", "vie+eng").split("+"))
        self.boxes = {}
        for k in langs:
            self.boxes[k] = QCheckBox(ocr.LANGUAGES.get(k, k))
            self.boxes[k].setChecked(k in use or len(langs) == 1)
            self.form.addRow(self.boxes[k])
        if "vie" not in langs:
            self.lay.addWidget(hint(tr("Máy chưa có dữ liệu tiếng Việt của Tesseract; hãy cài thêm để đọc đúng dấu.")))
        self.skip = QCheckBox(tr("Bỏ qua trang đã có chữ"))
        self.skip.setChecked(True)
        self.lay.addWidget(self.skip)
        self.lay.addWidget(hint(tr("Đã chọn sẵn {n} trang quét.", n=len(chosen)) if scans else tr("Không thấy trang quét nào; các trang có vẻ đã có chữ.")))
        self.add_pages(count, chosen)
        self.finish(tr("Nhận dạng"))

    def language(self) -> str:
        return "+".join(k for k, b in self.boxes.items() if b.isChecked())

    def check(self) -> None:
        super().check()
        if not self.language():
            raise PdfError(tr("Hãy chọn ngôn ngữ"))
        engines.put_setting("ocr_lang", self.language())


class CompressDialog(PageDialog):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(tr("Nén PDF"), parent)
        self.kind = combo({k: v[0] for k, v in security.LEVELS.items()}, "medium")
        self.form.addRow(tr("Mức nén:"), self.kind)
        self.lay.addWidget(hint(tr("Tài liệu đang mở giữ nguyên, bản nén lưu thành tệp mới. Chữ và nét vẽ không giảm chất lượng, chỉ hình ảnh.")))
        self.finish(tr("Nén..."))

    def level(self) -> str:
        return self.kind.currentData()
