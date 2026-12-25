"""Picture tools of MiniWriter: crop, ratio/oval crop, picture settings (size, alternative text)."""
from __future__ import annotations

from PySide6.QtCore import QPointF, QRect, QRectF, QSize, Qt, Signal
from PySide6.QtGui import QColor, QImage, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from minioffice.i18n import tr

RATIOS = {"free": (tr("Tự do"), None), "1:1": ("1:1", 1.0), "4:3": ("4:3", 4 / 3), "3:2": ("3:2", 3 / 2),
          "16:9": ("16:9", 16 / 9), "3:4": ("3:4", 3 / 4), "9:16": ("9:16", 9 / 16)}


def ratio_rect(w: int, h: int, ratio: float) -> QRect:
    """The largest centred rectangle of aspect *ratio* (width / height) inside a w×h picture."""
    if w / h > ratio:
        nw = max(1, round(h * ratio))
        return QRect((w - nw) // 2, 0, nw, h)
    nh = max(1, round(w / ratio))
    return QRect(0, (h - nh) // 2, w, nh)


def crop(img: QImage, rect: QRect) -> QImage:
    rect = rect.intersected(img.rect())
    if rect.isEmpty():
        raise ValueError(tr("Vùng cắt trống"))
    return img.copy(rect)


def crop_ellipse(img: QImage) -> QImage:
    """The picture inside an oval (transparent corners, saved as PNG)."""
    out = QImage(img.size(), QImage.Format.Format_ARGB32_Premultiplied)
    out.fill(Qt.GlobalColor.transparent)
    p = QPainter(out)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    path = QPainterPath()
    path.addEllipse(QRectF(out.rect()))
    p.setClipPath(path)
    p.drawImage(0, 0, img)
    p.end()
    return out


class CropCanvas(QWidget):
    """Shows the picture and lets the user drag the crop rectangle (picture pixel coordinates)."""

    changed = Signal()
    HANDLE = 7

    def __init__(self, img: QImage, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.img = img
        self.sel = QRect(img.rect())
        self.ratio: float | None = None
        self._drag: tuple[str, QPointF, QRect] | None = None
        self.setMinimumSize(420, 300)
        self.setMouseTracking(True)

    # geometry
    def _view(self) -> tuple[QRectF, float]:
        s = min((self.width() - 20) / self.img.width(), (self.height() - 20) / self.img.height())
        w, h = self.img.width() * s, self.img.height() * s
        return QRectF((self.width() - w) / 2, (self.height() - h) / 2, w, h), s

    def _to_screen(self, r: QRect) -> QRectF:
        view, s = self._view()
        return QRectF(view.x() + r.x() * s, view.y() + r.y() * s, r.width() * s, r.height() * s)

    def _to_img(self, pt: QPointF) -> QPointF:
        view, s = self._view()
        return QPointF((pt.x() - view.x()) / s, (pt.y() - view.y()) / s)

    def set_selection(self, r: QRect) -> None:
        r = r.normalized().intersected(self.img.rect())
        if r.width() >= 1 and r.height() >= 1:
            self.sel = r
            self.update()
            self.changed.emit()

    def set_ratio(self, ratio: float | None) -> None:
        self.ratio = ratio
        if ratio:
            base = ratio_rect(self.sel.width(), self.sel.height(), ratio)
            self.set_selection(base.translated(self.sel.topLeft()))

    # painting
    def paintEvent(self, _e) -> None:  # noqa: N802 - Qt API
        p = QPainter(self)
        p.fillRect(self.rect(), QColor("#2B2F36"))
        view, _s = self._view()
        p.drawImage(view, self.img)
        sel = self._to_screen(self.sel)
        shade = QPainterPath()
        shade.addRect(view)
        hole = QPainterPath()
        hole.addRect(sel)
        p.fillPath(shade.subtracted(hole), QColor(0, 0, 0, 130))
        p.setPen(QPen(QColor("#FFFFFF"), 1.5, Qt.PenStyle.DashLine))
        p.drawRect(sel)
        p.setPen(QPen(QColor("#FFFFFF"), 0.6))
        for k in (1, 2):
            x = sel.x() + sel.width() * k / 3
            y = sel.y() + sel.height() * k / 3
            p.drawLine(QPointF(x, sel.top()), QPointF(x, sel.bottom()))
            p.drawLine(QPointF(sel.left(), y), QPointF(sel.right(), y))
        p.setBrush(QColor("#FFFFFF"))
        p.setPen(QPen(QColor("#1F2937"), 1))
        for c in self._corners(sel).values():
            p.drawRect(QRectF(c.x() - self.HANDLE / 2, c.y() - self.HANDLE / 2, self.HANDLE, self.HANDLE))
        p.end()

    @staticmethod
    def _corners(r: QRectF) -> dict[str, QPointF]:
        return {"tl": r.topLeft(), "tr": r.topRight(), "bl": r.bottomLeft(), "br": r.bottomRight()}

    # mouse
    def _hit(self, pos: QPointF) -> str:
        sel = self._to_screen(self.sel)
        for k, c in self._corners(sel).items():
            if abs(pos.x() - c.x()) <= self.HANDLE and abs(pos.y() - c.y()) <= self.HANDLE:
                return k
        return "move" if sel.contains(pos) else "new"

    def mousePressEvent(self, e) -> None:  # noqa: N802 - Qt API
        if e.button() == Qt.MouseButton.LeftButton:
            self._drag = (self._hit(e.position()), self._to_img(e.position()), QRect(self.sel))

    def mouseMoveEvent(self, e) -> None:  # noqa: N802 - Qt API
        if self._drag is None:
            hit = self._hit(e.position())
            self.setCursor({"tl": Qt.CursorShape.SizeFDiagCursor, "br": Qt.CursorShape.SizeFDiagCursor,
                            "tr": Qt.CursorShape.SizeBDiagCursor, "bl": Qt.CursorShape.SizeBDiagCursor,
                            "move": Qt.CursorShape.SizeAllCursor}.get(hit, Qt.CursorShape.CrossCursor))
            return
        mode, start, orig = self._drag
        pt = self._to_img(e.position())
        if mode == "move":
            r = QRect(orig)
            dx, dy = round(pt.x() - start.x()), round(pt.y() - start.y())
            r.moveTo(max(0, min(self.img.width() - r.width(), orig.x() + dx)),
                     max(0, min(self.img.height() - r.height(), orig.y() + dy)))
            self.set_selection(r)
            return
        if mode == "new":
            anchor = start
        else:  # resize from the opposite corner
            anchor = QPointF({"tl": orig.right() + 1, "bl": orig.right() + 1}.get(mode, orig.left()),
                             {"tl": orig.bottom() + 1, "tr": orig.bottom() + 1}.get(mode, orig.top()))
        x0, y0 = anchor.x(), anchor.y()
        x1 = max(0.0, min(float(self.img.width()), pt.x()))
        y1 = max(0.0, min(float(self.img.height()), pt.y()))
        if self.ratio:
            w = abs(x1 - x0)
            h = w / self.ratio
            y1 = y0 + (h if y1 >= y0 else -h)
        r = QRectF(QPointF(x0, y0), QPointF(x1, y1)).normalized().toRect()
        if r.width() >= 4 and r.height() >= 4:
            self.set_selection(r)

    def mouseReleaseEvent(self, _e) -> None:  # noqa: N802 - Qt API
        self._drag = None


class CropDialog(QDialog):
    def __init__(self, img: QImage, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Cắt ảnh"))
        self.resize(720, 520)
        lay = QVBoxLayout(self)
        self.canvas = CropCanvas(img)
        lay.addWidget(self.canvas, 1)
        row = QHBoxLayout()
        row.addWidget(QLabel(tr("Tỷ lệ:")))
        self.ratio = QComboBox()
        for k, (label, _v) in RATIOS.items():
            self.ratio.addItem(label, k)
        self.ratio.currentIndexChanged.connect(lambda _i: self.canvas.set_ratio(RATIOS[self.ratio.currentData()][1]))
        row.addWidget(self.ratio)
        self.spins = []
        for label in (tr("Trái"), tr("Trên"), tr("Rộng"), tr("Cao")):
            row.addWidget(QLabel(label))
            s = QSpinBox()
            s.setRange(0, max(img.width(), img.height()))
            s.setSuffix(" px")
            s.valueChanged.connect(self._from_spins)
            row.addWidget(s)
            self.spins.append(s)
        reset = QPushButton(tr("Đặt lại"))
        reset.clicked.connect(lambda: (self.ratio.setCurrentIndex(0), self.canvas.set_selection(img.rect())))
        row.addWidget(reset)
        lay.addLayout(row)
        hint = QLabel(tr("Kéo để chọn vùng giữ lại; kéo góc để đổi kích thước, kéo bên trong để di chuyển. "
                         "Ảnh gốc trong tài liệu được thay bằng phần đã cắt (Ctrl+Z để hoàn tác)."))
        hint.setObjectName("Muted")
        hint.setWordWrap(True)
        lay.addWidget(hint)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self.canvas.changed.connect(self._to_spins)
        self._to_spins()

    def _to_spins(self) -> None:
        r = self.canvas.sel
        for s, v in zip(self.spins, (r.x(), r.y(), r.width(), r.height())):
            s.blockSignals(True)
            s.setValue(v)
            s.blockSignals(False)

    def _from_spins(self) -> None:
        x, y, w, h = (s.value() for s in self.spins)
        self.canvas.set_selection(QRect(x, y, max(1, w), max(1, h)))

    def rect(self) -> QRect:  # noqa: D401 - the chosen crop rectangle
        return QRect(self.canvas.sel)


class ImageSettingsDialog(QDialog):
    """Picture advanced settings: size (keep ratio, actual size) and alternative text."""

    def __init__(self, width: float, height: float, natural: QSize, title: str, descr: str, *,
                 alt_descr: bool = True, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Cài đặt nâng cao của hình ảnh"))
        self.natural = natural
        lay = QVBoxLayout(self)
        tabs = QTabWidget()
        lay.addWidget(tabs)
        size_page = QWidget()
        form = QFormLayout(size_page)
        self.w, self.h = QSpinBox(), QSpinBox()
        for s, v in ((self.w, width), (self.h, height)):
            s.setRange(4, 6000)
            s.setSuffix(" px")
            s.setValue(round(v))
        self.keep = QCheckBox(tr("Giữ tỷ lệ"))
        self.keep.setChecked(True)
        self._ratio = (height / width) if width else 1.0
        self.w.valueChanged.connect(self._w_changed)
        self.h.valueChanged.connect(self._h_changed)
        form.addRow(tr("Rộng:"), self.w)
        form.addRow(tr("Cao:"), self.h)
        form.addRow(self.keep)
        actual = QPushButton(tr("Kích thước thực ({w} × {h} px)", w=natural.width(), h=natural.height()))
        actual.clicked.connect(self.actual_size)
        form.addRow(actual)
        wrap = QLabel(tr("Kiểu ngắt dòng: Cùng dòng chữ. MiniWriter hiện chỉ đặt ảnh cùng dòng chữ; ảnh nổi trong "
                         "file Word được giữ nguyên vị trí khi lưu."))
        wrap.setObjectName("Muted")
        wrap.setWordWrap(True)
        form.addRow(wrap)
        tabs.addTab(size_page, tr("Kích thước"))
        alt_page = QWidget()
        alt = QFormLayout(alt_page)
        self.title = QLineEdit(title)
        alt.addRow(tr("Tiêu đề:"), self.title)
        self.descr = QPlainTextEdit(descr)
        self.descr.setFixedHeight(90)
        self.descr.setEnabled(alt_descr)
        if not alt_descr:
            self.descr.setPlaceholderText(tr("Mô tả của hình vẽ MiniOffice dùng để lưu cài đặt, không sửa ở đây."))
        alt.addRow(tr("Mô tả:"), self.descr)
        note = QLabel(tr("Văn bản thay thế giúp trình đọc màn hình mô tả ảnh; được lưu vào DOCX."))
        note.setObjectName("Muted")
        note.setWordWrap(True)
        alt.addRow(note)
        tabs.addTab(alt_page, tr("Văn bản thay thế"))
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def _w_changed(self, v: int) -> None:
        if self.keep.isChecked():
            self.h.blockSignals(True)
            self.h.setValue(max(4, round(v * self._ratio)))
            self.h.blockSignals(False)

    def _h_changed(self, v: int) -> None:
        if self.keep.isChecked() and self._ratio:
            self.w.blockSignals(True)
            self.w.setValue(max(4, round(v / self._ratio)))
            self.w.blockSignals(False)

    def actual_size(self) -> None:
        self._ratio = self.natural.height() / max(1, self.natural.width())
        self.w.blockSignals(True)
        self.h.blockSignals(True)
        self.w.setValue(self.natural.width())
        self.h.setValue(self.natural.height())
        self.w.blockSignals(False)
        self.h.blockSignals(False)

    def values(self) -> tuple[int, int, str, str]:
        return self.w.value(), self.h.value(), self.title.text().strip(), self.descr.toPlainText().strip()
