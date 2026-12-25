"""Picture Format effects of MiniWriter: corrections, colour, artistic effects, transparency, background removal,
picture styles (frame, rounded / oval shape, soft edges, border, shadow, reflection, glow) and compression.

The effects are kept as a small settings dict (``fx``) next to the untouched source picture, and the picture
shown, printed and saved is rendered from the two.  So every effect can be changed or reset later
("Reset Picture") and other programs show exactly what MiniWriter shows."""
from __future__ import annotations

from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QRectF, Qt
from PySide6.QtGui import QColor, QImage, QPainter, QPainterPath, QPen, QPixmap
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QRadioButton,
    QSlider,
    QVBoxLayout,
    QWidget,
)

from minioffice.i18n import tr

DEFAULTS = {"brightness": 0, "contrast": 0, "sharpen": 0, "saturation": 100, "temperature": 0, "recolor": "none",
            "artistic": "none", "transparency": 0, "bg_remove": 0,
            "frame": 0.0, "frame_color": "#FFFFFF", "round": 0.0, "oval": False, "soft": 0.0,
            "border": 0.0, "border_color": "#000000", "border_dash": "solid",
            "shadow": "none", "reflection": 0.0, "glow": 0.0, "glow_color": "#F5B342"}

MAX_SIDE = 2400          # larger pictures are rendered at this size (keeps editing responsive)


# ------------------------------------------------------------------ labels
def recolor_labels() -> dict[str, str]:
    return {"none": tr("Không đổi màu"), "gray": tr("Thang xám"), "sepia": tr("Nâu cổ điển (sepia)"),
            "washout": tr("Mờ nhạt (washout)"), "bw": tr("Đen trắng 50%"), "tint:#2F5597": tr("Ánh xanh dương"),
            "tint:#C55A11": tr("Ánh cam"), "tint:#548235": tr("Ánh xanh lá"), "tint:#7030A0": tr("Ánh tím")}


def artistic_labels() -> dict[str, str]:
    return {"none": tr("Không"), "blur": tr("Làm mờ"), "pencil": tr("Phác thảo bút chì"),
            "line": tr("Nét vẽ"), "emboss": tr("Chạm nổi"), "posterize": tr("Áp phích"), "mosaic": tr("Khảm ô vuông"),
            "glow_edges": tr("Viền phát sáng"), "paint": tr("Nét cọ"), "grain": tr("Hạt phim")}


def shadow_labels() -> dict[str, str]:
    return {"none": tr("Không bóng"), "outer_br": tr("Bóng ngoài, dưới phải"), "outer_b": tr("Bóng ngoài, phía dưới"),
            "outer_bl": tr("Bóng ngoài, dưới trái"), "center": tr("Bóng quanh ảnh"), "soft": tr("Bóng mềm rộng")}


STYLE_KEYS = ("frame", "frame_color", "round", "oval", "soft", "border", "border_color", "border_dash", "shadow",
              "reflection", "glow", "glow_color")


def clean(fx: dict | None) -> dict:
    """Only the settings that differ from the defaults (what is stored)."""
    return {k: v for k, v in (fx or {}).items() if k in DEFAULTS and v != DEFAULTS[k]}


def get(fx: dict | None, key: str):
    return (fx or {}).get(key, DEFAULTS[key])


# ------------------------------------------------------------------ QImage <-> Pillow
def to_pil(img: QImage):
    from PIL import Image

    img = img.convertToFormat(QImage.Format.Format_RGBA8888)
    w, h = img.width(), img.height()
    data = bytes(img.constBits())[: img.bytesPerLine() * h]
    return Image.frombuffer("RGBA", (w, h), data, "raw", "RGBA", img.bytesPerLine(), 1).copy()


def from_pil(pil) -> QImage:
    pil = pil.convert("RGBA")
    data = pil.tobytes("raw", "RGBA")
    return QImage(data, pil.width, pil.height, 4 * pil.width, QImage.Format.Format_RGBA8888).copy()


def png_bytes(img: QImage) -> bytes:
    ba = QByteArray()
    buf = QBuffer(ba)
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    img.save(buf, "PNG")
    buf.close()
    return bytes(ba)


def jpeg_bytes(img: QImage, quality: int = 88) -> bytes:
    ba = QByteArray()
    buf = QBuffer(ba)
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    img.convertToFormat(QImage.Format.Format_RGB32).save(buf, "JPEG", quality)
    buf.close()
    return bytes(ba)


# ------------------------------------------------------------------ pixel effects
def _remove_background(pil, tol: int):
    """Make the area connected to the picture's edges that has the edge colour transparent.
    Pillow's flood fill runs in Python, so it works on a copy of at most 640 px and the mask is scaled back."""
    from PIL import Image, ImageChops, ImageDraw

    full = pil.size
    work = pil.convert("RGB")
    k = max(full) / 640.0
    if k > 1:
        work = work.resize((max(1, round(full[0] / k)), max(1, round(full[1] / k))), Image.Resampling.BOX)
    w, h = work.size
    marker = (1, 254, 3)
    seeds = [(0, 0), (w - 1, 0), (0, h - 1), (w - 1, h - 1), (w // 2, 0), (w // 2, h - 1), (0, h // 2),
             (w - 1, h // 2)]
    for seed in seeds:
        if work.getpixel(seed) != marker:
            ImageDraw.floodfill(work, seed, marker, thresh=tol)
    diff = ImageChops.difference(work, Image.new("RGB", work.size, marker))
    r, g, b = diff.split()
    keep = ImageChops.lighter(ImageChops.lighter(r, g), b).point(lambda v: 0 if v == 0 else 255)
    if keep.size != full:
        keep = keep.resize(full, Image.Resampling.BILINEAR)
    alpha = ImageChops.multiply(pil.getchannel("A"), keep)
    out = pil.copy()
    out.putalpha(alpha)
    return out


def _pixel_effects(pil, fx: dict):
    from PIL import Image, ImageChops, ImageEnhance, ImageFilter, ImageOps

    if get(fx, "bg_remove"):
        pil = _remove_background(pil, int(get(fx, "bg_remove")))
    alpha = pil.getchannel("A")
    rgb = pil.convert("RGB")
    s = get(fx, "sharpen")
    if s > 0:
        rgb = ImageEnhance.Sharpness(rgb).enhance(1 + s / 25)
    elif s < 0:
        rgb = rgb.filter(ImageFilter.GaussianBlur(-s / 20 * max(1, max(rgb.size) / 600)))
    b = get(fx, "brightness")
    if b:
        rgb = ImageEnhance.Brightness(rgb).enhance(max(0.0, 1 + b / 100))
    c = get(fx, "contrast")
    if c:
        rgb = ImageEnhance.Contrast(rgb).enhance(max(0.0, 1 + c / 100))
    sat = get(fx, "saturation")
    if sat != 100:
        rgb = ImageEnhance.Color(rgb).enhance(max(0.0, sat / 100))
    t = get(fx, "temperature")
    if t:
        r, g, bl = rgb.split()
        k = t / 250
        r = r.point(lambda v: max(0, min(255, int(v * (1 + k)))))
        bl = bl.point(lambda v: max(0, min(255, int(v * (1 - k)))))
        rgb = Image.merge("RGB", (r, g, bl))
    rc = get(fx, "recolor")
    if rc != "none":
        gray = ImageOps.grayscale(rgb)
        if rc == "gray":
            rgb = gray.convert("RGB")
        elif rc == "sepia":
            rgb = ImageOps.colorize(gray, "#2B1B0E", "#F7EBD3")
        elif rc == "washout":
            rgb = Image.blend(ImageEnhance.Contrast(rgb).enhance(0.45), Image.new("RGB", rgb.size, "white"), 0.55)
        elif rc == "bw":
            rgb = gray.point(lambda v: 255 if v >= 128 else 0).convert("RGB")
        elif rc.startswith("tint:"):
            col = QColor(rc[5:])
            dark = col.darker(260).name()
            light = col.lighter(190).name()
            rgb = ImageOps.colorize(gray, dark, light)
    art = get(fx, "artistic")
    if art != "none":
        size = max(rgb.size)
        unit = max(1.0, size / 500)
        if art == "blur":
            rgb = rgb.filter(ImageFilter.GaussianBlur(3 * unit))
        elif art == "pencil":
            from PIL import ImageMath

            gray = ImageOps.grayscale(rgb)
            blur = ImageOps.invert(gray).filter(ImageFilter.GaussianBlur(4 * unit))
            fn = getattr(ImageMath, "lambda_eval", None)
            if fn is not None:    # colour dodge: gray / (1 - blurred inverse)
                dodge = fn(lambda a: a["min"](a["g"] * 256 / (256 - a["b"]), 255), g=gray, b=blur)
                rgb = ImageOps.autocontrast(dodge.convert("L")).convert("RGB")
            else:
                rgb = gray.filter(ImageFilter.CONTOUR).convert("RGB")
        elif art == "line":
            gray = ImageOps.grayscale(rgb).filter(ImageFilter.SMOOTH_MORE)
            rgb = ImageOps.invert(gray.filter(ImageFilter.FIND_EDGES)).point(lambda v: 255 if v > 225 else v)
            rgb = ImageOps.autocontrast(rgb).convert("RGB")
        elif art == "emboss":
            rgb = ImageOps.grayscale(rgb).filter(ImageFilter.EMBOSS).convert("RGB")
        elif art == "posterize":
            rgb = ImageOps.posterize(rgb, 3)
        elif art == "mosaic":
            cell = max(4, int(size / 60))
            small = rgb.resize((max(1, rgb.width // cell), max(1, rgb.height // cell)), Image.Resampling.BILINEAR)
            rgb = small.resize(rgb.size, Image.Resampling.NEAREST)
        elif art == "glow_edges":
            edges = rgb.filter(ImageFilter.SMOOTH).filter(ImageFilter.FIND_EDGES)
            rgb = ImageEnhance.Brightness(edges).enhance(2.6)
        elif art == "paint":
            # mode filter on a reduced copy (a large ModeFilter kernel took seconds on photos)
            k = max(1, int(unit))
            small = rgb.resize((max(1, rgb.width // k), max(1, rgb.height // k)), Image.Resampling.BILINEAR)
            small = small.filter(ImageFilter.ModeFilter(5))
            rgb = small.resize(rgb.size, Image.Resampling.BILINEAR).filter(ImageFilter.SMOOTH)
        elif art == "grain":
            import random

            rnd = random.Random(7)
            noise = Image.new("L", rgb.size)
            noise.putdata([rnd.randint(-28, 28) + 128 for _ in range(rgb.width * rgb.height)])
            rgb = ImageChops.add(rgb, Image.merge("RGB", (noise, noise, noise)), 1.0, -128)
    tr_ = get(fx, "transparency")
    if tr_:
        k = max(0.0, 1 - tr_ / 100)
        alpha = alpha.point(lambda v: int(v * k))
    out = rgb.convert("RGBA")
    out.putalpha(alpha)
    return out


# ------------------------------------------------------------------ styles (geometry)
def _shape_path(rect: QRectF, fx: dict, unit: float) -> QPainterPath:
    path = QPainterPath()
    if get(fx, "oval"):
        path.addEllipse(rect)
    elif get(fx, "round") > 0:
        r = min(rect.width(), rect.height()) * min(0.5, get(fx, "round"))
        path.addRoundedRect(rect, r, r)
    else:
        path.addRect(rect)
    return path


def _mask(size, path: QPainterPath, soft: float = 0.0):
    """Antialiased alpha mask of *path* (Pillow 'L'), blurred inward by *soft* px."""
    from PIL import ImageChops, ImageFilter

    m = QImage(size[0], size[1], QImage.Format.Format_Grayscale8)
    m.fill(0)
    p = QPainter(m)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.fillPath(path, QColor(255, 255, 255))
    p.end()
    pil = to_pil(m).convert("L")
    if soft > 0:
        from PIL import ImageOps

        b = int(soft) + 2
        big = ImageOps.expand(pil, border=b, fill=0)       # so the edges of the picture fade too
        # erosion + feathering in one pass: blur, then keep only the inner half of the ramp (MinFilter with a
        # large kernel took tens of seconds on photos)
        er = big.filter(ImageFilter.GaussianBlur(soft / 2)).point(lambda v: max(0, min(255, (v - 128) * 2)))
        pil = ImageChops.multiply(pil, er.crop((b, b, b + pil.width, b + pil.height)))
    return pil


def _grow(mask, r: float):
    """Mask expanded outward by about *r* px (fast: blur + threshold instead of a MaxFilter)."""
    from PIL import ImageFilter

    if r < 1:
        return mask
    return mask.filter(ImageFilter.GaussianBlur(r / 2)).point(lambda v: min(255, v * 2))


def has_style(fx: dict | None) -> bool:
    return any(get(fx, k) != DEFAULTS[k] for k in STYLE_KEYS)


def render(src: QImage, fx: dict | None) -> tuple[QImage, tuple[float, float, float, float]]:
    """Picture with the effects applied, and the margins (l, t, r, b) the style added around it, as fractions
    of the source width/height (so the caller can keep the picture's displayed size)."""
    from PIL import Image, ImageChops, ImageFilter

    fx = clean(fx)
    if src.isNull() or not fx:
        return src, (0.0, 0.0, 0.0, 0.0)
    img = src
    if max(img.width(), img.height()) > MAX_SIDE:
        img = img.scaled(MAX_SIDE, MAX_SIDE, Qt.AspectRatioMode.KeepAspectRatio,
                         Qt.TransformationMode.SmoothTransformation)
    pil = _pixel_effects(to_pil(img), fx)
    if not has_style(fx):
        return from_pil(pil), (0.0, 0.0, 0.0, 0.0)
    w, h = pil.size
    unit = max(w, h) / 100.0
    frame = get(fx, "frame") * unit
    border = get(fx, "border") * unit
    glow = get(fx, "glow") * unit
    refl = get(fx, "reflection")
    sh = get(fx, "shadow")
    blur, dx, dy = 0.0, 0.0, 0.0
    if sh != "none":
        blur = {"soft": 4.0, "center": 2.5}.get(sh, 2.0) * unit
        off = 1.6 * unit
        dx, dy = {"outer_br": (off, off), "outer_b": (0, off), "outer_bl": (-off, off)}.get(sh, (0, 0))
    pad = frame + border / 2
    reach = max(glow * 2.2, blur * 2.5 + max(abs(dx), abs(dy)))
    ml = mr = mt = pad + reach
    mb = pad + reach
    gap = 0.0
    inner_h = h + 2 * pad
    if refl > 0:
        gap = max(2.0, unit * 0.8)
        mb = max(mb, pad + gap + inner_h * refl)
    cw, ch = int(round(w + ml + mr)), int(round(h + mt + mb))
    canvas = Image.new("RGBA", (cw, ch), (0, 0, 0, 0))
    body_rect = QRectF(ml - pad, mt - pad, w + 2 * pad, h + 2 * pad)
    path = _shape_path(body_rect, fx, unit)
    # the framed picture
    body = Image.new("RGBA", (cw, ch), (0, 0, 0, 0))
    if frame > 0:
        body.paste(Image.new("RGBA", (cw, ch), QColor(get(fx, "frame_color")).name()), (0, 0))
    body.paste(pil, (int(round(ml)), int(round(mt))), pil)
    mask = _mask((cw, ch), path, get(fx, "soft") * unit)
    a = ImageChops.multiply(body.getchannel("A"), mask)
    body.putalpha(a)
    # glow and shadow below
    if glow > 0:
        g = _grow(mask, glow).filter(ImageFilter.GaussianBlur(glow))
        col = QColor(get(fx, "glow_color"))
        layer = Image.new("RGBA", (cw, ch), (col.red(), col.green(), col.blue(), 0))
        layer.putalpha(g.point(lambda v: int(v * 0.85)))
        canvas.alpha_composite(layer)
    if sh != "none":
        s_mask = mask if sh != "center" else _grow(mask, unit)
        s_mask = s_mask.filter(ImageFilter.GaussianBlur(blur))
        layer = Image.new("RGBA", (cw, ch), (0, 0, 0, 0))
        shadow = Image.new("RGBA", (cw, ch), (0, 0, 0, 0))
        shadow.putalpha(s_mask.point(lambda v: int(v * (0.42 if sh != "soft" else 0.3))))
        layer.paste(shadow, (int(round(dx)), int(round(dy))))
        canvas.alpha_composite(layer)
    canvas.alpha_composite(body)
    out = from_pil(canvas)
    if border > 0:
        p = QPainter(out)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        pen = QPen(QColor(get(fx, "border_color")), border)
        pen.setStyle({"dash": Qt.PenStyle.DashLine, "dot": Qt.PenStyle.DotLine,
                      "dashdot": Qt.PenStyle.DashDotLine}.get(get(fx, "border_dash"), Qt.PenStyle.SolidLine))
        p.setPen(pen)
        p.drawPath(path)
        p.end()
    if refl > 0:
        top = int(body_rect.top())
        bot = int(body_rect.bottom())
        part = out.copy(0, top, cw, max(1, bot - top)).mirrored(False, True)
        rh = int(inner_h * refl)
        part = part.copy(0, 0, cw, max(1, rh))
        p = QPainter(part)
        p.setCompositionMode(QPainter.CompositionMode.CompositionMode_DestinationIn)
        from PySide6.QtGui import QLinearGradient

        grad = QLinearGradient(0, 0, 0, rh)
        grad.setColorAt(0, QColor(0, 0, 0, 120))
        grad.setColorAt(1, QColor(0, 0, 0, 0))
        p.fillRect(part.rect(), grad)
        p.end()
        p = QPainter(out)
        p.drawImage(0, int(bot + gap), part)
        p.end()
    return out, (ml / w, mt / h, mr / w, mb / h)


# ------------------------------------------------------------------ compression
def compress(blob: bytes, display_w: float, display_h: float, ppi: int) -> tuple[bytes, str] | None:
    """Re-sample a picture to *ppi* for its displayed size. Returns (bytes, extension) or None if not smaller."""
    img = QImage.fromData(blob)
    if img.isNull() or display_w <= 0 or display_h <= 0:
        return None
    want_w = max(1, round(display_w / 96 * ppi))
    want_h = max(1, round(display_h / 96 * ppi))
    if img.width() > want_w * 1.05 or img.height() > want_h * 1.05:
        img = img.scaled(want_w, want_h, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
    data = png_bytes(img)
    ext = ".png"
    if not img.hasAlphaChannel() or _fully_opaque(img):
        jpg = jpeg_bytes(img)
        if len(jpg) < len(data):
            data, ext = jpg, ".jpg"
    if len(data) >= len(blob):
        return None
    return data, ext


def _fully_opaque(img: QImage) -> bool:
    small = img.scaled(64, 64).convertToFormat(QImage.Format.Format_ARGB32)
    for y in range(small.height()):
        for x in range(small.width()):
            if small.pixelColor(x, y).alpha() < 255:
                return False
    return True


# ------------------------------------------------------------------ dialogs
class AdjustDialog(QDialog):
    """Format Picture: corrections, colour, transparency and artistic effect with a live preview."""

    def __init__(self, src: QImage, fx: dict | None, parent: QWidget | None = None, start: str = "corrections"):
        super().__init__(parent)
        self.setWindowTitle(tr("Định dạng ảnh"))
        self.src = src.scaled(360, 260, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation) \
            if not src.isNull() else src
        self.fx = dict(clean(fx))
        lay = QHBoxLayout(self)
        left = QVBoxLayout()
        self.sliders: dict[str, QSlider] = {}
        self.values: dict[str, QLabel] = {}
        groups = (
            (tr("Chỉnh ảnh"), (("sharpen", tr("Làm nét / làm mềm"), -100, 100),
                                ("brightness", tr("Độ sáng"), -100, 100), ("contrast", tr("Độ tương phản"), -100, 100))),
            (tr("Màu ảnh"), (("saturation", tr("Độ bão hòa"), 0, 400), ("temperature", tr("Nhiệt độ màu"), -100, 100))),
            (tr("Độ trong suốt"), (("transparency", tr("Trong suốt"), 0, 95),)),
        )
        for title, rows in groups:
            box = QGroupBox(title)
            form = QFormLayout(box)
            for key, label, lo, hi in rows:
                s = QSlider(Qt.Orientation.Horizontal)
                s.setRange(lo, hi)
                s.setValue(int(get(self.fx, key)))
                s.setMinimumWidth(180)
                val = QLabel()
                val.setMinimumWidth(42)
                row = QWidget()
                rl = QHBoxLayout(row)
                rl.setContentsMargins(0, 0, 0, 0)
                rl.addWidget(s)
                rl.addWidget(val)
                form.addRow(label, row)
                s.valueChanged.connect(lambda v, k=key: self._set(k, v))
                self.sliders[key] = s
                self.values[key] = val
            left.addWidget(box)
        box = QGroupBox(tr("Đổi màu và hiệu ứng"))
        form = QFormLayout(box)
        self.recolor = QComboBox()
        for k, label in recolor_labels().items():
            self.recolor.addItem(label, k)
        self.recolor.setCurrentIndex(max(0, self.recolor.findData(get(self.fx, "recolor"))))
        self.recolor.currentIndexChanged.connect(lambda _i: self._set("recolor", self.recolor.currentData()))
        form.addRow(tr("Tô màu lại:"), self.recolor)
        self.artistic = QComboBox()
        for k, label in artistic_labels().items():
            self.artistic.addItem(label, k)
        self.artistic.setCurrentIndex(max(0, self.artistic.findData(get(self.fx, "artistic"))))
        self.artistic.currentIndexChanged.connect(lambda _i: self._set("artistic", self.artistic.currentData()))
        form.addRow(tr("Hiệu ứng nghệ thuật:"), self.artistic)
        left.addWidget(box)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
                              | QDialogButtonBox.StandardButton.Reset)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        bb.button(QDialogButtonBox.StandardButton.Reset).setText(tr("Đặt lại"))
        bb.button(QDialogButtonBox.StandardButton.Reset).clicked.connect(self._reset)
        left.addWidget(bb)
        lay.addLayout(left)
        self.preview = QLabel()
        self.preview.setFixedSize(380, 280)
        self.preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview.setStyleSheet("background: #E9ECF1; border: 1px solid #C8CFDA;")
        lay.addWidget(self.preview)
        self._refresh_labels()
        self._update_preview()

    def _set(self, key: str, value) -> None:
        self.fx[key] = value
        self._refresh_labels()
        self._update_preview()

    def _refresh_labels(self) -> None:
        for key, lab in self.values.items():
            v = self.sliders[key].value()
            lab.setText(f"{v} %" if key in ("saturation", "transparency") else f"{v:+d}")

    def _reset(self) -> None:
        for key, s in self.sliders.items():
            s.blockSignals(True)
            s.setValue(int(DEFAULTS[key]))
            s.blockSignals(False)
            self.fx[key] = DEFAULTS[key]
        self.recolor.setCurrentIndex(0)
        self.artistic.setCurrentIndex(0)
        self._refresh_labels()
        self._update_preview()

    def _update_preview(self) -> None:
        img, _m = render(self.src, self.value())
        self.preview.setPixmap(QPixmap.fromImage(img))

    def value(self) -> dict:
        pixel = {k: v for k, v in self.fx.items() if k not in STYLE_KEYS}
        return clean(pixel)


class CompressDialog(QDialog):
    """Compress Pictures: resolution and scope."""

    def __init__(self, can_all: bool, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Nén ảnh"))
        lay = QVBoxLayout(self)
        self.only = QCheckBox(tr("Chỉ áp dụng cho ảnh này"))
        self.only.setChecked(True)
        self.only.setEnabled(can_all)
        lay.addWidget(self.only)
        box = QGroupBox(tr("Độ phân giải"))
        bl = QVBoxLayout(box)
        self.choices = []
        for ppi, label in ((220, tr("220 ppi: in ấn chất lượng tốt")), (150, tr("150 ppi: trang web, máy chiếu")),
                           (96, tr("96 ppi: gửi email, kích thước nhỏ nhất"))):
            rb = QRadioButton(label)
            rb.setProperty("ppi", ppi)
            bl.addWidget(rb)
            self.choices.append(rb)
        self.choices[1].setChecked(True)
        lay.addWidget(box)
        note = QLabel(tr("Ảnh lớn hơn kích thước hiển thị được thu nhỏ theo độ phân giải đã chọn; ảnh không có vùng "
                         "trong suốt được lưu dạng JPEG nếu nhỏ hơn. Có thể hoàn tác bằng Ctrl+Z."))
        note.setWordWrap(True)
        lay.addWidget(note)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def ppi(self) -> int:
        return next(int(rb.property("ppi")) for rb in self.choices if rb.isChecked())


def bytes_label(n: int) -> str:
    return f"{n / 1024:.0f} KB" if n < 1024 * 1024 else f"{n / 1024 / 1024:.1f} MB"


__all__ = ["render", "AdjustDialog", "CompressDialog", "compress"]
