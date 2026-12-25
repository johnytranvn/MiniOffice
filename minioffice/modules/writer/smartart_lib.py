"""SmartArt-style diagram layouts of MiniWriter (Insert > SmartArt), grouped by category.

A diagram is a spec ``{"kind": "smartart", "layout", "items", "color", "w", "h"[, "images"]}``.
``render(spec)`` draws it with QPainter; all drawing code is original. Items are plain text
lines; layouts that need a structure read it from the lines (indentation = child item, first
line = centre/title...). Picture layouts may carry small per-item pictures in ``images``
(item index -> base64 JPEG, downscaled so the spec stays small).
"""
from __future__ import annotations

import base64
import math
from collections.abc import Callable

from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QPointF, QRectF, QSize, Qt
from PySide6.QtGui import QColor, QFont, QIcon, QImage, QPainter, QPainterPath, QPen, QPixmap, QPolygonF

from minioffice.i18n import tr

DPR = 2.0
PICTURE_MAX = 160  # px, longest side of a picture kept in the spec

CATEGORIES = {
    "list": tr("Danh sách"),
    "process": tr("Quy trình"),
    "cycle": tr("Chu trình"),
    "hierarchy": tr("Phân cấp"),
    "relationship": tr("Quan hệ"),
    "matrix": tr("Ma trận"),
    "pyramid": tr("Kim tự tháp"),
    "picture": tr("Hình ảnh"),
    "other": tr("Khác"),
}


# ------------------------------------------------------------------ helpers
def _shades(base: QColor, n: int) -> list[QColor]:
    if n <= 1:
        return [base]
    return [base.lighter(100 + int(60 * i / (n - 1))) if i else base for i in range(n)]


def _ink(fill: QColor) -> QColor:
    return QColor("#FFFFFF") if fill.lightness() < 170 else QColor("#1F2937")


def _poly(points) -> QPainterPath:
    path = QPainterPath()
    path.addPolygon(QPolygonF([QPointF(x, y) for x, y in points]))
    path.closeSubpath()
    return path


def tree(raw: list[str]) -> list[tuple[str, list[str]]]:
    """Top-level items with their children (lines starting with a space, tab or '-')."""
    out: list[tuple[str, list[str]]] = []
    for s in raw:
        if s[:1] in (" ", "\t", "-") and out:
            out[-1][1].append(s.strip().lstrip("-").strip())
        else:
            out.append((s.strip().lstrip("-").strip(), []))
    return out


class _Ctx:
    """What a layout needs to draw: painter, size, items, colours and helpers."""

    def __init__(self, p: QPainter, spec: dict, thumb: bool) -> None:
        self.p = p
        self.spec = spec
        self.thumb = thumb
        self.w = float(spec.get("w", 560))
        self.h = float(spec.get("h", 160))
        raw = [str(s) for s in spec.get("items", []) if str(s).strip()]
        if not raw:
            raw = [" "]
        self.raw = raw
        self.items = [s.strip().lstrip("-").strip() if s[:1] == "-" else s.strip() for s in raw]
        self.n = len(self.items)
        self.base = QColor(spec.get("color") or "#4472C4")
        self.cols = _shades(self.base, self.n)

    @staticmethod
    def size_for(r: QRectF, k: float = 0.24) -> float:
        return max(6.5, min(14.0, r.height() * k, r.width() * 0.12))

    def text(self, r: QRectF, text: str, color: QColor, size: float | None = None, *,
             align=Qt.AlignmentFlag.AlignCenter, bold: bool = True) -> None:
        if self.thumb or not text:
            return
        f = QFont()
        f.setPointSizeF(size or self.size_for(r))
        f.setBold(bold)
        self.p.setFont(f)
        self.p.setPen(color)
        self.p.drawText(r, align | Qt.TextFlag.TextWordWrap, text)

    def path(self, path: QPainterPath, fill: QColor, line: QColor | None = None, width: float = 1.0) -> None:
        self.p.setBrush(fill)
        self.p.setPen(QPen(line, width) if line is not None else Qt.PenStyle.NoPen)
        self.p.drawPath(path)

    def box(self, r: QRectF, text: str, fill: QColor, *, shape: str = "rounded", size: float | None = None,
            radius: float | None = None, align=Qt.AlignmentFlag.AlignCenter, pad: float = 6) -> None:
        path = QPainterPath()
        if shape == "rect":
            path.addRect(r)
        elif shape == "ellipse":
            path.addEllipse(r)
        elif shape == "chevron":
            k = min(r.width() * 0.3, r.height() * 0.5)
            path = _poly([(r.left(), r.top()), (r.right() - k, r.top()), (r.right(), r.center().y()),
                          (r.right() - k, r.bottom()), (r.left(), r.bottom()), (r.left() + k, r.center().y())])
        elif shape == "hexagon":
            k = r.width() * 0.25
            path = _poly([(r.left() + k, r.top()), (r.right() - k, r.top()), (r.right(), r.center().y()),
                          (r.right() - k, r.bottom()), (r.left() + k, r.bottom()), (r.left(), r.center().y())])
        else:
            rad = radius if radius is not None else min(8.0, r.height() * 0.18)
            path.addRoundedRect(r, rad, rad)
        self.path(path, fill, fill.darker(125))
        inset = r.width() * 0.14 if shape in ("chevron", "hexagon", "ellipse") else 0
        self.text(r.adjusted(pad + inset, 3, -pad - inset * (0.6 if shape == "chevron" else 1), -3), text,
                  _ink(fill), size, align=align)

    def arrow(self, a: QPointF, b: QPointF, color: QColor | None = None, width: float = 2.0,
              head: float = 8.0) -> None:
        color = color or self.base.darker(110)
        ang = math.atan2(b.y() - a.y(), b.x() - a.x())
        stem_end = QPointF(b.x() - head * 0.8 * math.cos(ang), b.y() - head * 0.8 * math.sin(ang))
        self.p.setPen(QPen(color, width))
        self.p.drawLine(a, stem_end)
        left = QPointF(b.x() - head * math.cos(ang - 0.5), b.y() - head * math.sin(ang - 0.5))
        right = QPointF(b.x() - head * math.cos(ang + 0.5), b.y() - head * math.sin(ang + 0.5))
        self.p.setPen(Qt.PenStyle.NoPen)
        self.p.setBrush(color)
        self.p.drawPolygon(QPolygonF([b, left, right]))

    def block_arrow(self, r: QRectF, direction: str, color: QColor) -> None:
        """A small filled arrow in *r* pointing right / left / down / up."""
        x, y, w, h = r.x(), r.y(), r.width(), r.height()
        if direction == "right":
            pts = [(x, y + h * 0.3), (x + w * 0.55, y + h * 0.3), (x + w * 0.55, y), (x + w, y + h / 2),
                   (x + w * 0.55, y + h), (x + w * 0.55, y + h * 0.7), (x, y + h * 0.7)]
        elif direction == "left":
            pts = [(x + w, y + h * 0.3), (x + w * 0.45, y + h * 0.3), (x + w * 0.45, y), (x, y + h / 2),
                   (x + w * 0.45, y + h), (x + w * 0.45, y + h * 0.7), (x + w, y + h * 0.7)]
        elif direction == "down":
            pts = [(x + w * 0.3, y), (x + w * 0.7, y), (x + w * 0.7, y + h * 0.55), (x + w, y + h * 0.55),
                   (x + w / 2, y + h), (x, y + h * 0.55), (x + w * 0.3, y + h * 0.55)]
        else:
            pts = [(x + w * 0.3, y + h), (x + w * 0.7, y + h), (x + w * 0.7, y + h * 0.45), (x + w, y + h * 0.45),
                   (x + w / 2, y), (x, y + h * 0.45), (x + w * 0.3, y + h * 0.45)]
        self.path(_poly(pts), color)

    def picture(self, r: QRectF, index: int, *, round_: bool = False) -> None:
        """The picture of item *index* cropped to *r*, or a placeholder when there is none."""
        clip = QPainterPath()
        if round_:
            clip.addEllipse(r)
        else:
            clip.addRoundedRect(r, 4, 4)
        img = picture_image(self.spec, index)
        self.p.save()
        self.p.setClipPath(clip)
        if img is not None and not img.isNull():
            scale = max(r.width() / img.width(), r.height() / img.height())
            sw, sh = r.width() / scale, r.height() / scale
            src = QRectF((img.width() - sw) / 2, (img.height() - sh) / 2, sw, sh)
            self.p.drawImage(r, img, src)
        else:
            self.p.fillRect(r, QColor("#E5E7EB"))
            s = min(r.width(), r.height()) * 0.5
            c = r.center()
            ic = QRectF(c.x() - s / 2, c.y() - s / 2, s, s * 0.8)
            self.p.setPen(Qt.PenStyle.NoPen)
            self.p.setBrush(QColor("#9CA3AF"))
            self.p.drawPolygon(QPolygonF([QPointF(ic.left(), ic.bottom()), QPointF(ic.left() + ic.width() * 0.35,
                                         ic.top() + ic.height() * 0.35), QPointF(ic.left() + ic.width() * 0.6,
                                         ic.bottom() - ic.height() * 0.25), QPointF(ic.left() + ic.width() * 0.75,
                                         ic.top() + ic.height() * 0.55), QPointF(ic.right(), ic.bottom())]))
            self.p.drawEllipse(QPointF(ic.left() + ic.width() * 0.78, ic.top() + ic.height() * 0.18),
                               ic.width() * 0.1, ic.width() * 0.1)
        self.p.restore()
        self.p.setBrush(Qt.BrushStyle.NoBrush)
        self.p.setPen(QPen(self.base.darker(110), 1.2))
        self.p.drawPath(clip)


# ------------------------------------------------------------------ pictures in specs
def encode_picture(img: QImage) -> str:
    """A small JPEG of *img* as base64 text, for the ``images`` of a picture layout."""
    if img.isNull():
        raise ValueError(tr("Ảnh không hợp lệ"))
    if max(img.width(), img.height()) > PICTURE_MAX:
        img = img.scaled(PICTURE_MAX, PICTURE_MAX, Qt.AspectRatioMode.KeepAspectRatio,
                         Qt.TransformationMode.SmoothTransformation)
    flat = QImage(img.size(), QImage.Format.Format_RGB32)
    flat.fill(QColor("#FFFFFF"))
    p = QPainter(flat)
    p.drawImage(0, 0, img)
    p.end()
    data = QByteArray()
    buf = QBuffer(data)
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    flat.save(buf, "JPG", 82)
    buf.close()
    return base64.b64encode(bytes(data)).decode("ascii")


def picture_image(spec: dict, index: int) -> QImage | None:
    data = (spec.get("images") or {}).get(str(index))
    if not data:
        return None
    try:
        raw = base64.b64decode(data, validate=True)
    except (ValueError, TypeError):
        return None
    img = QImage()
    if not img.loadFromData(raw):
        return None
    return img


# ------------------------------------------------------------------ list
def _list(c: _Ctx) -> None:
    gap = 8
    bh = (c.h - gap * (c.n - 1)) / c.n
    for i, t in enumerate(c.items):
        r = QRectF(2, i * (bh + gap), c.w - 4, bh)
        c.path(_rounded(r, 6), c.cols[i])
        m = min(bh * 0.6, 20)
        mark = QRectF(r.x() + 10, r.center().y() - m / 2, m, m)
        c.p.setBrush(QColor("#FFFFFF"))
        c.p.drawEllipse(mark)
        c.text(r.adjusted(mark.right() - r.x() + 18, 0, -10, 0), t, _ink(c.cols[i]),
               max(7.0, min(14.0, bh * 0.32)), align=Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft)


def _rounded(r: QRectF, rad: float) -> QPainterPath:
    path = QPainterPath()
    path.addRoundedRect(r, rad, rad)
    return path


def _list_horizontal(c: _Ctx) -> None:
    gap = 8
    bw = (c.w - gap * (c.n - 1)) / c.n
    for i, t in enumerate(c.items):
        r = QRectF(i * (bw + gap), 2, bw, c.h - 4)
        c.path(_rounded(r, 6), c.base.lighter(175), c.base.lighter(140))
        head = QRectF(r.x(), r.y(), r.width(), min(r.height() * 0.3, 44))
        c.path(_rounded(head, 6), c.cols[i])
        c.text(head.adjusted(4, 2, -4, -2), str(i + 1), _ink(c.cols[i]), c.size_for(head, 0.4))
        c.text(r.adjusted(8, head.height() + 6, -8, -6), t, QColor("#1F2937"), c.size_for(head, 0.32),
               align=Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop, bold=False)


def _list_numbered(c: _Ctx) -> None:
    gap = 8
    bh = (c.h - gap * (c.n - 1)) / c.n
    for i, t in enumerate(c.items):
        y = i * (bh + gap)
        d = min(bh, 60)
        circle = QRectF(2, y + (bh - d) / 2, d, d)
        bar = QRectF(d * 0.6, y + bh * 0.12, c.w - d * 0.6 - 2, bh * 0.76)
        c.path(_rounded(bar, 4), c.base.lighter(170))
        c.box(circle, str(i + 1), c.cols[0] if i % 2 == 0 else c.base.darker(115), shape="ellipse",
              size=max(7.0, d * 0.28))
        c.text(bar.adjusted(d * 0.55, 0, -8, 0), t, QColor("#1F2937"), max(7.0, min(13.0, bh * 0.3)),
               align=Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft)


def _list_accent(c: _Ctx) -> None:
    gap = 6
    bh = (c.h - gap * (c.n - 1)) / c.n
    for i, t in enumerate(c.items):
        r = QRectF(2, i * (bh + gap), c.w - 4, bh)
        c.p.fillRect(r, QColor("#F3F4F6"))
        c.p.fillRect(QRectF(r.x(), r.y(), 8, r.height()), c.cols[min(i, len(c.cols) - 1)])
        c.p.fillRect(QRectF(r.x(), r.bottom() - 2, r.width(), 2), c.base.lighter(150))
        c.text(r.adjusted(20, 0, -8, 0), t, QColor("#1F2937"), max(7.0, min(13.0, bh * 0.32)),
               align=Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft)


# ------------------------------------------------------------------ process
def _process(c: _Ctx) -> None:
    gap = 6
    bw = (c.w - gap * (c.n - 1)) / c.n
    for i, t in enumerate(c.items):
        r = QRectF(i * (bw + gap), c.h * 0.15, bw, c.h * 0.7)
        c.box(r, t, c.cols[i], shape="chevron", size=max(7.0, min(13.0, r.height() * 0.16)))


def _process_arrows(c: _Ctx) -> None:
    gap = min(36.0, c.w * 0.07)
    bw = (c.w - gap * (c.n - 1)) / c.n
    bh = c.h * 0.7
    for i, t in enumerate(c.items):
        r = QRectF(i * (bw + gap), (c.h - bh) / 2, bw, bh)
        c.box(r, t, c.cols[i])
        if i < c.n - 1:
            a = QRectF(r.right() + gap * 0.15, c.h / 2 - gap * 0.35, gap * 0.7, gap * 0.7)
            c.block_arrow(a, "right", c.base.lighter(140))


def _process_vertical(c: _Ctx) -> None:
    gap = min(26.0, c.h * 0.08)
    bh = (c.h - gap * (c.n - 1)) / c.n
    bw = min(c.w * 0.7, 360)
    x = (c.w - bw) / 2
    for i, t in enumerate(c.items):
        r = QRectF(x, i * (bh + gap), bw, bh)
        c.box(r, t, c.cols[i])
        if i < c.n - 1:
            c.block_arrow(QRectF(c.w / 2 - gap * 0.4, r.bottom() + gap * 0.1, gap * 0.8, gap * 0.8), "down",
                          c.base.lighter(140))


def _process_steps(c: _Ctx) -> None:
    bw = c.w / c.n
    sh = c.h / (c.n + 1)
    for i, t in enumerate(c.items):
        top = c.h - (i + 2) * sh
        r = QRectF(i * bw + 2, top, bw - 4, c.h - top)
        c.path(_rounded(r, 4), c.base.lighter(180))
        head = QRectF(r.x(), top, r.width(), sh * 0.95)
        c.box(head, t, c.cols[i], radius=4)


def _process_circle(c: _Ctx) -> None:
    gap = min(30.0, c.w * 0.06)
    d = min((c.w - gap * (c.n - 1)) / c.n, c.h * 0.9)
    total = d * c.n + gap * (c.n - 1)
    x0 = (c.w - total) / 2
    for i, t in enumerate(c.items):
        r = QRectF(x0 + i * (d + gap), (c.h - d) / 2, d, d)
        c.box(r, t, c.cols[i], shape="ellipse", size=max(7.0, min(13.0, d * 0.13)))
        if i < c.n - 1:
            c.arrow(QPointF(r.right() + 3, c.h / 2), QPointF(r.right() + gap - 3, c.h / 2), width=2,
                    head=min(9.0, gap * 0.45))


def _timeline(c: _Ctx) -> None:
    y = c.h / 2
    c.arrow(QPointF(4, y), QPointF(c.w - 4, y), c.base.darker(110), 4, 14)
    step = (c.w - 40) / c.n
    bh = c.h * 0.32
    for i, t in enumerate(c.items):
        x = 14 + step * (i + 0.5)
        c.p.setPen(QPen(c.base.darker(110), 1.2))
        up = i % 2 == 0
        c.p.drawLine(QPointF(x, y), QPointF(x, y - c.h * 0.12 if up else y + c.h * 0.12))
        c.p.setPen(QPen(QColor("#FFFFFF"), 2))
        c.p.setBrush(c.cols[i])
        c.p.drawEllipse(QPointF(x, y), 7, 7)
        r = QRectF(x - step * 0.48, (y - c.h * 0.12 - bh) if up else (y + c.h * 0.12), step * 0.96, bh)
        c.box(r, t, c.cols[i], size=max(7.0, min(12.0, bh * 0.24)))


# ------------------------------------------------------------------ cycle
def _ring_points(c: _Ctx, bw: float, bh: float) -> tuple[float, float, float, float, list[tuple[float, float]]]:
    cx, cy = c.w / 2, c.h / 2
    rx, ry = max(10.0, c.w / 2 - bw / 2 - 4), max(10.0, c.h / 2 - bh / 2 - 4)
    pts = [(cx + rx * math.cos(-math.pi / 2 + 2 * math.pi * i / c.n),
            cy + ry * math.sin(-math.pi / 2 + 2 * math.pi * i / c.n)) for i in range(c.n)]
    return cx, cy, rx, ry, pts


def _cycle(c: _Ctx) -> None:
    bw, bh = min(c.w / 3.2, 150), min(c.h / 4.2, 60)
    cx, cy, rx, ry, pts = _ring_points(c, bw, bh)
    c.p.setPen(QPen(c.base.darker(110), 2.5))
    c.p.setBrush(Qt.BrushStyle.NoBrush)
    c.p.drawEllipse(QPointF(cx, cy), rx, ry)
    for i in range(c.n):
        a = -math.pi / 2 + 2 * math.pi * (i + 0.5) / c.n
        px, py = cx + rx * math.cos(a), cy + ry * math.sin(a)
        tx, ty = -rx * math.sin(a), ry * math.cos(a)
        ln = math.hypot(tx, ty) or 1
        tx, ty = tx / ln, ty / ln
        c.arrow(QPointF(px - tx * 6, py - ty * 6), QPointF(px + tx * 9, py + ty * 9), c.base.darker(110), 2.5, 11)
    for i, t in enumerate(c.items):
        x, y = pts[i]
        c.box(QRectF(x - bw / 2, y - bh / 2, bw, bh), t, c.cols[i], radius=bh / 2,
              size=max(7.0, min(12.0, bh * 0.22)))


def _cycle_segmented(c: _Ctx) -> None:
    s = min(c.w, c.h) - 4
    outer = QRectF((c.w - s) / 2, (c.h - s) / 2, s, s)
    inner = outer.adjusted(s * 0.22, s * 0.22, -s * 0.22, -s * 0.22)
    span = 360.0 / c.n
    for i, t in enumerate(c.items):
        start = 90 - i * span - 1.5
        sweep = -(span - 3)
        path = QPainterPath()
        path.arcMoveTo(outer, start)
        path.arcTo(outer, start, sweep)
        path.arcTo(inner, start + sweep, -sweep)
        path.closeSubpath()
        c.path(path, c.cols[i], QColor("#FFFFFF"), 1)
        mid = math.radians(start + sweep / 2)
        rr = s * 0.39
        px, py = outer.center().x() + rr * math.cos(mid), outer.center().y() - rr * math.sin(mid)
        box = QRectF(px - s * 0.17, py - s * 0.08, s * 0.34, s * 0.16)
        c.text(box, t, _ink(c.cols[i]), max(6.5, min(11.0, s * 0.04)))


def _cycle_radial(c: _Ctx) -> None:
    cx, cy = c.w / 2, c.h / 2
    d = min(c.w, c.h) * 0.3
    sat = c.items[1:] or [" "]
    k = len(sat)
    sd = min(d * 0.85, min(c.w, c.h) * 0.24)
    rx, ry = c.w / 2 - sd / 2 - 4, c.h / 2 - sd / 2 - 4
    for i, t in enumerate(sat):
        a = -math.pi / 2 + 2 * math.pi * i / k
        x, y = cx + rx * math.cos(a), cy + ry * math.sin(a)
        c.p.setPen(QPen(c.base.darker(110), 2))
        c.p.drawLine(QPointF(cx, cy), QPointF(x, y))
        c.box(QRectF(x - sd / 2, y - sd / 2, sd, sd), t, c.base.lighter(130), shape="ellipse",
              size=max(6.5, min(11.0, sd * 0.13)))
    c.box(QRectF(cx - d / 2, cy - d / 2, d, d), c.items[0], c.base, shape="ellipse", size=max(7.0, min(13.0, d * 0.13)))


def _cycle_continuous(c: _Ctx) -> None:
    bw, bh = min(c.w / 3.4, 140), min(c.h / 5, 46)
    cx, cy, rx, ry, pts = _ring_points(c, bw, bh)
    ring = QRectF(cx - rx, cy - ry, 2 * rx, 2 * ry)
    span = 360.0 / c.n
    pen = QPen(c.base.lighter(140), max(6.0, min(c.w, c.h) * 0.04))
    pen.setCapStyle(Qt.PenCapStyle.FlatCap)
    for i in range(c.n):
        start = 90 - i * span - span * 0.18
        c.p.setPen(pen)
        c.p.setBrush(Qt.BrushStyle.NoBrush)
        path = QPainterPath()
        path.arcMoveTo(ring, start)
        path.arcTo(ring, start, -span * 0.62)
        c.p.drawPath(path)
        end = path.currentPosition()
        before = path.pointAtPercent(0.9)
        c.arrow(before, QPointF(end.x() + (end.x() - before.x()) * 0.8, end.y() + (end.y() - before.y()) * 0.8),
                c.base.lighter(140), 1, pen.widthF() * 1.6)
    for i, t in enumerate(c.items):
        x, y = pts[i]
        c.box(QRectF(x - bw / 2, y - bh / 2, bw, bh), t, c.cols[i], radius=4, size=max(7.0, min(12.0, bh * 0.26)))


# ------------------------------------------------------------------ hierarchy
def _hierarchy(c: _Ctx) -> None:
    root = c.items[0]
    children = tree(c.raw[1:])
    levels = 3 if any(k for _n, k in children) else (2 if children else 1)
    bh = c.h / (levels * 1.6 - 0.6)
    pen = QPen(c.base.darker(115), 1.5)
    rw = min(c.w * 0.4, 200)
    root_r = QRectF(c.w / 2 - rw / 2, 0, rw, bh)
    c.box(root_r, root, c.base, size=max(7.0, min(13.0, bh * 0.26)))
    if not children:
        return
    cw = c.w / len(children)
    y1 = bh * 1.6
    mid_y = root_r.bottom() + bh * 0.3
    for i, (name, kids) in enumerate(children):
        r = QRectF(i * cw + 6, y1, cw - 12, bh)
        c.p.setPen(pen)
        c.p.drawLine(QPointF(root_r.center().x(), root_r.bottom()), QPointF(root_r.center().x(), mid_y))
        c.p.drawLine(QPointF(root_r.center().x(), mid_y), QPointF(r.center().x(), mid_y))
        c.p.drawLine(QPointF(r.center().x(), mid_y), QPointF(r.center().x(), r.top()))
        c.box(r, name, c.base.lighter(125), size=max(7.0, min(12.0, bh * 0.24)))
        if kids:
            kw = (cw - 12) / len(kids)
            for j, k in enumerate(kids):
                kr = QRectF(r.x() + j * kw + 3, y1 + bh * 1.6, kw - 6, bh)
                c.p.setPen(pen)
                c.p.drawLine(QPointF(r.center().x(), r.bottom()), QPointF(kr.center().x(), kr.top()))
                c.box(kr, k, c.base.lighter(160), size=max(6.5, min(11.0, bh * 0.22)))


def _hierarchy_horizontal(c: _Ctx) -> None:
    children = tree(c.raw[1:])
    levels = 3 if any(k for _n, k in children) else (2 if children else 1)
    bw = c.w / (levels * 1.35 - 0.35)
    pen = QPen(c.base.darker(115), 1.5)
    rh = min(c.h * 0.3, 70)
    root_r = QRectF(0, c.h / 2 - rh / 2, bw, rh)
    c.box(root_r, c.items[0], c.base)
    if not children:
        return
    band = c.h / len(children)
    x1 = bw * 1.35
    for i, (name, kids) in enumerate(children):
        ch = min(band * 0.7, 60)
        r = QRectF(x1, i * band + (band - ch) / 2, bw, ch)
        c.p.setPen(pen)
        mid_x = root_r.right() + bw * 0.17
        c.p.drawLine(QPointF(root_r.right(), root_r.center().y()), QPointF(mid_x, root_r.center().y()))
        c.p.drawLine(QPointF(mid_x, root_r.center().y()), QPointF(mid_x, r.center().y()))
        c.p.drawLine(QPointF(mid_x, r.center().y()), QPointF(r.left(), r.center().y()))
        c.box(r, name, c.base.lighter(125))
        if kids:
            kb = band / len(kids)
            for j, k in enumerate(kids):
                kh = min(kb * 0.8, 44)
                kr = QRectF(x1 + bw * 1.35, i * band + j * kb + (kb - kh) / 2, bw, kh)
                c.p.setPen(pen)
                c.p.drawLine(QPointF(r.right(), r.center().y()), QPointF(kr.left(), kr.center().y()))
                c.box(kr, k, c.base.lighter(160))


def _hierarchy_list(c: _Ctx) -> None:
    groups = tree(c.raw)
    gap = 10
    gw = (c.w - gap * (len(groups) - 1)) / len(groups)
    rows = max([len(k) for _n, k in groups] + [1])
    hh = min(c.h * 0.24, 54)
    sh = (c.h - hh - 8 - 6 * (rows - 1)) / rows
    cols = _shades(c.base, len(groups))
    for i, (name, kids) in enumerate(groups):
        x = i * (gw + gap)
        head = QRectF(x, 0, gw, hh)
        c.box(head, name, cols[i])
        for j, k in enumerate(kids):
            r = QRectF(x + gw * 0.08, hh + 8 + j * (sh + 6), gw * 0.92, sh)
            c.p.setPen(QPen(cols[i], 1.5))
            c.p.drawLine(QPointF(x + gw * 0.04, head.bottom()), QPointF(x + gw * 0.04, r.center().y()))
            c.p.drawLine(QPointF(x + gw * 0.04, r.center().y()), QPointF(r.left(), r.center().y()))
            c.box(r, k, cols[i].lighter(165), size=max(6.5, min(11.0, sh * 0.3)))


# ------------------------------------------------------------------ relationship
def _venn_circles(c: _Ctx, centres: list[QPointF], rad: float) -> None:
    for i, ctr in enumerate(centres):
        col = QColor(c.cols[i])
        col.setAlpha(150)
        c.p.setBrush(col)
        c.p.setPen(QPen(QColor("#FFFFFF"), 1.5))
        c.p.drawEllipse(ctr, rad, rad)


def _venn(c: _Ctx) -> None:
    cx, cy = c.w / 2, c.h / 2
    s = min(c.w, c.h)
    if c.n == 1:
        rad, ring = s * 0.45, 0.0
    else:
        rad = s * (0.3 if c.n <= 3 else 0.26)
        ring = s / 2 - rad - 2
    centres = [QPointF(cx + ring * math.cos(-math.pi / 2 + 2 * math.pi * i / c.n),
                       cy + ring * math.sin(-math.pi / 2 + 2 * math.pi * i / c.n)) for i in range(c.n)]
    _venn_circles(c, centres, rad)
    for i, (t, ctr) in enumerate(zip(c.items, centres)):
        dx, dy = ctr.x() - cx, ctr.y() - cy
        ln = math.hypot(dx, dy) or 1
        k = rad * 0.45 if c.n > 1 else 0
        r = QRectF(ctr.x() + dx / ln * k - rad * 0.55, ctr.y() + dy / ln * k - rad * 0.3, rad * 1.1, rad * 0.6)
        c.text(r, t, _ink(c.cols[i]), max(7.0, min(13.0, rad * 0.16)))


def _venn_linear(c: _Ctx) -> None:
    rad = min(c.h / 2 - 2, c.w / (c.n * 1.5 + 0.5))
    step = rad * 1.5
    x0 = (c.w - (step * (c.n - 1) + 2 * rad)) / 2 + rad
    centres = [QPointF(x0 + i * step, c.h / 2) for i in range(c.n)]
    _venn_circles(c, centres, rad)
    for i, (t, ctr) in enumerate(zip(c.items, centres)):
        c.text(QRectF(ctr.x() - rad * 0.6, ctr.y() - rad * 0.4, rad * 1.2, rad * 0.8), t, _ink(c.cols[i]),
               max(7.0, min(13.0, rad * 0.17)))


def _converge(c: _Ctx) -> None:
    cx, cy = c.w / 2, c.h / 2
    d = min(c.w, c.h) * 0.3
    sat = c.items[1:] or [" "]
    k = len(sat)
    bw, bh = min(c.w * 0.24, 140), min(c.h * 0.18, 50)
    rx, ry = c.w / 2 - bw / 2 - 2, c.h / 2 - bh / 2 - 2
    for i, t in enumerate(sat):
        a = -math.pi / 2 + 2 * math.pi * i / k
        x, y = cx + rx * math.cos(a), cy + ry * math.sin(a)
        r = QRectF(x - bw / 2, y - bh / 2, bw, bh)
        ex, ey = cx + (d / 2 + 4) * math.cos(a), cy + (d / 2 + 4) * math.sin(a)
        sx, sy = x - (bw / 2) * math.cos(a) * 0.9, y - (bh / 2) * math.sin(a) * 0.9
        c.arrow(QPointF(sx, sy), QPointF(ex, ey), c.base.lighter(120), 2, 10)
        c.box(r, t, c.base.lighter(140))
    c.box(QRectF(cx - d / 2, cy - d / 2, d, d), c.items[0], c.base, shape="ellipse",
          size=max(7.0, min(13.0, d * 0.13)))


def _balance(c: _Ctx) -> None:
    half = (c.n + 1) // 2
    left, right = c.items[:half], c.items[half:]
    tilt = max(-1, min(1, len(left) - len(right))) * min(c.h * 0.08, 16)
    cx = c.w / 2
    base_y = c.h - 4
    tri = c.h * 0.22
    c.path(_poly([(cx, base_y - tri), (cx + tri * 0.7, base_y), (cx - tri * 0.7, base_y)]), c.base.darker(115))
    beam_y = base_y - tri
    lx, rx = c.w * 0.06, c.w * 0.94
    ly, ry = beam_y + tilt, beam_y - tilt
    c.p.setPen(QPen(c.base.darker(115), max(3.0, c.h * 0.02)))
    c.p.drawLine(QPointF(lx, ly), QPointF(rx, ry))
    bw = c.w * 0.36
    for side, items, x_mid, y0 in ((0, left, c.w * 0.25, ly), (1, right, c.w * 0.75, ry)):
        if not items:
            continue
        bh = min((y0 - 8) / len(items) - 4, 46)
        for j, t in enumerate(items):
            r = QRectF(x_mid - bw / 2, y0 - 6 - (j + 1) * (bh + 4), bw, bh)
            c.box(r, t, c.base.lighter(110 + 40 * side))


def _opposing(c: _Ctx) -> None:
    pairs = [c.items[i:i + 2] for i in range(0, c.n, 2)]
    rows = len(pairs)
    gap = 8
    rh = (c.h - gap * (rows - 1)) / rows
    for j, pair in enumerate(pairs):
        y = j * (rh + gap)
        lw = c.w * 0.49
        left = QRectF(0, y, lw, rh)
        right = QRectF(c.w - lw, y, lw, rh)
        c.block_arrow(left, "left", c.base)
        c.text(left.adjusted(lw * 0.3, rh * 0.3, -6, -rh * 0.3), pair[0], _ink(c.base),
               max(7.0, min(13.0, rh * 0.18)))
        if len(pair) > 1:
            col = c.base.lighter(135)
            c.block_arrow(right, "right", col)
            c.text(right.adjusted(6, rh * 0.3, -lw * 0.3, -rh * 0.3), pair[1], _ink(col),
                   max(7.0, min(13.0, rh * 0.18)))


def _target(c: _Ctx) -> None:
    s = min(c.h, c.w * 0.5) - 4
    cx, cy = s / 2 + 2, c.h / 2
    for i in range(c.n):
        rr = s / 2 * (1 - i / c.n)
        c.p.setBrush(c.cols[i])
        c.p.setPen(QPen(QColor("#FFFFFF"), 1.5))
        c.p.drawEllipse(QPointF(cx, cy), rr, rr)
    bh = (c.h - 6 * (c.n - 1)) / c.n
    x = s + 24
    for i, t in enumerate(c.items):
        r = QRectF(x, i * (bh + 6), c.w - x - 2, bh)
        rr = s / 2 * (1 - (i + 0.5) / c.n)
        c.p.setPen(QPen(c.base.darker(120), 1))
        c.p.drawLine(QPointF(cx + rr * 0.7, cy - rr * 0.7), QPointF(r.left(), r.center().y()))
        c.p.setBrush(c.cols[i])
        c.p.drawEllipse(QPointF(cx + rr * 0.7, cy - rr * 0.7), 2.5, 2.5)
        c.box(r, t, c.base.lighter(175), align=Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
              size=max(7.0, min(12.0, bh * 0.3)))


# ------------------------------------------------------------------ matrix
def _matrix_basic(c: _Ctx) -> None:
    gap = 6
    cw, ch = (c.w - gap) / 2, (c.h - gap) / 2
    for i in range(4):
        t = c.items[i] if i < c.n else ""
        r = QRectF((i % 2) * (cw + gap), (i // 2) * (ch + gap), cw, ch)
        c.box(r, t, _shades(c.base, 4)[i], radius=6)


def _matrix_titled(c: _Ctx) -> None:
    gap = 6
    cw, ch = (c.w - gap) / 2, (c.h - gap) / 2
    for i in range(4):
        t = c.items[i + 1] if i + 1 < c.n else ""
        r = QRectF((i % 2) * (cw + gap), (i // 2) * (ch + gap), cw, ch)
        inner = r.adjusted(8, 6, -8, -6)
        al = [Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignTop,
              Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignBottom,
              Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignBottom][i]
        c.path(_rounded(r, 6), c.base.lighter(140 + 10 * i))
        c.text(QRectF(inner.x(), inner.y(), inner.width() * 0.62, inner.height()) if i % 2 == 0 else
               QRectF(inner.x() + inner.width() * 0.38, inner.y(), inner.width() * 0.62, inner.height()),
               t, QColor("#1F2937"), max(7.0, min(12.0, ch * 0.13)), align=al)
    d = min(c.w, c.h) * 0.42
    c.box(QRectF(c.w / 2 - d * 0.7, c.h / 2 - d / 2, d * 1.4, d), c.items[0], c.base, radius=d * 0.2)


def _matrix_cycle(c: _Ctx) -> None:
    s = min(c.w, c.h) - 6
    cx, cy = c.w / 2, c.h / 2
    full = QRectF(cx - s / 2, cy - s / 2, s, s)
    off = 4
    for i in range(4):
        t = c.items[i] if i < c.n else ""
        sx, sy = (-1, 1, -1, 1)[i], (-1, -1, 1, 1)[i]
        start = {(-1, -1): 90, (1, -1): 0, (-1, 1): 180, (1, 1): 270}[(sx, sy)]
        r = full.translated(sx * off, sy * off)
        path = QPainterPath(QPointF(cx + sx * off, cy + sy * off))
        path.arcTo(r, start, 90)
        path.closeSubpath()
        col = _shades(c.base, 4)[i]
        c.path(path, col)
        box = QRectF(cx + (sx - 1) / 2 * s * 0.42 + sx * off, cy + (sy - 1) / 2 * s * 0.42 + sy * off,
                     s * 0.42, s * 0.42).adjusted(s * 0.04, s * 0.06, -s * 0.04, -s * 0.06)
        c.text(box, t, _ink(col), max(7.0, min(12.0, s * 0.045)))


def _matrix_grid(c: _Ctx) -> None:
    cols = max(1, math.ceil(math.sqrt(c.n)))
    rows = math.ceil(c.n / cols)
    gap = 6
    cw, ch = (c.w - gap * (cols - 1)) / cols, (c.h - gap * (rows - 1)) / rows
    for i, t in enumerate(c.items):
        r = QRectF((i % cols) * (cw + gap), (i // cols) * (ch + gap), cw, ch)
        c.box(r, t, c.cols[i], radius=4)


# ------------------------------------------------------------------ pyramid
def _pyramid(c: _Ctx, inverted: bool = False) -> None:
    gap = 3
    bh = (c.h - gap * (c.n - 1)) / c.n
    for i, t in enumerate(c.items):
        k = c.n - 1 - i if inverted else i
        top_w, bot_w = c.w * k / c.n, c.w * (k + 1) / c.n
        if inverted:
            top_w, bot_w = bot_w, top_w
        y0 = i * (bh + gap)
        path = _poly([(c.w / 2 - top_w / 2, y0), (c.w / 2 + top_w / 2, y0), (c.w / 2 + bot_w / 2, y0 + bh),
                      (c.w / 2 - bot_w / 2, y0 + bh)])
        c.path(path, c.cols[i], QColor("#FFFFFF"))
        narrow = (i == 0 and not inverted) or (i == c.n - 1 and inverted)
        r = QRectF(0, y0 + (bh * 0.25 if narrow and not inverted else 0), c.w, bh * (0.75 if narrow else 1))
        if narrow and inverted:
            r = QRectF(0, y0, c.w, bh * 0.55)
        c.text(r, t, _ink(c.cols[i]), max(7.0, min(13.0, bh * 0.3)))


def _pyramid_inverted(c: _Ctx) -> None:
    _pyramid(c, True)


def _pyramid_list(c: _Ctx) -> None:
    tw = min(c.w * 0.6, c.h * 1.3)
    tx = c.w * 0.04
    c.path(_poly([(tx + tw / 2, 0), (tx + tw, c.h), (tx, c.h)]), c.base.lighter(150))
    gap = 6
    bh = (c.h * 0.84 - gap * (c.n - 1)) / c.n
    x = tx + tw * 0.5
    for i, t in enumerate(c.items):
        r = QRectF(x, c.h * 0.16 + i * (bh + gap), c.w - x - 4, bh)
        c.box(r, t, QColor("#FFFFFF") if i % 2 else c.base.lighter(185), radius=4,
              size=max(7.0, min(12.0, bh * 0.32)))


def _funnel(c: _Ctx) -> None:
    gap = 3
    body = c.h * 0.82
    bh = (body - gap * (c.n - 1)) / c.n
    top_w = c.w * 0.9
    neck = c.w * 0.14
    for i, t in enumerate(c.items):
        y0 = i * (bh + gap)
        w0 = top_w - (top_w - neck) * (y0 / body)
        w1 = top_w - (top_w - neck) * ((y0 + bh) / body)
        path = _poly([(c.w / 2 - w0 / 2, y0), (c.w / 2 + w0 / 2, y0), (c.w / 2 + w1 / 2, y0 + bh),
                      (c.w / 2 - w1 / 2, y0 + bh)])
        c.path(path, c.cols[i])
        c.text(QRectF(c.w / 2 - w1 / 2, y0, w1, bh), t, _ink(c.cols[i]), max(7.0, min(13.0, bh * 0.3)))
    c.path(_poly([(c.w / 2 - neck / 2, body), (c.w / 2 + neck / 2, body), (c.w / 2 + neck * 0.2, c.h),
                  (c.w / 2 - neck * 0.2, c.h)]), c.base.darker(115))


# ------------------------------------------------------------------ picture
def _picture_list(c: _Ctx) -> None:
    gap = 8
    bh = (c.h - gap * (c.n - 1)) / c.n
    for i, t in enumerate(c.items):
        y = i * (bh + gap)
        d = bh
        bar = QRectF(d * 0.5, y + bh * 0.18, c.w - d * 0.5 - 2, bh * 0.64)
        c.path(_rounded(bar, 4), c.cols[i])
        c.picture(QRectF(2, y, d, d), i, round_=True)
        c.text(bar.adjusted(d * 0.62, 0, -8, 0), t, _ink(c.cols[i]), max(7.0, min(13.0, bh * 0.25)),
               align=Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft)


def _picture_grid(c: _Ctx) -> None:
    cols = max(1, math.ceil(math.sqrt(c.n)))
    rows = math.ceil(c.n / cols)
    gap = 8
    cw, ch = (c.w - gap * (cols - 1)) / cols, (c.h - gap * (rows - 1)) / rows
    for i, t in enumerate(c.items):
        r = QRectF((i % cols) * (cw + gap), (i // cols) * (ch + gap), cw, ch)
        cap = QRectF(r.x(), r.y() + r.height() * 0.72, r.width(), r.height() * 0.28)
        c.picture(QRectF(r.x(), r.y(), r.width(), r.height() * 0.7), i)
        c.box(cap, t, c.cols[i], radius=3, size=max(7.0, min(12.0, cap.height() * 0.34)))


def _picture_strip(c: _Ctx) -> None:
    gap = 8
    bw = (c.w - gap * (c.n - 1)) / c.n
    for i, t in enumerate(c.items):
        r = QRectF(i * (bw + gap), 0, bw, c.h)
        c.picture(r, i)
        band = QRectF(r.x(), r.bottom() - r.height() * 0.26, r.width(), r.height() * 0.26)
        col = QColor(c.cols[i])
        col.setAlpha(225)
        c.p.fillRect(band, col)
        c.text(band.adjusted(4, 2, -4, -2), t, _ink(c.cols[i]), max(7.0, min(12.0, band.height() * 0.3)))


# ------------------------------------------------------------------ other
def _hexagons(c: _Ctx) -> None:
    per_row = max(1, math.ceil(c.n / 2)) if c.n > 3 else c.n
    hw = c.w / (per_row + 0.5)
    hh = min(hw * 0.87, c.h / (1.75 if c.n > per_row else 1))
    for i, t in enumerate(c.items):
        row, col = divmod(i, per_row)
        x = col * hw + (hw / 2 if row % 2 else 0)
        y = row * hh * 0.78
        c.box(QRectF(x + 2, y, hw - 4, hh), t, c.cols[i], shape="hexagon", size=max(7.0, min(12.0, hh * 0.15)))


def _snake(c: _Ctx) -> None:
    per_row = 3 if c.n > 3 else c.n
    rows = math.ceil(c.n / per_row)
    gx, gy = min(30.0, c.w * 0.06), min(24.0, c.h * 0.1)
    bw = (c.w - gx * (per_row - 1)) / per_row
    bh = (c.h - gy * (rows - 1)) / rows
    rects = []
    for i in range(c.n):
        row, col = divmod(i, per_row)
        if row % 2:
            col = per_row - 1 - col
        rects.append(QRectF(col * (bw + gx), row * (bh + gy), bw, bh))
    for i in range(c.n - 1):
        a, b = rects[i], rects[i + 1]
        if abs(a.y() - b.y()) < 1:
            if b.x() > a.x():
                c.arrow(QPointF(a.right() + 2, a.center().y()), QPointF(b.left() - 2, b.center().y()))
            else:
                c.arrow(QPointF(a.left() - 2, a.center().y()), QPointF(b.right() + 2, b.center().y()))
        else:
            c.arrow(QPointF(a.center().x(), a.bottom() + 2), QPointF(b.center().x(), b.top() - 2))
    for i, t in enumerate(c.items):
        c.box(rects[i], t, c.cols[i])


def _staggered(c: _Ctx) -> None:
    gap = 6
    bh = (c.h - gap * (c.n - 1)) / c.n
    bw = c.w * 0.62
    for i, t in enumerate(c.items):
        x = 0 if i % 2 == 0 else c.w - bw
        r = QRectF(x, i * (bh + gap), bw, bh)
        c.box(r, t, c.cols[i], shape="rect")


# ------------------------------------------------------------------ catalogue
_DEFS: list[tuple[str, str, str, Callable[[_Ctx], None], tuple[int, int], str]] = [
    # key, category, label, renderer, default size, item kind
    ("list", "list", tr("Danh sách khối dọc"), _list, (560, 220), "steps"),
    ("list_horizontal", "list", tr("Danh sách cột ngang"), _list_horizontal, (560, 220), "steps"),
    ("list_numbered", "list", tr("Danh sách đánh số"), _list_numbered, (520, 240), "steps"),
    ("list_accent", "list", tr("Danh sách thanh nhấn"), _list_accent, (520, 200), "steps"),
    ("process", "process", tr("Quy trình mũi tên"), _process, (560, 140), "steps"),
    ("process_arrows", "process", tr("Quy trình khối nối tiếp"), _process_arrows, (560, 130), "steps"),
    ("process_vertical", "process", tr("Quy trình dọc"), _process_vertical, (420, 300), "steps"),
    ("process_steps", "process", tr("Bậc thang tăng dần"), _process_steps, (560, 240), "steps"),
    ("process_circle", "process", tr("Quy trình vòng tròn"), _process_circle, (560, 150), "steps"),
    ("timeline", "process", tr("Dòng thời gian"), _timeline, (600, 220), "dates"),
    ("cycle", "cycle", tr("Chu trình cơ bản"), _cycle, (560, 320), "steps"),
    ("cycle_segmented", "cycle", tr("Vòng phân đoạn"), _cycle_segmented, (360, 360), "steps"),
    ("cycle_radial", "cycle", tr("Tỏa tròn"), _cycle_radial, (480, 360), "centre"),
    ("cycle_continuous", "cycle", tr("Vòng mũi tên liên tục"), _cycle_continuous, (520, 340), "steps"),
    ("hierarchy", "hierarchy", tr("Sơ đồ tổ chức"), _hierarchy, (560, 260), "org"),
    ("hierarchy_horizontal", "hierarchy", tr("Phân cấp ngang"), _hierarchy_horizontal, (560, 300), "org"),
    ("hierarchy_list", "hierarchy", tr("Danh sách phân cấp"), _hierarchy_list, (560, 260), "groups"),
    ("venn", "relationship", tr("Venn cơ bản"), _venn, (380, 360), "three"),
    ("venn_linear", "relationship", tr("Venn tuyến tính"), _venn_linear, (560, 220), "three"),
    ("converge", "relationship", tr("Hội tụ về tâm"), _converge, (520, 360), "centre"),
    ("balance", "relationship", tr("Cân bằng"), _balance, (520, 300), "balance"),
    ("opposing_arrows", "relationship", tr("Mũi tên đối nghịch"), _opposing, (520, 140), "two"),
    ("target", "relationship", tr("Bia đồng tâm"), _target, (560, 280), "steps"),
    ("matrix_basic", "matrix", tr("Ma trận cơ bản"), _matrix_basic, (440, 320), "four"),
    ("matrix_titled", "matrix", tr("Ma trận có tiêu đề"), _matrix_titled, (440, 320), "centre"),
    ("matrix_cycle", "matrix", tr("Ma trận chu trình"), _matrix_cycle, (360, 360), "four"),
    ("matrix_grid", "matrix", tr("Ma trận lưới"), _matrix_grid, (480, 320), "six"),
    ("pyramid", "pyramid", tr("Kim tự tháp cơ bản"), _pyramid, (560, 260), "pyramid"),
    ("pyramid_inverted", "pyramid", tr("Kim tự tháp ngược"), _pyramid_inverted, (560, 260), "pyramid"),
    ("pyramid_list", "pyramid", tr("Kim tự tháp danh sách"), _pyramid_list, (560, 280), "pyramid"),
    ("funnel", "pyramid", tr("Phễu"), _funnel, (440, 320), "funnel"),
    ("picture_list", "picture", tr("Danh sách có ảnh"), _picture_list, (520, 260), "three"),
    ("picture_grid", "picture", tr("Lưới ảnh có chú thích"), _picture_grid, (480, 340), "four"),
    ("picture_strip", "picture", tr("Dải ảnh ngang"), _picture_strip, (600, 200), "three"),
    ("hexagons", "other", tr("Khối lục giác"), _hexagons, (560, 260), "six"),
    ("process_snake", "other", tr("Quy trình uốn khúc"), _snake, (560, 260), "six"),
    ("staggered", "other", tr("Khối so le"), _staggered, (520, 260), "steps"),
]

LAYOUTS = {k: (cat, label, fn, size, items) for k, cat, label, fn, size, items in _DEFS}
PICTURE_LAYOUTS = {k for k, v in LAYOUTS.items() if v[0] == "picture"}

HINTS = {
    "org": tr("Dòng đầu là cấp trên cùng; dòng bắt đầu bằng dấu cách hoặc '-' là cấp con của dòng trước."),
    "groups": tr("Mỗi dòng không thụt lề là một nhóm; dòng bắt đầu bằng dấu cách hoặc '-' là mục của nhóm."),
    "centre": tr("Dòng đầu là mục ở giữa, các dòng sau bao quanh."),
    "balance": tr("Nửa đầu danh sách ở bên trái, nửa sau ở bên phải; bên nhiều mục hơn sẽ nặng hơn."),
    "two": tr("Mỗi cặp dòng là một cặp mũi tên đối nghịch."),
    "four": tr("Bố cục này hiển thị 4 mục đầu tiên."),
}


def label(key: str) -> str:
    return LAYOUTS.get(key, LAYOUTS["process"])[1]


def by_category(cat: str) -> list[str]:
    return [k for k, v in LAYOUTS.items() if v[0] == cat]


def hint(key: str) -> str:
    kind = LAYOUTS.get(key, LAYOUTS["process"])[4]
    text = HINTS.get(kind, tr("Mỗi dòng một mục.")) if kind != "four" else tr("Mỗi dòng một mục.")
    if key in ("matrix_basic", "matrix_cycle"):
        text += " " + HINTS["four"]
    elif key == "matrix_titled":
        text += " " + tr("Bố cục này hiển thị mục giữa và 4 mục tiếp theo.")
    if key in PICTURE_LAYOUTS:
        text += " " + tr("Chọn ảnh cho từng mục bên dưới (ảnh được thu nhỏ để giữ tài liệu gọn).")
    return text


def default_items(key: str) -> list[str]:
    kind = LAYOUTS.get(key, LAYOUTS["process"])[4]
    if kind == "org":
        return [tr("Giám đốc"), tr("Phòng A"), "  " + tr("Nhóm 1"), tr("Phòng B"), tr("Phòng C")]
    if kind == "groups":
        return [tr("Nhóm A"), "  " + tr("Mục 1"), "  " + tr("Mục 2"), tr("Nhóm B"), "  " + tr("Mục 3"),
                tr("Nhóm C"), "  " + tr("Mục 4"), "  " + tr("Mục 5")]
    if kind == "pyramid":
        return [tr("Tầm nhìn"), tr("Chiến lược"), tr("Kế hoạch"), tr("Hành động")]
    if kind == "funnel":
        return [tr("Tiếp cận"), tr("Quan tâm"), tr("Cân nhắc"), tr("Mua hàng")]
    if kind == "centre":
        return [tr("Mục tiêu"), tr("Ý 1"), tr("Ý 2"), tr("Ý 3"), tr("Ý 4")]
    if kind == "three":
        return [tr("Mục 1"), tr("Mục 2"), tr("Mục 3")]
    if kind == "four":
        return [tr("Điểm mạnh"), tr("Điểm yếu"), tr("Cơ hội"), tr("Thách thức")]
    if kind == "six":
        return [tr("Bước {n}", n=i) for i in range(1, 7)]
    if kind == "two":
        return [tr("Ý kiến A"), tr("Ý kiến B")]
    if kind == "balance":
        return [tr("Ưu điểm 1"), tr("Ưu điểm 2"), tr("Ưu điểm 3"), tr("Nhược điểm 1"), tr("Nhược điểm 2")]
    if kind == "dates":
        return ["2023", "2024", "2025", "2026"]
    return [tr("Bước 1"), tr("Bước 2"), tr("Bước 3"), tr("Bước 4")]


def default_spec(key: str | None) -> dict:
    key = key if key in LAYOUTS else "process"
    w, h = LAYOUTS[key][3]
    return {"kind": "smartart", "layout": key, "items": default_items(key), "color": "#4472C4", "w": w, "h": h}


def _canvas(w: float, h: float) -> tuple[QImage, QPainter]:
    img = QImage(max(2, int(math.ceil(w * DPR))), max(2, int(math.ceil(h * DPR))),
                 QImage.Format.Format_ARGB32_Premultiplied)
    img.setDevicePixelRatio(DPR)
    img.fill(Qt.GlobalColor.transparent)
    p = QPainter(img)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setRenderHint(QPainter.RenderHint.TextAntialiasing)
    return img, p


def render(spec: dict, *, thumb: bool = False) -> QImage:
    key = spec.get("layout", "process")
    fn = LAYOUTS.get(key, LAYOUTS["process"])[2]
    w, h = float(spec.get("w", 560)), float(spec.get("h", 160))
    img, p = _canvas(w, h)
    try:
        fn(_Ctx(p, spec, thumb))
    finally:
        p.end()
    return img


def thumbnail(key: str, size: QSize = QSize(84, 56)) -> QIcon:
    """Gallery picture of a layout (boxes only, no text)."""
    spec = default_spec(key)
    w, h = spec["w"], spec["h"]
    k = min(size.width() * 3 / w, size.height() * 3 / h)
    spec.update(w=w * k, h=h * k)
    img = render(spec, thumb=True)
    pix = QPixmap(size * 2)
    pix.setDevicePixelRatio(2)
    pix.fill(Qt.GlobalColor.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
    iw, ih = spec["w"], spec["h"]
    s = min((size.width() - 4) / iw, (size.height() - 4) / ih)
    tw, th = iw * s, ih * s
    p.drawImage(QRectF((size.width() - tw) / 2, (size.height() - th) / 2, tw, th), img)
    p.end()
    return QIcon(pix)
