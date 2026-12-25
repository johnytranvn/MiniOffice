"""Shape catalogue of MiniWriter (Insert > Shape): geometry drawn with QPainterPath, grouped by category.

Every shape is defined in a unit box and scaled to the target rectangle, so it can be drawn
at any size (gallery icons, previews, the inserted picture). All geometry is original code.
``geometry(key, rect)`` returns ``(fill_path, overlay_path, open)``: the outline to fill and
stroke, extra lines drawn on top (cube faces, button icons...) and whether the shape is a
line-like figure that is only stroked.
"""
from __future__ import annotations

import math
from collections.abc import Callable

from PySide6.QtCore import QPointF, QRectF, QSize, Qt
from PySide6.QtGui import QColor, QIcon, QPainter, QPainterPath, QPen, QPixmap, QPolygonF, QTransform

from minioffice.i18n import tr

Geometry = tuple[QPainterPath, QPainterPath | None, bool]


# ------------------------------------------------------------------ helpers
class _U:
    """Maps unit coordinates (0..1) into a rectangle."""

    def __init__(self, r: QRectF) -> None:
        self.r = r

    def p(self, x: float, y: float) -> QPointF:
        return QPointF(self.r.x() + x * self.r.width(), self.r.y() + y * self.r.height())

    def poly(self, pts) -> QPainterPath:
        path = QPainterPath()
        path.addPolygon(QPolygonF([self.p(x, y) for x, y in pts]))
        path.closeSubpath()
        return path

    def rect(self, x, y, w, h) -> QRectF:
        return QRectF(self.p(x, y), self.p(x + w, y + h))

    def ellipse(self, x, y, w, h) -> QPainterPath:
        path = QPainterPath()
        path.addEllipse(self.rect(x, y, w, h))
        return path

    def line(self, *pts) -> QPainterPath:
        path = QPainterPath(self.p(*pts[0]))
        for pt in pts[1:]:
            path.lineTo(self.p(*pt))
        return path


def _regular(n: int, start: float = -math.pi / 2) -> list[tuple[float, float]]:
    return [(0.5 + 0.5 * math.cos(start + i * 2 * math.pi / n), 0.5 + 0.5 * math.sin(start + i * 2 * math.pi / n))
            for i in range(n)]


def _star(n: int, inner: float) -> list[tuple[float, float]]:
    pts = []
    for i in range(2 * n):
        a = -math.pi / 2 + i * math.pi / n
        k = 0.5 if i % 2 == 0 else 0.5 * inner
        pts.append((0.5 + k * math.cos(a), 0.5 + k * math.sin(a)))
    return pts


def _rot(path: QPainterPath, r: QRectF, deg: float, mirror: bool = False) -> QPainterPath:
    t = QTransform()
    c = r.center()
    t.translate(c.x(), c.y())
    if mirror:
        t.scale(-1, 1)
    t.rotate(deg)
    t.translate(-c.x(), -c.y())
    return t.map(path)


def _square(r: QRectF) -> QRectF:
    """A square of the same centre (for figures that are drawn in a square, rotated)."""
    s = min(r.width(), r.height())
    return QRectF(r.center().x() - s / 2, r.center().y() - s / 2, s, s)


def _fill(path: QPainterPath, overlay: QPainterPath | None = None) -> Geometry:
    return path, overlay, False


def _open(path: QPainterPath) -> Geometry:
    return path, None, True


# ------------------------------------------------------------------ basic shapes
def _rect(r):
    p = QPainterPath()
    p.addRect(r)
    return _fill(p)


def _rounded(r):
    p = QPainterPath()
    rad = min(r.width(), r.height()) * 0.18
    p.addRoundedRect(r, rad, rad)
    return _fill(p)


def _ellipse(r):
    p = QPainterPath()
    p.addEllipse(r)
    return _fill(p)


def _pie(r):
    p = QPainterPath(r.center())
    p.arcTo(r, 0, 270)
    p.closeSubpath()
    return _fill(p)


def _chord(r):
    p = QPainterPath()
    p.arcMoveTo(r, 45)
    p.arcTo(r, 45, 270)
    p.closeSubpath()
    return _fill(p)


def _teardrop(r):
    u = _U(r)
    p = QPainterPath(u.p(1, 0))
    p.lineTo(u.p(1, 0.5))
    p.arcTo(r, 0, -270)
    p.closeSubpath()
    return _fill(p)


def _frame(r):
    p = QPainterPath()
    p.addRect(r)
    k = min(r.width(), r.height()) * 0.14
    p.addRect(r.adjusted(k, k, -k, -k))
    return _fill(p)


def _half_frame(r):
    u = _U(r)
    return _fill(u.poly([(0, 0), (1, 0), (0.8, 0.2), (0.2, 0.2), (0.2, 0.8), (0, 1)]))


def _l_shape(r):
    u = _U(r)
    return _fill(u.poly([(0, 0), (0.4, 0), (0.4, 0.6), (1, 0.6), (1, 1), (0, 1)]))


def _diag_stripe(r):
    u = _U(r)
    return _fill(u.poly([(0, 0.55), (0.55, 0), (1, 0), (0, 1)]))


def _plus(r):
    u = _U(r)
    a, b = 0.32, 0.68
    return _fill(u.poly([(a, 0), (b, 0), (b, a), (1, a), (1, b), (b, b), (b, 1), (a, 1), (a, b), (0, b), (0, a), (a, a)]))


def _plaque(r):
    u = _U(r)
    k = 0.16
    p = QPainterPath(u.p(k, 0))
    p.lineTo(u.p(1 - k, 0))
    p.quadTo(u.p(1 - k, k), u.p(1, k))
    p.lineTo(u.p(1, 1 - k))
    p.quadTo(u.p(1 - k, 1 - k), u.p(1 - k, 1))
    p.lineTo(u.p(k, 1))
    p.quadTo(u.p(k, 1 - k), u.p(0, 1 - k))
    p.lineTo(u.p(0, k))
    p.quadTo(u.p(k, k), u.p(k, 0))
    p.closeSubpath()
    return _fill(p)


def _can(r):
    u = _U(r)
    e = 0.18
    p = QPainterPath(u.p(0, e / 2))
    p.arcTo(u.rect(0, 0, 1, e), 180, -180)
    p.lineTo(u.p(1, 1 - e / 2))
    p.arcTo(u.rect(0, 1 - e, 1, e), 0, -180)
    p.closeSubpath()
    top = QPainterPath()
    top.addEllipse(u.rect(0, 0, 1, e))
    return _fill(p, top)


def _cube(r):
    u = _U(r)
    d = 0.22
    p = u.poly([(0, d), (d, 0), (1, 0), (1, 1 - d), (1 - d, 1), (0, 1)])
    ov = u.line((0, d), (1 - d, d), (1, 0))
    ov.addPath(u.line((1 - d, d), (1 - d, 1)))
    return _fill(p, ov)


def _bevel(r):
    u = _U(r)
    k = 0.14
    p = QPainterPath()
    p.addRect(r)
    ov = QPainterPath()
    ov.addRect(u.rect(k, k, 1 - 2 * k, 1 - 2 * k))
    for a, b in (((0, 0), (k, k)), ((1, 0), (1 - k, k)), ((0, 1), (k, 1 - k)), ((1, 1), (1 - k, 1 - k))):
        ov.addPath(u.line(a, b))
    return _fill(p, ov)


def _donut(r):
    p = QPainterPath()
    p.addEllipse(r)
    k = min(r.width(), r.height()) * 0.22
    p.addEllipse(r.adjusted(k, k, -k, -k))
    return _fill(p)


def _no_symbol(r):
    p = QPainterPath()
    p.addEllipse(r)
    k = min(r.width(), r.height()) * 0.16
    inner = r.adjusted(k, k, -k, -k)
    p.addEllipse(inner)
    c = r.center()
    bar = QPainterPath()
    bar.addRect(QRectF(c.x() - inner.width() / 2, c.y() - k / 2, inner.width(), k))
    bar = _rot(bar, r, 45)
    return _fill(p.united(bar.intersected(_ellipse(inner)[0])))


def _block_arc(r):
    p = QPainterPath()
    p.arcMoveTo(r, 180)
    p.arcTo(r, 180, -180)
    k = min(r.width(), r.height()) * 0.22
    inner = r.adjusted(k, k, -k, -k)
    p.arcTo(inner, 0, 180)
    p.closeSubpath()
    return _fill(p)


def _folded(r):
    u = _U(r)
    k = 0.2
    p = u.poly([(0, 0), (1, 0), (1, 1 - k), (1 - k, 1), (0, 1)])
    return _fill(p, u.line((1 - k, 1), (1 - k * 0.8, 1 - k * 0.8), (1, 1 - k)))


def _smiley(r):
    u = _U(r)
    p = QPainterPath()
    p.addEllipse(r)
    ov = u.ellipse(0.3, 0.3, 0.1, 0.12)
    ov.addPath(u.ellipse(0.6, 0.3, 0.1, 0.12))
    mouth = QPainterPath()
    mouth.arcMoveTo(u.rect(0.25, 0.3, 0.5, 0.45), 200)
    mouth.arcTo(u.rect(0.25, 0.3, 0.5, 0.45), 200, 140)
    ov.addPath(mouth)
    return _fill(p, ov)


def _heart(r):
    u = _U(r)
    p = QPainterPath(u.p(0.5, 1))
    p.cubicTo(u.p(-0.05, 0.55), u.p(0.05, -0.05), u.p(0.5, 0.25))
    p.cubicTo(u.p(0.95, -0.05), u.p(1.05, 0.55), u.p(0.5, 1))
    p.closeSubpath()
    return _fill(p)


def _lightning(r):
    u = _U(r)
    return _fill(u.poly([(0.38, 0), (0.62, 0.32), (0.52, 0.36), (0.8, 0.62), (0.7, 0.66), (1, 1), (0.42, 0.72),
                         (0.54, 0.68), (0.2, 0.45), (0.32, 0.4), (0, 0.18)]))


def _sun(r):
    sq = _square(r)
    u = _U(sq)
    p = u.ellipse(0.28, 0.28, 0.44, 0.44)
    for i in range(8):
        a = i * math.pi / 4
        tip = (0.5 + 0.5 * math.cos(a), 0.5 + 0.5 * math.sin(a))
        b1 = (0.5 + 0.3 * math.cos(a - 0.22), 0.5 + 0.3 * math.sin(a - 0.22))
        b2 = (0.5 + 0.3 * math.cos(a + 0.22), 0.5 + 0.3 * math.sin(a + 0.22))
        p = p.united(u.poly([b1, tip, b2]))
    return _fill(p)


def _moon(r):
    u = _U(r)
    p = QPainterPath(u.p(0.75, 0))
    p.arcTo(u.rect(0, 0, 1.5, 1), 90, 180)
    p.arcTo(u.rect(0.3, 0, 0.9, 1), 270, -180)
    p.closeSubpath()
    return _fill(p)


def _cloud(r):
    u = _U(r)
    p = QPainterPath()
    for x, y, w, h in ((0.05, 0.35, 0.35, 0.4), (0.2, 0.12, 0.38, 0.45), (0.45, 0.08, 0.38, 0.45),
                       (0.62, 0.3, 0.36, 0.42), (0.35, 0.45, 0.4, 0.45), (0.1, 0.5, 0.35, 0.38)):
        p = p.united(u.ellipse(x, y, w, h))
    return _fill(p)


def _arc(r):
    p = QPainterPath()
    p.arcMoveTo(r, 90)
    p.arcTo(r, 90, -90)
    return _open(p)


def _bracket_pair(r, brace: bool):
    u = _U(r)
    p = QPainterPath()
    for side in (0, 1):
        x0, x1 = (0.15, 0.0) if side == 0 else (0.85, 1.0)
        if brace:
            xm = 0.075 if side == 0 else 0.925
            p.moveTo(u.p(x0, 0))
            p.quadTo(u.p(xm, 0), u.p(xm, 0.15))
            p.lineTo(u.p(xm, 0.4))
            p.quadTo(u.p(xm, 0.5), u.p(x1, 0.5))
            p.quadTo(u.p(xm, 0.5), u.p(xm, 0.6))
            p.lineTo(u.p(xm, 0.85))
            p.quadTo(u.p(xm, 1), u.p(x0, 1))
        else:
            p.moveTo(u.p(x0, 0))
            p.quadTo(u.p(x1, 0), u.p(x1, 0.2))
            p.lineTo(u.p(x1, 0.8))
            p.quadTo(u.p(x1, 1), u.p(x0, 1))
    return _open(p)


def _bracket(r, side: str, brace: bool):
    u = _U(r)
    p = QPainterPath()
    x0, x1 = (1, 0) if side == "left" else (0, 1)
    if brace:
        xm = 0.5
        p.moveTo(u.p(x0, 0))
        p.quadTo(u.p(xm, 0), u.p(xm, 0.15))
        p.lineTo(u.p(xm, 0.4))
        p.quadTo(u.p(xm, 0.5), u.p(x1, 0.5))
        p.quadTo(u.p(xm, 0.5), u.p(xm, 0.6))
        p.lineTo(u.p(xm, 0.85))
        p.quadTo(u.p(xm, 1), u.p(x0, 1))
    else:
        p.moveTo(u.p(x0, 0))
        p.quadTo(u.p(x1, 0), u.p(x1, 0.2))
        p.lineTo(u.p(x1, 0.8))
        p.quadTo(u.p(x1, 1), u.p(x0, 1))
    return _open(p)


# ------------------------------------------------------------------ arrows
def _block_arrow(r, deg: float):
    """Right-pointing block arrow drawn in a box rotated by *deg* (keeps the box)."""
    horizontal = deg in (0, 180)
    box = r if horizontal else QRectF(r.center().x() - r.height() / 2, r.center().y() - r.width() / 2,
                                      r.height(), r.width())
    u = _U(box)
    head = min(0.45, box.height() / max(1.0, box.width()))
    p = u.poly([(0, 0.25), (1 - head, 0.25), (1 - head, 0), (1, 0.5), (1 - head, 1), (1 - head, 0.75), (0, 0.75)])
    return _fill(_rot(p, r, deg))


def _arrow_lr(r):
    u = _U(r)
    h = min(0.3, r.height() / max(1.0, r.width()) * 0.6)
    return _fill(u.poly([(0, 0.5), (h, 0), (h, 0.25), (1 - h, 0.25), (1 - h, 0), (1, 0.5), (1 - h, 1), (1 - h, 0.75),
                         (h, 0.75), (h, 1)]))


def _arrow_ud(r):
    u = _U(r)
    h = min(0.3, r.width() / max(1.0, r.height()) * 0.6)
    return _fill(u.poly([(0.5, 0), (1, h), (0.75, h), (0.75, 1 - h), (1, 1 - h), (0.5, 1), (0, 1 - h), (0.25, 1 - h),
                         (0.25, h), (0, h)]))


def _arrow_quad(r):
    u = _U(r)
    a, b, s, h = 0.4, 0.6, 0.2, 0.2
    return _fill(u.poly([(0.5, 0), (0.5 + s, h), (b, h), (b, a), (1 - h, a), (1 - h, a - s + 0.0), (1, 0.5),
                         (1 - h, b + s - 0.0), (1 - h, b), (b, b), (b, 1 - h), (0.5 + s, 1 - h), (0.5, 1),
                         (0.5 - s, 1 - h), (a, 1 - h), (a, b), (h, b), (h, b + s), (0, 0.5), (h, a - s), (h, a),
                         (a, a), (a, h), (0.5 - s, h)]))


def _arrow_lru(r):
    u = _U(r)
    return _fill(u.poly([(0.5, 0), (0.68, 0.2), (0.58, 0.2), (0.58, 0.6), (0.8, 0.6), (0.8, 0.45), (1, 0.75),
                         (0.8, 1.0), (0.8, 0.85), (0.2, 0.85), (0.2, 1.0), (0, 0.75), (0.2, 0.45), (0.2, 0.6),
                         (0.42, 0.6), (0.42, 0.2), (0.32, 0.2)]))


def _bent_arrow(r):
    u = _U(r)
    return _fill(u.poly([(0, 1), (0, 0.45), (0.05, 0.3), (0.2, 0.25), (0.7, 0.25), (0.7, 0), (1, 0.37), (0.7, 0.74),
                         (0.7, 0.5), (0.3, 0.5), (0.25, 0.55), (0.25, 1)]))


def _u_turn(r):
    u = _U(r)
    p = QPainterPath(u.p(0, 1))
    p.lineTo(u.p(0, 0.4))
    p.arcTo(u.rect(0, 0, 0.75, 0.8), 180, -180)
    p.lineTo(u.p(0.75, 0.55))
    p.lineTo(u.p(0.92, 0.55))
    p.lineTo(u.p(0.62, 0.85))
    p.lineTo(u.p(0.32, 0.55))
    p.lineTo(u.p(0.5, 0.55))
    p.lineTo(u.p(0.5, 0.4))
    p.arcTo(u.rect(0.25, 0.25, 0.25, 0.3), 0, 180)
    p.lineTo(u.p(0.25, 1))
    p.closeSubpath()
    return _fill(p)


def _bent_up(r):
    u = _U(r)
    return _fill(u.poly([(0, 0.7), (0.62, 0.7), (0.62, 0.3), (0.5, 0.3), (0.75, 0), (1, 0.3), (0.88, 0.3), (0.88, 1),
                         (0, 1)]))


def _left_up(r):
    u = _U(r)
    return _fill(u.poly([(0, 0.75), (0.25, 0.5), (0.25, 0.65), (0.65, 0.65), (0.65, 0.25), (0.5, 0.25), (0.75, 0),
                         (1, 0.25), (0.85, 0.25), (0.85, 0.85), (0.25, 0.85), (0.25, 1)]))


def _curved(r, mirror: bool):
    u = _U(r)
    p = QPainterPath(u.p(0, 1))
    p.cubicTo(u.p(0, 0.35), u.p(0.35, 0.18), u.p(0.7, 0.18))
    p.lineTo(u.p(0.7, 0))
    p.lineTo(u.p(1, 0.32))
    p.lineTo(u.p(0.7, 0.64))
    p.lineTo(u.p(0.7, 0.45))
    p.cubicTo(u.p(0.45, 0.45), u.p(0.3, 0.6), u.p(0.3, 1))
    p.closeSubpath()
    return _fill(_rot(p, r, 0, mirror))


def _striped(r):
    u = _U(r)
    p = u.poly([(0.22, 0.25), (0.7, 0.25), (0.7, 0), (1, 0.5), (0.7, 1), (0.7, 0.75), (0.22, 0.75)])
    p.addPath(u.poly([(0, 0.25), (0.05, 0.25), (0.05, 0.75), (0, 0.75)]))
    p.addPath(u.poly([(0.1, 0.25), (0.16, 0.25), (0.16, 0.75), (0.1, 0.75)]))
    return _fill(p)


def _notched(r):
    u = _U(r)
    return _fill(u.poly([(0, 0.25), (0.7, 0.25), (0.7, 0), (1, 0.5), (0.7, 1), (0.7, 0.75), (0, 0.75), (0.15, 0.5)]))


def _home_plate(r):
    u = _U(r)
    return _fill(u.poly([(0, 0), (0.75, 0), (1, 0.5), (0.75, 1), (0, 1)]))


def _chevron(r):
    u = _U(r)
    k = min(0.3, r.height() / max(1.0, r.width()) * 0.5)
    return _fill(u.poly([(0, 0), (1 - k, 0), (1, 0.5), (1 - k, 1), (0, 1), (k, 0.5)]))


def _arrow_callout(r, deg: float):
    horizontal = deg in (0, 180)
    box = r if horizontal else QRectF(r.center().x() - r.height() / 2, r.center().y() - r.width() / 2,
                                      r.height(), r.width())
    u = _U(box)
    p = u.poly([(0, 0), (0.62, 0), (0.62, 0.3), (0.78, 0.3), (0.78, 0.12), (1, 0.5), (0.78, 0.88), (0.78, 0.7),
                (0.62, 0.7), (0.62, 1), (0, 1)])
    return _fill(_rot(p, r, deg))


# ------------------------------------------------------------------ math
def _math(r, kind: str):
    u = _U(r)
    t = 0.16
    if kind == "minus":
        return _fill(u.poly([(0.05, 0.5 - t / 2), (0.95, 0.5 - t / 2), (0.95, 0.5 + t / 2), (0.05, 0.5 + t / 2)]))
    if kind == "plus":
        a, b = 0.5 - t / 2, 0.5 + t / 2
        return _fill(u.poly([(a, 0.05), (b, 0.05), (b, a), (0.95, a), (0.95, b), (b, b), (b, 0.95), (a, 0.95), (a, b),
                             (0.05, b), (0.05, a), (a, a)]))
    if kind == "multiply":
        bar = u.poly([(0.05, 0.5 - t / 2), (0.95, 0.5 - t / 2), (0.95, 0.5 + t / 2), (0.05, 0.5 + t / 2)])
        return _fill(_rot(bar, r, 45).united(_rot(bar, r, -45)))
    if kind == "divide":
        p = u.poly([(0.05, 0.5 - t / 2), (0.95, 0.5 - t / 2), (0.95, 0.5 + t / 2), (0.05, 0.5 + t / 2)])
        p.addPath(u.ellipse(0.42, 0.08, 0.16, 0.18))
        p.addPath(u.ellipse(0.42, 0.74, 0.16, 0.18))
        return _fill(p)
    eq = u.poly([(0.05, 0.25), (0.95, 0.25), (0.95, 0.25 + t), (0.05, 0.25 + t)])
    eq.addPath(u.poly([(0.05, 0.75 - t), (0.95, 0.75 - t), (0.95, 0.75), (0.05, 0.75)]))
    if kind == "equal":
        return _fill(eq)
    slash = u.poly([(0.62, 0.02), (0.74, 0.02), (0.38, 0.98), (0.26, 0.98)])
    return _fill(eq.united(slash))


# ------------------------------------------------------------------ flowchart
def _fc(r, kind: str):
    u = _U(r)
    if kind == "predefined":
        p = QPainterPath()
        p.addRect(r)
        return _fill(p, _join(u.line((0.12, 0), (0.12, 1)), u.line((0.88, 0), (0.88, 1))))
    if kind == "internal":
        p = QPainterPath()
        p.addRect(r)
        return _fill(p, _join(u.line((0.15, 0), (0.15, 1)), u.line((0, 0.18), (1, 0.18))))
    if kind == "document":
        p = QPainterPath(u.p(0, 0))
        p.lineTo(u.p(1, 0))
        p.lineTo(u.p(1, 0.82))
        p.cubicTo(u.p(0.75, 0.7), u.p(0.5, 1.0), u.p(0.25, 0.92))
        p.quadTo(u.p(0.1, 0.88), u.p(0, 0.9))
        p.closeSubpath()
        return _fill(p)
    if kind == "multidoc":
        back = u.poly([(0.12, 0), (1, 0), (1, 0.7), (0.12, 0.7)])
        mid = u.poly([(0.06, 0.07), (0.94, 0.07), (0.94, 0.77), (0.06, 0.77)])
        front = QPainterPath(u.p(0, 0.14))
        front.lineTo(u.p(0.88, 0.14))
        front.lineTo(u.p(0.88, 0.86))
        front.cubicTo(u.p(0.66, 0.76), u.p(0.44, 1.0), u.p(0.22, 0.94))
        front.quadTo(u.p(0.1, 0.9), u.p(0, 0.92))
        front.closeSubpath()
        return _fill(back.united(mid).united(front), _join(front))
    if kind == "terminator":
        p = QPainterPath()
        rad = r.height() / 2
        p.addRoundedRect(r, rad, rad)
        return _fill(p)
    if kind == "preparation":
        return _fill(u.poly([(0.15, 0), (0.85, 0), (1, 0.5), (0.85, 1), (0.15, 1), (0, 0.5)]))
    if kind == "manual_input":
        return _fill(u.poly([(0, 0.25), (1, 0), (1, 1), (0, 1)]))
    if kind == "manual_op":
        return _fill(u.poly([(0, 0), (1, 0), (0.8, 1), (0.2, 1)]))
    if kind == "connector":
        return _ellipse(_square(r))
    if kind == "offpage":
        return _fill(u.poly([(0, 0), (1, 0), (1, 0.7), (0.5, 1), (0, 0.7)]))
    if kind == "card":
        return _fill(u.poly([(0.2, 0), (1, 0), (1, 1), (0, 1), (0, 0.25)]))
    if kind == "tape":
        p = QPainterPath(u.p(0, 0.1))
        p.cubicTo(u.p(0.25, -0.1), u.p(0.25, 0.3), u.p(0.5, 0.1))
        p.cubicTo(u.p(0.75, -0.1), u.p(0.75, 0.3), u.p(1, 0.1))
        p.lineTo(u.p(1, 0.9))
        p.cubicTo(u.p(0.75, 1.1), u.p(0.75, 0.7), u.p(0.5, 0.9))
        p.cubicTo(u.p(0.25, 1.1), u.p(0.25, 0.7), u.p(0, 0.9))
        p.closeSubpath()
        return _fill(p)
    if kind in ("summing", "or"):
        sq = _square(r)
        su = _U(sq)
        p = QPainterPath()
        p.addEllipse(sq)
        if kind == "or":
            ov = _join(su.line((0.5, 0), (0.5, 1)), su.line((0, 0.5), (1, 0.5)))
        else:
            d = 0.5 - 0.5 / math.sqrt(2)
            ov = _join(su.line((d, d), (1 - d, 1 - d)), su.line((1 - d, d), (d, 1 - d)))
        return _fill(p, ov)
    if kind == "collate":
        return _fill(u.poly([(0, 0), (1, 0), (0, 1), (1, 1)]))
    if kind == "sort":
        return _fill(u.poly([(0.5, 0), (1, 0.5), (0.5, 1), (0, 0.5)]), u.line((0, 0.5), (1, 0.5)))
    if kind == "extract":
        return _fill(u.poly([(0.5, 0), (1, 1), (0, 1)]))
    if kind == "merge":
        return _fill(u.poly([(0, 0), (1, 0), (0.5, 1)]))
    if kind == "stored":
        p = QPainterPath(u.p(0.15, 0))
        p.lineTo(u.p(1, 0))
        p.quadTo(u.p(0.85, 0.5), u.p(1, 1))
        p.lineTo(u.p(0.15, 1))
        p.quadTo(u.p(-0.05, 0.5), u.p(0.15, 0))
        p.closeSubpath()
        return _fill(p)
    if kind == "delay":
        p = QPainterPath(u.p(0, 0))
        p.lineTo(u.p(0.5, 0))
        p.arcTo(u.rect(0, 0, 1, 1), 90, -180)
        p.lineTo(u.p(0, 1))
        p.closeSubpath()
        return _fill(p)
    if kind == "disk":
        return _can(r)
    if kind == "direct":
        horiz = QRectF(r.center().x() - r.height() / 2, r.center().y() - r.width() / 2, r.height(), r.width())
        path, ov, _o = _can(horiz)
        return _fill(_rot(path, r, 90), _rot(ov, r, 90))
    if kind == "display":
        p = QPainterPath(u.p(0, 0.5))
        p.lineTo(u.p(0.18, 0))
        p.lineTo(u.p(0.82, 0))
        p.quadTo(u.p(1.05, 0.5), u.p(0.82, 1))
        p.lineTo(u.p(0.18, 1))
        p.closeSubpath()
        return _fill(p)
    p = QPainterPath()
    p.addRect(r)
    return _fill(p)


def _join(*paths: QPainterPath) -> QPainterPath:
    out = QPainterPath()
    for p in paths:
        out.addPath(p)
    return out


# ------------------------------------------------------------------ stars & ribbons
def _star_shape(r, n: int, inner: float):
    return _fill(_U(r).poly(_star(n, inner)))


def _explosion(r, seed: int):
    u = _U(r)
    pts = []
    k = 12
    for i in range(2 * k):
        a = -math.pi / 2 + i * math.pi / k
        rad = (0.5 if i % 2 == 0 else 0.28) * (1 - 0.18 * ((i * (seed + 3)) % 5) / 4)
        pts.append((0.5 + rad * math.cos(a), 0.5 + rad * math.sin(a)))
    return _fill(u.poly(pts))


def _ribbon(r, up: bool):
    u = _U(r)
    p = u.poly([(0.2, 0.15), (0.8, 0.15), (0.8, 0.75), (0.2, 0.75)])
    left = u.poly([(0, 0.35), (0.25, 0.35), (0.25, 0.95), (0, 0.95), (0.08, 0.65)])
    right = u.poly([(1, 0.35), (0.75, 0.35), (0.75, 0.95), (1, 0.95), (0.92, 0.65)])
    path = left.united(right).united(p)
    if up:
        path = QTransform().translate(0, r.y() * 2 + r.height()).scale(1, -1).map(path)
    return _fill(path)


def _scroll(r, vertical: bool):
    u = _U(r)
    if vertical:
        p = u.poly([(0.15, 0.08), (0.95, 0.08), (0.95, 0.92), (0.85, 1), (0.05, 1), (0.05, 0.12)])
        ov = _join(u.ellipse(0.05, 0, 0.2, 0.16), u.line((0.85, 1), (0.85, 0.86), (0.95, 0.86)))
    else:
        p = u.poly([(0.08, 0.15), (0.92, 0.05), (1, 0.12), (1, 0.85), (0.92, 0.95), (0.08, 0.95), (0, 0.88), (0, 0.22)])
        ov = _join(u.ellipse(0, 0.08, 0.16, 0.2), u.ellipse(0.84, 0.75, 0.16, 0.2))
    return _fill(p, ov)


def _wave(r, double: bool):
    u = _U(r)
    amp = 0.12
    p = QPainterPath(u.p(0, amp))
    if double:
        p.cubicTo(u.p(0.15, -amp), u.p(0.35, 3 * amp), u.p(0.5, amp))
        p.cubicTo(u.p(0.65, -amp), u.p(0.85, 3 * amp), u.p(1, amp))
    else:
        p.cubicTo(u.p(0.33, -amp * 2), u.p(0.66, amp * 4), u.p(1, amp))
    p.lineTo(u.p(1, 1 - amp))
    if double:
        p.cubicTo(u.p(0.85, 1 + amp), u.p(0.65, 1 - 3 * amp), u.p(0.5, 1 - amp))
        p.cubicTo(u.p(0.35, 1 + amp), u.p(0.15, 1 - 3 * amp), u.p(0, 1 - amp))
    else:
        p.cubicTo(u.p(0.66, 1 + amp * 2), u.p(0.33, 1 - amp * 4), u.p(0, 1 - amp))
    p.closeSubpath()
    return _fill(p)


# ------------------------------------------------------------------ callouts
def _callout(r, kind: str):
    u = _U(r)
    tail = u.poly([(0.2, 0.7), (0.38, 0.7), (0.1, 1.0)])
    if kind == "rect":
        body = u.poly([(0, 0), (1, 0), (1, 0.75), (0, 0.75)])
        return _fill(body.united(tail))
    if kind == "round":
        body = QPainterPath()
        rad = min(r.width(), r.height()) * 0.12
        body.addRoundedRect(u.rect(0, 0, 1, 0.78), rad, rad)
        return _fill(body.united(u.poly([(0.18, 0.7), (0.36, 0.7), (0.12, 1)])))
    if kind == "oval":
        body = u.ellipse(0, 0, 1, 0.8)
        return _fill(body.united(u.poly([(0.22, 0.62), (0.4, 0.72), (0.08, 1)])))
    if kind == "cloud":
        body = _cloud(u.rect(0, 0, 1, 0.8))[0]
        body.addPath(u.ellipse(0.12, 0.82, 0.08, 0.08))
        body.addPath(u.ellipse(0.04, 0.92, 0.05, 0.05))
        return _fill(body)
    # line callouts: a box and a pointer line (1, 2 or 3 segments)
    body = QPainterPath()
    body.addRect(u.rect(0.35, 0, 0.65, 0.6))
    n = int(kind[-1])
    pts = {1: [(0.35, 0.3), (0.0, 1.0)], 2: [(0.35, 0.3), (0.2, 0.3), (0.0, 1.0)],
           3: [(0.35, 0.3), (0.2, 0.3), (0.2, 0.8), (0.0, 1.0)]}[n]
    return _fill(body, u.line(*pts))


# ------------------------------------------------------------------ action buttons
def _button(r, icon: str):
    u = _U(r)
    p = QPainterPath()
    p.addRect(r)
    k = 0.08
    ov = QPainterPath()
    ov.addRect(u.rect(k, k, 1 - 2 * k, 1 - 2 * k))
    sq = _square(u.rect(0.22, 0.22, 0.56, 0.56))
    s = _U(sq)
    if icon == "back":
        ov.addPath(s.poly([(0.85, 0.1), (0.85, 0.9), (0.15, 0.5)]))
    elif icon == "forward":
        ov.addPath(s.poly([(0.15, 0.1), (0.15, 0.9), (0.85, 0.5)]))
    elif icon == "begin":
        ov.addPath(s.poly([(0.85, 0.1), (0.85, 0.9), (0.3, 0.5)]))
        ov.addPath(s.poly([(0.12, 0.1), (0.24, 0.1), (0.24, 0.9), (0.12, 0.9)]))
    elif icon == "end":
        ov.addPath(s.poly([(0.15, 0.1), (0.15, 0.9), (0.7, 0.5)]))
        ov.addPath(s.poly([(0.76, 0.1), (0.88, 0.1), (0.88, 0.9), (0.76, 0.9)]))
    elif icon == "home":
        ov.addPath(s.poly([(0.5, 0.05), (0.95, 0.45), (0.82, 0.45), (0.82, 0.95), (0.18, 0.95), (0.18, 0.45),
                           (0.05, 0.45)]))
    elif icon == "info":
        ov.addPath(s.ellipse(0, 0, 1, 1))
        ov.addPath(s.ellipse(0.44, 0.18, 0.12, 0.12))
        ov.addPath(s.poly([(0.44, 0.38), (0.56, 0.38), (0.56, 0.82), (0.44, 0.82)]))
    elif icon == "return":
        ov.addPath(s.line((0.85, 0.15), (0.85, 0.7), (0.25, 0.7)))
        ov.addPath(s.poly([(0.3, 0.5), (0.3, 0.9), (0.05, 0.7)]))
    elif icon == "movie":
        ov.addPath(s.poly([(0.05, 0.25), (0.7, 0.25), (0.7, 0.75), (0.05, 0.75)]))
        ov.addPath(s.poly([(0.7, 0.45), (0.95, 0.25), (0.95, 0.75), (0.7, 0.55)]))
    elif icon == "document":
        ov.addPath(s.poly([(0.2, 0.05), (0.65, 0.05), (0.85, 0.25), (0.85, 0.95), (0.2, 0.95)]))
    elif icon == "sound":
        ov.addPath(s.poly([(0.05, 0.35), (0.3, 0.35), (0.55, 0.1), (0.55, 0.9), (0.3, 0.65), (0.05, 0.65)]))
        ov.addPath(s.line((0.7, 0.3), (0.95, 0.15)))
        ov.addPath(s.line((0.7, 0.5), (0.98, 0.5)))
        ov.addPath(s.line((0.7, 0.7), (0.95, 0.85)))
    elif icon == "help":
        q = QPainterPath()
        q.arcMoveTo(s.rect(0.2, 0.05, 0.6, 0.5), 160)
        q.arcTo(s.rect(0.2, 0.05, 0.6, 0.5), 160, -230)
        q.lineTo(s.p(0.5, 0.7))
        ov.addPath(q)
        ov.addPath(s.ellipse(0.44, 0.82, 0.12, 0.12))
    return _fill(p, ov)


# ------------------------------------------------------------------ lines
def _line(r, kind: str):
    u = _U(r)
    if kind == "elbow":
        return _open(u.line((0, 0.15), (0.5, 0.15), (0.5, 0.85), (1, 0.85)))
    if kind == "curve":
        p = QPainterPath(u.p(0, 0.85))
        p.cubicTo(u.p(0.35, -0.3), u.p(0.65, 1.3), u.p(1, 0.15))
        return _open(p)
    if kind == "diag":
        return _open(u.line((0, 0), (1, 1)))
    return _open(u.line((0, 0.5), (1, 0.5)))


# ------------------------------------------------------------------ catalogue
_C_BASIC, _C_ARROWS, _C_MATH, _C_CHARTS, _C_STARS, _C_CALLOUTS, _C_BUTTONS, _C_LINES = (
    "basic", "arrows", "math", "charts", "stars", "callouts", "buttons", "lines")

CATEGORIES = {
    _C_BASIC: tr("Hình cơ bản"),
    _C_ARROWS: tr("Mũi tên khối"),
    _C_MATH: tr("Toán học"),
    _C_CHARTS: tr("Lưu đồ"),
    _C_STARS: tr("Sao và băng rôn"),
    _C_CALLOUTS: tr("Chú thích"),
    _C_BUTTONS: tr("Nút"),
    _C_LINES: tr("Đường kẻ"),
}

_DEFS: list[tuple[str, str, str, Callable[[QRectF], Geometry]]] = [
    # key, category, label, geometry
    ("rect", _C_BASIC, tr("Hình chữ nhật"), _rect),
    ("rounded", _C_BASIC, tr("Chữ nhật bo góc"), _rounded),
    ("ellipse", _C_BASIC, tr("Hình elip"), _ellipse),
    ("triangle", _C_BASIC, tr("Tam giác"), lambda r: _fill(_U(r).poly([(0.5, 0), (1, 1), (0, 1)]))),
    ("rtriangle", _C_BASIC, tr("Tam giác vuông"), lambda r: _fill(_U(r).poly([(0, 0), (1, 1), (0, 1)]))),
    ("parallelogram", _C_BASIC, tr("Hình bình hành"), lambda r: _fill(_U(r).poly([(0.22, 0), (1, 0), (0.78, 1), (0, 1)]))),
    ("trapezoid", _C_BASIC, tr("Hình thang"), lambda r: _fill(_U(r).poly([(0.22, 0), (0.78, 0), (1, 1), (0, 1)]))),
    ("diamond", _C_BASIC, tr("Hình thoi"), lambda r: _fill(_U(r).poly([(0.5, 0), (1, 0.5), (0.5, 1), (0, 0.5)]))),
    ("pentagon", _C_BASIC, tr("Ngũ giác"), lambda r: _fill(_U(r).poly(_regular(5)))),
    ("hexagon", _C_BASIC, tr("Lục giác"), lambda r: _fill(_U(r).poly(_regular(6, 0)))),
    ("heptagon", _C_BASIC, tr("Thất giác"), lambda r: _fill(_U(r).poly(_regular(7)))),
    ("octagon", _C_BASIC, tr("Bát giác"), lambda r: _fill(_U(r).poly(_regular(8, math.pi / 8)))),
    ("decagon", _C_BASIC, tr("Thập giác"), lambda r: _fill(_U(r).poly(_regular(10)))),
    ("dodecagon", _C_BASIC, tr("Thập nhị giác"), lambda r: _fill(_U(r).poly(_regular(12)))),
    ("pie", _C_BASIC, tr("Hình quạt"), _pie),
    ("chord", _C_BASIC, tr("Dây cung"), _chord),
    ("teardrop", _C_BASIC, tr("Giọt nước"), _teardrop),
    ("frame", _C_BASIC, tr("Khung"), _frame),
    ("half_frame", _C_BASIC, tr("Nửa khung"), _half_frame),
    ("l_shape", _C_BASIC, tr("Hình chữ L"), _l_shape),
    ("diag_stripe", _C_BASIC, tr("Sọc chéo"), _diag_stripe),
    ("plus", _C_BASIC, tr("Chữ thập"), _plus),
    ("plaque", _C_BASIC, tr("Tấm biển"), _plaque),
    ("can", _C_BASIC, tr("Hình trụ"), _can),
    ("cube", _C_BASIC, tr("Hình hộp"), _cube),
    ("bevel", _C_BASIC, tr("Vát cạnh"), _bevel),
    ("donut", _C_BASIC, tr("Vành khuyên"), _donut),
    ("no_symbol", _C_BASIC, tr("Biển cấm"), _no_symbol),
    ("block_arc", _C_BASIC, tr("Cung khối"), _block_arc),
    ("folded", _C_BASIC, tr("Góc gấp"), _folded),
    ("smiley", _C_BASIC, tr("Mặt cười"), _smiley),
    ("heart", _C_BASIC, tr("Trái tim"), _heart),
    ("lightning", _C_BASIC, tr("Tia chớp"), _lightning),
    ("sun", _C_BASIC, tr("Mặt trời"), _sun),
    ("moon", _C_BASIC, tr("Mặt trăng"), _moon),
    ("cloud", _C_BASIC, tr("Đám mây"), _cloud),
    ("arc", _C_BASIC, tr("Cung tròn"), _arc),
    ("double_bracket", _C_BASIC, tr("Cặp ngoặc tròn"), lambda r: _bracket_pair(r, False)),
    ("double_brace", _C_BASIC, tr("Cặp ngoặc nhọn"), lambda r: _bracket_pair(r, True)),
    ("left_bracket", _C_BASIC, tr("Ngoặc trái"), lambda r: _bracket(r, "left", False)),
    ("right_bracket", _C_BASIC, tr("Ngoặc phải"), lambda r: _bracket(r, "right", False)),
    ("left_brace", _C_BASIC, tr("Ngoặc nhọn trái"), lambda r: _bracket(r, "left", True)),
    ("right_brace", _C_BASIC, tr("Ngoặc nhọn phải"), lambda r: _bracket(r, "right", True)),
    # arrows
    ("arrow_right", _C_ARROWS, tr("Mũi tên phải"), lambda r: _block_arrow(r, 0)),
    ("arrow_left", _C_ARROWS, tr("Mũi tên trái"), lambda r: _block_arrow(r, 180)),
    ("arrow_up", _C_ARROWS, tr("Mũi tên lên"), lambda r: _block_arrow(r, -90)),
    ("arrow_down", _C_ARROWS, tr("Mũi tên xuống"), lambda r: _block_arrow(r, 90)),
    ("arrow_lr", _C_ARROWS, tr("Mũi tên trái-phải"), _arrow_lr),
    ("arrow_ud", _C_ARROWS, tr("Mũi tên lên-xuống"), _arrow_ud),
    ("arrow_quad", _C_ARROWS, tr("Mũi tên bốn hướng"), _arrow_quad),
    ("arrow_lru", _C_ARROWS, tr("Mũi tên trái-phải-lên"), _arrow_lru),
    ("bent_arrow", _C_ARROWS, tr("Mũi tên gập"), _bent_arrow),
    ("u_turn", _C_ARROWS, tr("Mũi tên quay đầu"), _u_turn),
    ("left_up", _C_ARROWS, tr("Mũi tên trái-lên"), _left_up),
    ("bent_up", _C_ARROWS, tr("Mũi tên gập lên"), _bent_up),
    ("curved_right", _C_ARROWS, tr("Mũi tên cong phải"), lambda r: _curved(r, False)),
    ("curved_left", _C_ARROWS, tr("Mũi tên cong trái"), lambda r: _curved(r, True)),
    ("striped_right", _C_ARROWS, tr("Mũi tên sọc"), _striped),
    ("notched_right", _C_ARROWS, tr("Mũi tên khía"), _notched),
    ("home_plate", _C_ARROWS, tr("Ngũ giác mũi tên"), _home_plate),
    ("chevron", _C_ARROWS, tr("Mũi tên khối (chevron)"), _chevron),
    ("callout_right", _C_ARROWS, tr("Chú thích mũi tên phải"), lambda r: _arrow_callout(r, 0)),
    ("callout_left", _C_ARROWS, tr("Chú thích mũi tên trái"), lambda r: _arrow_callout(r, 180)),
    ("callout_up", _C_ARROWS, tr("Chú thích mũi tên lên"), lambda r: _arrow_callout(r, -90)),
    ("callout_down", _C_ARROWS, tr("Chú thích mũi tên xuống"), lambda r: _arrow_callout(r, 90)),
    # math
    ("math_plus", _C_MATH, tr("Dấu cộng"), lambda r: _math(r, "plus")),
    ("math_minus", _C_MATH, tr("Dấu trừ"), lambda r: _math(r, "minus")),
    ("math_multiply", _C_MATH, tr("Dấu nhân"), lambda r: _math(r, "multiply")),
    ("math_divide", _C_MATH, tr("Dấu chia"), lambda r: _math(r, "divide")),
    ("math_equal", _C_MATH, tr("Dấu bằng"), lambda r: _math(r, "equal")),
    ("math_not_equal", _C_MATH, tr("Dấu khác"), lambda r: _math(r, "not_equal")),
    # flowchart
    ("fc_process", _C_CHARTS, tr("Lưu đồ: Xử lý"), _rect),
    ("fc_alt", _C_CHARTS, tr("Lưu đồ: Xử lý thay thế"), _rounded),
    ("fc_decision", _C_CHARTS, tr("Lưu đồ: Quyết định"), lambda r: _fill(_U(r).poly([(0.5, 0), (1, 0.5), (0.5, 1), (0, 0.5)]))),
    ("fc_data", _C_CHARTS, tr("Lưu đồ: Dữ liệu"), lambda r: _fill(_U(r).poly([(0.2, 0), (1, 0), (0.8, 1), (0, 1)]))),
    ("fc_predefined", _C_CHARTS, tr("Lưu đồ: Xử lý định sẵn"), lambda r: _fc(r, "predefined")),
    ("fc_internal", _C_CHARTS, tr("Lưu đồ: Lưu trữ trong"), lambda r: _fc(r, "internal")),
    ("fc_document", _C_CHARTS, tr("Lưu đồ: Tài liệu"), lambda r: _fc(r, "document")),
    ("fc_multidoc", _C_CHARTS, tr("Lưu đồ: Nhiều tài liệu"), lambda r: _fc(r, "multidoc")),
    ("fc_terminator", _C_CHARTS, tr("Lưu đồ: Bắt đầu/Kết thúc"), lambda r: _fc(r, "terminator")),
    ("fc_preparation", _C_CHARTS, tr("Lưu đồ: Chuẩn bị"), lambda r: _fc(r, "preparation")),
    ("fc_manual_input", _C_CHARTS, tr("Lưu đồ: Nhập thủ công"), lambda r: _fc(r, "manual_input")),
    ("fc_manual_op", _C_CHARTS, tr("Lưu đồ: Thao tác thủ công"), lambda r: _fc(r, "manual_op")),
    ("fc_connector", _C_CHARTS, tr("Lưu đồ: Điểm nối"), lambda r: _fc(r, "connector")),
    ("fc_offpage", _C_CHARTS, tr("Lưu đồ: Nối sang trang"), lambda r: _fc(r, "offpage")),
    ("fc_card", _C_CHARTS, tr("Lưu đồ: Thẻ"), lambda r: _fc(r, "card")),
    ("fc_tape", _C_CHARTS, tr("Lưu đồ: Băng đục lỗ"), lambda r: _fc(r, "tape")),
    ("fc_summing", _C_CHARTS, tr("Lưu đồ: Điểm tổng"), lambda r: _fc(r, "summing")),
    ("fc_or", _C_CHARTS, tr("Lưu đồ: Hoặc"), lambda r: _fc(r, "or")),
    ("fc_collate", _C_CHARTS, tr("Lưu đồ: Đối chiếu"), lambda r: _fc(r, "collate")),
    ("fc_sort", _C_CHARTS, tr("Lưu đồ: Sắp xếp"), lambda r: _fc(r, "sort")),
    ("fc_extract", _C_CHARTS, tr("Lưu đồ: Trích xuất"), lambda r: _fc(r, "extract")),
    ("fc_merge", _C_CHARTS, tr("Lưu đồ: Hợp nhất"), lambda r: _fc(r, "merge")),
    ("fc_stored", _C_CHARTS, tr("Lưu đồ: Dữ liệu lưu trữ"), lambda r: _fc(r, "stored")),
    ("fc_delay", _C_CHARTS, tr("Lưu đồ: Trì hoãn"), lambda r: _fc(r, "delay")),
    ("fc_disk", _C_CHARTS, tr("Lưu đồ: Đĩa từ"), lambda r: _fc(r, "disk")),
    ("fc_direct", _C_CHARTS, tr("Lưu đồ: Lưu trữ truy cập trực tiếp"), lambda r: _fc(r, "direct")),
    ("fc_display", _C_CHARTS, tr("Lưu đồ: Hiển thị"), lambda r: _fc(r, "display")),
    # stars & ribbons
    ("explosion1", _C_STARS, tr("Vụ nổ 1"), lambda r: _explosion(r, 1)),
    ("explosion2", _C_STARS, tr("Vụ nổ 2"), lambda r: _explosion(r, 2)),
    ("star4", _C_STARS, tr("Sao 4 cánh"), lambda r: _star_shape(r, 4, 0.38)),
    ("star", _C_STARS, tr("Ngôi sao 5 cánh"), lambda r: _star_shape(r, 5, 0.4)),
    ("star6", _C_STARS, tr("Sao 6 cánh"), lambda r: _star_shape(r, 6, 0.55)),
    ("star7", _C_STARS, tr("Sao 7 cánh"), lambda r: _star_shape(r, 7, 0.6)),
    ("star8", _C_STARS, tr("Sao 8 cánh"), lambda r: _star_shape(r, 8, 0.7)),
    ("star10", _C_STARS, tr("Sao 10 cánh"), lambda r: _star_shape(r, 10, 0.75)),
    ("star12", _C_STARS, tr("Sao 12 cánh"), lambda r: _star_shape(r, 12, 0.78)),
    ("star16", _C_STARS, tr("Sao 16 cánh"), lambda r: _star_shape(r, 16, 0.82)),
    ("star24", _C_STARS, tr("Sao 24 cánh"), lambda r: _star_shape(r, 24, 0.85)),
    ("star32", _C_STARS, tr("Sao 32 cánh"), lambda r: _star_shape(r, 32, 0.88)),
    ("ribbon_down", _C_STARS, tr("Băng rôn hướng xuống"), lambda r: _ribbon(r, False)),
    ("ribbon_up", _C_STARS, tr("Băng rôn hướng lên"), lambda r: _ribbon(r, True)),
    ("scroll_v", _C_STARS, tr("Cuộn giấy dọc"), lambda r: _scroll(r, True)),
    ("scroll_h", _C_STARS, tr("Cuộn giấy ngang"), lambda r: _scroll(r, False)),
    ("wave", _C_STARS, tr("Sóng"), lambda r: _wave(r, False)),
    ("double_wave", _C_STARS, tr("Sóng đôi"), lambda r: _wave(r, True)),
    # callouts
    ("callout_rect", _C_CALLOUTS, tr("Chú thích hình chữ nhật"), lambda r: _callout(r, "rect")),
    ("callout", _C_CALLOUTS, tr("Chú thích lời nói"), lambda r: _callout(r, "round")),
    ("callout_oval", _C_CALLOUTS, tr("Chú thích hình elip"), lambda r: _callout(r, "oval")),
    ("callout_cloud", _C_CALLOUTS, tr("Chú thích đám mây"), lambda r: _callout(r, "cloud")),
    ("line_callout1", _C_CALLOUTS, tr("Chú thích đường 1"), lambda r: _callout(r, "line1")),
    ("line_callout2", _C_CALLOUTS, tr("Chú thích đường 2"), lambda r: _callout(r, "line2")),
    ("line_callout3", _C_CALLOUTS, tr("Chú thích đường 3"), lambda r: _callout(r, "line3")),
    # buttons
    ("btn_back", _C_BUTTONS, tr("Nút: Lùi"), lambda r: _button(r, "back")),
    ("btn_forward", _C_BUTTONS, tr("Nút: Tiến"), lambda r: _button(r, "forward")),
    ("btn_begin", _C_BUTTONS, tr("Nút: Đầu"), lambda r: _button(r, "begin")),
    ("btn_end", _C_BUTTONS, tr("Nút: Cuối"), lambda r: _button(r, "end")),
    ("btn_home", _C_BUTTONS, tr("Nút: Trang chủ"), lambda r: _button(r, "home")),
    ("btn_info", _C_BUTTONS, tr("Nút: Thông tin"), lambda r: _button(r, "info")),
    ("btn_return", _C_BUTTONS, tr("Nút: Quay lại"), lambda r: _button(r, "return")),
    ("btn_movie", _C_BUTTONS, tr("Nút: Phim"), lambda r: _button(r, "movie")),
    ("btn_document", _C_BUTTONS, tr("Nút: Tài liệu"), lambda r: _button(r, "document")),
    ("btn_sound", _C_BUTTONS, tr("Nút: Âm thanh"), lambda r: _button(r, "sound")),
    ("btn_help", _C_BUTTONS, tr("Nút: Trợ giúp"), lambda r: _button(r, "help")),
    ("btn_blank", _C_BUTTONS, tr("Nút: Trống"), lambda r: _button(r, "blank")),
    # lines
    ("line", _C_LINES, tr("Đường thẳng"), lambda r: _line(r, "line")),
    ("arrow_line", _C_LINES, tr("Đường mũi tên"), lambda r: _line(r, "line")),
    ("double_arrow_line", _C_LINES, tr("Đường mũi tên hai đầu"), lambda r: _line(r, "line")),
    ("elbow", _C_LINES, tr("Đường gấp khúc"), lambda r: _line(r, "elbow")),
    ("elbow_arrow", _C_LINES, tr("Đường gấp khúc có mũi tên"), lambda r: _line(r, "elbow")),
    ("curve", _C_LINES, tr("Đường cong"), lambda r: _line(r, "curve")),
    ("curve_arrow", _C_LINES, tr("Đường cong có mũi tên"), lambda r: _line(r, "curve")),
]

SHAPES: dict[str, tuple[str, str, Callable[[QRectF], Geometry]]] = {k: (c, label, fn) for k, c, label, fn in _DEFS}
LINE_SHAPES = {k for k, (c, _l, _f) in SHAPES.items() if c == _C_LINES}
ARROW_END = {"arrow_line": (False, True), "double_arrow_line": (True, True), "elbow_arrow": (False, True),
             "curve_arrow": (False, True)}
_recent: list[str] = []
RECENT_MAX = 12


def label(key: str) -> str:
    return SHAPES.get(key, ("", key, None))[1]


def by_category(cat: str) -> list[str]:
    return [k for k, (c, _l, _f) in SHAPES.items() if c == cat]


def geometry(key: str, r: QRectF) -> Geometry:
    fn = SHAPES.get(key, SHAPES["rect"])[2]
    return fn(r)


def remember(key: str) -> None:
    if key in SHAPES:
        if key in _recent:
            _recent.remove(key)
        _recent.insert(0, key)
        del _recent[RECENT_MAX:]


def recent() -> list[str]:
    return list(_recent)


def default_size(key: str) -> tuple[int, int]:
    if key in LINE_SHAPES:
        return (200, 24) if key in ("line", "arrow_line", "double_arrow_line") else (200, 100)
    cat = SHAPES.get(key, ("basic",))[0]
    if cat == _C_ARROWS and key in ("arrow_up", "arrow_down", "arrow_ud", "callout_up", "callout_down"):
        return 100, 160
    if cat == _C_MATH or key in ("ellipse", "pentagon", "hexagon", "heptagon", "octagon", "decagon", "dodecagon",
                                 "donut", "no_symbol", "smiley", "sun", "fc_connector", "fc_summing", "fc_or") \
            or key.startswith("star") or key.startswith("btn_") or key.startswith("explosion"):
        return 120, 120
    return 160, 100


def draw_arrow_head(p: QPainter, tip: QPointF, frm: QPointF, size: float, color: QColor) -> None:
    ang = math.atan2(tip.y() - frm.y(), tip.x() - frm.x())
    left = QPointF(tip.x() - size * math.cos(ang - 0.45), tip.y() - size * math.sin(ang - 0.45))
    right = QPointF(tip.x() - size * math.cos(ang + 0.45), tip.y() - size * math.sin(ang + 0.45))
    p.save()
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(color)
    p.drawPolygon(QPolygonF([tip, left, right]))
    p.restore()


def path_ends(path: QPainterPath) -> tuple[QPointF, QPointF, QPointF, QPointF]:
    """(start, point after start, end, point before end) of an open path, for arrow heads."""
    n = path.elementCount()
    pts = [QPointF(path.elementAt(i).x, path.elementAt(i).y) for i in range(n)]
    start = pts[0]
    end = pts[-1]
    after = path.pointAtPercent(0.05)
    before = path.pointAtPercent(0.95)
    return start, after, end, before


def icon(key: str, size: int = 22, color: str = "#3C4656") -> QIcon:
    """Outline icon of a shape for the gallery."""
    dpr = 2.0
    pix = QPixmap(int(size * dpr), int(size * dpr))
    pix.setDevicePixelRatio(dpr)
    pix.fill(Qt.GlobalColor.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    pen = QPen(QColor(color), 1.2)
    pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
    p.setPen(pen)
    p.setBrush(Qt.BrushStyle.NoBrush)
    pad = 3.0
    r = QRectF(pad, pad, size - 2 * pad, size - 2 * pad)
    w, h = default_size(key)
    if w > h * 1.3 and key not in LINE_SHAPES:
        r = QRectF(pad, size / 2 - (size - 2 * pad) * h / w / 2, size - 2 * pad, (size - 2 * pad) * h / w)
    elif h > w * 1.3:
        r = QRectF(size / 2 - (size - 2 * pad) * w / h / 2, pad, (size - 2 * pad) * w / h, size - 2 * pad)
    if key in ("line", "arrow_line", "double_arrow_line"):
        r = QRectF(pad, pad, size - 2 * pad, size - 2 * pad)
        path = _U(r).line((0, 1), (1, 0))
        fill, ov, is_open = path, None, True
    else:
        fill, ov, is_open = geometry(key, r)
    p.drawPath(fill)
    if ov is not None:
        p.drawPath(ov)
    if key in ARROW_END:
        s, a, e, b = path_ends(fill)
        first, last = ARROW_END[key]
        if last:
            draw_arrow_head(p, e, b, 5, QColor(color))
        if first:
            draw_arrow_head(p, s, a, 5, QColor(color))
    p.end()
    return QIcon(pix)


ICON_SIZE = QSize(22, 22)
