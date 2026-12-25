"""Line icons drawn with QPainter (original artwork, no image files or third-party icon sets)."""
from __future__ import annotations

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QIcon, QIconEngine, QPainter, QPainterPath, QPen, QPixmap
from PySide6.QtWidgets import QApplication

_cache: dict[tuple[str, str, int], QIcon] = {}


def _default_color() -> str:
    app = QApplication.instance()
    return app.palette().windowText().color().name() if app else "#1F2937"


class _LineIconEngine(QIconEngine):
    """Draws the icon when it is painted, in the current theme's text colour (unless fixed)."""

    def __init__(self, name: str, color: str | None) -> None:
        super().__init__()
        self.name = name
        self.color = color

    def paint(self, painter: QPainter, rect, mode, state) -> None:  # noqa: D401 - Qt API
        color = QColor(self.color or _default_color())
        if mode == QIcon.Mode.Disabled:
            color.setAlphaF(0.4)
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        side = min(rect.width(), rect.height())
        painter.translate(rect.x() + (rect.width() - side) / 2, rect.y() + (rect.height() - side) / 2)
        painter.scale(side / 24, side / 24)
        pen = QPen(color, 1.6)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        painter.setPen(pen)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        _DRAW[self.name](painter, color)
        painter.restore()

    def pixmap(self, size, mode, state) -> QPixmap:
        pix = QPixmap(size)
        pix.fill(Qt.GlobalColor.transparent)
        p = QPainter(pix)
        self.paint(p, pix.rect(), mode, state)
        p.end()
        return pix

    def clone(self) -> "QIconEngine":
        return _LineIconEngine(self.name, self.color)


def line_icon(name: str, color: str | None = None, size: int = 24) -> QIcon:
    """A 24x24-grid line icon. Unknown names raise KeyError so a typo cannot ship a blank icon.

    Without *color* the icon follows the theme (it is drawn in the palette's text colour)."""
    _DRAW[name]  # noqa: B018 - validate the name now
    key = (name, color or "", size)
    if key not in _cache:
        _cache[key] = QIcon(_LineIconEngine(name, color))
    return _cache[key]


def _home(p: QPainter, _c: QColor) -> None:
    path = QPainterPath(QPointF(3.5, 11))
    path.lineTo(12, 4)
    path.lineTo(20.5, 11)
    p.drawPath(path)
    p.drawRoundedRect(QRectF(6, 10, 12, 10), 1.5, 1.5)
    p.drawLine(QPointF(10.5, 20), QPointF(10.5, 15))
    p.drawLine(QPointF(10.5, 15), QPointF(13.5, 15))
    p.drawLine(QPointF(13.5, 15), QPointF(13.5, 20))


def _folder(p: QPainter, _c: QColor) -> None:
    path = QPainterPath(QPointF(3, 7))
    path.lineTo(3, 18.5)
    path.lineTo(21, 18.5)
    path.lineTo(21, 8.5)
    path.lineTo(11.5, 8.5)
    path.lineTo(9.5, 6)
    path.lineTo(3, 6)
    path.closeSubpath()
    p.drawPath(path)


def _templates(p: QPainter, _c: QColor) -> None:
    p.drawRoundedRect(QRectF(4, 4, 7, 7), 1.5, 1.5)
    p.drawRoundedRect(QRectF(13, 4, 7, 4.5), 1.5, 1.5)
    p.drawRoundedRect(QRectF(13, 11, 7, 9), 1.5, 1.5)
    p.drawRoundedRect(QRectF(4, 13.5, 7, 6.5), 1.5, 1.5)


def _gear(p: QPainter, _c: QColor) -> None:
    import math

    path = QPainterPath()
    for i in range(16):
        r = 8.5 if i % 2 == 0 else 6.6
        a = math.pi * 2 * (i / 16) - math.pi / 16
        pt = QPointF(12 + r * math.cos(a), 12 + r * math.sin(a))
        if i == 0:
            path.moveTo(pt)
        else:
            path.lineTo(pt)
    path.closeSubpath()
    p.drawPath(path)
    p.drawEllipse(QPointF(12, 12), 2.8, 2.8)


def _info(p: QPainter, c: QColor) -> None:
    p.drawEllipse(QPointF(12, 12), 8.5, 8.5)
    p.drawLine(QPointF(12, 11), QPointF(12, 16.5))
    p.setBrush(c)
    p.drawEllipse(QPointF(12, 7.8), 0.6, 0.6)


def _search(p: QPainter, _c: QColor) -> None:
    p.drawEllipse(QPointF(10.5, 10.5), 6, 6)
    p.drawLine(QPointF(15, 15), QPointF(20, 20))


def _nav(p: QPainter, _c: QColor) -> None:
    for y, x in ((6, 4), (10, 7), (14, 7), (18, 4)):
        p.drawLine(QPointF(x, y), QPointF(20, y))


def _stats(p: QPainter, _c: QColor) -> None:
    p.drawLine(QPointF(4, 20), QPointF(20, 20))
    for x, h in ((7, 7), (12, 12), (17, 9)):
        p.drawRect(QRectF(x - 1.5, 20 - h, 3, h))


def _paragraph(p: QPainter, c: QColor) -> None:
    path = QPainterPath(QPointF(11, 20))
    path.lineTo(11, 4)
    path.lineTo(18, 4)
    p.drawPath(path)
    p.drawLine(QPointF(15, 4), QPointF(15, 20))
    p.setBrush(c)
    p.drawEllipse(QPointF(9, 8), 3, 3.5)


def _table(p: QPainter, _c: QColor) -> None:
    p.drawRoundedRect(QRectF(4, 5, 16, 14), 1.5, 1.5)
    p.drawLine(QPointF(4, 10), QPointF(20, 10))
    p.drawLine(QPointF(4, 14.5), QPointF(20, 14.5))
    p.drawLine(QPointF(9.5, 5), QPointF(9.5, 19))
    p.drawLine(QPointF(14.5, 5), QPointF(14.5, 19))


def _image(p: QPainter, _c: QColor) -> None:
    p.drawRoundedRect(QRectF(4, 5, 16, 14), 1.5, 1.5)
    path = QPainterPath(QPointF(5, 17))
    path.lineTo(10, 12)
    path.lineTo(13, 15)
    path.lineTo(15.5, 12.5)
    path.lineTo(19, 16)
    p.drawPath(path)
    p.drawEllipse(QPointF(15.5, 8.8), 1.4, 1.4)


def _page(p: QPainter, _c: QColor) -> None:
    path = QPainterPath(QPointF(6, 3.5))
    path.lineTo(14, 3.5)
    path.lineTo(18.5, 8)
    path.lineTo(18.5, 20.5)
    path.lineTo(6, 20.5)
    path.closeSubpath()
    p.drawPath(path)
    p.drawLine(QPointF(14, 3.5), QPointF(14, 8))
    p.drawLine(QPointF(14, 8), QPointF(18.5, 8))


def _web(p: QPainter, _c: QColor) -> None:
    p.drawRoundedRect(QRectF(3, 5, 18, 14), 1.5, 1.5)
    p.drawLine(QPointF(3, 9), QPointF(21, 9))
    for y in (12.5, 15.5):
        p.drawLine(QPointF(6, y), QPointF(18, y))


def _book(p: QPainter, _c: QColor) -> None:
    left = QPainterPath(QPointF(12, 7))
    left.cubicTo(9, 5, 6, 5, 3.5, 6)
    left.lineTo(3.5, 18.5)
    left.cubicTo(6, 17.5, 9, 17.5, 12, 19.5)
    p.drawPath(left)
    right = QPainterPath(QPointF(12, 7))
    right.cubicTo(15, 5, 18, 5, 20.5, 6)
    right.lineTo(20.5, 18.5)
    right.cubicTo(18, 17.5, 15, 17.5, 12, 19.5)
    p.drawPath(right)
    p.drawLine(QPointF(12, 7), QPointF(12, 19.5))


def _minus(p: QPainter, _c: QColor) -> None:
    p.drawLine(QPointF(6, 12), QPointF(18, 12))


def _plus(p: QPainter, _c: QColor) -> None:
    p.drawLine(QPointF(6, 12), QPointF(18, 12))
    p.drawLine(QPointF(12, 6), QPointF(12, 18))


def _save(p: QPainter, _c: QColor) -> None:
    path = QPainterPath(QPointF(4, 4))
    path.lineTo(16.5, 4)
    path.lineTo(20, 7.5)
    path.lineTo(20, 20)
    path.lineTo(4, 20)
    path.closeSubpath()
    p.drawPath(path)
    p.drawRect(QRectF(8, 4, 7, 4.5))
    p.drawRect(QRectF(7.5, 13, 9, 7))


def _print(p: QPainter, _c: QColor) -> None:
    p.drawRect(QRectF(7, 3.5, 10, 5))
    p.drawRoundedRect(QRectF(3.5, 8.5, 17, 8), 1.5, 1.5)
    p.drawRect(QRectF(7, 13.5, 10, 7))


def _undo(p: QPainter, _c: QColor) -> None:
    path = QPainterPath(QPointF(8, 14))
    path.lineTo(4, 10)
    path.lineTo(8, 6)
    p.drawPath(path)
    arc = QPainterPath(QPointF(4, 10))
    arc.lineTo(14, 10)
    arc.cubicTo(18, 10, 20, 12.5, 20, 15)
    arc.cubicTo(20, 17.5, 18, 19, 15, 19)
    p.drawPath(arc)


def _redo(p: QPainter, c: QColor) -> None:
    p.translate(24, 0)
    p.scale(-1, 1)
    _undo(p, c)


def _menu(p: QPainter, _c: QColor) -> None:
    for y in (7, 12, 17):
        p.drawLine(QPointF(4.5, y), QPointF(19.5, y))


def _upload(p: QPainter, _c: QColor) -> None:
    p.drawLine(QPointF(12, 15), QPointF(12, 4))
    path = QPainterPath(QPointF(7.5, 8.5))
    path.lineTo(12, 4)
    path.lineTo(16.5, 8.5)
    p.drawPath(path)
    tray = QPainterPath(QPointF(4, 14))
    tray.lineTo(4, 20)
    tray.lineTo(20, 20)
    tray.lineTo(20, 14)
    p.drawPath(tray)


def _sun(p: QPainter, _c: QColor) -> None:
    import math

    p.drawEllipse(QPointF(12, 12), 4, 4)
    for i in range(8):
        a = math.pi / 4 * i
        p.drawLine(QPointF(12 + 6.5 * math.cos(a), 12 + 6.5 * math.sin(a)),
                   QPointF(12 + 8.8 * math.cos(a), 12 + 8.8 * math.sin(a)))


def _moon(p: QPainter, _c: QColor) -> None:
    path = QPainterPath()
    path.addEllipse(QPointF(12, 12), 8, 8)
    cut = QPainterPath()
    cut.addEllipse(QPointF(16, 8.5), 7, 7)
    p.drawPath(path.subtracted(cut))


def _close(p: QPainter, _c: QColor) -> None:
    p.drawLine(QPointF(7, 7), QPointF(17, 17))
    p.drawLine(QPointF(17, 7), QPointF(7, 17))


def _sparkle(p: QPainter, _c: QColor) -> None:
    path = QPainterPath(QPointF(12, 3))
    path.cubicTo(12.5, 9, 15, 11.5, 21, 12)
    path.cubicTo(15, 12.5, 12.5, 15, 12, 21)
    path.cubicTo(11.5, 15, 9, 12.5, 3, 12)
    path.cubicTo(9, 11.5, 11.5, 9, 12, 3)
    p.drawPath(path)


def _comment(p: QPainter, _c: QColor) -> None:
    path = QPainterPath(QPointF(6, 5))
    path.lineTo(18, 5)
    path.quadTo(20, 5, 20, 7)
    path.lineTo(20, 14)
    path.quadTo(20, 16, 18, 16)
    path.lineTo(11, 16)
    path.lineTo(7, 19.5)
    path.lineTo(7, 16)
    path.lineTo(6, 16)
    path.quadTo(4, 16, 4, 14)
    path.lineTo(4, 7)
    path.quadTo(4, 5, 6, 5)
    p.drawPath(path)
    p.drawLine(QPointF(8, 9), QPointF(16, 9))
    p.drawLine(QPointF(8, 12), QPointF(13.5, 12))


def _text(p: QPainter, _c: QColor) -> None:
    path = QPainterPath(QPointF(5, 19))
    path.lineTo(12, 4.5)
    path.lineTo(19, 19)
    p.drawPath(path)
    p.drawLine(QPointF(8, 13.5), QPointF(16, 13.5))


def _shape(p: QPainter, _c: QColor) -> None:
    p.drawRect(QRectF(3.5, 9.5, 10, 10))
    p.drawEllipse(QPointF(15.5, 8.5), 5, 5)


_DRAW = {
    "home": _home, "folder": _folder, "templates": _templates, "settings": _gear, "info": _info,
    "search": _search, "nav": _nav, "stats": _stats, "paragraph": _paragraph, "table": _table, "image": _image,
    "page": _page, "web": _web, "book": _book, "minus": _minus, "plus": _plus, "save": _save, "print": _print,
    "undo": _undo, "redo": _redo, "menu": _menu, "upload": _upload, "sun": _sun, "moon": _moon, "close": _close,
    "ai": _sparkle, "comment": _comment, "text": _text, "shape": _shape,
}
ICON_NAMES = tuple(_DRAW)
