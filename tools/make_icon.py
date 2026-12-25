"""Draw the original MiniOffice icon (navy tile, folded page, blue accent bars).

Run once: python tools/make_icon.py  ->  assets/icons/minioffice.png / .ico
"""
from __future__ import annotations

import sys
from pathlib import Path

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QGuiApplication, QImage, QPainter, QPainterPath, QPen

ROOT = Path(__file__).resolve().parents[1]


def draw(size: int) -> QImage:
    img = QImage(size, size, QImage.Format.Format_ARGB32)
    img.fill(Qt.GlobalColor.transparent)
    p = QPainter(img)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    s = size / 256.0
    p.scale(s, s)
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(QColor("#1F3A68"))
    p.drawRoundedRect(QRectF(8, 8, 240, 240), 48, 48)
    # page with folded corner
    page = QPainterPath()
    page.moveTo(70, 44)
    page.lineTo(160, 44)
    page.lineTo(196, 80)
    page.lineTo(196, 212)
    page.lineTo(70, 212)
    page.closeSubpath()
    p.setBrush(QColor("#FFFFFF"))
    p.drawPath(page)
    fold = QPainterPath()
    fold.moveTo(160, 44)
    fold.lineTo(160, 80)
    fold.lineTo(196, 80)
    fold.closeSubpath()
    p.setBrush(QColor("#C9D6EA"))
    p.drawPath(fold)
    # "m" stroke in accent blue
    pen = QPen(QColor("#2F7BEA"), 16, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
    p.setPen(pen)
    p.setBrush(Qt.BrushStyle.NoBrush)
    m = QPainterPath()
    m.moveTo(92, 180)
    m.lineTo(92, 122)
    m.cubicTo(QPointF(92, 100), QPointF(128, 100), QPointF(128, 122))
    m.lineTo(128, 180)
    m.moveTo(128, 122)
    m.cubicTo(QPointF(128, 100), QPointF(164, 100), QPointF(164, 122))
    m.lineTo(164, 180)
    p.drawPath(m)
    p.end()
    return img


def main() -> None:
    QGuiApplication.instance() or QGuiApplication(sys.argv)
    out = ROOT / "assets" / "icons"
    out.mkdir(parents=True, exist_ok=True)
    draw(256).save(str(out / "minioffice.png"))
    if not draw(256).save(str(out / "minioffice.ico"), "ICO"):
        print("ICO writer not available; installer will fall back to the PNG-derived icon")
    print("written", out)


if __name__ == "__main__":
    main()
