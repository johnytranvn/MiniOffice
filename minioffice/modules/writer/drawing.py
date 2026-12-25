"""Free-hand drawing ("Draw" tab): an ink canvas whose result is inserted as a re-editable picture.

The strokes are kept as a spec (kind "ink") like the other MiniWriter drawings, so a
drawing can be opened again with a double-click, also after saving and reopening a DOCX.
"""
from __future__ import annotations

import math

from PySide6.QtCore import QPointF, QRectF, Qt, Signal
from PySide6.QtGui import QColor, QPainter, QPainterPath, QPen, QPixmap, QPolygonF
from PySide6.QtWidgets import (
    QButtonGroup,
    QDialog,
    QDialogButtonBox,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QSpinBox,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from minioffice.i18n import tr

TOOLS = {
    "select": (tr("Chọn"), "⬉"),
    "pen": (tr("Bút mực"), "✒"),
    "pencil": (tr("Bút chì"), "✏"),
    "highlighter": (tr("Bút dạ quang"), "🖍"),
    "eraser": (tr("Tẩy"), "⌫"),
    "line": (tr("Đường thẳng"), "╱"),
    "rect": (tr("Hình chữ nhật"), "▭"),
    "circle": (tr("Hình tròn"), "◯"),
    "arrow": (tr("Mũi tên"), "➝"),
}
PEN_COLORS = ("#000000", "#1F4E79", "#C00000", "#00B050", "#7030A0", "#FF9900", "#FFFF00", "#00B0F0")
WIDTHS = (1, 2, 3, 5, 8, 12)
SHAPE_TOOLS = ("line", "rect", "circle", "arrow")


def stroke_pen(stroke: dict) -> QPen:
    color = QColor(stroke.get("color", "#000000"))
    width = float(stroke.get("width", 3))
    tool = stroke.get("tool", "pen")
    if tool == "highlighter":
        color.setAlphaF(0.38)
        width *= 3
    elif tool == "pencil":
        color.setAlphaF(0.8)
        width = max(1.0, width * 0.6)
    pen = QPen(color, width)
    pen.setCapStyle(Qt.PenCapStyle.FlatCap if tool == "highlighter" else Qt.PenCapStyle.RoundCap)
    pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
    return pen


def paint_stroke(p: QPainter, stroke: dict) -> None:
    pts = [QPointF(float(x), float(y)) for x, y in stroke.get("points", [])]
    if not pts:
        return
    p.setPen(stroke_pen(stroke))
    p.setBrush(Qt.BrushStyle.NoBrush)
    tool = stroke.get("tool", "pen")
    if tool in SHAPE_TOOLS:
        a, b = pts[0], pts[-1]
        if tool == "line":
            p.drawLine(a, b)
        elif tool == "rect":
            p.drawRect(QRectF(a, b).normalized())
        elif tool == "circle":
            p.drawEllipse(QRectF(a, b).normalized())
        else:
            p.drawLine(a, b)
            ang = math.atan2(b.y() - a.y(), b.x() - a.x())
            size = 8 + 2 * float(stroke.get("width", 3))
            left = QPointF(b.x() - size * math.cos(ang - 0.45), b.y() - size * math.sin(ang - 0.45))
            right = QPointF(b.x() - size * math.cos(ang + 0.45), b.y() - size * math.sin(ang + 0.45))
            p.setBrush(QColor(stroke.get("color", "#000000")))
            p.drawPolygon(QPolygonF([b, left, right]))
        return
    if len(pts) == 1:
        p.drawPoint(pts[0])
        return
    path = QPainterPath(pts[0])
    for q in pts[1:]:
        path.lineTo(q)
    p.drawPath(path)


def render_ink(spec: dict, p: QPainter) -> None:
    for stroke in spec.get("strokes", []):
        paint_stroke(p, stroke)


def _near(stroke: dict, pt: QPointF, radius: float) -> bool:
    pts = stroke.get("points", [])
    if stroke.get("tool") in SHAPE_TOOLS and len(pts) >= 2:
        (x1, y1), (x2, y2) = pts[0], pts[-1]
        if stroke["tool"] in ("rect", "circle"):
            r = QRectF(QPointF(x1, y1), QPointF(x2, y2)).normalized().adjusted(-radius, -radius, radius, radius)
            return r.contains(pt)
        dx, dy = x2 - x1, y2 - y1
        length2 = dx * dx + dy * dy or 1
        t = max(0.0, min(1.0, ((pt.x() - x1) * dx + (pt.y() - y1) * dy) / length2))
        return math.hypot(x1 + t * dx - pt.x(), y1 + t * dy - pt.y()) <= radius
    return any(math.hypot(x - pt.x(), y - pt.y()) <= radius for x, y in pts)


class InkCanvas(QWidget):
    changed = Signal()

    def __init__(self, spec: dict) -> None:
        super().__init__()
        self.spec = spec
        self.tool = "pen"
        self.color = "#000000"
        self.width = 3
        self._current: dict | None = None
        self.setFixedSize(int(spec["w"]), int(spec["h"]))
        self.setCursor(Qt.CursorShape.CrossCursor)
        self.setAttribute(Qt.WidgetAttribute.WA_StaticContents)

    def paintEvent(self, _e) -> None:  # noqa: N802 - Qt API
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.fillRect(self.rect(), QColor("#FFFFFF"))
        p.setPen(QPen(QColor("#E3E7EE"), 1, Qt.PenStyle.DotLine))
        for x in range(20, self.width_px(), 20):
            p.drawLine(x, 0, x, self.height())
        for y in range(20, self.height(), 20):
            p.drawLine(0, y, self.width_px(), y)
        render_ink(self.spec, p)
        if self._current is not None:
            paint_stroke(p, self._current)
        p.end()

    def width_px(self) -> int:
        return QWidget.width(self)

    def mousePressEvent(self, e) -> None:  # noqa: N802 - Qt API
        pt = e.position()
        if self.tool == "eraser":
            self._erase(pt)
            return
        self._current = {"tool": self.tool, "color": self.color, "width": self.width,
                         "points": [[round(pt.x(), 1), round(pt.y(), 1)]]}

    def mouseMoveEvent(self, e) -> None:  # noqa: N802 - Qt API
        pt = e.position()
        if self.tool == "eraser" and e.buttons() & Qt.MouseButton.LeftButton:
            self._erase(pt)
            return
        if self._current is None:
            return
        xy = [round(pt.x(), 1), round(pt.y(), 1)]
        if self.tool in SHAPE_TOOLS:
            self._current["points"] = [self._current["points"][0], xy]
        else:
            self._current["points"].append(xy)
        self.update()

    def mouseReleaseEvent(self, _e) -> None:  # noqa: N802 - Qt API
        if self._current is not None:
            self.add_stroke(self._current)
            self._current = None

    def add_stroke(self, stroke: dict) -> None:
        self.spec.setdefault("strokes", []).append(stroke)
        self.update()
        self.changed.emit()

    def _erase(self, pt: QPointF) -> None:
        before = len(self.spec.get("strokes", []))
        self.spec["strokes"] = [s for s in self.spec.get("strokes", []) if not _near(s, pt, 6 + self.width)]
        if len(self.spec["strokes"]) != before:
            self.update()
            self.changed.emit()

    def undo(self) -> None:
        if self.spec.get("strokes"):
            self.spec["strokes"].pop()
            self.update()
            self.changed.emit()

    def clear(self) -> None:
        self.spec["strokes"] = []
        self.update()
        self.changed.emit()


class InkDialog(QDialog):
    def __init__(self, spec: dict | None = None, tool: str = "pen", color: str = "#000000", width: int = 3,
                 parent: QWidget | None = None) -> None:
        super().__init__(parent)
        import json

        self.setWindowTitle(tr("Vẽ"))
        spec = json.loads(json.dumps(spec)) if spec else {"kind": "ink", "w": 560, "h": 320, "strokes": []}
        lay = QVBoxLayout(self)
        bar = QHBoxLayout()
        self.group = QButtonGroup(self)
        self.canvas = InkCanvas(spec)
        self.tool_buttons = {}
        for key, (label, glyph) in TOOLS.items():
            if key == "select":
                continue
            b = QToolButton()
            b.setText(glyph)
            b.setToolTip(label)
            b.setCheckable(True)
            b.setMinimumWidth(34)
            b.clicked.connect(lambda _c=False, k=key: self.set_tool(k))
            self.group.addButton(b)
            bar.addWidget(b)
            self.tool_buttons[key] = b
        bar.addSpacing(10)
        for c in PEN_COLORS:
            b = QToolButton()
            pix = QPixmap(16, 16)
            pix.fill(QColor(c))
            b.setIcon(pix)
            b.setToolTip(c)
            b.clicked.connect(lambda _c=False, c=c: self.set_color(c))
            bar.addWidget(b)
        bar.addSpacing(10)
        bar.addWidget(QLabel(tr("Nét:")))
        self.width_spin = QSpinBox()
        self.width_spin.setRange(1, 30)
        self.width_spin.setValue(width)
        self.width_spin.valueChanged.connect(self.set_width)
        bar.addWidget(self.width_spin)
        undo = QPushButton(tr("Hoàn tác"))
        undo.clicked.connect(self.canvas.undo)
        bar.addWidget(undo)
        clear = QPushButton(tr("Xóa hết"))
        clear.clicked.connect(self.canvas.clear)
        bar.addWidget(clear)
        bar.addStretch(1)
        lay.addLayout(bar)
        holder = QHBoxLayout()
        holder.addStretch(1)
        holder.addWidget(self.canvas)
        holder.addStretch(1)
        lay.addLayout(holder, 1)
        hint = QLabel(tr("Vẽ bằng chuột hoặc bút cảm ứng. Hình vẽ được chèn vào văn bản như một ảnh; "
                         "nhấp đúp vào ảnh để vẽ tiếp."))
        hint.setObjectName("Muted")
        hint.setWordWrap(True)
        lay.addWidget(hint)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.button(QDialogButtonBox.StandardButton.Ok).setText(tr("Chèn"))
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self.set_tool(tool if tool in self.tool_buttons else "pen")
        self.set_color(color)
        self.set_width(width)

    def set_tool(self, tool: str) -> None:
        self.canvas.tool = tool
        self.tool_buttons[tool].setChecked(True)

    def set_color(self, color: str) -> None:
        self.canvas.color = color

    def set_width(self, width: int) -> None:
        self.canvas.width = int(width)

    def spec(self) -> dict:
        return self.canvas.spec
