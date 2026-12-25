"""Objects of the Writer "Insert" tab that MiniWriter draws itself.

* Shapes, SmartArt-style diagrams, charts and text art are drawn with QPainter and
  inserted as pictures. Their settings ("spec") are kept in the session and, in a
  DOCX, in the picture's description (``wp:docPr/@descr``) after a ``MiniOffice:``
  marker, so they can be edited again after the file is reopened. Word and other
  programs simply show the picture.
* Fields (``w:fldSimple``) and content controls (``w:sdt``: check box, drop-down
  list, date, plain text) are real Word objects. They are kept as preserved
  objects with a text-like preview; MiniWriter can change their value.
"""
from __future__ import annotations

import datetime as _dt
import json
import math
import random

from lxml import etree
from PySide6.QtCore import QPointF, QRectF, QSizeF, Qt
from PySide6.QtGui import (
    QBrush,
    QColor,
    QFont,
    QFontMetricsF,
    QImage,
    QLinearGradient,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
    QTextBlockFormat,
    QTextCharFormat,
    QTextCursor,
    QTextDocument,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFontComboBox,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QPlainTextEdit,
    QPushButton,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from minioffice.i18n import tr
from minioffice.modules.writer import chart_lib, shapes_lib, smartart_lib

DPR = 2.0
SPEC_MARK = "MiniOffice:"
NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_W14 = "http://schemas.microsoft.com/office/word/2010/wordml"

PALETTE = ("#4472C4", "#ED7D31", "#70AD47", "#FFC000", "#5B9BD5", "#A5A5A5", "#264478", "#9E480E", "#7030A0",
           "#C00000")

# ------------------------------------------------------------------- shapes
SHAPES = {k: v[1] for k, v in shapes_lib.SHAPES.items()}

SMARTART = {k: v[1] for k, v in smartart_lib.LAYOUTS.items()}

CHARTS = {k: v[1] for k, v in chart_lib.TYPES.items()}

TEXT_ART = (
    tr("Tô đậm có bóng"),
    tr("Chuyển màu xanh tím"),
    tr("Chữ viền rỗng"),
    tr("Vàng kim"),
    tr("Phát sáng"),
    tr("Lửa"),
)


def default_spec(kind: str, sub: str | int | None = None) -> dict:
    if kind == "shape":
        key = sub if sub in shapes_lib.SHAPES else "rect"
        line = shapes_lib.geometry(key, QRectF(0, 0, 10, 10))[2]  # open figure: stroked only
        w, h = shapes_lib.default_size(key)
        return {"kind": "shape", "shape": key, "w": w, "h": h,
                "fill": None if line else "#4472C4", "line": "#2F528F", "line_w": 2.0 if line else 1.5, "text": "",
                "text_color": "#1F2937" if line else "#FFFFFF", "font_size": 12}
    if kind == "smartart":
        return smartart_lib.default_spec(sub)
    if kind == "chart":
        return chart_lib.default_spec(sub)
    if kind == "textart":
        return {"kind": "textart", "text": tr("Chữ nghệ thuật"), "style": int(sub or 0), "font": "Arial",
                "size": 40, "bold": True}
    if kind == "textbox":
        fill, line = TEXTBOX_STYLES.get(sub or "border", TEXTBOX_STYLES["border"])
        return {"kind": "textbox", "text": tr("Nhập nội dung hộp chữ"), "w": 240, "h": 96, "fill": fill,
                "line": line, "line_w": 1.0, "font": "Arial", "size": 11, "color": "#000000", "bold": False,
                "italic": False, "align": "left", "valign": "top"}
    raise ValueError(kind)


# text box presets: (fill, line)
TEXTBOX_STYLES = {"border": ("#FFFFFF", "#404040"), "shade": ("#EEF3FB", "#9DB3D6"),
                  "accent": ("#FFF8E1", "#2F5597"), "plain": (None, None)}
TEXTBOX_PAD = 7.0  # inner margin, px (Word's default 0.1" / 0.05")


def spec_label(spec: dict) -> str:
    kind = spec.get("kind")
    if kind == "shape":
        return tr("Hình: {v}", v=SHAPES.get(spec.get("shape"), ""))
    if kind == "smartart":
        return tr("SmartArt: {v}", v=smartart_lib.label(spec.get("layout", "process")))
    if kind == "chart":
        return tr("Biểu đồ: {v}", v=spec.get("title") or chart_lib.label(spec.get("type", "column")))
    if kind == "textart":
        return tr("Chữ nghệ thuật: {v}", v=spec.get("text", ""))
    if kind == "ink":
        return tr("Hình vẽ tay ({n} nét)", n=len(spec.get("strokes", [])))
    if kind == "textbox":
        first = (str(spec.get("text") or "").strip().split("\n") or [""])[0][:40]
        return tr("Hộp chữ: {v}", v=first)
    return ""


def spec_descr(spec: dict) -> str:
    """Picture description written to DOCX: readable text + the spec for MiniOffice."""
    return spec_label(spec) + "\n" + SPEC_MARK + json.dumps(spec, ensure_ascii=False, separators=(",", ":"))


def spec_from_descr(descr: str | None) -> dict | None:
    if not descr or SPEC_MARK not in descr:
        return None
    try:
        spec = json.loads(descr.split(SPEC_MARK, 1)[1])
    except (ValueError, IndexError):
        return None
    if not isinstance(spec, dict) or spec.get("kind") not in ("shape", "smartart", "chart", "textart", "ink", "textbox"):
        return None
    try:
        render_spec(spec)
    except Exception:  # noqa: BLE001 - a damaged/hand-edited spec must not break opening the file
        return None
    return spec


# ------------------------------------------------------------------ drawing
def _canvas(w: float, h: float) -> tuple[QImage, QPainter]:
    img = QImage(max(2, int(math.ceil(w * DPR))), max(2, int(math.ceil(h * DPR))),
                 QImage.Format.Format_ARGB32_Premultiplied)
    img.setDevicePixelRatio(DPR)
    img.fill(Qt.GlobalColor.transparent)
    p = QPainter(img)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setRenderHint(QPainter.RenderHint.TextAntialiasing)
    return img, p


def display_size(img: QImage) -> tuple[float, float]:
    dpr = img.devicePixelRatio() or 1.0
    return img.width() / dpr, img.height() / dpr


def shape_path(kind: str, r: QRectF) -> QPainterPath:
    """Outline of the shape *kind* fitted in *r* (see shapes_lib)."""
    return shapes_lib.geometry(kind if kind in shapes_lib.SHAPES else "rect", r)[0]


def _render_shape(spec: dict) -> QImage:
    w, h = float(spec.get("w", 160)), float(spec.get("h", 100))
    lw = max(0.0, float(spec.get("line_w", 1.5)))
    img, p = _canvas(w, h)
    kind = spec.get("shape", "rect")
    if kind not in shapes_lib.SHAPES:
        kind = "rect"
    line = QColor(spec.get("line") or "#000000")
    arrows = shapes_lib.ARROW_END.get(kind)
    head = max(9.0, lw * 4.0) if arrows else 0.0
    pad = lw / 2 + 1 + head * 0.45
    r = QRectF(pad, pad, max(1.0, w - 2 * pad), max(1.0, h - 2 * pad))
    path, overlay, is_open = shapes_lib.geometry(kind, r)
    pen = QPen(line, max(1.0, lw) if is_open else lw)
    pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
    pen.setCapStyle(Qt.PenCapStyle.FlatCap if arrows else Qt.PenCapStyle.RoundCap)
    pen.setStyle(DASHES.get(spec.get("dash") or "solid", Qt.PenStyle.SolidLine))
    if is_open:
        p.setPen(pen)
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawPath(path)
        if arrows:
            start, after, end, before = shapes_lib.path_ends(path)
            if arrows[1]:
                shapes_lib.draw_arrow_head(p, end, before, head, line)
            if arrows[0]:
                shapes_lib.draw_arrow_head(p, start, after, head, line)
    else:
        fill = spec.get("fill")
        brush = fill_brush(spec, r)
        p.setBrush(brush if brush is not None else Qt.BrushStyle.NoBrush)
        has_line = lw > 0 and bool(spec.get("line"))
        p.setPen(pen if has_line else Qt.PenStyle.NoPen)
        p.drawPath(path)
        if overlay is not None:
            o_pen = QPen(line if has_line else (QColor(fill).darker(150) if fill else QColor("#000000")),
                         max(1.0, lw))
            o_pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
            p.setPen(o_pen)
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawPath(overlay)
    text = str(spec.get("text") or "")
    if text:
        f = QFont()
        f.setPointSizeF(max(5.0, float(spec.get("font_size", 12))))
        p.setFont(f)
        p.setPen(QColor(spec.get("text_color") or "#000000"))
        box = path.boundingRect().adjusted(w * 0.12, h * 0.12, -w * 0.12, -h * 0.12)
        if shapes_lib.SHAPES[kind][0] == "callouts":
            box.setBottom(box.bottom() - h * 0.2)
        if box.width() < 10 or box.height() < 10:
            box = QRectF(0, 0, w, h)
        p.drawText(box, Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, text)
    p.end()
    return img


def _render_smartart(spec: dict) -> QImage:
    return smartart_lib.render(spec)


def _render_chart(spec: dict) -> QImage:
    return chart_lib.render(spec)


def _render_textart(spec: dict) -> QImage:
    text = str(spec.get("text") or " ")
    f = QFont(str(spec.get("font") or "Arial"))
    f.setPixelSize(max(8, int(float(spec.get("size", 40)) * 96 / 72)))
    f.setBold(bool(spec.get("bold", True)))
    style = int(spec.get("style", 0)) % len(TEXT_ART)
    fm = QFontMetricsF(f)
    lines = text.split("\n")
    pad = 12.0
    lw = max(fm.horizontalAdvance(line_) for line_ in lines)
    w = lw + pad * 2
    h = fm.height() * len(lines) + pad * 2
    path = QPainterPath()
    for i, line_ in enumerate(lines):
        x = pad + (lw - fm.horizontalAdvance(line_)) / 2
        path.addText(QPointF(x, pad + fm.ascent() + i * fm.height()), f, line_)
    img, p = _canvas(w, h)
    top, bottom = pad, h - pad
    if style == 0:
        p.fillPath(path.translated(3, 3), QColor(0, 0, 0, 70))
        p.fillPath(path, QColor("#1F4E79"))
    elif style == 1:
        g = QLinearGradient(0, 0, w, 0)
        g.setColorAt(0, QColor("#00B0F0"))
        g.setColorAt(1, QColor("#7030A0"))
        p.fillPath(path, QBrush(g))
    elif style == 2:
        p.setPen(QPen(QColor("#C00000"), 2.0))
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawPath(path)
    elif style == 3:
        g = QLinearGradient(0, top, 0, bottom)
        g.setColorAt(0, QColor("#FFF2B3"))
        g.setColorAt(0.5, QColor("#FFC000"))
        g.setColorAt(1, QColor("#9C6500"))
        p.fillPath(path.translated(2, 2), QColor(80, 50, 0, 90))
        p.fillPath(path, QBrush(g))
        p.setPen(QPen(QColor("#7F5F00"), 1.0))
        p.drawPath(path)
    elif style == 4:
        for width, alpha in ((10, 40), (7, 60), (4, 110)):
            pen = QPen(QColor(91, 155, 213, alpha), width)
            pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
            p.setPen(pen)
            p.drawPath(path)
        p.fillPath(path, QColor("#FFFFFF"))
        p.setPen(QPen(QColor("#2E75B6"), 1.0))
        p.drawPath(path)
    else:
        g = QLinearGradient(0, top, 0, bottom)
        g.setColorAt(0, QColor("#FFE600"))
        g.setColorAt(0.5, QColor("#FF8C00"))
        g.setColorAt(1, QColor("#D00000"))
        p.fillPath(path, QBrush(g))
        p.setPen(QPen(QColor("#8B0000"), 1.0))
        p.drawPath(path)
    p.end()
    return img


def textbox_font(spec: dict) -> QFont:
    f = QFont(str(spec.get("font") or "Arial"))
    f.setPixelSize(max(4, round(float(spec.get("size", 11)) * 96 / 72)))
    f.setBold(bool(spec.get("bold")))
    f.setItalic(bool(spec.get("italic")))
    return f


def textbox_pads(spec: dict) -> tuple[float, float, float, float]:
    """Inner margins (left, top, right, bottom) of a text box, px."""
    pad = spec.get("pad")
    if isinstance(pad, (list, tuple)) and len(pad) == 4:
        try:
            return tuple(max(0.0, min(200.0, float(v))) for v in pad)
        except (TypeError, ValueError):
            pass
    return (TEXTBOX_PAD, TEXTBOX_PAD / 2 + 1, TEXTBOX_PAD, TEXTBOX_PAD / 2 + 1)


DASHES = {"solid": Qt.PenStyle.SolidLine, "dash": Qt.PenStyle.DashLine, "dot": Qt.PenStyle.DotLine,
          "dashdot": Qt.PenStyle.DashDotLine}


def fill_brush(spec: dict, rect: QRectF) -> QBrush | None:
    """Fill of a text box / shape: solid colour or a two-colour gradient, with transparency."""
    fill = spec.get("fill")
    if not fill:
        return None
    alpha = max(0, min(100, int(spec.get("fill_alpha", 100)))) / 100
    c1 = QColor(fill)
    c1.setAlphaF(alpha)
    grad = spec.get("grad")
    if grad in ("linear_v", "linear_h", "radial") and spec.get("fill2"):
        from PySide6.QtGui import QRadialGradient

        c2 = QColor(spec["fill2"])
        c2.setAlphaF(alpha)
        if grad == "radial":
            g = QRadialGradient(rect.center(), max(rect.width(), rect.height()) * 0.7)
        elif grad == "linear_h":
            g = QLinearGradient(rect.topLeft(), rect.topRight())
        else:
            g = QLinearGradient(rect.topLeft(), rect.bottomLeft())
        g.setColorAt(0, c1)
        g.setColorAt(1, c2)
        return QBrush(g)
    return QBrush(c1)


def line_pen(spec: dict, width: float) -> QPen:
    pen = QPen(QColor(spec.get("line") or "#000000"), width)
    pen.setStyle(DASHES.get(spec.get("dash") or "solid", Qt.PenStyle.SolidLine))
    pen.setJoinStyle(Qt.PenJoinStyle.MiterJoin)
    return pen


def _render_textbox(spec: dict) -> QImage:
    w, h = max(8.0, float(spec.get("w", 240))), max(8.0, float(spec.get("h", 96)))
    img, p = _canvas(w, h)
    lw = float(spec.get("line_w", 1.0)) if spec.get("line") else 0.0
    box = QRectF(lw / 2, lw / 2, w - lw, h - lw)
    path = QPainterPath()
    if spec.get("round"):
        rad = min(box.width(), box.height()) * 0.14
        path.addRoundedRect(box, rad, rad)
    else:
        path.addRect(box)
    brush = fill_brush(spec, box)
    if brush is not None:
        p.fillPath(path, brush)
    if lw > 0:
        p.strokePath(path, line_pen(spec, lw))
    left, top, right, bottom = textbox_pads(spec)
    inner = QRectF(left, top, max(1.0, w - left - right), max(1.0, h - top - bottom))
    p.setClipPath(path)
    vert = spec.get("vert", "horz")
    if vert in ("vert", "vert270"):
        text_w, text_h = inner.height(), inner.width()
        if vert == "vert":
            p.translate(inner.right(), inner.top())
            p.rotate(90)
        else:
            p.translate(inner.left(), inner.bottom())
            p.rotate(-90)
    else:
        text_w, text_h = inner.width(), inner.height()
        p.translate(inner.left(), inner.top())
    doc = textbox_document(spec)
    doc.setTextWidth(max(1.0, text_w))
    th = doc.size().height()
    dy = {"middle": (text_h - th) / 2, "bottom": text_h - th}.get(spec.get("valign"), 0.0)
    p.translate(0, max(0.0, dy))
    clip = QRectF(0, 0, text_w, text_h - max(0.0, dy))
    if spec.get("text_shadow"):
        shadow = doc.clone()
        cur = QTextCursor(shadow)
        cur.select(QTextCursor.SelectionType.Document)
        cf = QTextCharFormat()
        cf.setForeground(QBrush(QColor(0, 0, 0, 90)))
        cf.setTextOutline(QPen(Qt.PenStyle.NoPen))
        cur.mergeCharFormat(cf)
        p.save()
        p.translate(1.6, 1.6)
        shadow.drawContents(p, clip)
        p.restore()
    doc.drawContents(p, clip)
    p.end()
    return img


def text_height(spec: dict) -> float:
    """Height the text box needs for its text (autofit "resize shape to fit text"), px."""
    left, top, right, bottom = textbox_pads(spec)
    w, h = float(spec.get("w", 240)), float(spec.get("h", 96))
    lw = float(spec.get("line_w", 1.0)) if spec.get("line") else 0.0
    doc = textbox_document(spec)
    if spec.get("vert", "horz") in ("vert", "vert270"):
        return h   # the text runs downwards: the width would have to grow instead
    doc.setTextWidth(max(1.0, w - left - right))
    return max(16.0, doc.size().height() + top + bottom + lw)


_SHADOW_CACHE: dict = {}
SHADOWS = ("none", "br", "b", "glow")


def shadow_image(img: QImage, color: str = "#000000", opacity: float = 0.35) -> QImage:
    """A soft, single-colour copy of *img* (its alpha shape), cached."""
    key = (img.cacheKey(), color, opacity)
    hit = _SHADOW_CACHE.get(key)
    if hit is not None:
        return hit
    sh = QImage(img.size(), QImage.Format.Format_ARGB32_Premultiplied)
    sh.fill(Qt.GlobalColor.transparent)
    p = QPainter(sh)
    p.drawImage(QRectF(0, 0, sh.width(), sh.height()), img, QRectF(0, 0, img.width(), img.height()))
    p.setCompositionMode(QPainter.CompositionMode.CompositionMode_SourceIn)
    c = QColor(color)
    c.setAlphaF(opacity)
    p.fillRect(sh.rect(), c)
    p.end()
    small = sh.scaled(max(1, sh.width() // 6), max(1, sh.height() // 6), Qt.AspectRatioMode.IgnoreAspectRatio,
                      Qt.TransformationMode.SmoothTransformation)
    out = small.scaled(sh.size(), Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.SmoothTransformation)
    if len(_SHADOW_CACHE) > 48:
        _SHADOW_CACHE.clear()
    _SHADOW_CACHE[key] = out
    return out


def paint_object(p: QPainter, rect: QRectF, img: QImage, spec: dict | None, scale: float = 1.0) -> None:
    """Draw a floating object's picture in *rect* (painter already rotated), with its shadow effect."""
    effect = (spec or {}).get("shadow") or "none"
    if effect in ("br", "b", "glow"):
        sh = shadow_image(img, str((spec or {}).get("shadow_color") or "#000000"))
        if effect == "glow":
            m = 6 * scale
            p.drawImage(rect.adjusted(-m, -m, m, m), sh)
        else:
            d = QPointF(5 * scale, 5 * scale) if effect == "br" else QPointF(0, 6 * scale)
            p.drawImage(rect.translated(d).adjusted(-2 * scale, -2 * scale, 2 * scale, 2 * scale), sh)
    p.drawImage(rect, img)


# ---- text box content: paragraphs of runs, each run with its own font, size, style and colour
ALIGNS = {"left": Qt.AlignmentFlag.AlignLeft, "center": Qt.AlignmentFlag.AlignHCenter,
          "right": Qt.AlignmentFlag.AlignRight, "justify": Qt.AlignmentFlag.AlignJustify}


def textbox_rich(spec: dict) -> list[dict]:
    """The text box content as [{"align": ..., "runs": [{"t": text, "font", "size", "b", "i", "u", "s",
    "color"}]}]. Old/plain text boxes get one paragraph per line in the box's own style."""
    rich = spec.get("rich")
    if isinstance(rich, list) and rich:
        return rich
    return [{"align": spec.get("align", "left"), "runs": [{"t": ln}] if ln else []}
            for ln in str(spec.get("text") or "").split("\n")]


def run_style(spec: dict, run: dict) -> dict:
    """Style of *run*, completed with the text box's defaults."""
    return {"font": str(run.get("font") or spec.get("font") or "Arial"),
            "size": float(run.get("size") or spec.get("size") or 11),
            "b": bool(run.get("b", spec.get("bold", False))), "i": bool(run.get("i", spec.get("italic", False))),
            "u": bool(run.get("u", spec.get("underline", False))), "s": bool(run.get("s", False)),
            "color": str(run.get("color") or spec.get("color") or "#000000")}


def textbox_char_format(spec: dict, run: dict, scale: float = 1.0) -> QTextCharFormat:
    st = run_style(spec, run)
    f = QFont(st["font"])
    f.setPixelSize(max(1, round(st["size"] * 96 / 72 * scale)))
    f.setBold(st["b"])
    f.setItalic(st["i"])
    f.setUnderline(st["u"])
    f.setStrikeOut(st["s"])
    fmt = QTextCharFormat()
    fmt.setFont(f)
    fmt.setForeground(QBrush(QColor(st["color"])))
    if spec.get("text_outline"):
        fmt.setTextOutline(QPen(QColor(spec["text_outline"]), max(0.3, float(spec.get("text_outline_w", 0.75))
                                                                  * scale)))
    return fmt


def textbox_document(spec: dict, scale: float = 1.0) -> QTextDocument:
    """A QTextDocument holding the text box content (font sizes multiplied by *scale*: the editor zoom)."""
    doc = QTextDocument()
    doc.setDocumentMargin(0)
    cur = QTextCursor(doc)
    for i, para in enumerate(textbox_rich(spec)):
        bf = QTextBlockFormat()
        bf.setAlignment(ALIGNS.get(para.get("align") or spec.get("align") or "left", Qt.AlignmentFlag.AlignLeft))
        base = textbox_char_format(spec, (para.get("runs") or [{}])[0], scale)
        if i:
            cur.insertBlock(bf, base)
        else:
            cur.setBlockFormat(bf)
            cur.setBlockCharFormat(base)
            cur.setCharFormat(base)
        for run in para.get("runs") or []:
            if run.get("t"):
                cur.insertText(str(run["t"]), textbox_char_format(spec, run, scale))
    doc.clearUndoRedoStacks()
    return doc


def rich_from_document(doc: QTextDocument, spec: dict, scale: float = 1.0) -> list[dict]:
    out = []
    block = doc.begin()
    while block.isValid():
        al = block.blockFormat().alignment()
        align = "center" if al & Qt.AlignmentFlag.AlignHCenter else "right" if al & Qt.AlignmentFlag.AlignRight \
            else "justify" if al & Qt.AlignmentFlag.AlignJustify else "left"
        runs: list[dict] = []
        it = block.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid() and frag.text():
                cf = frag.charFormat()
                f = cf.font()
                if f.pixelSize() > 0:
                    size = f.pixelSize() / scale * 72 / 96
                else:
                    size = f.pointSizeF() / scale if f.pointSizeF() > 0 else float(spec.get("size", 11))
                color = cf.foreground().color().name() if cf.foreground().style() != Qt.BrushStyle.NoBrush \
                    else str(spec.get("color") or "#000000")
                fams = cf.fontFamilies() if cf.fontFamilies() else [f.family()]
                run = {"t": frag.text().replace("\u2028", " "), "font": str(fams[0]), "size": round(size * 2) / 2,
                       "b": f.bold(), "i": f.italic(), "u": f.underline(), "s": f.strikeOut(), "color": color}
                if runs and all(runs[-1][k] == run[k] for k in run if k != "t"):
                    runs[-1]["t"] += run["t"]
                else:
                    runs.append(run)
            it += 1
        out.append({"align": align, "runs": runs})
        block = block.next()
    return out


def rich_text(rich: list[dict]) -> str:
    return "\n".join("".join(str(r.get("t", "")) for r in para.get("runs") or []) for para in rich)


def render_spec(spec: dict) -> QImage:
    kind = spec.get("kind")
    if kind == "textbox":
        return _render_textbox(spec)
    if kind == "shape":
        return _render_shape(spec)
    if kind == "smartart":
        return _render_smartart(spec)
    if kind == "chart":
        return _render_chart(spec)
    if kind == "textart":
        return _render_textart(spec)
    if kind == "ink":
        from minioffice.modules.writer.drawing import render_ink

        img, p = _canvas(float(spec.get("w", 560)), float(spec.get("h", 320)))
        render_ink(spec, p)
        p.end()
        return img
    raise ValueError(kind)


# --------------------------------------------------------- text-like previews
def text_image(text: str, font: QFont, *, shade: str | None = "#E8E8E8", color: str = "#000000",
               frame: str | None = None, prefix: str = "") -> QImage:
    """A picture of *text* in *font*, used to show fields and content controls inline."""
    f = QFont(font)
    if f.pointSizeF() <= 0 and f.pixelSize() <= 0:
        f.setPointSizeF(11)
    fm = QFontMetricsF(f)
    shown = prefix + (text or " ")
    w = fm.horizontalAdvance(shown) + 6
    h = fm.height() + 2
    img, p = _canvas(w, h)
    if shade:
        p.fillRect(QRectF(0, 0, w, h), QColor(shade))
    if frame:
        p.setPen(QPen(QColor(frame), 1))
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawRect(QRectF(0.5, 0.5, w - 1, h - 1))
    p.setFont(f)
    p.setPen(QColor(color))
    p.drawText(QPointF(3, 1 + fm.ascent()), shown)
    p.end()
    return img


# ------------------------------------------------------------------ fields
FIELDS = {
    "PAGE": tr("Số trang hiện tại"),
    "NUMPAGES": tr("Tổng số trang"),
    "DATE": tr("Ngày hiện tại"),
    "TIME": tr("Giờ hiện tại"),
    "AUTHOR": tr("Tác giả"),
    "FILENAME": tr("Tên file"),
    "TITLE": tr("Tiêu đề tài liệu"),
    "USERNAME": tr("Tên người dùng"),
}


def field_instr(code: str) -> str:
    if code == "DATE":
        return ' DATE \\@ "dd/MM/yyyy" '
    if code == "TIME":
        return ' TIME \\@ "HH:mm" '
    return f" {code} "


def build_field(code: str, value: str):
    fld = etree.Element(f"{{{NS_W}}}fldSimple", nsmap={"w": NS_W})
    fld.set(f"{{{NS_W}}}instr", field_instr(code))
    r = etree.SubElement(fld, f"{{{NS_W}}}r")
    t = etree.SubElement(r, f"{{{NS_W}}}t")
    t.text = value
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return fld


# --------------------------------------------------------- content controls
CONTROLS = {
    "checkbox": tr("Hộp kiểm"),
    "dropdown": tr("Danh sách thả xuống"),
    "date": tr("Chọn ngày"),
    "text": tr("Văn bản thuần"),
}
CHECKED, UNCHECKED = "\u2612", "\u2610"


def _w(tag: str) -> str:
    return f"{{{NS_W}}}{tag}"


def _w14(tag: str) -> str:
    return f"{{{NS_W14}}}{tag}"


def control_info(el) -> dict | None:
    """What kind of content control *el* (a w:sdt) is, and its value. None if not one we handle."""
    if el is None or not isinstance(el.tag, str) or el.tag != _w("sdt"):
        return None
    pr = el.find(_w("sdtPr"))
    content = el.find(_w("sdtContent"))
    if pr is None or content is None:
        return None
    if content.find(_w("p")) is not None or content.find(_w("tbl")) is not None:
        return None  # block-level control
    text = "".join(t.text or "" for t in content.iter(_w("t")))
    alias = pr.find(_w("alias"))
    info = {"alias": alias.get(_w("val"), "") if alias is not None else "",
            "placeholder": pr.find(_w("showingPlcHdr")) is not None, "text": text}
    cb = pr.find(_w14("checkbox"))
    if cb is not None:
        ch = cb.find(_w14("checked"))
        info.update(type="checkbox", checked=ch is not None and ch.get(_w14("val"), "1") in ("1", "true"))
        return info
    dd = pr.find(_w("dropDownList"))
    if dd is None:
        dd = pr.find(_w("comboBox"))
    if dd is not None:
        items = [(li.get(_w("displayText")) or li.get(_w("value")) or "", li.get(_w("value")) or "")
                 for li in dd.findall(_w("listItem"))]
        info.update(type="dropdown", items=items)
        return info
    date = pr.find(_w("date"))
    if date is not None:
        fmt_el = date.find(_w("dateFormat"))
        info.update(type="date", full=date.get(_w("fullDate"), ""),
                    fmt=fmt_el.get(_w("val"), "dd/MM/yyyy") if fmt_el is not None else "dd/MM/yyyy")
        return info
    if pr.find(_w("text")) is not None:
        info.update(type="text")
        return info
    return None


def _content_rpr(el):
    content = el.find(_w("sdtContent"))
    r = content.find(f".//{_w('r')}") if content is not None else None
    rpr = r.find(_w("rPr")) if r is not None else None
    return rpr


def set_control_text(el, text: str, *, keep_placeholder: bool = False) -> None:
    """Replace the shown text of the content control *el* (keeps the run formatting)."""
    import copy

    content = el.find(_w("sdtContent"))
    rpr = _content_rpr(el)
    for child in list(content):
        content.remove(child)
    r = etree.SubElement(content, _w("r"))
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    t = etree.SubElement(r, _w("t"))
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    pr = el.find(_w("sdtPr"))
    if not keep_placeholder:
        for ph in pr.findall(_w("showingPlcHdr")):
            pr.remove(ph)


def set_checkbox(el, checked: bool) -> None:
    pr = el.find(_w("sdtPr"))
    cb = pr.find(_w14("checkbox"))
    ch = cb.find(_w14("checked"))
    if ch is None:
        ch = etree.SubElement(cb, _w14("checked"))
        cb.insert(0, ch)
    ch.set(_w14("val"), "1" if checked else "0")
    sym = None
    st = cb.find(_w14("checkedState" if checked else "uncheckedState"))
    if st is not None and st.get(_w14("val")):
        try:
            sym = chr(int(st.get(_w14("val")), 16))
        except ValueError:
            sym = None
    set_control_text(el, sym or (CHECKED if checked else UNCHECKED))


def set_date(el, date: _dt.date, qt_format: str) -> None:
    from PySide6.QtCore import QDate

    pr = el.find(_w("sdtPr"))
    d = pr.find(_w("date"))
    d.set(_w("fullDate"), date.strftime("%Y-%m-%dT00:00:00Z"))
    set_control_text(el, QDate(date.year, date.month, date.day).toString(qt_format))


def build_control(kind: str, *, title: str = "", items: list[str] | None = None) -> object:
    sdt = etree.Element(_w("sdt"), nsmap={"w": NS_W, "w14": NS_W14})
    pr = etree.SubElement(sdt, _w("sdtPr"))
    if kind == "checkbox":
        rpr = etree.SubElement(pr, _w("rPr"))
        fonts = etree.SubElement(rpr, _w("rFonts"))
        for a in ("ascii", "hAnsi", "eastAsia"):
            fonts.set(_w(a), "MS Gothic")
    if title:
        etree.SubElement(pr, _w("alias")).set(_w("val"), title)
        etree.SubElement(pr, _w("tag")).set(_w("val"), title)
    etree.SubElement(pr, _w("id")).set(_w("val"), str(random.randint(1, 2**31 - 1)))
    content = etree.SubElement(sdt, _w("sdtContent"))
    if kind == "checkbox":
        cb = etree.SubElement(pr, _w14("checkbox"))
        etree.SubElement(cb, _w14("checked")).set(_w14("val"), "0")
        for tag, code in (("checkedState", "2612"), ("uncheckedState", "2610")):
            st = etree.SubElement(cb, _w14(tag))
            st.set(_w14("val"), code)
            st.set(_w14("font"), "MS Gothic")
        r = etree.SubElement(content, _w("r"))
        r.append(etree.fromstring(etree.tostring(rpr)))
        etree.SubElement(r, _w("t")).text = UNCHECKED
        return sdt
    if kind == "dropdown":
        dd = etree.SubElement(pr, _w("dropDownList"))
        values = items or [tr("Lựa chọn 1"), tr("Lựa chọn 2"), tr("Lựa chọn 3")]
        for v in values:
            li = etree.SubElement(dd, _w("listItem"))
            li.set(_w("displayText"), v)
            li.set(_w("value"), v)
        text = tr("Chọn một mục")
    elif kind == "date":
        d = etree.SubElement(pr, _w("date"))
        etree.SubElement(d, _w("dateFormat")).set(_w("val"), "dd/MM/yyyy")
        etree.SubElement(d, _w("lid")).set(_w("val"), "vi-VN")
        etree.SubElement(d, _w("calendar")).set(_w("val"), "gregorian")
        text = tr("Bấm để chọn ngày")
    else:
        etree.SubElement(pr, _w("text"))
        text = tr("Bấm để nhập văn bản")
    pr.find(_w("id")).addnext(etree.Element(_w("showingPlcHdr")))  # goes before the type element
    r = etree.SubElement(content, _w("r"))
    etree.SubElement(r, _w("t")).text = text
    return sdt


def control_image(el, font: QFont) -> QImage:
    info = control_info(el) or {"text": "", "type": "text", "placeholder": False}
    text = info["text"]
    if info["type"] == "checkbox":
        text = CHECKED if info["checked"] else UNCHECKED
        return text_image(text, font, shade=None)
    arrow = {"dropdown": " \u25BE", "date": " \u25BE"}.get(info["type"], "")
    color = "#808080" if info.get("placeholder") else "#000000"
    return text_image(text + arrow, font, shade="#EEF3FB", color=color, frame="#9DB3D6")


# ------------------------------------------------------------------ dialogs
class _ColorButton(QPushButton):
    def __init__(self, color: str | None, allow_none: bool = False) -> None:
        super().__init__()
        self.allow_none = allow_none
        self.color = color
        self.clicked.connect(self._pick)
        self._show()

    def _show(self) -> None:
        if self.color:
            pix = QPixmap(28, 14)
            pix.fill(QColor(self.color))
            self.setIcon(pix)
            self.setText(self.color.upper())
        else:
            self.setIcon(QPixmap())
            self.setText(tr("Không có"))

    def _pick(self) -> None:
        col = QColorDialog.getColor(QColor(self.color or "#4472C4"), self, tr("Chọn màu"))
        if col.isValid():
            self.color = col.name().upper()
            self._show()
            self.changed()

    def changed(self) -> None:  # replaced by the dialog
        pass


class ObjectDialog(QDialog):
    """Edit a shape / SmartArt / chart / text-art spec with a live preview."""

    def __init__(self, spec: dict, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.spec_in = json.loads(json.dumps(spec))
        kind = spec["kind"]
        self.setWindowTitle({"shape": tr("Hình vẽ"), "smartart": tr("SmartArt"), "chart": tr("Biểu đồ"),
                             "textart": tr("Chữ nghệ thuật"), "textbox": tr("Hộp chữ")}[kind])
        self.resize(760, 460)
        outer = QHBoxLayout(self)
        left = QVBoxLayout()
        self.form = QFormLayout()
        left.addLayout(self.form)
        outer.addLayout(left, 1)
        right = QVBoxLayout()
        self.preview = QLabel()
        self.preview.setObjectName("ObjectPreview")
        self.preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview.setMinimumSize(320, 260)
        self.preview.setStyleSheet("background:#FFFFFF; border:1px solid #C8CED8;")
        right.addWidget(self.preview, 1)
        self.error = QLabel()
        self.error.setObjectName("Muted")
        self.error.setWordWrap(True)
        right.addWidget(self.error)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        right.addWidget(bb)
        outer.addLayout(right, 1)
        self.w = self.h = None
        getattr(self, f"_build_{kind}")(self.spec_in)
        if kind != "textart":
            self.w, self.h = QSpinBox(), QSpinBox()
            for s, v in ((self.w, spec.get("w", 160)), (self.h, spec.get("h", 100))):
                s.setRange(10, 1600)
                s.setSuffix(" px")
                s.setValue(int(v))
                s.valueChanged.connect(self.update_preview)
            size = QHBoxLayout()
            size.addWidget(self.w)
            size.addWidget(QLabel("×"))
            size.addWidget(self.h)
            self.form.addRow(tr("Kích thước:"), size)
        self.update_preview()

    # ---- builders
    def _color(self, color: str | None, allow_none: bool = False) -> _ColorButton:
        b = _ColorButton(color, allow_none)
        b.changed = self.update_preview
        return b

    def _build_shape(self, spec: dict) -> None:
        self.kind_box = QComboBox()
        self.kind_box.setIconSize(shapes_lib.ICON_SIZE)
        self.kind_box.setMaxVisibleItems(20)
        for cat, cat_label in shapes_lib.CATEGORIES.items():
            self.kind_box.addItem("— " + cat_label + " —")
            self.kind_box.model().item(self.kind_box.count() - 1).setEnabled(False)
            for k in shapes_lib.by_category(cat):
                self.kind_box.addItem(shapes_lib.icon(k), SHAPES[k], k)
        idx = self.kind_box.findData(spec.get("shape"))
        self.kind_box.setCurrentIndex(idx if idx >= 0 else self.kind_box.findData("rect"))
        self.kind_box.currentIndexChanged.connect(self.update_preview)
        self.form.addRow(tr("Kiểu hình:"), self.kind_box)
        self.fill = self._color(spec.get("fill"))
        self.no_fill = QCheckBox(tr("Không tô nền"))
        self.no_fill.setChecked(not spec.get("fill"))
        self.no_fill.toggled.connect(self.update_preview)
        row = QHBoxLayout()
        row.addWidget(self.fill)
        row.addWidget(self.no_fill)
        self.form.addRow(tr("Màu nền:"), row)
        self.line = self._color(spec.get("line") or "#000000")
        self.form.addRow(tr("Màu viền:"), self.line)
        self.line_w = QDoubleSpinBox()
        self.line_w.setRange(0, 20)
        self.line_w.setSingleStep(0.5)
        self.line_w.setValue(float(spec.get("line_w", 1.5)))
        self.line_w.valueChanged.connect(self.update_preview)
        self.form.addRow(tr("Độ dày viền:"), self.line_w)
        self.text = QLineEdit(spec.get("text", ""))
        self.text.textChanged.connect(self.update_preview)
        self.form.addRow(tr("Chữ trong hình:"), self.text)
        self.text_color = self._color(spec.get("text_color") or "#FFFFFF")
        self.form.addRow(tr("Màu chữ:"), self.text_color)
        self.font_size = QSpinBox()
        self.font_size.setRange(6, 72)
        self.font_size.setValue(int(spec.get("font_size", 12)))
        self.font_size.valueChanged.connect(self.update_preview)
        self.form.addRow(tr("Cỡ chữ:"), self.font_size)

    @staticmethod
    def _grouped_box(categories: dict, members, label_of, icon_of, icon_size) -> QComboBox:
        box = QComboBox()
        box.setIconSize(icon_size)
        box.setMaxVisibleItems(18)
        for cat, cat_label in categories.items():
            box.addItem("— " + cat_label + " —")
            box.model().item(box.count() - 1).setEnabled(False)
            for k in members(cat):
                box.addItem(icon_of(k), label_of(k), k)
        return box

    @staticmethod
    def _select(box: QComboBox, key, fallback) -> None:
        idx = box.findData(key)
        box.setCurrentIndex(idx if idx >= 0 else box.findData(fallback))

    def _build_smartart(self, spec: dict) -> None:
        from PySide6.QtCore import QSize

        self.layout_box = self._grouped_box(smartart_lib.CATEGORIES, smartart_lib.by_category, smartart_lib.label,
                                            lambda k: smartart_lib.thumbnail(k, QSize(48, 32)), QSize(48, 32))
        self._select(self.layout_box, spec.get("layout"), "process")
        self.layout_box.currentIndexChanged.connect(self._layout_changed)
        self.form.addRow(tr("Bố cục:"), self.layout_box)
        self.items = QPlainTextEdit("\n".join(spec.get("items", [])))
        self.items.setMinimumHeight(130)
        self.items.textChanged.connect(self._items_changed)
        self.form.addRow(tr("Nội dung:"), self.items)
        self.sa_hint = QLabel()
        self.sa_hint.setObjectName("Muted")
        self.sa_hint.setWordWrap(True)
        self.form.addRow(self.sa_hint)
        self.color = self._color(spec.get("color") or "#4472C4")
        self.form.addRow(tr("Màu chủ đạo:"), self.color)
        self._images = {str(k): v for k, v in (spec.get("images") or {}).items() if isinstance(v, str)}
        self.pic_row = QWidget()
        row = QHBoxLayout(self.pic_row)
        row.setContentsMargins(0, 0, 0, 0)
        self.pic_item = QComboBox()
        row.addWidget(self.pic_item, 1)
        for text, slot in ((tr("Chọn ảnh..."), self._pick_picture), (tr("Xóa ảnh"), self._clear_picture)):
            b = QPushButton(text)
            b.clicked.connect(slot)
            row.addWidget(b)
        self.pic_label = QLabel(tr("Ảnh cho mục:"))
        self.form.addRow(self.pic_label, self.pic_row)
        self._layout_changed()

    def _layout_changed(self, *_a) -> None:
        key = self.layout_box.currentData()
        self.sa_hint.setText(smartart_lib.hint(key))
        pic = key in smartart_lib.PICTURE_LAYOUTS
        self.pic_row.setVisible(pic)
        self.pic_label.setVisible(pic)
        self._items_changed()

    def _items_changed(self) -> None:
        cur = max(0, self.pic_item.currentIndex())
        self.pic_item.blockSignals(True)
        self.pic_item.clear()
        lines = [ln.strip() for ln in self.items.toPlainText().split("\n") if ln.strip()]
        for i, ln in enumerate(lines):
            mark = " 🖼" if str(i) in self._images else ""
            self.pic_item.addItem(f"{i + 1}. {ln}{mark}", i)
        self.pic_item.setCurrentIndex(min(cur, self.pic_item.count() - 1))
        self.pic_item.blockSignals(False)
        self.update_preview()

    def _pick_picture(self) -> None:
        from PySide6.QtWidgets import QFileDialog, QMessageBox

        if self.pic_item.currentIndex() < 0:
            return
        path, _f = QFileDialog.getOpenFileName(self, tr("Chọn ảnh"), "",
                                               tr("Ảnh") + " (*.png *.jpg *.jpeg *.bmp *.gif *.webp)")
        if not path:
            return
        img = QImage(path)
        try:
            self._images[str(self.pic_item.currentData())] = smartart_lib.encode_picture(img)
        except ValueError:
            QMessageBox.warning(self, tr("Chọn ảnh"), tr("Không đọc được ảnh này."))
            return
        self._items_changed()

    def _clear_picture(self) -> None:
        self._images.pop(str(self.pic_item.currentData()), None)
        self._items_changed()

    def _build_chart(self, spec: dict) -> None:
        from PySide6.QtCore import QSize

        self.type_box = self._grouped_box(chart_lib.CATEGORIES, chart_lib.by_category, chart_lib.label,
                                          lambda k: chart_lib.thumbnail(k, QSize(48, 32)), QSize(48, 32))
        self._select(self.type_box, chart_lib.chart_type(spec), "column")
        self.type_box.currentIndexChanged.connect(self._chart_type_changed)
        self.form.addRow(tr("Loại:"), self.type_box)
        self.title = QLineEdit(spec.get("title", ""))
        self.title.textChanged.connect(self.update_preview)
        self.form.addRow(tr("Tiêu đề:"), self.title)
        self.table = QTableWidget(0, 0)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.setMinimumHeight(150)
        self._fill_table(spec.get("categories", []), spec.get("series", []))
        self.table.itemChanged.connect(self.update_preview)
        self.table.horizontalHeader().sectionDoubleClicked.connect(self._rename_series)
        self.form.addRow(self.table)
        row = QHBoxLayout()
        for text, slot in ((tr("+ Hàng"), self._add_row), (tr("+ Chuỗi"), self._add_col),
                           (tr("− Hàng"), self._del_row), (tr("− Chuỗi"), self._del_col),
                           (tr("Nhập từ bảng tính..."), self._import_sheet)):
            b = QPushButton(text)
            b.clicked.connect(slot)
            row.addWidget(b)
        self.form.addRow(row)
        self.chart_hint = QLabel()
        self.chart_hint.setObjectName("Muted")
        self.chart_hint.setWordWrap(True)
        self.form.addRow(self.chart_hint)
        opts = QHBoxLayout()
        self.legend_box = QComboBox()
        for k, v in chart_lib.LEGEND.items():
            self.legend_box.addItem(v, k)
        self._select(self.legend_box, spec.get("legend", "bottom"), "bottom")
        self.legend_box.currentIndexChanged.connect(self.update_preview)
        self.palette_box = QComboBox()
        for k, v in chart_lib.PALETTE_NAMES.items():
            self.palette_box.addItem(v, k)
        self._select(self.palette_box, spec.get("palette", "office"), "office")
        self.palette_box.currentIndexChanged.connect(self.update_preview)
        opts.addWidget(QLabel(tr("Chú giải:")))
        opts.addWidget(self.legend_box)
        opts.addWidget(QLabel(tr("Bảng màu:")))
        opts.addWidget(self.palette_box)
        self.form.addRow(opts)
        checks = QHBoxLayout()
        self.labels_box = QCheckBox(tr("Nhãn dữ liệu"))
        self.labels_box.setChecked(bool(spec.get("labels", False)))
        self.grid_box = QCheckBox(tr("Đường lưới"))
        self.grid_box.setChecked(bool(spec.get("grid", True)))
        for c in (self.labels_box, self.grid_box):
            c.toggled.connect(self.update_preview)
            checks.addWidget(c)
        self.form.addRow(checks)
        axes = QHBoxLayout()
        self.x_title = QLineEdit(spec.get("x_title", ""))
        self.x_title.setPlaceholderText(tr("Tên trục ngang"))
        self.y_title = QLineEdit(spec.get("y_title", ""))
        self.y_title.setPlaceholderText(tr("Tên trục dọc"))
        for e in (self.x_title, self.y_title):
            e.textChanged.connect(self.update_preview)
            axes.addWidget(e)
        self.form.addRow(tr("Tên trục:"), axes)
        self._chart_type_changed()

    def _fill_table(self, cats, series) -> None:
        self.table.blockSignals(True)
        self.table.clear()
        self.table.setRowCount(len(cats))
        self.table.setColumnCount(len(series) + 1)
        self.table.setHorizontalHeaderLabels([tr("Nhãn")] + [str(s[0]) for s in series])
        for r, c in enumerate(cats):
            self.table.setItem(r, 0, QTableWidgetItem(str(c)))
            for j, (_n, vals) in enumerate(series):
                v = vals[r] if r < len(vals) else 0
                self.table.setItem(r, j + 1, QTableWidgetItem(f"{float(v):g}"))
        self.table.blockSignals(False)

    def _chart_type_changed(self, *_a) -> None:
        t = self.type_box.currentData()
        cat = chart_lib.TYPES[t][0]
        hints = {"pie": tr("Biểu đồ tròn và vành khuyên dùng chuỗi đầu tiên."),
                 "scatter": tr("Cột Nhãn là giá trị X (số); mỗi chuỗi là một dãy giá trị Y.")}
        self.chart_hint.setText(tr("Nhấp đúp tiêu đề cột để đổi tên chuỗi.") + " " + hints.get(cat, ""))
        no_labels = t in chart_lib.LABELS_UNSUPPORTED
        self.labels_box.setEnabled(not no_labels)
        self.labels_box.setToolTip(tr("Biểu đồ vùng chưa hỗ trợ nhãn dữ liệu.") if no_labels else "")
        axes = cat != "pie"
        self.grid_box.setEnabled(axes)
        self.x_title.setEnabled(axes)
        self.y_title.setEnabled(axes)
        self.update_preview()

    def _import_sheet(self) -> None:
        from PySide6.QtWidgets import QFileDialog, QMessageBox

        from minioffice.modules.writer import tables

        path, _f = QFileDialog.getOpenFileName(self, tr("Nhập dữ liệu từ bảng tính"), "",
                                               tr("Bảng tính") + " (*.xlsx *.xlsm *.csv *.tsv *.txt)")
        if not path:
            return
        try:
            cats, series = chart_lib.rows_to_data(tables.spreadsheet_rows(path))
        except Exception as exc:  # noqa: BLE001 - damaged/unsupported file: tell the user
            QMessageBox.warning(self, tr("Nhập dữ liệu từ bảng tính"),
                                tr("Không đọc được dữ liệu: {v}", v=str(exc)))
            return
        self._fill_table(cats, series)
        self.update_preview()

    def _rename_series(self, col: int) -> None:
        from PySide6.QtWidgets import QInputDialog

        if col == 0:
            return
        item = self.table.horizontalHeaderItem(col)
        name, ok = QInputDialog.getText(self, tr("Tên chuỗi"), tr("Tên chuỗi:"), text=item.text() if item else "")
        if ok and name.strip():
            self.table.setHorizontalHeaderItem(col, QTableWidgetItem(name.strip()))
            self.update_preview()

    def _add_row(self) -> None:
        r = self.table.rowCount()
        self.table.insertRow(r)
        self.table.setItem(r, 0, QTableWidgetItem(tr("Mục {n}", n=r + 1)))
        for c in range(1, self.table.columnCount()):
            self.table.setItem(r, c, QTableWidgetItem("0"))
        self.update_preview()

    def _add_col(self) -> None:
        c = self.table.columnCount()
        self.table.insertColumn(c)
        self.table.setHorizontalHeaderItem(c, QTableWidgetItem(tr("Chuỗi {v}", v=c)))
        for r in range(self.table.rowCount()):
            self.table.setItem(r, c, QTableWidgetItem("0"))
        self.update_preview()

    def _del_row(self) -> None:
        if self.table.rowCount() > 1:
            self.table.removeRow(self.table.currentRow() if self.table.currentRow() >= 0 else self.table.rowCount() - 1)
            self.update_preview()

    def _del_col(self) -> None:
        if self.table.columnCount() > 2:
            c = self.table.currentColumn()
            self.table.removeColumn(c if c >= 1 else self.table.columnCount() - 1)
            self.update_preview()

    def _build_textart(self, spec: dict) -> None:
        self.text = QPlainTextEdit(spec.get("text", ""))
        self.text.setFixedHeight(70)
        self.text.textChanged.connect(self.update_preview)
        self.form.addRow(tr("Nội dung:"), self.text)
        self.style_list = QListWidget()
        self.style_list.addItems(list(TEXT_ART))
        self.style_list.setCurrentRow(int(spec.get("style", 0)) % len(TEXT_ART))
        self.style_list.setFixedHeight(130)
        self.style_list.currentRowChanged.connect(self.update_preview)
        self.form.addRow(tr("Kiểu:"), self.style_list)
        self.font_box = QFontComboBox()
        self.font_box.setCurrentFont(QFont(spec.get("font", "Arial")))
        self.font_box.currentFontChanged.connect(self.update_preview)
        self.form.addRow(tr("Phông chữ:"), self.font_box)
        self.size = QSpinBox()
        self.size.setRange(8, 200)
        self.size.setValue(int(spec.get("size", 40)))
        self.size.valueChanged.connect(self.update_preview)
        self.form.addRow(tr("Cỡ chữ:"), self.size)
        self.bold = QCheckBox(tr("Chữ đậm"))
        self.bold.setChecked(bool(spec.get("bold", True)))
        self.bold.toggled.connect(self.update_preview)
        self.form.addRow(self.bold)

    def _build_textbox(self, spec: dict) -> None:
        self.text = QPlainTextEdit(spec.get("text", ""))
        self.text.setFixedHeight(90)
        self.text.textChanged.connect(self.update_preview)
        self.form.addRow(tr("Nội dung:"), self.text)
        self.font_box = QFontComboBox()
        self.font_box.setCurrentFont(QFont(spec.get("font", "Arial")))
        self.font_box.currentFontChanged.connect(self.update_preview)
        self.form.addRow(tr("Phông chữ:"), self.font_box)
        self.size = QSpinBox()
        self.size.setRange(6, 96)
        self.size.setValue(int(spec.get("size", 11)))
        self.size.valueChanged.connect(self.update_preview)
        self.bold = QCheckBox(tr("Đậm"))
        self.bold.setChecked(bool(spec.get("bold")))
        self.italic = QCheckBox(tr("Nghiêng"))
        self.italic.setChecked(bool(spec.get("italic")))
        row = QHBoxLayout()
        row.addWidget(self.size)
        for b in (self.bold, self.italic):
            b.toggled.connect(self.update_preview)
            row.addWidget(b)
        self.form.addRow(tr("Cỡ chữ:"), row)
        self.text_color = self._color(spec.get("color") or "#000000")
        self.form.addRow(tr("Màu chữ:"), self.text_color)
        self.align_box = QComboBox()
        for key, label in (("left", tr("Trái")), ("center", tr("Giữa")), ("right", tr("Phải"))):
            self.align_box.addItem(label, key)
        self.align_box.setCurrentIndex(max(0, self.align_box.findData(spec.get("align", "left"))))
        self.valign_box = QComboBox()
        for key, label in (("top", tr("Trên")), ("middle", tr("Giữa")), ("bottom", tr("Dưới"))):
            self.valign_box.addItem(label, key)
        self.valign_box.setCurrentIndex(max(0, self.valign_box.findData(spec.get("valign", "top"))))
        row = QHBoxLayout()
        for box in (self.align_box, self.valign_box):
            box.currentIndexChanged.connect(self.update_preview)
            row.addWidget(box)
        self.form.addRow(tr("Căn chữ:"), row)
        self.fill = self._color(spec.get("fill") or "#FFFFFF")
        self.no_fill = QCheckBox(tr("Không tô nền"))
        self.no_fill.setChecked(not spec.get("fill"))
        self.no_fill.toggled.connect(self.update_preview)
        row = QHBoxLayout()
        row.addWidget(self.fill)
        row.addWidget(self.no_fill)
        self.form.addRow(tr("Màu nền:"), row)
        self.line = self._color(spec.get("line") or "#404040")
        self.no_line = QCheckBox(tr("Không viền"))
        self.no_line.setChecked(not spec.get("line"))
        self.no_line.toggled.connect(self.update_preview)
        row = QHBoxLayout()
        row.addWidget(self.line)
        row.addWidget(self.no_line)
        self.form.addRow(tr("Màu viền:"), row)
        self.line_w = QDoubleSpinBox()
        self.line_w.setRange(0.25, 12)
        self.line_w.setSingleStep(0.25)
        self.line_w.setValue(float(spec.get("line_w", 1.0)))
        self.line_w.valueChanged.connect(self.update_preview)
        self.form.addRow(tr("Độ dày viền:"), self.line_w)

    # ---- result
    def spec(self) -> dict:
        s = dict(self.spec_in)
        kind = s["kind"]
        if self.w is not None:
            s["w"], s["h"] = self.w.value(), self.h.value()
        if kind == "shape":
            s.update(shape=self.kind_box.currentData(), fill=None if self.no_fill.isChecked() else self.fill.color,
                     line=self.line.color, line_w=self.line_w.value(), text=self.text.text(),
                     text_color=self.text_color.color, font_size=self.font_size.value())
        elif kind == "smartart":
            items = [ln.rstrip() for ln in self.items.toPlainText().split("\n") if ln.strip()]
            s.update(layout=self.layout_box.currentData(), items=items, color=self.color.color)
            s.pop("images", None)
            if s["layout"] in smartart_lib.PICTURE_LAYOUTS:
                imgs = {k: v for k, v in self._images.items() if k.isdigit() and int(k) < len(items)}
                if imgs:
                    s["images"] = imgs
        elif kind == "chart":
            cats, series = [], []
            for c in range(1, self.table.columnCount()):
                head = self.table.horizontalHeaderItem(c)
                series.append([head.text() if head else tr("Chuỗi {v}", v=c), []])
            for r in range(self.table.rowCount()):
                item = self.table.item(r, 0)
                cats.append(item.text() if item else "")
                for c in range(1, self.table.columnCount()):
                    cell = self.table.item(r, c)
                    try:
                        v = float((cell.text() if cell else "0").replace(",", ".") or 0)
                    except ValueError:
                        v = 0.0
                    series[c - 1][1].append(v)
            s.update(type=self.type_box.currentData(), title=self.title.text(), categories=cats, series=series,
                     legend=self.legend_box.currentData(), palette=self.palette_box.currentData(),
                     labels=self.labels_box.isChecked(), grid=self.grid_box.isChecked(),
                     x_title=self.x_title.text(), y_title=self.y_title.text())
        elif kind == "textbox":
            orig = self.spec_in
            s.update(text=self.text.toPlainText(), font=self.font_box.currentFont().family(), size=self.size.value(),
                     bold=self.bold.isChecked(), italic=self.italic.isChecked(), color=self.text_color.color,
                     align=self.align_box.currentData(), valign=self.valign_box.currentData(),
                     fill=None if self.no_fill.isChecked() else self.fill.color,
                     line=None if self.no_line.isChecked() else self.line.color, line_w=self.line_w.value())
            if s.get("rich") and s["text"] != rich_text(textbox_rich(orig)):
                s.pop("rich")   # the text was rewritten here: it takes the box's style
            elif s.get("rich"):
                rich = json.loads(json.dumps(s["rich"]))
                for key, run_key in (("font", "font"), ("size", "size"), ("bold", "b"), ("italic", "i"),
                                     ("color", "color")):
                    if s[key] != orig.get(key):   # changed for the whole box: drop the per-run values
                        for para in rich:
                            for run in para.get("runs") or []:
                                run.pop(run_key, None)
                if s["align"] != orig.get("align"):
                    for para in rich:
                        para["align"] = s["align"]
                s["rich"] = rich
        else:
            s.update(text=self.text.toPlainText() or " ", style=max(0, self.style_list.currentRow()),
                     font=self.font_box.currentFont().family(), size=self.size.value(), bold=self.bold.isChecked())
        return s

    def showEvent(self, e) -> None:  # noqa: N802 - Qt API: the preview box has its real size only now
        super().showEvent(e)
        self.update_preview()

    def resizeEvent(self, e) -> None:  # noqa: N802 - Qt API
        super().resizeEvent(e)
        if self.isVisible():
            self.update_preview()

    def update_preview(self, *_a) -> None:
        try:
            img = render_spec(self.spec())
        except Exception as exc:  # noqa: BLE001 - show the problem instead of crashing the dialog
            self.error.setText(str(exc))
            return
        self.error.setText("")
        pix = QPixmap.fromImage(img)
        box = self.preview.size() - QSizeF(16, 16).toSize()
        if pix.deviceIndependentSize().width() > box.width() or pix.deviceIndependentSize().height() > box.height():
            pix = pix.scaled(box * pix.devicePixelRatio(), Qt.AspectRatioMode.KeepAspectRatio,
                             Qt.TransformationMode.SmoothTransformation)
        self.preview.setPixmap(pix)


class FieldDialog(QDialog):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Chèn trường"))
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(tr("Chọn trường. Word cập nhật giá trị khi mở, in hoặc nhấn F9.")))
        self.list = QListWidget()
        for code, label in FIELDS.items():
            self.list.addItem(f"{code} — {label}")
        self.list.setCurrentRow(0)
        self.list.itemDoubleClicked.connect(self.accept)
        lay.addWidget(self.list)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def code(self) -> str:
        return list(FIELDS)[max(0, self.list.currentRow())]


class ItemsDialog(QDialog):
    """Edit the choices of a drop-down list content control."""

    def __init__(self, title: str, items: list[str], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Danh sách thả xuống"))
        form = QFormLayout(self)
        self.title = QLineEdit(title)
        form.addRow(tr("Tiêu đề:"), self.title)
        self.items = QPlainTextEdit("\n".join(items))
        form.addRow(tr("Các mục (mỗi dòng một mục):"), self.items)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        form.addRow(bb)

    def values(self) -> tuple[str, list[str]]:
        items = [s.strip() for s in self.items.toPlainText().split("\n") if s.strip()]
        return self.title.text().strip(), items


# ---------------------------------------------------------------- equations
EQUATION_PRESETS = (
    (tr("Công thức nghiệm bậc hai"), "x = (-b \\pm sqrt(b^2 - 4a c))/(2a)"),
    (tr("Định lý Pythagore"), "a^2 + b^2 = c^2"),
    (tr("Diện tích hình tròn"), "S = \\pi r^2"),
    (tr("Tổng dãy số"), "\\sum_(i=1)^n i = (n(n+1))/2"),
    (tr("Tích phân"), "\\int_0^1 x^2 dx = 1/3"),
    (tr("Giới hạn"), "lim_(x \\to 0) (sin x)/x = 1"),
    (tr("Lượng giác"), "sin^2 \\alpha + cos^2 \\alpha = 1"),
    (tr("Khai triển nhị thức"), "(a+b)^2 = a^2 + 2a b + b^2"),
)

EQUATION_SNIPPETS = (
    ("a/b", "()/()", tr("Phân số")), ("x²", "^()", tr("Số mũ")), ("xᵢ", "_()", tr("Chỉ số dưới")),
    ("√", "sqrt()", tr("Căn bậc hai")), ("∑", "\\sum_(i=1)^n ", tr("Tổng")), ("∫", "\\int_a^b ", tr("Tích phân")),
    ("lim", "lim_(x \\to 0) ", tr("Giới hạn")), ("( )", "()", tr("Ngoặc")), ("±", "\\pm ", "±"),
    ("×", "\\times ", "×"), ("÷", "\\div ", "÷"), ("≤", "\\le ", "≤"), ("≥", "\\ge ", "≥"), ("≠", "\\ne ", "≠"),
    ("≈", "\\approx ", "≈"), ("∞", "\\infty ", "∞"), ("→", "\\to ", "→"), ("α", "\\alpha ", "α"),
    ("β", "\\beta ", "β"), ("π", "\\pi ", "π"), ("θ", "\\theta ", "θ"), ("Δ", "\\Delta ", "Δ"), ("∈", "\\in ", "∈"),
    ("°", "\\degree ", "°"),
)


class EquationDialog(QDialog):
    """Type an equation in a simple linear syntax and see it drawn."""

    def __init__(self, source: str = "", point_size: float = 12, parent: QWidget | None = None) -> None:
        from minioffice.modules.writer import equation

        super().__init__(parent)
        self._eq = equation
        self.point_size = point_size
        self.setWindowTitle(tr("Phương trình"))
        self.resize(640, 420)
        lay = QVBoxLayout(self)
        grid = QWidget()
        from PySide6.QtWidgets import QGridLayout, QToolButton

        g = QGridLayout(grid)
        g.setContentsMargins(0, 0, 0, 0)
        g.setSpacing(3)
        for i, (label, snippet, tip) in enumerate(EQUATION_SNIPPETS):
            b = QToolButton()
            b.setText(label)
            b.setToolTip(tip)
            b.setMinimumWidth(40)
            b.clicked.connect(lambda _=False, s=snippet: self._insert(s))
            g.addWidget(b, i // 12, i % 12)
        lay.addWidget(grid)
        self.edit = QLineEdit(source)
        self.edit.setPlaceholderText("x = (-b \\pm sqrt(b^2-4a c))/(2a)")
        f = self.edit.font()
        f.setFamily("Consolas")
        f.setStyleHint(QFont.StyleHint.Monospace)
        self.edit.setFont(f)
        self.edit.textChanged.connect(self.update_preview)
        lay.addWidget(self.edit)
        help_ = QLabel(tr("Cú pháp: a/b phân số, x^2 mũ, x_i chỉ số, sqrt(x) căn, (…) nhóm, "
                          "\\alpha \\pi \\sum \\int \\infty \\le \\ge \\ne \\pm \\to … ký hiệu."))
        help_.setObjectName("Muted")
        help_.setWordWrap(True)
        lay.addWidget(help_)
        self.preview = QLabel()
        self.preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview.setMinimumHeight(150)
        self.preview.setStyleSheet("background:#FFFFFF; border:1px solid #C8CED8;")
        lay.addWidget(self.preview, 1)
        self.error = QLabel()
        self.error.setObjectName("Muted")
        lay.addWidget(self.error)
        self.buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.buttons.accepted.connect(self.accept)
        self.buttons.rejected.connect(self.reject)
        lay.addWidget(self.buttons)
        self.update_preview()

    def _insert(self, snippet: str) -> None:
        pos = self.edit.cursorPosition()
        text = self.edit.text()
        self.edit.setText(text[:pos] + snippet + text[pos:])
        inner = snippet.find("()")
        self.edit.setCursorPosition(pos + (inner + 1 if inner >= 0 else len(snippet)))
        self.edit.setFocus()

    def node(self):
        return self._eq.parse(self.edit.text())

    def update_preview(self, *_a) -> None:
        ok = self.buttons.button(QDialogButtonBox.StandardButton.Ok)
        try:
            node = self.node()
        except self._eq.ParseError as exc:
            self.error.setText(tr("Chưa đúng cú pháp: {v}", v=str(exc)) if self.edit.text().strip() else "")
            ok.setEnabled(False)
            self.preview.setPixmap(QPixmap())
            return
        self.error.setText("")
        ok.setEnabled(True)
        self.preview.setPixmap(QPixmap.fromImage(self._eq.render(node, max(18.0, self.point_size * 1.6))))
