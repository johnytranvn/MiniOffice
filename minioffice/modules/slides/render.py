"""Draws slides with QPainter: the editor, thumbnails, slide show, print, PDF and picture export all use this.

Shapes are read from their XML. Inside, one unit is a pixel at 96 dpi (9525 EMU); the painter is scaled to the target, so
a slide looks the same at every size. It is an approximation of PowerPoint's renderer: what it cannot draw (OLE objects
without a picture, 3-D effects...) is shown as a labelled box while editing and always stays in the file.
"""
from __future__ import annotations

import math
from collections import OrderedDict
from dataclasses import dataclass, field
from typing import Any

from pptx.oxml.ns import qn
from PySide6.QtCore import QPointF, QRectF, QSizeF, Qt
from PySide6.QtGui import QBrush, QColor, QFont, QImage, QLinearGradient, QPainter, QPainterPath, QPen, QPixmap, QRadialGradient, QTransform

from minioffice.i18n import tr
from minioffice.modules.slides import chart_painter, geometry
from minioffice.modules.slides.oox import FILLS, NS, child, local, read_color, tag, xml
from minioffice.modules.slides.pptx_io import TITLE_TYPES
from minioffice.modules.slides.textmodel import K, StyleChain, TextDoc
from minioffice.modules.slides.theme_colors import ThemeColors

PX = 9525                      # EMU per pixel
DASH_PATTERNS = {"dash": [4, 3], "sysDash": [3, 1], "dot": [1, 3], "sysDot": [1, 1], "lgDash": [8, 3], "dashDot": [4, 3, 1, 3], "lgDashDot": [8, 3, 1, 3],
         "lgDashDotDot": [8, 3, 1, 3, 1, 3], "sysDashDot": [3, 1, 1, 1], "sysDashDotDot": [3, 1, 1, 1, 1, 1]}
_TITLE = {"title", "ctrTitle"}
_FOOTER = {"dt", "ftr", "sldNum", "hdr"}


@dataclass
class RenderOptions:
    edit_mode: bool = True       # hints for empty placeholders and objects that cannot be drawn
    selected: object | None = None
    hide_text: str | None = None           # id of the shape whose text is being edited
    paras: dict[str, set[int]] = field(default_factory=dict)   # shape id -> paragraphs to draw
    color_mode: str = "color"    # color | gray | bw


def sp_pr(el: Any) -> Any | None:
    return child(el, "grpSpPr") if local(el) == "grpSp" else child(el, "spPr")


def nv(el: Any) -> Any | None:
    """The <p:cNvPr> (id, name, description) of a shape element."""
    for c in el:
        if local(c).startswith("nv"):
            return child(c, "cNvPr")
    return None


def shape_id(el: Any) -> str:
    c = nv(el)
    return c.get("id", "") if c is not None else ""


def placeholder(el: Any) -> Any | None:
    for c in el:
        if local(c).startswith("nv"):
            pr = child(c, "nvPr")
            return child(pr, "ph") if pr is not None else None
    return None


def xfrm_of(el: Any) -> Any | None:
    if local(el) == "graphicFrame":
        return child(el, "xfrm")
    pr = sp_pr(el)
    return child(pr, "xfrm") if pr is not None else None


@dataclass
class Frame:
    """Place of a shape, in pixels."""

    x: float
    y: float
    w: float
    h: float
    rot: float = 0.0
    flip_h: bool = False
    flip_v: bool = False

    def rect(self) -> QRectF:
        return QRectF(self.x, self.y, self.w, self.h)

    def transform(self) -> QTransform:
        """Local coordinates (0,0,w,h) -> slide, rotation included."""
        t = QTransform()
        t.translate(self.x + self.w / 2, self.y + self.h / 2)
        t.rotate(self.rot)
        t.translate(-self.w / 2, -self.h / 2)
        return t

    def bounds(self) -> QRectF:
        return self.transform().mapRect(QRectF(0, 0, self.w, self.h))


def read_frame(xf: Any) -> Frame | None:
    off, ext = child(xf, "off"), child(xf, "ext")
    if off is None or ext is None:
        return None
    return Frame(int(float(off.get("x"))) / PX, int(float(off.get("y"))) / PX, int(float(ext.get("cx"))) / PX, int(float(ext.get("cy"))) / PX,
                 int(xf.get("rot", 0)) / 60000, xf.get("flipH") in ("1", "true"), xf.get("flipV") in ("1", "true"))


class Owner:
    """A slide, layout or master: its part (for pictures and charts) and the placeholders its shapes inherit from."""

    def __init__(self, renderer: "SlideRenderer", obj: Any, number: int | None = None) -> None:
        self.obj, self.part, self.number = obj, obj.part, number
        self.element = obj._element
        up: list[Any] = []
        if hasattr(obj, "slide_layout"):
            up = [obj.slide_layout, obj.slide_layout.slide_master]
        elif hasattr(obj, "slide_master"):
            up = [obj.slide_master]
        self.up = up
        self.master = up[-1] if up else obj
        self.theme = renderer.theme_of(self.master)
        self._parents: dict[Any, list[Any]] = {}

    def parents(self, el: Any) -> list[Any]:
        """The placeholders of layout and master that *el* takes its place and look from."""
        ph = placeholder(el)
        if ph is None:
            return []
        out: list[Any] = []
        idx, kind = ph.get("idx", "0"), ph.get("type", "obj")
        for level, obj in enumerate(self.up):
            found = by_type = None
            want = "title" if kind in _TITLE else ("body" if kind not in _FOOTER else kind)
            for s in obj._element.cSld.spTree:
                p = placeholder(s) if isinstance(s.tag, str) else None
                if p is None:
                    continue
                t = p.get("type", "obj")
                is_layout = level == 0 and len(self.up) == 2
                if is_layout and p.get("idx", "0") == idx and (t == kind or idx != "0" or (t in _TITLE and kind in _TITLE)):
                    found = s
                    break
                if t == kind or (t == "title" and want == "title") or (not is_layout and t == want):
                    by_type = by_type if by_type is not None else s
            got = found if found is not None else by_type
            if got is not None:
                out.append(got)
                if found is not None:
                    kind = placeholder(got).get("type", "obj")
        return out


class SlideRenderer:
    def __init__(self, prs: Any) -> None:
        self.prs = prs
        self._themes: dict[int, ThemeColors] = {}
        self._img: OrderedDict[tuple, QImage] = OrderedDict()
        self._charts: dict[int, tuple[bytes, Any]] = {}
        self.color_mode = "color"

    @property
    def slide_w(self) -> int:
        return int(self.prs.slide_width or 9144000)

    @property
    def slide_h(self) -> int:
        return int(self.prs.slide_height or 6858000)

    @property
    def theme(self) -> ThemeColors:
        return self.theme_of(self.prs.slide_master)

    def theme_of(self, master: Any) -> ThemeColors:
        key = id(master.part)
        if key not in self._themes:
            self._themes[key] = ThemeColors(self.prs, master)
        return self._themes[key]

    def reset(self) -> None:
        """After a change of theme, undo or anything else that may alter cached colours and charts."""
        self._themes.clear()
        self._charts.clear()

    def tone(self, c: QColor) -> QColor:
        if self.color_mode == "color":
            return c
        g = round(0.299 * c.red() + 0.587 * c.green() + 0.114 * c.blue())
        if self.color_mode == "bw":
            g = 255 if g > 150 else 0
        return QColor(g, g, g, c.alpha())

    # ----------------------------------------------------------- slides
    def owner(self, slide: Any) -> Owner:
        number = None
        if hasattr(slide, "slide_layout"):
            ids = list(self.prs.slides._sldIdLst)
            for i, el in enumerate(ids):
                rel = self.prs.part.rels._rels.get(el.get(qn("r:id")))
                if rel is not None and rel.target_part is slide.part:
                    number = i + int(self.prs._element.get("firstSlideNum", 1))
                    break
        return Owner(self, slide, number)

    def render_image(self, slide: Any, width: int, opts: RenderOptions | None = None) -> QImage:
        width = max(1, int(width))
        height = max(1, round(width * self.slide_h / self.slide_w))
        img = QImage(width, height, QImage.Format.Format_ARGB32_Premultiplied)
        img.fill(Qt.GlobalColor.white)
        p = QPainter(img)
        self.paint(p, slide, QRectF(0, 0, width, height), opts or RenderOptions(edit_mode=False))
        p.end()
        return img

    def paint(self, p: QPainter, slide: Any, target: QRectF, opts: RenderOptions) -> None:
        mode, self.color_mode = self.color_mode, opts.color_mode if opts.color_mode != "color" else self.color_mode
        p.save()
        self.hints(p)
        p.setClipRect(target, Qt.ClipOperation.IntersectClip)
        p.translate(target.topLeft())
        p.scale(target.width() * PX / self.slide_w, target.height() * PX / self.slide_h)
        own = self.owner(slide)
        try:
            self.paint_background(p, own)
            self.paint_decorations(p, own, opts)
            for el in self.elements(slide):
                self.paint_element(p, el, own, opts)
        finally:
            self.color_mode = mode
            p.restore()

    @staticmethod
    def hints(p: QPainter) -> None:
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        p.setRenderHint(QPainter.RenderHint.TextAntialiasing)

    @staticmethod
    def elements(slide: Any) -> list[Any]:
        return [e for e in slide._element.cSld.spTree if local(e) in ("sp", "pic", "graphicFrame", "cxnSp", "grpSp", "AlternateContent", "contentPart")]

    def paint_background(self, p: QPainter, own: Owner) -> None:
        rect = QRectF(0, 0, self.slide_w / PX, self.slide_h / PX)
        p.fillRect(rect, self.tone(own.theme.get("bg1") or QColor("white")))
        for obj in (own.obj, *own.up):
            bg = child(obj._element.cSld, "bg")
            if bg is None:
                continue
            pr, ref = child(bg, "bgPr"), child(bg, "bgRef")
            fill, ph = child(pr, *FILLS) if pr is not None else None, None
            if ref is not None:
                ph = read_color(ref, own.theme)
                idx = int(ref.get("idx", 1001)) - 1001
                styles = own.theme.bg_styles
                fill = styles[idx] if 0 <= idx < len(styles) else None
                if fill is None and ph is not None:
                    p.fillRect(rect, self.tone(ph))
                    return
            path = QPainterPath()
            path.addRect(rect)
            self._fill_path(p, path, rect, fill, own if ref is None else None, own.theme, ph)
            return

    def paint_decorations(self, p: QPainter, own: Owner, opts: RenderOptions) -> None:
        """Objects of master and layout that show through (not their placeholders)."""
        show = [o for o in (own.obj, *own.up) if hasattr(o, "_element")]
        chain, visible = [], True
        for i, obj in enumerate(show):
            if i and visible:
                chain.append(obj)
            if obj._element.get("showMasterSp", "1") in ("0", "false"):
                visible = False
        for obj in reversed(chain):
            o = Owner(self, obj, own.number)
            for el in self.elements(obj):
                if placeholder(el) is None:
                    self.paint_element(p, el, o, opts)

    # ----------------------------------------------------------- frames
    def frame(self, el: Any, own: Owner | None) -> Frame | None:
        if local(el) == "AlternateContent":
            el = self.resolve(el)
            if el is None:
                return None
        for e in (el, *(own.parents(el) if own is not None else [])):
            xf = xfrm_of(e)
            f = read_frame(xf) if xf is not None else None
            if f is not None:
                return f
        return None

    @staticmethod
    def resolve(el: Any) -> Any | None:
        """The usable branch of <mc:AlternateContent>."""
        if local(el) != "AlternateContent":
            return el
        for branch in (*[c for c in el if local(c) == "Choice" and c.get("Requires", "") in ("p14", "a14", "v")], *[c for c in el if local(c) == "Fallback"],
                       *[c for c in el if local(c) == "Choice"]):
            for e in branch:
                if local(e) in ("sp", "pic", "graphicFrame", "cxnSp", "grpSp"):
                    return e
        return None

    def shape_rect(self, shape: Any, scale: float) -> QRectF | None:
        """Unrotated frame of a python-pptx shape in the units of *scale* (target units per EMU)."""
        try:
            box = shape.left, shape.top, shape.width, shape.height
        except (AttributeError, ValueError):
            return None
        return None if None in box else QRectF(*(v * scale for v in box))

    # ---------------------------------------------------------- objects
    def paint_element(self, p: QPainter, el: Any, own: Owner, opts: RenderOptions, frame: Frame | None = None) -> None:
        el = self.resolve(el)
        f = frame or (self.frame(el, own) if el is not None else None)
        c = nv(el) if el is not None else None
        if f is None or (c is not None and c.get("hidden") in ("1", "true")):
            return
        p.save()
        p.setTransform(f.transform(), True)
        try:
            self.paint_local(p, el, own, f, opts)
        finally:
            p.restore()

    def paint_local(self, p: QPainter, el: Any, own: Owner, f: Frame, opts: RenderOptions) -> None:
        """Draw a shape at the origin, without its rotation."""
        kind = local(el)
        rect = QRectF(0, 0, f.w, f.h)
        if kind == "grpSp":
            self._group(p, el, own, f, opts)
        elif kind == "pic":
            self._effects(p, el, own, f, lambda q: self._picture(q, el, own, f, RenderOptions(edit_mode=False)))
            self._picture(p, el, own, f, opts)
        elif kind == "graphicFrame":
            self._graphic(p, el, own, rect, opts)
        else:
            sid = shape_id(el)
            geom_only = lambda q: self._shape(q, el, own, f)  # noqa: E731
            has_fill = self._fill_of(el, own)[0] is not None
            self._effects(p, el, own, f, geom_only if has_fill else (lambda q: (geom_only(q), self._text(q, el, own, f, RenderOptions(edit_mode=False)))))
            geom_only(p)
            if opts.hide_text != sid:
                self._text(p, el, own, f, opts)

    def _group(self, p: QPainter, el: Any, own: Owner, f: Frame, opts: RenderOptions) -> None:
        xf = xfrm_of(el)
        off, ext = (child(xf, "chOff"), child(xf, "chExt")) if xf is not None else (None, None)
        ox, oy = (int(off.get("x")) / PX, int(off.get("y")) / PX) if off is not None else (f.x, f.y)
        cw, ch = (max(1e-3, int(ext.get("cx")) / PX), max(1e-3, int(ext.get("cy")) / PX)) if ext is not None else (f.w, f.h)
        sx, sy = f.w / cw, f.h / ch
        for e in el:
            if local(e) not in ("sp", "pic", "graphicFrame", "cxnSp", "grpSp", "AlternateContent"):
                continue
            e = self.resolve(e)
            c = self.frame(e, own) if e is not None else None
            if c is None:
                continue
            if 45 <= c.rot % 180 < 135:  # a turned child is stretched along the other axis
                w, h = c.w * sy, c.h * sx
            else:
                w, h = c.w * sx, c.h * sy
            cx, cy = (c.x + c.w / 2 - ox) * sx, (c.y + c.h / 2 - oy) * sy
            # a mirrored group mirrors the places and shapes of its members, never their text
            cx, cy = f.w - cx if f.flip_h else cx, f.h - cy if f.flip_v else cy
            rot = -c.rot % 360 if f.flip_h != f.flip_v else c.rot
            self.paint_element(p, e, own, opts, Frame(cx - w / 2, cy - h / 2, w, h, rot, c.flip_h != f.flip_h, c.flip_v != f.flip_v))

    # ------------------------------------------------- fills and lines
    def _style(self, el: Any, name: str, theme: ThemeColors) -> tuple[int, QColor | None]:
        st = child(el, "style")
        ref = child(st, name) if st is not None else None
        return (int(ref.get("idx", "0")) if ref.get("idx", "0").isdigit() else 0, read_color(ref, theme)) if ref is not None else (0, None)

    def _fill_of(self, el: Any, own: Owner) -> tuple[Any | None, QColor | None]:
        """(fill element, colour that stands for phClr)."""
        for e in (el, *own.parents(el)):
            pr = sp_pr(e)
            f = child(pr, *FILLS) if pr is not None else None
            if f is not None:
                return (None if local(f) in ("noFill", "grpFill") else f), None
        idx, col = self._style(el, "fillRef", own.theme)
        if not idx or col is None:
            return None, None
        st = own.theme.fill_styles
        if 1 <= idx <= len(st) and local(st[idx - 1]) in ("solidFill", "gradFill"):
            return st[idx - 1], col
        return xml('<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'), col

    def _fill_path(self, p: QPainter, path: QPainterPath, rect: QRectF, fill: Any | None, own: Owner | None, theme: ThemeColors, ph: QColor | None = None) -> None:
        if fill is None:
            return
        kind = local(fill)
        if kind == "solidFill":
            c = read_color(fill, theme, ph)
            if c is not None:
                p.fillPath(path, self.tone(c))
        elif kind == "gradFill":
            p.fillPath(path, self._gradient(fill, rect, theme, ph))
        elif kind == "pattFill":
            p.fillPath(path, self._pattern(fill, theme))
        elif kind == "blipFill" and own is not None:
            img = self.image(fill, own.part, theme)
            if img is None:
                return
            p.save()
            p.setClipPath(path, Qt.ClipOperation.IntersectClip)
            if child(fill, "tile") is not None:
                b = QBrush(QPixmap.fromImage(img))
                p.fillRect(rect, b)
            else:
                p.drawImage(rect, img, _crop(fill, img))
            p.restore()

    def _gradient(self, fill: Any, rect: QRectF, theme: ThemeColors, ph: QColor | None = None) -> QBrush:
        lst, lin, pth = child(fill, "gsLst"), child(fill, "lin"), child(fill, "path")
        if pth is not None:
            g: Any = QRadialGradient(rect.center(), math.hypot(rect.width(), rect.height()) / 2)
        else:
            a = math.radians(int(lin.get("ang", 0)) / 60000 if lin is not None else 90)
            c = rect.center()
            d = abs(math.cos(a)) * rect.width() / 2 + abs(math.sin(a)) * rect.height() / 2
            v = QPointF(math.cos(a) * d, math.sin(a) * d)
            g = QLinearGradient(c - v, c + v)
        for gs in lst if lst is not None else ():
            col = read_color(gs, theme, ph)
            if col is not None:
                g.setColorAt(max(0.0, min(1.0, int(gs.get("pos", 0)) / 100000)), self.tone(col))
        return QBrush(g)

    def _pattern(self, fill: Any, theme: ThemeColors) -> QBrush:
        fg = self.tone(read_color(child(fill, "fgClr"), theme) or QColor("black"))
        bg = self.tone(read_color(child(fill, "bgClr"), theme) or QColor("white"))
        return QBrush(pattern_pixmap(fill.get("prst", "pct50"), fg, bg))

    def _pen_of(self, el: Any, own: Owner) -> tuple[QPen | None, Any | None]:
        for e in (el, *own.parents(el)):
            pr = sp_pr(e)
            ln = child(pr, "ln") if pr is not None else None
            if ln is not None:
                break
        else:
            ln = None
        idx, ref = self._style(el, "lnRef", own.theme)
        fill = child(ln, *FILLS) if ln is not None else None
        if fill is not None and local(fill) == "noFill":
            return None, ln
        col = None
        if fill is not None:
            gs = child(fill, "gsLst")
            col = read_color(gs[0] if gs is not None and len(gs) else fill, own.theme, ref)
        elif idx:
            col = ref
        if col is None:
            return None, ln
        widths = own.theme.line_widths
        w = int(ln.get("w")) if ln is not None and ln.get("w") else (widths[idx - 1] if 1 <= idx <= len(widths) else 9525)
        return self.make_pen(ln, col, max(0.35, w / PX)), ln

    def make_pen(self, ln: Any | None, col: QColor, width: float) -> QPen:
        pen = QPen(self.tone(col), width)
        dash = child(ln, "prstDash") if ln is not None else None
        if dash is not None and dash.get("val", "solid") in DASH_PATTERNS:
            pen.setDashPattern([float(v) for v in DASH_PATTERNS[dash.get("val")]])
        cap = ln.get("cap", "flat") if ln is not None else "flat"
        pen.setCapStyle({"rnd": Qt.PenCapStyle.RoundCap, "sq": Qt.PenCapStyle.SquareCap}.get(cap, Qt.PenCapStyle.FlatCap))
        pen.setJoinStyle(Qt.PenJoinStyle.MiterJoin if ln is not None and child(ln, "miter") is not None else Qt.PenJoinStyle.RoundJoin)
        return pen

    def outline(self, el: Any, own: Owner | None, f: Frame) -> tuple[QPainterPath, QPainterPath | None, bool]:
        rect = QRectF(0, 0, f.w, f.h)
        geom = None
        for e in (el, *(own.parents(el) if own is not None else [])):
            pr = sp_pr(e)
            geom = child(pr, "custGeom", "prstGeom") if pr is not None else None
            if geom is not None:
                break
        path, extra, line = geometry.outline(geom, rect)
        if f.flip_h or f.flip_v:
            t = QTransform().translate(f.w if f.flip_h else 0, f.h if f.flip_v else 0).scale(-1 if f.flip_h else 1, -1 if f.flip_v else 1)
            path, extra = t.map(path), t.map(extra) if extra is not None else None
        return path, extra, line

    def _shape(self, p: QPainter, el: Any, own: Owner, f: Frame) -> None:
        path, extra, only_line = self.outline(el, own, f)
        if not only_line:
            fill, ph = self._fill_of(el, own)
            if fill is not None:
                self._fill_path(p, path, QRectF(0, 0, f.w, f.h), fill, own, own.theme, ph)
        pen, ln = self._pen_of(el, own)
        if pen is None:
            return
        self._stroke(p, path, pen, ln, only_line)
        if extra is not None:
            p.strokePath(extra, pen)

    def _stroke(self, p: QPainter, path: QPainterPath, pen: QPen, ln: Any | None, open_: bool) -> None:
        heads = [(e, child(ln, n)) for e, n in ((0, "headEnd"), (1, "tailEnd"))] if ln is not None and open_ else []
        heads = [(e, h) for e, h in heads if h is not None and h.get("type", "none") != "none"]
        if not heads or path.elementCount() < 2:
            p.strokePath(path, pen)
            return
        body = QPainterPath(path)
        n = path.elementCount()
        pt = lambda i: QPointF(path.elementAt(i).x, path.elementAt(i).y)  # noqa: E731
        size = {"sm": 2.0, "med": 3.0, "lg": 5.0}
        for end, h in heads:
            tip = pt(n - 1) if end else pt(0)
            frm = next((q for q in (pt(i) for i in (range(n - 2, -1, -1) if end else range(1, n))) if (q - tip).manhattanLength() > 0.01), None)
            if frm is None:
                continue
            w = max(pen.widthF(), 1.4)
            length, half = w * size.get(h.get("len", "med"), 3), w * size.get(h.get("w", "med"), 3) / 2
            a = math.atan2(tip.y() - frm.y(), tip.x() - frm.x())
            t = QTransform().translate(tip.x(), tip.y()).rotateRadians(a)
            head, kind = QPainterPath(), h.get("type")
            if kind == "oval":
                head.addEllipse(QPointF(0, 0), half, half)
            elif kind == "diamond":
                head.addPolygon([QPointF(half, 0), QPointF(0, half), QPointF(-half, 0), QPointF(0, -half)])
            elif kind == "stealth":
                head.addPolygon([QPointF(0, 0), QPointF(-length, half), QPointF(-length * 0.65, 0), QPointF(-length, -half)])
            else:
                head.addPolygon([QPointF(0, 0), QPointF(-length, half), QPointF(-length, -half)])
            head.closeSubpath()
            if kind == "arrow":
                q = QPainterPath(QPointF(-length, -half))
                q.lineTo(0, 0)
                q.lineTo(-length, half)
                p.strokePath(t.map(q), QPen(pen.color(), pen.widthF()))
            else:
                p.fillPath(t.map(head), pen.color())
            if kind in ("triangle", "stealth"):  # the line stops inside the arrow head
                back = t.map(QPointF(-length * 0.6, 0))
                body.setElementPositionAt(n - 1 if end else 0, back.x(), back.y())
        p.strokePath(body, pen)

    # ---------------------------------------------------------- effects
    def _effects(self, p: QPainter, el: Any, own: Owner, f: Frame, draw: Any) -> None:
        """Shadow and glow below a shape, made from its blurred silhouette."""
        pr = sp_pr(el)
        lst = child(pr, "effectLst") if pr is not None else None
        if lst is None:
            return
        for e in lst:
            kind = local(e)
            if kind not in ("outerShdw", "glow"):
                continue
            col = self.tone(read_color(e, own.theme) or QColor(0, 0, 0, 100))
            blur = int(e.get("blurRad" if kind == "outerShdw" else "rad", 0)) / PX
            dx = dy = 0.0
            if kind == "outerShdw":
                a, d = math.radians(int(e.get("dir", 0)) / 60000 - (f.rot if e.get("rotWithShape", "1") in ("0", "false") else 0)), int(e.get("dist", 0)) / PX
                dx, dy = math.cos(a) * d, math.sin(a) * d
            self._silhouette(p, f, blur, col, QPointF(dx, dy), draw, kind == "glow")

    def _silhouette(self, p: QPainter, f: Frame, blur: float, col: QColor, shift: QPointF, draw: Any, spread: bool) -> None:
        pad = blur * 1.5 + 4
        k = min(1.0, 220 / max(f.w + 2 * pad, f.h + 2 * pad))   # a small picture is enough for something blurred
        if blur < 3:
            k = min(2.0, 900 / max(f.w + 2 * pad, f.h + 2 * pad))
        img = QImage(max(1, round((f.w + 2 * pad) * k)), max(1, round((f.h + 2 * pad) * k)), QImage.Format.Format_ARGB32_Premultiplied)
        img.fill(Qt.GlobalColor.transparent)
        q = QPainter(img)
        self.hints(q)
        q.scale(k, k)
        q.translate(pad, pad)
        draw(q)
        q.resetTransform()
        q.setCompositionMode(QPainter.CompositionMode.CompositionMode_SourceIn)
        solid = QColor(col)
        solid.setAlpha(255)
        q.fillRect(img.rect(), solid)
        q.end()
        if blur * k > 0.6:
            img = blurred(img, blur * k / 2, 1.8 if spread else 1.0)
        p.save()
        p.setOpacity(p.opacity() * col.alphaF())
        p.drawImage(QRectF(shift.x() - pad, shift.y() - pad, f.w + 2 * pad, f.h + 2 * pad), img)
        p.restore()

    # --------------------------------------------------------- pictures
    def image(self, blip_fill: Any, part: Any, theme: ThemeColors) -> QImage | None:
        """The picture of a blipFill with its colour changes applied."""
        blip = child(blip_fill, "blip")
        rid = blip.get(qn("r:embed")) if blip is not None else None
        rel = part.rels._rels.get(rid) if rid else None
        if rel is None or rel.is_external:
            return None
        blob = rel.target_part.blob
        fx = tuple((local(e), tuple(sorted(e.attrib.items())), tuple(read_color(c, theme).name() for c in e if read_color(c, theme))) for e in blip
                   if local(e) in ("lum", "grayscl", "biLevel", "alphaModFix", "duotone"))
        key = (id(rel.target_part), len(blob), fx, self.color_mode)
        img = self._img.get(key)
        if img is None:
            img = QImage.fromData(blob)
            if img.isNull():
                img = _svg_or_pillow(blob)
            if img is not None and not img.isNull():
                img = recolor(img, fx, self.color_mode)
            self._img[key] = img if img is not None else QImage()
            while len(self._img) > 80:
                self._img.popitem(last=False)
        else:
            self._img.move_to_end(key)
        return img if img is not None and not img.isNull() else None

    def _picture(self, p: QPainter, el: Any, own: Owner, f: Frame, opts: RenderOptions) -> None:
        rect = QRectF(0, 0, f.w, f.h)
        fill = child(el, "blipFill")
        img = self.image(fill, own.part, own.theme) if fill is not None else None
        path, _x, _l = self.outline(el, own, f)
        pr = child(el, "spPr")
        back = child(pr, *FILLS) if pr is not None else None
        if back is not None:
            self._fill_path(p, path, rect, back, own, own.theme)
        soft = child(child(pr, "effectLst"), "softEdge") if pr is not None else None
        if img is None:
            self._box(p, rect, tr('Hình ảnh (định dạng chưa hiển thị)'), RenderOptions())
        else:
            if soft is not None:
                img = _soften(img.copy(_crop(fill, img).toRect()), int(soft.get("rad", 0)) / PX, rect.size())
            p.save()
            geom = child(pr, "prstGeom", "custGeom") if pr is not None else None
            if geom is not None and geometry.preset(geom) != "rect":
                p.setClipPath(path, Qt.ClipOperation.IntersectClip)
            if f.flip_h or f.flip_v:
                p.translate(f.w if f.flip_h else 0, f.h if f.flip_v else 0)
                p.scale(-1 if f.flip_h else 1, -1 if f.flip_v else 1)
            p.drawImage(rect, img, QRectF(img.rect()) if soft is not None else _crop(fill, img))
            p.restore()
        pen, _ln = self._pen_of(el, own)
        if pen is not None:
            p.strokePath(path, pen)
        media = media_kind(el)
        if media and opts.edit_mode:
            c, r = rect.center(), min(26.0, min(f.w, f.h) * 0.3)
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor(0, 0, 0, 130))
            p.drawEllipse(c, r, r)
            p.setBrush(QColor("white"))
            p.drawPolygon([c + QPointF(-r * 0.32, -r * 0.45), c + QPointF(r * 0.5, 0), c + QPointF(-r * 0.32, r * 0.45)])

    # ------------------------------------------------- graphic frames
    def _graphic(self, p: QPainter, el: Any, own: Owner, rect: QRectF, opts: RenderOptions) -> None:
        data = el.find(f"{tag('a:graphic')}/{tag('a:graphicData')}")
        uri = data.get("uri", "") if data is not None else ""
        if uri.endswith("/table"):
            self._table(p, el, own, rect, opts)
        elif uri.endswith("/chart"):
            self._chart(p, data, own, rect, opts)
        elif uri.endswith("/diagram"):
            self._diagram(p, data, own, rect, opts)
        else:
            pic = next(data.iter(tag("p:pic")), None) if data is not None else None
            if pic is not None and child(pic, "blipFill") is not None:
                self._picture(p, pic, own, Frame(0, 0, rect.width(), rect.height()), opts)
            else:
                self._box(p, rect, tr('Đối tượng nhúng') if "ole" in uri else tr('Đối tượng'), opts)

    def chart_model(self, part: Any, theme: ThemeColors) -> Any:
        blob = part.blob
        got = self._charts.get(id(part))
        if got is None or got[0] != blob:
            got = self._charts[id(part)] = (blob, chart_painter.read(part._element, theme))
        return got[1]

    def _chart(self, p: QPainter, data: Any, own: Owner, rect: QRectF, opts: RenderOptions) -> None:
        ref = child(data, "chart")
        rel = own.part.rels._rels.get(ref.get(qn("r:id"))) if ref is not None else None
        try:
            part = rel.target_part
            space = part._element
            pr = child(space, "spPr")
            path = QPainterPath()
            path.addRect(rect)
            if pr is not None:
                self._fill_path(p, path, rect, child(pr, *FILLS), None, own.theme)
            m = self.chart_model(part, own.theme)
            p.save()
            p.scale(1 / K, 1 / K)
            chart_painter.ChartPainter(m, own.theme, self.tone).paint(p, QRectF(0, 0, rect.width() * K, rect.height() * K))
            p.restore()
        except Exception:  # noqa: BLE001 - an unusual chart must never break the slide
            self._box(p, rect, tr('Biểu đồ'), opts)

    def _diagram(self, p: QPainter, data: Any, own: Owner, rect: QRectF, opts: RenderOptions) -> None:
        """SmartArt: PowerPoint stores the finished drawing next to the data."""
        part = self.diagram_part(data, own.part)
        if part is None:
            self._box(p, rect, tr('SmartArt / đối tượng'), opts)
            return
        for sp in diagram_shapes(part):
            f = self.frame(sp, None)
            if f is not None:
                self.paint_element(p, sp, _PartOwner(own, part), opts, f)

    @staticmethod
    def diagram_part(data: Any, part: Any) -> Any | None:
        found = [r.target_part for r in part.rels.values() if r.reltype.endswith("/diagramDrawing")]
        if len(found) <= 1:
            return found[0] if found else None
        ids = child(data, "relIds")
        rel = part.rels._rels.get(ids.get(qn("r:dm"))) if ids is not None else None
        text = rel.target_part.blob.decode("utf-8", "replace") if rel is not None else ""
        for rid, r in part.rels.items():
            if r.reltype.endswith("/diagramDrawing") and f'relId="{rid}"' in text:
                return r.target_part
        return found[0]

    def _table(self, p: QPainter, el: Any, own: Owner, rect: QRectF, opts: RenderOptions) -> None:
        from minioffice.modules.slides.tables import TableLayout

        TableLayout(self, el, own).paint(p, opts, shape_id(el))

    # ------------------------------------------------------------- text
    def chain(self, el: Any, own: Owner) -> StyleChain | None:
        """The styles that apply to the text of a shape."""
        body = child(el, "txBody")
        if body is None:
            return None
        parents = own.parents(el)
        ph = placeholder(el)
        kind = ph.get("type", "obj") if ph is not None else ""
        for e in parents:
            kind = placeholder(e).get("type", kind) if kind in ("obj", "") else kind
        st = child(own.master._element, "txStyles")
        name = "otherStyle" if ph is None or kind in _FOOTER else ("titleStyle" if kind in _TITLE else "bodyStyle")
        defaults = [child(st, name)] if st is not None else []
        if name == "otherStyle":
            defaults.append(child(self.prs._element, "defaultTextStyle"))
        _i, col = self._style(el, "fontRef", own.theme)
        return StyleChain(own.theme, body, [child(e, "txBody") for e in parents], defaults, col)

    def text_box(self, el: Any, own: Owner, f: Frame) -> tuple[QRectF, float, StyleChain] | None:
        """(area of the text in layout units, turn in degrees, styles)."""
        ch = self.chain(el, own)
        if ch is None:
            return None
        ins = [float(ch.body_attr(n, d)) / PX for n, d in (("lIns", "91440"), ("tIns", "45720"), ("rIns", "91440"), ("bIns", "45720"))]
        r = self._text_rect(el, f).adjusted(ins[0], ins[1], -ins[2], -ins[3])
        vert = ch.body_attr("vert", "horz")
        turn = {"vert": 90.0, "eaVert": 90.0, "vert270": -90.0}.get(vert, 0.0)
        return QRectF(r.x() * K, r.y() * K, max(K, r.width() * K), max(K, r.height() * K)), turn, ch

    def _text_rect(self, el: Any, f: Frame) -> QRectF:
        """Where text goes inside rounded or pointed shapes."""
        pr = sp_pr(el)
        name = geometry.preset(child(pr, "prstGeom")) if pr is not None else ""
        r = QRectF(0, 0, f.w, f.h)
        side = {"ellipse": (0.146, 0.146, 0.146, 0.146), "triangle": (0.25, 0.5, 0.25, 0.0), "diamond": (0.25, 0.25, 0.25, 0.25), "flowChartDecision": (0.25, 0.25, 0.25, 0.25),
                "hexagon": (0.12, 0.08, 0.12, 0.08), "star5": (0.31, 0.38, 0.31, 0.24), "heart": (0.17, 0.25, 0.17, 0.3), "cloud": (0.14, 0.17, 0.2, 0.2),
                "chevron": (0.0, 0.0, 0.0, 0.0), "octagon": (0.1, 0.1, 0.1, 0.1), "plus": (0.0, 0.25, 0.0, 0.25), "parallelogram": (0.12, 0.0, 0.12, 0.0),
                "can": (0.0, 0.18, 0.0, 0.03), "flowChartConnector": (0.146, 0.146, 0.146, 0.146), "donut": (0.146, 0.146, 0.146, 0.146)}.get(name)
        if side:
            r = r.adjusted(f.w * side[0], f.h * side[1], -f.w * side[2], -f.h * side[3])
        elif name in ("chevron", "homePlate", "rightArrow", "leftArrow"):
            k = min(f.w * 0.3, f.h * 0.4)
            r = r.adjusted(k if name in ("chevron", "leftArrow") else 0, 0, -k if name != "leftArrow" else 0, 0)
        elif name == "roundRect":
            k = min(f.w, f.h) * 0.05
            r = r.adjusted(k, k, -k, -k)
        return r

    def text_doc(self, el: Any, own: Owner, f: Frame) -> tuple[TextDoc, QTransform] | None:
        """The laid-out text and the transform from layout units to the shape's local pixels."""
        got = self.text_box(el, own, f)
        if got is None:
            return None
        area, turn, ch = got
        w, h = (area.height(), area.width()) if turn else (area.width(), area.height())
        d = TextDoc(ch, w, h, self.tone, own.number)
        t = QTransform().scale(1 / K, 1 / K)
        t.translate(area.center().x(), area.center().y())
        if turn or f.flip_v:
            t.rotate(turn + (180 if f.flip_v else 0))
        th = d.text_height()
        anchor = ch.body_attr("anchor", "t")
        y = {"ctr": -th / 2, "b": h / 2 - th}.get(anchor, -h / 2)
        x = -w / 2
        if not d.wrap:
            nat = d.doc.idealWidth()
            first = next(iter(d._blocks()), None)
            align = ch.para(d.ppr(first)).align if first is not None else "l"
            d.doc.setTextWidth(nat)
            x = {"ctr": -nat / 2, "r": w / 2 - nat}.get(align, -w / 2)
            d.width = nat
        t.translate(x, y)
        return d, t

    def _text(self, p: QPainter, el: Any, own: Owner, f: Frame, opts: RenderOptions) -> None:
        body = child(el, "txBody")
        if body is None:
            return
        if not any((t.text or "").strip() for t in body.iter(tag("a:t"))) and next(body.iter(tag("a:fld")), None) is None:
            if opts.edit_mode and placeholder(el) is not None:
                self._hint(p, el, own, f)
            return
        got = self.text_doc(el, own, f)
        if got is None:
            return
        d, t = got
        p.save()
        p.setTransform(t, True)
        d.paint(p, opts.paras.get(shape_id(el)))
        p.restore()

    def _hint(self, p: QPainter, el: Any, own: Owner, f: Frame) -> None:
        kind = next((placeholder(e).get("type", "obj") for e in (el, *own.parents(el)) if placeholder(e).get("type", "obj") != "obj"), "obj")
        if kind in _FOOTER:
            return
        rect = QRectF(0, 0, f.w, f.h)
        pen = QPen(QColor(150, 160, 180), 1, Qt.PenStyle.DashLine)
        p.setPen(pen)
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawRect(rect)
        ch = self.chain(el, own)
        size = min(ch.run(None, 0).size, 32) if ch is not None else 18
        font = QFont()
        font.setPixelSize(max(9, round(min(f.h * 0.45, size * 96 / 72 * 0.8))))
        p.setFont(font)
        c = QColor(own.theme.get("tx1") or QColor("black"))
        c.setAlphaF(0.45)
        p.setPen(c)
        text = {"title": tr('Nhấp đúp để thêm tiêu đề'), "ctrTitle": tr('Nhấp đúp để thêm tiêu đề'), "subTitle": tr("Nhấp đúp để thêm phụ đề"),
                "pic": tr("Nhấp đúp để chèn hình ảnh")}.get(kind, tr('Nhấp đúp để thêm nội dung'))
        top = kind not in ("title", "ctrTitle", "subTitle", "pic")
        p.drawText(rect.adjusted(8, 6, -8, -6), (Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft if top else Qt.AlignmentFlag.AlignCenter) | Qt.TextFlag.TextWordWrap, text)

    def _box(self, p: QPainter, rect: QRectF, label: str, opts: RenderOptions) -> None:
        path = QPainterPath()
        path.addRoundedRect(rect, 6, 6)
        p.fillPath(path, QColor(236, 241, 248))
        p.setPen(QPen(QColor(120, 140, 170), 1, Qt.PenStyle.DashLine))
        p.drawPath(path)
        f = QFont()
        f.setPixelSize(max(9, int(min(rect.height() * 0.12, 18))))
        p.setFont(f)
        p.setPen(QColor(60, 80, 120))
        suffix = tr('\n(giữ nguyên khi lưu)') if opts.edit_mode else ""
        p.drawText(rect, Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, label + suffix)


class _PartOwner:
    """Shapes that live in another part (SmartArt drawings) but use the theme of the slide."""

    def __init__(self, own: Owner, part: Any) -> None:
        self.part, self.theme, self.master, self.number, self.up, self.obj = part, own.theme, own.master, own.number, [], own.obj

    def parents(self, _el: Any) -> list[Any]:
        return []


_DIAGRAMS: dict[int, tuple[int, list[Any]]] = {}


def diagram_shapes(part: Any) -> list[Any]:
    """The shapes of a SmartArt drawing as ordinary slide shapes."""
    blob = part.blob
    got = _DIAGRAMS.get(id(part))
    if got is None or got[0] != hash(blob):
        from pptx.oxml import parse_xml

        text = blob.replace(NS["dsp"].encode(), NS["p"].encode())
        root = parse_xml(text)
        tree = child(root, "spTree")
        out = []
        for sp in tree if tree is not None else ():
            if local(sp) != "sp":
                continue
            tx = child(sp, "txXfrm")
            if tx is not None:
                _apply_text_frame(sp, tx)
            out.append(sp)
        got = _DIAGRAMS[id(part)] = (hash(blob), out)
    return got[1]


def _apply_text_frame(sp: Any, tx: Any) -> None:
    """SmartArt text has a frame of its own: written as insets of the shape."""
    a, b = read_frame(child(child(sp, "spPr"), "xfrm")), read_frame(tx)
    body = child(child(sp, "txBody"), "bodyPr") if child(sp, "txBody") is not None else None
    sp.remove(tx)
    if a is None or b is None or body is None or b.rot:
        return
    for n, d in (("lIns", b.x - a.x), ("tIns", b.y - a.y), ("rIns", a.x + a.w - b.x - b.w), ("bIns", a.y + a.h - b.y - b.h)):
        body.set(n, str(round(float(body.get(n, 0)) + d * PX)))


def media_kind(el: Any) -> str:
    """"video", "audio" or "" for a picture element."""
    nvp = next((c for c in el if local(c) == "nvPicPr"), None)
    pr = child(nvp, "nvPr") if nvp is not None else None
    if pr is None:
        return ""
    m = child(pr, "videoFile", "audioFile", "wavAudioFile")
    return "" if m is None else ("video" if local(m) == "videoFile" else "audio")


def _crop(fill: Any, img: QImage) -> QRectF:
    src = child(fill, "srcRect")
    if src is None:
        return QRectF(img.rect())
    left, top, right, bottom = (float(src.get(k, "0").rstrip("%")) / 100000 for k in "ltrb")
    return QRectF(img.width() * left, img.height() * top, max(1.0, img.width() * (1 - left - right)), max(1.0, img.height() * (1 - top - bottom)))


def _svg_or_pillow(blob: bytes) -> QImage | None:
    try:
        import io

        from PIL import Image

        im = Image.open(io.BytesIO(blob)).convert("RGBA")
        return QImage(im.tobytes(), im.width, im.height, im.width * 4, QImage.Format.Format_RGBA8888).copy()
    except Exception:  # noqa: BLE001 - EMF/WMF and damaged pictures
        return None


def _to_pil(img: QImage) -> Any:
    from PIL import Image

    im = img.convertToFormat(QImage.Format.Format_RGBA8888)
    return Image.frombuffer("RGBA", (im.width(), im.height()), bytes(im.constBits()), "raw", "RGBA", im.bytesPerLine(), 1)


def _from_pil(im: Any) -> QImage:
    return QImage(im.tobytes(), im.width, im.height, im.width * 4, QImage.Format.Format_RGBA8888).copy()


def recolor(img: QImage, fx: tuple, mode: str) -> QImage:
    """Brightness, contrast, grey scale, black and white, two colours and transparency, as stored in the file."""
    if not fx and mode == "color":
        return img
    from PIL import Image, ImageOps

    im = _to_pil(img)
    a = im.getchannel("A")
    rgb = im.convert("RGB")
    for name, attrs, cols in fx:
        at = dict(attrs)
        if name == "lum":
            b, c = float(at.get("bright", "0").rstrip("%")) / 100000, float(at.get("contrast", "0").rstrip("%")) / 100000
            slope = 1 + c if c <= 0 else 1 / max(0.02, 1 - c)
            rgb = rgb.point([max(0, min(255, round(((v / 255 - 0.5) * slope + 0.5 + b) * 255))) for v in range(256)] * 3)
        elif name == "grayscl":
            rgb = rgb.convert("L").convert("RGB")
        elif name == "biLevel":
            t = float(at.get("thresh", "50000").rstrip("%")) / 100000 * 255
            rgb = rgb.convert("L").point([255 if v >= t else 0 for v in range(256)]).convert("RGB")
        elif name == "duotone" and len(cols) >= 2:
            rgb = ImageOps.colorize(rgb.convert("L"), cols[0], cols[1])
        elif name == "alphaModFix":
            k = float(at.get("amt", "100000").rstrip("%")) / 100000
            a = a.point([round(v * k) for v in range(256)])
    if mode != "color":
        rgb = rgb.convert("L")
        if mode == "bw":
            rgb = rgb.point([255 if v > 150 else 0 for v in range(256)])
        rgb = rgb.convert("RGB")
    return _from_pil(Image.merge("RGBA", (*rgb.split(), a)))


def blurred(img: QImage, radius: float, gain: float = 1.0) -> QImage:
    from PIL import Image, ImageFilter

    im = _to_pil(img)
    r, g, b, a = im.split()
    a = a.filter(ImageFilter.GaussianBlur(radius))
    if gain != 1.0:
        a = a.point([min(255, round(v * gain)) for v in range(256)])
    # the silhouette has one colour: keep it everywhere and only blur the coverage
    ext = [c.getextrema()[1] for c in (r, g, b)]
    return _from_pil(Image.merge("RGBA", (*Image.new("RGB", im.size, tuple(ext)).split(), a)))


def _soften(img: QImage, radius: float, size: QSizeF) -> QImage:
    from PIL import Image, ImageChops, ImageDraw, ImageFilter

    k = max(img.width() / max(1.0, size.width()), 1e-6)
    r = max(1.0, radius * k)
    im = _to_pil(img)
    mask = Image.new("L", im.size, 0)
    ImageDraw.Draw(mask).rectangle([r, r, im.width - r, im.height - r], fill=255)
    mask = mask.filter(ImageFilter.GaussianBlur(r / 2))
    im.putalpha(ImageChops.multiply(im.getchannel("A"), mask))
    return _from_pil(im)


def pattern_pixmap(name: str, fg: QColor, bg: QColor) -> QPixmap:
    n = 8
    pm = QPixmap(n, n)
    pm.fill(bg)
    p = QPainter(pm)
    p.setPen(QPen(fg, 1))
    bold = name.startswith(("wd", "dk"))
    if name.startswith("pct"):
        level = int(name[3:] or 50)
        order = [0, 36, 18, 54, 4, 32, 22, 50, 2, 38, 16, 52, 6, 34, 20, 48, 9, 45, 27, 63, 13, 41, 31, 59, 11, 47, 25, 61, 15, 43, 29, 57]
        order += [i for i in range(64) if i not in order]
        for i in order[:max(1, round(64 * level / 100))]:
            p.drawPoint(i % 8, i // 8)
    elif "Horz" in name or name == "horz":
        for y in (0, 4) if "nar" not in name else (0, 2, 4, 6):
            p.fillRect(0, y, n, 2 if bold else 1, fg)
    elif "Vert" in name or name == "vert":
        for x in (0, 4) if "nar" not in name else (0, 2, 4, 6):
            p.fillRect(x, 0, 2 if bold else 1, n, fg)
    elif "Grid" in name or name == "cross":
        step = 4 if name == "smGrid" else 8
        for v in range(0, n, step):
            p.drawLine(v, 0, v, n)
            p.drawLine(0, v, n, v)
    elif "Check" in name:
        s = 2 if name.startswith("sm") else 4
        for y in range(0, n, s):
            for x in range(0, n, s):
                if (x // s + y // s) % 2 == 0:
                    p.fillRect(x, y, s, s, fg)
    else:
        up = "Up" in name
        both = name in ("diagCross", "openDmnd", "trellis", "solidDmnd", "dotDmnd")
        p.setPen(QPen(fg, 2 if bold else 1))
        for o in ((-n, 0, n) if "wd" in name or both or name.endswith("Diag") and not name.startswith(("lt", "dk")) else (-n, -4, 0, 4, n)):
            if up or both:
                p.drawLine(o, n, o + n, 0)
            if not up or both:
                p.drawLine(o, 0, o + n, n)
    p.end()
    return pm


def is_title(shape: Any) -> bool:
    try:
        return shape.is_placeholder and shape.placeholder_format.type in TITLE_TYPES
    except ValueError:
        return False


__all__ = ["Frame", "Owner", "RenderOptions", "SlideRenderer", "ThemeColors"]
