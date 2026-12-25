"""SmartArt-style diagrams as groups of native shapes, so that every part stays editable in any presentation program.

The layouts are the ones of MiniWriter; a painter stand-in records what they draw and turns it into shapes.
"""
from __future__ import annotations

import json
from typing import Any

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QBrush, QColor, QFont, QPainterPath, QPen, QPolygonF, QTransform

from minioffice.i18n import tr
from minioffice.modules.slides import geometry, objects
from minioffice.modules.slides.oox import SPPR_ORDER, child, drop, put, solid, xml
from minioffice.modules.slides.render import PX, Frame, nv
from minioffice.modules.slides.transfer import next_shape_id
from minioffice.modules.writer import smartart_lib as lib

MARK = "minioffice-smartart:"


class _Recorder:
    """Accepts the QPainter calls of the layouts."""

    def __init__(self) -> None:
        self.shapes: list[dict[str, Any]] = []
        self.brush: QColor | None = None
        self.pen: QPen | None = None
        self.font = QFont()

    def setBrush(self, b: Any) -> None:  # noqa: N802 - QPainter API
        self.brush = None if b == Qt.BrushStyle.NoBrush else (b if isinstance(b, QColor) else QBrush(b).color())

    def setPen(self, p: Any) -> None:  # noqa: N802
        self.pen = None if p == Qt.PenStyle.NoPen else (p if isinstance(p, QPen) else QPen(QColor(p)))

    def setFont(self, f: QFont) -> None:  # noqa: N802
        self.font = QFont(f)

    def save(self) -> None: ...

    def restore(self) -> None: ...

    def setClipPath(self, *_a: Any) -> None: ...  # noqa: N802

    def _add(self, path: QPainterPath, fill: bool = True) -> None:
        self.shapes.append({"path": path, "fill": self.brush if fill else None, "pen": QPen(self.pen) if self.pen is not None else None})

    def drawPath(self, path: QPainterPath) -> None:  # noqa: N802
        self._add(QPainterPath(path))

    def drawPolygon(self, poly: QPolygonF) -> None:  # noqa: N802
        p = QPainterPath()
        p.addPolygon(QPolygonF(poly))
        p.closeSubpath()
        self._add(p)

    def drawEllipse(self, *a: Any) -> None:  # noqa: N802
        p = QPainterPath()
        p.addEllipse(*a)
        self._add(p)

    def drawLine(self, *a: Any) -> None:  # noqa: N802
        p1, p2 = a if len(a) == 2 else (QPointF(a[0], a[1]), QPointF(a[2], a[3]))
        p = QPainterPath(QPointF(p1))
        p.lineTo(QPointF(p2))
        self._add(p, False)

    def fillRect(self, r: QRectF, c: QColor) -> None:  # noqa: N802
        p = QPainterPath()
        p.addRect(QRectF(r))
        self.shapes.append({"path": p, "fill": QColor(c), "pen": None})

    def drawImage(self, r: QRectF, *_a: Any) -> None:  # noqa: N802
        self.fillRect(r, QColor("#E5E7EB"))

    def drawText(self, r: QRectF, flags: Any, text: str) -> None:  # noqa: N802
        self.shapes.append({"text": text, "rect": QRectF(r), "flags": int(flags.value if hasattr(flags, "value") else flags), "color": self.pen.color() if self.pen else QColor(),
                            "size": self.font.pointSizeF(), "bold": self.font.bold()})


def _hex(c: QColor) -> str:
    return c.name()[1:].upper()


def build(slide: Any, layout: str, items: list[str], color: QColor, area: QRectF) -> Any:
    """Add the diagram as a group; returns its element."""
    spec = lib.default_spec(layout)
    spec["items"], spec["color"] = items, color.name()
    k = min(area.width() / spec["w"], area.height() / spec["h"])
    rec = _Recorder()
    lib.LAYOUTS[layout][2](lib._Ctx(rec, spec, False))
    w, h = spec["w"] * k, spec["h"] * k
    x0, y0 = area.center().x() - w / 2, area.center().y() - h / 2
    n = next_shape_id(objects.tree(slide))
    g = xml(f'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{n}" name="{tr("Sơ đồ")} {n}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="1" cy="1"/></a:xfrm></p:grpSpPr></p:grpSp>')
    nv(g).set("descr", MARK + json.dumps({"layout": layout, "items": items, "color": color.name()}, ensure_ascii=False))
    made: list[tuple[Any, QRectF]] = []
    whole = QRectF()
    for s in rec.shapes:
        n += 1
        if "text" in s:
            r = QRectF(x0 + s["rect"].x() * k, y0 + s["rect"].y() * k, s["rect"].width() * k, s["rect"].height() * k)
            host = next((e for e, b in reversed(made) if b.adjusted(-2, -2, 2, 2).contains(r) and child(e, "txBody") is None and b.width() < r.width() * 2.2), None)
            if host is None:
                host = objects.shape_xml(n, f"{tr('Chữ')} {n}", Frame(r.x(), r.y(), r.width(), r.height()), "rect", " ", box=True)
                drop(host, "txBody")
                g.append(host)
                b = r
            else:
                b = next(b for e, b in made if e is host)
            left = bool(s["flags"] & int(Qt.AlignmentFlag.AlignLeft.value))
            size = max(9.0, round(s["size"] * k * 0.98 * 2) / 2)
            ins = 'lIns="{}" tIns="{}" rIns="{}" bIns="{}"'.format(*(round(max(0.0, v) * PX) for v in (r.x() - b.x(), r.y() - b.y(), b.right() - r.right(), b.bottom() - r.bottom())))
            body = xml(f'<p:txBody><a:bodyPr wrap="square" {ins} anchor="ctr"><a:normAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="{"l" if left else "ctr"}"/>'
                       f'<a:r><a:rPr sz="{round(size * 100)}" b="{int(s["bold"])}"/><a:t>{objects.esc(s["text"])}</a:t></a:r></a:p></p:txBody>')
            body[-1][-1][0].append(solid(_hex(s["color"])))
            host.append(body)
            whole = whole.united(r) if not whole.isNull() else r
            continue
        path = QTransform().translate(x0, y0).scale(k, k).map(s["path"])
        b = path.boundingRect()
        f = Frame(b.x(), b.y(), max(b.width(), 0.5), max(b.height(), 0.5))
        el = objects.shape_xml(n, f"{tr('Hình')} {n}", f, "rect")
        drop(el, "style", "txBody")
        pr = child(el, "spPr")
        drop(pr, "prstGeom")
        open_ = s["fill"] is None
        put(pr, geometry.path_xml(path, QRectF(f.x, f.y, f.w, f.h), not open_), SPPR_ORDER)
        put(pr, solid(None if open_ else _hex(s["fill"]), 1.0 if open_ else s["fill"].alphaF()), SPPR_ORDER)
        pen = s["pen"]
        ln = xml(f'<a:ln w="{round((pen.widthF() if pen else 0) * k * PX)}"/>')
        ln.append(solid(_hex(pen.color()) if pen is not None else None))
        put(pr, ln, SPPR_ORDER)
        g.append(el)
        made.append((el, QRectF(f.x, f.y, f.w, f.h)))
        whole = whole.united(QRectF(f.x, f.y, f.w, f.h)) if not whole.isNull() else QRectF(f.x, f.y, f.w, f.h)
    xf = child(child(g, "grpSpPr"), "xfrm")
    v = [round(q * PX) for q in (whole.x(), whole.y(), whole.width(), whole.height())]
    for name, a, b in (("off", "x", "y"), ("chOff", "x", "y")):
        child(xf, name).set(a, str(v[0]))
        child(xf, name).set(b, str(v[1]))
    for name in ("ext", "chExt"):
        child(xf, name).set("cx", str(v[2]))
        child(xf, name).set("cy", str(v[3]))
    for e in g:
        if child(e, "txBody") is None and e.tag.endswith("}sp"):
            e.append(xml("<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody>"))
    objects.add(slide, g)
    return g


def spec_of(el: Any) -> dict[str, Any] | None:
    c = nv(objects.core(el))
    d = c.get("descr", "") if c is not None else ""
    if not d.startswith(MARK):
        return None
    try:
        return json.loads(d[len(MARK):])
    except ValueError:
        return None
