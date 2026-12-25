"""Outlines of shapes: preset shapes (drawn with the shape library shared with MiniWriter) and custom geometry."""
from __future__ import annotations

import math
from typing import Any

from PySide6.QtCore import QPointF, QRectF
from PySide6.QtGui import QPainterPath, QPolygonF

from minioffice.modules.slides.oox import child, local, xml
from minioffice.modules.writer import shapes_lib

# preset name in the file -> key in the shape library
PRESETS = {
    "rect": "rect", "roundRect": "rounded", "ellipse": "ellipse", "triangle": "triangle", "rtTriangle": "rtriangle", "parallelogram": "parallelogram",
    "trapezoid": "trapezoid", "diamond": "diamond", "pentagon": "pentagon", "hexagon": "hexagon", "heptagon": "heptagon", "octagon": "octagon",
    "decagon": "decagon", "dodecagon": "dodecagon", "pie": "pie", "chord": "chord", "teardrop": "teardrop", "frame": "frame", "halfFrame": "half_frame",
    "corner": "l_shape", "diagStripe": "diag_stripe", "plus": "plus", "plaque": "plaque", "can": "can", "cube": "cube", "bevel": "bevel", "donut": "donut",
    "noSmoking": "no_symbol", "blockArc": "block_arc", "foldedCorner": "folded", "smileyFace": "smiley", "heart": "heart", "lightningBolt": "lightning",
    "sun": "sun", "moon": "moon", "cloud": "cloud", "arc": "arc", "bracketPair": "double_bracket", "bracePair": "double_brace", "leftBracket": "left_bracket",
    "rightBracket": "right_bracket", "leftBrace": "left_brace", "rightBrace": "right_brace", "rightArrow": "arrow_right", "leftArrow": "arrow_left",
    "upArrow": "arrow_up", "downArrow": "arrow_down", "leftRightArrow": "arrow_lr", "upDownArrow": "arrow_ud", "quadArrow": "arrow_quad",
    "leftRightUpArrow": "arrow_lru", "bentArrow": "bent_arrow", "uturnArrow": "u_turn", "leftUpArrow": "left_up", "bentUpArrow": "bent_up",
    "curvedRightArrow": "curved_right", "curvedLeftArrow": "curved_left", "stripedRightArrow": "striped_right", "notchedRightArrow": "notched_right",
    "homePlate": "home_plate", "chevron": "chevron", "rightArrowCallout": "callout_right", "leftArrowCallout": "callout_left", "upArrowCallout": "callout_up",
    "downArrowCallout": "callout_down", "mathPlus": "math_plus", "mathMinus": "math_minus", "mathMultiply": "math_multiply", "mathDivide": "math_divide",
    "mathEqual": "math_equal", "mathNotEqual": "math_not_equal", "flowChartProcess": "fc_process", "flowChartAlternateProcess": "fc_alt",
    "flowChartDecision": "fc_decision", "flowChartInputOutput": "fc_data", "flowChartPredefinedProcess": "fc_predefined",
    "flowChartInternalStorage": "fc_internal", "flowChartDocument": "fc_document", "flowChartMultidocument": "fc_multidoc",
    "flowChartTerminator": "fc_terminator", "flowChartPreparation": "fc_preparation", "flowChartManualInput": "fc_manual_input",
    "flowChartManualOperation": "fc_manual_op", "flowChartConnector": "fc_connector", "flowChartOffpageConnector": "fc_offpage",
    "flowChartPunchedCard": "fc_card", "flowChartPunchedTape": "fc_tape", "flowChartSummingJunction": "fc_summing", "flowChartOr": "fc_or",
    "flowChartCollate": "fc_collate", "flowChartSort": "fc_sort", "flowChartExtract": "fc_extract", "flowChartMerge": "fc_merge",
    "flowChartOnlineStorage": "fc_stored", "flowChartDelay": "fc_delay", "flowChartMagneticDisk": "fc_disk", "flowChartMagneticDrum": "fc_direct",
    "flowChartDisplay": "fc_display", "irregularSeal1": "explosion1", "irregularSeal2": "explosion2", "star4": "star4", "star5": "star", "star6": "star6",
    "star7": "star7", "star8": "star8", "star10": "star10", "star12": "star12", "star16": "star16", "star24": "star24", "star32": "star32",
    "ribbon": "ribbon_down", "ribbon2": "ribbon_up", "verticalScroll": "scroll_v", "horizontalScroll": "scroll_h", "wave": "wave", "doubleWave": "double_wave",
    "wedgeRectCallout": "callout_rect", "wedgeRoundRectCallout": "callout", "wedgeEllipseCallout": "callout_oval", "cloudCallout": "callout_cloud",
    "borderCallout1": "line_callout1", "borderCallout2": "line_callout2", "borderCallout3": "line_callout3", "actionButtonBackPrevious": "btn_back",
    "actionButtonForwardNext": "btn_forward", "actionButtonBeginning": "btn_begin", "actionButtonEnd": "btn_end", "actionButtonHome": "btn_home",
    "actionButtonInformation": "btn_info", "actionButtonReturn": "btn_return", "actionButtonMovie": "btn_movie", "actionButtonDocument": "btn_document",
    "actionButtonSound": "btn_sound", "actionButtonHelp": "btn_help", "actionButtonBlank": "btn_blank",
}
BY_KEY = {v: k for k, v in PRESETS.items()}
LINES = {"line": ("line", False, False), "arrow_line": ("line", False, True), "double_arrow_line": ("line", True, True), "elbow": ("bentConnector3", False, False),
         "elbow_arrow": ("bentConnector3", False, True), "curve": ("curvedConnector3", False, False), "curve_arrow": ("curvedConnector3", False, True)}
CONNECTORS = {"line", "straightConnector1", "bentConnector2", "bentConnector3", "bentConnector4", "bentConnector5", "curvedConnector2", "curvedConnector3",
              "curvedConnector4", "curvedConnector5"}


def _adjust(geom: Any, name: str, default: float) -> float:
    av = child(geom, "avLst")
    for g in av if av is not None else ():
        if g.get("name") == name and g.get("fmla", "").startswith("val "):
            try:
                return float(g.get("fmla")[4:]) / 100000
            except ValueError:
                break
    return default


def preset(geom: Any) -> str:
    return geom.get("prst", "rect") if geom is not None and local(geom) == "prstGeom" else ""


def outline(geom: Any | None, r: QRectF) -> tuple[QPainterPath, QPainterPath | None, bool]:
    """(outline, extra lines on top, only a line?) of an <a:prstGeom> or <a:custGeom> in rectangle *r*."""
    path = QPainterPath()
    if geom is None:
        path.addRect(r)
        return path, None, False
    if local(geom) == "custGeom":
        return custom(geom, r)
    name = preset(geom)
    x, y, w, h, s = r.x(), r.y(), r.width(), r.height(), min(r.width(), r.height())
    if name in CONNECTORS:
        a = QPointF(x, y)
        b = QPointF(x + w, y + h)
        path.moveTo(a)
        if name.startswith("bent"):
            if name == "bentConnector2":
                path.lineTo(b.x(), a.y())
            else:
                mx = x + w * _adjust(geom, "adj1", 0.5)
                path.lineTo(mx, a.y())
                path.lineTo(mx, b.y())
            path.lineTo(b)
        elif name.startswith("curved"):
            mx = x + w * _adjust(geom, "adj1", 0.5)
            path.cubicTo(QPointF(mx, a.y()), QPointF(mx, b.y()), b)
        else:
            path.lineTo(b)
        return path, None, True
    if name == "roundRect":
        rad = s * min(0.5, _adjust(geom, "adj", 0.16667))
        path.addRoundedRect(r, rad, rad)
        return path, None, False
    if name in ("round2SameRect", "round1Rect", "round2DiagRect", "snip1Rect", "snip2SameRect", "snip2DiagRect", "snipRoundRect"):
        k = s * _adjust(geom, "adj1", _adjust(geom, "adj", 0.16667))
        corners = {"round2SameRect": (1, 1, 0, 0), "round1Rect": (0, 1, 0, 0), "round2DiagRect": (1, 0, 1, 0), "snip1Rect": (0, 1, 0, 0),
                   "snip2SameRect": (1, 1, 0, 0), "snip2DiagRect": (0, 1, 0, 1), "snipRoundRect": (1, 1, 0, 0)}[name]
        return _corners(r, k, corners, name.startswith("snip")), None, False
    if name == "parallelogram":
        k = s * _adjust(geom, "adj", 0.25)
        path.addPolygon(QPolygonF([QPointF(x + k, y), QPointF(x + w, y), QPointF(x + w - k, y + h), QPointF(x, y + h)]))
        path.closeSubpath()
        return path, None, False
    if name in ("triangle",):
        k = w * _adjust(geom, "adj", 0.5)
        path.addPolygon(QPolygonF([QPointF(x + k, y), QPointF(x + w, y + h), QPointF(x, y + h)]))
        path.closeSubpath()
        return path, None, False
    if name in ("rightArrow", "leftArrow", "upArrow", "downArrow"):
        return _arrow(r, name, _adjust(geom, "adj1", 0.5), _adjust(geom, "adj2", 0.5)), None, False
    if name in ("homePlate", "chevron"):
        k = min(w, s * _adjust(geom, "adj", 0.5))
        pts = [(x, y), (x + w - k, y), (x + w, y + h / 2), (x + w - k, y + h), (x, y + h)] + ([(x + k, y + h / 2)] if name == "chevron" else [])
        path.addPolygon(QPolygonF([QPointF(*q) for q in pts]))
        path.closeSubpath()
        return path, None, False
    if name == "pie":
        a1, a2 = _adjust(geom, "adj1", 0.0) * 100000 / 60000, _adjust(geom, "adj2", 162.0) * 100000 / 60000
        sweep = (a2 - a1) % 360 or 360
        path.moveTo(r.center())
        path.arcTo(r, -a1, -sweep)
        path.closeSubpath()
        return path, None, False
    if name == "arc":
        a1, a2 = _adjust(geom, "adj1", 162.0) * 100000 / 60000, _adjust(geom, "adj2", 0.0) * 100000 / 60000
        path.arcMoveTo(r, -a1)
        path.arcTo(r, -a1, -((a2 - a1) % 360 or 360))
        return path, None, True
    if name in PRESETS:
        return shapes_lib.geometry(PRESETS[name], r)
    path.addRect(r)
    return path, None, False


def _corners(r: QRectF, k: float, on: tuple[int, ...], snip: bool) -> QPainterPath:
    x, y, w, h = r.x(), r.y(), r.width(), r.height()
    tl, tr_, br, bl = (k * v for v in on)
    p = QPainterPath(QPointF(x + tl, y))

    def corner(cx: float, cy: float, ex: float, ey: float) -> None:
        p.lineTo(ex, ey) if snip else p.quadTo(cx, cy, ex, ey)

    p.lineTo(x + w - tr_, y)
    corner(x + w, y, x + w, y + tr_)
    p.lineTo(x + w, y + h - br)
    corner(x + w, y + h, x + w - br, y + h)
    p.lineTo(x + bl, y + h)
    corner(x, y + h, x, y + h - bl)
    p.lineTo(x, y + tl)
    corner(x, y, x + tl, y)
    p.closeSubpath()
    return p


def _arrow(r: QRectF, name: str, thick: float, head: float) -> QPainterPath:
    x, y, w, h = r.x(), r.y(), r.width(), r.height()
    side = name in ("rightArrow", "leftArrow")
    long, across = (w, h) if side else (h, w)
    k = min(long, min(w, h) * head)
    t = across * (1 - thick) / 2
    pts = [(0, t), (long - k, t), (long - k, 0), (long, across / 2), (long - k, across), (long - k, across - t), (0, across - t)]
    if name in ("leftArrow", "upArrow"):
        pts = [(long - a, b) for a, b in pts]
    path = QPainterPath()
    path.addPolygon(QPolygonF([QPointF(x + a, y + b) if side else QPointF(x + b, y + a) for a, b in pts]))
    path.closeSubpath()
    return path


def custom(geom: Any, r: QRectF) -> tuple[QPainterPath, QPainterPath | None, bool]:
    out, only_line = QPainterPath(), True
    guides: dict[str, float] = {"l": 0, "t": 0}
    for lst in (child(geom, "avLst"), child(geom, "gdLst")):
        for g in lst if lst is not None else ():
            parts = g.get("fmla", "").split()
            if len(parts) == 2 and parts[0] == "val":
                guides[g.get("name")] = _num(parts[1], guides)
            elif len(parts) == 4 and parts[0] == "*/":
                a, b, c = (_num(v, guides) for v in parts[1:])
                guides[g.get("name")] = a * b / c if c else 0
            elif len(parts) == 4 and parts[0] == "+-":
                a, b, c = (_num(v, guides) for v in parts[1:])
                guides[g.get("name")] = a + b - c
    for sub in child(geom, "pathLst") if child(geom, "pathLst") is not None else ():
        pw, ph = float(sub.get("w", 0)) or r.width(), float(sub.get("h", 0)) or r.height()
        guides.update(w=pw, h=ph, r=pw, b=ph, hc=pw / 2, vc=ph / 2)
        sx, sy = r.width() / pw, r.height() / ph
        q = lambda e: QPointF(r.x() + _num(e.get("x"), guides) * sx, r.y() + _num(e.get("y"), guides) * sy)  # noqa: E731,B023
        for cmd in sub:
            pts = [q(e) for e in cmd if local(e) == "pt"]
            k = local(cmd)
            if k == "moveTo":
                out.moveTo(pts[0])
            elif k == "lnTo":
                out.lineTo(pts[0])
            elif k == "cubicBezTo" and len(pts) == 3:
                out.cubicTo(*pts)
            elif k == "quadBezTo" and len(pts) == 2:
                out.quadTo(*pts)
            elif k == "arcTo":
                rx, ry = _num(cmd.get("wR"), guides) * sx, _num(cmd.get("hR"), guides) * sy
                st, sw = _num(cmd.get("stAng"), guides) / 60000, _num(cmd.get("swAng"), guides) / 60000
                cur = out.currentPosition()
                c = QPointF(cur.x() - rx * math.cos(math.radians(st)), cur.y() - ry * math.sin(math.radians(st)))
                out.arcTo(QRectF(c.x() - rx, c.y() - ry, 2 * rx, 2 * ry), -st, -sw)
            elif k == "close":
                out.closeSubpath()
        if sub.get("fill", "norm") != "none":
            only_line = False
    return out, None, only_line


def _num(v: str | None, guides: dict[str, float]) -> float:
    try:
        return float(v)  # type: ignore[arg-type]
    except (TypeError, ValueError):
        return guides.get(v or "", 0.0)


def path_xml(path: QPainterPath, box: QRectF, filled: bool = True) -> Any:
    """<a:custGeom> for a painter path; *box* is the frame of the new shape."""
    k = 1000
    f = lambda pt: (round((pt.x - box.x()) * k), round((pt.y - box.y()) * k))  # noqa: E731
    cmds, i, n = [], 0, path.elementCount()
    start = last = None
    while i < n:
        e = path.elementAt(i)
        t = e.type.value if hasattr(e.type, "value") else int(e.type)
        if t == 0:
            if start is not None and last == start and filled:
                cmds.append("<a:close/>")
            start = last = f(e)
            cmds.append('<a:moveTo><a:pt x="%d" y="%d"/></a:moveTo>' % last)
        elif t == 1:
            last = f(e)
            cmds.append('<a:lnTo><a:pt x="%d" y="%d"/></a:lnTo>' % last)
        else:
            pts = [f(path.elementAt(i + j)) for j in range(3)]
            last = pts[2]
            cmds.append("<a:cubicBezTo>" + "".join('<a:pt x="%d" y="%d"/>' % q for q in pts) + "</a:cubicBezTo>")
            i += 2
        i += 1
    if start is not None and last == start and filled:
        cmds.append("<a:close/>")
    fill = "" if filled else ' fill="none"'
    return xml(f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>'
               f'<a:path w="{max(1, round(box.width() * k))}" h="{max(1, round(box.height() * k))}"{fill}>{"".join(cmds)}</a:path></a:pathLst></a:custGeom>')
