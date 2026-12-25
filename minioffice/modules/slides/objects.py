"""Operations on shape elements that need no user interface: frames, stacking order, groups, new shapes."""
from __future__ import annotations

import copy
import math
from typing import Any, Iterator

from PySide6.QtCore import QPointF, QRectF
from PySide6.QtGui import QPainterPath

from minioffice.i18n import tr
from minioffice.modules.slides import geometry
from minioffice.modules.slides.oox import SPPR_ORDER, child, drop, local, put, solid, tag, xml
from minioffice.modules.slides.render import PX, Frame, nv, read_frame, shape_id, xfrm_of
from minioffice.modules.slides.transfer import next_shape_id

KINDS = ("sp", "pic", "graphicFrame", "cxnSp", "grpSp", "AlternateContent", "contentPart")


def tree(slide: Any) -> Any:
    return slide._element.cSld.spTree


def objects(slide: Any) -> list[Any]:
    return [e for e in tree(slide) if local(e) in KINDS]


def core(el: Any) -> Any:
    """The shape itself, also when it is wrapped in <mc:AlternateContent>."""
    from minioffice.modules.slides.render import SlideRenderer

    got = SlideRenderer.resolve(el)
    return el if got is None else got


def find(slide: Any, sid: str) -> Any | None:
    return next((e for e in objects(slide) if shape_id(core(e)) == sid), None)


def name_of(el: Any) -> str:
    c = nv(core(el))
    return c.get("name", "") if c is not None else ""


def set_name(el: Any, name: str) -> None:
    c = nv(core(el))
    if c is not None:
        c.set("name", name)


def is_hidden(el: Any) -> bool:
    c = nv(core(el))
    return c is not None and c.get("hidden") in ("1", "true")


def kind_of(el: Any) -> str:
    """text, shape, line, picture, video, audio, table, chart, smartart, group or object."""
    from minioffice.modules.slides.render import media_kind

    el = core(el)
    k = local(el)
    if k == "pic":
        return media_kind(el) or "picture"
    if k == "grpSp":
        return "group"
    if k == "cxnSp":
        return "line"
    if k == "graphicFrame":
        data = next(el.iter(tag("a:graphicData")), None)
        uri = data.get("uri", "") if data is not None else ""
        return next((n for n in ("table", "chart") if uri.endswith("/" + n)), "smartart" if uri.endswith("/diagram") else "object")
    if k == "sp":
        nvsp = child(el, "nvSpPr")
        c = child(nvsp, "cNvSpPr") if nvsp is not None else None
        ph = nvsp is not None and child(child(nvsp, "nvPr"), "ph") is not None
        geom = child(child(el, "spPr"), "prstGeom", "custGeom")
        if geom is not None and geometry.preset(geom) in geometry.CONNECTORS:
            return "line"
        return "text" if ph or (c is not None and c.get("txBox") in ("1", "true")) else "shape"
    return "object"


KIND_NAMES = {"text": tr("Hộp văn bản"), "shape": tr("Hình khối"), "line": tr("Đường nối"), "picture": tr("Hình ảnh"), "video": tr("Video"), "audio": tr("Âm thanh"),
              "table": tr("Bảng"), "chart": tr("Biểu đồ"), "smartart": "SmartArt", "group": tr("Nhóm"), "object": tr("Đối tượng")}


# ------------------------------------------------------------------ locks
def locks(el: Any) -> Any | None:
    el = core(el)
    for c in el:
        if local(c).startswith("nv"):
            for d in c:
                if local(d).startswith("cNv") and local(d) != "cNvPr":
                    return child(d, "spLocks", "picLocks", "grpSpLocks", "graphicFrameLocks", "cxnSpLocks")
    return None


def is_locked(el: Any) -> bool:
    k = locks(el)
    return k is not None and k.get("noMove") in ("1", "true") and k.get("noResize") in ("1", "true")


def set_locked(el: Any, on: bool) -> None:
    k = locks(el)
    if k is None:
        if not on:
            return
        el = core(el)
        name = {"sp": "spLocks", "pic": "picLocks", "grpSp": "grpSpLocks", "graphicFrame": "graphicFrameLocks", "cxnSp": "cxnSpLocks"}[local(el)]
        holder = next(d for c in el if local(c).startswith("nv") for d in c if local(d).startswith("cNv") and local(d) != "cNvPr")
        k = xml(f"<a:{name}/>")
        holder.insert(0, k)
    names = ("noMove", "noResize", "noSelect") if local(k) == "graphicFrameLocks" else ("noMove", "noResize", "noRot")
    for a in names[:2] if local(k) == "graphicFrameLocks" else names:
        if on:
            k.set(a, "1")
        else:
            k.attrib.pop(a, None)


def keeps_ratio(el: Any) -> bool:
    k = locks(el)
    return k is not None and k.get("noChangeAspect") in ("1", "true")


def set_keep_ratio(el: Any, on: bool) -> None:
    k = locks(el)
    if k is None and on:
        set_locked(el, True)
        k = locks(el)
        for a in ("noMove", "noResize", "noRot"):
            k.attrib.pop(a, None)
    if k is not None:
        k.set("noChangeAspect", "1") if on else k.attrib.pop("noChangeAspect", None)


# ----------------------------------------------------------------- frames
def set_frame(el: Any, f: Frame) -> None:
    el = core(el)
    xf = xfrm_of(el)
    if xf is None:
        name = "p:xfrm" if local(el) == "graphicFrame" else "a:xfrm"
        xf = xml(f'<{name}><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></{name}>')
        if local(el) == "graphicFrame":
            el.insert(1, xf)
        else:
            pr = child(el, "grpSpPr" if local(el) == "grpSp" else "spPr")
            put(pr, xf, SPPR_ORDER)
    old = read_frame(xf)
    off, ext = child(xf, "off"), child(xf, "ext")
    off.set("x", str(round(f.x * PX)))
    off.set("y", str(round(f.y * PX)))
    ext.set("cx", str(max(0, round(f.w * PX))))
    ext.set("cy", str(max(0, round(f.h * PX))))
    if local(el) != "graphicFrame":
        for a, v in (("rot", str(round(f.rot % 360 * 60000))), ("flipH", "1" if f.flip_h else "0"), ("flipV", "1" if f.flip_v else "0")):
            if v == "0":
                xf.attrib.pop(a, None)
            else:
                xf.set(a, v)
    tbl = next(el.iter(tag("a:tbl")), None) if local(el) == "graphicFrame" else None
    if tbl is not None and old is not None:
        cols = list(child(tbl, "tblGrid"))
        total = sum(int(g.get("w")) for g in cols)
        for g in cols:
            g.set("w", str(round(int(g.get("w")) * f.w * PX / max(1, total))))
        rows = [r for r in tbl if local(r) == "tr"]
        total = sum(int(r.get("h")) for r in rows)
        if abs(f.h - old.h) > 0.5:
            for r in rows:
                r.set("h", str(round(int(r.get("h")) * f.h * PX / max(1, total))))


def children(el: Any, f: Frame, renderer: Any, own: Any) -> Iterator[tuple[Any, Frame]]:
    """Objects inside a group with their frames on the slide (flipped groups: position only)."""
    xf = xfrm_of(el)
    off, ext = child(xf, "chOff"), child(xf, "chExt")
    ox, oy = (int(off.get("x")) / PX, int(off.get("y")) / PX) if off is not None else (f.x, f.y)
    cw, ch = (max(1e-3, int(ext.get("cx")) / PX), max(1e-3, int(ext.get("cy")) / PX)) if ext is not None else (f.w, f.h)
    sx, sy = f.w / cw, f.h / ch
    t = f.transform()
    for e in el:
        if local(e) not in KINDS:
            continue
        c = renderer.frame(e, own)
        if c is None:
            continue
        w, h = (c.w * sy, c.h * sx) if 45 <= c.rot % 180 < 135 else (c.w * sx, c.h * sy)
        cx, cy = (c.x + c.w / 2 - ox) * sx, (c.y + c.h / 2 - oy) * sy
        if f.flip_h:
            cx = f.w - cx
        if f.flip_v:
            cy = f.h - cy
        m = t.map(QPointF(cx, cy))
        rot = -c.rot if f.flip_h != f.flip_v else c.rot
        yield e, Frame(m.x() - w / 2, m.y() - h / 2, w, h, (rot + f.rot) % 360, c.flip_h != f.flip_h, c.flip_v != f.flip_v)


def bounds(frames: list[Frame]) -> QRectF:
    r = QRectF()
    for f in frames:
        b = f.bounds()
        r = r.united(b) if not r.isNull() else b
    return r


def group(slide: Any, els: list[Any], renderer: Any, own: Any) -> Any:
    t = tree(slide)
    pairs = [(e, renderer.frame(e, own)) for e in els]
    b = bounds([f for _e, f in pairs if f is not None])
    n = next_shape_id(t)
    x, y, w, h = (round(v * PX) for v in (b.x(), b.y(), b.width(), b.height()))
    g = xml(f'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{n}" name="{tr("Nhóm")} {n}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="{x}" y="{y}"/>'
            f'<a:ext cx="{w}" cy="{h}"/><a:chOff x="{x}" y="{y}"/><a:chExt cx="{w}" cy="{h}"/></a:xfrm></p:grpSpPr></p:grpSp>')
    els[-1].addnext(g)
    for e, f in pairs:
        if f is not None and xfrm_of(core(e)) is None:
            set_frame(e, f)
        g.append(e)
    return g


def ungroup(g: Any, renderer: Any, own: Any) -> list[Any]:
    f = renderer.frame(g, own)
    out = []
    for e, cf in list(children(g, f, renderer, own)):
        scaled = local(core(e)) == "graphicFrame"
        set_frame(e, cf if not scaled else Frame(cf.x, cf.y, cf.w, cf.h))
        g.addprevious(e)
        out.append(e)
    g.getparent().remove(g)
    return out


# ------------------------------------------------------------------ order
def reorder(slide: Any, els: list[Any], how: str) -> None:
    """front, back, forward or backward; the chosen objects keep their order."""
    t, objs = tree(slide), objects(slide)
    ids = {id(e) for e in els}
    if how == "front":
        for e in els:
            objs[-1].addnext(e) if objs[-1] is not e else None
            objs = objects(slide)
    elif how == "back":
        first = 0
        for e in els:
            rest = [o for o in objects(slide) if o is not e]
            rest[first].addprevious(e) if first < len(rest) else None
            first += 1
    elif how == "forward":
        for i in range(len(objs) - 2, -1, -1):
            if id(objs[i]) in ids and id(objs[i + 1]) not in ids:
                objs[i + 1].addnext(objs[i])
                objs[i], objs[i + 1] = objs[i + 1], objs[i]
    else:
        for i in range(1, len(objs)):
            if id(objs[i]) in ids and id(objs[i - 1]) not in ids:
                objs[i - 1].addprevious(objs[i])
                objs[i], objs[i - 1] = objs[i - 1], objs[i]
    ext = child(t, "extLst")
    if ext is not None:
        t.append(ext)


# ------------------------------------------------------------- new shapes
def add(slide: Any, el: Any, after: Any | None = None) -> Any:
    t = tree(slide)
    if after is not None:
        after.addnext(el)
    else:
        objs = objects(slide)
        if objs:
            objs[-1].addnext(el)
        else:
            t.append(el)
    return el


def _xf(f: Frame) -> str:
    rot = f' rot="{round(f.rot % 360 * 60000)}"' if f.rot else ""
    flips = (' flipH="1"' if f.flip_h else "") + (' flipV="1"' if f.flip_v else "")
    return (f'<a:xfrm{rot}{flips}><a:off x="{round(f.x * PX)}" y="{round(f.y * PX)}"/><a:ext cx="{round(f.w * PX)}" cy="{round(f.h * PX)}"/></a:xfrm>')


def esc(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def shape_xml(sid: int, name: str, f: Frame, prst: str, text: str = "", box: bool = False) -> Any:
    style = "" if box else ('<p:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/>'
                            '</a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>')
    fill = "<a:noFill/>" if box else ""
    body = '<a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr>' if box else '<a:bodyPr rtlCol="0" anchor="ctr"/>'
    ppr = "" if box else '<a:pPr algn="ctr"/>'
    paras = "".join(f'<a:p>{ppr}<a:r><a:rPr/><a:t>{esc(t)}</a:t></a:r></a:p>' if t else f"<a:p>{ppr}<a:endParaRPr/></a:p>" for t in text.split("\n"))
    return xml(f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{esc(name)}"/><p:cNvSpPr{" txBox=" + chr(34) + "1" + chr(34) if box else ""}/><p:nvPr/></p:nvSpPr>'
               f'<p:spPr>{_xf(f)}<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{fill}</p:spPr>{style}<p:txBody>{body}<a:lstStyle/>{paras}</p:txBody></p:sp>')


def line_xml(sid: int, name: str, f: Frame, prst: str = "line", head: bool = False, tail: bool = False) -> Any:
    ends = ('<a:headEnd type="triangle"/>' if head else "") + ('<a:tailEnd type="triangle"/>' if tail else "")
    return xml(f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{sid}" name="{esc(name)}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>{_xf(f)}'
               f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom><a:ln w="19050">{ends}</a:ln></p:spPr><p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef>'
               '<a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor">'
               '<a:schemeClr val="tx1"/></a:fontRef></p:style></p:cxnSp>')


def new_shape(slide: Any, key: str, f: Frame, text: str = "") -> Any:
    """*key* is a key of the shape library, a preset name or "textbox"."""
    n = next_shape_id(tree(slide))
    if key == "textbox":
        return add(slide, shape_xml(n, f"{tr('Hộp văn bản')} {n}", f, "rect", text, box=True))
    if key in geometry.LINES:
        prst, head, tail = geometry.LINES[key]
        return add(slide, line_xml(n, f"{tr('Đường nối')} {n}", f, prst, head, tail))
    prst = geometry.BY_KEY.get(key, key if key in geometry.PRESETS else "rect")
    el = shape_xml(n, f"{tr('Hình')} {n}", f, prst, text)
    if prst in ("leftBracket", "rightBracket", "leftBrace", "rightBrace", "bracketPair", "bracePair", "arc"):
        put(child(el, "spPr"), xml("<a:noFill/>"), SPPR_ORDER)
    return add(slide, el)


def freeform(slide: Any, path: QPainterPath, color: str, width: float = 0.0, fill: bool = False, name: str = "", alpha: float = 1.0) -> Any:
    """A native shape from a painter path given in slide pixels."""
    box = path.controlPointRect()
    if box.width() < 0.5 or box.height() < 0.5:
        box = QRectF(box.x(), box.y(), max(0.5, box.width()), max(0.5, box.height()))
    n = next_shape_id(tree(slide))
    el = shape_xml(n, name or f"{tr('Hình tự do')} {n}", Frame(box.x(), box.y(), box.width(), box.height()), "rect")
    pr = child(el, "spPr")
    drop(pr, "prstGeom")
    pr.append(geometry.path_xml(path, box, fill))
    pr.append(solid(color, alpha) if fill else xml("<a:noFill/>"))
    if width > 0:
        ln = xml(f'<a:ln w="{round(width * PX)}" cap="rnd"/>')
        ln.append(solid(color, alpha))
        ln.append(xml("<a:round/>"))
        pr.append(ln)
    else:
        pr.append(xml("<a:ln><a:noFill/></a:ln>"))
    drop(el, "style")
    return add(slide, el)


def duplicate(slide: Any, els: list[Any], dx: float, dy: float, renderer: Any, own: Any) -> list[Any]:
    """Copies next to the originals; charts get their own data."""
    from minioffice.modules.slides.transfer import pack, renumber, unpack

    frames = [renderer.frame(e, own) for e in els]
    new = unpack(slide.part, pack(slide.part, els))
    renumber(tree(slide), new)
    for e, f in zip(new, frames):
        add(slide, e)
        if f is not None:
            f = copy.copy(f)
            f.x, f.y = f.x + dx, f.y + dy
            set_frame(e, f)
    return new


def rotate_about(f: Frame, center: QPointF, deg: float) -> Frame:
    a = math.radians(deg)
    cx, cy = f.x + f.w / 2 - center.x(), f.y + f.h / 2 - center.y()
    nx, ny = cx * math.cos(a) - cy * math.sin(a), cx * math.sin(a) + cy * math.cos(a)
    return Frame(center.x() + nx - f.w / 2, center.y() + ny - f.h / 2, f.w, f.h, (f.rot + deg) % 360, f.flip_h, f.flip_v)
