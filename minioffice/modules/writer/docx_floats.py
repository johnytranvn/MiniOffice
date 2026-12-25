"""Floating objects in DOCX (``wp:anchor``) for MiniWriter.

Writing
  * pictures, shapes, text art, charts...: ``w:drawing/wp:anchor`` with the picture, ``wrapNone`` and
    ``behindDoc`` for "in front of / behind the text", ``a:xfrm/@rot`` for the rotation;
  * text boxes: a real Word text box (``wps:wsp`` with ``w:txbxContent``) inside ``mc:AlternateContent``
    with the drawn picture as fallback, so Word and LibreOffice show editable text;
  * every MiniOffice drawing keeps its settings in ``wp:docPr/@descr`` ("MiniOffice:{json}").
  * a floating picture read from another file keeps its original XML; only the position, size,
    rotation and behind/front flag are updated.
Reading
  * ``wp:anchor`` pictures with ``wrapNone`` positioned by offset become floating objects; other wrapping
    styles stay inline pictures whose original XML is written back unchanged (see docx_reader).
"""
from __future__ import annotations

import copy
import re

from docx.oxml.ns import qn
from lxml import etree

from minioffice.modules.writer.docx_session import EMU_PER_PX, FloatObject

NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
NS_WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

H_REL = {"column": "column", "page": "page", "margin": "margin"}
V_REL = {"paragraph": "paragraph", "page": "page", "margin": "margin"}
READ_H = {"column": "column", "margin": "column", "page": "page"}
READ_V = {"paragraph": "paragraph", "page": "page", "margin": "margin"}
BASE_Z = 251659264


def _e(ns: str, tag: str, parent=None, **attrs):
    el = etree.SubElement(parent, f"{{{ns}}}{tag}") if parent is not None else etree.Element(f"{{{ns}}}{tag}")
    for k, v in attrs.items():
        el.set(k, str(v))
    return el


def _emu(px: float) -> str:
    return str(int(round(px * EMU_PER_PX)))


def _position(anchor, f: FloatObject, z: int) -> None:
    anchor.set("behindDoc", "1" if f.behind else "0")
    anchor.set("relativeHeight", str(BASE_Z + z * 1024))
    ph = anchor.find(f"{{{NS_WP}}}positionH")
    pv = anchor.find(f"{{{NS_WP}}}positionV")
    for el, rel, value in ((ph, H_REL.get(f.h_rel, "column"), f.x), (pv, V_REL.get(f.v_rel, "paragraph"), f.y)):
        el.set("relativeFrom", rel)
        for child in list(el):
            el.remove(child)
        _e(NS_WP, "posOffset", el).text = _emu(value)
    for ext in anchor.iter(f"{{{NS_WP}}}extent"):
        ext.set("cx", _emu(f.w))
        ext.set("cy", _emu(f.h))
    for xfrm in anchor.iter(f"{{{NS_A}}}xfrm"):
        if f.rot % 360:
            xfrm.set("rot", str(int(round(f.rot % 360 * 60000))))
        elif "rot" in xfrm.attrib:
            del xfrm.attrib["rot"]
        ext = xfrm.find(f"{{{NS_A}}}ext")
        if ext is not None:
            ext.set("cx", _emu(f.w))
            ext.set("cy", _emu(f.h))


def new_anchor(f: FloatObject, z: int):
    """An empty wp:anchor (position, size and wrapping set; docPr / graphic added by the caller)."""
    anchor = _e(NS_WP, "anchor", distT="0", distB="0", distL="114300", distR="114300", simplePos="0",
                relativeHeight=str(BASE_Z), behindDoc="0", locked="0", layoutInCell="1", allowOverlap="1")
    _e(NS_WP, "simplePos", anchor, x="0", y="0")
    _e(NS_WP, "positionH", anchor, relativeFrom="column")
    _e(NS_WP, "positionV", anchor, relativeFrom="paragraph")
    _e(NS_WP, "extent", anchor, cx="0", cy="0")
    _e(NS_WP, "effectExtent", anchor, l="0", t="0", r="0", b="0")
    _e(NS_WP, "wrapNone", anchor)
    _position(anchor, f, z)
    return anchor


def inline_to_anchor(inline, f: FloatObject, z: int):
    """Turn the wp:inline made by python-docx's add_picture into a floating wp:anchor."""
    anchor = new_anchor(f, z)
    for tag in ("docPr", "cNvGraphicFramePr"):
        el = inline.find(f"{{{NS_WP}}}{tag}")
        if el is not None:
            anchor.append(el)
    graphic = inline.find(f"{{{NS_A}}}graphic")
    anchor.append(graphic)
    _position(anchor, f, z)   # rotation on pic:spPr/a:xfrm
    inline.getparent().replace(inline, anchor)
    return anchor


def update_anchor_run(run_el, f: FloatObject, z: int):
    """A copy of a floating picture read from a file, moved / resized like *f*."""
    el = copy.deepcopy(run_el)
    for anchor in el.iter(f"{{{NS_WP}}}anchor"):
        _position(anchor, f, z)
    return el


def textbox_run(spec: dict, f: FloatObject, z: int, docpr_id: int, descr: str, fallback_run):
    """A w:r holding a Word text box for the MiniOffice text-box *spec* (fallback: the drawn picture)."""
    from minioffice.modules.writer.insert_objects import textbox_pads

    r = _e(NS_W, "r")
    alt = etree.SubElement(r, f"{{{NS_MC}}}AlternateContent", nsmap={"mc": NS_MC})
    choice = etree.SubElement(alt, f"{{{NS_MC}}}Choice", nsmap={"wps": NS_WPS})
    choice.set("Requires", "wps")
    drawing = _e(NS_W, "drawing", choice)
    anchor = new_anchor(f, z)
    drawing.append(anchor)
    _e(NS_WP, "docPr", anchor, id=str(docpr_id), name=f"Text Box {docpr_id}", descr=descr)
    _e(NS_WP, "cNvGraphicFramePr", anchor)
    graphic = etree.SubElement(anchor, f"{{{NS_A}}}graphic", nsmap={"a": NS_A})
    gdata = _e(NS_A, "graphicData", graphic, uri=NS_WPS)
    wsp = _e(NS_WPS, "wsp", gdata)
    _e(NS_WPS, "cNvSpPr", wsp, txBox="1")
    sppr = _e(NS_WPS, "spPr", wsp)
    xfrm = _e(NS_A, "xfrm", sppr)
    _e(NS_A, "off", xfrm, x="0", y="0")
    _e(NS_A, "ext", xfrm, cx=_emu(f.w), cy=_emu(f.h))
    geom = _e(NS_A, "prstGeom", sppr, prst="roundRect" if spec.get("round") else "rect")
    _e(NS_A, "avLst", geom)
    _fill(sppr, spec)
    if spec.get("line"):
        ln = _e(NS_A, "ln", sppr, w=str(int(float(spec.get("line_w", 1.0)) * 12700 * 0.75)))
        _e(NS_A, "srgbClr", _e(NS_A, "solidFill", ln), val=str(spec["line"]).lstrip("#").upper())
        dash = {"dash": "dash", "dot": "sysDot", "dashdot": "dashDot"}.get(spec.get("dash") or "solid")
        if dash:
            _e(NS_A, "prstDash", ln, val=dash)
    else:
        _e(NS_A, "noFill", _e(NS_A, "ln", sppr))
    _effects(sppr, spec)
    txbx = _e(NS_WPS, "txbx", wsp)
    content = _e(NS_W, "txbxContent", txbx)
    from minioffice.modules.writer.insert_objects import run_style, textbox_rich

    for para in textbox_rich(spec):
        p = _e(NS_W, "p", content)
        ppr = _e(NS_W, "pPr", p)
        _e(NS_W, "spacing", ppr, **{qn("w:before"): "0", qn("w:after"): "0", qn("w:line"): "240",
                                    qn("w:lineRule"): "auto"})
        jc = {"center": "center", "right": "right", "justify": "both"}.get(para.get("align") or spec.get("align"),
                                                                          "left")
        _e(NS_W, "jc", ppr, **{qn("w:val"): jc})
        for item in para.get("runs") or []:
            if not item.get("t"):
                continue
            st = run_style(spec, item)
            run = _e(NS_W, "r", p)
            rpr = _e(NS_W, "rPr", run)
            _e(NS_W, "rFonts", rpr, **{qn("w:ascii"): st["font"], qn("w:hAnsi"): st["font"], qn("w:cs"): st["font"]})
            if st["b"]:
                _e(NS_W, "b", rpr)
            if st["i"]:
                _e(NS_W, "i", rpr)
            if st["s"]:
                _e(NS_W, "strike", rpr)
            _e(NS_W, "color", rpr, **{qn("w:val"): st["color"].lstrip("#").upper()})
            _e(NS_W, "sz", rpr, **{qn("w:val"): str(int(round(st["size"] * 2)))})
            if st["u"]:
                _e(NS_W, "u", rpr, **{qn("w:val"): "single"})
            t = _e(NS_W, "t", run)
            t.text = str(item["t"])
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    left, top, right, bottom = textbox_pads(spec)
    vert = spec.get("vert") if spec.get("vert") in ("vert", "vert270") else "horz"
    body = _e(NS_WPS, "bodyPr", wsp, rot="0", vert=vert, wrap="square", lIns=_emu(left), tIns=_emu(top),
              rIns=_emu(right), bIns=_emu(bottom),
              anchor={"middle": "ctr", "bottom": "b"}.get(spec.get("valign"), "t"), anchorCtr="0")
    _e(NS_A, "spAutoFit" if spec.get("autofit") == "shape" else "noAutofit", body)
    if f.rot % 360:
        xfrm.set("rot", str(int(round(f.rot % 360 * 60000))))
    fb = etree.SubElement(alt, f"{{{NS_MC}}}Fallback")
    for child in fallback_run:
        if etree.QName(child).localname == "drawing":
            fb.append(child)
    return r


def _color(parent, color: str, alpha: int = 100):
    c = _e(NS_A, "srgbClr", parent, val=str(color).lstrip("#").upper())
    if alpha < 100:
        _e(NS_A, "alpha", c, val=str(int(alpha * 1000)))
    return c


def _fill(sppr, spec: dict) -> None:
    """a:noFill / a:solidFill / a:gradFill of a text box."""
    if not spec.get("fill"):
        _e(NS_A, "noFill", sppr)
        return
    alpha = max(0, min(100, int(spec.get("fill_alpha", 100))))
    grad = spec.get("grad")
    if grad in ("linear_v", "linear_h", "radial") and spec.get("fill2"):
        gf = _e(NS_A, "gradFill", sppr, rotWithShape="1")
        lst = _e(NS_A, "gsLst", gf)
        for pos, col in ((0, spec["fill"]), (100000, spec["fill2"])):
            _color(_e(NS_A, "gs", lst, pos=str(pos)), col, alpha)
        if grad == "radial":
            path = _e(NS_A, "path", gf, path="circle")
            _e(NS_A, "fillToRect", path, l="50000", t="50000", r="50000", b="50000")
        else:
            _e(NS_A, "lin", gf, ang="5400000" if grad == "linear_v" else "0", scaled="0")
        return
    _color(_e(NS_A, "solidFill", sppr), spec["fill"], alpha)


def _effects(sppr, spec: dict) -> None:
    effect = spec.get("shadow") or "none"
    if effect not in ("br", "b", "glow"):
        return
    lst = _e(NS_A, "effectLst", sppr)
    color = str(spec.get("shadow_color") or "#000000")
    if effect == "glow":
        _color(_e(NS_A, "glow", lst, rad="76200"), color, 35)
    else:
        sh = _e(NS_A, "outerShdw", lst, blurRad="50800", dist="45720",
                dir="2700000" if effect == "br" else "5400000", algn="tl", rotWithShape="0")
        _color(sh, color, 40)


# ------------------------------------------------------------------ reading
def anchor_info(el) -> dict | None:
    """Position of a w:drawing holding a wp:anchor that MiniWriter can show as a floating object.

    Only "in front of / behind the text" (wrapNone) with offsets; other wrapping styles return None."""
    anchor = el.find(f".//{{{NS_WP}}}anchor")
    if anchor is None or anchor.find(f"{{{NS_WP}}}wrapNone") is None:
        return None
    out = {"behind": anchor.get("behindDoc") in ("1", "true"), "z": 0}
    pr = anchor.find(f"{{{NS_WP}}}docPr")
    out["hidden"] = pr is not None and pr.get("hidden") in ("1", "true")
    out["title"] = (pr.get("title") or "") if pr is not None else ""
    try:
        out["z"] = int(anchor.get("relativeHeight") or 0)
    except ValueError:
        pass
    for key, tag, table in (("x", "positionH", READ_H), ("y", "positionV", READ_V)):
        pos = anchor.find(f"{{{NS_WP}}}{tag}")
        off = pos.find(f"{{{NS_WP}}}posOffset") if pos is not None else None
        rel = table.get(pos.get("relativeFrom")) if pos is not None else None
        if off is None or rel is None:
            return None
        try:
            out[key] = int(off.text) / EMU_PER_PX
        except (TypeError, ValueError):
            return None
        out[key[0] + "_rel"] = rel
    ext = anchor.find(f"{{{NS_WP}}}extent")
    try:
        out["w"], out["h"] = int(ext.get("cx")) / EMU_PER_PX, int(ext.get("cy")) / EMU_PER_PX
    except (AttributeError, TypeError, ValueError):
        return None
    rot = 0.0
    xfrm = anchor.find(f".//{{{NS_A}}}xfrm")
    if xfrm is not None and xfrm.get("rot"):
        try:
            rot = int(xfrm.get("rot")) / 60000
        except ValueError:
            rot = 0.0
    out["rot"] = rot % 360
    return out


def textbox_choice(alt):
    """(w:drawing, docPr descr) of a MiniOffice text box written by :func:`textbox_run`, or None."""
    for drawing in alt.iter(f"{{{NS_W}}}drawing"):
        if drawing.find(f".//{{{NS_WPS}}}txbx") is None:
            continue
        pr = drawing.find(f".//{{{NS_WP}}}docPr")
        descr = pr.get("descr") if pr is not None else None
        if descr and "MiniOffice:" in descr:
            return drawing, descr
    return None


def _on(el, tag: str) -> bool | None:
    x = el.find(f"{{{NS_W}}}{tag}")
    if x is None:
        return None
    return x.get(qn("w:val")) not in ("0", "false", "off", "none")


def rich_from_txbx(drawing, spec: dict) -> list[dict]:
    """Paragraphs and runs (font, size, bold, italic, underline, strike, colour, alignment) of the text box
    content, as edited in MiniOffice or in Word."""
    out = []
    content = drawing.find(f".//{{{NS_W}}}txbxContent")
    if content is None:
        return out
    for p in content.iter(f"{{{NS_W}}}p"):
        jc = p.find(f"{{{NS_W}}}pPr/{{{NS_W}}}jc")
        align = {"center": "center", "right": "right", "end": "right", "both": "justify"}.get(
            jc.get(qn("w:val")) if jc is not None else None, "left")
        runs = []
        for r in p.iter(f"{{{NS_W}}}r"):
            text = "".join((t.text or "") if etree.QName(t).localname == "t" else "\t"
                           for t in r if etree.QName(t).localname in ("t", "tab"))
            if not text:
                continue
            run = {"t": text}
            rpr = r.find(f"{{{NS_W}}}rPr")
            if rpr is not None:
                fonts = rpr.find(f"{{{NS_W}}}rFonts")
                if fonts is not None and (fonts.get(qn("w:ascii")) or fonts.get(qn("w:hAnsi"))):
                    run["font"] = fonts.get(qn("w:ascii")) or fonts.get(qn("w:hAnsi"))
                sz = rpr.find(f"{{{NS_W}}}sz")
                if sz is not None:
                    try:
                        run["size"] = int(sz.get(qn("w:val"))) / 2
                    except (TypeError, ValueError):
                        pass
                for tag, key in (("b", "b"), ("i", "i"), ("strike", "s")):
                    v = _on(rpr, tag)
                    if v is not None:
                        run[key] = v
                u = rpr.find(f"{{{NS_W}}}u")
                if u is not None:
                    run["u"] = u.get(qn("w:val")) not in ("none", None) or u.get(qn("w:val")) is None
                color = rpr.find(f"{{{NS_W}}}color")
                if color is not None and re.fullmatch(r"[0-9A-Fa-f]{6}", color.get(qn("w:val")) or ""):
                    run["color"] = "#" + color.get(qn("w:val")).upper()
            runs.append(run)
        out.append({"align": align, "runs": runs})
    from minioffice.modules.writer.insert_objects import run_style

    for para in out:   # complete every run with the box defaults, like the editor does
        para["runs"] = [{"t": r["t"], **run_style(spec, r)} for r in para["runs"]]
        for r in para["runs"]:
            r["color"] = r["color"].lower()
    return out
