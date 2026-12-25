"""Small DrawingML helpers: building elements, reading and writing colours, fills and lines.

A colour is written in the interface as ``"RRGGBB"`` or as a theme colour: ``"accent1"``, optionally with a tint or
shade in percent (``"accent1+40"`` is 40 % lighter, ``"accent1-25"`` is 25 % darker). Theme colours stay theme
colours in the file, so they follow a change of theme.
"""
from __future__ import annotations

import re
from typing import Any

from lxml import etree
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from PySide6.QtGui import QColor

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p15": "http://schemas.microsoft.com/office/powerpoint/2012/main",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "dsp": "http://schemas.microsoft.com/office/drawing/2008/diagram",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
}
NSDECL = " ".join(f'xmlns:{k}="{v}"' for k, v in NS.items() if k in ("a", "p", "r"))
THEME_KEYS = ("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6")
ALIASES = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}
_TO_SCHEME = {"dk1": "tx1", "lt1": "bg1", "dk2": "tx2", "lt2": "bg2"}
FILLS = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")
_COLOR = re.compile(r"^(lt1|dk1|lt2|dk2|tx1|tx2|bg1|bg2|accent[1-6]|hlink|folHlink)([+-]\d+)?$")

# order of children, so that inserted elements stay valid for PowerPoint
RPR_ORDER = ["ln", *FILLS, "effectLst", "effectDag", "highlight", "uLnTx", "uLn", "uFillTx", "uFill", "latin", "ea", "cs",
             "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"]
PPR_ORDER = ["lnSpc", "spcBef", "spcAft", "buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts", "buFontTx", "buFont", "buNone",
             "buAutoNum", "buChar", "buBlip", "tabLst", "defRPr", "extLst"]
SPPR_ORDER = ["xfrm", "custGeom", "prstGeom", *FILLS, "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"]
LN_ORDER = [*FILLS, "prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst"]
BODYPR_ORDER = ["prstTxWarp", "noAutofit", "normAutofit", "spAutoFit", "scene3d", "sp3d", "flatTx", "extLst"]
TCPR_ORDER = ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D", *FILLS, "headers", "extLst"]


def tag(name: str) -> str:
    """``"p14:dur"`` -> Clark notation, also for prefixes python-pptx does not know."""
    prefix, local = name.split(":")
    return f"{{{NS[prefix]}}}{local}" if prefix in NS else qn(name)


def xml(text: str) -> Any:
    """Parse a fragment whose root has no namespace declarations of its own."""
    m = re.match(r"\s*<([\w:]+)", text)
    used = {p for p in re.findall(r"[<\s/]([A-Za-z0-9]+):[A-Za-z]", text) if p in NS}
    decl = " ".join(f'xmlns:{p}="{NS[p]}"' for p in sorted(used))
    i = m.end()
    return parse_xml((text[:i] + " " + decl + text[i:]).encode("utf-8"))


def local(el: Any) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def child(el: Any, *names: str) -> Any | None:
    """First child whose local name is one of *names*."""
    if el is None:
        return None
    for c in el:
        if local(c) in names:
            return c
    return None


def drop(el: Any, *names: str) -> None:
    for c in list(el):
        if local(c) in names:
            el.remove(c)


def put(parent: Any, new: Any, order: list[str]) -> Any:
    """Insert *new* where the schema wants it; an element of the same name is replaced."""
    name = local(new)
    drop(parent, name)
    after = set(order[order.index(name) + 1:]) if name in order else set()
    for i, c in enumerate(parent):
        if local(c) in after:
            parent.insert(i, new)
            return new
    parent.append(new)
    return new


# ------------------------------------------------------------------ colours
def _hsl(c: QColor, light: float | None = None, sat: float | None = None) -> QColor:
    return QColor.fromHslF(max(0.0, c.hslHueF()), c.hslSaturationF() if sat is None else max(0.0, min(1.0, sat)),
                           c.lightnessF() if light is None else max(0.0, min(1.0, light)), c.alphaF())


def color_xml(value: str, alpha: float = 1.0) -> Any:
    """<a:srgbClr> or <a:schemeClr> for a colour written as in the module docstring."""
    m = _COLOR.match(value)
    inner = ""
    if m:
        d = int(m.group(2) or 0)
        if d > 0:
            inner = f'<a:lumMod val="{(100 - d) * 1000}"/><a:lumOff val="{d * 1000}"/>'
        elif d < 0:
            inner = f'<a:lumMod val="{(100 + d) * 1000}"/>'
    if alpha < 0.999:
        inner += f'<a:alpha val="{round(max(0.0, alpha) * 100000)}"/>'
    if m:
        return xml(f'<a:schemeClr val="{_TO_SCHEME.get(m.group(1), m.group(1))}">{inner}</a:schemeClr>')
    return xml(f'<a:srgbClr val="{value.lstrip("#").upper()}">{inner}</a:srgbClr>')


def solid(value: str | None, alpha: float = 1.0) -> Any:
    if value is None:
        return xml("<a:noFill/>")
    el = xml("<a:solidFill/>")
    el.append(color_xml(value, alpha))
    return el


def gradient(stops: list[tuple[float, str]], angle: float = 90, radial: bool = False, alpha: float = 1.0) -> Any:
    el = xml('<a:gradFill rotWithShape="1"><a:gsLst/></a:gradFill>')
    for pos, col in stops:
        gs = xml(f'<a:gs pos="{round(pos * 100000)}"/>')
        gs.append(color_xml(col, alpha))
        el[0].append(gs)
    el.append(xml('<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>') if radial
              else xml(f'<a:lin ang="{round(angle * 60000)}" scaled="0"/>'))
    return el


def pattern(name: str, fg: str, bg: str) -> Any:
    el = xml(f'<a:pattFill prst="{name}"><a:fgClr/><a:bgClr/></a:pattFill>')
    el[0].append(color_xml(fg))
    el[1].append(color_xml(bg))
    return el


def read_color(el: Any, theme: Any, ph: QColor | None = None) -> QColor | None:
    """QColor of an element that contains (or is) a DrawingML colour; *ph* replaces ``phClr``."""
    if el is None:
        return None
    if local(el) not in ("srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr"):
        el = child(el, "srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr")
        if el is None:
            return None
    kind = local(el)
    if kind == "srgbClr":
        c = QColor("#" + el.get("val", "000000"))
    elif kind == "schemeClr":
        v = el.get("val", "")
        c = ph if v == "phClr" else theme.get(v)
    elif kind == "sysClr":
        c = QColor("#" + el.get("lastClr", "FFFFFF" if el.get("val") == "window" else "000000"))
    elif kind == "prstClr":
        c = QColor(el.get("val", "black").replace("dk", "dark").replace("lt", "light").replace("med", "medium"))
    elif kind == "scrgbClr":
        c = QColor.fromRgbF(*(max(0.0, min(1.0, _pct(el.get(k, "0")))) ** (1 / 2.2) for k in "rgb"))
    else:
        c = QColor.fromHslF(int(el.get("hue", 0)) / 21600000 % 1.0, _pct(el.get("sat", "0")), _pct(el.get("lum", "0")))
    if c is None or not c.isValid():
        return None
    c = QColor(c)
    for m in el:
        name, v = local(m), _pct(m.get("val", "0"))
        if name == "lumMod":
            c = _hsl(c, c.lightnessF() * v)
        elif name == "lumOff":
            c = _hsl(c, c.lightnessF() + v)
        elif name == "lum":
            c = _hsl(c, v)
        elif name == "satMod":
            c = _hsl(c, sat=c.hslSaturationF() * v)
        elif name == "satOff":
            c = _hsl(c, sat=c.hslSaturationF() + v)
        elif name == "shade":
            c = _mix(c, 0.0, v)
        elif name == "tint":
            c = _mix(c, 1.0, v)
        elif name == "alpha":
            c.setAlphaF(max(0.0, min(1.0, v)))
        elif name == "alphaMod":
            c.setAlphaF(max(0.0, min(1.0, c.alphaF() * v)))
        elif name == "gray":
            g = c.lightness()
            c = QColor(g, g, g, c.alpha())
        elif name == "inv":
            c = QColor(255 - c.red(), 255 - c.green(), 255 - c.blue(), c.alpha())
    return c


def _pct(v: str) -> float:
    try:
        return float(v[:-1]) / 100 if v.endswith("%") else float(v) / 100000
    except ValueError:
        return 0.0


def _mix(c: QColor, target: float, keep: float) -> QColor:
    """Shade (towards black) and tint (towards white) work on linear light."""
    f = lambda x: (x ** 2.2 * keep + target * (1 - keep)) ** (1 / 2.2)  # noqa: E731
    return QColor.fromRgbF(min(1.0, f(c.redF())), min(1.0, f(c.greenF())), min(1.0, f(c.blueF())), c.alphaF())


def color_value(el: Any) -> str | None:
    """The interface notation of the colour in *el* (None when it cannot be written that way)."""
    c = child(el, "srgbClr", "schemeClr", "sysClr") if el is not None else None
    if c is None:
        return None
    if local(c) == "srgbClr":
        return c.get("val", "000000").upper()
    if local(c) == "sysClr":
        return c.get("lastClr", "000000").upper()
    name = ALIASES.get(c.get("val", ""), c.get("val", ""))
    mod, off = child(c, "lumMod"), child(c, "lumOff")
    if off is not None:
        return f"{name}+{round(int(off.get('val')) / 1000)}"
    if mod is not None:
        d = 100 - round(int(mod.get("val")) / 1000)
        return f"{name}-{d}" if 0 < d < 100 else name
    return name


def to_qcolor(value: str, theme: Any) -> QColor:
    return read_color(color_xml(value), theme) or QColor("#000000")


def alpha_of(fill: Any) -> float:
    """Opacity 0..1 of a fill element."""
    if fill is None:
        return 1.0
    a = fill.find(".//" + tag("a:alpha"))
    return _pct(a.get("val", "100000")) if a is not None else 1.0


def set_alpha(fill: Any, alpha: float) -> None:
    """Give every colour of a fill the same opacity."""
    if local(fill) == "blipFill":
        blip = child(fill, "blip")
        drop(blip, "alphaModFix")
        if alpha < 0.999:
            blip.insert(0, xml(f'<a:alphaModFix amt="{round(alpha * 100000)}"/>'))
        return
    for c in fill.iter(tag("a:srgbClr"), tag("a:schemeClr"), tag("a:sysClr"), tag("a:prstClr")):
        drop(c, "alpha")
        if alpha < 0.999:
            c.append(xml(f'<a:alpha val="{round(alpha * 100000)}"/>'))
