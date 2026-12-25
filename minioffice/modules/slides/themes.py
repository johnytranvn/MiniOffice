"""Built-in themes, and changing, saving and importing the theme of a presentation."""
from __future__ import annotations

import copy
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from lxml import etree

from minioffice.i18n import tr
from minioffice.modules.slides import objects
from minioffice.modules.slides.oox import child, drop, local, solid, tag, xml
from minioffice.modules.slides.render import PX, nv
from minioffice.modules.slides.theme_colors import theme_part
from minioffice.modules.slides.transfer import next_shape_id

SLOTS = ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink")
_MARK = "MiniOffice decoration"


@dataclass
class Theme:
    name: str
    colors: list[str]                 # in the order of SLOTS
    major: str = "Calibri"
    minor: str = "Calibri"
    dark: bool = False                # light text on a dark background
    back: str = "bg1"                 # colour of the background
    deco: str = ""                    # thin decoration: bar, band, line, corner, frame
    tags: tuple[str, ...] = field(default=())   # what it suits, for the recommendations


def _t(name: str, colors: str, *a: Any, **k: Any) -> Theme:
    return Theme(name, colors.split(), *a, **k)


THEMES: dict[str, Theme] = {
    "office": _t(tr("Cơ bản"), "000000 FFFFFF 44546A E7E6E6 4472C4 ED7D31 A5A5A5 FFC000 5B9BD5 70AD47 0563C1 954F72", "Calibri Light", "Calibri", tags=("chung",)),
    "ocean": _t(tr("Đại dương"), "12263A FFFFFF 0B4F6C E8F4F8 01BAEF 0B4F6C 20BF55 FBB13C 757575 145C9E 0277BD 6A1B9A", "Segoe UI Semibold", "Segoe UI", deco="bar",
                tags=("báo cáo", "report", "doanh", "kinh doanh", "business", "công ty")),
    "forest": _t(tr("Rừng xanh"), "1B2E1F FFFFFF 2F5D3A EEF5EC 4C956C 2C6E49 FFC9B9 D68C45 8AB17D 6B705C 2E7D32 6D4C41", "Georgia", "Calibri", deco="band",
                 tags=("môi trường", "xanh", "nông", "sinh", "environment", "green", "nature")),
    "sunset": _t(tr("Hoàng hôn"), "33202A FFFFFF 7A2E3A FFF4EC E4572E F3A712 A8C686 669BBC 9D4EDD 29335C C2410C 7E22CE", "Trebuchet MS", "Trebuchet MS", deco="corner",
                 tags=("du lịch", "sự kiện", "travel", "event", "marketing", "quảng")),
    "slate": _t(tr("Đá phiến"), "1F2937 FFFFFF 374151 F3F4F6 2563EB 64748B 0EA5E9 F59E0B 10B981 EF4444 1D4ED8 7C3AED", "Arial", "Arial", deco="line",
                tags=("kỹ thuật", "dự án", "project", "plan", "kế hoạch", "họp")),
    "berry": _t(tr("Quả mọng"), "2B1B2E FFFFFF 5B2A5E F8F0FA 8E3B8A D65DB1 FF6F91 FF9671 FFC75F 845EC2 7B1FA2 AD1457", "Century Gothic", "Century Gothic", deco="bar",
                tags=("sáng tạo", "thiết kế", "design", "creative", "thời trang")),
    "classic": _t(tr("Cổ điển"), "2A2A2A FFFFFF 5A3E2B F7F1E6 8C5E3C B08968 7F5539 A3B18A 588157 DDA15E 8C5E3C 6B4226", "Times New Roman", "Times New Roman", back="bg2", deco="frame",
                  tags=("lịch sử", "văn", "history", "sách", "luận")),
    "school": _t(tr("Lớp học"), "1D3557 FFFFFF 1D3557 F1FAEE E63946 457B9D 2A9D8F F4A261 E9C46A A8DADC 1565C0 6A1B9A", "Verdana", "Verdana", deco="band",
                 tags=("bài", "học", "lesson", "school", "toán", "giáo")),
    "night": _t(tr("Đêm"), "0F172A FFFFFF 1E293B E2E8F0 38BDF8 A78BFA 34D399 FBBF24 F472B6 F87171 7DD3FC C4B5FD", "Segoe UI Semibold", "Segoe UI", dark=True, deco="line",
                tags=("công nghệ", "phần mềm", "tech", "software", "ai", "data", "dữ liệu")),
    "carbon": _t(tr("Than chì"), "1C1C1C FFFFFF 2E2E2E EDEDED F2A900 E0E0E0 9E9E9E D9534F 5BC0DE 5CB85C FFCA28 FFAB91", "Arial Black", "Arial", dark=True, deco="corner",
                 tags=("sản phẩm", "ra mắt", "product", "launch")),
    "navy": _t(tr("Xanh hải quân"), "0A1931 FFFFFF 15305B DDE7F5 FFC947 4A90E2 7ED6DF E17055 A29BFE 55EFC4 FFD166 B8C0FF", "Georgia", "Calibri", dark=True, back="bg2", deco="bar",
               tags=("tài chính", "ngân hàng", "finance", "đầu tư", "invest")),
    "mono": _t(tr("Đen trắng"), "000000 FFFFFF 262626 F2F2F2 262626 595959 7F7F7F A6A6A6 BFBFBF D9D9D9 262626 595959", "Arial", "Arial", deco="line", tags=("tối giản", "minimal")),
}
FONTS: dict[str, tuple[str, str]] = {
    "calibri": ("Calibri Light", "Calibri"), "arial": ("Arial", "Arial"), "segoe": ("Segoe UI Semibold", "Segoe UI"), "georgia": ("Georgia", "Calibri"), "times": ("Times New Roman", "Times New Roman"),
    "verdana": ("Verdana", "Verdana"), "trebuchet": ("Trebuchet MS", "Trebuchet MS"), "cambria": ("Cambria", "Calibri"), "gothic": ("Century Gothic", "Century Gothic"),
}
# effects of the shapes of the theme: (outer shadow, outline)
EFFECTS = {"flat": (tr("Phẳng"), "", None), "soft": (tr("Bóng nhẹ"), '<a:outerShdw blurRad="50800" dist="19050" dir="5400000" algn="t"><a:srgbClr val="000000"><a:alpha val="35000"/></a:srgbClr></a:outerShdw>', None),
           "deep": (tr("Bóng đậm"), '<a:outerShdw blurRad="101600" dist="63500" dir="2700000" algn="tl"><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:outerShdw>', None),
           "glow": (tr("Phát sáng"), '<a:glow rad="76200"><a:schemeClr val="phClr"><a:alpha val="40000"/></a:schemeClr></a:glow>', None)}


# ----------------------------------------------------------- the XML
def _root(master: Any) -> tuple[Any, Any] | None:
    part = theme_part(master)
    return (part, etree.fromstring(part.blob)) if part is not None else None


def _store(part: Any, root: Any) -> None:
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def set_colors(root: Any, colors: list[str], name: str = "") -> None:
    scheme = root.find(".//" + tag("a:clrScheme"))
    if name:
        scheme.set("name", name)
    for k, v in zip(SLOTS, colors):
        slot = child(scheme, k)
        slot[:] = [etree.fromstring(etree.tostring(xml(f'<a:srgbClr val="{v}"/>')))]


def set_fonts(root: Any, major: str, minor: str) -> None:
    for k, v in (("major", major), ("minor", minor)):
        root.find(f".//{tag('a:' + k + 'Font')}/{tag('a:latin')}").set("typeface", v)


def read_theme(root: Any) -> Theme:
    scheme = root.find(".//" + tag("a:clrScheme"))
    colors = []
    for k in SLOTS:
        slot = child(scheme, k)
        v = slot[0] if slot is not None and len(slot) else None
        colors.append("808080" if v is None else (v.get("lastClr") or v.get("val", "808080")).upper()[:6])
    f = {k: root.find(f".//{tag('a:' + k + 'Font')}/{tag('a:latin')}") for k in ("major", "minor")}
    return Theme(root.get("name") or tr("Chủ đề"), colors, *((x.get("typeface") or "Calibri") if x is not None else "Calibri" for x in f.values()))


def current(doc: Any) -> Theme:
    m = doc.prs.slide_master
    got = _root(m)
    t = read_theme(got[1]) if got else Theme("", ["808080"] * 12)
    cm = child(m._element, "clrMap")
    t.dark = cm is not None and cm.get("bg1") == "dk1"
    return t


def background(value: str | None) -> Any:
    bg = xml("<p:bg><p:bgPr><a:effectLst/></p:bgPr></p:bg>")
    bg[0].insert(0, solid(value))
    return bg


def set_background(owner: Any, bg: Any | None) -> None:
    """*owner*: a slide, layout or master."""
    c = owner._element.cSld
    drop(c, "bg")
    if bg is not None:
        c.insert(0, bg)


def set_dark(master: Any, dark: bool) -> None:
    cm = child(master._element, "clrMap")
    for k, light, dk in (("bg1", "lt1", "dk1"), ("tx1", "dk1", "lt1"), ("bg2", "lt2", "dk2"), ("tx2", "dk2", "lt2")):
        cm.set(k, dk if dark else light)


def decorate(doc: Any, master: Any, kind: str) -> None:
    """Thin shapes behind everything on the master."""
    tree = master._element.cSld.spTree
    for e in [e for e in tree if isinstance(e.tag, str) and nv(e) is not None and nv(e).get("descr") == _MARK]:
        tree.remove(e)
    w, h = (v / PX for v in doc.size)
    f = objects.Frame
    shapes = {
        "bar": [(f(0, 0, w * 0.014, h), "accent1"), (f(w * 0.014, 0, w * 0.005, h), "accent2")],
        "band": [(f(0, h * 0.975, w, h * 0.025), "accent1"), (f(0, h * 0.965, w, h * 0.01), "accent4")],
        "line": [(f(0, 0, w, h * 0.014), "accent1")],
        "corner": [(f(w * 0.93, 0, w * 0.07, h * 0.03), "accent1"), (f(w * 0.985, 0, w * 0.015, h * 0.14), "accent2")],
        "frame": [(f(w * 0.015, h * 0.027, w * 0.97, h * 0.946), "")],
    }.get(kind, [])
    for k, (r, color) in enumerate(shapes):
        n = next_shape_id(tree)
        el = objects.shape_xml(n, f"{tr('Trang trí')} {k + 1}", r, "rect")
        drop(el, "style")
        pr = child(el, "spPr")
        pr.append(solid(color or None))
        ln = xml('<a:ln w="19050"/>')
        ln.append(solid(None if color else "accent1"))
        pr.append(ln)
        nv(el).set("descr", _MARK)
        tree.insert(2 + k, el)


# ------------------------------------------------------------- applying
def apply(doc: Any, t: Theme, look: bool = True) -> None:
    """Colours and fonts everywhere; with *look* also the background and the decoration of the theme."""
    for m in doc.prs.slide_masters:
        got = _root(m)
        if got is None:
            continue
        part, root = got
        root.set("name", t.name)
        set_colors(root, t.colors, t.name)
        set_fonts(root, t.major, t.minor)
        _store(part, root)
        if look:
            set_dark(m, t.dark)
            set_background(m, background(t.back))
            decorate(doc, m, t.deco)
            for lay in m.slide_layouts:
                if child(lay._element.cSld, "bg") is not None:
                    set_background(lay, None)


def change(doc: Any, colors: list[str] | None = None, fonts: tuple[str, str] | None = None, effect: str = "") -> None:
    for m in doc.prs.slide_masters:
        got = _root(m)
        if got is None:
            continue
        part, root = got
        if colors:
            set_colors(root, colors)
        if fonts:
            set_fonts(root, *fonts)
        if effect:
            lst = root.find(".//" + tag("a:effectStyleLst"))
            if lst is not None:
                inner = EFFECTS[effect][1]
                for e in lst:
                    e[:] = [etree.fromstring(etree.tostring(xml(f"<a:effectLst>{inner}</a:effectLst>")))]
        _store(part, root)


# ------------------------------------------------------------ .thmx files
_CT = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
       '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
       '<Override PartName="/theme/theme/themeManager.xml" ContentType="application/vnd.openxmlformats-officedocument.themeManager+xml"/>'
       '<Override PartName="/theme/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>')
_REL = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{}" Target="{}"/></Relationships>')


def save_file(doc: Any, path: str) -> None:
    _part, root = _root(doc.prs.slide_master)
    root = copy.deepcopy(root)
    root.set("name", Path(path).stem)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", _CT)
        z.writestr("_rels/.rels", _REL.format("officeDocument", "theme/theme/themeManager.xml"))
        z.writestr("theme/theme/themeManager.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:themeManager xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>')
        z.writestr("theme/theme/_rels/themeManager.xml.rels", _REL.format("theme", "theme1.xml"))
        z.writestr("theme/theme/theme1.xml", etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True))


def load_file(path: str) -> Theme:
    """The theme of a .thmx, .pptx or .potx file."""
    with zipfile.ZipFile(path) as z:
        names = sorted(n for n in z.namelist() if n.rsplit("/", 1)[-1].startswith("theme") and n.endswith(".xml") and "Manager" not in n)
        for n in names:
            if z.getinfo(n).file_size > 20_000_000:
                continue
            root = etree.fromstring(z.read(n), etree.XMLParser(resolve_entities=False, no_network=True))
            if local(root) == "theme" and root.find(".//" + tag("a:clrScheme")) is not None:
                t = read_theme(root)
                t.name = t.name if t.name not in ("Office Theme", "") else Path(path).stem
                return t
    raise ValueError(tr("Tệp này không chứa chủ đề"))


def suggest(text: str) -> list[str]:
    """Themes that suit the words of a presentation, best first (offline, by keywords)."""
    text = text.lower()
    score = {k: sum(text.count(w) for w in t.tags) for k, t in THEMES.items()}
    return sorted(score, key=lambda k: -score[k])
