"""Settings of the slide show and custom shows, as stored in the file."""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from lxml import etree
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI

from minioffice.modules.slides.oox import child, drop, local, tag, xml

_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps"


@dataclass
class ShowProps:
    kind: str = "present"        # present, browse (in a window), kiosk
    loop: bool = False
    animate: bool = True
    timings: bool = True         # move on after the stored times
    which: str = "all"           # all, range, custom
    first: int = 1
    last: int = 1
    custom: str = ""             # id of the custom show


def _part(doc: Any, make: bool) -> Any | None:
    owner = doc.prs.part
    for rel in owner.rels.values():
        if rel.reltype == _REL:
            return rel.target_part
    if not make:
        return None
    part = Part(PackURI("/ppt/presProps.xml"), "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml", owner.package,
                etree.tostring(xml("<p:presentationPr/>")))
    owner.relate_to(part, _REL)
    return part


def read(doc: Any) -> ShowProps:
    s = ShowProps(last=max(1, len(doc)))
    part = _part(doc, False)
    el = child(etree.fromstring(part.blob), "showPr") if part is not None else None
    if el is None:
        return s
    on = lambda k, d: el.get(k, d) in ("1", "true")  # noqa: E731
    s.loop, s.animate, s.timings = on("loop", "0"), on("showAnimation", "1"), on("useTimings", "1")
    for c in el:
        n = local(c)
        if n in ("present", "browse", "kiosk"):
            s.kind = n
        elif n == "sldRg":
            s.which, s.first, s.last = "range", int(c.get("st", 1)), int(c.get("end", 1))
        elif n == "custShow":
            s.which, s.custom = "custom", c.get("id", "0")
    return s


def write(doc: Any, s: ShowProps) -> None:
    part = _part(doc, True)
    root = etree.fromstring(part.blob)
    keep = child(child(root, "showPr"), "penClr") if child(root, "showPr") is not None else None
    drop(root, "showPr")
    which = {"all": "<p:sldAll/>", "range": f'<p:sldRg st="{s.first}" end="{s.last}"/>', "custom": f'<p:custShow id="{s.custom}"/>'}[s.which]
    el = xml(f'<p:showPr loop="{int(s.loop)}" showNarration="1" showAnimation="{int(s.animate)}" useTimings="{int(s.timings)}"><p:{s.kind}/>{which}</p:showPr>')
    if keep is not None:
        el.append(keep)
    at = child(root, "clrMru", "extLst")
    root.append(el) if at is None else at.addprevious(el)
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ------------------------------------------------------------ custom shows
def custom_shows(doc: Any) -> list[tuple[str, str, list[int]]]:
    """[(id, name, slide positions)]"""
    lst = child(doc.prs.part._element, "custShowLst")
    if lst is None:
        return []
    at = {id(s.part): k for k, s in enumerate(doc.slides)}
    out = []
    for c in lst:
        slides = []
        for r in c.iter(tag("p:sld")):
            rel = doc.prs.part.rels._rels.get(r.get(tag("r:id")))
            if rel is not None and id(rel.target_part) in at:
                slides.append(at[id(rel.target_part)])
        out.append((c.get("id"), c.get("name", ""), slides))
    return out


def set_custom_shows(doc: Any, shows: list[tuple[str, str, list[int]]]) -> None:
    root = doc.prs.part._element
    drop(root, "custShowLst")
    if not shows:
        return
    rid = {id(rel.target_part): k for k, rel in doc.prs.part.rels._rels.items() if not rel.is_external}
    lst = xml("<p:custShowLst/>")
    for sid, name, slides in shows:
        c = xml(f'<p:custShow id="{sid}"><p:sldLst/></p:custShow>')
        c.set("name", name)
        for i in slides:
            c[0].append(xml(f'<p:sld r:id="{rid[id(doc.slides[i].part)]}"/>'))
        lst.append(c)
    at = child(root, "photoAlbum", "custDataLst", "kinsoku", "defaultTextStyle", "modifyVerifier", "extLst")
    root.append(lst) if at is None else at.addprevious(lst)
