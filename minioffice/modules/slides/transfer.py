"""Copying objects and slides between slides and presentations, together with their pictures, charts and links."""
from __future__ import annotations

import copy
from dataclasses import dataclass, field
from typing import Any

from pptx.opc.package import PartFactory
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn

from minioffice.modules.slides.oox import tag

_SKIP = ("/slideLayout", "/notesSlide", "/comments", "/slide")
R_ATTRS = tuple(qn(x) for x in ("r:embed", "r:link", "r:id", "r:pict", "r:dm", "r:lo", "r:qs", "r:cs"))


@dataclass
class Packed:
    """XML elements plus everything they refer to, independent of the presentation they came from."""

    elements: list[Any] = field(default_factory=list)
    rels: dict[str, tuple] = field(default_factory=dict)  # rId -> (reltype, url) or (reltype, part spec)


def _part_spec(part: Any, seen: dict[int, dict]) -> dict:
    if id(part) in seen:
        return seen[id(part)]
    spec: dict[str, Any] = {"name": str(part.partname), "type": part.content_type, "blob": part.blob, "rels": {}}
    seen[id(part)] = spec
    for rid, rel in part.rels.items():
        if rel.is_external:
            spec["rels"][rid] = (rel.reltype, rel.target_ref, True)
        elif not rel.reltype.endswith(_SKIP):
            spec["rels"][rid] = (rel.reltype, _part_spec(rel.target_part, seen), False)
    return spec


def rel_ids(elements: list[Any]) -> set[str]:
    return {v for el in elements for node in el.iter() for a in R_ATTRS if (v := node.get(a))}


def pack(part: Any, elements: list[Any]) -> Packed:
    out = Packed([copy.deepcopy(e) for e in elements])
    seen: dict[int, dict] = {}
    for rid in rel_ids(elements):
        rel = part.rels._rels.get(rid)
        if rel is None:
            continue
        if rel.is_external:
            out.rels[rid] = (rel.reltype, rel.target_ref, True)
        elif not rel.reltype.endswith(_SKIP):
            out.rels[rid] = (rel.reltype, _part_spec(rel.target_part, seen), False)
            # SmartArt keeps its drawing in a part that is only named inside the data part
            if rel.reltype.endswith("/diagramData"):
                for rid2, r2 in part.rels.items():
                    if r2.reltype.endswith("/diagramDrawing"):
                        out.rels[rid2] = (r2.reltype, _part_spec(r2.target_part, seen), False)
    return out


def _build(package: Any, spec: dict, made: dict[int, Any]) -> Any:
    if id(spec) in made:
        return made[id(spec)]
    name = PackURI(spec["name"])
    if spec["type"].startswith("image/"):  # python-pptx shares equal pictures
        import io

        try:
            part = package.get_or_add_image_part(io.BytesIO(spec["blob"]))
            made[id(spec)] = part
            return part
        except Exception:  # noqa: BLE001 - e.g. EMF: copy it as it is
            pass
    stem = str(name)[: -len(name.ext) - 1].rstrip("0123456789")
    part = PartFactory(package.next_partname(stem + "%d." + name.ext), spec["type"], package, spec["blob"])
    made[id(spec)] = part
    for rid, (rtype, target, external) in spec["rels"].items():
        part.rels._rels[rid] = _rel(part, rid, rtype, target if external else _build(package, target, made), external)
    return part


def _rel(part: Any, rid: str, reltype: str, target: Any, external: bool) -> Any:
    from pptx.opc.constants import RELATIONSHIP_TARGET_MODE as RTM
    from pptx.opc.package import _Relationship

    return _Relationship(part.partname.baseURI, rid, reltype, RTM.EXTERNAL if external else RTM.INTERNAL, target)


def unpack(part: Any, packed: Packed) -> list[Any]:
    """New copies of the elements, ready to be added to the slide of *part*."""
    made: dict[int, Any] = {}
    ids = {}
    for rid, (rtype, target, external) in packed.rels.items():
        if external:
            ids[rid] = part.relate_to(target, rtype, is_external=True)
        else:
            ids[rid] = part.relate_to(_build(part.package, target, made), rtype)
    out = []
    for el in packed.elements:
        cp = copy.deepcopy(el)
        for node in cp.iter():
            for a in R_ATTRS:
                v = node.get(a)
                if v in ids:
                    node.set(a, ids[v])
        out.append(cp)
    return out


def next_shape_id(tree: Any) -> int:
    return max([1, *(int(x) for x in tree.xpath("//@id") if str(x).isdigit() and int(x) < 2 ** 31 - 1000)]) + 1


def renumber(tree: Any, elements: list[Any]) -> dict[str, str]:
    """Give copied shapes new ids; connectors and animations that refer to them are updated by the caller."""
    n, ids = next_shape_id(tree), {}
    for el in elements:
        for c in el.iter(tag("p:cNvPr")):
            ids[c.get("id")] = str(n)
            c.set("id", str(n))
            n += 1
        for c in el.iter(tag("a:stCxn"), tag("a:endCxn")):
            if c.get("id") in ids:
                c.set("id", ids[c.get("id")])
            else:
                c.getparent().remove(c)
    return ids


@dataclass
class PackedSlide:
    content: Packed            # the children of <p:sld>
    attrs: dict[str, str]
    layout: str
    notes: str
    size: tuple[int, int]


def pack_slide(doc: Any, slide: Any) -> PackedSlide:
    el = slide._element
    return PackedSlide(pack(slide.part, list(el)), dict(el.attrib), slide.slide_layout.name, doc.notes_text(slide), doc.size)


def unpack_slide(doc: Any, packed: PackedSlide, at: int) -> Any:
    """Add a packed slide to *doc* at position *at*; it takes the look of this presentation (layout of the same name)."""
    names = doc.layout_names()
    index = names.index(packed.layout) if packed.layout in names else min(1, len(names) - 1)
    slide = doc.add_slide(index, after=at - 1)
    root = slide._element
    for c in list(root):
        root.remove(c)
    for k, v in packed.attrs.items():
        root.set(k, v)
    for el in unpack(slide.part, packed.content):
        root.append(el)
    from minioffice.modules.slides.history import forget

    forget(slide)
    if packed.size != doc.size:
        doc.scale_shapes(slide, doc.size[0] / packed.size[0], doc.size[1] / packed.size[1])
    if packed.notes:
        doc.set_notes_text(slide, packed.notes)
    return slide


__all__ = ["Packed", "PackedSlide", "next_shape_id", "pack", "pack_slide", "renumber", "unpack", "unpack_slide"]
