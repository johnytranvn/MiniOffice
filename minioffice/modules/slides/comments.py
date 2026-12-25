"""Comments on slides, stored the way PowerPoint 2010-2019 does. Newer "modern" comments are shown and kept unchanged."""
from __future__ import annotations

import datetime as _dt
from dataclasses import dataclass, field
from typing import Any

from lxml import etree
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI

from minioffice.modules.slides.oox import child, local, tag

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
P15 = "http://schemas.microsoft.com/office/powerpoint/2012/main"
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
_CT = "application/vnd.openxmlformats-officedocument.presentationml."
_EXT = "{C676402C-5697-4E1C-873F-D02D1690AC5C}"
UNIT = 6  # comment positions are in 1/576 inch, the slide in 1/96


@dataclass
class Comment:
    author_id: str
    idx: str
    author: str
    text: str
    time: str = ""
    x: float = 0
    y: float = 0
    parent: tuple[str, str] | None = None     # (author id, idx) of the comment it answers
    replies: list["Comment"] = field(default_factory=list)
    modern: bool = False

    @property
    def key(self) -> tuple[str, str]:
        return self.author_id, self.idx

    def when(self) -> str:
        try:
            return _dt.datetime.fromisoformat(self.time[:19]).strftime("%d/%m/%Y %H:%M")
        except ValueError:
            return ""


def _parse(blob: bytes) -> Any:
    return etree.fromstring(blob, etree.XMLParser(resolve_entities=False, no_network=True))


def _store(part: Any, root: Any) -> None:
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _part(owner: Any, kind: str) -> Any | None:
    for rel in owner.rels.values():
        if rel.reltype == _REL + kind and not rel.is_external:
            return rel.target_part
    return None


def authors(doc: Any) -> dict[str, str]:
    part = _part(doc.prs.part, "commentAuthors")
    return {a.get("id"): a.get("name", "") for a in _parse(part.blob)} if part is not None else {}


def _modern(slide: Any) -> list[Comment]:
    out = []
    for rel in slide.part.rels.values():
        if rel.reltype.endswith("/2018/10/relationships/comments") and not rel.is_external:
            for k, c in enumerate(x for x in _parse(rel.target_part.blob) if local(x) == "cm"):
                def text(e: Any) -> str:
                    body = next((b for b in e if local(b) == "txBody"), None)
                    return "\n".join("".join(t.text or "" for t in p.iter(tag("a:t"))) for p in body.iter(tag("a:p"))) if body is not None else ""

                m = Comment("m", str(k), "", text(c), c.get("created", ""), 8 + 26 * k, 8, modern=True)
                m.replies = [Comment("m", f"{k}.{i}", "", text(r), r.get("created", ""), modern=True) for i, r in enumerate(x for x in c.iter() if local(x) == "reply")]
                out.append(m)
    return out


def read(doc: Any, slide: Any) -> list[Comment]:
    """Threads of the slide, oldest first."""
    part = _part(slide.part, "comments")
    items: list[Comment] = []
    if part is not None:
        names = authors(doc)
        for c in _parse(part.blob):
            pos, text = child(c, "pos"), child(c, "text")
            par = next((x for x in c.iter() if local(x) == "parentCm"), None)
            items.append(Comment(c.get("authorId", "0"), c.get("idx", "0"), names.get(c.get("authorId"), ""), text.text or "" if text is not None else "", c.get("dt", ""),
                                 int(pos.get("x", 0)) / UNIT if pos is not None else 0, int(pos.get("y", 0)) / UNIT if pos is not None else 0,
                                 (par.get("authorId"), par.get("idx")) if par is not None else None))
    by = {c.key: c for c in items}
    top = []
    for c in items:
        host = by.get(c.parent) if c.parent else None
        host.replies.append(c) if host is not None and host is not c else top.append(c)
    return top + _modern(slide)


def _author(doc: Any, name: str) -> tuple[str, str]:
    """(id, next index) of the author, added when new."""
    owner = doc.prs.part
    part = _part(owner, "commentAuthors")
    if part is None:
        part = Part(PackURI("/ppt/commentAuthors.xml"), _CT + "commentAuthors+xml", owner.package, f'<p:cmAuthorLst xmlns:p="{P}"/>'.encode())
        owner.relate_to(part, _REL + "commentAuthors")
    root = _parse(part.blob)
    a = next((x for x in root if x.get("name") == name), None)
    if a is None:
        aid = str(max((int(x.get("id", 0)) for x in root), default=-1) + 1)
        a = etree.SubElement(root, f"{{{P}}}cmAuthor", id=aid, name=name, initials="".join(w[0] for w in name.split()[:2]).upper() or "M", lastIdx="0", clrIdx=str(int(aid) % 8))
    a.set("lastIdx", str(int(a.get("lastIdx", 0)) + 1))
    _store(part, root)
    return a.get("id"), a.get("lastIdx")


def add(doc: Any, slide: Any, author: str, text: str, x: float = 8, y: float = 8, parent: Comment | None = None) -> tuple[str, str]:
    aid, idx = _author(doc, author)
    part = _part(slide.part, "comments")
    if part is None:
        part = Part(slide.part.package.next_partname("/ppt/comments/comment%d.xml"), _CT + "comments+xml", slide.part.package, f'<p:cmLst xmlns:p="{P}"/>'.encode())
        slide.part.relate_to(part, _REL + "comments")
    root = _parse(part.blob)
    cm = etree.SubElement(root, f"{{{P}}}cm", authorId=aid, dt=_dt.datetime.now().isoformat(timespec="milliseconds"), idx=idx)
    etree.SubElement(cm, f"{{{P}}}pos", x=str(round(x * UNIT)), y=str(round(y * UNIT)))
    etree.SubElement(cm, f"{{{P}}}text").text = text
    ext = etree.SubElement(etree.SubElement(cm, f"{{{P}}}extLst"), f"{{{P}}}ext", uri=_EXT)
    info = etree.SubElement(ext, f"{{{P15}}}threadingInfo", nsmap={"p15": P15}, timeZoneBias="0")
    if parent is not None:
        etree.SubElement(info, f"{{{P15}}}parentCm", authorId=parent.author_id, idx=parent.idx)
    _store(part, root)
    return aid, idx


def _edit(slide: Any, op: Any) -> None:
    part = _part(slide.part, "comments")
    if part is not None:
        root = _parse(part.blob)
        for c in list(root):
            op(root, c)
        if len(root):
            _store(part, root)
        else:
            for rid, rel in list(slide.part.rels._rels.items()):
                if not rel.is_external and rel.target_part is part:
                    slide.part.rels._rels.pop(rid)


def set_text(slide: Any, key: tuple[str, str], text: str) -> None:
    def op(_root: Any, c: Any) -> None:
        if (c.get("authorId"), c.get("idx")) == key:
            child(c, "text").text = text
    _edit(slide, op)


def remove(slide: Any, comment: Comment | None) -> None:
    """Remove a comment and its answers; None removes all."""
    keys = None if comment is None else {comment.key, *(r.key for r in comment.replies)}

    def op(root: Any, c: Any) -> None:
        if keys is None or (c.get("authorId"), c.get("idx")) in keys:
            root.remove(c)
    _edit(slide, op)
