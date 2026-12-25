"""Undo and redo for presentations.

python-pptx edits the XML of the file in place, so one undo step stores the XML (and the relationships) of the parts it
changed, before and after. A step looks at the parts of the current slide and the presentation itself; ``whole=True``
also covers every slide, layout, master and theme (themes, slide size, replace all...).
"""
from __future__ import annotations

from contextlib import contextmanager
from typing import Any, Iterator

from pptx.opc.package import XmlPart
from pptx.oxml import parse_xml
from pptx.util import lazyproperty
from PySide6.QtGui import QUndoCommand

# relationships that are not part of "this slide": shared or never edited through a slide step
_STOP = ("/slideLayout", "/slideMaster", "/notesMaster", "/slide", "/image", "/theme", "/handoutMaster", "/video", "/audio", "/media",
         "/tableStyles", "/viewProps", "/font", "/customXml")
_OWNED = ("/image", "/chart", "/hyperlink", "/video", "/audio", "/media", "/oleObject", "/package", "/chartEx")


def _kind(reltype: str) -> str:
    return "/" + reltype.rsplit("/", 1)[-1]


def closure(part: Any, out: dict[int, Any] | None = None, stop: tuple[str, ...] = _STOP) -> dict[int, Any]:
    """*part* and the parts that belong to it (charts and their data, notes, comments)."""
    out = {} if out is None else out
    if id(part) in out:
        return out
    out[id(part)] = part
    for rel in list(part.rels.values()):
        if not rel.is_external and _kind(rel.reltype) not in stop:
            closure(rel.target_part, out, stop)
    return out


def slide_scope(doc: Any, slide: Any | None) -> list[Any]:
    parts = {id(doc.prs.part): doc.prs.part}
    for rel in doc.prs.part.rels.values():
        if _kind(rel.reltype) in ("/commentAuthors", "/presProps"):
            parts[id(rel.target_part)] = rel.target_part
    if slide is not None:
        closure(slide.part, parts)
    return list(parts.values())


def whole_scope(doc: Any) -> list[Any]:
    parts = {id(p): p for p in slide_scope(doc, None)}
    for s in doc.prs.slides:
        closure(s.part, parts)
    for m in doc.prs.slide_masters:
        parts[id(m.part)] = m.part
        for rel in m.part.rels.values():
            if _kind(rel.reltype) in ("/slideLayout", "/theme"):
                parts[id(rel.target_part)] = rel.target_part
    return list(parts.values())


def _state(part: Any) -> tuple[bytes, dict]:
    return part.blob, dict(part.rels._rels)


def _same(a: tuple[bytes, dict], b: tuple[bytes, dict]) -> bool:
    return a[0] == b[0] and a[1].keys() == b[1].keys() and all(a[1][k] is b[1][k] for k in a[1])


def forget(obj: Any) -> None:
    """Drop values python-pptx has cached on *obj*: they point into the XML that was replaced."""
    for cls in type(obj).__mro__:
        for name, v in vars(cls).items():
            if isinstance(v, lazyproperty) and name not in ("rels", "_rels", "package", "content_type"):
                obj.__dict__.pop(name, None)


def restore(doc: Any, part: Any, state: tuple[bytes, dict]) -> None:
    blob, rels = state
    if isinstance(part, XmlPart):
        if part.blob != blob:
            root, new = part._element, parse_xml(blob)
            for k in list(root.attrib):
                del root.attrib[k]
            for k, v in new.attrib.items():
                root.set(k, v)
            root.text = new.text
            root[:] = list(new)
    else:
        part._blob = blob
    part.rels._rels.clear()
    part.rels._rels.update(rels)
    proxies = [part.__dict__.get(n) for n in ("slide", "slide_layout", "slide_master", "notes_slide", "chart")]
    if part is doc.prs.part:
        proxies.append(doc.prs)
    for x in proxies:
        if x is not None:
            forget(x)
    if part is not doc.prs.part:
        forget_part(part)


def forget_part(part: Any) -> None:
    keep = {n: part.__dict__.get(n) for n in ("slide", "slide_layout", "slide_master")}
    forget(part)
    part.__dict__.update({k: v for k, v in keep.items() if v is not None})  # slides keep their identity


class SnapshotCommand(QUndoCommand):
    def __init__(self, tab: Any, text: str, before: dict, after: dict, where: tuple, merge: str = "") -> None:
        super().__init__(text)
        self.tab, self.before, self.after, self.merge = tab, before, after, merge
        self.where = where            # ((slide index, selected ids) before, (…) after)
        self._first = True

    def _apply(self, states: dict, where: tuple) -> None:
        for part, st in states.values():
            restore(self.tab.doc, part, st)
        self.tab.after_restore(*where)

    def undo(self) -> None:
        self._apply(self.before, self.where[0])

    def redo(self) -> None:
        if self._first:  # the change has just been made
            self._first = False
            return
        self._apply(self.after, self.where[1])

    def id(self) -> int:
        return 77 if self.merge else -1

    def mergeWith(self, other: Any) -> bool:  # noqa: N802 - Qt API
        if not isinstance(other, SnapshotCommand) or other.merge != self.merge or not self.merge:
            return False
        for k, v in other.before.items():
            self.before.setdefault(k, v)
        self.after.update(other.after)
        self.where = (self.where[0], other.where[1])
        return True


def clean_rels(part: Any) -> None:
    """Drop pictures, charts and links the XML of a slide no longer mentions."""
    text = part.blob.decode("utf-8", "replace")
    for rid, rel in list(part.rels._rels.items()):
        if _kind(rel.reltype) in _OWNED and f'"{rid}"' not in text:
            part.rels._rels.pop(rid)


@contextmanager
def step(tab: Any, text: str, whole: bool = False, merge: str = "", slides: list[Any] | None = None) -> Iterator[None]:
    """Everything done inside becomes one undo step (nothing is recorded when nothing changed)."""
    if getattr(tab, "_in_step", False):  # part of a larger step
        yield
        return
    doc, slide = tab.doc, tab.current_slide()

    def scope() -> list[Any]:
        if whole:
            return whole_scope(doc)
        parts = {id(p): p for p in slide_scope(doc, tab.current_slide() if slide is None else slide)}
        for s in slides or []:
            closure(s.part, parts)
        return list(parts.values())

    before = {id(p): (p, _state(p)) for p in scope()}
    place = tab.place()
    tab._in_step = True
    try:
        yield
    except BaseException:
        for p, st in before.values():
            restore(doc, p, st)
        tab._in_step = False
        tab.after_restore(*place)
        raise
    finally:
        tab._in_step = False
    if slide is not None and slide.part.package is not None:
        clean_rels(slide.part)
    after = {}
    for p in {id(x): x for x in [*scope(), *(v[0] for v in before.values())]}.values():
        st = _state(p)
        old = before.get(id(p))
        if old is not None and not _same(old[1], st):
            after[id(p)] = (p, st)
    if not after:
        return
    tab.undo.push(SnapshotCommand(tab, text, {k: before[k] for k in after}, after, (place, tab.place()), merge))
