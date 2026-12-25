"""MiniPresentation document model on top of python-pptx.

python-pptx edits the package XML in place, so everything MiniPresentation does not
touch (animations, transitions, SmartArt, charts, media, masters, notes,
comments ...) is written back unchanged.
"""
from __future__ import annotations

import copy
import io
from datetime import datetime, timezone
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

from minioffice.office_compatibility.format_detector import DocFormat

from minioffice.i18n import tr

TITLE_TYPES = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.VERTICAL_TITLE}
BODY_TYPES = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.VERTICAL_BODY,
              PP_PLACEHOLDER.VERTICAL_OBJECT}

FOOTER_TYPES = {PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER, PP_PLACEHOLDER.HEADER}
P14 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"

SHAPES = {
    "rect": (MSO_SHAPE.RECTANGLE, tr('Hình chữ nhật')),
    "round": (MSO_SHAPE.ROUNDED_RECTANGLE, tr('Chữ nhật bo góc')),
    "oval": (MSO_SHAPE.OVAL, tr('Hình elip')),
    "triangle": (MSO_SHAPE.ISOSCELES_TRIANGLE, tr('Tam giác')),
    "arrow": (MSO_SHAPE.RIGHT_ARROW, tr('Mũi tên')),
    "star": (MSO_SHAPE.STAR_5_POINT, tr('Ngôi sao')),
}


class SlidesDocument:
    def __init__(self, prs, source: Path | None = None) -> None:
        self.prs = prs
        self.source = source

    # -------------------------------------------------------------- info
    @property
    def slides(self):
        return self.prs.slides

    def __len__(self) -> int:
        return len(self.prs.slides)

    @property
    def size(self) -> tuple[int, int]:
        return int(self.prs.slide_width or 9144000), int(self.prs.slide_height or 6858000)

    def layout_names(self) -> list[str]:
        return [layout.name for layout in self.prs.slide_layouts]

    # --------------------------------------------------------- structure
    def _renumber(self) -> None:
        """Give slide parts sequential, unique part names.

        python-pptx names a new slide part slide<N+1>.xml; after a slide was deleted that
        name can collide with an existing part, which would overwrite a slide on save.
        """
        from pptx.opc.packuri import PackURI

        for i, slide in enumerate(self.prs.slides, start=1):
            slide.part.partname = PackURI(f"/ppt/slides/slide{i}.xml")

    def add_slide(self, layout_index: int = 1, after: int | None = None):
        """New slide with the chosen layout, after slide number *after* (0-based; -1 = first; None = at the end)."""
        self._renumber()
        layouts = self.prs.slide_layouts
        layout = layouts[min(max(0, layout_index), len(layouts) - 1)]
        slide = self.prs.slides.add_slide(layout)
        self._unique_ids()
        last = len(self.prs.slides) - 1
        if after is not None and after + 1 < last:
            self.move_slide(last, after + 1)
        self._section_added(slide, after)
        return slide

    def _unique_ids(self) -> None:
        """Slide ids must be unique and at least 256."""
        seen: set[int] = set()
        for el in self.prs.slides._sldIdLst:
            n = int(el.get("id"))
            if n in seen or n < 256:
                n = max([255, *seen, *(int(e.get("id")) for e in self.prs.slides._sldIdLst)]) + 1
                el.set("id", str(n))
            seen.add(n)

    def delete_slide(self, index: int) -> None:
        sld_ids = self.prs.slides._sldIdLst
        el = list(sld_ids)[index]
        rid, sid = el.get(qn("r:id")), el.get("id")
        sld_ids.remove(el)
        for ref in list(self.prs._element.iter(P14 + "sldId")):
            if ref.get("id") == sid:
                ref.getparent().remove(ref)
        for ref in list(self.prs._element.iter(qn("p:sld"))):  # custom shows
            if ref.get(qn("r:id")) == rid:
                ref.getparent().remove(ref)
        self.prs.part.rels._rels.pop(rid, None)
        self._renumber()

    def move_slide(self, old: int, new: int) -> None:
        sld_ids = self.prs.slides._sldIdLst
        items = list(sld_ids)
        if not (0 <= old < len(items)) or not (0 <= new < len(items)) or old == new:
            return
        el = items[old]
        sld_ids.remove(el)
        sld_ids.insert(new, el)
        self._section_moved(el.get("id"), new)

    def duplicate_slide(self, index: int):
        """Duplicate a slide with its own copies of charts; pictures are shared."""
        from minioffice.modules.slides.transfer import pack_slide, unpack_slide

        src = self.prs.slides[index]
        new = unpack_slide(self, pack_slide(self, src), index + 1)
        if new.slide_layout is not src.slide_layout:
            self.set_layout(new, src.slide_layout, adapt=False)
        return new

    # ---------------------------------------------------------- slides
    @staticmethod
    def is_hidden(slide) -> bool:
        return slide._element.get("show") in ("0", "false")

    @staticmethod
    def set_hidden(slide, hidden: bool) -> None:
        if hidden:
            slide._element.set("show", "0")
        else:
            slide._element.attrib.pop("show", None)

    def slide_title(self, slide) -> str:
        """Its own name, else the text of its title."""
        name = slide._element.cSld.get("name") or ""
        if name:
            return name
        t = self.title_shape(slide)
        return " ".join(t.text_frame.text.split()) if t is not None and t.has_text_frame else ""

    @staticmethod
    def rename_slide(slide, name: str) -> None:
        if name.strip():
            slide._element.cSld.set("name", name.strip())
        else:
            slide._element.cSld.attrib.pop("name", None)

    def set_layout(self, slide, layout, adapt: bool = True) -> None:
        """Use another layout: filled placeholders move to the matching new ones, empty ones are replaced."""
        part = slide.part
        for rid, rel in list(part.rels.items()):
            if rel.reltype.endswith("/slideLayout"):
                part.rels._rels.pop(rid)
        part.relate_to(layout.part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout")
        if not adapt:
            return
        kind = lambda s: "title" if s.placeholder_format.type in TITLE_TYPES else (  # noqa: E731
            "body" if s.placeholder_format.type in BODY_TYPES | {PP_PLACEHOLDER.PICTURE, PP_PLACEHOLDER.CHART, PP_PLACEHOLDER.TABLE} else "other")
        free = [s for s in layout.placeholders if kind(s) != "other"]
        for shp in list(slide.placeholders):
            k = kind(shp)
            if k == "other":
                continue
            new = next((s for s in free if kind(s) == k), None)
            filled = not shp.has_text_frame or bool(shp.text_frame.text.strip())
            if new is None:
                if not filled:
                    shp._element.getparent().remove(shp._element)
                else:                       # keep the content where it was
                    box = shp.left, shp.top, shp.width, shp.height
                    if None not in box:
                        shp.left, shp.top, shp.width, shp.height = box
                continue
            free.remove(new)
            ph = shp._element.xpath(".//p:nvPr/p:ph")[0]
            src = new._element.xpath(".//p:nvPr/p:ph")[0]
            for a in list(ph.attrib):
                del ph.attrib[a]
            for a, v in src.attrib.items():
                ph.set(a, v)
            sp_pr = shp._element.find(qn("p:spPr"))
            xfrm = sp_pr.find(qn("a:xfrm")) if sp_pr is not None else None
            if xfrm is not None:
                sp_pr.remove(xfrm)
        for new in free:
            slide.shapes.clone_placeholder(new)

    def reset_slide(self, slide) -> None:
        """Placeholders go back to the place, size and text style of the layout; missing ones return."""
        for shp in slide.placeholders:
            sp_pr = shp._element.find(qn("p:spPr"))
            if sp_pr is not None and shp._element.tag == qn("p:sp"):
                for c in list(sp_pr):
                    sp_pr.remove(c)
            for r in shp._element.iter(qn("a:rPr"), qn("a:endParaRPr")):
                for a in ("sz", "b", "i", "u", "strike", "cap", "spc", "baseline"):
                    r.attrib.pop(a, None)
                for c in list(r):
                    if c.tag not in (qn("a:hlinkClick"), qn("a:extLst")):
                        r.remove(c)
            for ppr in shp._element.iter(qn("a:pPr")):
                for a in list(ppr.attrib):
                    if a != "lvl":
                        del ppr.attrib[a]
                for c in list(ppr):
                    ppr.remove(c)
        have = {s.placeholder_format.idx for s in slide.placeholders}
        for s in slide.slide_layout.placeholders:
            if s.placeholder_format.idx not in have and s.placeholder_format.type not in FOOTER_TYPES:
                slide.shapes.clone_placeholder(s)

    # -------------------------------------------------------- sections
    def sections(self) -> list[tuple[str, list[int]]]:
        """(name, slide indexes) of every section; empty when the presentation has none."""
        order = {el.get("id"): i for i, el in enumerate(self.prs.slides._sldIdLst)}
        return [(s.get("name", ""), [order[r.get("id")] for r in s.iter(P14 + "sldId") if r.get("id") in order])
                for s in self.prs._element.iter(P14 + "section")]

    def set_sections(self, items: list[tuple[str, int]]) -> None:
        """Sections given as (name, index of the first slide), in order."""
        import uuid

        root = self.prs._element
        for ext in root.xpath("p:extLst/p:ext"):
            if ext.find(P14 + "sectionLst") is not None:
                ext.getparent().remove(ext)
        ids = [el.get("id") for el in self.prs.slides._sldIdLst]
        if not items or not ids:
            for e in root.xpath("p:extLst[not(*)]"):
                root.remove(e)
            return
        items = sorted(items, key=lambda x: x[1])
        if items[0][1] > 0:
            items.insert(0, (tr("Phần mặc định"), 0))
        ext_lst = root.find(qn("p:extLst"))
        if ext_lst is None:
            ext_lst = etree.SubElement(root, qn("p:extLst"))
        ext = etree.Element(qn("p:ext"), uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}")
        ext_lst.insert(0, ext)
        lst = etree.SubElement(ext, P14 + "sectionLst", nsmap={"p14": P14[1:-1]})
        for k, (name, first) in enumerate(items):
            end = items[k + 1][1] if k + 1 < len(items) else len(ids)
            s = etree.SubElement(lst, P14 + "section", name=name, id="{" + str(uuid.uuid4()).upper() + "}")
            sl = etree.SubElement(s, P14 + "sldIdLst")
            for sid in ids[first:end]:
                etree.SubElement(sl, P14 + "sldId", id=sid)

    def _section_added(self, slide, after: int | None) -> None:
        got = [s for s in self.prs._element.iter(P14 + "section")]
        if not got:
            return
        ids = [el.get("id") for el in self.prs.slides._sldIdLst]
        listed = {r.get("id") for r in self.prs._element.iter(P14 + "sldId")}
        for i, sid in enumerate(ids):
            if sid not in listed:
                self._put_in_section(sid, ids[i - 1] if i else None)

    def _put_in_section(self, sid: str, prev: str | None) -> None:
        new = etree.Element(P14 + "sldId", id=sid)
        for r in list(self.prs._element.iter(P14 + "sldId")):
            if r.get("id") == prev:
                r.addnext(new)
                return
        first = next(iter(self.prs._element.iter(P14 + "sldIdLst")), None)
        if first is not None:
            first.insert(0, new)

    def _section_moved(self, sid: str, new: int) -> None:
        refs = [r for r in self.prs._element.iter(P14 + "sldId") if r.get("id") == sid]
        if not refs:
            return
        refs[0].getparent().remove(refs[0])
        ids = [el.get("id") for el in self.prs.slides._sldIdLst]
        self._put_in_section(sid, ids[new - 1] if new else None)

    # ------------------------------------------------------------ size
    def scale_shapes(self, owner, fx: float, fy: float) -> None:
        """Stretch the positions of the top-level objects of a slide, layout or master (text size follows the smaller factor)."""
        from minioffice.modules.slides.oox import tag

        k = min(fx, fy)
        for shp in owner.shapes:
            for xf in [x for x in shp._element.iter(qn("a:xfrm"), qn("p:xfrm")) if _top_xfrm(shp._element, x)]:
                off, ext = xf.find(qn("a:off")), xf.find(qn("a:ext"))
                if off is None or ext is None:
                    continue
                x, y, w, h = int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy"))
                keep = shp._element.tag == qn("p:pic")
                nw, nh = (w * k, h * k) if keep else (w * fx, h * fy)
                off.set("x", str(round(x * fx + (w * fx - nw) / 2)))
                off.set("y", str(round(y * fy + (h * fy - nh) / 2)))
                ext.set("cx", str(round(nw)))
                ext.set("cy", str(round(nh)))
            for g in shp._element.iter(tag("a:gridCol")):
                g.set("w", str(round(int(g.get("w")) * fx)))
            for t in shp._element.iter(tag("a:tr")):
                t.set("h", str(round(int(t.get("h")) * fy)))
            if abs(k - 1) > 0.01:
                for r in shp._element.iter(qn("a:rPr"), qn("a:defRPr"), qn("a:endParaRPr")):
                    if r.get("sz"):
                        r.set("sz", str(max(100, round(int(r.get("sz")) * k / 100) * 100)))

    def set_size(self, width: int, height: int, scale: bool = True) -> None:
        old = self.size
        if (width, height) == old:
            return
        self.prs.slide_width, self.prs.slide_height = Emu(width), Emu(height)
        el = self.prs._element.find(qn("p:sldSz"))
        if el is not None:
            el.attrib.pop("type", None)
        fx, fy = width / old[0], height / old[1]
        for m in self.prs.slide_masters:
            for owner in (m, *m.slide_layouts):
                self.scale_shapes(owner, fx, fy)
        if scale:
            for s in self.prs.slides:
                self.scale_shapes(s, fx, fy)

    # ------------------------------------------------------------ shapes
    @staticmethod
    def title_shape(slide):
        for shp in slide.placeholders:
            if shp.placeholder_format.type in TITLE_TYPES:
                return shp
        return None

    @staticmethod
    def body_shape(slide):
        for shp in slide.placeholders:
            if shp.placeholder_format.type in BODY_TYPES and shp.has_text_frame:
                return shp
        return None

    def add_picture(self, slide, path: str | Path | io.BytesIO):
        w, h = self.size
        pic = slide.shapes.add_picture(str(path) if isinstance(path, (str, Path)) else path, Emu(0), Emu(0))
        max_w, max_h = int(w * 0.6), int(h * 0.6)
        if pic.width > max_w or pic.height > max_h:
            ratio = min(max_w / pic.width, max_h / pic.height)
            pic.width = int(pic.width * ratio)
            pic.height = int(pic.height * ratio)
        pic.left = int((w - pic.width) / 2)
        pic.top = int((h - pic.height) / 2)
        return pic

    def add_shape(self, slide, kind: str, text: str = ""):
        w, h = self.size
        auto, _label = SHAPES.get(kind, SHAPES["rect"])
        shp = slide.shapes.add_shape(auto, int(w * 0.35), int(h * 0.38), int(w * 0.3), int(h * 0.24))
        shp.fill.solid()
        shp.fill.fore_color.rgb = RGBColor(0x2F, 0x6F, 0xED)
        shp.line.color.rgb = RGBColor(0x1B, 0x2A, 0x4A)
        if text:
            shp.text_frame.text = text
        return shp

    def add_textbox(self, slide, text: str = tr('Nhập văn bản')):
        w, h = self.size
        tb = slide.shapes.add_textbox(int(w * 0.1), int(h * 0.42), int(w * 0.8), int(h * 0.15))
        tb.text_frame.word_wrap = True
        tb.text_frame.text = text
        for p in tb.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(24)
        return tb

    @staticmethod
    def delete_shape(shape) -> None:
        el = shape._element
        el.getparent().remove(el)

    # -------------------------------------------------------------- text
    @staticmethod
    def shape_text(shape) -> str:
        """Text of a shape, one paragraph per line, leading tabs = indent level."""
        if not getattr(shape, "has_text_frame", False) or not shape.has_text_frame:
            return ""
        lines = []
        for p in shape.text_frame.paragraphs:
            lines.append("\t" * (p.level or 0) + "".join(r.text for r in p.runs).replace("\v", " "))
        return "\n".join(lines)

    @staticmethod
    def set_shape_text(shape, text: str) -> None:
        """Update text paragraph by paragraph, keeping run/paragraph formatting where possible."""
        tf = shape.text_frame
        lines = text.split("\n")
        paras = list(tf.paragraphs)
        for i, line in enumerate(lines):
            level = len(line) - len(line.lstrip("\t"))
            content = line.lstrip("\t")
            if i < len(paras):
                p = paras[i]
            else:
                template = paras[-1]._p if paras else None
                new_p = copy.deepcopy(template) if template is not None else None
                if new_p is not None:
                    tf._txBody.append(new_p)
                    p = tf.paragraphs[-1]
                else:
                    p = tf.add_paragraph()
                paras = list(tf.paragraphs)
            current = "".join(r.text for r in p.runs)
            if current != content or i >= len(paras):
                runs = list(p.runs)
                if runs:
                    runs[0].text = content
                    for r in runs[1:]:
                        r._r.getparent().remove(r._r)
                else:
                    r = p.add_run()
                    r.text = content
                for br in p._p.findall(qn("a:br")):
                    p._p.remove(br)
            if (p.level or 0) != min(level, 8):
                p.level = min(level, 8)
        for extra in list(tf.paragraphs)[len(lines):]:
            extra._p.getparent().remove(extra._p)

    @staticmethod
    def notes_text(slide) -> str:
        if not slide.has_notes_slide:
            return ""
        tf = slide.notes_slide.notes_text_frame
        return tf.text if tf is not None else ""

    @staticmethod
    def set_notes_text(slide, text: str) -> None:
        if not text and not slide.has_notes_slide:
            return
        tf = slide.notes_slide.notes_text_frame
        if tf is not None:
            tf.text = text

    def all_text(self, limit: int = 100_000) -> str:
        out = []
        for i, slide in enumerate(self.prs.slides, 1):
            parts = [f"[Slide {i}]"]
            for shp in slide.shapes:
                t = self.shape_text(shp)
                if t.strip():
                    parts.append(t.replace("\t", "  "))
            out.append("\n".join(parts))
            if sum(len(x) for x in out) > limit:
                break
        return "\n\n".join(out)

    def add_outline(self, outline: list[tuple[str, list[str]]]) -> int:
        n = 0
        for title, bullets in outline:
            slide = self.add_slide(1)
            t = self.title_shape(slide)
            if t is not None:
                t.text_frame.text = title
            b = self.body_shape(slide)
            if b is not None and bullets:
                b.text_frame.text = bullets[0]
                for bullet in bullets[1:]:
                    b.text_frame.add_paragraph().text = bullet
            n += 1
        return n


def _top_xfrm(shape_el, xf) -> bool:
    """True for the frame of the shape itself, not of a shape inside a group."""
    up = xf.getparent()
    return up is shape_el or up.getparent() is shape_el


def _widen_to_16_9(prs) -> None:
    old_w = prs.slide_width
    new_w = 12192000
    f = new_w / old_w
    prs.slide_width = new_w
    roots = [prs.slide_master] + list(prs.slide_layouts)
    for root in roots:
        for shp in root.shapes:
            pr = shp._element.find(qn("p:spPr"))
            if pr is None or pr.find(qn("a:xfrm")) is None:
                continue        # placed by the master; setting two of the four values would give it no height
            shp.left, shp.width = int(shp.left * f), int(shp.width * f)


def _repair_flat_placeholders(prs) -> None:
    """Presentations made by MiniOffice before 1.11 have layout placeholders without height; let the master place them again."""
    for layout in prs.slide_layouts:
        for shp in layout.placeholders:
            pr = shp._element.find(qn("p:spPr"))
            xf = pr.find(qn("a:xfrm")) if pr is not None else None
            ext, off = (xf.find(qn("a:ext")), xf.find(qn("a:off"))) if xf is not None else (None, None)
            if ext is not None and off is not None and ext.get("cy") == "0" and off.get("y") == "0":
                pr.remove(xf)


def new_presentation() -> SlidesDocument:
    prs = Presentation()
    p = prs.core_properties      # the template of python-pptx names its own author
    p.author = p.last_modified_by = p.title = ""
    p.created = p.modified = datetime.now(timezone.utc).replace(tzinfo=None)
    p.revision = 1
    _widen_to_16_9(prs)
    doc = SlidesDocument(prs)
    slide = doc.add_slide(0)
    t = doc.title_shape(slide)
    if t is not None:
        t.text_frame.text = ""
    return doc


def load(path: Path) -> SlidesDocument:
    prs = Presentation(str(path))
    _repair_flat_placeholders(prs)
    return SlidesDocument(prs, path)


def save(doc: SlidesDocument, path: Path, fmt: DocFormat) -> list[str]:
    if fmt != DocFormat.PPTX:
        raise ValueError(tr('Định dạng {value} không được lưu trực tiếp', value=fmt.value))
    doc.prs.save(str(path))
    return []


__all__ = ["SlidesDocument", "load", "save", "new_presentation", "SHAPES", "etree"]
