"""QTextDocument -> DOCX exporter for MiniWriter.

When the document came from a DOCX file, that file is used as the template:
its body is replaced while styles, numbering, headers/footers, section setup
and all package parts are kept. Preserved objects and original paragraph/run/
table properties from the DocxSession are written back verbatim.
"""
from __future__ import annotations

import copy
import io
import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX, WD_LINE_SPACING
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Pt, RGBColor, Twips
from docx.text.paragraph import Paragraph
from PySide6.QtCore import QBuffer, QByteArray, QIODevice, Qt, QUrl
from PySide6.QtGui import (
    QColor,
    QFont,
    QImage,
    QTextBlock,
    QTextBlockFormat,
    QTextCharFormat,
    QTextDocument,
    QTextFormat,
    QTextFrame,
    QTextLength,
    QTextListFormat,
    QTextOption,
    QTextTable,
    QTextTableFormat,
)

from minioffice.core.logger import get_logger
from minioffice.modules.writer.docx_reader import HIGHLIGHT, PROP_SPACER
from minioffice.modules.writer.tables import PROP_TBL_EDITED
from minioffice.modules.writer import columns as co
from minioffice.modules.writer.hyphenation import PROP_AUTO_HYPH, SHY
from minioffice.modules.writer.line_numbers import PROP_NO_LN
from minioffice.modules.writer.docx_session import (
    HF_TOKEN_RE,
    hf_resolve,
    EMU_PER_PX,
    PROP_COMMENT,
    PROP_HR,
    PROP_NUM,
    PROP_PPR,
    PROP_TOC,
    PROP_RPR,
    PROP_STYLE,
    PROP_TBL,
    DocxSession,
)

from minioffice.i18n import tr

log = get_logger("writer.docx_writer")

_ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff\ufffc]")
NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"

_HL_INDEX = {
    "#FFFF00": WD_COLOR_INDEX.YELLOW, "#00FF00": WD_COLOR_INDEX.BRIGHT_GREEN, "#00FFFF": WD_COLOR_INDEX.TURQUOISE,
    "#FF00FF": WD_COLOR_INDEX.PINK, "#0000FF": WD_COLOR_INDEX.BLUE, "#FF0000": WD_COLOR_INDEX.RED,
    "#000080": WD_COLOR_INDEX.DARK_BLUE, "#008080": WD_COLOR_INDEX.TEAL, "#008000": WD_COLOR_INDEX.GREEN,
    "#800080": WD_COLOR_INDEX.VIOLET, "#800000": WD_COLOR_INDEX.DARK_RED, "#808000": WD_COLOR_INDEX.DARK_YELLOW,
    "#808080": WD_COLOR_INDEX.GRAY_50, "#C0C0C0": WD_COLOR_INDEX.GRAY_25, "#000000": WD_COLOR_INDEX.BLACK,
    "#FFFFFF": WD_COLOR_INDEX.WHITE,
}
assert set(_HL_INDEX) == {v.upper() for v in HIGHLIGHT.values()}

_LIST_NUMFMT = {
    QTextListFormat.Style.ListDecimal: ("decimal", "%{n}."),
    QTextListFormat.Style.ListLowerAlpha: ("lowerLetter", "%{n}."),
    QTextListFormat.Style.ListUpperAlpha: ("upperLetter", "%{n}."),
    QTextListFormat.Style.ListLowerRoman: ("lowerRoman", "%{n}."),
    QTextListFormat.Style.ListUpperRoman: ("upperRoman", "%{n}."),
    QTextListFormat.Style.ListDisc: ("bullet", "•"),
    QTextListFormat.Style.ListCircle: ("bullet", "o"),
    QTextListFormat.Style.ListSquare: ("bullet", "▪"),
}
_TCPR_KEEP = ("tcBorders", "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark")


# pPr children that must follow w:shd (schema order)
_PPR_AFTER_SHD = (
    "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap", "w:overflowPunct", "w:topLinePunct",
    "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind",
    "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment",
    "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange",
)


def _clean(text: str) -> str:
    return _ILLEGAL_XML.sub("", text)


# w:settings children that come after w:autoHyphenation (schema order)
_SETTINGS_AFTER_HYPH = (
    "w:consecutiveHyphenLimit", "w:hyphenationZone", "w:doNotHyphenateCaps", "w:showEnvelope", "w:summaryLength",
    "w:clickAndTypeStyle", "w:defaultTableStyle", "w:evenAndOddHeaders", "w:bookFoldRevPrinting", "w:bookFoldPrinting",
    "w:bookFoldPrintingSheets", "w:drawingGridHorizontalSpacing", "w:drawingGridVerticalSpacing",
    "w:displayHorizontalDrawingGridEvery", "w:displayVerticalDrawingGridEvery", "w:doNotUseMarginsForDrawingGridOrigin",
    "w:drawingGridHorizontalOrigin", "w:drawingGridVerticalOrigin", "w:doNotShadeFormData", "w:noPunctuationKerning",
    "w:characterSpacingControl", "w:printTwoOnOne", "w:strictFirstAndLastChars", "w:noLineBreaksAfter",
    "w:noLineBreaksBefore", "w:savePreviewPicture", "w:doNotValidateAgainstSchema", "w:saveInvalidXml",
    "w:ignoreMixedContent", "w:alwaysShowPlaceholderText", "w:doNotDemarcateInvalidXml", "w:saveXmlDataOnly",
    "w:useXSLTWhenSaving", "w:saveThroughXslt", "w:showXMLTags", "w:alwaysMergeEmptyNamespace", "w:updateFields",
    "w:hdrShapeDefaults", "w:footnotePr", "w:endnotePr", "w:compat", "w:docVars", "w:rsids", "m:mathPr",
    "w:attachedSchema", "w:themeFontLang", "w:clrSchemeMapping", "w:doNotIncludeSubdocsInStats",
    "w:doNotAutoCompressPictures", "w:forceUpgrade", "w:captions", "w:readModeInkLockDown", "w:smartTagType",
    "sl:schemaLibrary", "w:shapeDefaults", "w:doNotEmbedSmartTags", "w:decimalSymbol", "w:listSeparator",
)


def _insert_before(parent, el, tags) -> None:
    """Insert *el* into *parent* before the first child whose tag is in *tags* (else append)."""
    names = set()
    for t in tags:
        prefix, _, local = t.partition(":")
        try:
            names.add(qn(t))
        except KeyError:
            names.add(local)
    for child in parent:
        if isinstance(child.tag, str) and (child.tag in names or child.tag.split("}")[-1] in
                                           {t.split(":")[1] for t in tags if t.startswith(("m:", "sl:"))}):
            child.addprevious(el)
            return
    parent.append(el)


def _soft_hyphen_text(run, text: str) -> None:
    """Write *text* in *run* with its optional hyphens as w:softHyphen (as Word does)."""
    run.text = ""
    r = run._r
    for i, part in enumerate(text.split(SHY)):
        if i:
            r.append(OxmlElement("w:softHyphen"))
        if part:
            tmp = OxmlElement("w:r")
            from docx.text.run import Run

            Run(tmp, run._parent).text = part
            for child in list(tmp):
                if child.tag != qn("w:rPr"):
                    r.append(child)


def _px_to_pt(px: float) -> Pt:
    return Pt(round(px * 72 / 96, 1))


def _image_png_bytes(img: QImage) -> bytes:
    ba = QByteArray()
    buf = QBuffer(ba)
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    img.save(buf, "PNG")
    buf.close()
    return bytes(ba)


class _Container:
    """Adapter over the document body or a table cell."""

    def __init__(self, writer: "DocxWriter", body=None, cell=None) -> None:
        self.w = writer
        self.body = body
        self.cell = cell
        self._first_used = False

    def add_p(self) -> Paragraph:
        if self.cell is not None:
            if not self._first_used:
                self._first_used = True
                return self.cell.paragraphs[0]
            return self.cell.add_paragraph()
        return self.w.doc.add_paragraph()

    def add_raw(self, el) -> None:
        if self.cell is not None:
            if not self._first_used:
                # A cell must keep at least one paragraph; insert before the placeholder paragraph.
                self.cell.paragraphs[0]._p.addprevious(el)
            else:
                self.cell._tc.append(el)
            return
        body = self.w.doc.element.body
        sect = body.find(qn("w:sectPr"))
        if sect is not None:
            sect.addprevious(el)
        else:
            body.append(el)

    def add_table(self, rows: int, cols: int):
        if self.cell is not None:
            if not self._first_used:
                # Table before any paragraph: put it ahead of the cell's initial paragraph.
                table = self.cell.add_table(rows, cols)
                tc = self.cell._tc
                trailing = tc[-1]
                tc.remove(trailing)  # extra paragraph added by python-docx
                self.cell.paragraphs[0]._p.addprevious(table._tbl)
                return table
            table = self.cell.add_table(rows, cols)
            tc = self.cell._tc
            if tc[-1].tag == qn("w:p") and not len(tc[-1]):
                tc.remove(tc[-1])
            return table
        return self.w.doc.add_table(rows, cols)


class DocxWriter:
    _text_width_px = 600.0
    def __init__(self, qdoc: QTextDocument, session: DocxSession | None) -> None:
        self.qdoc = qdoc
        self.session = session or DocxSession()
        tpl = self.session.template
        if tpl is not None and Path(tpl).exists():
            self.doc = Document(str(tpl))
        else:
            self.doc = Document()
        body = self.doc.element.body
        for child in list(body):
            if child.tag != qn("w:sectPr"):
                body.remove(child)
        st = self.doc.styles.element
        self.style_ids = {s.get(qn("w:styleId")): s for s in st.findall(qn("w:style"))}
        self.heading_style: dict[int, str] = {}
        self.default_pstyle = None
        for sid, s in self.style_ids.items():
            name_el = s.find(qn("w:name"))
            name = (name_el.get(qn("w:val")) if name_el is not None else "").lower()
            if name.startswith("heading ") and name[8:].isdigit():
                self.heading_style.setdefault(int(name[8:]), sid)
            if s.get(qn("w:type")) == "paragraph" and s.get(qn("w:default")) in ("1", "true"):
                self.default_pstyle = sid
        try:
            self.numbering = self.doc.part.numbering_part.element
        except Exception:  # noqa: BLE001
            self.numbering = None
        self.existing_nums = set()
        if self.numbering is not None:
            self.existing_nums = {n.get(qn("w:numId")) for n in self.numbering.findall(qn("w:num"))}
        self.new_lists: dict[int, str] = {}
        self.used_ppr: set[int] = set()
        self.warnings: list[str] = []
        self.comment_runs: dict[int, list] = {}  # comment id -> [first run, last run]
        self.float_map: dict[int, list] = {}      # block number -> [(z, FloatObject)]
        for z, f in enumerate(self.session.floats):
            try:
                if f.anchor.document() is not qdoc:
                    continue
                self.float_map.setdefault(f.anchor.blockNumber(), []).append((z, f))
            except (AttributeError, RuntimeError):
                continue
        self.last_para = None
        self.col_sections = 0

    # ------------------------------------------------------------ public
    def write(self, path: str | Path) -> None:
        self._frame(self.qdoc.rootFrame().begin(), _Container(self, body=self.doc.element.body))
        if self.float_map:  # objects anchored on paragraphs that are not written as paragraphs
            para = self.last_para
            if para is None:
                para = _Container(self, body=self.doc.element.body).add_p()
            for items in self.float_map.values():
                for z, f in items:
                    self._float(para, f, z)
            self.float_map.clear()
        if self.col_sections or self.session.col_body_reset:
            body_sect = self._body_sect()
            self._set_cols(body_sect, None)
            if self.col_sections:
                self._set_type(body_sect, "continuous")
        self._page_setup()
        self._line_numbers_and_hyphenation()
        self._comments()
        self._core_and_protection()
        self.doc.save(str(path))

    def _core_and_protection(self) -> None:
        s = self.session
        if s.core_changed:
            cp = self.doc.core_properties
            for key in ("title", "author", "subject", "keywords", "comments"):
                if key in s.core:
                    setattr(cp, key, _clean(s.core[key])[:255])
        if s.restrict_changed:
            settings = self.doc.settings.element
            for old in settings.findall(qn("w:documentProtection")):
                settings.remove(old)
            if s.restrict_editing:
                prot = OxmlElement("w:documentProtection")
                prot.set(qn("w:edit"), "readOnly")
                prot.set(qn("w:enforcement"), "1")
                # schema order: documentProtection follows these elements (CT_Settings sequence)
                before = ["writeProtection", "view", "zoom", "removePersonalInformation", "removeDateAndTime",
                          "doNotDisplayPageBoundaries", "displayBackgroundShape", "printPostScriptOverText",
                          "printFractionalCharacterWidth", "printFormsData", "embedTrueTypeFonts", "embedSystemFonts",
                          "saveSubsetFonts", "saveFormsData", "mirrorMargins", "alignBordersAndEdges",
                          "bordersDoNotSurroundHeader", "bordersDoNotSurroundFooter", "gutterAtTop",
                          "hideSpellingErrors", "hideGrammaticalErrors", "activeWritingStyle", "proofState",
                          "formsDesign", "attachedTemplate", "linkStyles", "stylePaneFormatFilter",
                          "stylePaneSortMethod", "documentType", "mailMerge", "revisionView", "trackRevisions",
                          "doNotTrackMoves", "doNotTrackFormatting"]
                last = None
                for child in settings:
                    if isinstance(child.tag, str) and child.tag.startswith(qn("w:x")[:-1]) \
                            and child.tag.split("}")[1] in before:
                        last = child
                if last is not None:
                    last.addnext(prot)
                else:
                    settings.insert(0, prot)

    # ----------------------------------------------------------- comments
    def _comments(self) -> None:
        """Write the comments anchored in the text (old ones in the template are replaced)."""
        import datetime as _dt

        has_part = any(rel.reltype == RT.COMMENTS for rel in self.doc.part.rels.values())
        if has_part:
            el = self.doc.comments._comments_elm
            for old in list(el):
                el.remove(old)
        for cid, runs in self.comment_runs.items():
            c = self.session.comments.get(cid)
            if c is None:
                continue
            new = self.doc.add_comment(runs, text=_clean(c.text), author=c.author or "MiniOffice",
                                       initials=c.initials or None)
            if c.date:
                try:
                    new._comment_elm.date = _dt.datetime.fromisoformat(c.date.replace("Z", "+00:00"))
                except ValueError:
                    pass

    # --------------------------------------------------------- page setup
    def _page_setup(self) -> None:
        from docx.enum.section import WD_ORIENT
        from docx.shared import Mm

        page = self.session.page
        sections = list(self.doc.sections)
        if page.changed or self.session.template is None:
            for sec in sections:
                sec.page_width = Mm(page.width_mm)
                sec.page_height = Mm(page.height_mm)
                sec.orientation = WD_ORIENT.LANDSCAPE if page.landscape else WD_ORIENT.PORTRAIT
                sec.top_margin, sec.bottom_margin = Mm(page.top_mm), Mm(page.bottom_mm)
                sec.left_margin, sec.right_margin = Mm(page.left_mm), Mm(page.right_mm)
        if page.color_changed:
            root = self.doc.element
            for old in root.findall(qn("w:background")):
                root.remove(old)
            settings = self.doc.settings.element
            for old in settings.findall(qn("w:displayBackgroundShape")):
                settings.remove(old)
            if page.color:
                bg = OxmlElement("w:background")
                bg.set(qn("w:color"), page.color.lstrip("#").upper())
                root.insert(0, bg)
                # Word only shows the page colour when this setting is on; it goes right
                # after w:view/w:zoom/w:removePersonalInformation/w:removeDateAndTime.
                flag = OxmlElement("w:displayBackgroundShape")
                anchor = None
                for tag in ("w:removeDateAndTime", "w:removePersonalInformation", "w:zoom", "w:view",
                            "w:writeProtection"):
                    anchor = settings.find(qn(tag))
                    if anchor is not None:
                        break
                if anchor is not None:
                    anchor.addnext(flag)
                else:
                    settings.insert(0, flag)
        if page.hf_changed and page.header_editable and sections:
            place = page.page_number_place()
            self.doc.settings.odd_and_even_pages_header_footer = bool(page.even_odd)
            for i, sec in enumerate(sections):
                sec.header_distance, sec.footer_distance = Mm(page.header_mm), Mm(page.footer_mm)
                if i and sec.header.is_linked_to_previous and sec.footer.is_linked_to_previous:
                    continue
                sec.different_first_page_header_footer = bool(page.title_pg)
                variants = [(sec.header, sec.footer, "")]
                if page.title_pg and i == 0:
                    variants.append((sec.first_page_header, sec.first_page_footer, "first_"))
                if page.even_odd:
                    variants.append((sec.even_page_header, sec.even_page_footer, "even_"))
                for head, foot, prefix in variants:
                    self._fill_hf(head, getattr(page, f"{prefix}header_text"),
                                  place[1] if place and place[0] == "header" else "none", "Header")
                    self._fill_hf(foot, getattr(page, f"{prefix}footer_text"),
                                  place[1] if place and place[0] == "footer" else "none", "Footer")

    def _line_numbers_and_hyphenation(self) -> None:
        page = self.session.page
        if page.ln_changed or (self.session.template is None and page.ln_mode != "none"):
            for sec in self.doc.sections:
                sect = sec._sectPr
                for old in sect.findall(qn("w:lnNumType")):
                    sect.remove(old)
                if page.ln_mode == "none":
                    continue
                ln = OxmlElement("w:lnNumType")
                ln.set(qn("w:countBy"), str(max(1, page.ln_count_by)))
                if page.ln_start != 1:
                    ln.set(qn("w:start"), str(max(0, page.ln_start - 1)))
                if page.ln_distance_mm > 0:
                    ln.set(qn("w:distance"), str(round(page.ln_distance_mm / 25.4 * 1440)))
                ln.set(qn("w:restart"), {"continuous": "continuous", "section": "newSection"}.get(page.ln_mode,
                                                                                                 "newPage"))
                idx = self._SECT_AFTER_TYPE.index("w:lnNumType")
                _insert_before(sect, ln, self._SECT_AFTER_TYPE[idx + 1:])
        s = self.session
        if s.hyph_changed or (s.template is None and s.hyph_auto):
            st = self.doc.settings.element
            for tag in ("w:autoHyphenation", "w:doNotHyphenateCaps"):
                for old in st.findall(qn(tag)):
                    st.remove(old)
            if s.hyph_auto:
                el = OxmlElement("w:autoHyphenation")
                _insert_before(st, el, _SETTINGS_AFTER_HYPH)
            if not s.hyph_caps:
                el = OxmlElement("w:doNotHyphenateCaps")
                _insert_before(st, el, _SETTINGS_AFTER_HYPH[3:])

    def _hf_info(self) -> dict:
        core = self.doc.core_properties
        return {"title": core.title or "", "author": core.author or "", "filename": ""}

    def _field_run(self, para, instr: str, value: str) -> None:
        fld = OxmlElement("w:fldSimple")
        fld.set(qn("w:instr"), instr)
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.text = value
        r.append(t)
        fld.append(r)
        para._p.append(fld)

    def _fill_hf(self, part, text: str, numbers: str, style: str) -> None:
        if not text.strip() and numbers == "none":
            if not part.is_linked_to_previous:
                el = part._element
                for p in list(el):
                    el.remove(p)
                el.append(OxmlElement("w:p"))
            return
        part.is_linked_to_previous = False
        el = part._element
        for child in list(el):
            el.remove(child)
        styles = {s.name for s in self.doc.styles}
        for line in text.split("\n") if text.strip() else []:
            para = part.add_paragraph()
            if style in styles:
                para.style = self.doc.styles[style]
            for i, piece in enumerate(HF_TOKEN_RE.split(line)):
                if i % 2:  # a {FIELD}: a real Word field, updated by Word when it opens / prints
                    instr = {"DATE": ' DATE \\@ "dd/MM/yyyy" ', "TIME": ' TIME \\@ "HH:mm" '}.get(piece, f" {piece} ")
                    self._field_run(para, instr, hf_resolve("{" + piece + "}", 1, 1, self._hf_info()))
                elif piece:
                    para.add_run(_clean(piece))
        if numbers in ("left", "center", "right"):
            para = part.add_paragraph()
            if style in styles:
                para.style = self.doc.styles[style]
            para.alignment = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
                              "right": WD_ALIGN_PARAGRAPH.RIGHT}[numbers]
            if self.session.page.page_number_format == "of":
                # "Trang {n} / {total}" with real PAGE / NUMPAGES fields in place of n and total
                pattern = tr("Trang {n} / {total}", n="\x00n", total="\x00t")
                for piece in re.split("(\x00[nt])", pattern):
                    if piece == "\x00n":
                        self._field_run(para, " PAGE ", "1")
                    elif piece == "\x00t":
                        self._field_run(para, " NUMPAGES ", "1")
                    elif piece:
                        para.add_run(piece)
            else:
                self._field_run(para, " PAGE ", "1")
        if not len(el):
            el.append(OxmlElement("w:p"))

    # ------------------------------------------------------------- frames
    def _frame(self, it: QTextFrame.iterator, container: _Container) -> None:
        while not it.atEnd():
            frame = it.currentFrame()
            if frame is not None:
                if isinstance(frame, QTextTable) and co.is_column_table(frame) and container.cell is None:
                    self._column_section(frame, container)
                elif isinstance(frame, QTextTable):
                    self._table(frame, container)
                else:
                    self._frame(frame.begin(), container)
            else:
                block = it.currentBlock()
                if block.isValid():
                    self._block(block, container)
            it += 1

    # ------------------------------------------------------------- blocks
    def _block_objects(self, block: QTextBlock) -> list[tuple[str, QTextCharFormat]]:
        out = []
        it = block.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid():
                cf = frag.charFormat()
                out.append((frag.text(), cf))
            it += 1
        return out

    def _block(self, block: QTextBlock, container: _Container) -> None:
        bf = block.blockFormat()
        frags = self._block_objects(block)
        if bf.property(PROP_SPACER) and not block.text():
            return
        # Paragraph consisting solely of a preserved block-level element
        if len(frags) == 1 and frags[0][1].isImageFormat():
            name = frags[0][1].toImageFormat().name()
            obj = self.session.objects.get(name)
            if obj is not None and obj.kind == "block" and frags[0][0] == "\ufffc":
                container.add_raw(copy.deepcopy(obj.element))
                return
        if bf.property(co.PROP_COL_PAD) and not block.text():
            return
        if bf.property(co.PROP_COL_CONT) and self.last_para is not None and container.cell is None:
            para = self.last_para           # the rest of a paragraph cut between two columns
        else:
            para = container.add_p()
            if bf.property(co.PROP_COL_ORIG_BOTTOM) is not None:
                bf = QTextBlockFormat(bf)
                bf.setBottomMargin(float(bf.property(co.PROP_COL_ORIG_BOTTOM)))
            self._paragraph_props(para, block, bf)
        self.last_para = para
        for z, f in self.float_map.pop(block.blockNumber(), []):
            self._float(para, f, z)
        deferred_blocks = []
        link_el = None
        link_href = None
        for text, cf in frags:
            href = cf.anchorHref() if cf.isAnchor() else ""
            if href != link_href:
                link_el = self._new_hyperlink(para, href) if href else None
                link_href = href
            target = link_el if link_el is not None else para._p
            if cf.isImageFormat():
                for _ch in text:
                    el = self._image_or_object(para, cf)
                    if el is None:
                        continue
                    if el == "block":
                        deferred_blocks.append(self.session.objects[cf.toImageFormat().name()].element)
                    else:
                        target.append(el)
                continue
            if cf.property(co.PROP_COL_HYPH):
                continue                        # hyphen shown at a column cut: not part of the text
            if cf.property(PROP_AUTO_HYPH):
                text = text.replace(SHY, "")    # Word hyphenates by itself (w:autoHyphenation)
            clean = _clean(text).replace("\u2028", "\n").replace("\u2029", "\n")
            if not clean:
                continue
            run = para.add_run()
            self._run_props(run, cf)
            if SHY in clean:
                _soft_hyphen_text(run, clean)
            else:
                run.text = clean
            if link_el is not None:
                link_el.append(run._r)
            cid = cf.property(PROP_COMMENT)
            if isinstance(cid, int) and cid in self.session.comments:
                runs = self.comment_runs.setdefault(cid, [run, run])
                runs[1] = run
        for el in deferred_blocks:
            container.add_raw(copy.deepcopy(el))

    def _new_hyperlink(self, para: Paragraph, href: str):
        hl = OxmlElement("w:hyperlink")
        if href.startswith("#"):
            hl.set(qn("w:anchor"), href[1:])
        else:
            rid = para.part.relate_to(href, RT.HYPERLINK, is_external=True)
            hl.set(qn("r:id"), rid)
        hl.set(qn("w:history"), "1")
        para._p.append(hl)
        return hl

    def _style_has_numbering(self, sid: str | None) -> bool:
        seen = set()
        while sid and sid in self.style_ids and sid not in seen:
            seen.add(sid)
            s = self.style_ids[sid]
            ppr = s.find(qn("w:pPr"))
            if ppr is not None and ppr.find(qn("w:numPr")) is not None:
                return True
            based = s.find(qn("w:basedOn"))
            sid = based.get(qn("w:val")) if based is not None else None
        return False

    def _paragraph_props(self, para: Paragraph, block: QTextBlock, bf: QTextBlockFormat) -> None:
        p = para._p
        pid = bf.property(PROP_PPR)
        base = self.session.ppr.get(pid) if isinstance(pid, int) else None
        had_ind = had_spacing = False
        if base is not None:
            existing = p.find(qn("w:pPr"))
            if existing is not None:
                p.remove(existing)
            ppr = copy.deepcopy(base)
            if pid in self.used_ppr:
                sect = ppr.find(qn("w:sectPr"))
                if sect is not None:
                    ppr.remove(sect)  # never duplicate a section break when a paragraph was split
            self.used_ppr.add(pid)
            rpr_mark = ppr.find(qn("w:rPr"))
            if rpr_mark is not None and rpr_mark.find(qn("w:rStyle")) is not None:
                pass
            p.insert(0, ppr)
            had_ind = ppr.find(qn("w:ind")) is not None
            had_spacing = ppr.find(qn("w:spacing")) is not None
        pf = para.paragraph_format
        # style
        style_id = bf.property(PROP_STYLE) if isinstance(bf.property(PROP_STYLE), str) else None
        level = bf.headingLevel()
        heading_ids = {v: k for k, v in self.heading_style.items()}
        if level > 0:
            if style_id not in heading_ids or heading_ids.get(style_id) != level:
                style_id = self.heading_style.get(level, style_id)
        elif style_id in heading_ids:
            style_id = self.default_pstyle
        if style_id and style_id in self.style_ids:
            ppr = p.get_or_add_pPr()
            ppr.style = style_id
        elif style_id is None and base is None and level > 0:
            pass
        # alignment
        al = bf.alignment() & Qt.AlignmentFlag.AlignHorizontal_Mask
        if al & Qt.AlignmentFlag.AlignHCenter:
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif al & Qt.AlignmentFlag.AlignRight:
            pf.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        elif al & Qt.AlignmentFlag.AlignJustify:
            pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        elif base is not None and base.find(qn("w:jc")) is not None:
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        # list / numbering
        lst = block.textList()
        if lst is not None:
            num_id, ilvl = self._list_num(lst)
            if num_id:
                numpr = p.get_or_add_pPr().get_or_add_numPr()
                numpr.get_or_add_ilvl().val = ilvl
                numpr.get_or_add_numId().val = int(num_id)
                ind = p.pPr.find(qn("w:ind"))
                if ind is not None and base is None:
                    p.pPr.remove(ind)
        else:
            if (base is not None and base.find(qn("w:numPr")) is not None) or self._style_has_numbering(style_id):
                numpr = p.get_or_add_pPr().get_or_add_numPr()
                numpr.get_or_add_ilvl().val = 0
                numpr.get_or_add_numId().val = 0
            # indentation
            if bf.leftMargin() or bf.textIndent() or bf.rightMargin() or had_ind:
                pf.left_indent = _px_to_pt(bf.leftMargin())
                pf.right_indent = _px_to_pt(bf.rightMargin())
                pf.first_line_indent = _px_to_pt(bf.textIndent())
        # spacing
        if bf.topMargin() or bf.bottomMargin() or had_spacing:
            pf.space_before = _px_to_pt(bf.topMargin())
            pf.space_after = _px_to_pt(bf.bottomMargin())
        lht = bf.lineHeightType()
        if lht == QTextBlockFormat.LineHeightTypes.ProportionalHeight.value and bf.lineHeight() > 0:
            pf.line_spacing = round(bf.lineHeight() / 100, 2)
        elif lht == QTextBlockFormat.LineHeightTypes.FixedHeight.value and bf.lineHeight() > 0:
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.line_spacing = _px_to_pt(bf.lineHeight())
        elif lht == QTextBlockFormat.LineHeightTypes.MinimumHeight.value and bf.lineHeight() > 0:
            pf.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
            pf.line_spacing = _px_to_pt(bf.lineHeight())
        # paragraph shading (reader maps direct w:shd to the block background)
        ppr = p.get_or_add_pPr()
        old_shd = ppr.find(qn("w:shd"))
        bg = bf.background()
        if bf.hasProperty(QTextFormat.Property.BackgroundBrush) and bg.style() != Qt.BrushStyle.NoBrush \
                and bg.color().alpha() > 0:
            if old_shd is not None:
                ppr.remove(old_shd)
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), bg.color().name()[1:].upper())
            ppr.insert_element_before(shd, *_PPR_AFTER_SHD)
        elif old_shd is not None:
            ppr.remove(old_shd)
        if bf.property(PROP_HR):
            if ppr.find(qn("w:pBdr")) is None:
                bdr = OxmlElement("w:pBdr")
                bottom = OxmlElement("w:bottom")
                for k, v in (("w:val", "single"), ("w:sz", "6"), ("w:space", "1"), ("w:color", "808080")):
                    bottom.set(qn(k), v)
                bdr.append(bottom)
                ppr.insert_element_before(bdr, "w:shd", *_PPR_AFTER_SHD)
        if bf.property(PROP_TOC):
            from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER

            for pos in bf.tabPositions():
                if pos.type == QTextOption.TabType.RightTab:
                    pf.tab_stops.add_tab_stop(_px_to_pt(pos.position), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        old_sup = ppr.find(qn("w:suppressLineNumbers"))
        if bf.property(PROP_NO_LN):
            if old_sup is None:
                ppr.insert_element_before(OxmlElement("w:suppressLineNumbers"), "w:pBdr", "w:shd", *_PPR_AFTER_SHD)
        elif old_sup is not None:
            ppr.remove(old_sup)
        if bf.pageBreakPolicy() & QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore:
            pf.page_break_before = True
        elif base is not None and base.find(qn("w:pageBreakBefore")) is not None:
            pf.page_break_before = False

    # -------------------------------------------------------------- lists
    def _list_num(self, lst) -> tuple[str | None, int]:
        fmt = lst.format()
        ilvl = max(0, min(8, fmt.indent() - 1))
        tag = fmt.property(PROP_NUM)
        if isinstance(tag, str) and ":" in tag:
            num_id = tag.split(":", 1)[0]
            if num_id in self.existing_nums:
                return num_id, ilvl
        key = lst.objectIndex()
        if key in self.new_lists:
            return self.new_lists[key], ilvl
        num_id = self._create_numbering(fmt.style())
        if num_id:
            self.new_lists[key] = num_id
        return num_id, ilvl

    def _create_numbering(self, style) -> str | None:
        if self.numbering is None:
            self.warnings.append(tr('Tài liệu mẫu không có phần đánh số; danh sách được lưu dạng đoạn văn.'))
            return None
        numfmt, text = _LIST_NUMFMT.get(style, ("bullet", "•"))
        abs_ids = [int(a.get(qn("w:abstractNumId"))) for a in self.numbering.findall(qn("w:abstractNum"))]
        num_ids = [int(n.get(qn("w:numId"))) for n in self.numbering.findall(qn("w:num"))]
        abs_id = str(max(abs_ids, default=-1) + 1)
        num_id = str(max(num_ids, default=0) + 1)
        an = OxmlElement("w:abstractNum")
        an.set(qn("w:abstractNumId"), abs_id)
        mlt = OxmlElement("w:multiLevelType")
        mlt.set(qn("w:val"), "hybridMultilevel")
        an.append(mlt)
        for lvl_i in range(9):
            lvl = OxmlElement("w:lvl")
            lvl.set(qn("w:ilvl"), str(lvl_i))
            for tag, val in (("w:start", "1"), ("w:numFmt", numfmt),
                             ("w:lvlText", text.replace("{n}", str(lvl_i + 1))), ("w:lvlJc", "left")):
                e = OxmlElement(tag)
                e.set(qn("w:val"), val)
                lvl.append(e)
            ppr = OxmlElement("w:pPr")
            ind = OxmlElement("w:ind")
            ind.set(qn("w:left"), str(720 * (lvl_i + 1)))
            ind.set(qn("w:hanging"), "360")
            ppr.append(ind)
            lvl.append(ppr)
            an.append(lvl)
        first_num = self.numbering.find(qn("w:num"))
        if first_num is not None:
            first_num.addprevious(an)
        else:
            self.numbering.append(an)
        num = OxmlElement("w:num")
        num.set(qn("w:numId"), num_id)
        ref = OxmlElement("w:abstractNumId")
        ref.set(qn("w:val"), abs_id)
        num.append(ref)
        self.numbering.append(num)
        self.existing_nums.add(num_id)
        return num_id

    # --------------------------------------------------------------- runs
    def _run_props(self, run, cf: QTextCharFormat) -> None:
        rid = cf.property(PROP_RPR)
        base = self.session.rpr.get(rid) if isinstance(rid, int) else None
        if base is not None:
            existing = run._r.find(qn("w:rPr"))
            if existing is not None:
                run._r.remove(existing)
            run._r.insert(0, copy.deepcopy(base))
        f = run.font
        P = QTextFormat.Property
        if cf.hasProperty(P.FontWeight):
            f.bold = cf.fontWeight() >= QFont.Weight.DemiBold
        if cf.hasProperty(P.FontItalic):
            f.italic = cf.fontItalic()
        if cf.hasProperty(P.TextUnderlineStyle) or cf.hasProperty(P.FontUnderline):
            f.underline = bool(cf.fontUnderline())
        if cf.hasProperty(P.FontStrikeOut):
            f.strike = cf.fontStrikeOut()
        if cf.hasProperty(P.FontPointSize) and cf.fontPointSize() > 0:
            f.size = Pt(round(cf.fontPointSize() * 2) / 2)
        if cf.hasProperty(P.FontFamilies):
            fams = cf.fontFamilies()
            if fams:
                f.name = str(fams[0])
        if cf.hasProperty(P.ForegroundBrush):
            c = cf.foreground().color()
            if c.isValid():
                f.color.rgb = RGBColor(c.red(), c.green(), c.blue())
        if cf.hasProperty(P.BackgroundBrush) and cf.background().style() == Qt.BrushStyle.NoBrush:
            rpr = run._r.rPr
            if rpr is not None:  # highlight removed in MiniWriter
                for tag in ("w:highlight", "w:shd"):
                    for old in rpr.findall(qn(tag)):
                        rpr.remove(old)
        elif cf.hasProperty(P.BackgroundBrush):
            c = cf.background().color()
            if cf.background().style() != Qt.BrushStyle.NoBrush and c.isValid() and c.alpha() > 0:
                name = c.name().upper()
                if name in _HL_INDEX:
                    f.highlight_color = _HL_INDEX[name]
                else:
                    rpr = run._r.get_or_add_rPr()
                    for old in rpr.findall(qn("w:shd")):
                        rpr.remove(old)
                    shd = OxmlElement("w:shd")
                    shd.set(qn("w:val"), "clear")
                    shd.set(qn("w:color"), "auto")
                    shd.set(qn("w:fill"), name[1:])
                    # keep schema order: shd comes before fitText/vertAlign etc.
                    anchor = None
                    for tag in ("w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang", "w:eastAsianLayout",
                                "w:specVanish", "w:oMath"):
                        anchor = rpr.find(qn(tag))
                        if anchor is not None:
                            break
                    if anchor is not None:
                        anchor.addprevious(shd)
                    else:
                        rpr.append(shd)
        va = cf.verticalAlignment()
        if va == QTextCharFormat.VerticalAlignment.AlignSuperScript:
            f.superscript = True
        elif va == QTextCharFormat.VerticalAlignment.AlignSubScript:
            f.subscript = True
        elif base is not None and base.find(qn("w:vertAlign")) is not None:
            f.superscript = False
            f.subscript = False

    def _image_or_object(self, para: Paragraph, cf: QTextCharFormat):
        imf = cf.toImageFormat()
        name = imf.name()
        obj = self.session.objects.get(name)
        if obj is not None:
            if obj.kind == "block":
                return "block"
            return copy.deepcopy(obj.element)
        entry = self.session.images.get(name)
        w = imf.width() if imf.width() > 0 else None
        h = imf.height() if imf.height() > 0 else None
        if entry is not None and entry.drawing is not None and self._rels_ok(entry.drawing, para):
            el = copy.deepcopy(entry.drawing)
            if w and h and (abs(w - entry.width_px) > 0.5 or abs(h - entry.height_px) > 0.5):
                cx, cy = str(int(w * EMU_PER_PX)), str(int(h * EMU_PER_PX))
                for ext in el.iter(f"{{{NS_WP}}}extent"):
                    ext.set("cx", cx)
                    ext.set("cy", cy)
                for ext in el.iter(f"{{{NS_A}}}ext"):
                    if ext.get("cx") is not None:
                        ext.set("cx", cx)
                        ext.set("cy", cy)
            self._alt_text(el, entry)
            return el
        blob = entry.blob if entry is not None else None
        if blob is None:
            res = self.qdoc.resource(QTextDocument.ResourceType.ImageResource, QUrl(name))
            img = res if isinstance(res, QImage) else QImage(res) if res is not None else QImage()
            if img.isNull() and name.startswith("file:"):
                img = QImage(QUrl(name).toLocalFile())
            if img.isNull():
                self.warnings.append(tr('Không lưu được hình ảnh: {name}', name=name))
                return None
            blob = _image_png_bytes(img)
            w = w or img.width()
            h = h or img.height()
        run = para.add_run()
        width = Emu(int(w * EMU_PER_PX)) if w else None
        height = Emu(int(h * EMU_PER_PX)) if h else None
        try:
            run.add_picture(io.BytesIO(blob), width=width, height=height)
        except Exception:  # noqa: BLE001 - format python-docx can't embed (EMF, WEBP...): convert to PNG
            img = QImage.fromData(blob)
            if img.isNull():
                para._p.remove(run._r)
                self.warnings.append(tr('Không lưu được một hình ảnh (định dạng không hỗ trợ)'))
                return None
            run.add_picture(io.BytesIO(_image_png_bytes(img)), width=width, height=height)
        spec = self.session.specs.get(name)
        if spec is not None:
            from minioffice.modules.writer.insert_objects import spec_descr

            for pr in run._r.iter(f"{{{NS_WP}}}docPr"):
                pr.set("descr", spec_descr(spec))
                if entry is not None and entry.title:
                    pr.set("title", entry.title)
        elif entry is not None:
            self._alt_text(run._r, entry)
        para._p.remove(run._r)
        return run._r

    def _float(self, para: Paragraph, f, z: int) -> None:
        """Write the floating object *f* (wp:anchor) at the start of *para*."""
        from minioffice.modules.writer import docx_floats
        from minioffice.modules.writer.insert_objects import spec_descr

        entry = self.session.images.get(f.name)
        if entry is None:
            self.warnings.append(tr("Không lưu được một hình nổi"))
            return
        spec = self.session.specs.get(f.name)
        if entry.drawing is not None and entry.drawing.find(f".//{{{NS_WP}}}anchor") is not None \
                and self._rels_ok(entry.drawing, para):
            el = docx_floats.update_anchor_run(entry.drawing, f, z)
            self._alt_text(el, entry)
            self._hidden(el, f)
            para._p.append(el)
            return
        run = para.add_run()
        blob = entry.blob
        try:
            run.add_picture(io.BytesIO(blob), width=Emu(int(f.w * EMU_PER_PX)), height=Emu(int(f.h * EMU_PER_PX)))
        except Exception:  # noqa: BLE001 - convert formats python-docx can't embed
            img = QImage.fromData(blob)
            if img.isNull():
                para._p.remove(run._r)
                self.warnings.append(tr("Không lưu được một hình nổi (định dạng không hỗ trợ)"))
                return
            run.add_picture(io.BytesIO(_image_png_bytes(img)), width=Emu(int(f.w * EMU_PER_PX)),
                            height=Emu(int(f.h * EMU_PER_PX)))
        for pr in run._r.iter(f"{{{NS_WP}}}docPr"):
            if spec is not None:
                pr.set("descr", spec_descr(spec))
                if entry.title:
                    pr.set("title", entry.title)
            else:
                self._alt_text(run._r, entry)
        inline = run._r.find(f".//{{{NS_WP}}}inline")
        docx_floats.inline_to_anchor(inline, f, z)
        if spec is not None and spec.get("kind") == "textbox":
            docpr_id = para.part.next_id
            para._p.remove(run._r)
            el = docx_floats.textbox_run(spec, f, z, docpr_id, spec_descr(spec), run._r)
            if entry.title:
                for pr in el.iter(f"{{{NS_WP}}}docPr"):
                    pr.set("title", entry.title)
            self._hidden(el, f)
            para._p.append(el)
            # the fallback picture went into the AlternateContent; keep the run order: text box first
            para._p.remove(el)
            ppr = para._p.find(qn("w:pPr"))
            if ppr is not None:
                ppr.addnext(el)
            else:
                para._p.insert(0, el)
            return
        para._p.remove(run._r)
        self._hidden(run._r, f)
        ppr = para._p.find(qn("w:pPr"))
        if ppr is not None:
            ppr.addnext(run._r)
        else:
            para._p.insert(0, run._r)

    @staticmethod
    def _hidden(el, f) -> None:
        """Objects hidden in the Selection pane: wp:docPr hidden="1"."""
        for pr in el.iter(f"{{{NS_WP}}}docPr"):
            if getattr(f, "hidden", False):
                pr.set("hidden", "1")
            elif "hidden" in pr.attrib:
                del pr.attrib["hidden"]

    @staticmethod
    def _alt_text(el, entry) -> None:
        """Write the picture's alternative text (title / description) into its wp:docPr."""
        for pr in el.iter(f"{{{NS_WP}}}docPr"):
            for attr, value in (("title", entry.title), ("descr", entry.descr)):
                if value is None:
                    continue
                if value:
                    pr.set(attr, value)
                elif attr in pr.attrib:
                    del pr.attrib[attr]

    def _rels_ok(self, drawing, para: Paragraph) -> bool:
        rels = para.part.rels
        for el in drawing.iter():
            for attr in (qn("r:embed"), qn("r:id"), qn("r:link")):
                rid = el.get(attr)
                if rid and rid not in rels:
                    return False
        return True

    # ------------------------------------------------------------- tables
    def _table_layout(self, qt: QTextTable, table) -> None:
        """Width, alignment, borders, cell margins, column widths and header rows of a table made/changed here."""
        fmt = qt.format()
        tblpr = table._tbl.tblPr
        page_tw = int(self.session.page.body_width_px * 15) if self.session is not None else 9000
        w = fmt.width()
        if w.type() == QTextLength.Type.PercentageLength:
            total_tw = int(page_tw * min(100.0, w.rawValue()) / 100)
            _set_tblpr(tblpr, _w_el("tblW", w=int(min(100.0, w.rawValue()) * 50), type="pct"))
        elif w.type() == QTextLength.Type.FixedLength:
            total_tw = int(w.rawValue() * 15)
            _set_tblpr(tblpr, _w_el("tblW", w=total_tw, type="dxa"))
        else:
            total_tw = page_tw
            _set_tblpr(tblpr, _w_el("tblW", w=0, type="auto"))
        al = fmt.alignment()
        jc = "center" if al & Qt.AlignmentFlag.AlignHCenter else "right" if al & Qt.AlignmentFlag.AlignRight else None
        if jc:
            _set_tblpr(tblpr, _w_el("jc", val=jc))
        else:
            for old in tblpr.findall(qn("w:jc")):
                tblpr.remove(old)
        if fmt.cellSpacing() > 0:
            _set_tblpr(tblpr, _w_el("tblCellSpacing", w=int(fmt.cellSpacing() * 15), type="dxa"))
        from minioffice.modules.writer import table_advanced as ta

        if fmt.leftMargin():
            _set_tblpr(tblpr, _w_el("tblInd", w=int(fmt.leftMargin() * 15), type="dxa"))
        else:
            for old in tblpr.findall(qn("w:tblInd")):
                tblpr.remove(old)
        borders = _w_el("tblBorders")
        width = fmt.border()
        color = fmt.borderBrush().color().name()[1:].upper() if fmt.borderBrush().style() != Qt.BrushStyle.NoBrush \
            else "auto"
        cell_mode = bool(fmt.property(ta.PROP_CELL_BORDERS))
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            if cell_mode or width <= 0 or fmt.borderStyle() == QTextTableFormat.BorderStyle.BorderStyle_None:
                borders.append(_w_el(side, val="nil"))
            else:
                borders.append(_w_el(side, val="single", sz=max(2, int(round(width * 6))), space=0, color=color))
        _set_tblpr(tblpr, borders)
        if fmt.background().style() != Qt.BrushStyle.NoBrush:
            _set_tblpr(tblpr, _w_el("shd", val="clear", color="auto", fill=fmt.background().color().name()[1:].upper()))
        mar = _w_el("tblCellMar")
        for side, value in zip(("top", "left", "bottom", "right"), ta.table_margins(qt)):
            mar.append(_w_el(side, w=int(round(value * 15)), type="dxa"))
        _set_tblpr(tblpr, mar)
        if fmt.hasProperty(ta.PROP_TBL_LOOK):
            look = int(fmt.property(ta.PROP_TBL_LOOK))
            bits = {"firstRow": ta.LOOK_HEADER, "lastRow": ta.LOOK_TOTAL, "firstColumn": ta.LOOK_FIRST_COL,
                    "lastColumn": ta.LOOK_LAST_COL}
            attrs = {k: "1" if look & b else "0" for k, b in bits.items()}
            attrs["noHBand"] = "0" if look & ta.LOOK_BAND_ROWS else "1"
            attrs["noVBand"] = "0" if look & ta.LOOK_BAND_COLS else "1"
            val = (0x20 if look & ta.LOOK_HEADER else 0) | (0x40 if look & ta.LOOK_TOTAL else 0) | \
                  (0x80 if look & ta.LOOK_FIRST_COL else 0) | (0x100 if look & ta.LOOK_LAST_COL else 0) | \
                  (0 if look & ta.LOOK_BAND_ROWS else 0x200) | (0 if look & ta.LOOK_BAND_COLS else 0x400)
            _set_tblpr(tblpr, _w_el("tblLook", val=f"{val:04X}", **attrs))
        for prop, tag in ((ta.PROP_TBL_TITLE, "tblCaption"), (ta.PROP_TBL_DESCR, "tblDescription")):
            text = str(fmt.property(prop) or "")
            if text:
                _set_tblpr(tblpr, _w_el(tag, val=text))
            else:
                for old in tblpr.findall(qn("w:" + tag)):
                    tblpr.remove(old)
        # column widths
        cons = fmt.columnWidthConstraints()
        cols = qt.columns()
        if len(cons) == cols and all(c.type() == QTextLength.Type.PercentageLength for c in cons):
            widths = [max(200, int(total_tw * c.rawValue() / 100)) for c in cons]
        elif len(cons) == cols and all(c.type() == QTextLength.Type.FixedLength for c in cons):
            widths = [max(200, int(c.rawValue() * 15)) for c in cons]
        else:
            widths = [max(200, total_tw // cols)] * cols
        grid = table._tbl.find(qn("w:tblGrid"))
        if grid is not None:
            gcs = grid.findall(qn("w:gridCol"))
            if len(gcs) == cols:
                for gc, wd in zip(gcs, widths):
                    gc.set(qn("w:w"), str(wd))
        for r, row in enumerate(table.rows):
            for c, cell in enumerate(row.cells):
                try:
                    cell.width = Twips(widths[c])
                except IndexError:
                    pass
        heads = max(0, fmt.headerRowCount())
        for r, tr_el in enumerate(table._tbl.findall(qn("w:tr"))):
            trpr = tr_el.get_or_add_trPr()
            for tag in ("w:trHeight", "w:tblHeader"):
                for old in trpr.findall(qn(tag)):
                    trpr.remove(old)
            later = next((c for c in trpr if c.tag.split("}")[-1] in ("tblCellSpacing", "jc", "hidden", "ins", "del",
                                                                      "trPrChange")), None)
            new = []
            h = ta.row_height(qt, r) if r < qt.rows() else 0.0
            if h > 0:
                new.append(_w_el("trHeight", val=int(round(h * 15)), hRule="atLeast"))
            if r < heads:
                new.append(_w_el("tblHeader"))
            for el in new:
                (later.addprevious if later is not None else trpr.append)(el)

    # --------------------------------------------------------- columns (sections)
    _SECT_AFTER_TYPE = ("w:pgSz", "w:pgMar", "w:paperSrc", "w:pgBorders", "w:lnNumType", "w:pgNumType", "w:cols",
                        "w:formProt", "w:vAlign", "w:noEndnote", "w:titlePg", "w:textDirection", "w:bidi",
                        "w:rtlGutter", "w:docGrid", "w:printerSettings", "w:sectPrChange")

    def _body_sect(self):
        body = self.doc.element.body
        sect = body.find(qn("w:sectPr"))
        if sect is None:
            sect = OxmlElement("w:sectPr")
            body.append(sect)
        return sect

    @classmethod
    def _set_cols(cls, sect, st: co.ColumnSettings | None) -> None:
        for old in sect.findall(qn("w:cols")):
            sect.remove(old)
        cols = OxmlElement("w:cols")
        if st is not None and st.n > 1:
            gap = round(st.gap * 15)
            cols.set(qn("w:num"), str(st.n))
            cols.set(qn("w:space"), str(gap))
            if st.line:
                cols.set(qn("w:sep"), "1")
            if not st.equal():
                cols.set(qn("w:equalWidth"), "0")
                text_tw = max(200, round((cls._text_width_px - st.gap * (st.n - 1)) * 15))
                for i, f in enumerate(st.fractions()):
                    col = OxmlElement("w:col")
                    col.set(qn("w:w"), str(round(text_tw * f)))
                    if i < st.n - 1:
                        col.set(qn("w:space"), str(gap))
                    cols.append(col)
        else:
            cols.set(qn("w:space"), "720")
        idx = cls._SECT_AFTER_TYPE.index("w:cols")
        _insert_before(sect, cols, cls._SECT_AFTER_TYPE[idx + 1:])

    @classmethod
    def _set_type(cls, sect, value: str) -> None:
        for old in sect.findall(qn("w:type")):
            sect.remove(old)
        t = OxmlElement("w:type")
        t.set(qn("w:val"), value)
        _insert_before(sect, t, cls._SECT_AFTER_TYPE)

    def _attach_sect(self, para, sect) -> bool:
        ppr = para._p.get_or_add_pPr()
        if ppr.find(qn("w:sectPr")) is not None:
            return False
        rpr_change = ppr.find(qn("w:pPrChange"))
        if rpr_change is not None:
            rpr_change.addprevious(sect)
        else:
            ppr.append(sect)
        return True

    def _column_section(self, qt: QTextTable, container: _Container) -> None:
        """Write a column block as a continuous Word section with w:cols."""
        st = co.settings_of(qt)
        DocxWriter._text_width_px = self.session.page.body_width_px
        body_sect = self._body_sect()
        prev = self.last_para
        if prev is not None:
            before = copy.deepcopy(body_sect)
            self._set_cols(before, None)
            if self.col_sections:
                self._strip_section_heads(before)
            self._attach_sect(prev, before)
        first_section = prev is None and not self.col_sections
        self.last_para = None
        for cell in co.reading_cells(qt):
            if co._is_pad(cell):
                continue
            self._frame(cell.begin(), container)
        last = self.last_para
        if last is None:
            last = container.add_p()
        orig = self.session.col_sects.get(qt.format().property(co.PROP_COL_SECT))
        sect = copy.deepcopy(orig if orig is not None else body_sect)
        if not first_section:
            self._strip_section_heads(sect)
        self._set_type(sect, "continuous")
        self._set_cols(sect, st)
        self._attach_sect(last, sect)
        self.col_sections += 1
        self.last_para = None

    @staticmethod
    def _strip_section_heads(sect) -> None:
        """A section after the first one inherits headers, footers and page numbering."""
        for tag in ("w:headerReference", "w:footerReference", "w:titlePg", "w:pgNumType"):
            for el in sect.findall(qn(tag)):
                sect.remove(el)

    def _table(self, qt: QTextTable, container: _Container) -> None:
        rows, cols = qt.rows(), qt.columns()
        table = container.add_table(rows, cols)
        tbl = table._tbl
        info = self.session.tbl.get(qt.format().property(PROP_TBL))
        if info is not None:
            orig = info["tbl"]
            o_pr = orig.find(qn("w:tblPr"))
            if o_pr is not None:
                tbl.remove(tbl.tblPr)
                tbl.insert(0, copy.deepcopy(o_pr))
            o_grid = orig.find(qn("w:tblGrid"))
            if o_grid is not None and info["ncols"] == cols:
                tbl.remove(tbl.find(qn("w:tblGrid")))
                tbl.insert(1, copy.deepcopy(o_grid))
            o_rows = orig.findall(qn("w:tr"))
            for i, row_el in enumerate(tbl.findall(qn("w:tr"))):
                if i < len(o_rows):
                    trpr = o_rows[i].find(qn("w:trPr"))
                    if trpr is not None:
                        old = row_el.find(qn("w:trPr"))
                        if old is not None:
                            row_el.remove(old)
                        tblpr_ex = row_el.find(qn("w:tblPrEx"))
                        (tblpr_ex.addnext if tblpr_ex is not None else lambda e: row_el.insert(0, e))(copy.deepcopy(trpr))
        elif "TableGrid" in self.style_ids:
            table.style = self.doc.styles["Table Grid"]
        edited = info is None or bool(qt.format().property(PROP_TBL_EDITED))
        if edited:
            self._table_layout(qt, table)
        # merges first
        for r in range(rows):
            for c in range(cols):
                cell = qt.cellAt(r, c)
                if cell.row() == r and cell.column() == c and (cell.rowSpan() > 1 or cell.columnSpan() > 1):
                    a = table.cell(r, c)
                    b = table.cell(min(rows - 1, r + cell.rowSpan() - 1), min(cols - 1, c + cell.columnSpan() - 1))
                    a.merge(b)
        for r in range(rows):
            for c in range(cols):
                qcell = qt.cellAt(r, c)
                if qcell.row() != r or qcell.column() != c:
                    continue
                dcell = table.cell(r, c)
                tc = dcell._tc
                for extra in tc.findall(qn("w:p"))[1:]:
                    tc.remove(extra)
                if info is not None:
                    o_tcpr = info["cells"].get((r, c))
                    if o_tcpr is not None:
                        tcpr = tc.get_or_add_tcPr()
                        for tag in _TCPR_KEEP:
                            src = o_tcpr.find(qn("w:" + tag))
                            if src is not None and tcpr.find(qn("w:" + tag)) is None:
                                tcpr.append(copy.deepcopy(src))
                cfmt = qcell.format()
                va = cfmt.toTableCellFormat().verticalAlignment()
                va_name = {QTextCharFormat.VerticalAlignment.AlignMiddle: "center",
                           QTextCharFormat.VerticalAlignment.AlignBottom: "bottom"}.get(va)
                if va_name or (edited and va == QTextCharFormat.VerticalAlignment.AlignTop):
                    tcpr = tc.get_or_add_tcPr()
                    for old in tcpr.findall(qn("w:vAlign")):
                        tcpr.remove(old)
                    el = OxmlElement("w:vAlign")
                    el.set(qn("w:val"), va_name or "top")
                    after = next((tcpr.find(qn(tag)) for tag in ("w:hideMark", "w:headers", "w:cellIns", "w:cellDel",
                                                                 "w:cellMerge", "w:tcPrChange")
                                  if tcpr.find(qn(tag)) is not None), None)
                    (after.addprevious if after is not None else tcpr.append)(el)
                if cfmt.hasProperty(QTextFormat.Property.BackgroundBrush):
                    color: QColor = cfmt.background().color()
                    if cfmt.background().style() != Qt.BrushStyle.NoBrush and color.isValid():
                        tcpr = tc.get_or_add_tcPr()
                        for old in tcpr.findall(qn("w:shd")):
                            tcpr.remove(old)
                        shd = OxmlElement("w:shd")
                        shd.set(qn("w:val"), "clear")
                        shd.set(qn("w:color"), "auto")
                        shd.set(qn("w:fill"), color.name()[1:].upper())
                        after = None
                        for tag in ("w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark"):
                            after = tcpr.find(qn(tag))
                            if after is not None:
                                break
                        (after.addprevious if after is not None else tcpr.append)(shd)
                if edited:
                    self._cell_layout(qt, qcell, tc)
                self._frame(qcell.begin(), _Container(self, cell=dcell))

    @staticmethod
    def _cell_layout(qt: QTextTable, qcell, tc) -> None:
        """Per-cell borders (tables whose borders are kept per cell) and cell margins different from the table's."""
        from minioffice.modules.writer import table_advanced as ta

        tcpr = tc.get_or_add_tcPr()
        if qt.format().property(ta.PROP_CELL_BORDERS):
            el = _w_el("tcBorders")
            for side in ta.SIDES:
                pen = ta.get_side(qcell, side)
                if pen.visible:
                    el.append(_w_el(side, val=ta.DOCX_LINE.get(pen.style, "single"),
                                    sz=max(2, int(round(pen.width * 8))), space=0, color=pen.color[1:].upper()))
                else:
                    el.append(_w_el(side, val="nil"))
            _set_tcpr(tcpr, el)
        mars = ta.cell_margins(qt, qcell)
        if any(abs(a - b) > 0.3 for a, b in zip(mars, ta.table_margins(qt))):
            el = _w_el("tcMar")
            for side, value in zip(("top", "left", "bottom", "right"), mars):
                el.append(_w_el(side, w=int(round(value * 15)), type="dxa"))
            _set_tcpr(tcpr, el)


_TBLPR_ORDER = ("tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW",
                "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook",
                "tblCaption", "tblDescription", "tblPrChange")


_TCPR_ORDER = ("cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
               "textDirection", "tcFitText", "vAlign", "hideMark", "headers", "cellIns", "cellDel", "cellMerge",
               "tcPrChange")


def _set_tcpr(tcpr, el) -> None:
    """Put *el* into w:tcPr in schema order, replacing an element of the same name."""
    name = el.tag.split("}")[1]
    for old in tcpr.findall(el.tag):
        tcpr.remove(old)
    later = _TCPR_ORDER[_TCPR_ORDER.index(name) + 1:]
    for child in tcpr:
        if child.tag.split("}")[-1] in later:
            child.addprevious(el)
            return
    tcpr.append(el)


def _set_tblpr(tblpr, el) -> None:
    """Put *el* into w:tblPr in schema order, replacing an element of the same name."""
    name = el.tag.split("}")[1]
    for old in tblpr.findall(el.tag):
        tblpr.remove(old)
    later = _TBLPR_ORDER[_TBLPR_ORDER.index(name) + 1:]
    for child in tblpr:
        if child.tag.split("}")[-1] in later:
            child.addprevious(el)
            return
    tblpr.append(el)


def _w_el(tag: str, **attrs) -> object:
    el = OxmlElement("w:" + tag)
    for k, v in attrs.items():
        el.set(qn("w:" + k), str(v))
    return el


def write_docx(qdoc: QTextDocument, session: DocxSession | None, path: str | Path) -> list[str]:
    """Write *qdoc* to *path* as DOCX. Returns non-fatal warnings."""
    writer = DocxWriter(qdoc, session)
    writer.write(path)
    return writer.warnings
