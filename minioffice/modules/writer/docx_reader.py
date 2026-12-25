"""DOCX -> QTextDocument importer for MiniWriter.

Reads paragraphs, runs (font, size, colour, bold/italic/underline/strike,
highlight, super/subscript), hyperlinks, lists/numbering, tables (with merged
cells and shading) and pictures. Everything else is kept as opaque objects in
the DocxSession (see docx_session.py) so it survives a save.
"""
from __future__ import annotations

import copy
import re
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from lxml import etree
from PySide6.QtCore import QUrl, Qt
from PySide6.QtGui import (
    QBrush,
    QColor,
    QFont,
    QImage,
    QTextBlockFormat,
    QTextCharFormat,
    QTextCursor,
    QTextDocument,
    QTextFormat,
    QTextImageFormat,
    QTextLength,
    QTextList,
    QTextListFormat,
    QTextTable,
    QTextTableCellFormat,
    QTextTableFormat,
)

from minioffice.core.logger import get_logger
from minioffice.modules.writer.docx_session import (
    HF_FIELDS,
    HF_TOKEN_RE,
    EMU_PER_PX,
    IMG_PREFIX,
    PROP_COMMENT,
    PROP_NUM,
    PROP_PPR,
    PROP_RPR,
    PROP_STYLE,
    PROP_TBL,
    PROP_TOC,
    Comment,
    DocxSession,
    FloatObject,
    ImageEntry,
    placeholder_image,
)

from minioffice.i18n import tr
from minioffice.modules.writer import columns as co
from minioffice.modules.writer.line_numbers import PROP_NO_LN
from minioffice.modules.writer.insert_objects import (
    control_image,
    control_info,
    display_size,
    spec_from_descr,
    text_image,
)

log = get_logger("writer.docx_reader")

PROP_SPACER = QTextFormat.Property.UserProperty + 6

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
NS_V = "urn:schemas-microsoft-com:vml"
NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS_PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"

HIGHLIGHT = {
    "yellow": "#FFFF00", "green": "#00FF00", "cyan": "#00FFFF", "magenta": "#FF00FF", "blue": "#0000FF",
    "red": "#FF0000", "darkBlue": "#000080", "darkCyan": "#008080", "darkGreen": "#008000",
    "darkMagenta": "#800080", "darkRed": "#800000", "darkYellow": "#808000", "darkGray": "#808080",
    "lightGray": "#C0C0C0", "black": "#000000", "white": "#FFFFFF",
}

LIST_STYLES = {
    "decimal": QTextListFormat.Style.ListDecimal,
    "decimalZero": QTextListFormat.Style.ListDecimal,
    "lowerLetter": QTextListFormat.Style.ListLowerAlpha,
    "upperLetter": QTextListFormat.Style.ListUpperAlpha,
    "lowerRoman": QTextListFormat.Style.ListLowerRoman,
    "upperRoman": QTextListFormat.Style.ListUpperRoman,
}

# Run children kept as opaque objects
_PRESERVE_RUN_LABEL = {
    "footnoteReference": tr('[chú thích]'),
    "endnoteReference": tr('[chú thích cuối]'),
    "commentReference": tr('[nhận xét]'),
    "object": tr('Đối tượng nhúng (OLE)'),
    "sym": tr('[ký hiệu]'),
    "ptab": "[tab]",
}


def _w(tag: str) -> str:
    return qn("w:" + tag)


def _val(el, tag: str | None = None, attr: str = "w:val"):
    if el is None:
        return None
    if tag is not None:
        el = el.find(_w(tag))
        if el is None:
            return None
    return el.get(qn(attr))


def _onoff(el, tag: str) -> bool | None:
    if el is None:
        return None
    e = el.find(_w(tag))
    if e is None:
        return None
    v = e.get(qn("w:val"))
    return v not in ("0", "false", "off", "none")


def twips_to_px(v) -> float:
    try:
        return int(float(v)) / 15.0
    except (TypeError, ValueError):
        return 0.0


@dataclass
class _ListLevel:
    fmt: str = "bullet"
    text: str = ""
    start: int = 1


class DocxReader:
    def __init__(self, path: str | Path, session: DocxSession | None = None) -> None:
        self.path = Path(path)
        self.doc = Document(str(self.path))
        self.part = self.doc.part
        self.session = session or DocxSession(template=self.path)
        self.session.template = self.path
        st = self.doc.styles.element
        self.styles = {s.get(_w("styleId")): s for s in st.findall(_w("style"))}
        self.default_rpr = st.find(f"{_w('docDefaults')}/{_w('rPrDefault')}/{_w('rPr')}")
        self.default_ppr = st.find(f"{_w('docDefaults')}/{_w('pPrDefault')}/{_w('pPr')}")
        self.default_pstyle = next(
            (sid for sid, s in self.styles.items() if s.get(_w("type")) == "paragraph" and s.get(_w("default")) in ("1", "true")),
            None,
        )
        self.theme_fonts = self._theme_fonts()
        self.nums, self.abstracts = self._numbering()
        self.lists: dict[tuple[str, int], QTextList] = {}
        self.qdoc: QTextDocument | None = None
        self.comment_ids: dict[str, int] = {}   # w:id in the file -> session comment id
        self.active_comments: list[int] = []
        self.pending_floats: list[tuple[int, int, FloatObject]] = []  # (block number, z, object)
        self._read_comments()
        try:
            cp = self.doc.core_properties
            self.session.core = {k: getattr(cp, k) or "" for k in ("title", "author", "subject", "keywords", "comments")}
            prot = self.doc.settings.element.find(_w("documentProtection"))
            self.session.restrict_editing = prot is not None and prot.get(_w("edit")) == "readOnly" and \
                prot.get(_w("enforcement")) in ("1", "true", "on")
        except Exception as exc:  # noqa: BLE001 - properties are optional
            log.warning("document properties not read: %s", exc)
        try:
            st = self.doc.settings.element
            self.session.hyph_auto = bool(_onoff(st, "autoHyphenation"))
            self.session.hyph_caps = not _onoff(st, "doNotHyphenateCaps")
        except Exception as exc:  # noqa: BLE001 - settings are optional
            log.warning("hyphenation settings not read: %s", exc)
        self.sect_marks: list[tuple[int, object, int | None]] = []   # (block number, sectPr, pPr id)

    def _read_comments(self) -> None:
        if not any(rel.reltype == RT.COMMENTS for rel in self.part.rels.values()):
            return
        try:
            for c in self.doc.comments:
                text = "\n".join(p.text for p in c.paragraphs)
                cid = self.session.next_id()
                date = c.timestamp.isoformat() if c.timestamp else ""
                self.session.comments[cid] = Comment(c.author or "", c.initials or "", text, date)
                self.comment_ids[str(c.comment_id)] = cid
        except Exception as exc:  # noqa: BLE001 - damaged comments part: open the text anyway
            log.warning("comments not read: %s", exc)

    def _comment_mark(self, el) -> None:
        cid = self.comment_ids.get(el.get(_w("id")) or "")
        if cid is None:
            return
        if etree.QName(el).localname == "commentRangeStart":
            if cid not in self.active_comments:
                self.active_comments.append(cid)
        elif cid in self.active_comments:
            self.active_comments.remove(cid)

    # ------------------------------------------------------------ helpers
    def _theme_fonts(self) -> dict[str, str]:
        out: dict[str, str] = {}
        try:
            for rel in self.part.rels.values():
                if rel.reltype.endswith("/theme") and not rel.is_external:
                    root = etree.fromstring(rel.target_part.blob)
                    for kind in ("major", "minor"):
                        latin = root.find(f".//{{{NS_A}}}{kind}Font/{{{NS_A}}}latin")
                        if latin is not None and latin.get("typeface"):
                            out[kind] = latin.get("typeface")
        except Exception:  # noqa: BLE001 - theme is optional
            pass
        return out

    def _numbering(self):
        nums: dict[str, tuple[str, dict[int, _ListLevel]]] = {}
        abstracts: dict[str, dict[int, _ListLevel]] = {}
        try:
            el = self.part.numbering_part.element
        except Exception:  # noqa: BLE001 - no numbering part
            return nums, abstracts
        for an in el.findall(_w("abstractNum")):
            levels: dict[int, _ListLevel] = {}
            for lvl in an.findall(_w("lvl")):
                levels[int(lvl.get(_w("ilvl"), "0"))] = self._lvl(lvl)
            abstracts[an.get(_w("abstractNumId"))] = levels
        for num in el.findall(_w("num")):
            overrides: dict[int, _ListLevel] = {}
            for ov in num.findall(_w("lvlOverride")):
                lvl = ov.find(_w("lvl"))
                if lvl is not None:
                    overrides[int(ov.get(_w("ilvl"), "0"))] = self._lvl(lvl)
            nums[num.get(_w("numId"))] = (_val(num, "abstractNumId") or "", overrides)
        return nums, abstracts

    @staticmethod
    def _lvl(lvl) -> _ListLevel:
        start = _val(lvl, "start")
        return _ListLevel(_val(lvl, "numFmt") or "bullet", _val(lvl, "lvlText") or "", int(start) if start and start.isdigit() else 1)

    def _list_level(self, num_id: str, ilvl: int) -> _ListLevel:
        abs_id, overrides = self.nums.get(num_id, ("", {}))
        if ilvl in overrides:
            return overrides[ilvl]
        return self.abstracts.get(abs_id, {}).get(ilvl, _ListLevel())

    def _style_chain(self, style_id: str | None) -> list:
        chain = []
        seen = set()
        while style_id and style_id not in seen and style_id in self.styles:
            seen.add(style_id)
            s = self.styles[style_id]
            chain.append(s)
            style_id = _val(s, "basedOn")
        return chain

    def _rpr_chain(self, rpr, run_style: str | None, para_style: str | None) -> list:
        chain = [rpr] if rpr is not None else []
        for s in self._style_chain(run_style):
            r = s.find(_w("rPr"))
            if r is not None:
                chain.append(r)
        for s in self._style_chain(para_style):
            r = s.find(_w("rPr"))
            if r is not None:
                chain.append(r)
        if self.default_rpr is not None:
            chain.append(self.default_rpr)
        return chain

    def _ppr_chain(self, ppr, para_style: str | None) -> list:
        chain = [ppr] if ppr is not None else []
        for s in self._style_chain(para_style):
            p = s.find(_w("pPr"))
            if p is not None:
                chain.append(p)
        if self.default_ppr is not None:
            chain.append(self.default_ppr)
        return chain

    @staticmethod
    def _first(chain: list, fn):
        for el in chain:
            v = fn(el)
            if v is not None:
                return v
        return None

    def _font_name(self, rfonts) -> str | None:
        if rfonts is None:
            return None
        name = rfonts.get(qn("w:ascii")) or rfonts.get(qn("w:hAnsi"))
        if name:
            return name
        theme = rfonts.get(qn("w:asciiTheme")) or rfonts.get(qn("w:hAnsiTheme"))
        if theme:
            return self.theme_fonts.get("major" if theme.startswith("major") else "minor")
        return None

    def char_format(self, rpr, run_style: str | None, para_style: str | None) -> QTextCharFormat:
        chain = self._rpr_chain(rpr, run_style, para_style)
        cf = QTextCharFormat()
        b = self._first(chain, lambda e: _onoff(e, "b"))
        if b is not None:
            cf.setFontWeight(QFont.Weight.Bold if b else QFont.Weight.Normal)
        i = self._first(chain, lambda e: _onoff(e, "i"))
        if i is not None:
            cf.setFontItalic(i)
        u = self._first(chain, lambda e: _val(e, "u"))
        if u is not None:
            cf.setFontUnderline(u != "none")
        s = self._first(chain, lambda e: _onoff(e, "strike") or _onoff(e, "dstrike"))
        if s:
            cf.setFontStrikeOut(True)
        sz = self._first(chain, lambda e: _val(e, "sz"))
        if sz:
            try:
                cf.setFontPointSize(int(sz) / 2)
            except ValueError:
                pass
        name = self._first(chain, lambda e: self._font_name(e.find(_w("rFonts"))))
        if name:
            cf.setFontFamilies([name])
        color = self._first(chain, lambda e: _val(e, "color"))
        if color and color != "auto" and len(color) == 6:
            cf.setForeground(QBrush(QColor("#" + color)))
        hl = self._first(chain, lambda e: _val(e, "highlight"))
        if hl and hl in HIGHLIGHT:
            cf.setBackground(QBrush(QColor(HIGHLIGHT[hl])))
        else:
            shd = self._first(chain, lambda e: _val(e, "shd", "w:fill"))
            if shd and shd != "auto" and len(shd) == 6:
                cf.setBackground(QBrush(QColor("#" + shd)))
        va = self._first(chain, lambda e: _val(e, "vertAlign"))
        if va == "superscript":
            cf.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSuperScript)
        elif va == "subscript":
            cf.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSubScript)
        return cf

    # ------------------------------------------------------------- reading
    def read(self) -> QTextDocument:
        qdoc = QTextDocument()
        self.qdoc = qdoc
        base = self.char_format(None, None, self.default_pstyle)
        font = QFont(base.fontFamilies()[0] if base.fontFamilies() else "Calibri")
        font.setPointSizeF(base.fontPointSize() or 11)
        qdoc.setDefaultFont(font)
        qdoc.setDocumentMargin(24)
        cursor = QTextCursor(qdoc)
        self._container(self.doc.element.body, cursor)
        for number, _z, f in sorted(self.pending_floats, key=lambda t: t[1]):
            block = qdoc.findBlockByNumber(number)
            f.anchor = QTextCursor(block if block.isValid() else qdoc.lastBlock())
            self.session.floats.append(f)
        try:
            self._read_page_setup()
        except Exception as exc:  # noqa: BLE001 - page setup is cosmetic; never block opening
            log.warning("page setup not read: %s", exc)
        try:
            self._read_columns()
        except Exception as exc:  # noqa: BLE001 - columns are layout; the text is already there
            log.warning("columns not read: %s", exc)
        qdoc.setModified(False)
        qdoc.clearUndoRedoStacks()
        return qdoc

    def _iter_blocks(self, parent):
        for child in parent:
            tag = etree.QName(child).localname if isinstance(child.tag, str) else ""
            if tag in ("sdt",):
                content = child.find(_w("sdtContent"))
                if content is not None:
                    yield from self._iter_blocks(content)
            elif tag == "customXml":
                yield from self._iter_blocks(child)
            elif tag in ("commentRangeStart", "commentRangeEnd"):
                self._comment_mark(child)
            elif tag in ("sectPr", "tcPr", "trPr", "tblPr", "bookmarkStart", "bookmarkEnd", "proofErr", "permStart", "permEnd",
                         ""):
                continue
            else:
                yield tag, child

    def _container(self, parent, cursor: QTextCursor) -> QTextCursor:
        fresh = True
        for tag, child in self._iter_blocks(parent):
            if tag == "p":
                cursor = self._paragraph(child, cursor, fresh)
                fresh = False
            elif tag == "tbl":
                cursor = self._table(child, cursor, fresh)
                fresh = True
            else:
                # Unknown block-level content (altChunk, moveFromRangeStart ...): keep verbatim.
                self._start_block(cursor, fresh, QTextBlockFormat(), QTextCharFormat())
                fresh = False
                self._insert_object(cursor, "block", child, tr('Nội dung được giữ nguyên ({tag})', tag=tag))
        return cursor

    @staticmethod
    def _start_block(cursor: QTextCursor, fresh: bool, bf: QTextBlockFormat, cf: QTextCharFormat) -> None:
        if fresh:
            cursor.setBlockFormat(bf)
            # merge (not set): in a table cell the first block's char format carries the cell's span
            cursor.mergeBlockCharFormat(cf)
            cursor.setCharFormat(cf)
        else:
            cursor.insertBlock(bf, cf)

    def _paragraph(self, p, cursor: QTextCursor, fresh: bool) -> QTextCursor:
        ppr = p.find(_w("pPr"))
        pstyle = _val(ppr, "pStyle") or self.default_pstyle
        chain = self._ppr_chain(ppr, pstyle)
        bf = QTextBlockFormat()
        jc = self._first(chain, lambda e: _val(e, "jc"))
        align = {"center": Qt.AlignmentFlag.AlignHCenter, "right": Qt.AlignmentFlag.AlignRight,
                 "end": Qt.AlignmentFlag.AlignRight, "both": Qt.AlignmentFlag.AlignJustify,
                 "distribute": Qt.AlignmentFlag.AlignJustify}.get(jc or "", Qt.AlignmentFlag.AlignLeft)
        bf.setAlignment(align)
        ind = self._first(chain, lambda e: e.find(_w("ind")))
        num_id, ilvl = self._num(chain)
        if ind is not None and not num_id:
            left = ind.get(qn("w:left")) or ind.get(qn("w:start"))
            if left:
                bf.setLeftMargin(twips_to_px(left))
            right = ind.get(qn("w:right")) or ind.get(qn("w:end"))
            if right:
                bf.setRightMargin(twips_to_px(right))
            if ind.get(qn("w:firstLine")):
                bf.setTextIndent(twips_to_px(ind.get(qn("w:firstLine"))))
            elif ind.get(qn("w:hanging")):
                bf.setTextIndent(-twips_to_px(ind.get(qn("w:hanging"))))
        spacing = [e.find(_w("spacing")) for e in chain if e.find(_w("spacing")) is not None]
        before = self._first(spacing, lambda e: e.get(qn("w:before")))
        after = self._first(spacing, lambda e: e.get(qn("w:after")))
        line = self._first(spacing, lambda e: e.get(qn("w:line")))
        rule = self._first(spacing, lambda e: e.get(qn("w:lineRule"))) or "auto"
        if before:
            bf.setTopMargin(twips_to_px(before))
        if after:
            bf.setBottomMargin(twips_to_px(after))
        if line:
            try:
                if rule == "auto":
                    bf.setLineHeight(int(line) / 240 * 100, QTextBlockFormat.LineHeightTypes.ProportionalHeight.value)
                elif rule == "exact":
                    bf.setLineHeight(twips_to_px(line), QTextBlockFormat.LineHeightTypes.FixedHeight.value)
                else:
                    bf.setLineHeight(twips_to_px(line), QTextBlockFormat.LineHeightTypes.MinimumHeight.value)
            except ValueError:
                pass
        shd_fill = _val(ppr, "shd", "w:fill") if ppr is not None else None
        if shd_fill and shd_fill != "auto" and len(shd_fill) == 6:
            bf.setBackground(QBrush(QColor("#" + shd_fill)))
        if self._first(chain, lambda e: _onoff(e, "suppressLineNumbers")):
            bf.setProperty(PROP_NO_LN, True)
        if self._first(chain, lambda e: _onoff(e, "pageBreakBefore")):
            bf.setPageBreakPolicy(QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore)
        level = self._heading_level(pstyle, chain)
        if level:
            bf.setHeadingLevel(level)
        pid = self.session.keep_ppr(ppr)
        if pid is not None:
            bf.setProperty(PROP_PPR, pid)
        if pstyle:
            bf.setProperty(PROP_STYLE, pstyle)
        mark_rpr = ppr.find(_w("rPr")) if ppr is not None else None
        cf = self.char_format(mark_rpr, None, pstyle)
        self._start_block(cursor, fresh, bf, cf)
        if num_id:
            self._attach_list(cursor, num_id, ilvl)
        self._inline(p, cursor, pstyle, None)
        sect = ppr.find(_w("sectPr")) if ppr is not None else None
        if sect is not None and cursor.currentFrame() is self.qdoc.rootFrame():
            self.sect_marks.append((cursor.block().blockNumber(), sect, pid))
        if ppr is not None and self._is_toc_entry(ppr, cursor.block().text()):
            mark = QTextBlockFormat()
            mark.setProperty(PROP_TOC, "entry")
            cursor.mergeBlockFormat(mark)
        return cursor

    @staticmethod
    def _is_toc_entry(ppr, text: str) -> bool:
        """Table-of-contents line written by MiniWriter: right dot-leader tab, 'text<TAB>page'."""
        tabs = ppr.find(_w("tabs"))
        if tabs is None or "\ufffc" in text or not re.fullmatch(r"[^\t]+\t\d+", text):
            return False
        return any(t.get(qn("w:val")) in ("right", "end") and t.get(qn("w:leader")) == "dot" for t in tabs)

    # ---------------------------------------------------------- page setup
    @staticmethod
    def _col_settings(sect) -> co.ColumnSettings | None:
        cols = sect.find(_w("cols")) if sect is not None else None
        if cols is None:
            return None
        try:
            n = int(cols.get(qn("w:num")) or 1)
        except ValueError:
            return None
        if n < 2:
            return None
        n = min(n, co.MAX_COLUMNS)
        space = cols.get(qn("w:space"))
        gap = twips_to_px(space) if space else co.DEFAULT_GAP
        widths = []
        if cols.get(qn("w:equalWidth")) in ("0", "false", "off"):
            for c in cols.findall(_w("col"))[:n]:
                try:
                    widths.append(float(c.get(qn("w:w")) or 0))
                except ValueError:
                    widths = []
                    break
            if len(widths) != n or not all(widths):
                widths = []
        return co.ColumnSettings(n, gap, cols.get(qn("w:sep")) in ("1", "true", "on"), widths)

    def _read_columns(self) -> None:
        """Sections set in several columns (w:cols num > 1) become column blocks."""
        qdoc = self.qdoc
        body = self.doc.element.body
        marks = list(self.sect_marks) + [(None, body.find(_w("sectPr")), None)]
        ranges = []
        start = 0
        for number, sect, pid in marks:
            if number is None:
                end = qdoc.characterCount() - 1
            else:
                blk = qdoc.findBlockByNumber(number)
                end = blk.position() + blk.length() - 1
            st = self._col_settings(sect)
            if st is not None and end > start:
                ranges.append((start, end, st, sect, pid, number is None))
            start = end + 1
        body_w = self.session.page.body_width_px
        for a, b, st, sect, pid, is_body in reversed(ranges):
            ca, cb = QTextCursor(qdoc), QTextCursor(qdoc)
            ca.setPosition(min(a, qdoc.characterCount() - 1))
            cb.setPosition(min(b, qdoc.characterCount() - 1))
            if ca.currentFrame() is not qdoc.rootFrame() or cb.currentFrame() is not qdoc.rootFrame():
                continue        # a section that starts or ends with a table keeps its original layout
            if is_body:
                # a trailing empty paragraph belongs after the columns
                last = qdoc.lastBlock()
                if not last.text() and last.position() > a and last.position() - 1 >= a:
                    b = last.position() - 1
                    if QTextCursor(qdoc.findBlock(b)).currentFrame() is not qdoc.rootFrame():
                        continue
            table = co.make_columns(qdoc, a, b, st, body_w)
            sid = self.session.next_id()
            self.session.col_sects[sid] = copy.deepcopy(sect)
            fmt = table.format()
            fmt.setProperty(co.PROP_COL_SECT, sid)
            table.setFormat(fmt)
            if pid is not None and pid in self.session.ppr:
                ppr = self.session.ppr[pid]
                old = ppr.find(_w("sectPr"))
                if old is not None:
                    ppr.remove(old)
        if ranges:
            self.session.col_body_reset = True

    def _read_page_setup(self) -> None:
        page = self.session.page
        sections = self.doc.sections
        if not len(sections):
            return
        for s in sections:
            ln = s._sectPr.find(_w("lnNumType"))
            if ln is not None:
                try:
                    page.ln_count_by = max(1, int(ln.get(qn("w:countBy")) or 1))
                    page.ln_start = int(ln.get(qn("w:start")) or 0) + 1
                    dist = ln.get(qn("w:distance"))
                    page.ln_distance_mm = float(dist) * 25.4 / 1440 if dist else 0.0
                except ValueError:
                    pass
                page.ln_mode = {"continuous": "continuous", "newSection": "section"}.get(
                    ln.get(qn("w:restart")) or "newPage", "page")
                break
        sec = sections[0]
        emu_mm = 36000.0
        if sec.page_width and sec.page_height:
            page.width_mm = sec.page_width / emu_mm
            page.height_mm = sec.page_height / emu_mm
        for attr in ("top", "bottom", "left", "right"):
            v = getattr(sec, f"{attr}_margin")
            if v is not None:
                setattr(page, f"{attr}_mm", max(0.0, v / emu_mm))
        bg = self.doc.element.find(qn("w:background"))
        if bg is not None:
            color = bg.get(qn("w:color"))
            if color and len(color) == 6 and color.lower() != "auto":
                page.color = "#" + color.upper()
        header_text, h_ok, h_num, h_fmt = _hf_summary(sec.header)
        footer_text, f_ok, f_num, f_fmt = _hf_summary(sec.footer)
        page.header_text = header_text
        page.footer_text = footer_text
        for attr in ("header", "footer"):
            v = getattr(sec, f"{attr}_distance")
            if v is not None:
                setattr(page, f"{attr}_mm", max(0.0, v / emu_mm))
        try:
            page.title_pg = bool(sec.different_first_page_header_footer)
            page.even_odd = bool(self.doc.settings.odd_and_even_pages_header_footer)
        except Exception:  # noqa: BLE001 - unusual settings part: keep one header for all pages
            page.title_pg = page.even_odd = False
        for flag, prefix, head, foot in ((page.title_pg, "first_", "first_page_header", "first_page_footer"),
                                         (page.even_odd, "even_", "even_page_header", "even_page_footer")):
            if not flag:
                continue
            t_h, ok_h, _n, _f = _hf_summary(getattr(sec, head))
            t_f, ok_f, _n, _f = _hf_summary(getattr(sec, foot))
            setattr(page, f"{prefix}header_text", t_h)
            setattr(page, f"{prefix}footer_text", t_f)
            h_ok, f_ok = h_ok and ok_h, f_ok and ok_f
        if f_num != "none":
            page.page_numbers, page.page_number_format = f"footer-{f_num}", f_fmt
        elif h_num != "none":
            page.page_numbers, page.page_number_format = f"header-{h_num}", h_fmt
        else:
            page.page_numbers = "none"
        page.header_editable = h_ok and f_ok

    def _num(self, chain) -> tuple[str | None, int]:
        for e in chain:
            numpr = e.find(_w("numPr"))
            if numpr is not None:
                nid = _val(numpr, "numId")
                ilvl = _val(numpr, "ilvl")
                if nid is None and ilvl is not None:
                    continue
                if not nid or nid == "0":
                    return None, 0
                return nid, int(ilvl) if ilvl and ilvl.isdigit() else 0
        return None, 0

    def _heading_level(self, pstyle: str | None, chain) -> int:
        for s in self._style_chain(pstyle):
            name = (_val(s, "name") or "").lower()
            if name.startswith("heading ") and name[8:].isdigit():
                return min(6, int(name[8:]))
        lvl = self._first(chain, lambda e: _val(e, "outlineLvl"))
        if lvl and lvl.isdigit() and int(lvl) < 6:
            return int(lvl) + 1
        return 0

    def _attach_list(self, cursor: QTextCursor, num_id: str, ilvl: int) -> None:
        key = (num_id, ilvl)
        lst = self.lists.get(key)
        if lst is not None:
            lst.add(cursor.block())
            return
        lvl = self._list_level(num_id, ilvl)
        fmt = QTextListFormat()
        if lvl.fmt == "bullet" or lvl.fmt not in LIST_STYLES:
            if lvl.text in ("o", "◦"):
                fmt.setStyle(QTextListFormat.Style.ListCircle)
            elif lvl.text in ("§", "▪", "■", "\uf0a7"):
                fmt.setStyle(QTextListFormat.Style.ListSquare)
            else:
                fmt.setStyle(QTextListFormat.Style.ListDisc)
        else:
            fmt.setStyle(LIST_STYLES[lvl.fmt])
            fmt.setStart(lvl.start)
            if lvl.text.endswith(")"):
                fmt.setNumberSuffix(")")
        fmt.setIndent(ilvl + 1)
        fmt.setProperty(PROP_NUM, f"{num_id}:{ilvl}")
        self.lists[key] = cursor.createList(fmt)

    # ------------------------------------------------------------- inline
    def _inline(self, parent, cursor: QTextCursor, pstyle: str | None, href: str | None) -> None:
        for child in parent:
            if not isinstance(child.tag, str):
                continue
            q = etree.QName(child)
            tag = q.localname
            if q.namespace == NS_M:
                self._equation(child, cursor, pstyle)
            elif tag == "r":
                self._run(child, cursor, pstyle, href)
            elif tag == "hyperlink":
                rid = child.get(qn("r:id"))
                link = None
                if rid and rid in self.part.rels:
                    rel = self.part.rels[rid]
                    link = rel.target_ref if rel.is_external else None
                anchor = child.get(qn("w:anchor"))
                if not link and anchor:
                    link = "#" + anchor
                self._inline(child, cursor, pstyle, link or href)
            elif tag in ("ins", "smartTag", "customXml", "dir", "bdo", "moveTo"):
                self._inline(child, cursor, pstyle, href)
            elif tag == "sdt":
                if control_info(child) is not None:
                    self._preview_object(cursor, child, control_image(child, self._font(child, pstyle)),
                                         tr("Điều khiển nội dung"))
                    continue
                content = child.find(_w("sdtContent"))
                if content is not None:
                    self._inline(content, cursor, pstyle, href)
            elif tag == "fldSimple":
                text = "".join(t.text or "" for t in child.iter(_w("t"))) or tr('[trường]')
                self._preview_object(cursor, child, text_image(text, self._font(child, pstyle)),
                                     tr("Trường: {v}", v=(child.get(_w("instr")) or "").strip()))
            elif tag in ("commentRangeStart", "commentRangeEnd"):
                self._comment_mark(child)
            elif tag in ("pPr", "del", "moveFrom", "bookmarkStart", "bookmarkEnd", "proofErr", "permStart",
                         "permEnd", "moveFromRangeStart", "moveFromRangeEnd",
                         "moveToRangeStart", "moveToRangeEnd"):
                continue
            else:
                self._insert_object(cursor, "pchild", child, f"[{tag}]", text_hint=True)

    def _font(self, el, pstyle: str | None) -> QFont:
        """Font of the first run inside *el* (for previews of fields and controls)."""
        r = el.find(f".//{_w('r')}")
        rpr = r.find(_w("rPr")) if r is not None else None
        cf = self.char_format(rpr, _val(rpr, "rStyle"), pstyle)
        f = QFont(cf.fontFamilies()[0] if cf.fontFamilies() else self.qdoc.defaultFont().family())
        f.setPointSizeF(cf.fontPointSize() or self.qdoc.defaultFont().pointSizeF() or 11)
        f.setBold(cf.fontWeight() >= QFont.Weight.DemiBold)
        return f

    def _preview_object(self, cursor: QTextCursor, element, img: QImage, tip: str) -> str:
        name = self.session.keep_object("pchild", element, tip)
        self.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), img)
        w, h = display_size(img)
        fmt = QTextImageFormat()
        fmt.setName(name)
        fmt.setWidth(w)
        fmt.setHeight(h)
        fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignBaseline)
        fmt.setToolTip(tip)
        cursor.insertImage(fmt)
        return name

    def _equation(self, el, cursor: QTextCursor, pstyle: str | None) -> None:
        from minioffice.modules.writer import equation

        node = equation.from_omml(el)
        if node is None:
            self._insert_object(cursor, "pchild", el, tr('Công thức toán'), text_hint=True)
            return
        size = self.char_format(None, None, pstyle).fontPointSize() or 11
        try:
            img = equation.render(node, size)
        except Exception as exc:  # noqa: BLE001 - never block opening because of a formula
            log.warning("equation not drawn: %s", exc)
            self._insert_object(cursor, "pchild", el, tr('Công thức toán'), text_hint=True)
            return
        self._preview_object(cursor, el, img, tr("Phương trình (nhấp đúp để sửa)"))

    def _run(self, r, cursor: QTextCursor, pstyle: str | None, href: str | None) -> None:
        rpr = r.find(_w("rPr"))
        rstyle = _val(rpr, "rStyle")
        cf = self.char_format(rpr, rstyle, pstyle)
        rid = self.session.keep_rpr(rpr)
        if rid is not None:
            cf.setProperty(PROP_RPR, rid)
        if self.active_comments:
            cf.setProperty(PROP_COMMENT, self.active_comments[-1])
        if href:
            cf.setAnchor(True)
            cf.setAnchorHref(href)
            if not cf.hasProperty(QTextFormat.Property.ForegroundBrush):
                cf.setForeground(QBrush(QColor("#0563C1")))
            cf.setFontUnderline(True)
        # Field characters and instructions are kept as tiny markers so fields survive.
        if r.find(_w("fldChar")) is not None or r.find(_w("instrText")) is not None:
            self._insert_object(cursor, "run", r, "", marker=True)
            return
        buf: list[str] = []

        def flush() -> None:
            if buf:
                cursor.insertText("".join(buf), cf)
                buf.clear()

        for child in r:
            if not isinstance(child.tag, str):
                continue
            tag = etree.QName(child).localname
            if tag == "t":
                buf.append(child.text or "")
            elif tag == "tab":
                buf.append("\t")
            elif tag in ("br", "cr"):
                btype = child.get(qn("w:type"))
                if btype in ("page", "column"):
                    flush()
                    self._insert_object(cursor, "run", self._wrap_run(rpr, child),
                                        tr('— Ngắt trang —') if btype == "page" else tr('— Ngắt cột —'), fixed=(110, 16))
                else:
                    buf.append("\u2028")
            elif tag == "noBreakHyphen":
                buf.append("\u2011")
            elif tag == "softHyphen":
                buf.append("\u00ad")
            elif tag in ("rPr", "lastRenderedPageBreak", "delText"):
                continue
            elif tag == "commentReference" and (child.get(_w("id")) or "") in self.comment_ids:
                flush()  # MiniWriter shows the comment itself; the reference is written again on save
                continue
            elif tag == "drawing" and self._float_drawing(child, rpr, cursor):
                flush()
            elif tag in ("drawing", "pict"):
                flush()
                self._drawing(child, rpr, cursor, cf)
            elif tag == "AlternateContent" and self._float_textbox(child, cursor):
                flush()
            else:
                flush()
                label = _PRESERVE_RUN_LABEL.get(tag, f"[{tag}]")
                fixed = (90, 18) if tag != "object" else None
                self._insert_object(cursor, "run", self._wrap_run(rpr, child), label, fixed=fixed)
        flush()

    @staticmethod
    def _wrap_run(rpr, child):
        r = etree.Element(_w("r"))
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
        r.append(copy.deepcopy(child))
        return r

    def _extent_px(self, el) -> tuple[float, float]:
        ext = el.find(f".//{{{NS_WP}}}extent")
        if ext is not None:
            try:
                return int(ext.get("cx")) / EMU_PER_PX, int(ext.get("cy")) / EMU_PER_PX
            except (TypeError, ValueError):
                pass
        shape = el.find(f".//{{{NS_V}}}shape")
        if shape is not None:
            style = shape.get("style", "")
            dims = {}
            for part in style.split(";"):
                if ":" in part:
                    k, v = part.split(":", 1)
                    v = v.strip()
                    try:
                        if v.endswith("pt"):
                            dims[k.strip()] = float(v[:-2]) * 96 / 72
                        elif v.endswith("in"):
                            dims[k.strip()] = float(v[:-2]) * 96
                        elif v.endswith("px"):
                            dims[k.strip()] = float(v[:-2])
                    except ValueError:
                        pass
            if "width" in dims and "height" in dims:
                return dims["width"], dims["height"]
        return 160.0, 60.0

    def _drawing(self, el, rpr, cursor: QTextCursor, cf: QTextCharFormat) -> None:
        tag = etree.QName(el).localname
        w, h = self._extent_px(el)
        blip = el.find(f".//{{{NS_A}}}blip")
        imagedata = el.find(f".//{{{NS_V}}}imagedata")
        is_picture = (blip is not None and el.find(f".//{{{NS_PIC}}}pic") is not None) or \
                     (tag == "pict" and imagedata is not None and el.find(f".//{{{NS_V}}}textbox") is None)
        rid = None
        if blip is not None:
            rid = blip.get(qn("r:embed"))
        elif imagedata is not None:
            rid = imagedata.get(qn("r:id"))
        if is_picture and rid and rid in self.part.rels and not self.part.rels[rid].is_external:
            ipart = self.part.related_parts[rid]
            blob = ipart.blob
            name = f"{IMG_PREFIX}{self.session.next_id()}"
            self.session.images[name] = ImageEntry(blob, Path(str(ipart.partname)).name,
                                                   self._wrap_run(rpr, el), w, h)
            img = QImage.fromData(blob)
            if img.isNull():
                img = placeholder_image(tr('Hình ảnh ({v})', v=Path(str(ipart.partname)).suffix.upper()[1:]), w, h)
            self.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), img)
            doc_pr = el.find(f".//{{{NS_WP}}}docPr")
            spec = spec_from_descr(doc_pr.get("descr") if doc_pr is not None else None)
            if spec is not None:
                self.session.specs[name] = spec
            if doc_pr is not None:
                entry = self.session.images[name]
                entry.title = doc_pr.get("title") or ""
                entry.descr = (doc_pr.get("descr") or "") if spec is None else None
            fmt = QTextImageFormat()
            fmt.merge(cf)
            fmt.setObjectType(QTextFormat.ObjectTypes.ImageObject)
            fmt.setName(name)
            fmt.setWidth(w)
            fmt.setHeight(h)
            cursor.insertImage(fmt)
            return
        if el.find(".//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart") is not None:
            label = tr('Biểu đồ (giữ nguyên)')
        elif el.find(".//{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds") is not None:
            label = tr('SmartArt (giữ nguyên)')
        else:
            texts = "".join(t.text or "" for t in el.iter(_w("t")))[:60]
            label = tr('Hộp văn bản: {texts}', texts=texts) if texts else tr('Hình vẽ (giữ nguyên)')
        self._insert_object(cursor, "run", self._wrap_run(rpr, el), label, size=(w, h))

    def _float_drawing(self, el, rpr, cursor: QTextCursor) -> bool:
        """A picture "in front of / behind the text" becomes a floating object. False: not one."""
        from minioffice.modules.writer import docx_floats

        info = docx_floats.anchor_info(el)
        if info is None or el.find(f".//{{{NS_PIC}}}pic") is None:
            return False
        blip = el.find(f".//{{{NS_A}}}blip")
        rid = blip.get(qn("r:embed")) if blip is not None else None
        if not rid or rid not in self.part.rels or self.part.rels[rid].is_external:
            return False
        ipart = self.part.related_parts[rid]
        img = QImage.fromData(ipart.blob)
        if img.isNull():
            return False   # shown as an inline placeholder instead, and kept unchanged
        name = f"{IMG_PREFIX}{self.session.next_id()}"
        entry = ImageEntry(ipart.blob, Path(str(ipart.partname)).name, self._wrap_run(rpr, el), info["w"], info["h"])
        doc_pr = el.find(f".//{{{NS_WP}}}docPr")
        spec = spec_from_descr(doc_pr.get("descr") if doc_pr is not None else None)
        if doc_pr is not None:
            entry.title = doc_pr.get("title") or ""
            entry.descr = (doc_pr.get("descr") or "") if spec is None else None
        if spec is not None:
            self.session.specs[name] = spec
            entry.drawing = None   # MiniOffice drawing: written again from its settings
        self.session.images[name] = entry
        self.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), img)
        self._add_float(name, info, cursor)
        return True

    def _float_textbox(self, alt, cursor: QTextCursor) -> bool:
        """A text box written by MiniOffice (its settings are in the description) becomes a floating text box.
        Text boxes from other programs stay preserved objects."""
        from minioffice.modules.writer import docx_floats
        from minioffice.modules.writer.insert_objects import render_spec

        found = docx_floats.textbox_choice(alt)
        if found is None:
            return False
        drawing, descr = found
        spec = spec_from_descr(descr)
        info = docx_floats.anchor_info(drawing)
        if spec is None or spec.get("kind") != "textbox" or info is None:
            return False
        from minioffice.modules.writer.insert_objects import rich_text

        rich = docx_floats.rich_from_txbx(drawing, spec)
        if rich:   # the text and its formatting may have been edited in Word
            spec["rich"] = rich
            spec["text"] = rich_text(rich)
        spec["w"], spec["h"] = round(info["w"]), round(info["h"])
        img = render_spec(spec)
        from minioffice.modules.writer.docx_writer import _image_png_bytes

        name = f"{IMG_PREFIX}{self.session.next_id()}"
        self.session.images[name] = ImageEntry(_image_png_bytes(img), "textbox.png", None, info["w"], info["h"],
                                               title=info.get("title") or "")
        self.session.specs[name] = spec
        self.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), img)
        self._add_float(name, info, cursor)
        return True

    def _add_float(self, name: str, info: dict, cursor: QTextCursor) -> None:
        f = FloatObject(name, None, info["x"], info["y"], info["w"], info["h"], info["rot"], info["behind"],
                        info["x_rel"], info["y_rel"], bool(info.get("hidden")))
        self.pending_floats.append((cursor.blockNumber(), info["z"], f))

    def _insert_object(self, cursor: QTextCursor, kind: str, element, label: str, *, marker: bool = False,
                       text_hint: bool = False, fixed: tuple[int, int] | None = None,
                       size: tuple[float, float] | None = None) -> None:
        name = self.session.keep_object(kind, element, label)
        if marker:
            w, h = 3, 14
        elif fixed:
            w, h = fixed
        elif size:
            w, h = min(size[0], 620), min(size[1], 800)
            w, h = max(w, 60), max(h, 20)
        elif text_hint:
            w, h = min(600, 14 + 7 * len(label)), 20
        else:
            w, h = 160, 40
        img = placeholder_image(label, w, h, marker=marker)
        self.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), img)
        fmt = QTextImageFormat()
        fmt.setName(name)
        fmt.setWidth(w)
        fmt.setHeight(h)
        fmt.setToolTip(label or tr('Trường (field)'))
        cursor.insertImage(fmt)

    # -------------------------------------------------------------- tables
    def _table(self, tbl, cursor: QTextCursor, fresh: bool) -> QTextCursor:
        grid = [int(g.get(qn("w:w"), "0") or 0) for g in tbl.findall(f"{_w('tblGrid')}/{_w('gridCol')}")]
        rows = tbl.findall(_w("tr"))
        origins: dict[tuple[int, int], tuple[object, int, int]] = {}  # (r,c) -> (tc, rowspan, colspan)
        vopen: dict[int, tuple[int, int]] = {}  # col -> origin
        ncols = len(grid)
        for r, row_el in enumerate(rows):
            c = int(_val(row_el.find(_w("trPr")), "gridBefore") or 0) if row_el.find(_w("trPr")) is not None else 0
            for tc in row_el.findall(_w("tc")):
                tcpr = tc.find(_w("tcPr"))
                span = int(_val(tcpr, "gridSpan") or 1) if tcpr is not None else 1
                vm = tcpr.find(_w("vMerge")) if tcpr is not None else None
                if vm is not None and vm.get(qn("w:val")) != "restart" and c in vopen:
                    orow, ocol = vopen[c]
                    t, rs, cs = origins[(orow, ocol)]
                    origins[(orow, ocol)] = (t, r - orow + 1, cs)
                else:
                    origins[(r, c)] = (tc, 1, span)
                    if vm is not None:
                        vopen[c] = (r, c)
                    else:
                        vopen.pop(c, None)
                c += span
            ncols = max(ncols, c)
        nrows = max(1, len(rows))
        ncols = max(1, ncols)
        tf = QTextTableFormat()
        tf.setBorder(1)
        tf.setBorderBrush(QBrush(QColor("#9aa4b2")))
        tf.setBorderCollapse(True)
        tf.setCellPadding(4)
        tf.setCellSpacing(0)
        if grid and len(grid) == ncols and all(grid):
            tf.setColumnWidthConstraints([QTextLength(QTextLength.Type.FixedLength, g / 15) for g in grid])
        else:
            tf.setWidth(QTextLength(QTextLength.Type.PercentageLength, 100))
        tblpr = tbl.find(_w("tblPr"))
        if tblpr is not None:
            jc = _val(tblpr, "jc")
            if jc in ("center", "right", "end"):
                tf.setAlignment(Qt.AlignmentFlag.AlignHCenter if jc == "center" else Qt.AlignmentFlag.AlignRight)
            borders = tblpr.find(_w("tblBorders"))
            if borders is not None and len(borders) and all(b.get(qn("w:val")) in ("nil", "none") for b in borders):
                tf.setBorder(0)
                tf.setBorderStyle(QTextTableFormat.BorderStyle.BorderStyle_None)
            _table_props(tblpr, tf)
        heads = 0
        for row_el in rows:
            trpr = row_el.find(_w("trPr"))
            if trpr is None or trpr.find(_w("tblHeader")) is None or \
                    trpr.find(_w("tblHeader")).get(qn("w:val")) in ("0", "false"):
                break
            heads += 1
        if heads:
            tf.setHeaderRowCount(heads)
        tid = self.session.next_id()
        self.session.tbl[tid] = {
            "tbl": copy.deepcopy(tbl),
            "cells": {k: copy.deepcopy(v[0].find(_w("tcPr"))) for k, v in origins.items()},
            "ncols": ncols,
        }
        tf.setProperty(PROP_TBL, tid)
        if fresh:
            bf = cursor.blockFormat()
            bf.setProperty(PROP_SPACER, True)
            cursor.setBlockFormat(bf)
        table = cursor.insertTable(nrows, ncols, tf)
        for (r, c), (_tc, rs, cs) in origins.items():
            if rs > 1 or cs > 1:
                table.mergeCells(r, c, min(rs, nrows - r), min(cs, ncols - c))
        for (r, c), (tc, _rs, _cs) in origins.items():
            cell = table.cellAt(r, c)
            tcpr = tc.find(_w("tcPr"))
            fill = _val(tcpr, "shd", "w:fill") if tcpr is not None else None
            if fill and fill != "auto" and len(fill) == 6:
                cfmt = cell.format().toTableCellFormat()
                cfmt.setBackground(QBrush(QColor("#" + fill)))
                cell.setFormat(cfmt)
            va = _val(tcpr, "vAlign") if tcpr is not None else None
            if va in ("center", "bottom"):
                cfmt = cell.format().toTableCellFormat()
                cfmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignMiddle if va == "center"
                                          else QTextCharFormat.VerticalAlignment.AlignBottom)
                cell.setFormat(cfmt)
            ccur = cell.firstCursorPosition()
            self._container(tc, ccur)
        _table_cells(tbl, table, origins, rows)
        after = table.lastCursorPosition()
        after.movePosition(QTextCursor.MoveOperation.NextBlock)
        return after


def _twips_px(el, attr: str = "w") -> float | None:
    try:
        return int(el.get(qn("w:" + attr))) / 15
    except (TypeError, ValueError):
        return None


def _margins(el) -> list[float | None]:
    out = []
    for names in (("top",), ("left", "start"), ("bottom",), ("right", "end")):
        v = None
        for n in names:
            side = el.find(_w(n))
            if side is not None and side.get(qn("w:type"), "dxa") == "dxa":
                v = _twips_px(side)
                break
        out.append(v)
    return out


def _table_props(tblpr, tf: QTextTableFormat) -> None:
    """Indent, default cell margins, style options and alternative text of a w:tbl."""
    from minioffice.modules.writer import table_advanced as ta

    ind = tblpr.find(_w("tblInd"))
    if ind is not None and ind.get(qn("w:type"), "dxa") == "dxa":
        v = _twips_px(ind)
        if v:
            tf.setLeftMargin(max(-200.0, min(400.0, v)))
    mar = tblpr.find(_w("tblCellMar"))
    if mar is not None:
        vals = _margins(mar)
        t, left, b, r = (v if v is not None else d for v, d in zip(vals, (0.0, 7.2, 0.0, 7.2)))
        tf.setProperty(ta.PROP_TBL_MAR, f"{t:g},{left:g},{b:g},{r:g}")
        tf.setCellPadding((t + left + b + r) / 4)
    look = tblpr.find(_w("tblLook"))
    if look is not None:
        def flag(name: str, bit: int) -> bool:
            v = look.get(qn("w:" + name))
            if v is not None:
                return v in ("1", "true", "on")
            try:
                return bool(int(look.get(qn("w:val"), "0"), 16) & bit)
            except ValueError:
                return False
        bits = 0
        bits |= ta.LOOK_HEADER if flag("firstRow", 0x20) else 0
        bits |= ta.LOOK_TOTAL if flag("lastRow", 0x40) else 0
        bits |= ta.LOOK_FIRST_COL if flag("firstColumn", 0x80) else 0
        bits |= ta.LOOK_LAST_COL if flag("lastColumn", 0x100) else 0
        bits |= 0 if flag("noHBand", 0x200) else ta.LOOK_BAND_ROWS
        bits |= 0 if flag("noVBand", 0x400) else ta.LOOK_BAND_COLS
        tf.setProperty(ta.PROP_TBL_LOOK, bits)
    for tag, prop in (("tblCaption", ta.PROP_TBL_TITLE), ("tblDescription", ta.PROP_TBL_DESCR)):
        v = _val(tblpr, tag)
        if v:
            tf.setProperty(prop, v)


def _pen(el):
    """table_advanced.Pen of a w:top / w:left... border element."""
    from minioffice.modules.writer import table_advanced as ta

    val = el.get(qn("w:val"), "single")
    if val in ("nil", "none"):
        return ta.NO_PEN
    try:
        width = max(0.25, int(el.get(qn("w:sz"), "4")) / 8)
    except ValueError:
        width = 0.5
    color = el.get(qn("w:color"), "auto")
    color = "#" + color.upper() if len(color) == 6 and color != "auto" else "#000000"
    return ta.Pen(ta.LINE_FROM_DOCX.get(val, "single"), width, color)


def _table_cells(tbl, table: QTextTable, origins: dict, rows: list) -> None:
    """Per-cell borders (w:tcBorders / uneven w:tblBorders), cell margins (w:tcMar) and row heights (w:trHeight)."""
    from minioffice.modules.writer import table_advanced as ta
    from minioffice.modules.writer.tables import PROP_TBL_EDITED

    tblpr = tbl.find(_w("tblPr"))
    tb = tblpr.find(_w("tblBorders")) if tblpr is not None else None
    table_sides = {}
    if tb is not None:
        for name, key in (("top", "top"), ("left", "left"), ("start", "left"), ("bottom", "bottom"),
                          ("right", "right"), ("end", "right"), ("insideH", "insideH"), ("insideV", "insideV")):
            el = tb.find(_w(name))
            if el is not None:
                table_sides[key] = _pen(el)
    cell_sides = {}
    for key, (tc, _rs, _cs) in origins.items():
        tcpr = tc.find(_w("tcPr"))
        if tcpr is None:
            continue
        tcb = tcpr.find(_w("tcBorders"))
        if tcb is not None:
            sides = {}
            for name, side in (("top", "top"), ("left", "left"), ("start", "left"), ("bottom", "bottom"),
                               ("right", "right"), ("end", "right")):
                el = tcb.find(_w(name))
                if el is not None:
                    sides[side] = _pen(el)
            if sides:
                cell_sides[key] = sides
        mar = tcpr.find(_w("tcMar"))
        if mar is not None:
            cell = table.cellAt(*key)
            cur = ta.cell_margins(table, cell)
            vals = [v if v is not None else d for v, d in zip(_margins(mar), cur)]
            ta.set_cell_margins(table, [cell], tuple(vals))
    uneven = len({(p.style, p.width, p.color) for p in table_sides.values()}) > 1
    if cell_sides or uneven:
        default = ta.table_pen(table) if not table_sides else ta.NO_PEN
        nr, nc = table.rows(), table.columns()
        for cell in ta.origins(table):
            r, c = cell.row(), cell.column()
            last_r, last_c = r + cell.rowSpan() - 1, c + cell.columnSpan() - 1
            pens = {"top": table_sides.get("top" if r == 0 else "insideH", default),
                    "bottom": table_sides.get("bottom" if last_r == nr - 1 else "insideH", default),
                    "left": table_sides.get("left" if c == 0 else "insideV", default),
                    "right": table_sides.get("right" if last_c == nc - 1 else "insideV", default)}
            pens.update(cell_sides.get((r, c), {}))
            ta.set_sides(cell, pens)
        fmt = table.format()
        fmt.setBorder(0)
        fmt.setBorderStyle(QTextTableFormat.BorderStyle.BorderStyle_None)
        fmt.setBorderCollapse(True)
        fmt.setProperty(ta.PROP_CELL_BORDERS, True)
        table.setFormat(fmt)
    if tblpr is not None and tblpr.find(_w("tblCellMar")) is not None:
        margins = ta.table_margins(table)
        for cell in ta.origins(table):
            key = (cell.row(), cell.column())
            tcpr = origins[key][0].find(_w("tcPr")) if key in origins else None
            if tcpr is None or tcpr.find(_w("tcMar")) is None:
                ta.set_cell_margins(table, [cell], margins)
    for r, row_el in enumerate(rows):
        trpr = row_el.find(_w("trPr"))
        h = trpr.find(_w("trHeight")) if trpr is not None else None
        if h is not None and h.get(qn("w:hRule")) != "auto" and r < table.rows():
            px = _twips_px(h, "val")
            if px and px > 0:
                for cell in ta.origins(table, r, 1):
                    if cell.row() == r:
                        fmt = cell.format().toTableCellFormat()
                        fmt.setProperty(ta.PROP_ROW_H, float(px))
                        cell.setFormat(fmt)
    fmt = table.format()   # read as written: not "changed in MiniWriter"
    fmt.clearProperty(PROP_TBL_EDITED)
    table.setFormat(fmt)


def _hf_line(p) -> tuple[str, bool, list[str]]:
    """Text of a header/footer paragraph with known fields as {PAGE}-style tokens; (text, ok, field names)."""
    out: list[str] = []
    fields: list[str] = []
    ok = True
    state = {"mode": None, "instr": ""}

    def emit_field(instr: str) -> None:
        nonlocal ok
        word = (instr.split() or [""])[0].upper()
        if word in HF_FIELDS:
            out.append("{" + word + "}")
            fields.append(word)
        else:
            ok = False

    def walk(el) -> None:
        for ch in el:
            if not isinstance(ch.tag, str):
                continue
            tag = etree.QName(ch).localname
            if tag == "fldSimple":
                emit_field(ch.get(qn("w:instr")) or "")
            elif tag == "r":
                for rc in ch:
                    if not isinstance(rc.tag, str):
                        continue
                    rt = etree.QName(rc).localname
                    if rt == "fldChar":
                        kind = rc.get(qn("w:fldCharType"))
                        if kind == "begin":
                            state.update(mode="instr", instr="")
                        elif kind == "separate":
                            state["mode"] = "result"
                        elif kind == "end":
                            if state["mode"] is not None:
                                emit_field(state["instr"])
                            state["mode"] = None
                    elif rt == "instrText" and state["mode"] == "instr":
                        state["instr"] += rc.text or ""
                    elif rt == "t" and state["mode"] is None:
                        out.append(rc.text or "")
                    elif rt == "tab" and state["mode"] is None:
                        out.append("\t")
            elif tag in ("hyperlink", "smartTag", "ins", "customXml", "sdt", "sdtContent"):
                walk(ch)
    walk(p)
    return "".join(out), ok, fields


def _hf_summary(part) -> tuple[str, bool, str, str]:
    """(text with {FIELD} tokens, editable?, page-number alignment left|center|right|none, plain|of)."""
    try:
        if part.is_linked_to_previous:
            return "", True, "none", "plain"
        el = part._element
    except Exception:  # noqa: BLE001
        return "", False, "none", "plain"
    fmt = "plain"
    editable = True
    for tag in ("w:drawing", "w:pict", "w:tbl", "w:object", "w:txbxContent"):
        if el.find(".//" + qn(tag)) is not None:
            editable = False
    numbers = "none"
    lines = []
    for p in el.iter(qn("w:p")):
        text, ok, fields = _hf_line(p)
        editable = editable and ok
        rest = HF_TOKEN_RE.sub(" ", text).split()
        if fields and set(fields) <= {"PAGE", "NUMPAGES"} and set(rest) <= {"Trang", "/", "Page", "of"} \
                and numbers == "none":
            # the page-number paragraph MiniWriter (and many templates) write
            jc = p.find(qn("w:pPr") + "/" + qn("w:jc"))
            val = jc.get(qn("w:val")) if jc is not None else ""
            numbers = {"right": "right", "end": "right", "center": "center"}.get(val, "left")
            if jc is None:
                numbers = "center"  # MiniWriter < 1.3 and most templates: centred by the paragraph style
            if "NUMPAGES" in fields:
                fmt = "of"
            continue
        lines.append(text)
    while lines and not lines[-1].strip():
        lines.pop()
    return "\n".join(lines), editable, numbers, fmt


def read_docx(path: str | Path) -> tuple[QTextDocument, DocxSession]:
    """Import a DOCX file. Returns the editable document and its preservation session."""
    reader = DocxReader(path)
    qdoc = reader.read()
    return qdoc, reader.session


__all__ = ["DocxReader", "read_docx", "PROP_SPACER", "QTextTableCellFormat"]
