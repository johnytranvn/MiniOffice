"""Text of shapes: styles inherited from layout, master and theme; a QTextDocument to draw and edit it; back to XML.

The document is laid out in units of a quarter pixel (96 dpi), whatever the zoom, so lines break at the same place in the
editor, the thumbnails, the slide show and in print. Every character keeps the XML of its run properties and every block
the XML of its paragraph properties: formatting changes edit that XML and saving writes it back, so nothing is lost.
"""
from __future__ import annotations

import copy
from dataclasses import dataclass
from functools import lru_cache
from typing import Any, Callable

from lxml import etree
from PySide6.QtCore import QPointF, QRectF, QSizeF, Qt
from PySide6.QtGui import (QAbstractTextDocumentLayout, QBrush, QColor, QFont, QFontMetricsF, QPainter, QPalette, QPen, QTextBlockFormat, QTextCharFormat,
                           QTextCursor, QTextDocument, QTextFormat, QTextOption)

from minioffice.modules.slides.oox import FILLS, PPR_ORDER, RPR_ORDER, child, drop, local, put, read_color, tag, xml

K = 4                       # layout units per pixel
PT = 96 / 72 * K            # layout units per point
EMU = K / 9525              # layout units per EMU
P_RPR = QTextFormat.Property.UserProperty + 1    # run properties (XML)
P_PPR = QTextFormat.Property.UserProperty + 2    # paragraph properties (XML)
P_FLD = QTextFormat.Property.UserProperty + 3    # field: type|id
AUTONUM = {"arabicPeriod": "1.", "arabicParenR": "1)", "arabicParenBoth": "(1)", "arabicPlain": "1", "alphaLcPeriod": "a.", "alphaLcParenR": "a)",
           "alphaUcPeriod": "A.", "alphaUcParenR": "A)", "romanLcPeriod": "i.", "romanUcPeriod": "I.", "romanLcParenR": "i)", "circleNumDbPlain": "①"}
FACTORS = (1.0, 0.925, 0.85, 0.775, 0.7, 0.625, 0.55, 0.475, 0.4, 0.325, 0.25)


@lru_cache(maxsize=4096)
def _parsed(text: str) -> Any:
    return etree.fromstring(text)


def props_xml(el: Any | None, name: str) -> str:
    """Serialised run or paragraph properties, always as <a:rPr> / <a:pPr>."""
    if el is None:
        return f'<a:{name} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'
    cp = copy.deepcopy(el)
    cp.tag = tag("a:" + name)
    cp.tail = None
    etree.cleanup_namespaces(cp)
    return etree.tostring(cp, encoding="unicode")


@dataclass
class RunStyle:
    family: str
    size: float
    bold: bool
    italic: bool
    underline: str
    strike: bool
    color: QColor
    highlight: QColor | None
    baseline: float
    caps: str
    spacing: float
    link: bool
    outline: tuple[QColor, float] | None
    gradient: list | None
    angle: float = 90.0


@dataclass
class ParaStyle:
    align: str
    left: float      # layout units
    indent: float
    line: tuple[str, float]
    before: float
    after: float
    bullet: tuple[str, str]     # ("none"|"char"|"num", character or scheme)
    bullet_font: str
    bullet_color: QColor | None
    bullet_size: float
    level: int
    rtl: bool
    start: int = 1


class StyleChain:
    """Where the text of one shape takes its formatting from, most specific first."""

    def __init__(self, theme: Any, tx_body: Any, parents: list[Any], defaults: list[Any], color: QColor | None = None,
                 force: dict[str, Any] | None = None) -> None:
        self.theme, self.body = theme, tx_body
        self.parents = [p for p in parents if p is not None]     # txBody of layout and master placeholder
        self.defaults = [d for d in defaults if d is not None]   # list-style elements of master / presentation
        self.color, self.force = color, force or {}
        self.body_prs = [b for b in (child(t, "bodyPr") for t in (tx_body, *self.parents)) if b is not None]
        self._levels: dict[int, list[Any]] = {}

    def level(self, n: int) -> list[Any]:
        if n not in self._levels:
            name, out = f"lvl{n + 1}pPr", []
            for lst in (*(child(t, "lstStyle") for t in (self.body, *self.parents)), *self.defaults):
                got = child(lst, name) if lst is not None else None
                if got is None and lst is not None:
                    got = child(lst, "defPPr")
                if got is not None:
                    out.append(got)
            self._levels[n] = out
        return self._levels[n]

    def body_attr(self, name: str, default: str = "") -> str:
        for b in self.body_prs:
            if b.get(name) is not None:
                return b.get(name)
        return default

    def autofit(self) -> str:
        for b in self.body_prs:
            f = child(b, "normAutofit", "spAutoFit", "noAutofit")
            if f is not None:
                return local(f)
        return "noAutofit"

    # ------------------------------------------------------------ runs
    def run(self, rpr: Any | None, level: int) -> RunStyle:
        chain = [rpr] if rpr is not None else []
        chain += [d for d in (child(x, "defRPr") for x in self.level(level)) if d is not None]

        def attr(name: str, default: str) -> str:
            for x in chain:
                if x.get(name) is not None:
                    return x.get(name)
            return default

        def sub(*names: str) -> Any | None:
            for x in chain:
                c = child(x, *names)
                if c is not None:
                    return c
            return None

        th = self.theme
        fill = child(rpr, *FILLS) if rpr is not None else None
        link = rpr is not None and child(rpr, "hlinkClick") is not None and child(rpr, "hlinkClick").get("action", "") == ""
        color = grad = None
        angle = 90.0
        if fill is None and link:
            color = th.get("hlink")
        if fill is None and color is None:
            color = self.color
            if color is None:
                fill = sub(*FILLS)
        if fill is not None:
            if local(fill) == "gradFill":
                lst = child(fill, "gsLst")
                grad = [(int(g.get("pos", 0)) / 100000, read_color(g, th) or QColor("black")) for g in (lst if lst is not None else ())]
                lin = child(fill, "lin")
                angle = int(lin.get("ang", 5400000)) / 60000 if lin is not None else 90
                color = grad[0][1] if grad else None
            elif local(fill) == "noFill":
                color = QColor(0, 0, 0, 0)
            else:
                color = read_color(fill, th)
        lat = sub("latin")
        family = th.font(lat.get("typeface", "+mn-lt")) if lat is not None else th.fonts["minor"]
        ln = child(rpr, "ln") if rpr is not None else None
        outline = None
        if ln is not None and child(ln, "solidFill") is not None:
            outline = (read_color(child(ln, "solidFill"), th) or QColor("black"), int(ln.get("w", 9525)) * EMU)
        hl = child(rpr, "highlight") if rpr is not None else None
        yes = lambda v: v in ("1", "true")  # noqa: E731
        f = self.force
        return RunStyle(family, float(attr("sz", "1800")) / 100, yes(attr("b", "1" if f.get("bold") else "0")), yes(attr("i", "0")),
                        attr("u", "sng" if link else "none"), attr("strike", "noStrike") != "noStrike", color or th.get("tx1") or QColor("black"),
                        read_color(hl, th) if hl is not None else None, float(attr("baseline", "0")) / 100000, attr("cap", "none"),
                        float(attr("spc", "0")) / 100, link, outline, grad, angle)

    # ------------------------------------------------------ paragraphs
    def para(self, ppr: Any | None) -> ParaStyle:
        lvl = min(8, int(ppr.get("lvl", 0))) if ppr is not None else 0
        chain = ([ppr] if ppr is not None else []) + self.level(lvl)

        def attr(name: str, default: str) -> str:
            for x in chain:
                if x.get(name) is not None:
                    return x.get(name)
            return default

        def sub(*names: str) -> Any | None:
            for x in chain:
                c = child(x, *names)
                if c is not None:
                    return c
            return None

        size = self.run(None, lvl).size

        def space(name: str) -> float:
            el = sub(name)
            v = child(el, "spcPct", "spcPts") if el is not None else None
            if v is None:
                return 0.0
            n = float(v.get("val", "0").rstrip("%"))
            return n / 100 * PT if local(v) == "spcPts" else n / 100000 * size * 1.2 * PT

        ln = sub("lnSpc")
        v = child(ln, "spcPct", "spcPts") if ln is not None else None
        line = ("pct", 100.0) if v is None else (("pts", float(v.get("val")) / 100 * PT) if local(v) == "spcPts" else ("pct", float(v.get("val", "100000").rstrip("%")) / 1000))
        bu = sub("buNone", "buChar", "buAutoNum", "buBlip")
        bullet, start = ("none", ""), 1
        if bu is not None and local(bu) == "buChar":
            bullet = ("char", bu.get("char", "•"))
        elif bu is not None and local(bu) == "buAutoNum":
            bullet, start = ("num", bu.get("type", "arabicPeriod")), int(bu.get("startAt", 1))
        elif bu is not None and local(bu) == "buBlip":
            bullet = ("char", "•")
        bf, bc, bs = sub("buFont", "buFontTx"), sub("buClr", "buClrTx"), sub("buSzPct", "buSzPts", "buSzTx")
        scale = 1.0
        if bs is not None and local(bs) == "buSzPct":
            scale = float(bs.get("val", "100000").rstrip("%")) / 100000
        elif bs is not None and local(bs) == "buSzPts":
            scale = float(bs.get("val", "1800")) / 100 / size
        return ParaStyle(attr("algn", "l"), float(attr("marL", "0")) * EMU, float(attr("indent", "0")) * EMU, line, space("spcBef"), space("spcAft"), bullet,
                         self.theme.font(bf.get("typeface", "")) if bf is not None and local(bf) == "buFont" else "",
                         read_color(bc, self.theme) if bc is not None and local(bc) == "buClr" else None, scale, lvl, attr("rtl", "0") in ("1", "true"), start)


_ALIGN = {"ctr": Qt.AlignmentFlag.AlignHCenter, "r": Qt.AlignmentFlag.AlignRight, "just": Qt.AlignmentFlag.AlignJustify, "dist": Qt.AlignmentFlag.AlignJustify}
_SYMBOL = {"\uf0a7": "▪", "\uf0d8": "➢", "\uf0fc": "✓", "\uf0b7": "•", "\uf076": "❖", "\uf0a8": "□", "§": "▪", "Ø": "➢", "ü": "✓", "v": "❖", "q": "□"}
# metric-compatible or similar faces for machines without the Microsoft fonts
SUBSTITUTES = {"Calibri": ["Carlito"], "Calibri Light": ["Carlito"], "Cambria": ["Caladea"], "Arial": ["Liberation Sans"],
               "Times New Roman": ["Liberation Serif"], "Segoe UI": ["Noto Sans", "DejaVu Sans"], "Aptos": ["Carlito", "Calibri"]}


def make_font(family: str, size_pt: float, bold: bool = False, italic: bool = False, factor: float = 1.0) -> QFont:
    f = QFont()
    f.setFamilies([family, *SUBSTITUTES.get(family, [])])
    f.setPixelSize(max(1, round(size_pt * PT * factor)))
    f.setBold(bold)
    f.setItalic(italic)
    f.setHintingPreference(QFont.HintingPreference.PreferNoHinting)
    return f


def char_format(st: RunStyle, rpr: str, factor: float, tone: Callable[[QColor], QColor], width: float = 0) -> QTextCharFormat:
    cf = QTextCharFormat()
    f = make_font(st.family, st.size, st.bold, st.italic, factor)
    f.setUnderline(st.underline not in ("none", ""))
    f.setStrikeOut(st.strike)
    if st.caps != "none":
        f.setCapitalization(QFont.Capitalization.AllUppercase if st.caps == "all" else QFont.Capitalization.SmallCaps)
    if st.spacing:
        f.setLetterSpacing(QFont.SpacingType.AbsoluteSpacing, st.spacing * PT * factor)
    cf.setFont(f)
    if st.underline == "dbl" or st.underline.startswith("wavy"):
        cf.setUnderlineStyle(QTextCharFormat.UnderlineStyle.WaveUnderline if st.underline != "dbl" else QTextCharFormat.UnderlineStyle.SingleUnderline)
    if st.gradient:
        from PySide6.QtGui import QLinearGradient

        size = st.size * PT * factor * 1.2
        g = QLinearGradient(0, 0, 0, size) if 45 <= st.angle % 180 <= 135 else QLinearGradient(0, 0, max(width, size), 0)
        g.setSpread(g.Spread.RepeatSpread if 45 <= st.angle % 180 <= 135 else g.Spread.PadSpread)
        for pos, c in st.gradient:
            g.setColorAt(max(0.0, min(1.0, pos)), tone(c))
        cf.setForeground(QBrush(g))
    else:
        cf.setForeground(tone(st.color))
    if st.highlight is not None:
        cf.setBackground(tone(st.highlight))
    if st.outline is not None:
        cf.setTextOutline(QPen(tone(st.outline[0]), max(1.0, st.outline[1])))
    if st.baseline:
        cf.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSuperScript if st.baseline > 0 else QTextCharFormat.VerticalAlignment.AlignSubScript)
    cf.setProperty(P_RPR, rpr)
    return cf


def block_format(st: ParaStyle, ppr: str, factor: float, first: bool, bullet_w: float = 0) -> QTextBlockFormat:
    bf = QTextBlockFormat()
    bf.setAlignment(_ALIGN.get(st.align, Qt.AlignmentFlag.AlignLeft))
    has = st.bullet[0] != "none"
    bf.setLeftMargin(max(0.0, st.left))
    if has:
        bf.setTextIndent(0 if st.indent < 0 else st.indent + bullet_w)
    else:
        bf.setTextIndent(st.indent)
    bf.setTopMargin(0 if first else st.before * factor)
    bf.setBottomMargin(st.after * factor)
    if st.line[0] == "pts":
        bf.setLineHeight(st.line[1] * factor, QTextBlockFormat.LineHeightTypes.FixedHeight.value)
    elif abs(st.line[1] - 100) > 0.5 or factor < 0.9:
        bf.setLineHeight(st.line[1] * (0.9 if factor < 0.9 else 1.0), QTextBlockFormat.LineHeightTypes.ProportionalHeight.value)
    if st.rtl:
        bf.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
    bf.setProperty(P_PPR, ppr)
    return bf


def number_text(scheme: str, n: int) -> str:
    pattern = AUTONUM.get(scheme, "1.")
    if pattern == "①":
        return chr(0x2460 + n - 1) if 1 <= n <= 20 else str(n)
    if "1" in pattern:
        return pattern.replace("1", str(n))
    if "a" in pattern.lower():
        s, m = "", n
        while m > 0:
            m, r = divmod(m - 1, 26)
            s = chr(97 + r) + s
        return pattern.replace("a", s).replace("A", s.upper())
    s, m = "", n
    for v, t in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
        while m >= v:
            s += t
            m -= v
    return pattern.replace("i", s).replace("I", s.upper())


class TextDoc:
    """A QTextDocument for a txBody plus the rules to style it; used for drawing and for editing in place."""

    def __init__(self, chain: StyleChain, width: float, height: float, tone: Callable[[QColor], QColor] = lambda c: c, slide_no: int | None = None) -> None:
        self.chain, self.tone, self.slide_no = chain, tone, slide_no
        self.width, self.height = max(K, width), max(K, height)
        self.factor = 1.0
        self.doc = QTextDocument()
        self.doc.setDocumentMargin(0)
        self.doc.setUndoRedoEnabled(False)
        opt = QTextOption()
        self.wrap = chain.body_attr("wrap", "square") != "none"
        opt.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere if self.wrap else QTextOption.WrapMode.NoWrap)
        opt.setUseDesignMetrics(True)
        self.doc.setDefaultTextOption(opt)
        self.doc.setTextWidth(self.width)
        self._fill()
        self.fit()

    # ------------------------------------------------------- XML -> doc
    def _fill(self) -> None:
        cur = QTextCursor(self.doc)
        for i, p in enumerate(x for x in self.chain.body if local(x) == "p"):
            ppr = child(p, "pPr")
            ps = self.chain.para(ppr)
            end = child(p, "endParaRPr")
            runs = [x for x in p if local(x) in ("r", "br", "fld")]
            base = props_xml(end if end is not None else (child(runs[-1], "rPr") if runs else None), "rPr")
            cf = self._cf(base, ps.level)
            bf = block_format(ps, props_xml(ppr, "pPr"), self.factor, i == 0)
            if i:
                cur.insertBlock(bf, cf)
            else:
                cur.setBlockFormat(bf)
                cur.setBlockCharFormat(cf)
            for r in runs:
                f = self._cf(props_xml(child(r, "rPr"), "rPr"), ps.level)
                if local(r) == "br":
                    cur.insertText("\u2028", f)
                    continue
                t = child(r, "t")
                text = (t.text or "") if t is not None else ""
                if local(r) == "fld":
                    kind = r.get("type", "")
                    f.setProperty(P_FLD, f"{kind}|{r.get('id', '')}")
                    if kind == "slidenum" and self.slide_no is not None:
                        text = str(self.slide_no)
                    elif kind.startswith("datetime"):
                        text = field_date(kind)
                cur.insertText(text.replace("\v", "\u2028").replace("\n", " "), f)

    def _cf(self, rpr: str, level: int) -> QTextCharFormat:
        return char_format(self.chain.run(_parsed(rpr), level), rpr, self.factor, self.tone, self.width)

    def _blocks(self) -> list[Any]:
        out, b = [], self.doc.begin()
        while b.isValid():
            out.append(b)
            b = b.next()
        return out

    def ppr(self, block: Any) -> Any:
        return _parsed(block.blockFormat().property(P_PPR) or props_xml(None, "pPr"))

    def restyle(self, factor: float | None = None) -> None:
        """Apply the stored XML properties again (after a change of size, autofit or formatting)."""
        if factor is not None:
            self.factor = factor
        cur = QTextCursor(self.doc)
        cur.beginEditBlock()
        for i, b in enumerate(self._blocks()):
            ps = self.chain.para(self.ppr(b))
            jobs = []
            it = b.begin()
            while not it.atEnd():
                fr = it.fragment()
                jobs.append((fr.position(), fr.length(), fr.charFormat()))
                it += 1
            cur.setPosition(b.position())
            cur.setBlockFormat(block_format(ps, b.blockFormat().property(P_PPR) or props_xml(None, "pPr"), self.factor, i == 0))
            cur.setBlockCharFormat(self._cf(b.charFormat().property(P_RPR) or props_xml(None, "rPr"), ps.level))
            for pos, n, old in jobs:
                f = self._cf(old.property(P_RPR) or props_xml(None, "rPr"), ps.level)
                if old.property(P_FLD):
                    f.setProperty(P_FLD, old.property(P_FLD))
                cur.setPosition(pos)
                cur.setPosition(pos + n, QTextCursor.MoveMode.KeepAnchor)
                cur.setCharFormat(f)
        cur.endEditBlock()

    def fit(self) -> None:
        """Shrink text on overflow, as PowerPoint does, when the shape asks for it."""
        if self.chain.autofit() != "normAutofit":
            return
        for f in FACTORS:
            if f != self.factor:
                self.restyle(f)
            if self.doc.size().height() <= self.height + K:
                return

    def text_height(self) -> float:
        return self.doc.size().height()

    # --------------------------------------------------------- drawing
    def bullets(self) -> list[tuple[int, QPointF, str, QFont, QColor]]:
        """(paragraph, baseline start, text, font, colour) of every bullet and number."""
        out: list[tuple[int, QPointF, str, QFont, QColor]] = []
        counters: dict[int, tuple[str, int]] = {}
        self.doc.documentLayout().documentSize()  # makes sure every line is laid out
        for i, b in enumerate(self._blocks()):
            ps = self.chain.para(self.ppr(b))
            for k in [k for k in counters if k > ps.level]:
                del counters[k]
            if ps.bullet[0] != "num":
                counters.pop(ps.level, None)
            if ps.bullet[0] == "none" or not b.text().strip("\u2028 "):
                continue
            if ps.bullet[0] == "num":
                kind, n = counters.get(ps.level, ("", 0))
                n = n + 1 if kind == ps.bullet[1] else ps.start
                counters[ps.level] = (ps.bullet[1], n)
                text = number_text(ps.bullet[1], n)
            else:
                text = _SYMBOL.get(ps.bullet[1], ps.bullet[1]) if ps.bullet_font.startswith(("Wingdings", "Symbol")) or ps.bullet[1] >= "\ue000" else ps.bullet[1]
            it = b.begin()
            rpr = it.fragment().charFormat().property(P_RPR) if not it.atEnd() else b.charFormat().property(P_RPR)
            rs = self.chain.run(_parsed(rpr) if rpr else None, ps.level)
            family = rs.family if ps.bullet[0] == "num" or ps.bullet_font in ("", "Wingdings", "Symbol", "Wingdings 2", "Wingdings 3") else ps.bullet_font
            font = make_font(family, rs.size * ps.bullet_size, rs.bold and ps.bullet[0] == "num", False, self.factor)
            tl = b.layout()
            if tl is None or not tl.lineCount():
                continue
            line = tl.lineAt(0)
            w = QFontMetricsF(font).horizontalAdvance(text)
            x = max(0.0, ps.left + min(0.0, ps.indent)) if ps.align in ("l", "just", "dist") else line.position().x() + (line.width() - line.naturalTextWidth()) * (
                0.5 if ps.align == "ctr" else 1.0) - w - 2 * K
            y = tl.position().y() + line.y() + line.ascent()
            out.append((i, QPointF(x, y), text, font, self.tone(ps.bullet_color or rs.color)))
        return out

    def paint(self, p: QPainter, paras: set[int] | None = None) -> None:
        """Draw at the origin; *paras* limits drawing to some paragraphs (animation by paragraph)."""
        blocks = self._blocks()
        lay = self.doc.documentLayout()
        p.save()
        if paras is not None:
            from PySide6.QtGui import QPainterPath

            clip = QPainterPath()
            for i, b in enumerate(blocks):
                if i in paras:
                    r = lay.blockBoundingRect(b)
                    clip.addRect(QRectF(-20 * K, r.top(), self.width + 40 * K, r.height()))
            p.setClipPath(clip, Qt.ClipOperation.IntersectClip)
        ctx = QAbstractTextDocumentLayout.PaintContext()
        ctx.palette.setColor(QPalette.ColorRole.Text, QColor("black"))
        lay.draw(p, ctx)
        for i, pos, text, font, color in self.bullets():
            if paras is None or i in paras:
                p.setFont(font)
                p.setPen(color)
                p.drawText(pos, text)
        p.restore()

    def natural_size(self) -> QSizeF:
        return QSizeF(self.doc.idealWidth(), self.doc.size().height())

    # ------------------------------------------------------- doc -> XML
    def write_back(self, tx_body: Any) -> None:
        for p in [x for x in tx_body if local(x) == "p"]:
            tx_body.remove(p)
        for b in self._blocks():
            p = etree.SubElement(tx_body, tag("a:p"))
            ppr = xml_of(b.blockFormat().property(P_PPR), "pPr")
            if len(ppr) or ppr.attrib:
                p.append(ppr)
            it = b.begin()
            while not it.atEnd():
                fr = it.fragment()
                f = fr.charFormat()
                rpr = xml_of(f.property(P_RPR), "rPr")
                fld = f.property(P_FLD)
                parts = fr.text().split("\u2028")
                for k, text in enumerate(parts):
                    if k:
                        br = etree.SubElement(p, tag("a:br"))
                        br.append(copy.deepcopy(rpr))
                    if not text:
                        continue
                    if fld:
                        kind, _s, fid = fld.partition("|")
                        r = etree.SubElement(p, tag("a:fld"), id=fid or "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}", type=kind)
                    else:
                        r = etree.SubElement(p, tag("a:r"))
                    r.append(copy.deepcopy(rpr))
                    etree.SubElement(r, tag("a:t")).text = "".join(c for c in text if c >= " " or c == "\t")
                it += 1
            end = xml_of(b.charFormat().property(P_RPR), "rPr")
            if end.attrib or len(end):
                end.tag = tag("a:endParaRPr")
                drop(end, "hlinkClick", "hlinkMouseOver")
                p.append(end)
        # pptx elements need python-pptx's classes: re-parse what was built with plain lxml
        fresh = [xml_of(etree.tostring(p, encoding="unicode"), "p") for p in tx_body if local(p) == "p"]
        for p in [x for x in tx_body if local(x) == "p"]:
            tx_body.remove(p)
        tx_body.extend(fresh)


def xml_of(text: str | None, name: str) -> Any:
    from pptx.oxml import parse_xml

    return parse_xml(text) if text else xml(f"<a:{name}/>")


def field_date(kind: str) -> str:
    import datetime as _dt

    now = _dt.datetime.now()
    n = kind.removeprefix("datetime")
    return now.strftime({"1": "%d/%m/%Y", "2": "%d/%m/%Y", "10": "%H:%M", "11": "%H:%M:%S", "12": "%H:%M", "13": "%H:%M:%S", "8": "%d/%m/%Y %H:%M", "9": "%d/%m/%Y %H:%M"}.get(n, "%d/%m/%Y"))


# ------------------------------------------------------------- operations
# A formatting command is a function on <a:rPr> or <a:pPr>; it is applied to the selection while text is being edited
# and to all the text of the selected shapes otherwise.
def edit_props(text: str | None, name: str, op: Callable[[Any], None]) -> str:
    el = xml_of(text, name)
    op(el)
    return props_xml(el, name)


def set_attr(name: str, value: str | None) -> Callable[[Any], None]:
    def op(el: Any) -> None:
        if value is None:
            el.attrib.pop(name, None)
        else:
            el.set(name, value)
    return op


def set_child(new: Any, order: list[str], *drops: str) -> Callable[[Any], None]:
    def op(el: Any) -> None:
        drop(el, *drops)
        if new is not None:
            put(el, copy.deepcopy(new), order)
    return op


def set_run_child(new: Any, *drops: str) -> Callable[[Any], None]:
    return set_child(new, RPR_ORDER, *drops)


def set_para_child(new: Any, *drops: str) -> Callable[[Any], None]:
    return set_child(new, PPR_ORDER, *drops)


def body_runs(tx_body: Any) -> list[Any]:
    """The <a:rPr> of every run (created when missing) and the end-of-paragraph properties."""
    out = []
    for p in tx_body:
        if local(p) != "p":
            continue
        for r in p:
            if local(r) in ("r", "br", "fld"):
                rpr = child(r, "rPr")
                if rpr is None:
                    rpr = xml("<a:rPr/>")
                    r.insert(0, rpr)
                out.append(rpr)
        end = child(p, "endParaRPr")
        if end is None:
            end = xml("<a:endParaRPr/>")
            p.append(end)
        out.append(end)
    return out


def body_paras(tx_body: Any) -> list[Any]:
    out = []
    for p in tx_body:
        if local(p) == "p":
            ppr = child(p, "pPr")
            if ppr is None:
                ppr = xml("<a:pPr/>")
                p.insert(0, ppr)
            out.append(ppr)
    return out
