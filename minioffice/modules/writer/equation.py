"""Equations: a small linear syntax -> Word math (OMML) for the DOCX, and a picture for the editor.

Syntax (close to the "linear format" of Office equations):

* ``x^2``, ``a_i``, ``x_i^2`` superscript / subscript (``x^(n+1)`` groups with parentheses)
* ``a/b``, ``(a+b)/(c-d)`` fractions (the outer parentheses are not shown)
* ``sqrt(x)`` or ``√(x)`` square root
* ``(...)``, ``[...]``, ``{...}`` brackets; ``\\{`` and ``\\}`` for literal braces
* ``\\alpha \\beta \\pi \\sum \\int \\infty \\le \\ge \\ne \\pm \\times \\div \\cdot \\to`` ... symbols
* ``sin cos tan log ln lim exp max min`` are written upright

Equations written by MiniWriter are real Word equations (``m:oMath``): Word, LibreOffice and
ONLYOFFICE can edit them. Equations read from a DOCX are shown with the same renderer when they
only use the parts listed above; other ones stay a preserved placeholder.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

from lxml import etree
from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QFontMetricsF, QImage, QPainter, QPainterPath, QPen

NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

SYMBOLS = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε", "zeta": "ζ", "eta": "η", "theta": "θ",
    "iota": "ι", "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π", "rho": "ρ", "sigma": "σ",
    "tau": "τ", "phi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω", "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ",
    "Lambda": "Λ", "Pi": "Π", "Sigma": "Σ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    "sum": "∑", "prod": "∏", "int": "∫", "oint": "∮", "infty": "∞", "partial": "∂", "nabla": "∇",
    "le": "≤", "ge": "≥", "ne": "≠", "approx": "≈", "equiv": "≡", "pm": "±", "mp": "∓", "times": "×", "div": "÷",
    "cdot": "·", "to": "→", "rightarrow": "→", "leftarrow": "←", "Rightarrow": "⇒", "Leftrightarrow": "⇔",
    "in": "∈", "notin": "∉", "subset": "⊂", "cup": "∪", "cap": "∩", "forall": "∀", "exists": "∃",
    "emptyset": "∅", "degree": "°", "angle": "∠", "perp": "⊥", "parallel": "∥", "cdots": "⋯", "ldots": "…",
    "{": "{", "}": "}",
}
FUNCTIONS = ("arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "sin", "cos", "tan", "cot", "log", "ln", "lg",
             "lim", "exp", "max", "min", "det", "gcd", "mod")
OPEN = {"(": ")", "[": "]", "{": "}", "|": "|"}
BIG_OPS = "∑∏∫∮"


# ------------------------------------------------------------------ syntax tree
@dataclass
class Node:
    kind: str                      # row | text | frac | sup | sub | subsup | sqrt | paren
    text: str = ""
    upright: bool = False
    kids: list["Node"] = field(default_factory=list)
    open: str = ""
    close: str = ""


def _row(items: list[Node]) -> Node:
    return items[0] if len(items) == 1 else Node("row", kids=items)


class ParseError(ValueError):
    pass


class _Parser:
    def __init__(self, src: str) -> None:
        self.s = src
        self.i = 0

    def peek(self) -> str:
        return self.s[self.i] if self.i < len(self.s) else ""

    def parse(self) -> Node:
        node = self.row("")
        if self.i < len(self.s):
            raise ParseError(f"unexpected '{self.peek()}'")
        return node

    def row(self, closer: str) -> Node:
        terms: list[Node] = []
        while self.i < len(self.s):
            c = self.peek()
            if closer and c == closer:
                break
            if c in ")]}" and c != closer:
                raise ParseError(f"unexpected '{c}'")
            if c == "/":
                self.i += 1
                if not terms:
                    raise ParseError("fraction without numerator")
                num = terms.pop()
                den = self.term()
                terms.append(Node("frac", kids=[_strip(num), _strip(den)]))
                continue
            t = self.term()
            if t is not None:
                terms.append(t)
        if not terms:
            return Node("row")
        return _row(terms)

    def term(self) -> Node | None:
        base = self.atom()
        if base is None:
            return None
        sub = sup = None
        while True:
            j = self.i
            while j < len(self.s) and self.s[j] == " ":
                j += 1
            if j >= len(self.s) or self.s[j] not in "^_":
                break
            self.i = j
            op = self.peek()
            self.i += 1
            arg = self.atom()
            if arg is None:
                raise ParseError(f"missing script after '{op}'")
            if op == "^":
                sup = _strip(arg)
            else:
                sub = _strip(arg)
        if sub is not None and sup is not None:
            return Node("subsup", kids=[base, sub, sup])
        if sup is not None:
            return Node("sup", kids=[base, sup])
        if sub is not None:
            return Node("sub", kids=[base, sub])
        return base

    def atom(self) -> Node | None:
        s = self.s
        while self.i < len(s) and s[self.i] == " ":
            self.i += 1
        if self.i >= len(s):
            return None
        c = s[self.i]
        if c in OPEN and c != "|":
            self.i += 1
            inner = self.row(OPEN[c])
            if self.peek() != OPEN[c]:
                raise ParseError(f"missing '{OPEN[c]}'")
            self.i += 1
            return Node("paren", kids=[inner], open=c if c != "{" else "", close=OPEN[c] if c != "{" else "")
        if c == "\\":
            m = re.match(r"\\([A-Za-z]+|[{}])", s[self.i:])
            if not m:
                raise ParseError("lone backslash")
            name = m.group(1)
            if name not in SYMBOLS:
                raise ParseError(f"unknown symbol \\{name}")
            self.i += len(m.group(0))
            if name in ("{", "}"):
                return Node("text", SYMBOLS[name], upright=True)
            return Node("text", SYMBOLS[name], upright=not SYMBOLS[name].isalpha() or SYMBOLS[name].isupper())
        if s.startswith("sqrt", self.i) or c == "√":
            self.i += 4 if c != "√" else 1
            arg = self.atom()
            if arg is None:
                raise ParseError("sqrt without argument")
            return Node("sqrt", kids=[_strip(arg)])
        if c.isdigit() or (c == "." and self.i + 1 < len(s) and s[self.i + 1].isdigit()):
            m = re.match(r"\d*[.,]?\d+|\d+", s[self.i:])
            self.i += len(m.group(0))
            return Node("text", m.group(0), upright=True)
        if c.isalpha():
            for fn in FUNCTIONS:
                if s.startswith(fn, self.i) and not (self.i + len(fn) < len(s) and s[self.i + len(fn)].isalpha()):
                    self.i += len(fn)
                    return Node("text", fn, upright=True)
            self.i += 1
            return Node("text", c, upright=False)
        self.i += 1
        if c in "^_":
            raise ParseError(f"misplaced '{c}'")
        return Node("text", {"*": "·", "-": "−"}.get(c, c), upright=True)


def _strip(n: Node) -> Node:
    """Parentheses that only group a fraction part or a script are not displayed."""
    if n.kind == "paren" and n.open == "(":
        return n.kids[0]
    if n.kind == "paren" and not n.open:
        return n.kids[0]
    return n


def parse(src: str) -> Node:
    src = src.strip()
    if not src:
        raise ParseError("empty")
    return _Parser(src).parse()


# --------------------------------------------------------------------- OMML
def _m(tag: str) -> str:
    return f"{{{NS_M}}}{tag}"


def _el(tag: str, parent=None, **attrs):
    e = etree.SubElement(parent, _m(tag)) if parent is not None else etree.Element(_m(tag), nsmap={"m": NS_M, "w": NS_W})
    for k, v in attrs.items():
        e.set(_m(k), v)
    return e


def _emit(n: Node, parent) -> None:
    if n.kind == "row":
        for k in n.kids:
            _emit(k, parent)
    elif n.kind == "text":
        r = _el("r", parent)
        if n.upright and any(ch.isalpha() for ch in n.text):
            rpr = _el("rPr", r)
            _el("sty", rpr, val="p")
        t = _el("t", r)
        t.text = n.text
        if n.text != n.text.strip():
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    elif n.kind == "frac":
        f = _el("f", parent)
        _emit(n.kids[0], _el("num", f))
        _emit(n.kids[1], _el("den", f))
    elif n.kind in ("sup", "sub", "subsup"):
        tag = {"sup": "sSup", "sub": "sSub", "subsup": "sSubSup"}[n.kind]
        s = _el(tag, parent)
        _emit(n.kids[0], _el("e", s))
        if n.kind == "sup":
            _emit(n.kids[1], _el("sup", s))
        elif n.kind == "sub":
            _emit(n.kids[1], _el("sub", s))
        else:
            _emit(n.kids[1], _el("sub", s))
            _emit(n.kids[2], _el("sup", s))
    elif n.kind == "sqrt":
        rad = _el("rad", parent)
        _el("degHide", _el("radPr", rad), val="1")
        _el("deg", rad)
        _emit(n.kids[0], _el("e", rad))
    elif n.kind == "paren":
        d = _el("d", parent)
        if (n.open, n.close) != ("(", ")"):
            dpr = _el("dPr", d)
            _el("begChr", dpr, val=n.open)
            _el("endChr", dpr, val=n.close)
        _emit(n.kids[0], _el("e", d))


def to_omml(node: Node):
    """An ``m:oMath`` element for the tree."""
    root = _el("oMath")
    _emit(node, root)
    return root


def _children(el) -> list:
    return [c for c in el if isinstance(c.tag, str)]


def _from(el) -> Node | None:
    """OMML element -> tree; None when it uses parts the renderer does not know."""
    q = etree.QName(el)
    if q.namespace != NS_M:
        return Node("row") if q.localname in ("bookmarkStart", "bookmarkEnd", "proofErr", "rPr") else None
    tag = q.localname
    if tag in ("oMath", "e", "num", "den", "sup", "sub", "deg", "fName", "lim"):
        items = []
        for c in _children(el):
            if etree.QName(c).localname.endswith("Pr"):
                continue
            n = _from(c)
            if n is None:
                return None
            if n.kind != "row" or n.kids:
                items.append(n)
        return _row(items) if items else Node("row")
    if tag == "r":
        text = "".join(t.text or "" for t in el.iter(_m("t")))
        sty = el.find(f"{_m('rPr')}/{_m('sty')}")
        upright = (sty is not None and sty.get(_m("val")) == "p") or not any(ch.isalpha() for ch in text)
        if not upright or len(text) <= 1:
            return Node("text", text, upright=upright)
        return Node("text", text, upright=True)
    parts = {etree.QName(c).localname: c for c in _children(el)}

    def part(name: str) -> Node | None:
        return _from(parts[name]) if name in parts else Node("row")

    if tag == "f":
        a, b = part("num"), part("den")
        return None if a is None or b is None else Node("frac", kids=[a, b])
    if tag in ("sSup", "sSub", "sSubSup"):
        e = part("e")
        if tag == "sSup":
            s = part("sup")
            return None if e is None or s is None else Node("sup", kids=[e, s])
        if tag == "sSub":
            s = part("sub")
            return None if e is None or s is None else Node("sub", kids=[e, s])
        a, b = part("sub"), part("sup")
        return None if e is None or a is None or b is None else Node("subsup", kids=[e, a, b])
    if tag == "rad":
        e = part("e")
        return None if e is None else Node("sqrt", kids=[e])
    if tag == "d":
        dpr = parts.get("dPr")
        beg, end = "(", ")"
        if dpr is not None:
            b = dpr.find(_m("begChr"))
            en = dpr.find(_m("endChr"))
            beg = b.get(_m("val"), "") if b is not None else "("
            end = en.get(_m("val"), "") if en is not None else ")"
        es = [c for c in _children(el) if etree.QName(c).localname == "e"]
        inner = []
        for i, c in enumerate(es):
            n = _from(c)
            if n is None:
                return None
            if i:
                inner.append(Node("text", ",", upright=True))
            inner.append(n)
        return Node("paren", kids=[_row(inner) if inner else Node("row")], open=beg, close=end)
    if tag == "nary":
        npr = parts.get("naryPr")
        chr_el = npr.find(_m("chr")) if npr is not None else None
        op = Node("text", chr_el.get(_m("val")) if chr_el is not None else "∫", upright=True)
        a, b, e = part("sub"), part("sup"), part("e")
        if a is None or b is None or e is None:
            return None
        base = Node("subsup", kids=[op, a, b]) if (a.kids or a.kind != "row") else op
        return Node("row", kids=[base, e])
    if tag == "func":
        a, e = part("fName"), part("e")
        return None if a is None or e is None else Node("row", kids=[a, Node("text", " ", upright=True), e])
    if tag in ("box", "groupChr", "acc", "bar", "borderBox"):
        return part("e")
    return None


def from_omml(el) -> Node | None:
    try:
        node = _from(el)
    except Exception:  # noqa: BLE001 - unusual OMML: keep it as a placeholder
        return None
    return node


def to_source(n: Node) -> str:
    """Tree -> linear syntax (used to edit an equation again)."""
    def grp(x: Node) -> str:
        s = to_source(x)
        simple = x.kind == "text" and (len(x.text) == 1 or x.text.replace(".", "").replace(",", "").isdigit())
        return s if simple else f"({s})"

    if n.kind == "row":
        out = ""
        for k in n.kids:
            piece = to_source(k)
            if out and piece and out[-1].isalnum() and piece[0].isalnum():
                out += " "
            out += piece
        return out
    if n.kind == "text":
        rev = {v: k for k, v in SYMBOLS.items() if k not in ("{", "}")}
        out = []
        for idx, ch in enumerate(n.text):
            if ch in rev and not ch.isascii():
                nxt = n.text[idx + 1:idx + 2]
                out.append(f"\\{rev[ch]}" + (" " if nxt.isalpha() else ""))
            elif ch == "−":
                out.append("-")
            elif ch == "·":
                out.append("*")
            else:
                out.append(ch)
        return "".join(out)
    if n.kind == "frac":
        return f"{grp(n.kids[0])}/{grp(n.kids[1])}"
    if n.kind == "sup":
        return f"{to_source(n.kids[0])}^{grp(n.kids[1])}"
    if n.kind == "sub":
        return f"{to_source(n.kids[0])}_{grp(n.kids[1])}"
    if n.kind == "subsup":
        return f"{to_source(n.kids[0])}_{grp(n.kids[1])}^{grp(n.kids[2])}"
    if n.kind == "sqrt":
        return f"sqrt({to_source(n.kids[0])})"
    if n.kind == "paren":
        o = n.open if n.open != "{" else "\\{"
        c = n.close if n.close != "}" else "\\}"
        if not n.open and not n.close:
            return "{" + to_source(n.kids[0]) + "}"
        return f"{o}{to_source(n.kids[0])}{c}"
    return ""


# -------------------------------------------------------------------- render
MATH_FAMILIES = ["Cambria Math", "STIX Two Math", "Latin Modern Math", "Times New Roman", "DejaVu Serif", "Serif"]


@dataclass
class _Box:
    w: float
    asc: float
    desc: float
    draw: object  # callable(painter, x, baseline)


def _font(px: float, italic: bool) -> QFont:
    f = QFont()
    f.setFamilies(MATH_FAMILIES)
    f.setPixelSize(max(6, round(px)))
    f.setItalic(italic)
    return f


def _layout(n: Node, px: float, color: QColor) -> _Box:
    if n.kind == "row":
        boxes = [_layout(k, px, color) for k in n.kids]
        if not boxes:
            return _Box(px * 0.3, px * 0.7, px * 0.2, lambda p, x, y: None)
        gaps = []
        for k in n.kids:
            op = k.kind == "text" and k.text in "=+−-<>≤≥≠≈±×÷→⇒⇔∈≡"
            gaps.append(px * 0.22 if op else 0.0)
        w = sum(b.w for b in boxes) + sum(2 * g for g in gaps)
        asc = max(b.asc for b in boxes)
        desc = max(b.desc for b in boxes)

        def draw(p, x, y, boxes=boxes, gaps=gaps):
            for b, g in zip(boxes, gaps):
                x += g
                b.draw(p, x, y)
                x += b.w + g
        return _Box(w, asc, desc, draw)
    if n.kind == "text":
        big = n.text in BIG_OPS
        f = _font(px * (1.4 if big else 1.0), italic=not n.upright)
        fm = QFontMetricsF(f)
        w = fm.horizontalAdvance(n.text) + (px * 0.08 if not n.upright else 0)

        def draw(p, x, y, f=f, t=n.text):
            p.setFont(f)
            p.setPen(color)
            p.drawText(QPointF(x, y), t)
        return _Box(w, fm.ascent(), fm.descent(), draw)
    if n.kind == "frac":
        a = _layout(n.kids[0], px * 0.9, color)
        b = _layout(n.kids[1], px * 0.9, color)
        w = max(a.w, b.w) + px * 0.3
        axis = px * 0.28
        gap = px * 0.12

        def draw(p, x, y, a=a, b=b, w=w):
            a.draw(p, x + (w - a.w) / 2, y - axis - gap - a.desc)
            b.draw(p, x + (w - b.w) / 2, y - axis + gap + b.asc)
            p.setPen(QPen(color, max(1.0, px / 18)))
            p.drawLine(QPointF(x + px * 0.05, y - axis), QPointF(x + w - px * 0.05, y - axis))
        return _Box(w, axis + gap + a.asc + a.desc, -axis + gap + b.asc + b.desc, draw)
    if n.kind in ("sup", "sub", "subsup"):
        base = _layout(n.kids[0], px, color)
        if n.kind == "sup":
            sub, sup = None, _layout(n.kids[1], px * 0.68, color)
        elif n.kind == "sub":
            sub, sup = _layout(n.kids[1], px * 0.68, color), None
        else:
            sub, sup = _layout(n.kids[1], px * 0.68, color), _layout(n.kids[2], px * 0.68, color)
        sw = max(sub.w if sub else 0, sup.w if sup else 0)
        up = base.asc * 0.55
        down = base.desc + px * 0.12
        asc = max(base.asc, up + (sup.asc if sup else 0))
        desc = max(base.desc, down + (sub.desc if sub else 0))

        def draw(p, x, y, base=base, sub=sub, sup=sup):
            base.draw(p, x, y)
            if sup:
                sup.draw(p, x + base.w + px * 0.03, y - up)
            if sub:
                sub.draw(p, x + base.w + px * 0.03, y + down)
        return _Box(base.w + sw + px * 0.08, asc, desc, draw)
    if n.kind == "sqrt":
        inner = _layout(n.kids[0], px, color)
        sign = px * 0.62
        top = inner.asc + px * 0.15

        def draw(p, x, y, inner=inner):
            path = QPainterPath(QPointF(x, y - px * 0.25))
            path.lineTo(x + sign * 0.25, y - px * 0.35)
            path.lineTo(x + sign * 0.55, y + inner.desc)
            path.lineTo(x + sign, y - top)
            path.lineTo(x + sign + inner.w + px * 0.1, y - top)
            p.setPen(QPen(color, max(1.0, px / 16)))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawPath(path)
            inner.draw(p, x + sign + px * 0.05, y)
        return _Box(sign + inner.w + px * 0.15, top + px * 0.08, inner.desc + px * 0.05, draw)
    if n.kind == "paren":
        inner = _layout(n.kids[0], px, color)
        h = inner.asc + inner.desc
        scale = max(1.0, h / (px * 1.15))
        f = _font(px * scale, False)
        fm = QFontMetricsF(f)
        ow = fm.horizontalAdvance(n.open) if n.open else 0
        cw = fm.horizontalAdvance(n.close) if n.close else 0
        shift = (inner.desc - inner.asc) / 2 + px * 0.3 * scale

        def draw(p, x, y, inner=inner):
            p.setFont(f)
            p.setPen(color)
            if n.open:
                p.drawText(QPointF(x, y + shift - px * 0.3 * (scale - 1) * 0.0), n.open)
            inner.draw(p, x + ow, y)
            if n.close:
                p.drawText(QPointF(x + ow + inner.w, y + shift - px * 0.3 * (scale - 1) * 0.0), n.close)
        asc = max(inner.asc, fm.ascent() - shift)
        desc = max(inner.desc, fm.descent() + shift)
        return _Box(ow + inner.w + cw, asc, desc, draw)
    return _Box(0, 0, 0, lambda p, x, y: None)


def render(node: Node, point_size: float = 12, color: str = "#000000") -> QImage:
    """Picture of the equation at *point_size* (96 DPI pixels, transparent background)."""
    px = point_size * 96 / 72
    box = _layout(node, px, QColor(color))
    pad = 2
    w = max(4, int(box.w + 2 * pad + 0.999))
    h = max(4, int(box.asc + box.desc + 2 * pad + 0.999))
    dpr = 2.0
    img = QImage(int(w * dpr), int(h * dpr), QImage.Format.Format_ARGB32_Premultiplied)
    img.setDevicePixelRatio(dpr)
    img.fill(Qt.GlobalColor.transparent)
    p = QPainter(img)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setRenderHint(QPainter.RenderHint.TextAntialiasing)
    box.draw(p, pad, pad + box.asc)
    p.end()
    return img


def size_of(img: QImage) -> tuple[float, float]:
    dpr = img.devicePixelRatio() or 1.0
    return img.width() / dpr, img.height() / dpr


__all__ = ["Node", "ParseError", "parse", "to_omml", "from_omml", "to_source", "render", "size_of", "SYMBOLS",
           "QRectF"]
