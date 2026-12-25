"""Formatting of text: works on the selected letters while typing, otherwise on all text of the selected objects."""
from __future__ import annotations

from typing import Any, Callable

from minioffice.i18n import tr
from minioffice.modules.slides import objects
from minioffice.modules.slides.controllers.base import Controller
from minioffice.modules.slides.oox import BODYPR_ORDER, FILLS, child, drop, local, put, solid, tag, xml
from minioffice.modules.slides.tables import cells_of, rows_of, tbl_of, tc_pr
from minioffice.modules.slides.textmodel import body_paras, body_runs, set_attr, set_para_child, set_run_child

SIZES = (8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96)
BULLETS = {"•": ("Arial", "•"), "◦": ("Courier New", "o"), "▪": ("Wingdings", "§"), "➢": ("Wingdings", "Ø"), "✓": ("Wingdings", "ü"), "❖": ("Wingdings", "v"), "–": ("Arial", "–")}
NUMBERS = {"arabicPeriod": "1. 2. 3.", "arabicParenR": "1) 2) 3)", "romanUcPeriod": "I. II. III.", "romanLcPeriod": "i. ii. iii.", "alphaUcPeriod": "A. B. C.",
           "alphaLcParenR": "a) b) c)", "alphaLcPeriod": "a. b. c."}
DIRECTIONS = {"horz": tr("Nằm ngang"), "vert": tr("Xoay 90°"), "vert270": tr("Xoay 270°")}
CASES = {"sentence": tr("Viết hoa đầu câu"), "lower": tr("chữ thường"), "upper": tr("CHỮ HOA"), "title": tr("Viết Hoa Mỗi Từ"), "toggle": tr("Đảo hoa thường")}


def change_case(s: str, how: str, start: bool = True) -> str:
    if how == "sentence":
        out, up = [], start
        for c in s.lower():
            out.append(c.upper() if up and c.isalpha() else c)
            up = False if c.isalnum() else (True if c in ".!?" else up)
        return "".join(out)
    if how == "title":
        return " ".join(w[:1].upper() + w[1:].lower() for w in s.split(" "))
    return {"lower": s.lower, "upper": s.upper, "toggle": s.swapcase}[how]()


class TextController(Controller):
    font_color = "C00000"
    highlight_color = "FFFF00"

    # --------------------------------------------------------- targets
    def bodies(self, els: list[Any] | None = None) -> list[Any]:
        """The <txBody> elements a command applies to."""
        out: list[Any] = []
        for e in self.tab.selected() if els is None else els:
            c = objects.core(e)
            tbl = tbl_of(c)
            if tbl is not None:
                area = self.tab.sel.cells if els is None else None
                for i, row in enumerate(rows_of(tbl)):
                    for j, tc in enumerate(cells_of(row)):
                        if (area is None or (area[0] <= i <= area[2] and area[1] <= j <= area[3])) and child(tc, "txBody") is not None:
                            out.append(child(tc, "txBody"))
            else:
                out += list(c.iter(tag("p:txBody")))
        return out

    def run(self, op: Callable[[Any], None], text: str, merge: str = "") -> None:
        ed = self.tab.canvas.editor
        if ed is not None:
            ed.apply_run(op)
            return
        if not self.els():
            return
        with self.tab.change(text, merge=merge):
            for b in self.bodies():
                for r in body_runs(b):
                    op(r)
        self.tab.format_changed()

    def para(self, op: Callable[[Any], None], text: str, merge: str = "") -> None:
        ed = self.tab.canvas.editor
        if ed is not None:
            ed.apply_para(op)
            return
        if not self.els():
            return
        with self.tab.change(text, merge=merge):
            for b in self.bodies():
                for p in body_paras(b):
                    op(p)
        self.tab.format_changed()

    def body(self, op: Callable[[Any], None], text: str, merge: str = "") -> None:
        """Change properties of the text area (direction, anchor, margins...)."""
        self.tab.finish_editing(select=True)
        if not self.els():
            return
        with self.tab.change(text, merge=merge):
            for b in self.bodies():
                pr = child(b, "bodyPr")
                if pr is None:
                    pr = xml("<a:bodyPr/>")
                    b.insert(0, pr)
                op(pr)

    def state(self) -> tuple[Any, Any, dict[str, str]] | None:
        """(RunStyle, ParaStyle, {"vert", "anchor"}) of the selection, for buttons and panels."""
        from minioffice.modules.slides.tables import TableLayout

        ed = self.tab.canvas.editor
        if ed is not None:
            r, p = ed.current()
            return r, p, {"vert": ed.td.chain.body_attr("vert", "horz"), "anchor": ed.td.chain.body_attr("anchor", "t"), "fit": ed.td.chain.autofit()}
        for e in self.tab.selected():
            c = objects.core(e)
            if tbl_of(c) is not None:
                lay = TableLayout(self.renderer, c, self.own)
                i, j = self.tab.sel.cells[:2] if self.tab.sel.cells else (0, 0)
                if i >= len(lay.rows) or j >= len(lay.cols):
                    continue
                tc = cells_of(lay.rows[i])[j]
                ch, body = lay.chain(i, j, tc), child(tc, "txBody")
                pr = child(tc, "tcPr")
                extra = {"vert": pr.get("vert", "horz") if pr is not None else "horz", "anchor": pr.get("anchor", "t") if pr is not None else "t", "fit": "noAutofit"}
            else:
                if local(c) == "grpSp":
                    c = next((s for s in c.iter(tag("p:sp")) if child(s, "txBody") is not None), c)
                ch, body = self.renderer.chain(c, self.own), child(c, "txBody")
                if ch is None:
                    continue
                extra = {"vert": ch.body_attr("vert", "horz"), "anchor": ch.body_attr("anchor", "t"), "fit": ch.autofit()}
            p = next((x for x in body if local(x) == "p"), None)
            ppr = child(p, "pPr") if p is not None else None
            ps = ch.para(ppr)
            r = child(p, "r", "fld") if p is not None else None
            rpr = child(r, "rPr") if r is not None else (child(p, "endParaRPr") if p is not None else None)
            return ch.run(rpr, ps.level), ps, extra
        return None

    def current_language(self) -> str:
        """Language written on the text of the selection, else of the slide."""
        els = self.tab.selected() or ([self.slide._element] if self.slide is not None else [])
        for e in els:
            for pr in e.iter(tag("a:rPr"), tag("a:endParaRPr")):
                if pr.get("lang"):
                    return pr.get("lang")
        return "vi-VN"

    def language(self, code: str) -> None:
        """Mark the selected text, or all text of the presentation, with a language."""
        def op(el: Any) -> None:
            el.set("lang", code)
        if self.tab.canvas.editor is not None or self.tab.selected():
            self.run(op, tr("Ngôn ngữ"))
        elif self.slide is not None and self.tab.may_change():
            with self.tab.change(tr("Ngôn ngữ"), slides=list(self.doc.slides)):
                for s in self.doc.slides:
                    for b in s._element.iter(tag("p:txBody"), tag("a:txBody")):
                        for r in body_runs(b):
                            op(r)
        self.tab.status.sync()

    # ------------------------------------------------------------ font
    def family(self, name: str) -> None:
        def op(el: Any) -> None:
            for t in ("latin", "ea", "cs"):
                set_run_child(xml(f'<a:{t} typeface="{objects.esc(name)}"/>'), t)(el)
        if name:
            self.run(op, tr("Phông chữ"), "family")

    def size(self, pt: float) -> None:
        if 1 <= pt <= 400:
            self.run(set_attr("sz", str(round(pt * 100))), tr("Cỡ chữ"), "size")

    def _step(self, d: int) -> None:
        st = self.state()
        base = st[0].size if st else 18.0

        def op(el: Any) -> None:
            cur = float(el.get("sz", base * 100)) / 100
            nxt = next((s for s in SIZES if s > cur + 0.01), cur + 10) if d > 0 else next((s for s in reversed(SIZES) if s < cur - 0.01), max(1, cur - 1))
            el.set("sz", str(round(nxt * 100)))
        self.run(op, tr("Cỡ chữ"), "sizestep")

    def size_up(self) -> None:
        self._step(1)

    def size_down(self) -> None:
        self._step(-1)

    def bold(self, on: bool) -> None:
        self.run(set_attr("b", "1" if on else "0"), tr("In đậm"))

    def italic(self, on: bool) -> None:
        self.run(set_attr("i", "1" if on else "0"), tr("In nghiêng"))

    def underline(self, on: bool) -> None:
        self.run(set_attr("u", "sng" if on else "none"), tr("Gạch chân"))

    def strike(self, on: bool) -> None:
        self.run(set_attr("strike", "sngStrike" if on else "noStrike"), tr("Gạch ngang"))

    def superscript(self, on: bool) -> None:
        self.run(set_attr("baseline", "30000" if on else None), tr("Chỉ số trên"))

    def subscript(self, on: bool) -> None:
        self.run(set_attr("baseline", "-25000" if on else None), tr("Chỉ số dưới"))

    def color(self, value: str | None) -> None:
        if value:
            self.font_color = value
        self.run(set_run_child(solid(value) if value else None, *FILLS), tr("Màu chữ"), "color")

    def color_last(self) -> None:
        self.color(self.font_color)

    def highlight(self, value: str | None) -> None:
        new = None
        if value:
            self.highlight_color = value
            new = xml("<a:highlight/>")
            new.append(solid(value)[0])
        self.run(set_run_child(new, "highlight"), tr("Tô sáng chữ"))

    def highlight_last(self) -> None:
        self.highlight(self.highlight_color)

    def spacing(self, pt: float) -> None:
        self.run(set_attr("spc", str(round(pt * 100)) if pt else None), tr("Giãn chữ"))

    def clear(self) -> None:
        def op(el: Any) -> None:
            for a in list(el.attrib):
                if a not in ("lang", "altLang", "dirty", "err"):
                    del el.attrib[a]
            for c in list(el):
                if local(c) != "hlinkClick":
                    el.remove(c)
        self.run(op, tr("Xóa định dạng chữ"))

    def case(self, how: str) -> None:
        ed = self.tab.canvas.editor
        if ed is not None:
            cur = ed.textCursor()
            if not cur.hasSelection():
                cur.select(cur.SelectionType.WordUnderCursor)
            a, b = cur.selectionStart(), cur.selectionEnd()
            text = cur.selectedText()
            new = change_case(text, how)
            if len(new) != len(text):
                return
            cur.beginEditBlock()
            for i, (x, y) in enumerate(zip(text, new)):  # letter by letter keeps the formatting
                if x != y:
                    cur.setPosition(a + i)
                    cur.deleteChar()
                    cur.insertText(y)
            cur.endEditBlock()
            cur.setPosition(a)
            cur.setPosition(b, cur.MoveMode.KeepAnchor)
            ed.setTextCursor(cur)
            return
        if not self.els():
            return
        with self.tab.change(tr("Đổi kiểu chữ hoa/thường")):
            for body in self.bodies():
                for p in body:
                    start = True
                    for t in p.iter(tag("a:t")):
                        t.text = change_case(t.text or "", how, start)
                        start = start and not any(c.isalnum() for c in t.text)

    # ------------------------------------------------------- paragraph
    def align(self, how: str, _on: bool = True) -> None:
        self.para(set_attr("algn", {"left": "l", "center": "ctr", "right": "r", "justify": "just"}.get(how, how)), tr("Căn lề"))
        self.tab.sync_actions()

    def bullets(self, char: str | bool = "•") -> None:
        st = self.state()
        if isinstance(char, bool):
            char = "•" if st is None or st[1].bullet[0] != "char" else ""
        self._list(f'<a:buFont typeface="{BULLETS[char][0]}"/><a:buChar char="{BULLETS[char][1]}"/>' if char else "", tr("Gạch đầu dòng"))

    def numbering(self, scheme: str | bool = "arabicPeriod") -> None:
        st = self.state()
        if isinstance(scheme, bool):
            scheme = "arabicPeriod" if st is None or st[1].bullet[0] != "num" else ""
        self._list(f'<a:buFont typeface="+mj-lt"/><a:buAutoNum type="{scheme}"/>' if scheme else "", tr("Đánh số"))

    def _list(self, inner: str, text: str) -> None:
        st = self.state()
        flat = st is None or st[1].left < 1

        def op(el: Any) -> None:
            drop(el, "buNone", "buChar", "buAutoNum", "buBlip", "buFont", "buFontTx")
            for c in xml(f"<a:pPr>{inner or '<a:buNone/>'}</a:pPr>"):
                set_para_child(c)(el)
            if inner and flat and el.get("marL") is None:
                el.set("marL", "342900")
                el.set("indent", "-342900")
            elif not inner:
                el.set("indent", "0")
                el.set("marL", str(457200 * int(el.get("lvl", 0))))
        self.para(op, text)
        self.tab.sync_actions()

    def level(self, d: int) -> None:
        def op(el: Any) -> None:
            v = max(0, min(8, int(el.get("lvl", 0)) + d))
            if el.get("marL") is not None:
                el.set("marL", str(max(0, int(el.get("marL")) + d * 457200)))
            el.set("lvl", str(v)) if v else el.attrib.pop("lvl", None)
        self.para(op, tr("Thụt lề"))

    def indent_more(self) -> None:
        self.level(1)

    def indent_less(self) -> None:
        self.level(-1)

    def line_spacing(self, value: float) -> None:
        self.para(set_para_child(xml(f'<a:lnSpc><a:spcPct val="{round(value * 100000)}"/></a:lnSpc>'), "lnSpc"), tr("Giãn dòng"), "linespacing")

    def para_spacing(self, before: float | None = None, after: float | None = None) -> None:
        def op(el: Any) -> None:
            for name, v in (("spcBef", before), ("spcAft", after)):
                if v is not None:
                    set_para_child(xml(f'<a:{name}><a:spcPts val="{round(v * 100)}"/></a:{name}>'), name)(el)
        self.para(op, tr("Giãn đoạn"), "paraspacing")

    def paragraph_dialog(self) -> None:
        from minioffice.modules.slides.dialogs.format_dialogs import ParagraphDialog

        st = self.state()
        if st is None:
            self.say(tr("Hãy chọn đối tượng có chữ"))
            return
        dlg = ParagraphDialog(st[1], self.tab)
        if self.tab.run(dlg):
            self.para(dlg.op(), tr("Đoạn văn"))

    # ------------------------------------------------------- text area
    def direction(self, vert: str) -> None:
        self._area("vert", vert, tr("Hướng chữ"))

    def anchor(self, how: str) -> None:
        self._area("anchor", how, tr("Căn dọc"))

    def _area(self, attr: str, value: str, text: str) -> None:
        self.tab.finish_editing(select=True)
        if not self.els():
            return
        with self.tab.change(text):
            for b in self.bodies():
                holder = b.getparent()
                pr = tc_pr(holder) if local(holder) == "tc" else child(b, "bodyPr")
                pr.set(attr, value)

    def autofit(self, how: str) -> None:
        """noAutofit, normAutofit (shrink text) or spAutoFit (resize shape)."""
        self.body(lambda pr: (drop(pr, "noAutofit", "normAutofit", "spAutoFit"), put(pr, xml(f"<a:{how}/>"), BODYPR_ORDER)), tr("Tự vừa chữ"))

    def wrap(self, on: bool) -> None:
        self.body(set_attr("wrap", "square" if on else "none"), tr("Ngắt dòng"))

    def margins(self, **px: float) -> None:
        def op(pr: Any) -> None:
            for k, v in px.items():
                pr.set(k, str(round(v * 9525)))
        self.body(op, tr("Lề trong"), "margins")

    # ---------------------------------------------------------- insert
    def insert(self, text: str) -> None:
        """Add text at the cursor, at the end of the selected object, or in a new text box."""
        ed = self.tab.canvas.editor
        if ed is not None:
            ed.insert(text)
            return
        items = self.tab.canvas.items_selected()
        if len(items) == 1 and self.tab.canvas.edit_text(items[0], cell=self.tab.sel.cells[:2] if self.tab.sel.cells else None):
            self.tab.canvas.editor.insert(text)
            return
        self.hub.insert.textbox_with(text)
