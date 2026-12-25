"""Conditional formatting: which rule applies to a cell and how it changes its look (no widgets).

The rules are the worksheet's own openpyxl rules, so they are saved as real Excel rules. Icon sets and
rarely used rule types are kept in the file but not drawn.
"""
from __future__ import annotations

from dataclasses import replace
from typing import Any

from openpyxl.formula.translate import Translator
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule, Rule
from openpyxl.styles import Font, PatternFill
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils.cell import get_column_letter
from PySide6.QtGui import QColor

from minioffice.i18n import tr
from minioffice.modules.sheet import formula as fx
from minioffice.modules.sheet.styles import CellStyle, resolve_color, theme_of

LOOKS = {  # preset highlight colours: (label, font, fill)
    "red": (tr("Chữ đỏ, nền hồng"), "9C0006", "FFC7CE"),
    "yellow": (tr("Chữ nâu, nền vàng"), "9C5700", "FFEB9C"),
    "green": (tr("Chữ xanh, nền xanh nhạt"), "006100", "C6EFCE"),
    "bold": (tr("Chữ đỏ"), "FF0000", None),
}
OPS = {"greaterThan": tr("Lớn hơn"), "lessThan": tr("Nhỏ hơn"), "between": tr("Trong khoảng"), "equal": tr("Bằng"),
       "notEqual": tr("Khác"), "greaterThanOrEqual": tr("Lớn hơn hoặc bằng"), "lessThanOrEqual": tr("Nhỏ hơn hoặc bằng")}


def _num(v: Any) -> float | None:
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _dxf(look: str) -> dict:
    _label, color, fill = LOOKS[look]
    return {"font": Font(color="FF" + color), "fill": PatternFill(bgColor="FF" + fill, fill_type="solid") if fill else None}


def make_rule(kind: str, args: list[str], look: str = "red", first: str = "A1") -> Rule:
    """A rule from the dialog: *kind* is an operator, or contains / duplicate / unique / top / bottom / above /
    below / formula / scale / bar."""
    st = _dxf(look) if look in LOOKS else {}
    if kind in OPS:
        return CellIsRule(operator=kind, formula=[_operand(a) for a in args if a != ""], **st)
    if kind == "formula":
        return FormulaRule(formula=[args[0].lstrip("=")], **st)
    if kind == "contains":
        text = args[0].replace('"', '""')
        return Rule(type="containsText", operator="containsText", text=args[0], dxf=DifferentialStyle(**st),
                    formula=[f'NOT(ISERROR(SEARCH("{text}",{first})))'])
    if kind in ("duplicate", "unique"):
        return Rule(type="duplicateValues" if kind == "duplicate" else "uniqueValues", dxf=DifferentialStyle(**st))
    if kind in ("top", "bottom"):
        return Rule(type="top10", rank=max(1, int(float(args[0] or 10))), bottom=kind == "bottom" or None,
                    dxf=DifferentialStyle(**st))
    if kind in ("above", "below"):
        return Rule(type="aboveAverage", aboveAverage=kind == "above", dxf=DifferentialStyle(**st))
    if kind == "scale":
        lo, mid, hi = (args + ["F8696B", "FFEB84", "63BE7B"][len(args):])[:3]
        return ColorScaleRule(start_type="min", start_color=lo, mid_type="percentile", mid_value=50, mid_color=mid,
                              end_type="max", end_color=hi)
    if kind == "bar":
        return DataBarRule(start_type="min", end_type="max", color=(args or ["638EC6"])[0])
    raise ValueError(kind)


def _operand(text: str) -> str:
    t = text.strip()
    if t.startswith("="):
        return t[1:]
    try:
        float(t.replace(",", "."))
        return t.replace(",", ".")
    except ValueError:
        return '"' + t.replace('"', '""') + '"'


def describe(rule: Rule) -> str:
    f = ", ".join(str(x) for x in (rule.formula or []))
    if rule.type == "cellIs":
        return f"{OPS.get(rule.operator, rule.operator)} {f}"
    return {"containsText": tr("Chứa chữ: {v}", v=rule.text or f), "duplicateValues": tr("Giá trị trùng lặp"),
            "uniqueValues": tr("Giá trị duy nhất"), "colorScale": tr("Thang màu"), "dataBar": tr("Thanh dữ liệu"),
            "expression": tr("Công thức: {v}", v=f), "aboveAverage": tr("So với trung bình"),
            "top10": (tr("{n} giá trị nhỏ nhất", n=rule.rank) if rule.bottom else tr("{n} giá trị lớn nhất", n=rule.rank)),
            }.get(rule.type, str(rule.type))


class ConditionalFormats:
    """Evaluates the rules of one worksheet; statistics are kept until the workbook changes."""

    def __init__(self, doc: Any, ws: Any) -> None:
        self.doc, self.ws = doc, ws
        self._epoch = -1
        self._rules: list[tuple[list[tuple], Rule, dict]] = []

    def _load(self) -> None:
        self._epoch = self.doc.epoch
        items = []
        for cf in self.ws.conditional_formatting:
            areas = [(r.min_row, r.min_col, r.max_row, r.max_col) for r in cf.cells.ranges]
            for rule in cf.rules:
                items.append((areas, rule, {}))
        items.sort(key=lambda t: t[1].priority or 0)
        self._rules = items

    def __bool__(self) -> bool:
        if self._epoch != self.doc.epoch:
            self._load()
        return bool(self._rules)

    def _stats(self, areas: list[tuple], st: dict) -> dict:
        if not st:
            vals, seen = [], {}
            for r1, c1, r2, c2 in areas:
                for r in range(r1, min(r2, self.ws.max_row) + 1):
                    for c in range(c1, min(c2, self.ws.max_column) + 1):
                        if (r, c) not in self.ws._cells:
                            continue
                        v = self.doc.value(self.ws, r, c)
                        n = _num(v)
                        if n is not None:
                            vals.append(n)
                        if v not in (None, ""):
                            k = str(v).lower()
                            seen[k] = seen.get(k, 0) + 1
            vals.sort()
            st.update(vals=vals, seen=seen, mean=sum(vals) / len(vals) if vals else 0.0)
        return st

    def apply(self, r: int, c: int, value: Any, style: CellStyle) -> CellStyle:
        kw: dict[str, Any] = {}
        for areas, rule, st in self._rules:
            hit = next((a for a in areas if a[0] <= r <= a[2] and a[1] <= c <= a[3]), None)
            if hit is None:
                continue
            if rule.type == "colorScale":
                col = self._scale(rule, self._stats(areas, st), value)
                if col is not None:
                    kw.setdefault("fill", col)
                continue
            if rule.type == "dataBar":
                n = _num(value)
                s = self._stats(areas, st)
                if n is not None and s["vals"]:
                    lo, hi = min(0.0, s["vals"][0]), s["vals"][-1]
                    frac = (n - lo) / (hi - lo) if hi > lo else 1.0
                    col = resolve_color(rule.dataBar.color, theme_of(self.doc.wb)) or QColor("#638EC6")
                    kw.setdefault("bar", (max(0.0, min(1.0, frac)), col))
                continue
            if not self._matches(rule, areas, st, r, c, value):
                continue
            dxf = rule.dxf
            if dxf is not None:
                theme = theme_of(self.doc.wb)
                if dxf.font is not None:
                    if (col := resolve_color(dxf.font.color, theme)) is not None:
                        kw.setdefault("color", col)
                    if dxf.font.b:
                        kw.setdefault("bold", True)
                    if dxf.font.i:
                        kw.setdefault("italic", True)
                if dxf.fill is not None:
                    col = resolve_color(dxf.fill.bgColor, theme) or resolve_color(dxf.fill.fgColor, theme)
                    if col is not None:
                        kw.setdefault("fill", col)
            if rule.stopIfTrue:
                break
        return replace(style, **kw) if kw else style

    def _formula(self, text: str, areas: list[tuple], r: int, c: int) -> Any:
        origin = f"{get_column_letter(min(a[1] for a in areas))}{min(a[0] for a in areas)}"
        f = "=" + str(text).lstrip("=")
        here = f"{get_column_letter(c)}{r}"
        if here != origin:
            f = Translator(f, origin=origin).translate_formula(here)
        return self.doc.engine.evaluate(f, self.ws.title)

    def _matches(self, rule: Rule, areas: list[tuple], st: dict, r: int, c: int, value: Any) -> bool:
        try:
            t = rule.type
            if t == "cellIs":
                if value is None or isinstance(value, fx.XlError):
                    return False
                args = [self._formula(f, areas, r, c) for f in rule.formula]
                if rule.operator in ("between", "notBetween"):
                    lo, hi = args[:2]
                    inside = fx._compare(">=", value, lo) and fx._compare("<=", value, hi)
                    return inside == (rule.operator == "between")
                if fx._type_rank(value) != fx._type_rank(args[0]) and rule.operator not in ("equal", "notEqual"):
                    return False
                op = {"greaterThan": ">", "lessThan": "<", "equal": "=", "notEqual": "<>", "greaterThanOrEqual": ">=",
                      "lessThanOrEqual": "<="}.get(rule.operator)
                return bool(op) and fx._compare(op, value, args[0])
            if t in ("containsText", "notContainsText", "beginsWith", "endsWith"):
                text, needle = str("" if value is None else value).lower(), str(rule.text or "").lower()
                return {"containsText": needle in text, "notContainsText": needle not in text,
                        "beginsWith": text.startswith(needle), "endsWith": text.endswith(needle)}[t]
            if t == "expression":
                v = self._formula(rule.formula[0], areas, r, c)
                return bool(v) and not isinstance(v, str)
            s = self._stats(areas, st)
            if t in ("duplicateValues", "uniqueValues"):
                n = s["seen"].get(str(value).lower(), 0) if value not in (None, "") else 0
                return n > 1 if t == "duplicateValues" else n == 1
            n = _num(value)
            if n is None or not s["vals"]:
                return False
            if t == "aboveAverage":
                return n > s["mean"] if rule.aboveAverage is not False else n < s["mean"]
            if t == "top10":
                k = rule.rank or 10
                if rule.percent:
                    k = max(1, len(s["vals"]) * k // 100)
                k = min(k, len(s["vals"]))
                return n <= s["vals"][k - 1] if rule.bottom else n >= s["vals"][-k]
        except Exception:  # noqa: BLE001 - a rule that cannot be evaluated simply does not apply
            return False
        return False

    def _scale(self, rule: Rule, s: dict, value: Any) -> QColor | None:
        n = _num(value)
        vals = s["vals"]
        cs = rule.colorScale
        if n is None or not vals or cs is None:
            return None
        pts = []
        for o, col in zip(cs.cfvo, cs.color):
            if o.type == "min":
                x = vals[0]
            elif o.type == "max":
                x = vals[-1]
            elif o.type == "num":
                x = float(o.val)
            elif o.type == "percent":
                x = vals[0] + (vals[-1] - vals[0]) * float(o.val) / 100
            else:
                x = vals[min(len(vals) - 1, int(round((len(vals) - 1) * float(o.val or 50) / 100)))]
            pts.append((x, resolve_color(col, theme_of(self.doc.wb)) or QColor("#FFFFFF")))
        if n <= pts[0][0]:
            return pts[0][1]
        for (x0, a), (x1, b) in zip(pts, pts[1:]):
            if n <= x1:
                k = (n - x0) / (x1 - x0) if x1 > x0 else 1.0
                return QColor(*(round(p + (q - p) * k) for p, q in zip(a.getRgb()[:3], b.getRgb()[:3])))
        return pts[-1][1]
