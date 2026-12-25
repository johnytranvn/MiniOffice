"""Data validation rules of a worksheet (openpyxl's own records): checks and list choices."""
from __future__ import annotations

import datetime as _dt
from typing import Any

from minioffice.i18n import tr
from minioffice.modules.sheet import formula as fx

TYPES = {"any": tr("Giá trị bất kỳ"), "whole": tr("Số nguyên"), "decimal": tr("Số thập phân"), "list": tr("Danh sách"),
         "date": tr("Ngày"), "time": tr("Giờ"), "textLength": tr("Độ dài chữ"), "custom": tr("Công thức tùy chỉnh")}


def rule_at(ws: Any, r: int, c: int) -> Any | None:
    for dv in ws.data_validations.dataValidation:
        if any(a.min_row <= r <= a.max_row and a.min_col <= c <= a.max_col for a in dv.sqref.ranges):
            return dv
    return None


def choices(doc: Any, ws: Any, r: int, c: int) -> list[str] | None:
    """Items of a list validation at a cell, or None."""
    from minioffice.modules.sheet.model import format_value

    dv = rule_at(ws, r, c)
    if dv is None or dv.type != "list" or not dv.formula1:
        return None
    src = str(dv.formula1)
    if src.startswith('"'):
        return [s.strip() for s in src.strip('"').split(",")]
    try:
        v = doc.engine._eval(fx.parse("=" + src.lstrip("=")), ws.title)
    except Exception:  # noqa: BLE001 - a broken source gives no choices
        return []
    vals = v.flat() if isinstance(v, fx.Range) else [v]
    return [format_value(x) for x in vals if x not in (None, "")]


def _num(v: Any) -> float | None:
    if isinstance(v, (_dt.datetime, _dt.date, _dt.time)):
        return fx.to_serial(v)
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def allowed(doc: Any, ws: Any, r: int, c: int, value: Any, dv: Any) -> bool:
    from minioffice.modules.sheet.model import format_value

    if value in (None, ""):
        return dv.allowBlank is not False
    if isinstance(value, str) and value.startswith("="):
        return True  # formulas are checked by their author, as the result may change later
    t = dv.type
    if t in (None, "none", "any"):
        return True
    if t == "list":
        items = choices(doc, ws, r, c) or []
        return not items or format_value(value).strip().lower() in (i.lower() for i in items)

    def operand(f: Any) -> Any:
        return doc.engine.evaluate("=" + str(f).lstrip("="), ws.title)

    try:
        if t == "custom":
            return bool(operand(dv.formula1))
        if t == "textLength":
            x: float | None = len(format_value(value))
        else:
            x = _num(value)
            if x is None or (t == "whole" and not float(x).is_integer()):
                return False
        a = _num(operand(dv.formula1))
        b = _num(operand(dv.formula2)) if dv.formula2 not in (None, "") else None
        if a is None:
            return True
        op = dv.operator or "between"
        if op in ("between", "notBetween"):
            inside = a <= x <= (b if b is not None else a)
            return inside == (op == "between")
        return {"equal": x == a, "notEqual": x != a, "greaterThan": x > a, "lessThan": x < a,
                "greaterThanOrEqual": x >= a, "lessThanOrEqual": x <= a}[op]
    except Exception:  # noqa: BLE001 - never block typing because a rule cannot be evaluated
        return True


def check(doc: Any, ws: Any, r: int, c: int, value: Any) -> str:
    dv = rule_at(ws, r, c)
    if dv is None or dv.showErrorMessage is False or allowed(doc, ws, r, c, value, dv):
        return ""
    if (dv.errorStyle or "stop") != "stop":
        return ""
    return dv.error or tr("Giá trị không hợp lệ theo quy tắc xác thực dữ liệu của ô này.")
