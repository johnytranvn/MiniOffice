"""AutoFilter criteria: read and written as real Excel filters (openpyxl records), evaluated here."""
from __future__ import annotations

import re
from typing import Any

from openpyxl.worksheet.filters import CustomFilter, CustomFilters, FilterColumn, Filters

from minioffice.i18n import tr
from minioffice.modules.sheet.model import format_value

CONDITIONS = {
    "": tr("Theo danh sách"), "contains": tr("Chứa"), "notcontains": tr("Không chứa"), "begins": tr("Bắt đầu bằng"), "ends": tr("Kết thúc bằng"),
    "equal": tr("Bằng"), "notEqual": tr("Khác"), "greaterThan": tr("Lớn hơn"), "greaterThanOrEqual": tr("Lớn hơn hoặc bằng"),
    "lessThan": tr("Nhỏ hơn"), "lessThanOrEqual": tr("Nhỏ hơn hoặc bằng"),
}


def escape(text: str) -> str:
    return re.sub(r"([*?~])", r"~\1", text)


def by_values(col_id: int, values: set[str]) -> FilterColumn:
    return FilterColumn(colId=col_id, filters=Filters(blank="" in values or None, filter=sorted(v for v in values if v != "")))


def by_condition(col_id: int, kind: str, text: str) -> FilterColumn:
    op, val = {"contains": ("equal", f"*{escape(text)}*"), "notcontains": ("notEqual", f"*{escape(text)}*"),
               "begins": ("equal", f"{escape(text)}*"), "ends": ("equal", f"*{escape(text)}")}.get(kind, (kind, text))
    return FilterColumn(colId=col_id, customFilters=CustomFilters(customFilter=[CustomFilter(operator=op, val=val)]))


def _pattern(text: str) -> re.Pattern:
    out, i = "", 0
    while i < len(text):
        ch = text[i]
        if ch == "~" and i + 1 < len(text):
            out += re.escape(text[i + 1])
            i += 1
        else:
            out += ".*" if ch == "*" else ("." if ch == "?" else re.escape(ch))
        i += 1
    return re.compile(out + r"\Z", re.I | re.S)


def _number(v: Any) -> float | None:
    from minioffice.modules.sheet.formula import to_serial
    from minioffice.modules.sheet.workbook_io import parse_input

    if isinstance(v, str):
        v = parse_input(v)
    if hasattr(v, "year") or hasattr(v, "hour"):
        return to_serial(v)
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _custom(cf: Any, value: Any, text: str) -> bool:
    op, want = cf.operator or "equal", str(cf.val if cf.val is not None else "")
    if op in ("equal", "notEqual"):
        a, b = _number(value) if not isinstance(value, str) else None, _number(want)
        same = a == b if a is not None and b is not None else bool(_pattern(want.strip()).match(text))
        return same if op == "equal" else not same
    a, b = _number(value) if not isinstance(value, str) else None, _number(want)
    if a is None or b is None:
        if not isinstance(value, str) or b is not None:
            return False
        x, y = text.lower(), want.lower()
    else:
        x, y = a, b
    return {"greaterThan": x > y, "greaterThanOrEqual": x >= y, "lessThan": x < y, "lessThanOrEqual": x <= y}[op]


def passes(column: FilterColumn, value: Any, text: str, ranks: dict | None = None) -> bool:
    """Does a cell pass one column's criteria? Unknown criteria (colour, dynamic...) let everything pass."""
    if column.filters is not None:
        f = column.filters
        if value in (None, ""):
            return bool(f.blank)
        wanted = {str(x).lower() for x in f.filter}
        if text.lower() in wanted or format_value(value).lower() in wanted:
            return True
        if hasattr(value, "year"):
            for d in f.dateGroupItem:
                if all(getattr(d, k) in (None, getattr(value, k, None)) for k in ("year", "month", "day")):
                    return True
        return False
    if column.customFilters is not None:
        tests = [_custom(cf, value, text) for cf in column.customFilters.customFilter]
        return all(tests) if column.customFilters._and else any(tests)
    if column.top10 is not None and ranks is not None:
        n = _number(value)
        return n is not None and (n >= ranks["hi"] if column.top10.top is not False else n <= ranks["lo"])
    return True


def rank_limits(column: FilterColumn, values: list[Any]) -> dict | None:
    if column.top10 is None:
        return None
    nums = sorted(n for v in values if not isinstance(v, str) and (n := _number(v)) is not None)
    if not nums:
        return {"hi": float("inf"), "lo": float("-inf")}
    k = int(column.top10.val or 10)
    if column.top10.percent:
        k = max(1, len(nums) * k // 100)
    k = min(k, len(nums))
    return {"hi": nums[-k], "lo": nums[k - 1]}


def label(column: FilterColumn) -> str:
    if column.filters is not None:
        return ", ".join([*map(str, column.filters.filter), *([tr("(Trống)")] if column.filters.blank else [])])
    if column.customFilters is not None:
        return "; ".join(f"{CONDITIONS.get(c.operator or 'equal', c.operator)} {c.val}" for c in column.customFilters.customFilter)
    return tr("Điều kiện khác")
