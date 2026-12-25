"""Function library of MiniSpreadsheet: catalogue (category, arguments, help) and the functions that
extend the basic ones built into :mod:`formula`.

``CATALOG`` drives the Formula tab menus, the Insert Function dialog and the argument dialog. A
function listed here is always computed by MiniSpreadsheet; anything else in a file keeps its original
formula and shows the value stored by Excel.
"""
from __future__ import annotations

import datetime as _dt
import math
import re
import statistics
from typing import Any, Callable

from minioffice.i18n import tr
from minioffice.modules.sheet import formula as fx

CATEGORIES = {
    "financial": tr("Tài chính"), "logical": tr("Logic"), "text": tr("Hàm văn bản"), "date": tr("Ngày và giờ"),
    "lookup": tr("Tra cứu và tham chiếu"), "math": tr("Toán học và lượng giác"), "stat": tr("Thống kê"),
    "engineering": tr("Kỹ thuật"), "info": tr("Thông tin"), "database": tr("Cơ sở dữ liệu"),
}

_n, _t = fx._num, fx._text


def _r(err: fx.XlError) -> None:
    raise fx._Raise(err)


def _rng(v: Any) -> fx.Range:
    return v if isinstance(v, fx.Range) else fx.Range([[v]])


def _nums(args) -> list[float]:
    return fx._numbers(list(args))


def _nonempty(args) -> list[float]:
    vals = _nums(args)
    if not vals:
        _r(fx.NUM)
    return vals


def _date(v: Any) -> _dt.datetime:
    v = fx._scalar(v)
    if isinstance(v, _dt.datetime):
        return v
    if isinstance(v, _dt.date):
        return _dt.datetime.combine(v, _dt.time())
    if isinstance(v, str):
        for f in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
            try:
                return _dt.datetime.strptime(v.strip(), f)
            except ValueError:
                continue
        _r(fx.VALUE)
    return fx.EPOCH + _dt.timedelta(days=float(_n(v)))


def _add_months(d: _dt.datetime, k: int) -> _dt.datetime:
    import calendar

    m = d.month - 1 + k
    y, m = d.year + m // 12, m % 12 + 1
    return d.replace(year=y, month=m, day=min(d.day, calendar.monthrange(y, m)[1]))


# ------------------------------------------------------------------ lookup
def _same(a: Any, b: Any) -> bool:
    if a is None or isinstance(a, fx.XlError):
        return False
    try:
        return fx._type_rank(a) == fx._type_rank(b) and fx._compare("=", a, b)
    except fx._Raise:
        return False


def _find(vals: list[Any], key: Any, mode: int) -> int:
    """Index of *key*: mode 0 exact (with wildcards), 1 last value <= key, -1 last value >= key."""
    key = fx._scalar(key)
    if isinstance(key, fx.XlError):
        _r(key)
    if mode == 0:
        if isinstance(key, str) and any(ch in key for ch in "*?"):
            test = fx._criteria(key)
            for i, v in enumerate(vals):
                if isinstance(v, str) and test(v):
                    return i
        for i, v in enumerate(vals):
            if _same(v, key):
                return i
        _r(fx.NA)
    best = -1
    for i, v in enumerate(vals):
        if v is None or isinstance(v, fx.XlError) or fx._type_rank(v) != fx._type_rank(key):
            continue
        if fx._compare("<=" if mode > 0 else ">=", v, key):
            best = i
        else:
            break
    if best < 0:
        _r(fx.NA)
    return best


def _vlookup(key, table, col, approx=True):
    t = _rng(table)
    c = int(_n(col))
    if c < 1:
        _r(fx.VALUE)
    if c > t.shape[1]:
        _r(fx.REF)
    i = _find([row[0] for row in t.values], key, 1 if approx is None or fx._bool(approx) else 0)
    return t.values[i][c - 1]


def _hlookup(key, table, row, approx=True):
    t = _rng(table)
    return _vlookup(key, fx.Range([list(x) for x in zip(*t.values)]), row, approx)


def _index(rng, row=0, col=None):
    t = _rng(rng)
    rows, cols = t.shape
    r, c = int(_n(row)), int(_n(col)) if col is not None else 0
    if col is None and rows == 1:
        r, c = 1, r
    elif col is None and cols == 1:
        c = 1
    if r > rows or c > cols or r < 0 or c < 0:
        _r(fx.REF)
    if r and c:
        return t.values[r - 1][c - 1]
    if r:
        return fx.Range([t.values[r - 1]])
    if c:
        return fx.Range([[x[c - 1]] for x in t.values])
    return t


def _match(key, rng, mode=1):
    m = _n(mode) if mode is not None else 1
    return _find(list(_rng(rng).flat()), key, 0 if m == 0 else (1 if m > 0 else -1)) + 1


def _xlookup(key, look, ret, missing=None, *_):
    vals = list(_rng(look).flat())
    r = _rng(ret)
    try:
        i = _find(vals, key, 0)
    except fx._Raise as e:
        if e.err == fx.NA and missing is not None:
            return missing
        raise
    return r.values[i][0] if r.shape[0] == len(vals) else r.values[0][i]


def _lookup(key, look, ret=None):
    a = list(_rng(look).flat())
    b = list(_rng(ret).flat()) if ret is not None else a
    return b[_find(a, key, 1)]


# ------------------------------------------------------------- conditional
def _ifs_match(pairs) -> list[int]:
    ok: list[int] | None = None
    for rng, crit in zip(pairs[::2], pairs[1::2]):
        test = fx._criteria(crit)
        hit = {i for i, v in enumerate(_rng(rng).flat()) if test(v)}
        ok = sorted(hit if ok is None else set(ok) & hit)
    return ok or []


def _agg_ifs(fn, target, pairs):
    flat = list(_rng(target).flat())
    vals = [flat[i] for i in _ifs_match(pairs) if i < len(flat) and isinstance(flat[i], (int, float))
            and not isinstance(flat[i], bool)]
    return fn(vals)


def _mean(v):
    return sum(v) / len(v) if v else _r(fx.DIV0)


def _sumproduct(*args):
    flats = [list(_rng(a).flat()) for a in args]
    if len({len(f) for f in flats}) != 1:
        _r(fx.VALUE)
    total = 0
    for row in zip(*flats):
        p = 1
        for v in row:
            if isinstance(v, fx.XlError):
                _r(v)
            p *= v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0
        total += p
    return total


def _pct(vals, k):
    vals = sorted(vals)
    if not 0 <= k <= 1:
        _r(fx.NUM)
    x = k * (len(vals) - 1)
    lo = math.floor(x)
    return vals[lo] + (x - lo) * (vals[min(lo + 1, len(vals) - 1)] - vals[lo])


def _need(vals, n):
    return vals if len(vals) >= n else _r(fx.DIV0)


def _subtotal(code, *rngs):
    c = int(_n(code)) % 100
    names = {1: "AVERAGE", 2: "COUNT", 3: "COUNTA", 4: "MAX", 5: "MIN", 6: "PRODUCT", 9: "SUM"}
    if c in (7, 8, 10, 11):
        f = {7: statistics.stdev, 8: statistics.pstdev, 10: statistics.variance, 11: statistics.pvariance}[c]
        return f(_need(_nums(rngs), 2))
    if c not in names:
        _r(fx.VALUE)
    if c == 3:
        return sum(1 for a in rngs for v in _rng(a).flat() if v not in (None, ""))
    vals = _nums(rngs)
    return {"AVERAGE": _mean, "COUNT": len, "MAX": lambda v: max(v, default=0), "MIN": lambda v: min(v, default=0),
            "PRODUCT": math.prod, "SUM": sum}[names[c]](vals)


# --------------------------------------------------------------- financial
def _pmt(rate, nper, pv, fv=0, typ=0):
    r, n, pv, fv, typ = (_n(x) for x in (rate, nper, pv, fv, typ))
    if n == 0:
        _r(fx.NUM)
    if r == 0:
        return -(pv + fv) / n
    q = (1 + r) ** n
    return -(pv * q + fv) * r / ((1 + r * typ) * (q - 1))


def _fv(rate, nper, pmt, pv=0, typ=0):
    r, n, p, pv, typ = (_n(x) for x in (rate, nper, pmt, pv, typ))
    if r == 0:
        return -(pv + p * n)
    q = (1 + r) ** n
    return -(pv * q + p * (1 + r * typ) * (q - 1) / r)


def _pv(rate, nper, pmt, fv=0, typ=0):
    r, n, p, fv, typ = (_n(x) for x in (rate, nper, pmt, fv, typ))
    if r == 0:
        return -(fv + p * n)
    q = (1 + r) ** n
    return -(fv + p * (1 + r * typ) * (q - 1) / r) / q


def _nper(rate, pmt, pv, fv=0, typ=0):
    r, p, pv, fv, typ = (_n(x) for x in (rate, pmt, pv, fv, typ))
    if r == 0:
        return -(pv + fv) / p
    a = p * (1 + r * typ) / r
    return math.log((a - fv) / (a + pv)) / math.log(1 + r)


def solve(f: Callable[[float], float], guess: float, lo: float = -0.999, hi: float = 1e6) -> float:
    """Root of *f* near *guess*: secant steps, then bisection on a bracket found around it."""
    x0, x1 = guess, guess * 1.1 + 0.01
    try:
        f0, f1 = f(x0), f(x1)
        for _ in range(100):
            if abs(f1) < 1e-10:
                return x1
            if f1 == f0:
                break
            x2 = x1 - f1 * (x1 - x0) / (f1 - f0)
            if not lo < x2 < hi:
                break
            x0, f0, x1, f1 = x1, f1, x2, f(x2)
        if abs(f1) < 1e-7:
            return x1
    except (OverflowError, ZeroDivisionError, ValueError):
        pass
    step = max(0.05, abs(guess) * 0.1)
    a = b = guess
    for _ in range(80):
        a, b = max(lo, a - step), min(hi, b + step)
        step *= 1.5
        try:
            fa, fb = f(a), f(b)
        except (OverflowError, ZeroDivisionError, ValueError):
            continue
        if fa * fb <= 0:
            for _ in range(200):
                m = (a + b) / 2
                fm = f(m)
                if fa * fm <= 0:
                    b = m
                else:
                    a, fa = m, fm
            return (a + b) / 2
    _r(fx.NUM)


def _irr(rng, guess=0.1):
    vals = _nums([rng])
    if not (any(v > 0 for v in vals) and any(v < 0 for v in vals)):
        _r(fx.NUM)
    return solve(lambda r: sum(v / (1 + r) ** i for i, v in enumerate(vals)), _n(guess))


def _rate(nper, pmt, pv, fv=0, typ=0, guess=0.1):
    return solve(lambda r: _fv(r, nper, pmt, pv, typ) - _n(fv) if r else _fv(0, nper, pmt, pv, typ) - _n(fv), _n(guess))


# -------------------------------------------------------------------- text
def _find_text(needle, hay, start=1, ci=False):
    a, b, s = _t(needle), _t(hay), int(_n(start))
    if ci and re.search(r"[*?~]", a):  # SEARCH accepts wildcards
        out = "".join(re.escape(m[1:]) if len(m) > 1 else {"*": ".*?", "?": "."}.get(m, re.escape(m)) for m in re.findall(r"~[*?~]|.", a, re.S))
        hit = re.compile(out, re.I | re.S).search(b, s - 1) if s >= 1 else None
        return hit.start() + 1 if hit else _r(fx.VALUE)
    if ci:
        a, b = a.lower(), b.lower()
    i = b.find(a, s - 1)
    return i + 1 if i >= 0 and s >= 1 else _r(fx.VALUE)


def _substitute(text, old, new, nth=None):
    t, o, n = _t(text), _t(old), _t(new)
    if not o:
        return t
    if nth is None:
        return t.replace(o, n)
    pos, k = -1, int(_n(nth))
    for _ in range(k):
        pos = t.find(o, pos + 1)
        if pos < 0:
            return t
    return t[:pos] + n + t[pos + len(o):]


def _textjoin(sep, skip, *vals):
    out = [_t(v) for a in vals for v in _rng(a).flat()]
    return _t(sep).join(v for v in out if v or not fx._bool(skip))


def _text_fmt(v, code):
    from minioffice.modules.sheet.model import format_value

    return format_value(fx._scalar(v), _t(code))


# -------------------------------------------------------------------- date
def _networkdays(a, b, holidays=None):
    d1, d2 = _date(a).date(), _date(b).date()
    sign = 1 if d2 >= d1 else -1
    d1, d2 = min(d1, d2), max(d1, d2)
    off = {_date(h).date() for h in _rng(holidays).flat() if h is not None} if holidays is not None else set()
    n = sum(1 for i in range((d2 - d1).days + 1)
            if (d1 + _dt.timedelta(i)).weekday() < 5 and d1 + _dt.timedelta(i) not in off)
    return n * sign


def _workday(a, days, holidays=None):
    d, k = _date(a), int(_n(days))
    off = {_date(h).date() for h in _rng(holidays).flat() if h is not None} if holidays is not None else set()
    step = 1 if k > 0 else -1
    while k:
        d += _dt.timedelta(step)
        if d.weekday() < 5 and d.date() not in off:
            k -= step
    return d


def _datedif(a, b, unit):
    d1, d2, u = _date(a), _date(b), _t(unit).upper()
    if d2 < d1:
        _r(fx.NUM)
    months = (d2.year - d1.year) * 12 + d2.month - d1.month - (d2.day < d1.day)
    if u == "D":
        return (d2 - d1).days
    if u == "M":
        return months
    if u == "Y":
        return months // 12
    if u == "YM":
        return months % 12
    if u == "MD":
        return (d2 - _add_months(d1, months)).days
    _r(fx.NUM)


# ---------------------------------------------------------------- database
def _db(database, field, criteria) -> list[Any]:
    db, cr = _rng(database), _rng(criteria)
    heads = [str(h).strip().lower() for h in db.values[0]]
    if isinstance(fx._scalar(field), str):
        name = _t(field).strip().lower()
        col = heads.index(name) if name in heads else _r(fx.VALUE)
    else:
        col = int(_n(field)) - 1
    cheads = [str(h).strip().lower() for h in cr.values[0]]
    out = []
    for row in db.values[1:]:
        for crow in cr.values[1:]:
            tests = [(cheads[i], c) for i, c in enumerate(crow) if c not in (None, "")]
            if all(h in heads and fx._criteria(c)(row[heads.index(h)]) for h, c in tests):
                out.append(row[col])
                break
    return out


def _dbnums(*a):
    return [v for v in _db(*a) if isinstance(v, (int, float)) and not isinstance(v, bool)]


def _base(v, src, dst, places=None):
    s = _t(v).strip()
    n = int(s, src)
    bits = {2: 10, 8: 30, 16: 40}.get(src)
    if bits and n >= 1 << (bits - 1):
        n -= 1 << bits
    if dst == 10:
        return n
    lim = {2: 10, 8: 30, 16: 40}[dst]
    if not -(1 << (lim - 1)) <= n < 1 << (lim - 1):
        _r(fx.NUM)
    if n < 0:
        n += 1 << lim
    out = format(n, {2: "b", 8: "o", 16: "X"}[dst])
    return out.zfill(int(_n(places))) if places is not None else out


def _dec(v, dst, places=None):
    n = int(_n(v))
    lim = {2: 10, 8: 30, 16: 40}[dst]
    if not -(1 << (lim - 1)) <= n < 1 << (lim - 1):
        _r(fx.NUM)
    if n < 0:
        n += 1 << lim
    out = format(n, {2: "b", 8: "o", 16: "X"}[dst])
    return out.zfill(int(_n(places))) if places is not None else out


_UNITS = {  # unit -> (family, factor to the base unit)
    "m": ("len", 1), "km": ("len", 1000), "cm": ("len", .01), "mm": ("len", .001), "in": ("len", .0254),
    "ft": ("len", .3048), "yd": ("len", .9144), "mi": ("len", 1609.344), "g": ("mass", 1), "kg": ("mass", 1000),
    "lbm": ("mass", 453.59237), "ozm": ("mass", 28.349523125), "sec": ("time", 1), "mn": ("time", 60),
    "hr": ("time", 3600), "day": ("time", 86400), "l": ("vol", 1), "ml": ("vol", .001), "gal": ("vol", 3.785411784),
}


def _convert(v, a, b):
    a, b, x = _t(a), _t(b), _n(v)
    if {a, b} <= {"C", "F", "K"}:
        c = x if a == "C" else ((x - 32) / 1.8 if a == "F" else x - 273.15)
        return c if b == "C" else (c * 1.8 + 32 if b == "F" else c + 273.15)
    if a not in _UNITS or b not in _UNITS or _UNITS[a][0] != _UNITS[b][0]:
        _r(fx.NA)
    return x * _UNITS[a][1] / _UNITS[b][1]


def _rank(v, rng, asc=0):
    x, vals = _n(v), _nums([rng])
    if x not in vals:
        _r(fx.NA)
    return 1 + sum(1 for y in vals if (y < x if _n(asc) else y > x))


def _mode(*a):
    vals = _nums(a)
    top = max(((vals.count(v), -vals.index(v)) for v in set(vals)), default=(0, 0))
    return vals[-top[1]] if top[0] > 1 else _r(fx.NA)


def _choose(i, *vals):
    k = int(_n(i))
    return vals[k - 1] if 1 <= k <= len(vals) else _r(fx.VALUE)


def _shape(i):
    return lambda a: _rng(a).shape[i]


def _multiple(f):
    def g(x, m=1):
        x, m = _n(x), _n(m)
        return f(x / m) * m if m else 0
    return g


def _correl(a, b):
    p = [(x, y) for x, y in zip(_rng(a).flat(), _rng(b).flat())
         if isinstance(x, (int, float)) and isinstance(y, (int, float))]
    _need(p, 2)
    return statistics.correlation([x for x, _ in p], [y for _, y in p])


def _m(f):
    return lambda x: f(_n(x))


# name -> (category, arguments, implementation). Arguments in [..] are optional.
_IMPL: dict[str, tuple[str, str, Callable | None]] = {
    # already in the core engine (implementation None)
    "IF": ("logical", "logical_test, value_if_true, [value_if_false]", None),
    "IFERROR": ("logical", "value, value_if_error", None),
    "AND": ("logical", "logical1, [logical2]...", None),
    "OR": ("logical", "logical1, [logical2]...", None),
    "NOT": ("logical", "logical", None),
    "TRUE": ("logical", "", None),
    "FALSE": ("logical", "", None),
    "XOR": ("logical", "logical1, [logical2]...",
            lambda *a: sum(fx._bool(v) for x in a for v in _rng(x).flat() if v is not None) % 2 == 1),
    "IFS": ("logical", "logical_test1, value1, [logical_test2, value2]...", "lazy"),
    "IFNA": ("logical", "value, value_if_na", "lazy"),
    "SWITCH": ("logical", "expression, value1, result1, [default]...", "lazy"),
    "SUM": ("math", "number1, [number2]...", None),
    "SUMIF": ("math", "range, criteria, [sum_range]", None),
    "SUMIFS": ("math", "sum_range, criteria_range1, criteria1...", lambda t, *p: _agg_ifs(sum, t, p)),
    "SUMPRODUCT": ("math", "array1, [array2]...", _sumproduct),
    "SUBTOTAL": ("math", "function_num, ref1, [ref2]...", "lazy"),
    "PRODUCT": ("math", "number1, [number2]...", None),
    "ROUND": ("math", "number, num_digits", None),
    "ROUNDUP": ("math", "number, num_digits", None),
    "ROUNDDOWN": ("math", "number, num_digits", None),
    "MROUND": ("math", "number, multiple", _multiple(lambda q: math.floor(q + 0.5))),
    "CEILING": ("math", "number, significance", _multiple(math.ceil)),
    "FLOOR": ("math", "number, significance", _multiple(math.floor)),
    "INT": ("math", "number", None),
    "TRUNC": ("math", "number, [num_digits]",
              lambda x, d=0: math.trunc(_n(x) * 10 ** int(_n(d))) / 10 ** int(_n(d))),
    "ABS": ("math", "number", None),
    "MOD": ("math", "number, divisor", None),
    "QUOTIENT": ("math", "numerator, denominator", lambda a, b: math.trunc(_n(a) / _n(b))),
    "POWER": ("math", "number, power", None),
    "SQRT": ("math", "number", None),
    "EXP": ("math", "number", _m(math.exp)),
    "LN": ("math", "number", _m(math.log)),
    "LOG": ("math", "number, [base]", lambda x, b=10: math.log(_n(x)) / math.log(_n(b))),
    "LOG10": ("math", "number", _m(math.log10)),
    "PI": ("math", "", None),
    "SIN": ("math", "number", _m(math.sin)), "COS": ("math", "number", _m(math.cos)),
    "TAN": ("math", "number", _m(math.tan)), "ASIN": ("math", "number", _m(math.asin)),
    "ACOS": ("math", "number", _m(math.acos)), "ATAN": ("math", "number", _m(math.atan)),
    "ATAN2": ("math", "x_num, y_num", lambda x, y: math.atan2(_n(y), _n(x))),
    "RADIANS": ("math", "angle", _m(math.radians)), "DEGREES": ("math", "angle", _m(math.degrees)),
    "SIGN": ("math", "number", _m(lambda x: (x > 0) - (x < 0))),
    "FACT": ("math", "number", _m(lambda x: math.factorial(int(x)))),
    "COMBIN": ("math", "number, number_chosen", lambda a, b: math.comb(int(_n(a)), int(_n(b)))),
    "GCD": ("math", "number1, [number2]...", lambda *a: math.gcd(*(int(v) for v in _nums(a)))),
    "LCM": ("math", "number1, [number2]...", lambda *a: math.lcm(*(int(v) for v in _nums(a)))),
    "EVEN": ("math", "number", _m(lambda x: int(math.copysign(2 * math.ceil(abs(x) / 2), x)))),
    "ODD": ("math", "number", _m(lambda x: int(math.copysign(2 * math.ceil((abs(x) - 1) / 2) + 1, x or 1)))),
    "RAND": ("math", "", lambda: __import__("random").random()),
    "RANDBETWEEN": ("math", "bottom, top", lambda a, b: __import__("random").randint(math.ceil(_n(a)), math.floor(_n(b)))),
    "AVERAGE": ("stat", "number1, [number2]...", None),
    "AVERAGEIF": ("stat", "range, criteria, [average_range]", None),
    "AVERAGEIFS": ("stat", "average_range, criteria_range1, criteria1...", lambda t, *p: _agg_ifs(_mean, t, p)),
    "COUNT": ("stat", "value1, [value2]...", None),
    "COUNTA": ("stat", "value1, [value2]...", None),
    "COUNTBLANK": ("stat", "range", lambda a: sum(1 for v in _rng(a).flat() if v in (None, ""))),
    "COUNTIF": ("stat", "range, criteria", None),
    "COUNTIFS": ("stat", "criteria_range1, criteria1...", lambda *p: len(_ifs_match(p))),
    "MIN": ("stat", "number1, [number2]...", None),
    "MAX": ("stat", "number1, [number2]...", None),
    "MINIFS": ("stat", "min_range, criteria_range1, criteria1...", lambda t, *p: _agg_ifs(lambda v: min(v, default=0), t, p)),
    "MAXIFS": ("stat", "max_range, criteria_range1, criteria1...", lambda t, *p: _agg_ifs(lambda v: max(v, default=0), t, p)),
    "MEDIAN": ("stat", "number1, [number2]...", lambda *a: statistics.median(_nonempty(a))),
    "MODE": ("stat", "number1, [number2]...", _mode),
    "LARGE": ("stat", "array, k", lambda a, k: sorted(_nums([a]), reverse=True)[int(_n(k)) - 1]
              if 1 <= _n(k) <= len(_nums([a])) else _r(fx.NUM)),
    "SMALL": ("stat", "array, k", lambda a, k: sorted(_nums([a]))[int(_n(k)) - 1]
              if 1 <= _n(k) <= len(_nums([a])) else _r(fx.NUM)),
    "RANK": ("stat", "number, ref, [order]", _rank),
    "STDEV": ("stat", "number1, [number2]...", lambda *a: statistics.stdev(_need(_nums(a), 2))),
    "STDEVP": ("stat", "number1, [number2]...", lambda *a: statistics.pstdev(_need(_nums(a), 1))),
    "VAR": ("stat", "number1, [number2]...", lambda *a: statistics.variance(_need(_nums(a), 2))),
    "VARP": ("stat", "number1, [number2]...", lambda *a: statistics.pvariance(_need(_nums(a), 1))),
    "PERCENTILE": ("stat", "array, k", lambda a, k: _pct(_nonempty([a]), _n(k))),
    "QUARTILE": ("stat", "array, quart", lambda a, k: _pct(_nonempty([a]), int(_n(k)) / 4)),
    "CORREL": ("stat", "array1, array2", _correl),
    "CONCATENATE": ("text", "text1, [text2]...", None),
    "CONCAT": ("text", "text1, [text2]...", None),
    "TEXTJOIN": ("text", "delimiter, ignore_empty, text1, [text2]...", _textjoin),
    "LEN": ("text", "text", None), "UPPER": ("text", "text", None), "LOWER": ("text", "text", None),
    "PROPER": ("text", "text", lambda s: re.sub(r"[^\W\d_]+", lambda m: m.group(0).capitalize(), _t(s))),
    "TRIM": ("text", "text", None), "LEFT": ("text", "text, [num_chars]", None),
    "RIGHT": ("text", "text, [num_chars]", None), "MID": ("text", "text, start_num, num_chars", None),
    "FIND": ("text", "find_text, within_text, [start_num]", _find_text),
    "SEARCH": ("text", "find_text, within_text, [start_num]", lambda a, b, s=1: _find_text(a, b, s, True)),
    "SUBSTITUTE": ("text", "text, old_text, new_text, [instance_num]", _substitute),
    "REPLACE": ("text", "old_text, start_num, num_chars, new_text",
                lambda t, s, n, new: _t(t)[:int(_n(s)) - 1] + _t(new) + _t(t)[int(_n(s)) - 1 + int(_n(n)):]),
    "REPT": ("text", "text, number_times", lambda t, n: _t(t) * max(0, min(32767, int(_n(n))))),
    "TEXT": ("text", "value, format_text", _text_fmt),
    "VALUE": ("text", "text", lambda v: _n(v)),
    "EXACT": ("text", "text1, text2", lambda a, b: _t(a) == _t(b)),
    "CHAR": ("text", "number", lambda n: chr(int(_n(n)))),
    "CODE": ("text", "text", lambda t: ord(_t(t)[0]) if _t(t) else _r(fx.VALUE)),
    "CLEAN": ("text", "text", lambda t: "".join(ch for ch in _t(t) if ord(ch) >= 32)),
    "TODAY": ("date", "", None), "NOW": ("date", "", None),
    "DATE": ("date", "year, month, day",
             lambda y, m, d: _add_months(_dt.datetime(int(_n(y)), 1, 1), int(_n(m)) - 1) + _dt.timedelta(int(_n(d)) - 1)),
    "TIME": ("date", "hour, minute, second", lambda h, m, s: ((_n(h) * 3600 + _n(m) * 60 + _n(s)) / 86400) % 1),
    "YEAR": ("date", "serial_number", lambda d: _date(d).year), "MONTH": ("date", "serial_number", lambda d: _date(d).month),
    "DAY": ("date", "serial_number", lambda d: _date(d).day), "HOUR": ("date", "serial_number", lambda d: _date(d).hour),
    "MINUTE": ("date", "serial_number", lambda d: _date(d).minute),
    "SECOND": ("date", "serial_number", lambda d: _date(d).second),
    "WEEKDAY": ("date", "serial_number, [return_type]",
                lambda d, t=1: {1: (_date(d).weekday() + 1) % 7 + 1, 2: _date(d).weekday() + 1,
                                3: _date(d).weekday()}.get(int(_n(t))) or (0 if _n(t) == 3 else _r(fx.NUM))),
    "WEEKNUM": ("date", "serial_number",
                lambda d: (_date(d).timetuple().tm_yday + (_date(d).replace(month=1, day=1).weekday() + 1) % 7 - 1) // 7 + 1),
    "EDATE": ("date", "start_date, months", lambda d, m: _add_months(_date(d), int(_n(m)))),
    "EOMONTH": ("date", "start_date, months",
                lambda d, m: _add_months(_date(d).replace(day=1), int(_n(m)) + 1) - _dt.timedelta(1)),
    "DAYS": ("date", "end_date, start_date", lambda a, b: (_date(a) - _date(b)).days),
    "DATEDIF": ("date", "start_date, end_date, unit", _datedif),
    "DATEVALUE": ("date", "date_text", lambda t: fx.to_serial(_date(_t(t)))),
    "NETWORKDAYS": ("date", "start_date, end_date, [holidays]", _networkdays),
    "WORKDAY": ("date", "start_date, days, [holidays]", _workday),
    "VLOOKUP": ("lookup", "lookup_value, table_array, col_index_num, [range_lookup]", _vlookup),
    "HLOOKUP": ("lookup", "lookup_value, table_array, row_index_num, [range_lookup]", _hlookup),
    "XLOOKUP": ("lookup", "lookup_value, lookup_array, return_array, [if_not_found]", _xlookup),
    "LOOKUP": ("lookup", "lookup_value, lookup_vector, [result_vector]", _lookup),
    "INDEX": ("lookup", "array, row_num, [column_num]", _index),
    "MATCH": ("lookup", "lookup_value, lookup_array, [match_type]", _match),
    "CHOOSE": ("lookup", "index_num, value1, [value2]...", _choose),
    "ROW": ("lookup", "[reference]", "lazy"), "COLUMN": ("lookup", "[reference]", "lazy"),
    "ROWS": ("lookup", "array", _shape(0)), "COLUMNS": ("lookup", "array", _shape(1)),
    "PMT": ("financial", "rate, nper, pv, [fv], [type]", _pmt), "PV": ("financial", "rate, nper, pmt, [fv], [type]", _pv),
    "FV": ("financial", "rate, nper, pmt, [pv], [type]", _fv),
    "NPER": ("financial", "rate, pmt, pv, [fv], [type]", _nper),
    "RATE": ("financial", "nper, pmt, pv, [fv], [type], [guess]", _rate),
    "NPV": ("financial", "rate, value1, [value2]...",
            lambda r, *v: sum(x / (1 + _n(r)) ** (i + 1) for i, x in enumerate(_nums(v)))),
    "IRR": ("financial", "values, [guess]", _irr),
    "IPMT": ("financial", "rate, per, nper, pv, [fv]",
             lambda r, k, n, pv, fv=0: _fv(r, _n(k) - 1, _pmt(r, n, pv, fv), pv) * _n(r)),
    "PPMT": ("financial", "rate, per, nper, pv, [fv]",
             lambda r, k, n, pv, fv=0: _pmt(r, n, pv, fv) - _fv(r, _n(k) - 1, _pmt(r, n, pv, fv), pv) * _n(r)),
    "SLN": ("financial", "cost, salvage, life", lambda c, s, n: (_n(c) - _n(s)) / _n(n)),
    "SYD": ("financial", "cost, salvage, life, per",
            lambda c, s, n, k: (_n(c) - _n(s)) * (_n(n) - _n(k) + 1) * 2 / (_n(n) * (_n(n) + 1))),
    "EFFECT": ("financial", "nominal_rate, npery", lambda r, n: (1 + _n(r) / _n(n)) ** _n(n) - 1),
    "NOMINAL": ("financial", "effect_rate, npery", lambda r, n: ((1 + _n(r)) ** (1 / _n(n)) - 1) * _n(n)),
    "BIN2DEC": ("engineering", "number", lambda v: _base(v, 2, 10)),
    "DEC2BIN": ("engineering", "number, [places]", lambda v, p=None: _dec(v, 2, p)),
    "HEX2DEC": ("engineering", "number", lambda v: _base(v, 16, 10)),
    "DEC2HEX": ("engineering", "number, [places]", lambda v, p=None: _dec(v, 16, p)),
    "OCT2DEC": ("engineering", "number", lambda v: _base(v, 8, 10)),
    "DEC2OCT": ("engineering", "number, [places]", lambda v, p=None: _dec(v, 8, p)),
    "BIN2HEX": ("engineering", "number, [places]", lambda v, p=None: _base(v, 2, 16, p)),
    "HEX2BIN": ("engineering", "number, [places]", lambda v, p=None: _base(v, 16, 2, p)),
    "BITAND": ("engineering", "number1, number2", lambda a, b: int(_n(a)) & int(_n(b))),
    "BITOR": ("engineering", "number1, number2", lambda a, b: int(_n(a)) | int(_n(b))),
    "BITXOR": ("engineering", "number1, number2", lambda a, b: int(_n(a)) ^ int(_n(b))),
    "DELTA": ("engineering", "number1, [number2]", lambda a, b=0: int(_n(a) == _n(b))),
    "CONVERT": ("engineering", "number, from_unit, to_unit", _convert),
    "ISBLANK": ("info", "value", lambda v: fx._scalar(v) is None),
    "ISNUMBER": ("info", "value", lambda v: isinstance(fx._scalar(v), (int, float, _dt.date)) and not isinstance(fx._scalar(v), bool)),
    "ISTEXT": ("info", "value", lambda v: isinstance(fx._scalar(v), str) and not isinstance(fx._scalar(v), fx.XlError)),
    "ISLOGICAL": ("info", "value", lambda v: isinstance(fx._scalar(v), bool)),
    "ISERROR": ("info", "value", "lazy"), "ISNA": ("info", "value", "lazy"),
    "ISEVEN": ("info", "number", lambda v: int(_n(v)) % 2 == 0), "ISODD": ("info", "number", lambda v: int(_n(v)) % 2 == 1),
    "ISFORMULA": ("info", "reference", "lazy"),
    "N": ("info", "value", lambda v: 0 if isinstance(fx._scalar(v), str) else _n(v)),
    "NA": ("info", "", lambda: _r(fx.NA)),
    "TYPE": ("info", "value", lambda v: 64 if isinstance(v, fx.Range) and v.shape != (1, 1) else
             {0: 1, 1: 2, 2: 4}[fx._type_rank(fx._scalar(v))]),
    "DSUM": ("database", "database, field, criteria", lambda *a: sum(_dbnums(*a))),
    "DAVERAGE": ("database", "database, field, criteria", lambda *a: _mean(_dbnums(*a))),
    "DCOUNT": ("database", "database, field, criteria", lambda *a: len(_dbnums(*a))),
    "DCOUNTA": ("database", "database, field, criteria", lambda *a: sum(1 for v in _db(*a) if v not in (None, ""))),
    "DMAX": ("database", "database, field, criteria", lambda *a: max(_dbnums(*a), default=0)),
    "DMIN": ("database", "database, field, criteria", lambda *a: min(_dbnums(*a), default=0)),
    "DGET": ("database", "database, field, criteria",
             lambda *a: (lambda v: v[0] if len(v) == 1 else _r(fx.NUM if v else fx.VALUE))(_db(*a))),
}
ALIASES = {"STDEV.S": "STDEV", "STDEV.P": "STDEVP", "VAR.S": "VAR", "VAR.P": "VARP", "RANK.EQ": "RANK",
           "PERCENTILE.INC": "PERCENTILE", "QUARTILE.INC": "QUARTILE", "MODE.SNGL": "MODE", "CEILING.MATH": "CEILING",
           "FLOOR.MATH": "FLOOR"}
CATALOG: dict[str, tuple[str, str]] = {k: (v[0], v[1]) for k, v in _IMPL.items()}
VOLATILE = {"RAND", "RANDBETWEEN", "NOW", "TODAY"}

HELP = {
    "SUM": tr("Cộng tất cả các số trong vùng."), "AVERAGE": tr("Trung bình cộng của các số."),
    "COUNT": tr("Đếm số ô chứa số."), "COUNTA": tr("Đếm số ô không trống."), "MIN": tr("Giá trị nhỏ nhất."),
    "MAX": tr("Giá trị lớn nhất."), "IF": tr("Trả về một giá trị nếu điều kiện đúng, giá trị khác nếu sai."),
    "IFERROR": tr("Trả về giá trị thay thế khi biểu thức bị lỗi."), "SUMIF": tr("Cộng các ô thỏa một điều kiện."),
    "SUMIFS": tr("Cộng các ô thỏa nhiều điều kiện."), "COUNTIF": tr("Đếm các ô thỏa một điều kiện."),
    "COUNTIFS": tr("Đếm các ô thỏa nhiều điều kiện."),
    "VLOOKUP": tr("Tìm ở cột đầu của bảng và trả về ô cùng hàng ở cột chỉ định."),
    "HLOOKUP": tr("Tìm ở hàng đầu của bảng và trả về ô cùng cột ở hàng chỉ định."),
    "XLOOKUP": tr("Tìm trong một vùng và trả về ô tương ứng ở vùng khác."),
    "INDEX": tr("Trả về ô tại vị trí hàng, cột trong vùng."), "MATCH": tr("Vị trí của giá trị trong vùng."),
    "PMT": tr("Số tiền trả đều mỗi kỳ của khoản vay."), "TEXT": tr("Đổi số thành chữ theo mã định dạng."),
    "DATEDIF": tr("Khoảng cách giữa hai ngày theo ngày, tháng hoặc năm."), "ROUND": tr("Làm tròn đến số chữ số cho trước."),
}


def by_category(cat: str) -> list[str]:
    return sorted(k for k, v in CATALOG.items() if v[0] == cat)


def signature(name: str) -> str:
    return f"{name}({CATALOG[name][1]})"


def argument_names(name: str) -> list[tuple[str, bool]]:
    """(argument name, optional) of *name*."""
    out = []
    depth = 0
    cur = ""
    for ch in CATALOG[name][1] + ",":
        depth += (ch == "[") - (ch == "]")
        if ch == "," and depth == 0:
            if cur.strip():
                t = cur.strip()
                out.append((t.strip("[]. "), t.startswith("[")))
            cur = ""
        else:
            cur += ch
    return out


def call(ev: "fx.Evaluator", name: str, nodes: list, sheet: str) -> Any:
    """Evaluate an extension function; raises ``fx.Unsupported`` for unknown names."""
    name = ALIASES.get(name, name)
    entry = _IMPL.get(name)
    if entry is None or entry[2] is None:
        raise fx.Unsupported(f"function {name}")
    if entry[2] == "lazy":
        return _lazy(ev, name, nodes, sheet)
    args = [ev._eval(n, sheet) for n in nodes]
    try:
        return entry[2](*args)
    except TypeError as exc:  # wrong number of arguments
        if "argument" in str(exc):
            _r(fx.VALUE)
        raise fx._Raise(fx.VALUE) from None
    except (ValueError, IndexError, statistics.StatisticsError):
        _r(fx.NUM)


def _lazy(ev: "fx.Evaluator", name: str, nodes: list, sheet: str) -> Any:
    def val(i: int) -> Any:
        return ev._eval(nodes[i], sheet)

    def error_of(i: int) -> fx.XlError | None:
        try:
            v = val(i)
            v = fx._scalar(v)
        except fx._Raise as e:
            return e.err
        except ZeroDivisionError:
            return fx.DIV0
        except (ValueError, OverflowError):
            return fx.NUM
        return v if isinstance(v, fx.XlError) else None

    if not nodes and name not in ("ROW", "COLUMN"):
        _r(fx.VALUE)
    if name == "ISERROR":
        return error_of(0) is not None
    if name == "ISNA":
        return error_of(0) == fx.NA
    if name == "IFNA":
        return val(1) if error_of(0) == fx.NA else val(0)
    if name == "IFS":
        for i in range(0, len(nodes) - 1, 2):
            if fx._bool(val(i)):
                return val(i + 1)
        _r(fx.NA)
    if name == "SWITCH":
        key = val(0)
        i = 1
        while i + 1 < len(nodes):
            if fx._compare("=", key, val(i)):
                return val(i + 1)
            i += 2
        return val(i) if i < len(nodes) else _r(fx.NA)
    if name == "SUBTOTAL":  # other subtotals and filtered rows do not count
        code, cells = int(_n(val(0))), []
        for n in nodes[1:]:
            area = ev.area_of(n[1], sheet) if n[0] == "ref" else _r(fx.VALUE)
            if ev.subtotal_cells is None:
                cells.append(ev._eval(n, sheet))
            else:
                cells.append(fx.Range([[ev.get_value(area[0], r, c)] for r, c in ev.subtotal_cells(area, code >= 100)] or [[None]]))
        return _subtotal(code, *cells)
    if name in ("ROW", "COLUMN"):
        if not nodes:
            here = getattr(ev, "current", None)
            if here is None:
                raise fx.Unsupported(name)
            return here[0 if name == "ROW" else 1]
        if nodes[0][0] != "ref":
            _r(fx.VALUE)
        area = ev.area_of(nodes[0][1], sheet)
        return area[1] if name == "ROW" else area[2]
    if name == "ISFORMULA":
        area = ev.area_of(nodes[0][1], sheet) if nodes[0][0] == "ref" else _r(fx.VALUE)
        return bool(ev.is_formula and ev.is_formula(area[0], area[1], area[2]))
    raise fx.Unsupported(name)
