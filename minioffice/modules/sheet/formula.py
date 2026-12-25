"""Formula engine for MiniSpreadsheet.

Parses Excel formulas with openpyxl's tokenizer and evaluates a practical
subset: arithmetic, comparison, text concatenation, cell/range/cross-sheet
references and common functions. Formulas are never rewritten as values;
unknown functions fall back to the value cached in the file by Excel.
"""
from __future__ import annotations

import datetime as _dt
import math
import re
from collections.abc import Callable, Iterable
from dataclasses import dataclass
from typing import Any

from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.utils.cell import column_index_from_string, get_column_letter


class XlError(str):
    """An Excel error value (#DIV/0!, #VALUE! ...)."""


DIV0 = XlError("#DIV/0!")
VALUE = XlError("#VALUE!")
NAME = XlError("#NAME?")
REF = XlError("#REF!")
NA = XlError("#N/A")
NUM = XlError("#NUM!")
CIRC = XlError("#CIRC!")
ERRORS = {e: e for e in (DIV0, VALUE, NAME, REF, NA, NUM, XlError("#NULL!"))}


class Unsupported(Exception):
    """Formula uses a feature the engine does not implement."""


class _Raise(Exception):
    def __init__(self, err: XlError) -> None:
        super().__init__(err)
        self.err = err


EPOCH = _dt.datetime(1899, 12, 30)


def to_serial(v: _dt.datetime | _dt.date | _dt.time) -> float:
    if isinstance(v, _dt.datetime):
        d = v - EPOCH
        return d.days + d.seconds / 86400 + d.microseconds / 86400e6
    if isinstance(v, _dt.date):
        return float((v - EPOCH.date()).days)
    return (v.hour * 3600 + v.minute * 60 + v.second) / 86400


# --------------------------------------------------------------- references
_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")
_COL_RE = re.compile(r"^\$?([A-Za-z]{1,3})$")
_ROW_RE = re.compile(r"^\$?(\d+)$")


def split_sheet(ref: str) -> tuple[str | None, str]:
    if "!" not in ref:
        return None, ref
    sheet, addr = ref.rsplit("!", 1)
    if sheet.startswith("'") and sheet.endswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    return sheet, addr


def parse_area(addr: str, max_row: int, max_col: int) -> tuple[int, int, int, int] | None:
    """Return (min_row, min_col, max_row, max_col) for A1, A1:B2, A:A, 1:1."""
    parts = addr.split(":")
    if len(parts) == 1:
        m = _CELL_RE.match(parts[0])
        if not m:
            return None
        r, c = int(m.group(2)), column_index_from_string(m.group(1).upper())
        return r, c, r, c
    if len(parts) != 2:
        return None
    a, b = parts
    ma, mb = _CELL_RE.match(a), _CELL_RE.match(b)
    if ma and mb:
        r1, c1 = int(ma.group(2)), column_index_from_string(ma.group(1).upper())
        r2, c2 = int(mb.group(2)), column_index_from_string(mb.group(1).upper())
        return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)
    ca, cb = _COL_RE.match(a), _COL_RE.match(b)
    if ca and cb:
        c1, c2 = column_index_from_string(ca.group(1).upper()), column_index_from_string(cb.group(1).upper())
        return 1, min(c1, c2), max(1, max_row), max(c1, c2)
    ra, rb = _ROW_RE.match(a), _ROW_RE.match(b)
    if ra and rb:
        r1, r2 = int(ra.group(1)), int(rb.group(1))
        return min(r1, r2), 1, max(r1, r2), max(1, max_col)
    return None


@dataclass
class Range:
    values: list[list[Any]]

    def flat(self) -> Iterable[Any]:
        for row in self.values:
            yield from row

    @property
    def shape(self) -> tuple[int, int]:
        return len(self.values), len(self.values[0]) if self.values else 0


# ------------------------------------------------------------------ parser
class _Parser:
    """Recursive-descent parser over openpyxl tokens -> nested tuples (AST)."""

    BIN_PREC = {
        "=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1,
        "&": 2,
        "+": 3, "-": 3,
        "*": 4, "/": 4,
        "^": 5,
    }

    def __init__(self, formula: str) -> None:
        tok = Tokenizer(formula if formula.startswith("=") else "=" + formula)
        self.items = [t for t in tok.items if t.type != Token.WSPACE]
        self.i = 0

    def peek(self) -> Token | None:
        return self.items[self.i] if self.i < len(self.items) else None

    def take(self) -> Token:
        t = self.items[self.i]
        self.i += 1
        return t

    def parse(self):
        node = self.expr(0)
        if self.peek() is not None:
            raise Unsupported(f"Unexpected token {self.peek().value!r}")
        return node

    def expr(self, min_prec: int):
        left = self.unary()
        while True:
            t = self.peek()
            if t is None or t.type != Token.OP_IN or t.value not in self.BIN_PREC:
                break
            prec = self.BIN_PREC[t.value]
            if prec < min_prec:
                break
            self.take()
            right = self.expr(prec + 1)
            left = ("bin", t.value, left, right)
        return left

    def unary(self):
        t = self.peek()
        if t is not None and t.type == Token.OP_PRE:
            self.take()
            operand = self.unary()
            return ("neg", operand) if t.value == "-" else operand
        node = self.primary()
        while True:
            t = self.peek()
            if t is not None and t.type == Token.OP_POST and t.value == "%":
                self.take()
                node = ("pct", node)
            else:
                break
        return node

    def primary(self):
        t = self.peek()
        if t is None:
            raise Unsupported("Unexpected end of formula")
        if t.type == Token.OPERAND:
            self.take()
            if t.subtype == Token.NUMBER:
                return ("num", float(t.value) if any(ch in t.value for ch in ".eE") else int(t.value))
            if t.subtype == Token.TEXT:
                return ("str", t.value[1:-1].replace('""', '"'))
            if t.subtype == Token.LOGICAL:
                return ("bool", t.value.upper() == "TRUE")
            if t.subtype == Token.ERROR:
                return ("err", XlError(t.value))
            return ("ref", t.value)
        if t.type == Token.FUNC and t.subtype == Token.OPEN:
            self.take()
            name = t.value[:-1].upper()
            if name.startswith("_XLFN."):
                name = name[6:]
            args = []
            nxt = self.peek()
            if nxt is not None and nxt.type == Token.FUNC and nxt.subtype == Token.CLOSE:
                self.take()
                return ("func", name, args)
            while True:
                nxt = self.peek()
                if nxt is not None and nxt.type == Token.SEP and nxt.subtype == Token.ARG:
                    args.append(("empty",))
                else:
                    args.append(self.expr(0))
                nxt = self.peek()
                if nxt is None:
                    raise Unsupported("Missing )")
                if nxt.type == Token.SEP and nxt.subtype == Token.ARG:
                    self.take()
                    continue
                if nxt.type == Token.FUNC and nxt.subtype == Token.CLOSE:
                    self.take()
                    break
                raise Unsupported(f"Unexpected token {nxt.value!r}")
            return ("func", name, args)
        if t.type == Token.PAREN and t.subtype == Token.OPEN:
            self.take()
            node = self.expr(0)
            close = self.peek()
            if close is None or close.type != Token.PAREN:
                raise Unsupported("Missing )")
            self.take()
            return node
        raise Unsupported(f"Unsupported token {t.value!r}")


_ast_cache: dict[str, Any] = {}


_LATER = ("XOR|IFS|IFNA|SWITCH|CONCAT|TEXTJOIN|MINIFS|MAXIFS|DAYS|XLOOKUP|BITAND|BITOR|BITXOR|ISFORMULA|STDEV\\.S|STDEV\\.P|VAR\\.S|VAR\\.P"
          "|RANK\\.EQ|RANK\\.AVG|MODE\\.SNGL|PERCENTILE\\.INC|QUARTILE\\.INC|CEILING\\.MATH|FLOOR\\.MATH")
_ADD_PREFIX = re.compile(rf"(?<![\w.])({_LATER})(?=\()", re.I)
_CUT_PREFIX = re.compile(r"(?<![\w.])_xlfn\.(?:_xlws\.)?", re.I)


def _outside_quotes(formula: str, fn: Callable[[str], str]) -> str:
    return '"'.join(part if i % 2 else fn(part) for i, part in enumerate(formula.split('"')))


def plain(formula: str) -> str:
    """Formula as shown to the user: without the "_xlfn." mark that files put before newer functions."""
    return _outside_quotes(formula, lambda s: _CUT_PREFIX.sub("", s)) if "_xl" in formula.lower() else formula


def stored(formula: str) -> str:
    """Formula as kept in the workbook: functions added after Excel 2007 carry "_xlfn.", or Excel shows #NAME?."""
    return _outside_quotes(plain(formula), lambda s: _ADD_PREFIX.sub(r"_xlfn.\1", s))


def parse(formula: str):
    formula = plain(formula)
    node = _ast_cache.get(formula)
    if node is None:
        node = _Parser(formula).parse()
        if len(_ast_cache) > 50000:
            _ast_cache.clear()
        _ast_cache[formula] = node
    return node


# -------------------------------------------------------------- coercions
def _num(v: Any) -> float:
    if isinstance(v, XlError):
        raise _Raise(v)
    if v is None:
        return 0
    if isinstance(v, bool):
        return 1 if v else 0
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, (_dt.datetime, _dt.date, _dt.time)):
        return to_serial(v)
    if isinstance(v, str):
        s = v.strip()
        if s == "":
            return 0
        try:
            if s.endswith("%"):
                return float(s[:-1]) / 100
            return float(s)
        except ValueError:
            raise _Raise(VALUE) from None
    if isinstance(v, Range):
        if v.shape == (1, 1):
            return _num(v.values[0][0])
        raise _Raise(VALUE)
    raise _Raise(VALUE)


def _text(v: Any) -> str:
    if isinstance(v, XlError):
        raise _Raise(v)
    if isinstance(v, Range):
        if v.shape == (1, 1):
            return _text(v.values[0][0])
        raise _Raise(VALUE)
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        if v.is_integer() and abs(v) < 1e15:
            return str(int(v))
        return repr(round(v, 10)).rstrip("0").rstrip(".") if "e" not in repr(v) else repr(v)
    return str(v)


def _bool(v: Any) -> bool:
    if isinstance(v, XlError):
        raise _Raise(v)
    if isinstance(v, Range):
        if v.shape == (1, 1):
            return _bool(v.values[0][0])
        raise _Raise(VALUE)
    if isinstance(v, str):
        if v.upper() == "TRUE":
            return True
        if v.upper() == "FALSE":
            return False
        raise _Raise(VALUE)
    return bool(_num(v))


def _scalar(v: Any) -> Any:
    if isinstance(v, Range):
        if v.shape == (1, 1):
            return v.values[0][0]
        raise _Raise(VALUE)
    return v


def _type_rank(v: Any) -> int:
    if isinstance(v, bool):
        return 2
    if isinstance(v, str):
        return 1
    return 0


def _compare(op: str, a: Any, b: Any) -> bool:
    a = _scalar(a)
    b = _scalar(b)
    for x in (a, b):
        if isinstance(x, XlError):
            raise _Raise(x)
    if isinstance(a, (_dt.datetime, _dt.date)):
        a = to_serial(a)
    if isinstance(b, (_dt.datetime, _dt.date)):
        b = to_serial(b)
    if a is None:
        a = "" if isinstance(b, str) else (False if isinstance(b, bool) else 0)
    if b is None:
        b = "" if isinstance(a, str) else (False if isinstance(a, bool) else 0)
    ra, rb = _type_rank(a), _type_rank(b)
    if ra != rb:
        ka, kb = ra, rb
    elif isinstance(a, str):
        ka, kb = a.lower(), b.lower()
    else:
        ka, kb = a, b
    return {"=": ka == kb, "<>": ka != kb, "<": ka < kb, ">": ka > kb, "<=": ka <= kb, ">=": ka >= kb}[op]


def _numbers(args: list[Any], *, count_text: bool = False) -> list[float]:
    """Numbers from arguments using Excel aggregate rules (ranges ignore text/bools)."""
    out: list[float] = []
    for a in args:
        if isinstance(a, Range):
            for v in a.flat():
                if isinstance(v, XlError):
                    raise _Raise(v)
                if isinstance(v, bool) or v is None or isinstance(v, str):
                    continue
                if isinstance(v, (_dt.datetime, _dt.date, _dt.time)):
                    out.append(to_serial(v))
                elif isinstance(v, (int, float)):
                    out.append(v)
        elif a is None:
            continue
        else:
            out.append(_num(a))
    return out


_CRIT_RE = re.compile(r"^(<=|>=|<>|=|<|>)?(.*)$", re.S)


def _criteria(crit: Any) -> Callable[[Any], bool]:
    crit = _scalar(crit)
    if not isinstance(crit, str):
        return lambda v: v is not None and not isinstance(v, str) and _compare("=", v, crit)
    m = _CRIT_RE.match(crit)
    op, operand = (m.group(1) or "="), m.group(2)
    try:
        target: Any = float(operand)
    except ValueError:
        target = operand
    if isinstance(target, str) and op in ("=", "<>") and any(ch in target for ch in "*?"):
        rx = re.compile("^" + re.escape(target).replace(r"\*", ".*").replace(r"\?", ".") + "$", re.I | re.S)
        return (lambda v: bool(rx.match(_text(v)))) if op == "=" else (lambda v: not rx.match(_text(v)))
    if isinstance(target, str) and target == "" and op == "=":
        return lambda v: v is None or v == ""

    def test(v: Any) -> bool:
        if isinstance(target, float) and (isinstance(v, str) or v is None or isinstance(v, bool)):
            return op == "<>"
        if isinstance(target, str) and not isinstance(v, str):
            return op == "<>"
        try:
            return _compare(op, v, target)
        except _Raise:
            return False

    return test


def _round(x: float, digits: int, mode: str) -> float:
    factor = 10 ** digits
    if mode == "half":
        val = math.floor(abs(x) * factor + 0.5 + 1e-9) / factor
    elif mode == "up":
        val = math.ceil(abs(x) * factor - 1e-9) / factor
    else:
        val = math.floor(abs(x) * factor + 1e-9) / factor
    val = math.copysign(val, x)
    return int(val) if digits <= 0 and float(val).is_integer() else val


# --------------------------------------------------------------- evaluator
# functions computed below; the others are in functions.py
_CORE = {"SUM", "PRODUCT", "AVERAGE", "COUNT", "COUNTA", "MIN", "MAX", "AND", "OR", "NOT", "ROUND", "ROUNDUP",
         "ROUNDDOWN", "ABS", "INT", "MOD", "POWER", "SQRT", "CONCATENATE", "CONCAT", "LEN", "UPPER", "LOWER", "TRIM",
         "LEFT", "RIGHT", "MID", "SUMIF", "COUNTIF", "AVERAGEIF"}


class Evaluator:
    """Evaluates formulas against a workbook accessor.

    *get_value(sheet, row, col)* must return the (computed) value of a cell,
    *dims(sheet)* -> (max_row, max_col), *names* maps defined names to refs.
    """

    def __init__(self, get_value: Callable[[str, int, int], Any], dims: Callable[[str], tuple[int, int]],
                 sheet_exists: Callable[[str], bool], names: dict[str, str] | None = None) -> None:
        self.get_value = get_value
        self.dims = dims
        self.sheet_exists = sheet_exists
        self.names = {k.upper(): v for k, v in (names or {}).items()}
        self.is_formula: Callable[[str, int, int], bool] | None = None
        self.current: tuple[int, int] | None = None  # (row, column) of the formula being evaluated

    def set_names(self, names: dict[str, str]) -> None:
        self.names = {k.upper(): v for k, v in names.items()}

    def area_of(self, ref: str, sheet: str) -> tuple[str, int, int, int, int]:
        """(sheet, row1, col1, row2, col2) of a reference or defined name."""
        target, addr = split_sheet(ref)
        if addr.upper() in self.names and parse_area(addr.replace("$", ""), 1, 1) is None:
            return self.area_of(self.names[addr.upper()], sheet)
        target = target or sheet
        if not self.sheet_exists(target):
            raise _Raise(REF)
        area = parse_area(addr, *self.dims(target))
        if area is None:
            raise Unsupported(f"reference {ref}")
        return (target, *area)

    def evaluate(self, formula: str, sheet: str) -> Any:
        node = parse(formula)
        try:
            v = self._eval(node, sheet)
        except _Raise as r:
            return r.err
        except ZeroDivisionError:
            return DIV0
        except (OverflowError, ValueError):
            return NUM
        except (IndexError, KeyError, TypeError, AttributeError):  # too few arguments, or arguments of the wrong kind
            return VALUE
        if isinstance(v, Range):
            v = v.values[0][0] if v.values and v.values[0] else None
        if v is None:
            return 0
        if isinstance(v, float):
            if math.isnan(v) or math.isinf(v):
                return NUM
            if v.is_integer() and abs(v) < 1e15:
                return int(v)
        return v

    def _ref(self, ref: str, sheet: str) -> Any:
        target, addr = split_sheet(ref)
        target = target or sheet
        if not self.sheet_exists(target):
            if target == sheet and addr.upper() in self.names:
                return self._ref(self.names[addr.upper()], sheet)
            if "[" in ref:
                raise Unsupported("external reference")
            raise _Raise(REF)
        max_row, max_col = self.dims(target)
        area = parse_area(addr, max_row, max_col)
        if area is None:
            if addr.upper() in self.names:
                return self._ref(self.names[addr.upper()], sheet)
            raise Unsupported(f"reference {ref}")
        r1, c1, r2, c2 = area
        if r1 == r2 and c1 == c2:
            return self.get_value(target, r1, c1)
        r2 = min(r2, max(max_row, r1))
        c2 = min(c2, max(max_col, c1))
        if (r2 - r1 + 1) * (c2 - c1 + 1) > 5_000_000:
            raise Unsupported("range too large")
        return Range([[self.get_value(target, r, c) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)])

    def _eval(self, node, sheet: str) -> Any:
        kind = node[0]
        if kind in ("num", "str", "bool"):
            return node[1]
        if kind == "err":
            raise _Raise(node[1])
        if kind == "empty":
            return None
        if kind == "ref":
            return self._ref(node[1], sheet)
        if kind == "neg":
            v = self._eval(node[1], sheet)
            return self._each(lambda x, _y: -_num(x), v, None) if self._inside and isinstance(v, Range) else -_num(v)
        if kind == "pct":
            return _num(self._eval(node[1], sheet)) / 100
        if kind == "bin":
            a, b = self._eval(node[2], sheet), self._eval(node[3], sheet)
            if self._inside and (isinstance(a, Range) or isinstance(b, Range)):
                return self._each(lambda x, y: self._binary(node[1], x, y), a, b)
            return self._binary(node[1], a, b)
        if kind == "func":
            self._inside += 1
            try:
                return self._func(node[1], node[2], sheet)
            finally:
                self._inside -= 1
        raise Unsupported(kind)

    subtotal_cells: Callable | None = None   # (area, every hidden row) -> cells that SUBTOTAL counts
    _inside = 0   # > 0 while the arguments of a function are computed: there, operators work on whole ranges

    @staticmethod
    def _each(fn: Callable[[Any, Any], Any], a: Any, b: Any) -> Range:
        """Apply *fn* cell by cell, repeating single values, rows and columns: SUMPRODUCT((A1:A9>3)*B1:B9)."""
        def at(v: Any, r: int, c: int) -> Any:
            if not isinstance(v, Range):
                return v
            rows, cols = v.shape
            r, c = 0 if rows == 1 else r, 0 if cols == 1 else c
            return v.values[r][c] if r < rows and c < cols else NA

        def one(r: int, c: int) -> Any:
            try:
                return fn(at(a, r, c), at(b, r, c))
            except _Raise as e:
                return e.err
            except (OverflowError, ValueError):
                return NUM

        shapes = [v.shape for v in (a, b) if isinstance(v, Range)]
        return Range([[one(r, c) for c in range(max(s[1] for s in shapes))] for r in range(max(s[0] for s in shapes))])

    @staticmethod
    def _binary(op: str, a: Any, b: Any) -> Any:
        if op == "&":
            return _text(a) + _text(b)
        if op in ("=", "<>", "<", ">", "<=", ">="):
            return _compare(op, a, b)
        x, y = _num(a), _num(b)
        if op == "+":
            return x + y
        if op == "-":
            return x - y
        if op == "*":
            return x * y
        if op == "/":
            if y == 0:
                raise _Raise(DIV0)
            return x / y
        if op == "^":
            return math.pow(x, y)
        raise Unsupported(op)

    def _func(self, name: str, arg_nodes: list, sheet: str) -> Any:
        ev = lambda n: self._eval(n, sheet)  # noqa: E731
        if name == "IF":
            if not 1 <= len(arg_nodes) <= 3:
                raise _Raise(VALUE)
            cond = _bool(ev(arg_nodes[0]))
            if cond:
                return ev(arg_nodes[1]) if len(arg_nodes) > 1 else True
            return ev(arg_nodes[2]) if len(arg_nodes) > 2 else False
        if name == "IFERROR":
            try:
                v = ev(arg_nodes[0])
                if isinstance(v, XlError) or (isinstance(v, Range) and v.shape == (1, 1)
                                              and isinstance(v.values[0][0], XlError)):
                    return ev(arg_nodes[1])
                return v
            except (_Raise, ZeroDivisionError, OverflowError, ValueError):
                return ev(arg_nodes[1])
        if name in ("TRUE", "FALSE") and not arg_nodes:
            return name == "TRUE"
        if name == "PI":
            return math.pi
        if name == "TODAY":
            return _dt.datetime.combine(_dt.date.today(), _dt.time())
        if name == "NOW":
            return _dt.datetime.now().replace(microsecond=0)
        if name not in _CORE:
            from minioffice.modules.sheet import functions

            return functions.call(self, name, arg_nodes, sheet)
        args = [ev(n) for n in arg_nodes]
        if name == "SUM":
            return sum(_numbers(args))
        if name == "PRODUCT":
            nums = _numbers(args)
            return math.prod(nums) if nums else 0
        if name == "AVERAGE":
            nums = _numbers(args)
            if not nums:
                raise _Raise(DIV0)
            return sum(nums) / len(nums)
        if name == "COUNT":
            n = 0
            for a in args:
                if isinstance(a, Range):
                    n += sum(1 for v in a.flat() if isinstance(v, (int, float, _dt.date, _dt.time)) and not isinstance(v, bool))
                else:
                    try:
                        _num(a)
                        n += 0 if a is None else 1
                    except _Raise:
                        pass
            return n
        if name == "COUNTA":
            n = 0
            for a in args:
                if isinstance(a, Range):
                    n += sum(1 for v in a.flat() if v is not None and v != "")
                elif a is not None:
                    n += 1
            return n
        if name in ("MIN", "MAX"):
            nums = _numbers(args)
            return (min if name == "MIN" else max)(nums) if nums else 0
        if name == "AND":
            vals = [v for a in args for v in (a.flat() if isinstance(a, Range) else [a]) if v is not None and not isinstance(v, str)]
            if not vals:
                raise _Raise(VALUE)
            return all(_bool(v) for v in vals)
        if name == "OR":
            vals = [v for a in args for v in (a.flat() if isinstance(a, Range) else [a]) if v is not None and not isinstance(v, str)]
            if not vals:
                raise _Raise(VALUE)
            return any(_bool(v) for v in vals)
        if name == "NOT":
            return not _bool(args[0])
        if name in ("ROUND", "ROUNDUP", "ROUNDDOWN"):
            digits = int(_num(args[1])) if len(args) > 1 else 0
            return _round(_num(args[0]), digits, {"ROUND": "half", "ROUNDUP": "up", "ROUNDDOWN": "down"}[name])
        if name == "ABS":
            return abs(_num(args[0]))
        if name == "INT":
            return math.floor(_num(args[0]))
        if name == "MOD":
            d = _num(args[1])
            if d == 0:
                raise _Raise(DIV0)
            n = _num(args[0])
            return n - d * math.floor(n / d)
        if name == "POWER":
            return math.pow(_num(args[0]), _num(args[1]))
        if name == "SQRT":
            x = _num(args[0])
            if x < 0:
                raise _Raise(NUM)
            return math.sqrt(x)
        if name in ("CONCATENATE", "CONCAT"):
            parts = []
            for a in args:
                if isinstance(a, Range) and name == "CONCAT":
                    parts.extend(_text(v) for v in a.flat())
                else:
                    parts.append(_text(a))
            return "".join(parts)
        if name == "LEN":
            return len(_text(args[0]))
        if name == "UPPER":
            return _text(args[0]).upper()
        if name == "LOWER":
            return _text(args[0]).lower()
        if name == "TRIM":
            return " ".join(_text(args[0]).split())
        if name == "LEFT":
            n = int(_num(args[1])) if len(args) > 1 else 1
            if n < 0:
                raise _Raise(VALUE)
            return _text(args[0])[:n]
        if name == "RIGHT":
            n = int(_num(args[1])) if len(args) > 1 else 1
            if n < 0:
                raise _Raise(VALUE)
            s = _text(args[0])
            return s[-n:] if n > 0 else ""
        if name == "MID":
            s = _text(args[0])
            start = int(_num(args[1]))
            n = int(_num(args[2]))
            if start < 1 or n < 0:
                raise _Raise(VALUE)
            return s[start - 1:start - 1 + n]
        if name in ("SUMIF", "COUNTIF", "AVERAGEIF"):
            rng = args[0]
            if not isinstance(rng, Range):
                rng = Range([[rng]])
            test = _criteria(args[1])
            target = args[2] if len(args) > 2 and isinstance(args[2], Range) else rng
            flat_r = list(rng.flat())
            flat_t = list(target.flat())
            matches = [i for i, v in enumerate(flat_r) if test(v)]
            if name == "COUNTIF":
                return len(matches)
            nums = [flat_t[i] for i in matches if i < len(flat_t) and isinstance(flat_t[i], (int, float))
                    and not isinstance(flat_t[i], bool)]
            if name == "SUMIF":
                return sum(nums)
            if not nums:
                raise _Raise(DIV0)
            return sum(nums) / len(nums)
        raise Unsupported(f"function {name}")


# ------------------------------------------------------- reference editing
def _shift_ref(ref: str, axis: str, index: int, count: int) -> str | None:
    """Shift one A1-style reference for row/column insert (count>0) or delete (count<0).

    Returns None if the reference is entirely deleted.
    """
    def shift_num(n: int) -> int | None:
        if count > 0:
            return n + count if n >= index else n
        removed_end = index - count - 1  # inclusive
        if n < index:
            return n
        if n <= removed_end:
            return None
        return n + count

    def one(part: str) -> tuple[str, int | None]:
        m = re.match(r"^(\$?)([A-Za-z]{1,3})?(\$?)(\d+)?$", part)
        if not m or (m.group(2) is None and m.group(4) is None):
            return part, 0
        d1, col, d2, row = m.groups()
        if axis == "row" and row is not None:
            new = shift_num(int(row))
            if new is None:
                return part, None
            row = str(new)
        if axis == "col" and col is not None:
            new = shift_num(column_index_from_string(col.upper()))
            if new is None:
                return part, None
            col = get_column_letter(new)
        return f"{d1}{col or ''}{d2}{row or ''}", 1

    parts = ref.split(":")
    if len(parts) == 1:
        new, ok = one(parts[0])
        return None if ok is None else new
    a, okA = one(parts[0])
    b, okB = one(parts[1])
    if okA is None and okB is None:
        return None
    if okA is None or okB is None:
        # partially deleted range: clamp to the surviving part
        if count < 0:
            if okA is None:
                m = re.match(r"^(\$?)([A-Za-z]{1,3})?(\$?)(\d+)?$", parts[0])
                d1, col, d2, row = m.groups()
                if axis == "row":
                    row = str(index)
                else:
                    col = get_column_letter(index)
                a = f"{d1}{col or ''}{d2}{row or ''}"
            if okB is None:
                m = re.match(r"^(\$?)([A-Za-z]{1,3})?(\$?)(\d+)?$", parts[1])
                d1, col, d2, row = m.groups()
                if axis == "row":
                    row = str(index - 1)
                else:
                    col = get_column_letter(max(1, index - 1))
                b = f"{d1}{col or ''}{d2}{row or ''}"
    return f"{a}:{b}"


def adjust_formula(formula: str, formula_sheet: str, target_sheet: str, axis: str, index: int, count: int) -> str:
    """Rewrite references in *formula* after inserting/deleting rows or columns in *target_sheet*."""
    try:
        tok = Tokenizer(formula)
    except Exception:  # noqa: BLE001
        return formula
    out = ["="]
    changed = False
    for t in tok.items:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            sheet, addr = split_sheet(t.value)
            if (sheet or formula_sheet) == target_sheet and re.match(r"^[\$A-Za-z0-9:]+$", addr):
                new = _shift_ref(addr, axis, index, count)
                prefix = t.value[: len(t.value) - len(addr)]
                if new is None:
                    out.append("#REF!")
                    changed = True
                    continue
                if new != addr:
                    changed = True
                out.append(prefix + new)
                continue
        out.append(t.value)
    return "".join(out) if changed else formula


def references(formula: str) -> list[tuple[str, int, int]]:
    """References in *formula* as (text, start, end) character positions."""
    try:
        tok = Tokenizer(formula)
    except Exception:  # noqa: BLE001
        return []
    out, pos = [], 1
    for t in tok.items:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            out.append((t.value, pos, pos + len(t.value)))
        pos += len(t.value)
    return out


def move_references(formula: str, home: str, now: str, source: str, area: tuple[int, int, int, int], target: str, dr: int, dc: int) -> str:
    """Follow cells that were cut and pasted: references to cells inside *area* of sheet *source* point at their
    new place on *target*. *home* / *now*: the sheet the formula was written on / is on after the move."""
    from openpyxl.utils.cell import column_index_from_string, get_column_letter

    def shift(m: re.Match) -> str:
        return f"{m[1]}{get_column_letter(column_index_from_string(m[2]) + dc)}{m[3]}{int(m[4]) + dr}"

    out, last = [], 0
    for text, a, b in references(formula):
        sheet, addr = split_sheet(text)
        if not re.fullmatch(r"\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?", addr):
            continue
        box, on = parse_area(addr.replace("$", ""), 1_048_576, 16_384), sheet or home
        if on == source and box and area[0] <= box[0] and box[2] <= area[2] and area[1] <= box[1] and box[3] <= area[3]:
            addr, on = re.sub(r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)", shift, addr), target
        elif sheet or home == now:
            continue
        if on != now:
            quote = "" if re.fullmatch(r"[A-Za-z_][A-Za-z_.]*", on) else "'"
            addr = quote + on.replace("'", "''") + quote + "!" + addr
        out += [formula[last:a], addr]
        last = b
    return "".join(out) + formula[last:] if out else formula


def rename_sheet_in_formula(formula: str, old: str, new: str) -> str:
    try:
        tok = Tokenizer(formula)
    except Exception:  # noqa: BLE001
        return formula
    out = ["="]
    changed = False
    for t in tok.items:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE and "!" in t.value:
            sheet, addr = split_sheet(t.value)
            if sheet == old:
                quoted = new if re.match(r"^[A-Za-z_][A-Za-z0-9_\.]*$", new) else "'" + new.replace("'", "''") + "'"
                out.append(f"{quoted}!{addr}")
                changed = True
                continue
        out.append(t.value)
    return "".join(out) if changed else formula
