"""Excel number formats: turn a value + format code into the text shown in a cell (no Qt)."""
from __future__ import annotations

import datetime as _dt
import re
from fractions import Fraction
from functools import lru_cache

EPOCH = _dt.datetime(1899, 12, 30)

_TOKEN = re.compile(
    r'"[^"]*"|\\.|_.|\*.|\[[^\]]*\]|AM/PM|A/P|General|yyyy|yy|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s'
    r"|\.0+|E[+-]0+|[#0?]+(?:/[#0?]+|/\d+)|[#0?,.]+|%|.", re.I | re.S)


def _split_sections(code: str) -> list[str]:
    out, cur, quoted, i = [], "", False, 0
    while i < len(code):
        ch = code[i]
        if ch == "\\" and i + 1 < len(code):
            cur += code[i:i + 2]
            i += 2
            continue
        if ch == '"':
            quoted = not quoted
        if ch == ";" and not quoted:
            out.append(cur)
            cur = ""
        else:
            cur += ch
        i += 1
    out.append(cur)
    return out


def _strip_literals(code: str) -> str:
    return re.sub(r'"[^"]*"|\\.|_.|\*.|\[(?!h|m|s)[^\]]*\]', "", code, flags=re.I)


@lru_cache(maxsize=2048)
def is_date_format(code: str) -> bool:
    if not code or code in ("General", "@"):
        return False
    bare = _strip_literals(_split_sections(code)[0]).lower().replace("general", "")
    return bool(re.search(r"[ymdhs]", bare)) and not re.search(r"[#0?]", bare.replace(".0", "").replace(".00", ""))


def format_date(v: _dt.datetime | _dt.date | _dt.time, code: str) -> str:
    if isinstance(v, _dt.time):
        v = _dt.datetime.combine(EPOCH.date(), v)
    elif not isinstance(v, _dt.datetime):
        v = _dt.datetime.combine(v, _dt.time())
    code = _split_sections(code)[0]
    toks = _TOKEN.findall(code)
    low = [t.lower() for t in toks]
    ampm = any(t in ("am/pm", "a/p") for t in low)
    out = []
    prev = ""      # last date/time token: an "m" after hours or before seconds means minutes
    for i, (t, k) in enumerate(zip(toks, low)):
        if t[0] == '"':
            out.append(t[1:-1])
            continue
        if t[0] == "\\":
            out.append(t[1])
            continue
        if t[0] == "_":
            out.append(" ")
            continue
        if t[0] == "*":
            continue
        if k in ("m", "mm"):
            nxt = next((x for x in low[i + 1:] if x[0] in "ymdhs[" and x[0] != '"'), "")
            if prev.startswith(("h", "[h")) or nxt.startswith("s"):
                out.append(f"{v.minute:02d}" if k == "mm" else str(v.minute))
            else:
                out.append(f"{v.month:02d}" if k == "mm" else str(v.month))
            prev = k
            continue
        if t[0] == "[":
            total = (v - EPOCH).total_seconds()
            if k in ("[h]", "[hh]"):
                out.append(str(int(total // 3600)))
                prev = k
            elif k in ("[m]", "[mm]"):
                out.append(str(int(total // 60)))
            elif k in ("[s]", "[ss]"):
                out.append(str(int(total)))
            continue
        hour = (v.hour % 12 or 12) if ampm else v.hour
        rep = {"yyyy": f"{v.year:04d}", "yy": f"{v.year % 100:02d}", "mmm": v.strftime("%b"), "mmmm": v.strftime("%B"),
               "mmmmm": v.strftime("%B")[:1], "d": str(v.day), "dd": f"{v.day:02d}", "ddd": v.strftime("%a"),
               "dddd": v.strftime("%A"), "h": str(hour), "hh": f"{hour:02d}", "s": str(v.second),
               "ss": f"{v.second:02d}", "am/pm": "AM" if v.hour < 12 else "PM", "a/p": "A" if v.hour < 12 else "P"}.get(k)
        if rep is not None:
            out.append(rep)
            prev = k
        else:
            out.append(t)
    return "".join(out)


def general(v: float) -> str:
    if isinstance(v, int) or (float(v).is_integer() and abs(v) < 1e15):
        return str(int(v))
    return f"{v:.10g}"


def _fixed(x: float, decimals: int) -> str:
    """Round half away from zero on the decimal text, as spreadsheets do (2.345 -> 2.35)."""
    from decimal import ROUND_HALF_UP, Decimal

    d = Decimal(repr(x)).quantize(Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP) if abs(x) < 1e20 else Decimal(x)
    return f"{d:.{decimals}f}"


def _number(x: float, body: str) -> str:
    """*x* (>= 0) through the digit placeholders of one section."""
    placeholders = "".join(re.findall(r"[#0?,.]", _strip_literals(body)))
    m = re.search(r"([#0?]+)\s*/\s*([#0?]+|\d+)", _strip_literals(body))
    if m:
        den = m.group(2)
        limit = int(den) if den.isdigit() and int(den) else 10 ** len(den) - 1
        whole = int(x)
        rest = Fraction(x - whole).limit_denominator(limit)
        if den.isdigit() and int(den):
            rest_n, rest_d = round((x - whole) * limit), limit
        else:
            rest_n, rest_d = rest.numerator, rest.denominator
        if rest_n == rest_d:
            whole, rest_n = whole + 1, 0
        has_whole = bool(re.search(r"[#0?]\s+[#0?]", _strip_literals(body)))
        if rest_n == 0:
            return str(whole)
        if not has_whole:
            return f"{whole * rest_d + rest_n}/{rest_d}"
        return (f"{whole} " if whole else "") + f"{rest_n}/{rest_d}"
    sci = re.search(r"E([+-])(0+)", body, re.I)
    if sci:
        mant = placeholders.split("E")[0]
        dec = len(re.search(r"\.([0#?]*)", body[:sci.start()] + " ").group(1)) if "." in body[:sci.start()] else 0
        s = f"{x:.{dec}E}"
        a, b = s.split("E")
        exp = int(b)
        sign = "-" if exp < 0 else ("+" if sci.group(1) == "+" else "")
        return f"{a}E{sign}{abs(exp):0{len(sci.group(2))}d}" if mant else s
    scale = len(placeholders) - len(placeholders.rstrip(","))
    placeholders = placeholders.rstrip(",")
    x = x / 1000 ** scale
    integer, _, frac = placeholders.partition(".")
    s = _fixed(x, len(frac))
    whole, _, dec = s.partition(".")
    while dec and len(dec) > len(frac.rstrip("#?")) and dec.endswith("0"):
        dec = dec[:-1]
    need = integer.replace(",", "").count("0")
    whole = whole.zfill(need) if need else ("" if whole == "0" and frac else whole)
    if "," in integer:
        neg, digits = "", whole
        parts = []
        while len(digits) > 3:
            parts.insert(0, digits[-3:])
            digits = digits[:-3]
        whole = neg + ",".join([digits] + parts)
    return whole + ("." + dec if dec else "")


def _render(x: float | None, section: str, text: str | None = None) -> str:
    out, body, placed = [], "", False
    number = None
    if x is not None:
        body = _strip_literals(section)
        if "%" in body:
            x *= 100 ** body.count("%")
        number = _number(x, section)
    slash = bool(re.search(r"[#0?]\s*/\s*[#0?\d]", body))
    for t in _TOKEN.findall(section):
        if t[0] == '"':
            out.append(t[1:-1])
        elif t[0] == "\\":
            out.append(t[1:])
        elif t[0] == "_":
            out.append(" ")
        elif t[0] == "*":
            continue
        elif t[0] == "[":
            m = re.match(r"\[\$([^-\]]*)", t)  # currency such as [$₫-42A]
            if m:
                out.append(m.group(1))
        elif t == "@":
            out.append(text if text is not None else number or "")
        elif t.lower() == "general" and x is not None:
            out.append(general(x))
            placed = True
        elif x is not None and re.fullmatch(r"[#0?,.]+(/[#0?\d]+)?|E[+-]0+", t, re.I):
            if not placed:
                out.append(number)
                placed = True
        elif slash and t in "/ " and placed:
            continue
        else:
            out.append(t)
    return "".join(out)


def format_number(v: float, code: str) -> str:
    code = code or "General"
    if code in ("General", "@"):
        return general(v)
    if is_date_format(code):
        try:
            return format_date(EPOCH + _dt.timedelta(days=float(v)), code)
        except (OverflowError, ValueError):
            return "########"
    sections = _split_sections(code)
    neg = v < 0
    if len(sections) >= 3 and v == 0:
        return _render(0.0, sections[2]).strip() if sections[2] else ""
    if neg and len(sections) >= 2:
        return _render(abs(v), sections[1]).strip()
    s = _render(abs(v), sections[0]).strip()
    if neg and re.search(r"[1-9]", s):
        s = "-" + s
    return s


def format_text(v: str, code: str) -> str:
    if not code or code in ("General", "@"):
        return v
    sections = _split_sections(code)
    if len(sections) >= 4:
        return _render(None, sections[3], v)
    if len(sections) == 1 and "@" in code:
        return _render(None, code, v)
    return v


def section_color(v: object, code: str) -> str | None:
    """Colour named in the section used for *v*, e.g. [Red] for negatives."""
    if "[" not in code or not isinstance(v, (int, float)):
        return None
    s = _split_sections(code)
    sec = s[1] if v < 0 and len(s) > 1 else (s[2] if v == 0 and len(s) > 2 else s[0])
    m = re.search(r"\[(red|blue|green|black|white|yellow|magenta|cyan)\]", sec, re.I)
    return {"red": "#FF0000", "blue": "#0000FF", "green": "#00A000", "black": "#000000", "white": "#FFFFFF",
            "yellow": "#E0B000", "magenta": "#FF00FF", "cyan": "#00B0B0"}[m.group(1).lower()] if m else None


def change_decimals(code: str, delta: int, sample: float | None = None) -> str:
    """The format code with one more / one fewer decimal place."""
    if code in ("", "General", "@"):
        dec = 0
        if isinstance(sample, float) and not sample.is_integer():
            dec = len(general(abs(sample)).partition(".")[2].split("e")[0])
        dec = max(0, dec + delta)
        return "0" + ("." + "0" * dec if dec else "")
    if is_date_format(code) or re.search(r"[#0?]\s*/", code):
        return code

    def one(sec: str) -> str:
        parts = re.split(r'("[^"]*"|\\.|_.|\*.|\[[^\]]*\])', sec)
        for i, p in enumerate(parts):
            if i % 2 or not re.search(r"[0#?]", p):
                continue
            m = re.search(r"\.([0#?]+)", p)
            if m:
                n = len(m.group(1)) + delta
                new = "." + "0" * n if n > 0 else ""
                parts[i] = p[:m.start()] + new + p[m.end():]
            elif delta > 0:
                m = list(re.finditer(r"[0#?]", p.split("E")[0]))[-1]
                parts[i] = p[:m.end()] + "." + "0" * delta + p[m.end():]
            break
        return "".join(parts)

    return ";".join(one(s) for s in _split_sections(code))
