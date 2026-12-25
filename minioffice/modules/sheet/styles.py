"""Resolved cell styles: openpyxl style records -> Qt fonts and colours (cached), table styles, presets."""
from __future__ import annotations

import re
from dataclasses import dataclass, replace
from functools import lru_cache
from typing import Any

from openpyxl.styles.cell_style import StyleArray
from openpyxl.styles.colors import COLOR_INDEX
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QFont, QPen

from minioffice.i18n import tr

# Office theme colours (lt1, dk1, lt2, dk2, accents, links) used when a file has no theme part
THEME = ("FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47",
         "0563C1", "954F72")
STANDARD_COLORS = ("#C00000", "#FF0000", "#FFC000", "#FFFF00", "#92D050", "#00B050", "#00B0F0", "#0070C0", "#002060",
                   "#7030A0")

BORDER_STYLES = {
    "thin": tr("Nét mảnh"), "medium": tr("Nét vừa"), "thick": tr("Nét dày"), "dotted": tr("Chấm"),
    "dashed": tr("Gạch"), "dashDot": tr("Gạch chấm"), "double": tr("Nét đôi"), "hair": tr("Nét tóc"),
}
_PEN = {"hair": (1, Qt.PenStyle.DotLine), "dotted": (1, Qt.PenStyle.DotLine), "dashed": (1, Qt.PenStyle.DashLine),
        "dashDot": (1, Qt.PenStyle.DashDotLine), "dashDotDot": (1, Qt.PenStyle.DashDotDotLine),
        "thin": (1, Qt.PenStyle.SolidLine), "medium": (2, Qt.PenStyle.SolidLine), "thick": (3, Qt.PenStyle.SolidLine),
        "double": (1, Qt.PenStyle.SolidLine), "mediumDashed": (2, Qt.PenStyle.DashLine),
        "mediumDashDot": (2, Qt.PenStyle.DashDotLine), "mediumDashDotDot": (2, Qt.PenStyle.DashDotDotLine),
        "slantDashDot": (2, Qt.PenStyle.DashDotLine)}
_RANK = {k: i for i, k in enumerate(("hair", "dotted", "dashDotDot", "dashDot", "dashed", "thin", "mediumDashDotDot",
                                     "slantDashDot", "mediumDashDot", "mediumDashed", "medium", "double", "thick"))}


def tint(rgb: str, t: float) -> str:
    """Office tint: lighten (t > 0) or darken (t < 0) in HSL space. *rgb* is RRGGBB."""
    c = QColor("#" + rgb)
    if not t:
        return rgb
    h, s, light, _a = c.getHslF()
    light = light * (1 + t) if t < 0 else light * (1 - t) + t
    return QColor.fromHslF(max(0.0, h), s, min(1.0, max(0.0, light))).name()[1:].upper()


def theme_of(wb: Any) -> tuple[str, ...]:
    """The twelve theme colours of a workbook, in the order used by ``Color.theme``."""
    got = getattr(wb, "_mo_theme", None)
    if got is not None:
        return got
    colors = list(THEME)
    raw = getattr(wb, "loaded_theme", None)
    if raw:
        text = raw.decode("utf-8", "replace") if isinstance(raw, bytes) else str(raw)
        for i, key in enumerate(("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5",
                                 "accent6", "hlink", "folHlink")):
            m = re.search(rf"<a:{key}>.*?(?:lastClr|srgbClr val)=\"([0-9A-Fa-f]{{6}})\"", text, re.S)
            if m:
                colors[i] = m.group(1).upper()
    wb._mo_theme = tuple(colors)
    return wb._mo_theme


def resolve_color(col: Any, theme: tuple[str, ...]) -> QColor | None:
    """openpyxl Color -> QColor (None: automatic)."""
    if col is None:
        return None
    kind = getattr(col, "type", None)
    rgb = None
    if kind == "rgb" and isinstance(col.rgb, str) and len(col.rgb) in (6, 8):
        if col.rgb == "00000000":
            return None
        rgb = col.rgb[-6:]
    elif kind == "theme" and isinstance(col.theme, int) and col.theme < len(theme):
        rgb = theme[col.theme]
    elif kind == "indexed" and isinstance(col.indexed, int) and col.indexed < len(COLOR_INDEX):
        rgb = COLOR_INDEX[col.indexed][-6:]
    if rgb is None:
        return None
    t = getattr(col, "tint", 0) or 0
    q = QColor("#" + tint(rgb, float(t)))
    return q if q.isValid() else None


@dataclass(frozen=True)
class CellStyle:
    """Everything needed to draw a cell, already converted."""
    family: str = ""
    size: float = 11.0
    bold: bool = False
    italic: bool = False
    underline: str = ""          # "", "single", "double"
    strike: bool = False
    color: QColor | None = None  # None: automatic
    fill: QColor | None = None
    borders: tuple = (None, None, None, None)  # left, top, right, bottom: (style, QColor) or None
    h: str = "general"
    v: str = "bottom"
    wrap: bool = False
    indent: int = 0
    rotation: int = 0
    numfmt: str = "General"
    locked: bool = True
    hidden: bool = False
    bar: tuple | None = None     # data bar (fraction 0..1, QColor)

    def qfont(self, zoom: float = 1.0) -> QFont:
        return _font(self.family, round(max(1.0, self.size * zoom), 2), self.bold, self.italic, self.underline == "single",
                     self.strike)


@lru_cache(maxsize=4096)
def _font(family: str, size: float, bold: bool, italic: bool, underline: bool, strike: bool) -> QFont:
    f = QFont()
    if family:
        f.setFamily(family)
    f.setPointSizeF(size)
    f.setBold(bold)
    f.setItalic(italic)
    f.setUnderline(underline)
    f.setStrikeOut(strike)
    return f


PLAIN = CellStyle(family="Calibri")


def record(obj: Any) -> StyleArray:
    """Copy of the style record of a cell or dimension (cells never formatted have none yet)."""
    return StyleArray(obj._style) if obj._style is not None else StyleArray()


class StyleCache:
    """Style records of a workbook are append-only, so a resolved style can be kept by its record."""

    def __init__(self, wb: Any) -> None:
        self.wb = wb
        self._cache: dict[tuple, CellStyle] = {}

    def of(self, obj: Any) -> CellStyle:
        """Style of a cell or of a row/column dimension."""
        if obj is None:
            return PLAIN
        key = tuple(obj._style or ())
        got = self._cache.get(key)
        if got is None:
            got = self._cache[key] = self._resolve(obj)
        return got

    def _resolve(self, c: Any) -> CellStyle:
        theme = theme_of(self.wb)
        f, a, p, b = c.font, c.alignment, c.protection, c.border
        color = resolve_color(f.color, theme) if f is not None else None
        if color is not None and f.color.type == "theme" and f.color.theme == 1 and not f.color.tint:
            color = None  # the theme's text colour is "automatic"
        fill = None
        if c.fill is not None and getattr(c.fill, "fill_type", None):
            if hasattr(c.fill, "fgColor"):
                fill = resolve_color(c.fill.fgColor if c.fill.fill_type == "solid" else c.fill.bgColor, theme)
            elif getattr(c.fill, "stop", None):
                fill = resolve_color(c.fill.stop[0].color, theme)
        sides = []
        for name in ("left", "top", "right", "bottom"):
            s = getattr(b, name, None) if b is not None else None
            sides.append((s.style, resolve_color(s.color, theme) or QColor("#000000")) if s is not None and s.style else None)
        rot = int(a.textRotation or 0) if a is not None else 0
        u = (f.u or "") if f is not None else ""
        return CellStyle(
            family=f.name or "Calibri" if f is not None else "Calibri", size=float(f.sz or 11) if f is not None else 11.0,
            bold=bool(f.b) if f is not None else False, italic=bool(f.i) if f is not None else False,
            underline="double" if u.startswith("double") else ("single" if u and u != "none" else ""),
            strike=bool(f.strike) if f is not None else False, color=color, fill=fill, borders=tuple(sides),
            h=(a.horizontal or "general") if a is not None else "general",
            v=(a.vertical or "bottom") if a is not None else "bottom",
            wrap=bool(a.wrap_text) if a is not None else False, indent=int(a.indent or 0) if a is not None else 0,
            rotation=rot, numfmt=c.number_format or "General", locked=bool(p.locked) if p is not None else True,
            hidden=bool(p.hidden) if p is not None else False)


def border_pen(side: tuple, zoom: float = 1.0) -> QPen:
    w, ps = _PEN.get(side[0], (1, Qt.PenStyle.SolidLine))
    pen = QPen(side[1], max(1.0, w * (zoom if zoom > 1 else 1)))
    pen.setStyle(ps)
    pen.setCapStyle(Qt.PenCapStyle.FlatCap)
    return pen


def stronger(a: tuple | None, b: tuple | None) -> tuple | None:
    """Two cells share an edge: the heavier line wins."""
    if a is None or b is None:
        return a or b
    return a if _RANK.get(a[0], 5) >= _RANK.get(b[0], 5) else b


# ------------------------------------------------------------ table styles
TABLE_STYLES = [f"TableStyleLight{i}" for i in range(1, 22)] + [f"TableStyleMedium{i}" for i in range(1, 29)] \
    + [f"TableStyleDark{i}" for i in range(1, 12)]


@lru_cache(maxsize=256)
def table_look(name: str, theme: tuple[str, ...]) -> dict[str, QColor | None]:
    """Colours of a built-in table style (an approximation of the Office look, computed from the theme)."""
    m = re.match(r"TableStyle(Light|Medium|Dark)(\d+)$", name or "")
    if not m:
        return {"head": None, "head_text": None, "band": None, "line": None, "body": None, "text": None}
    kind, n = m.group(1), int(m.group(2))
    k = (n - 1) % 7
    base = "7F7F7F" if k == 0 else theme[3 + k]
    q = lambda rgb: QColor("#" + rgb)  # noqa: E731
    if kind == "Light":
        return {"head": q(base) if 8 <= n <= 14 else None, "head_text": q("FFFFFF" if 8 <= n <= 14 else tint(base, -0.25)),
                "band": q(tint(base, 0.8)), "line": q(base), "body": None, "text": None}
    if kind == "Dark":
        return {"head": q("000000"), "head_text": q("FFFFFF"), "band": q(tint(base, -0.25)), "line": q(tint(base, -0.4)),
                "body": q(base), "text": q("FFFFFF")}
    return {"head": q(base), "head_text": q("FFFFFF"), "band": q(tint(base, 0.6 if n > 21 else 0.8)),
            "line": q(tint(base, 0.4)), "body": q(tint(base, 0.8)) if n > 14 else None, "text": None}


def table_cell(style: CellStyle, table: Any, r: int, c: int, bounds: tuple[int, int, int, int],
               theme: tuple[str, ...]) -> CellStyle:
    """*style* with the table style of *table* underneath (the cell's own fill/colour wins)."""
    info = table.tableStyleInfo
    if info is None or not info.name:
        return style
    look = table_look(info.name, theme)
    r1, c1, r2, c2 = bounds
    header = (table.headerRowCount is None or table.headerRowCount > 0) and r == r1
    total = bool(table.totalsRowCount) and r == r2
    kw: dict[str, Any] = {}
    fill, color = look["body"], look["text"]
    line = look["line"]
    borders = list(style.borders)
    if header:
        fill, color = look["head"], look["head_text"]
        kw["bold"] = True
    elif total:
        kw["bold"] = True
        if line is not None and borders[1] is None:
            borders[1] = ("double", line)
    else:
        i = r - r1 - (1 if table.headerRowCount != 0 else 0)
        if (info.showRowStripes and i % 2 == 0) or (info.showColumnStripes and (c - c1) % 2 == 0):
            fill = look["band"] or fill
        if (info.showFirstColumn and c == c1) or (info.showLastColumn and c == c2):
            kw["bold"] = True
    if line is not None:
        for side, on in ((0, c == c1), (1, r == r1), (2, c == c2), (3, r == r2 or (header and look["head"] is None))):
            if on and borders[side] is None:
                borders[side] = ("thin", line)
    if style.fill is None:
        kw["fill"] = fill
    if style.color is None:
        kw["color"] = color
    kw["borders"] = tuple(borders)
    return replace(style, **kw)


# ------------------------------------------------------- cell style presets
# key -> (label, font colour, fill, extra)
CELL_STYLES = {
    "normal": (tr("Bình thường"), None, None, {}),
    "good": (tr("Tốt"), "006100", "C6EFCE", {}),
    "bad": (tr("Xấu"), "9C0006", "FFC7CE", {}),
    "neutral": (tr("Trung tính"), "9C5700", "FFEB9C", {}),
    "input": (tr("Ô nhập"), "3F3F76", "FFCC99", {"border": ("thin", "7F7F7F")}),
    "output": (tr("Ô kết quả"), "3F3F3F", "F2F2F2", {"bold": True, "border": ("thin", "3F3F3F")}),
    "calc": (tr("Ô tính toán"), "FA7D00", "F2F2F2", {"bold": True, "border": ("thin", "7F7F7F")}),
    "note": (tr("Ghi chú"), None, "FFFFCC", {"border": ("thin", "B2B2B2")}),
    "warning": (tr("Cảnh báo"), "FF0000", None, {}),
    "title": (tr("Tên bảng"), "44546A", None, {"size": 18}),
    "h1": (tr("Tiêu đề 1"), "44546A", None, {"bold": True, "size": 15, "bottom": ("thick", "4472C4")}),
    "h2": (tr("Tiêu đề 2"), "44546A", None, {"bold": True, "size": 13, "bottom": ("thick", "A2B8E1")}),
    "h3": (tr("Tiêu đề 3"), "44546A", None, {"bold": True, "bottom": ("medium", "8EA9DB")}),
    "total": (tr("Dòng tổng"), None, None, {"bold": True, "top": ("thin", "4472C4"), "bottom": ("double", "4472C4")}),
    "accent1": (tr("Nhấn 1"), "FFFFFF", "4472C4", {}),
    "accent2": (tr("Nhấn 2"), "FFFFFF", "ED7D31", {}),
    "accent4": (tr("Nhấn 3"), "FFFFFF", "FFC000", {}),
    "accent6": (tr("Nhấn 4"), "FFFFFF", "70AD47", {}),
}

NUMBER_FORMATS = {  # key -> (label, code)
    "general": (tr("Chung"), "General"),
    "number": (tr("Số"), "#,##0.00"),
    "currency": (tr("Tiền tệ"), '#,##0 "₫"'),
    "accounting": (tr("Kế toán"), '_-* #,##0 "₫"_-;-* #,##0 "₫"_-;_-* "-" "₫"_-;_-@_-'),
    "percent": (tr("Phần trăm"), "0.00%"),
    "date": (tr("Ngày"), "dd/mm/yyyy"),
    "time": (tr("Giờ"), "hh:mm:ss"),
    "fraction": (tr("Phân số"), "# ?/?"),
    "scientific": (tr("Khoa học"), "0.00E+00"),
    "text": (tr("Dạng văn bản"), "@"),
}


def format_key(code: str) -> str:
    """The number format family of a format code (for the combo box)."""
    from minioffice.modules.sheet.numfmt import is_date_format

    for k, (_l, c) in NUMBER_FORMATS.items():
        if c == code:
            return k
    if code == "@":
        return "text"
    if is_date_format(code):
        return "date" if re.search("[yd]", code, re.I) else "time"
    if "%" in code:
        return "percent"
    if re.search(r"E[+-]", code):
        return "scientific"
    if re.search(r"[#?0]/[#?0]", code):
        return "fraction"
    if code.startswith("_"):
        return "accounting"
    if re.search(r'[$₫€£¥]|\[\$', code):
        return "currency"
    return "number" if "0" in code or "#" in code else "general"
