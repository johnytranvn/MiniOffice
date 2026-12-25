"""Fonts for text that MiniPDF writes: found among the fonts installed on the computer and embedded in the PDF."""
from __future__ import annotations

import os
import re
import struct
import sys
from functools import lru_cache
from pathlib import Path

import pymupdf

PREFERRED = ("Arial", "Segoe UI", "Times New Roman", "Tahoma", "Liberation Sans", "DejaVu Sans")
# names used inside PDF files -> families to look for
ALIASES = {
    "helvetica": ("Arial", "Liberation Sans"), "arial": ("Arial", "Liberation Sans"), "arialmt": ("Arial", "Liberation Sans"),
    "times": ("Times New Roman", "Liberation Serif"), "timesroman": ("Times New Roman", "Liberation Serif"), "timesnewroman": ("Times New Roman", "Liberation Serif"),
    "timesnewromanps": ("Times New Roman", "Liberation Serif"), "timesnewromanpsmt": ("Times New Roman", "Liberation Serif"),
    "courier": ("Courier New", "Liberation Mono"), "couriernew": ("Courier New", "Liberation Mono"), "couriernewps": ("Courier New", "Liberation Mono"),
    "calibri": ("Calibri", "Carlito"), "cambria": ("Cambria", "Caladea"),
}


def _dirs() -> list[Path]:
    if sys.platform == "win32":
        out = [Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"]
        if os.environ.get("LOCALAPPDATA"):
            out.append(Path(os.environ["LOCALAPPDATA"]) / "Microsoft" / "Windows" / "Fonts")
        return out
    if sys.platform == "darwin":
        return [Path("/Library/Fonts"), Path("/System/Library/Fonts"), Path.home() / "Library" / "Fonts"]
    return [Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), Path.home() / ".fonts", Path.home() / ".local" / "share" / "fonts"]


def _describe(path: Path) -> tuple[str, bool, bool] | None:
    """(family, bold, italic) from the font's own tables; None when it cannot be used or must not be embedded."""
    try:
        with path.open("rb") as fh:
            head = fh.read(12)
            if head[:4] == b"ttcf":
                fh.seek(struct.unpack(">I", fh.read(4))[0])
                head = fh.read(12)
            tables = {}
            for _ in range(struct.unpack(">H", head[4:6])[0]):
                tag, _sum, off, size = struct.unpack(">4sIII", fh.read(16))
                tables[tag] = (off, size)
            if b"name" not in tables or b"cmap" not in tables:
                return None
            bold = italic = False
            if b"OS/2" in tables:
                fh.seek(tables[b"OS/2"][0])
                os2 = fh.read(64)
                if struct.unpack(">H", os2[8:10])[0] & 0x000F == 2:      # "restricted licence embedding"
                    return None
                sel = struct.unpack(">H", os2[62:64])[0]
                bold, italic = bool(sel & 0x20), bool(sel & 0x01)
            off, size = tables[b"name"]
            fh.seek(off)
            data = fh.read(size)
    except (OSError, struct.error, IndexError):
        return None
    _fmt, count, base = struct.unpack(">HHH", data[:6])
    found: dict[int, str] = {}
    for i in range(count):
        pid, _enc, lang, nid, length, at = struct.unpack(">6H", data[6 + 12 * i:18 + 12 * i])
        if nid not in (1, 16):
            continue
        raw = data[base + at:base + at + length]
        text = raw.decode("utf-16-be" if pid in (0, 3) else "latin-1", "ignore").strip("\0 ")
        if text and (nid not in found or (pid == 3 and lang == 0x409)):
            found[nid] = text
    # name 1 groups at most four styles (regular, bold, italic, bold italic), which is what the B and I buttons choose from
    family = found.get(1) or found.get(16)
    return (family, bold, italic) if family else None


@lru_cache(maxsize=1)
def installed() -> dict[str, dict[tuple[bool, bool], str]]:
    """family -> {(bold, italic): file}"""
    out: dict[str, dict[tuple[bool, bool], str]] = {}
    for d in _dirs():
        if not d.is_dir():
            continue
        for p in sorted(d.rglob("*")):
            if p.suffix.lower() in (".ttf", ".otf", ".ttc"):
                got = _describe(p)
                if got:
                    out.setdefault(got[0], {}).setdefault((got[1], got[2]), str(p))
    return out


def families() -> list[str]:
    return sorted(installed(), key=str.lower)


def default_family() -> str:
    have = installed()
    return next((f for f in PREFERRED if f in have), next(iter(have), "Helvetica"))


def _by_name(family: str) -> str | None:
    have = installed()
    if family in have:
        return family
    low = {k.lower(): k for k in have}
    return low.get(family.lower())


def file_of(family: str, bold: bool = False, italic: bool = False) -> str | None:
    name = _by_name(family) or _by_name(default_family())
    if name is None:
        return None
    styles = installed()[name]
    for key in ((bold, italic), (bold, False), (False, italic), (False, False)):
        if key in styles:
            return styles[key]
    return next(iter(styles.values()))


@lru_cache(maxsize=64)
def _open(path: str) -> pymupdf.Font:
    return pymupdf.Font(fontfile=path)


def font(family: str, bold: bool = False, italic: bool = False) -> pymupdf.Font:
    path = file_of(family, bold, italic)
    if path is None:                      # no usable font on this computer: the built-in one (no Vietnamese)
        return pymupdf.Font(("hebi" if italic else "hebo") if bold else ("heit" if italic else "helv"))
    return _open(path)


@lru_cache(maxsize=2048)
def _spare(ch: str, bold: bool, italic: bool) -> pymupdf.Font | None:
    """Another font for a character that the chosen one lacks."""
    for fam in (*PREFERRED, "Segoe UI Symbol", "Segoe UI Emoji", "Microsoft YaHei", "MS Gothic", "Malgun Gothic", *families()):
        if _by_name(fam):
            f = font(fam, bold, italic)
            if f.has_glyph(ord(ch)):
                return f
    return None


def runs(text: str, main: pymupdf.Font, bold: bool = False, italic: bool = False) -> list[tuple[str, pymupdf.Font]]:
    """The text cut into pieces that one font can show."""
    out: list[tuple[str, pymupdf.Font]] = []
    for ch in text:
        f = main if ch in " \t" or main.has_glyph(ord(ch)) else (_spare(ch, bold, italic) or main)
        if out and out[-1][1] is f:
            out[-1] = (out[-1][0] + ch, f)
        else:
            out.append((ch, f))
    return out


def split_name(name: str) -> tuple[str, bool, bool]:
    """'ABCDEF+TimesNewRomanPS-BoldItalicMT' -> ('TimesNewRomanPS', True, True)"""
    name = re.sub(r"^[A-Z]{6}\+", "", name)
    bold = bool(re.search(r"bold|black|heavy|semibold|demi", name, re.I))
    italic = bool(re.search(r"italic|oblique", name, re.I))
    base = re.split(r"[-,]", name)[0]
    base = re.sub(r"(Bold|Italic|Oblique|Regular)+(MT)?$", "", base).strip()
    return base or name, bold, italic


def match(pdf_name: str) -> str:
    """The installed family closest to a font name from a PDF."""
    base, _b, _i = split_name(pdf_name)
    plain = re.sub(r"[^a-z0-9]", "", base.lower())
    for fam in ALIASES.get(plain, ()):
        if _by_name(fam):
            return _by_name(fam)  # type: ignore[return-value]
    for fam in installed():
        if re.sub(r"[^a-z0-9]", "", fam.lower()) == plain:
            return fam
    if re.search(r"times|serif|roman|georgia|garamond|cambria|book", plain) and "sans" not in plain:
        for fam in ("Times New Roman", "Liberation Serif", "DejaVu Serif"):
            if _by_name(fam):
                return fam
    if re.search(r"mono|courier|consol|code", plain):
        for fam in ("Courier New", "Consolas", "Liberation Mono", "DejaVu Sans Mono"):
            if _by_name(fam):
                return fam
    return default_family()
