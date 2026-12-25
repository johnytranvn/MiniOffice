"""Colours and fonts of the theme a slide uses."""
from __future__ import annotations

from typing import Any

from lxml import etree
from PySide6.QtGui import QColor

from minioffice.modules.slides.oox import ALIASES, child, local, tag


def theme_part(master: Any) -> Any | None:
    for rel in master.part.rels.values():
        if rel.reltype.endswith("/theme"):
            return rel.target_part
    return None


class ThemeColors:
    """``get("accent1")`` / ``get("tx1")`` -> QColor, following the colour map of the master."""

    def __init__(self, prs: Any, master: Any = None) -> None:
        self.colors: dict[str, str] = {}
        self.fonts = {"major": "Calibri", "minor": "Calibri"}
        self.name = ""
        self.map = dict(ALIASES)
        self.fill_styles: list[Any] = []
        self.bg_styles: list[Any] = []
        self.line_widths: list[int] = []
        try:
            master = master or prs.slide_master
            part = theme_part(master)
            if part is not None:
                self._load(etree.fromstring(part.blob))
            cm = child(master._element, "clrMap")
            if cm is not None:
                self.map = {k: cm.get(k, v) for k, v in ALIASES.items()}
        except Exception:  # noqa: BLE001 - a presentation without a readable theme still opens
            pass

    def _load(self, root: Any) -> None:
        self.name = root.get("name", "")
        scheme = root.find(".//" + tag("a:clrScheme"))
        for c in scheme if scheme is not None else ():
            v = child(c, "srgbClr", "sysClr")
            if v is not None:
                self.colors[local(c)] = v.get("val") if local(v) == "srgbClr" else v.get("lastClr", "000000")
        for key in self.fonts:
            f = root.find(f".//{tag('a:' + key + 'Font')}/{tag('a:latin')}")
            if f is not None and f.get("typeface"):
                self.fonts[key] = f.get("typeface")
        fmt = root.find(".//" + tag("a:fmtScheme"))
        if fmt is not None:
            self.fill_styles = list(child(fmt, "fillStyleLst") if child(fmt, "fillStyleLst") is not None else [])
            self.bg_styles = list(child(fmt, "bgFillStyleLst") if child(fmt, "bgFillStyleLst") is not None else [])
            lines = child(fmt, "lnStyleLst")
            self.line_widths = [int(x.get("w", 9525)) for x in lines] if lines is not None else []

    def get(self, key: str) -> QColor | None:
        v = self.colors.get(self.map.get(key, key))
        return QColor("#" + v) if v else None

    def font(self, name: str) -> str:
        """Resolve ``+mj-lt`` / ``+mn-lt``."""
        if name.startswith("+mj"):
            return self.fonts["major"]
        if name.startswith("+mn"):
            return self.fonts["minor"]
        return name
