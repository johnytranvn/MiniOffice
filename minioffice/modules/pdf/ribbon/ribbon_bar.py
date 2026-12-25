"""Builds the MiniPDF ribbon; a tab is built when it is first opened."""
from __future__ import annotations

from typing import TYPE_CHECKING

from minioffice.modules.pdf.ribbon.tabs import TABS

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.pdf.widget import PdfTab

HOME_INDEX = 1


def build_ribbon(tab: "PdfTab") -> dict[str, int]:
    """Add every tab to ``tab.ribbon``; returns key -> tab index."""
    r = tab.ribbon
    index = {}
    for cls in TABS:
        t = cls(tab)
        index[t.key] = r.add_lazy_page(t.title().replace("&", "&&"), t.fill)
    r.tabs.setCurrentIndex(HOME_INDEX)
    r.page_at(HOME_INDEX)
    r.extra_height = 10
    r.lock_height()
    return index
