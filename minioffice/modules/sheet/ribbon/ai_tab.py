"""Ribbon tab: AI tools. AI is off by default; each button opens the AI panel with the selected data."""
from __future__ import annotations

from minioffice.i18n import tr
from minioffice.modules.sheet.ribbon.base import RibbonTab


class AITab(RibbonTab):
    key = "ai"

    def build(self, page) -> None:
        g = page.group(tr("Công thức"))
        self.large(g, "ai.formula")
        self.large(g, "ai.explain")
        g = page.group(tr("Phân tích"))
        for cid in ("ai.analyze", "ai.chart", "ai.summarize", "ai.anomaly"):
            self.large(g, cid)
        g = page.group(tr("Dữ liệu"))
        for cid in ("ai.clean", "ai.translate", "ai.table"):
            self.large(g, cid)
        g = page.group(tr("Thiết lập"))
        self.large(g, "ai.settings")
