"""Base class of a MiniPresentation ribbon tab: places registered commands in titled groups."""
from __future__ import annotations

from typing import Any, Callable

from PySide6.QtWidgets import QDoubleSpinBox, QHBoxLayout, QLabel, QWidget

from minioffice.modules.sheet.ribbon.base import RibbonTab as _SheetRibbonTab
from minioffice.modules.slides.commands.catalog import TAB_TITLES


class RibbonTab(_SheetRibbonTab):
    """``build`` fills the page the first time the tab is opened. Buttons only trigger commands of the command manager."""

    @classmethod
    def title(cls) -> str:
        return TAB_TITLES[cls.key]

    def spin(self, g: Any, label: str, hi: float, fn: Callable[[float], Any], span: int = 6, extra: QWidget | None = None) -> QDoubleSpinBox:
        """A labelled box for seconds; *extra* stands in front of the label."""
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(2, 0, 2, 0)
        h.setSpacing(4)
        if extra is not None:
            h.addWidget(extra)
        if label:
            h.addWidget(QLabel(label))
        h.addStretch(1)
        s = QDoubleSpinBox()
        s.setRange(0, hi)
        s.setSingleStep(0.25)
        s.setDecimals(2)
        s.setSuffix(" s")
        s.setKeyboardTracking(False)
        s.setFixedWidth(82)
        s.valueChanged.connect(fn)
        h.addWidget(s)
        g.widget(w, span)
        self.tab.edit_widgets.append(s)
        return s


def show_value(box: Any, value: float) -> None:
    """Set a box without sending the change back to the presentation."""
    box.blockSignals(True)
    box.setValue(value)
    box.blockSignals(False)
