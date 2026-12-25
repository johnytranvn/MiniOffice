"""Workspace: the grid, its optional second pane (Split) and the page layout view."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QSplitter, QStackedWidget, QVBoxLayout, QWidget

from minioffice.modules.sheet.workspace.grid_view import GridView

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.widget import SheetTab


class Workspace(QWidget):
    def __init__(self, tab: "SheetTab") -> None:
        super().__init__()
        self.tab = tab
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        self.stack = QStackedWidget()
        self.splitter = QSplitter(Qt.Orientation.Vertical)
        self.splitter.setHandleWidth(5)
        self.main = GridView(tab)
        self.second: GridView | None = None
        self.active = self.main
        self.extra: list[GridView] = []      # views in other windows
        self.splitter.addWidget(self.main)
        self.stack.addWidget(self.splitter)
        self.preview: QWidget | None = None
        v.addWidget(self.stack)

    def views(self) -> list[GridView]:
        out = []
        for v in (self.main, self.second, *self.extra):
            if v is not None:
                out += v.all_views()
        return out

    def set_model(self, model: Any) -> None:
        old = self.main.selectionModel()
        self.main.freeze(0, 0)
        self.main.setModel(model)
        for v in (self.second, *self.extra):
            if v is not None:
                v.setModel(model)
                v.setSelectionModel(self.main.selectionModel())
        if old is not None and old is not self.main.selectionModel():
            old.deleteLater()
        self.main.selectionModel().selectionChanged.connect(self.tab.selection_changed)
        self.main.selectionModel().currentChanged.connect(self.tab.current_changed)

    def load_sizes(self) -> None:
        for v in self.views():
            v.load_sizes()
        for v in (self.main, *self.extra):
            v.freeze(*(self.tab.frozen() if self.second is None else (0, 0)))

    def refresh(self) -> None:
        for v in self.views():
            v.refresh()

    def split(self, on: bool, orientation: Qt.Orientation = Qt.Orientation.Vertical) -> None:
        if not on:
            if self.second is not None:
                self.second.setParent(None)
                self.second.deleteLater()
                self.second, self.active = None, self.main
            self.load_sizes()
            return
        self.splitter.setOrientation(orientation)
        if self.second is None:
            self.second = GridView(self.tab)
            self.second.setModel(self.main.model())
            self.second.setSelectionModel(self.main.selectionModel())
            self.splitter.addWidget(self.second)
            self.splitter.setSizes([500, 500])
        self.load_sizes()

    def show_preview(self, widget: QWidget | None) -> None:
        """Replace the grid by the page view (None: back to the grid)."""
        if self.preview is not None:
            self.stack.removeWidget(self.preview)
            self.preview.deleteLater()
            self.preview = None
        if widget is not None:
            self.preview = widget
            self.stack.addWidget(widget)
            self.stack.setCurrentWidget(widget)
        else:
            self.stack.setCurrentWidget(self.splitter)
