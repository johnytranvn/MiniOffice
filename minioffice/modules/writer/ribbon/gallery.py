"""Drop-down galleries of the Insert tab: shapes by category, SmartArt and chart layouts with thumbnails."""
from __future__ import annotations

from collections.abc import Callable

from PySide6.QtCore import QSize, Qt
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import (
    QGridLayout,
    QLabel,
    QMenu,
    QScrollArea,
    QToolButton,
    QVBoxLayout,
    QWidget,
    QWidgetAction,
)

from minioffice.i18n import tr
from minioffice.modules.writer import chart_lib, shapes_lib, smartart_lib

THUMB = QSize(84, 56)


def _grid(keys: list[str], cols: int, icon_of: Callable[[str], QIcon], tip_of: Callable[[str], str],
          on_pick: Callable[[str], None], icon_size: QSize, *, text_under: bool = False,
          name_prefix: str = "") -> QWidget:
    w = QWidget()
    g = QGridLayout(w)
    g.setContentsMargins(2, 2, 2, 2)
    g.setSpacing(2)
    g.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
    for i, k in enumerate(keys):
        b = QToolButton()
        b.setObjectName(f"{name_prefix}{k}")
        b.setAutoRaise(True)
        b.setIcon(icon_of(k))
        b.setIconSize(icon_size)
        b.setToolTip(tip_of(k))
        if text_under:
            b.setText(tip_of(k))
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
            b.setFixedWidth(icon_size.width() + 60)
        else:
            b.setFixedSize(icon_size + QSize(10, 10))
        b.clicked.connect(lambda _=False, key=k: on_pick(key))
        g.addWidget(b, i // cols, i % cols)
    return w


def _section_label(text: str) -> QLabel:
    lab = QLabel(text)
    lab.setObjectName("GallerySection")
    lab.setStyleSheet("font-weight:600; padding:4px 2px 1px 2px;")
    return lab


class ShapeGalleryMenu(QMenu):
    """Insert > Shape: "Recently used" and every shape category as icon grids."""

    COLS = 10

    def __init__(self, parent: QWidget, on_pick: Callable[[str], None], extra: list[tuple[str, object]] = ()) -> None:
        super().__init__(parent)
        self.setObjectName("ShapeGallery")
        self._on_pick = on_pick
        self.body = QWidget()
        self.lay = QVBoxLayout(self.body)
        self.lay.setContentsMargins(6, 4, 6, 4)
        self.lay.setSpacing(0)
        self.recent_label = _section_label(tr("Dùng gần đây"))
        self.lay.addWidget(self.recent_label)
        self.recent_holder = QVBoxLayout()
        self.lay.addLayout(self.recent_holder)
        self.recent_grid: QWidget | None = None
        for cat, label in shapes_lib.CATEGORIES.items():
            self.lay.addWidget(_section_label(label))
            self.lay.addWidget(_grid(shapes_lib.by_category(cat), self.COLS, shapes_lib.icon, shapes_lib.label,
                                     self._pick, shapes_lib.ICON_SIZE, name_prefix="shape:"))
        scroll = QScrollArea()
        scroll.setWidget(self.body)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.body.adjustSize()
        scroll.setFixedSize(self.body.sizeHint().width() + scroll.verticalScrollBar().sizeHint().width() + 4,
                            min(440, self.body.sizeHint().height() + 4))
        act = QWidgetAction(self)
        act.setDefaultWidget(scroll)
        self.addAction(act)
        if extra:
            self.addSeparator()
            for text, slot in extra:
                self.addAction(text, slot)
        self.aboutToShow.connect(self.refresh_recent)
        self.refresh_recent()

    def refresh_recent(self) -> None:
        if self.recent_grid is not None:
            self.recent_holder.removeWidget(self.recent_grid)
            self.recent_grid.deleteLater()
            self.recent_grid = None
        keys = shapes_lib.recent()
        self.recent_label.setVisible(bool(keys))
        if keys:
            self.recent_grid = _grid(keys, self.COLS, shapes_lib.icon, shapes_lib.label, self._pick,
                                     shapes_lib.ICON_SIZE, name_prefix="recent:")
            self.recent_holder.addWidget(self.recent_grid)

    def _pick(self, key: str) -> None:
        self.close()
        shapes_lib.remember(key)
        self._on_pick(key)


class ThumbCategoryMenu(QMenu):
    """A menu with one submenu per category; each submenu is a grid of layout thumbnails (built on first show)."""

    def __init__(self, parent: QWidget, categories: dict, members: Callable[[str], list[str]],
                 label_of: Callable[[str], str], thumb_of: Callable[[str, QSize], QIcon],
                 on_pick: Callable[[str], None], cols: int = 3, name_prefix: str = "") -> None:
        super().__init__(parent)
        self._on_pick = on_pick
        self.submenus: dict[str, QMenu] = {}
        for cat, label in categories.items():
            sub = self.addMenu(label)
            sub.setObjectName(f"cat:{name_prefix}{cat}")
            self.submenus[cat] = sub

            def fill(sub=sub, cat=cat) -> None:
                if sub.actions():
                    return
                keys = members(cat)
                act = QWidgetAction(sub)
                act.setDefaultWidget(_grid(keys, min(cols, max(1, len(keys))), lambda k: thumb_of(k, THUMB),
                                           label_of, self._pick, THUMB, text_under=True, name_prefix=name_prefix))
                sub.addAction(act)

            sub.aboutToShow.connect(fill)

    def build_all(self) -> None:
        for sub in self.submenus.values():
            sub.aboutToShow.emit()

    def _pick(self, key: str) -> None:
        for sub in self.submenus.values():
            sub.close()
        self.close()
        self._on_pick(key)


def smartart_menu(parent: QWidget, on_pick: Callable[[str], None]) -> ThumbCategoryMenu:
    return ThumbCategoryMenu(parent, smartart_lib.CATEGORIES, smartart_lib.by_category, smartart_lib.label,
                             smartart_lib.thumbnail, on_pick, name_prefix="smartart:")


def chart_menu(parent: QWidget, on_pick: Callable[[str], None]) -> ThumbCategoryMenu:
    return ThumbCategoryMenu(parent, chart_lib.CATEGORIES, chart_lib.by_category, chart_lib.label,
                             chart_lib.thumbnail, on_pick, name_prefix="chart:")
