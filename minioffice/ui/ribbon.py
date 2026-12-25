"""A light tabbed ribbon (tabs of grouped buttons), drawn with plain Qt widgets."""
from __future__ import annotations

from collections.abc import Callable

from PySide6.QtCore import QEvent, QRectF, QSize, Qt, QTimer, Signal
from PySide6.QtGui import QAction, QColor, QFont, QIcon, QKeySequence, QPainter, QPixmap
from PySide6.QtWidgets import (
    QScrollArea,
    QApplication,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QMenu,
    QSizePolicy,
    QStackedWidget,
    QTabBar,
    QToolButton,
    QVBoxLayout,
    QWidget,
    QStyle,
)

SYMBOL_FONTS = ["Segoe UI Symbol", "Segoe UI", "DejaVu Sans", "Noto Sans Symbols2", "Noto Sans Symbols", "Arial"]
_icon_cache: dict[tuple[str, str, int, bool, bool, bool], QIcon] = {}


def glyph_icon(glyph: str, color: str | None = None, size: int = 32, *, bold: bool = False, italic: bool = False,
               underline: bool = False) -> QIcon:
    """An icon drawn from one or two Unicode characters (no image files, no third-party art)."""
    if color is None:
        color = QApplication.palette().windowText().color().name() if QApplication.instance() else "#1F2937"
        if color.upper() == "#1F2937":
            color = "#20242C"  # slightly stronger than body text so small glyphs do not look greyed out
    key = (glyph, color, size, bold, italic, underline)
    if key in _icon_cache:
        return _icon_cache[key]
    dpr = 2.0
    pix = QPixmap(int(size * dpr), int(size * dpr))
    pix.setDevicePixelRatio(dpr)
    pix.fill(Qt.GlobalColor.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setRenderHint(QPainter.RenderHint.TextAntialiasing)
    f = QFont()
    f.setFamilies(SYMBOL_FONTS)
    f.setPixelSize(int(size * (0.8 if len(glyph) == 1 else 0.58)))
    f.setBold(bold)
    f.setItalic(italic)
    f.setUnderline(underline)
    p.setFont(f)
    p.setPen(QColor(color))
    p.drawText(QRectF(0, 0, size, size), Qt.AlignmentFlag.AlignCenter, glyph)
    p.end()
    icon = QIcon(pix)
    _icon_cache[key] = icon
    return icon


class RibbonGroup(QFrame):
    """A titled group: large buttons (icon above text) and columns of two small buttons."""

    def __init__(self, title: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("RibbonGroup")
        outer = QVBoxLayout(self)
        outer.setContentsMargins(6, 2, 6, 0)
        outer.setSpacing(0)
        self.body = QHBoxLayout()
        self.body.setSpacing(2)
        self.body.setContentsMargins(0, 0, 0, 0)
        outer.addLayout(self.body, 1)
        self.caption = QLabel(title)
        self.caption.setObjectName("RibbonGroupTitle")
        self.caption.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        outer.addWidget(self.caption)
        self._grid: QGridLayout | None = None
        self._row = 0
        self._col = 0

    def _button(self, action: QAction, large: bool, menu: QMenu | None, popup: bool) -> QToolButton:
        b = QToolButton(self)
        b.setDefaultAction(action)
        b.setAutoRaise(True)
        if large:
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
            b.setIconSize(QSize(28, 28))
            b.setMinimumWidth(max(52, b.sizeHint().width()))  # never elide the label ("P...h")
            b.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Expanding)
        else:
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon if action.text() and action.property("show_text")
                                 else Qt.ToolButtonStyle.ToolButtonIconOnly)
            b.setIconSize(QSize(18, 18))
        if menu is not None:
            b.setMenu(menu)
            b.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup if popup
                           else QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        return b

    def large(self, action: QAction, menu: QMenu | None = None, popup: bool = False) -> QToolButton:
        self._grid = None
        b = self._button(action, True, menu, popup)
        self.body.addWidget(b)
        return b

    def small(self, action: QAction, menu: QMenu | None = None, popup: bool = False, text: bool = False) -> QToolButton:
        action.setProperty("show_text", text)
        b = self._button(action, False, menu, popup)
        self._place(b)
        return b

    def widget(self, w: QWidget, span: int = 1) -> QWidget:
        self._place(w, span)
        return w

    def _place(self, w: QWidget, span: int = 1) -> None:
        if self._grid is None:
            self._grid = QGridLayout()
            self._grid.setSpacing(2)
            self._grid.setContentsMargins(0, 0, 0, 0)
            self.body.addLayout(self._grid)
            self._row = self._col = 0
        self._grid.addWidget(w, self._row, self._col, 1, span)
        self._col += span

    def new_row(self) -> None:
        """Small buttons continue on the second row of the current column block."""
        if self._grid is not None:
            self._row += 1
            self._col = 0

    def new_column(self) -> None:
        self._grid = None


class RibbonPage(QWidget):
    def __init__(self, parent: QWidget | None = None, compact: bool = False) -> None:
        super().__init__(parent)
        self.compact = compact
        self.lay = QHBoxLayout(self)
        self.lay.setContentsMargins(4, 4, 4, 2)
        self.lay.setSpacing(0)
        self.lay.addStretch(1)

    def group(self, title: str) -> RibbonGroup:
        g = RibbonGroup(title, self)
        if self.compact:  # no captions: the group name is the tooltip of the group
            g.caption.hide()
            g.setToolTip(title)
        if self.lay.count() > 1:
            sep = QFrame(self)
            sep.setObjectName("RibbonSeparator")
            sep.setFrameShape(QFrame.Shape.VLine)
            self.lay.insertWidget(self.lay.count() - 1, sep)
        self.lay.insertWidget(self.lay.count() - 1, g)
        return g


class _PageScroll(QScrollArea):
    """Holds one ribbon page; as tall as the page plus a thin sideways scroll bar."""

    def sizeHint(self) -> QSize:  # noqa: N802 - Qt API
        w = self.widget()
        h = w.sizeHint().height() if w is not None else 80
        return QSize(200, h + self.horizontalScrollBar().sizeHint().height())

    def minimumSizeHint(self) -> QSize:  # noqa: N802 - Qt API
        return QSize(50, self.sizeHint().height())


class Ribbon(QWidget):
    """Tab bar + stacked pages. Double-click a tab to collapse/expand the ribbon."""

    collapsedChanged = Signal(bool)
    extra_height = 0   # room for the frame and margins of the card when the pages leave no slack

    def __init__(self, parent: QWidget | None = None, compact: bool = False) -> None:
        super().__init__(parent)
        self.setObjectName("Ribbon")
        self.compact = compact
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        top = QHBoxLayout()
        top.setContentsMargins(4, 0, 4, 0)
        top.setSpacing(2)
        self.quick = QHBoxLayout()
        self.quick.setSpacing(0)
        top.addLayout(self.quick)
        sep = QFrame(self)
        sep.setObjectName("RibbonSeparator")
        sep.setFrameShape(QFrame.Shape.VLine)
        sep.setFixedHeight(18)
        top.addWidget(sep)
        self.tabs = QTabBar(self)
        self.tabs.setObjectName("RibbonTabs")
        self.tabs.setDrawBase(False)
        self.tabs.setExpanding(False)
        # The tab bar takes the whole row (tabs stay packed to the left), so contextual tabs that
        # appear later (Table Design/Layout, Shape Format...) are visible at once instead of being
        # pushed behind the scroll arrows; QTabBar does not re-ask the layout when a tab is shown.
        self.tabs.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        top.addWidget(self.tabs, 1)
        lay.addLayout(top)
        self.stack = QStackedWidget(self)
        self.stack.setObjectName("RibbonBody")
        self.stack.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Fixed)
        lay.addWidget(self.stack)
        self.tabs.currentChanged.connect(self._tab_changed)
        self.tabs.tabBarDoubleClicked.connect(lambda _i: self.set_collapsed(not self.collapsed))
        self.collapsed = False
        self._pending: dict[int, Callable] = {}  # page index -> builder, run when the tab is first opened
        self.top = top

    def add_page(self, title: str) -> RibbonPage:
        page = RibbonPage(None, self.compact)
        # A page wider than the window scrolls sideways instead of squeezing its buttons.
        area = _PageScroll(self.stack)
        area.setObjectName("RibbonScroll")
        area.setFrameShape(QFrame.Shape.NoFrame)
        area.setWidgetResizable(True)
        area.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        area.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        area.setWidget(page)
        self.stack.addWidget(area)
        self.tabs.addTab(title)
        return page

    def add_lazy_page(self, title: str, builder: Callable) -> int:
        """Add a tab whose content is built by ``builder(page)`` the first time it is shown."""
        self.add_page(title)
        index = self.tabs.count() - 1
        self._pending[index] = builder
        return index

    def page_at(self, index: int) -> RibbonPage:
        self._build(index)
        return self.stack.widget(index).widget()

    def _build(self, index: int) -> None:
        builder = self._pending.pop(index, None)
        if builder is not None:
            builder(self.stack.widget(index).widget())

    def lock_height(self) -> None:
        """Give every page the height of the tallest built page (plus room for the sideways scroll bar),
        so switching tabs never makes the window jump. Re-run when the theme changes."""
        heights = [self.stack.widget(i).widget().sizeHint().height() for i in range(self.stack.count())
                   if self.is_built(i)]
        if not heights:
            return
        bar = self.style().pixelMetric(QStyle.PixelMetric.PM_ScrollBarExtent)
        self._locked = True
        self.stack.setFixedHeight(max(heights) + bar + self.extra_height)

    def changeEvent(self, e) -> None:  # noqa: N802 - Qt API
        super().changeEvent(e)
        if getattr(self, "_locked", False) and e.type() in (QEvent.Type.StyleChange, QEvent.Type.FontChange):
            QTimer.singleShot(0, self.lock_height)

    def is_built(self, index: int) -> bool:
        return index not in self._pending

    def build_all(self) -> None:
        for index in list(self._pending):
            self._build(index)

    def add_quick(self, action: QAction) -> QToolButton:
        b = QToolButton(self)
        b.setDefaultAction(action)
        b.setAutoRaise(True)
        b.setIconSize(QSize(18, 18))
        self.quick.addWidget(b)
        return b

    def _tab_changed(self, index: int) -> None:
        self._build(index)
        self.stack.setCurrentIndex(index)
        if self.collapsed:
            self.set_collapsed(False)

    def set_collapsed(self, collapsed: bool) -> None:
        self.collapsed = collapsed
        self.stack.setVisible(not collapsed)
        self.collapsedChanged.emit(collapsed)


def literal_amp(text: str) -> str:
    """Show " & " as an ampersand (Qt would read it as a keyboard-mnemonic marker and hide it)."""
    return text.replace(" & ", " && ")


def make_action(parent: QWidget, text: str, slot: Callable | None, glyph: str = "", tip: str = "",
                shortcut: str | QKeySequence | None = None, checkable: bool = False, **icon_kw) -> QAction:
    a = QAction(literal_amp(text), parent)
    if glyph:
        a.setIcon(glyph_icon(glyph, **icon_kw))
    tip = tip or text
    if shortcut:
        seq = QKeySequence(shortcut)
        a.setShortcut(seq)
        a.setShortcutContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
        tip += f" ({seq.toString(QKeySequence.SequenceFormat.NativeText)})"
    a.setToolTip(tip)
    a.setCheckable(checkable)
    if slot is not None:
        if checkable:
            a.triggered.connect(slot)
        else:
            a.triggered.connect(lambda _checked=False: slot())
    parent.addAction(a)
    return a
