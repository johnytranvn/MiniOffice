"""Left side bar: a rail of buttons and one collapsible panel (navigation, search, sheets, structure, names, comments)."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from openpyxl.utils.cell import range_boundaries
from PySide6.QtCore import QSize, Qt, QTimer
from PySide6.QtWidgets import (QCheckBox, QFrame, QHBoxLayout, QLabel, QLineEdit, QListWidget, QListWidgetItem, QStackedWidget, QToolButton, QTreeWidget,
                               QTreeWidgetItem, QVBoxLayout, QWidget)

from minioffice.i18n import tr
from minioffice.modules.sheet import objects as ob
from minioffice.modules.sheet.dialogs.common import swatch
from minioffice.modules.sheet.resources.icons import icon
from minioffice.modules.sheet.styles import resolve_color, theme_of
from minioffice.modules.sheet.workspace.selection import area_text

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.widget import SheetTab

MAX_RESULTS = 500
ROLE = Qt.ItemDataRole.UserRole


class _Page(QWidget):
    def __init__(self, tab: "SheetTab", title: str) -> None:
        super().__init__()
        self.tab = tab
        self.v = QVBoxLayout(self)
        self.v.setContentsMargins(10, 8, 10, 8)
        self.v.setSpacing(6)
        head = QHBoxLayout()
        lab = QLabel(title)
        lab.setObjectName("PanelTitle")
        head.addWidget(lab, 1)
        close = QToolButton()
        close.setAutoRaise(True)
        close.setIcon(icon("close"))
        close.setIconSize(QSize(13, 13))
        close.setToolTip(tr("Đóng bảng này"))
        close.clicked.connect(lambda: tab.left.show_page(None))
        head.addWidget(close)
        self.v.addLayout(head)

    def buttons(self, *cids: str) -> None:
        row = QHBoxLayout()
        row.setSpacing(2)
        for cid in cids:
            b = QToolButton()
            b.setDefaultAction(self.tab.commands.action(cid))
            b.setIconSize(QSize(18, 18))
            b.setAutoRaise(True)
            row.addWidget(b)
        row.addStretch(1)
        self.v.addLayout(row)

    def refresh(self) -> None:
        """Called when the page is shown and when the workbook changes."""


def _object_items(tab: "SheetTab", ws: Any) -> list[tuple[str, str, Any]]:
    """(icon, text, target) for tables, charts and pictures of a sheet; the target goes to :func:`_open`."""
    out: list[tuple[str, str, Any]] = [("table", f"{t.name}  {t.ref}", ("area", ws, t.ref)) for t in ws.tables.values()]
    for i, ch in enumerate(ws._charts, 1):
        info = ob.chart_info(ch)
        title = info.title if info is not None else ""
        out.append(("c_column", tr("Biểu đồ {n}", n=i) + (f": {title}" if title else ""), ("object", ws, ch)))
    for i, img in enumerate(ws._images, 1):
        spec = ob.spec_of(img)
        out.append(("image" if spec is None else "shapes", tr("Hình ảnh {n}", n=i) if spec is None else ob.label_of_spec(spec), ("object", ws, img)))
    return out


def _open(tab: "SheetTab", target: Any) -> None:
    if not target:
        return
    kind, ws, what = target
    tab.show_sheet(ws)
    if kind == "area":
        c1, r1, c2, r2 = range_boundaries(what)
        tab.ctl.obj.select([])
        tab.sel.select((r1, c1, r2, c2))
    elif kind == "object":
        m = tab.metrics()
        r = ob.rect_of(m, what)
        row, col, _y, _x = m.cell_at(r.x(), r.y())
        tab.sel.select((row, col, row, col))
        tab.ctl.obj.select([what])


class NavigationPage(_Page):
    """What is on the current sheet, and quick jumps."""

    def __init__(self, tab: "SheetTab") -> None:
        super().__init__(tab, tr("Điều hướng"))
        self.go = QLineEdit()
        self.go.setPlaceholderText(tr("Đi tới ô, vùng hoặc tên"))
        self.go.returnPressed.connect(lambda: tab.ctl.fml.goto_text(self.go.text()) or tab.statusMessage.emit(tr("Không hiểu địa chỉ \"{v}\".", v=self.go.text())))
        self.v.addWidget(self.go)
        self.list = QListWidget()
        self.list.itemClicked.connect(lambda i: _open(tab, i.data(ROLE)))
        self.v.addWidget(self.list, 1)

    def refresh(self) -> None:
        self.list.clear()
        ws = self.tab.ws

        def add(ic: str, text: str, target: Any) -> None:
            i = QListWidgetItem(icon(ic), text)
            i.setData(ROLE, target)
            i.setToolTip(text)
            self.list.addItem(i)

        add("up", tr("Đầu trang tính (A1)"), ("area", ws, "A1"))
        last = area_text((ws.max_row, ws.max_column) * 2)
        add("down", tr("Ô cuối có dữ liệu ({v})", v=last), ("area", ws, last))
        for ic, text, target in _object_items(self.tab, ws):
            add(ic, text, target)
        heads = [(c, self.tab.model().display(1, c)) for c in range(1, min(ws.max_column, 60) + 1)]
        for c, text in heads:
            if text:
                add("right", text, ("area", ws, area_text((1, c, 1, c))))


class SearchPage(_Page):
    def __init__(self, tab: "SheetTab") -> None:
        super().__init__(tab, tr("Tìm kiếm"))
        self.edit = QLineEdit()
        self.edit.setPlaceholderText(tr("Tìm trong bảng tính..."))
        self.edit.setClearButtonEnabled(True)
        self.v.addWidget(self.edit)
        self.case, self.all = QCheckBox(tr("Phân biệt hoa thường")), QCheckBox(tr("Mọi trang tính"))
        self.all.setChecked(True)
        self.v.addWidget(self.case)
        self.v.addWidget(self.all)
        self.info = QLabel()
        self.info.setObjectName("Muted")
        self.v.addWidget(self.info)
        self.results = QListWidget()
        self.results.itemClicked.connect(lambda i: _open(tab, i.data(ROLE)))
        self.v.addWidget(self.results, 1)
        self.buttons("home.replace")
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(300)
        self._timer.timeout.connect(self.search)
        self.edit.textChanged.connect(lambda _t: self._timer.start())
        self.edit.returnPressed.connect(self.search)
        self.case.toggled.connect(lambda _c: self.search())
        self.all.toggled.connect(lambda _c: self.search())

    def search(self) -> None:
        self.results.clear()
        text = self.edit.text()
        if not text:
            self.info.clear()
            return
        found = self.tab.ctl.file.matches(text, case=self.case.isChecked(), all_sheets=self.all.isChecked())
        self.info.setText(tr("{n} ô phù hợp", n=len(found)) if found else tr("Không tìm thấy"))
        for ws, r, c in found[:MAX_RESULTS]:
            ref = area_text((r, c, r, c))
            i = QListWidgetItem(f"{ws.title}!{ref}  {self.tab.model_of(ws).display(r, c)[:60]}")
            i.setData(ROLE, ("area", ws, ref))
            self.results.addItem(i)


class SheetsPage(_Page):
    def __init__(self, tab: "SheetTab") -> None:
        super().__init__(tab, tr("Các trang tính"))
        self.list = QListWidget()
        self.list.itemClicked.connect(self._click)
        self.list.itemDoubleClicked.connect(lambda i: tab.ctl.cells.rename_sheet(i.data(ROLE)))
        self.list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.list.customContextMenuRequested.connect(self._menu)
        self.v.addWidget(self.list, 1)
        self.buttons("insert.sheet", "view.hide_sheet", "view.show_sheet", "protect.sheet")

    def refresh(self) -> None:
        self.list.clear()
        theme = theme_of(self.tab.doc.wb)
        for ws in self.tab.doc.wb.worksheets:
            color = resolve_color(ws.sheet_properties.tabColor, theme)
            i = QListWidgetItem(swatch(color.name()[1:], 12) if color else icon("sheets"), ws.title + ("" if ws.sheet_state == "visible" else "  " + tr("(ẩn)")))
            i.setData(ROLE, ws)
            self.list.addItem(i)
            if ws is self.tab.ws:
                self.list.setCurrentItem(i)

    def _click(self, i: QListWidgetItem) -> None:
        ws = i.data(ROLE)
        if ws.sheet_state != "visible":
            self.tab.ctl.cells.unhide_sheet(ws.title)
        else:
            self.tab.show_sheet(ws)

    def _menu(self, pos: Any) -> None:
        i = self.list.itemAt(pos)
        if i is not None:
            self.tab.menus.sheet(self.list.row(i)).exec(self.list.viewport().mapToGlobal(pos))


class StructurePage(_Page):
    """The whole workbook as a tree."""

    def __init__(self, tab: "SheetTab") -> None:
        super().__init__(tab, tr("Cấu trúc sổ tính"))
        self.tree = QTreeWidget()
        self.tree.setHeaderHidden(True)
        self.tree.itemClicked.connect(lambda i, _c: _open(tab, i.data(0, ROLE)))
        self.v.addWidget(self.tree, 1)

    def refresh(self) -> None:
        self.tree.clear()
        root = QTreeWidgetItem([self.tab.display_name().lstrip("● ")])
        root.setIcon(0, icon("structure"))
        self.tree.addTopLevelItem(root)
        for ws in self.tab.doc.wb.worksheets:
            s = QTreeWidgetItem([f"{ws.title}  ({ws.max_row} × {ws.max_column})"])
            s.setIcon(0, icon("sheets"))
            s.setData(0, ROLE, ("area", ws, "A1") if ws.sheet_state == "visible" else None)
            root.addChild(s)
            for ic, text, target in _object_items(self.tab, ws):
                i = QTreeWidgetItem([text])
                i.setIcon(0, icon(ic))
                i.setData(0, ROLE, target)
                s.addChild(i)
        names = self.tab.doc.names()
        if names:
            n = QTreeWidgetItem([tr("Tên đã đặt ({n})", n=len(names))])
            n.setIcon(0, icon("names"))
            for k in sorted(names, key=str.lower):
                n.addChild(QTreeWidgetItem([f"{k}  {names[k]}"]))
            root.addChild(n)
        root.setExpanded(True)
        for i in range(root.childCount()):
            root.child(i).setExpanded(root.childCount() <= 8)


class NamesPage(_Page):
    def __init__(self, tab: "SheetTab") -> None:
        super().__init__(tab, tr("Vùng đã đặt tên"))
        self.list = QListWidget()
        self.list.itemClicked.connect(lambda i: tab.ctl.fml.goto_name(i.data(ROLE)))
        self.v.addWidget(self.list, 1)
        self.buttons("formula.define", "formula.names")

    def refresh(self) -> None:
        self.list.clear()
        names = self.tab.doc.names()
        for k in sorted(names, key=str.lower):
            i = QListWidgetItem(icon("names"), f"{k}\n{names[k]}")
            i.setData(ROLE, k)
            self.list.addItem(i)
        if not names:
            i = QListWidgetItem(tr("Chưa có tên nào. Chọn vùng rồi bấm Đặt tên."))
            i.setFlags(Qt.ItemFlag.NoItemFlags)
            self.list.addItem(i)
            self.list.setWordWrap(True)


class CommentsPage(_Page):
    def __init__(self, tab: "SheetTab") -> None:
        super().__init__(tab, tr("Bình luận"))
        self.list = QListWidget()
        self.list.setWordWrap(True)
        self.list.itemClicked.connect(lambda i: _open(tab, i.data(ROLE)))
        self.list.itemDoubleClicked.connect(lambda _i: tab.ctl.review.edit())
        self.v.addWidget(self.list, 1)
        self.buttons("review.add", "review.edit", "review.reply", "review.delete")

    def refresh(self) -> None:
        self.list.clear()
        for ws in self.tab.doc.wb.worksheets:
            for r, c, com in self.tab.ctl.review.comments(ws):
                ref = area_text((r, c, r, c))
                i = QListWidgetItem(f"{ws.title}!{ref}  {com.author or ''}\n{com.text}")
                i.setData(ROLE, ("area", ws, ref))
                self.list.addItem(i)
        if not self.list.count():
            i = QListWidgetItem(tr("Chưa có bình luận nào."))
            i.setFlags(Qt.ItemFlag.NoItemFlags)
            self.list.addItem(i)


class LeftSidebar(QWidget):
    PAGES = (("nav", "nav", tr("Điều hướng"), NavigationPage), ("search", "find", tr("Tìm kiếm"), SearchPage),
             ("sheets", "sheets", tr("Các trang tính"), SheetsPage), ("structure", "structure", tr("Cấu trúc sổ tính"), StructurePage),
             ("names", "names", tr("Vùng đã đặt tên"), NamesPage), ("comments", "comment", tr("Bình luận"), CommentsPage))

    def __init__(self, tab: "SheetTab") -> None:
        super().__init__()
        self.tab = tab
        self.current: str | None = None
        self.pages: dict[str, _Page] = {}
        self.stale = False
        h = QHBoxLayout(self)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(0)
        rail = QWidget()
        rail.setObjectName("SideRail")
        rail.setFixedWidth(40)
        v = QVBoxLayout(rail)
        v.setContentsMargins(3, 6, 3, 6)
        v.setSpacing(4)
        self.rail: dict[str, QToolButton] = {}
        for key, ic, tip, _cls in self.PAGES:
            b = QToolButton()
            b.setObjectName("SideRailButton")
            b.setIcon(icon(ic))
            b.setIconSize(QSize(20, 20))
            b.setFixedSize(34, 34)
            b.setCheckable(True)
            b.setAutoRaise(True)
            b.setToolTip(tip)
            b.clicked.connect(lambda _c=False, key=key: self.show_page(None if self.current == key else key))
            v.addWidget(b)
            self.rail[key] = b
        v.addStretch(1)
        h.addWidget(rail)
        self.panel = QFrame()
        self.panel.setObjectName("LeftPanel")
        self.panel.setFixedWidth(250)
        pv = QVBoxLayout(self.panel)
        pv.setContentsMargins(0, 0, 0, 0)
        self.stack = QStackedWidget()
        pv.addWidget(self.stack)
        h.addWidget(self.panel)
        self.panel.hide()

    def show_page(self, key: str | None) -> None:
        """Open a page (built on first use); None collapses the panel."""
        self.current = key
        for k, b in self.rail.items():
            b.setChecked(k == key)
        if key is not None:
            if key not in self.pages:
                self.pages[key] = next(cls for k, _i, _t, cls in self.PAGES if k == key)(self.tab)
                self.stack.addWidget(self.pages[key])
            self.stack.setCurrentWidget(self.pages[key])
            self.pages[key].refresh()
            if key == "search":
                self.pages[key].edit.setFocus()
        self.panel.setVisible(key is not None)
        self.tab.sync_view_actions()

    def refresh(self) -> None:
        if self.current is not None:
            self.pages[self.current].refresh()
