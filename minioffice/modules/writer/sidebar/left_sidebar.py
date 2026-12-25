"""Left side bar of MiniWriter: a rail of buttons and one collapsible panel (search, navigation,
headings, comments, pages)."""
from __future__ import annotations

from typing import TYPE_CHECKING

from PySide6.QtCore import QRectF, QSize, Qt, QTimer
from PySide6.QtGui import QColor, QIcon, QImage, QPainter, QPixmap, QTextCursor, QTextDocument
from PySide6.QtWidgets import (
    QCheckBox,
    QLabel,
    QLineEdit,
    QListView,
    QListWidget,
    QListWidgetItem,
    QStackedWidget,
    QToolButton,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from minioffice.i18n import tr
from minioffice.modules.writer import text_tools

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.writer.widget import WriterTab

MAX_RESULTS = 500
MAX_THUMBS = 60


def _title(text: str) -> QLabel:
    lab = QLabel(text)
    lab.setObjectName("PanelTitle")
    return lab


class _Page(QWidget):
    def __init__(self, title: str) -> None:
        super().__init__()
        self.v = QVBoxLayout(self)
        self.v.setContentsMargins(10, 8, 10, 8)
        self.v.setSpacing(6)
        self.v.addWidget(_title(title))

    def refresh(self) -> None:  # called when the page is shown
        pass


class SearchPanel(_Page):
    def __init__(self, tab: "WriterTab") -> None:
        super().__init__(tr("Tìm kiếm"))
        self.tab = tab
        self.edit = QLineEdit()
        self.edit.setPlaceholderText(tr("Tìm trong văn bản..."))
        self.edit.setClearButtonEnabled(True)
        self.edit.returnPressed.connect(self.search)
        self.v.addWidget(self.edit)
        self.case = QCheckBox(tr("Phân biệt hoa/thường"))
        self.case.toggled.connect(lambda _c: self.search())
        self.v.addWidget(self.case)
        self.info = QLabel()
        self.info.setObjectName("Muted")
        self.v.addWidget(self.info)
        self.results = QListWidget()
        self.results.setWordWrap(True)
        self.results.itemClicked.connect(self._go)
        self.v.addWidget(self.results, 1)
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(300)
        self._timer.timeout.connect(self.search)
        self.edit.textChanged.connect(lambda _t: self._timer.start())

    def refresh(self) -> None:
        sel = self.tab.editor.textCursor().selectedText()
        if sel and "\u2029" not in sel and len(sel) < 80:
            self.edit.setText(sel)
        self.edit.setFocus()
        self.edit.selectAll()

    def search(self) -> None:
        self.results.clear()
        needle = self.edit.text()
        if not needle:
            self.info.setText("")
            return
        doc = self.tab.data.qdoc
        flags = QTextDocument.FindFlag.FindCaseSensitively if self.case.isChecked() else QTextDocument.FindFlag(0)
        cur = QTextCursor(doc)
        n = 0
        from minioffice.modules.writer.find_replace import pattern

        what = pattern(doc, needle, self.case.isChecked())
        while n < MAX_RESULTS:
            cur = doc.find(what, cur, flags)
            if cur.isNull():
                break
            n += 1
            block = cur.block().text()
            start = max(0, cur.selectionStart() - cur.block().position() - 30)
            snippet = block[start:start + 90].replace("\ufffc", "").replace("\u2028", " ")
            item = QListWidgetItem(("…" if start else "") + snippet)
            item.setData(Qt.ItemDataRole.UserRole, (cur.selectionStart(), cur.selectionEnd()))
            self.results.addItem(item)
        self.info.setText(tr("{n} kết quả", n=n) if n < MAX_RESULTS else tr("Hơn {n} kết quả", n=MAX_RESULTS))

    def _go(self, item: QListWidgetItem) -> None:
        a, b = item.data(Qt.ItemDataRole.UserRole)
        self.tab.select_range(a, b)


class NavigationPanel(_Page):
    """Map of the document: headings, tables, pictures/objects, links, comments."""

    def __init__(self, tab: "WriterTab") -> None:
        super().__init__(tr("Điều hướng"))
        self.tab = tab
        self.tree = QTreeWidget()
        self.tree.setHeaderHidden(True)
        self.tree.itemClicked.connect(self._go)
        self.v.addWidget(self.tree, 1)

    def refresh(self) -> None:
        tab = self.tab
        doc = tab.data.qdoc
        self.tree.clear()
        groups = {}
        for key, label in (("heading", tr("Tiêu đề")), ("table", tr("Bảng")), ("object", tr("Hình và đối tượng")),
                           ("link", tr("Liên kết")), ("comment", tr("Nhận xét"))):
            groups[key] = QTreeWidgetItem([label])
            self.tree.addTopLevelItem(groups[key])
        for level, text, block in text_tools.headings(doc, 6):
            self._add(groups["heading"], "  " * (level - 1) + text, block.position())
        seen_tables = set()
        block = doc.begin()
        n_tab = 0
        while block.isValid():
            cur = QTextCursor(block)
            table = cur.currentTable()
            if table is not None and id(table) not in seen_tables:
                seen_tables.add(id(table))
                n_tab += 1
                self._add(groups["table"], tr("Bảng {n} ({r} × {c})", n=n_tab, r=table.rows(), c=table.columns()),
                          block.position())
            it = block.begin()
            while not it.atEnd():
                frag = it.fragment()
                cf = frag.charFormat()
                if cf.isImageFormat():
                    name = cf.toImageFormat().name()
                    self._add(groups["object"], tab.describe_object(name), frag.position())
                elif cf.isAnchor() and cf.anchorHref():
                    self._add(groups["link"], f"{frag.text()[:40]} → {cf.anchorHref()[:40]}", frag.position())
                it += 1
            block = block.next()
        for cid, spans in text_tools.comment_spans(doc).items():
            c = tab.data.session.comments.get(cid)
            if c is not None:
                self._add(groups["comment"], f"{c.author}: {c.text[:50]}", spans[0][0])
        for key, g in groups.items():
            g.setText(0, f"{g.text(0)} ({g.childCount()})")
            g.setExpanded(g.childCount() > 0 and key in ("heading", "table", "object"))

    @staticmethod
    def _add(parent: QTreeWidgetItem, text: str, pos: int) -> None:
        item = QTreeWidgetItem([text])
        item.setData(0, Qt.ItemDataRole.UserRole, pos)
        parent.addChild(item)

    def _go(self, item: QTreeWidgetItem) -> None:
        pos = item.data(0, Qt.ItemDataRole.UserRole)
        if pos is not None:
            self.tab.select_range(int(pos), int(pos))


class HeadingsPanel(_Page):
    def __init__(self, tab: "WriterTab", tree: QTreeWidget) -> None:
        super().__init__(tr("Tiêu đề"))
        self.tab = tab
        self.v.addWidget(tree, 1)

    def refresh(self) -> None:
        self.tab.refresh_nav()


class CommentsPage(_Page):
    def __init__(self, tab: "WriterTab") -> None:
        super().__init__("")
        self.v.itemAt(0).widget().hide()
        self.v.setContentsMargins(0, 0, 0, 0)
        from minioffice.modules.writer.chrome import CommentsPanel

        self.panel = CommentsPanel(tab)
        self.v.addWidget(self.panel, 1)

    def refresh(self) -> None:
        self.panel.sync()


class PagesPanel(_Page):
    """Thumbnails of the pages as they will print (first pages only for long documents)."""

    def __init__(self, tab: "WriterTab") -> None:
        super().__init__(tr("Trang"))
        self.tab = tab
        self.list = QListWidget()
        self.list.setViewMode(QListView.ViewMode.IconMode)
        self.list.setFlow(QListView.Flow.TopToBottom)
        self.list.setWrapping(False)
        self.list.setIconSize(QSize(130, 184))
        self.list.setSpacing(6)
        self.list.setMovement(QListView.Movement.Static)
        self.list.itemClicked.connect(self._go)
        self.v.addWidget(self.list, 1)
        self.note = QLabel()
        self.note.setObjectName("Muted")
        self.note.setWordWrap(True)
        self.v.addWidget(self.note)
        self._pages: list[int] = []

    def refresh(self) -> None:
        from minioffice.modules.writer import writer_io
        from minioffice.modules.writer.docx_session import mm_to_px
        from PySide6.QtGui import QAbstractTextDocumentLayout

        page = self.tab.data.session.page
        doc = writer_io.layout_copy(self.tab.data.qdoc, page)
        count = max(1, doc.pageCount())
        _n, self._pages = writer_io.block_pages(self.tab.data.qdoc, page)
        self.list.clear()
        pw, ph = mm_to_px(page.width_mm), mm_to_px(page.height_mm)
        scale = 130 / pw
        bw, bh = page.body_width_px, page.body_height_px
        for i in range(min(count, MAX_THUMBS)):
            img = QImage(int(pw * scale), int(ph * scale), QImage.Format.Format_RGB32)
            img.fill(QColor(page.color or "#FFFFFF"))
            p = QPainter(img)
            p.setRenderHint(QPainter.RenderHint.Antialiasing)
            p.scale(scale, scale)
            p.translate(mm_to_px(page.left_mm), mm_to_px(page.top_mm) - i * bh)
            ctx = QAbstractTextDocumentLayout.PaintContext()
            ctx.clip = QRectF(0, i * bh, bw, bh)
            p.setClipRect(ctx.clip)
            doc.documentLayout().draw(p, ctx)
            p.end()
            item = QListWidgetItem(QIcon(QPixmap.fromImage(img)), str(i + 1))
            item.setData(Qt.ItemDataRole.UserRole, i + 1)
            self.list.addItem(item)
        self.note.setText(tr("Hiển thị {n} trang đầu", n=MAX_THUMBS) if count > MAX_THUMBS else "")

    def _go(self, item: QListWidgetItem) -> None:
        n = item.data(Qt.ItemDataRole.UserRole)
        block = self.tab.data.qdoc.begin()
        i = 0
        while block.isValid():
            if i < len(self._pages) and self._pages[i] >= n:
                self.tab.select_range(block.position(), block.position())
                return
            block = block.next()
            i += 1


class LeftSidebar(QWidget):
    """Rail + panel. ``show_kind(None)`` collapses the panel; the rail always stays."""

    KINDS = ("search", "navigation", "headings", "comments", "pages")

    def __init__(self, tab: "WriterTab", tree: QTreeWidget) -> None:
        super().__init__()
        self.setObjectName("LeftPanel")
        self.tab = tab
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        self.stack = QStackedWidget()
        self.pages = {"search": SearchPanel(tab), "navigation": NavigationPanel(tab),
                      "headings": HeadingsPanel(tab, tree), "comments": CommentsPage(tab), "pages": PagesPanel(tab)}
        for k in self.KINDS:
            self.stack.addWidget(self.pages[k])
        lay.addWidget(self.stack)
        self.setMinimumWidth(220)
        self.current: str | None = None
        self.hide()

    def show_kind(self, kind: str | None) -> None:
        self.current = kind
        self.setVisible(kind is not None)
        if kind is not None:
            self.stack.setCurrentWidget(self.pages[kind])
            self.pages[kind].refresh()

    def refresh(self) -> None:
        if self.current is not None and not self.isHidden():
            self.pages[self.current].refresh()


def rail(tab: "WriterTab") -> tuple[QWidget, dict[str, QToolButton]]:
    from minioffice.modules.writer.chrome import rail_button

    w = QWidget()
    w.setObjectName("SideRail")
    v = QVBoxLayout(w)
    v.setContentsMargins(4, 6, 4, 6)
    v.setSpacing(4)
    buttons = {}
    for kind, icon, tip in (("search", "search", tr("Tìm kiếm")), ("navigation", "nav", tr("Điều hướng")),
                            ("headings", "paragraph", tr("Tiêu đề")), ("comments", "comment", tr("Nhận xét")),
                            ("pages", "page", tr("Trang"))):
        b = rail_button(icon, tip)
        b.clicked.connect(lambda on, k=kind: tab.show_left(k if on else None))
        v.addWidget(b)
        buttons[kind] = b
    v.addStretch(1)
    return w, buttons
