"""Left panel: page thumbnails, bookmarks, attached files and comments."""
from __future__ import annotations

from collections import OrderedDict
from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QMimeData, QPoint, QRect, QRectF, QSize, Qt, QTimer
from PySide6.QtGui import QColor, QDrag, QIcon, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (QAbstractItemView, QButtonGroup, QHBoxLayout, QLabel, QListWidget, QListWidgetItem, QStackedWidget, QStyle, QStyledItemDelegate, QToolButton, QTreeWidget,
                               QTreeWidgetItem, QVBoxLayout, QWidget)

from minioffice.core.file_manager import human_size
from minioffice.i18n import tr
from minioffice.modules.pdf import annots, outline
from minioffice.modules.pdf.resources.icons import icon
from minioffice.modules.pdf.workspace.pdf_view import qimage

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.pdf.widget import PdfTab

ACCENT = QColor("#C8434C")
DRAG = "application/x-minioffice-pdf-pages"
KEEP = 400                      # thumbnails kept in memory


def tool(ic: str, tip: str, fn: Any) -> QToolButton:
    b = QToolButton()
    b.setAutoRaise(True)
    b.setIcon(icon(ic))
    b.setIconSize(QSize(16, 16))
    b.setToolTip(tip)
    b.clicked.connect(lambda _c=False: fn())
    return b


class _Delegate(QStyledItemDelegate):
    def __init__(self, view: "Thumbs") -> None:
        super().__init__(view)
        self.view = view

    def sizeHint(self, _opt: Any, index: Any) -> QSize:  # noqa: N802 - Qt API
        w, h = self.view.thumb_size(index.row())
        return QSize(w + 20, h + 30)

    def paint(self, p: QPainter, opt: Any, index: Any) -> None:
        i = index.row()
        w, h = self.view.thumb_size(i)
        r = QRectF(opt.rect.x() + (opt.rect.width() - w) / 2, opt.rect.y() + 6, w, h)
        p.save()
        p.fillRect(r.translated(1.5, 1.5), QColor(0, 0, 0, 50))
        p.fillRect(r, QColor("#FFFFFF"))
        pm = self.view.picture(i)
        if pm is not None:
            p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
            p.drawPixmap(r, pm, QRectF(pm.rect()))
        chosen = bool(opt.state & QStyle.StateFlag.State_Selected)
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.setPen(QPen(ACCENT, 2.4) if chosen else QPen(QColor(128, 128, 128, 110), 1))
        p.drawRect(r.adjusted(-2, -2, 2, 2) if chosen else r)
        text = opt.palette.text().color()
        p.setPen(ACCENT if i == self.view.tab.view.current_page() else text)
        f = p.font()
        f.setBold(i == self.view.tab.view.current_page())
        p.setFont(f)
        p.drawText(QRect(opt.rect.x(), int(r.bottom()) + 3, opt.rect.width(), 18), Qt.AlignmentFlag.AlignCenter, str(i + 1))
        p.restore()


class Thumbs(QListWidget):
    """Small pictures of the pages; drawn when they are seen, one at a time. Pages can be dragged to another place."""

    def __init__(self, tab: "PdfTab") -> None:
        super().__init__()
        self.tab = tab
        self.width_px = 116
        self._pics: OrderedDict[int, QPixmap] = OrderedDict()
        self._todo: list[int] = []
        self._drop = -1
        self._press: QPoint | None = None
        self.setItemDelegate(_Delegate(self))
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.verticalScrollBar().setSingleStep(24)
        self.setAcceptDrops(True)
        self.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.customContextMenuRequested.connect(self._menu)
        self.itemSelectionChanged.connect(tab.pages_chosen)
        self.currentRowChanged.connect(lambda r: tab.view.go_to(r) if r >= 0 else None)
        self.itemClicked.connect(lambda it: tab.view.go_to(self.row(it)))
        self._timer = QTimer(self)
        self._timer.setInterval(0)
        self._timer.timeout.connect(self._draw_next)

    def thumb_size(self, i: int) -> tuple[int, int]:
        sizes = self.tab.view._sizes
        if i >= len(sizes):
            return self.width_px, self.width_px
        w, h = sizes[i]
        k = min(self.width_px / w, self.width_px * 1.5 / h)
        return max(8, round(w * k)), max(8, round(h * k))

    # -------------------------------------------------------- pictures
    def picture(self, i: int) -> QPixmap | None:
        pm = self._pics.get(i)
        if pm is None:
            if i not in self._todo:
                self._todo.append(i)
            if not self._timer.isActive():
                self._timer.start()
        else:
            self._pics.move_to_end(i)
        return pm

    def draw(self, i: int) -> QPixmap:
        w, _h = self.thumb_size(i)
        dpr = self.devicePixelRatioF()
        try:
            pm = QPixmap.fromImage(qimage(self.tab.pdf.render(i, w * dpr / self.tab.view._sizes[i][0])))
        except Exception:  # noqa: BLE001 - damaged page: an empty sheet
            pm = QPixmap(8, 8)
            pm.fill(QColor("#F6E3E3"))
        self._pics[i] = pm
        while len(self._pics) > KEEP:
            self._pics.popitem(last=False)
        return pm

    def _draw_next(self) -> None:
        if self.tab.view._timer.isActive():         # the pages themselves come first
            return
        while self._todo:
            i = self._todo.pop()
            it = self.item(i)
            if it is None or i in self._pics or not self.visualItemRect(it).intersects(self.viewport().rect()):
                continue
            self.draw(i)
            self.viewport().update()
            return
        self._timer.stop()

    def reload(self, pages: list[int] | None = None) -> None:
        n = self.tab.pdf.page_count
        if pages is None:
            self._pics.clear()
            row = min(max(0, self.tab.view.current_page()), n - 1)
            self.blockSignals(True)
            while self.count() < n:
                self.addItem("")
            while self.count() > n:
                self.takeItem(self.count() - 1)
            self.setCurrentRow(row)
            self.blockSignals(False)
            self.scheduleDelayedItemsLayout()
        else:
            for i in pages:
                self._pics.pop(i, None)
        self.viewport().update()

    def stop(self) -> None:
        self._timer.stop()
        self._todo.clear()

    # ------------------------------------------------------- selection
    def rows(self) -> list[int]:
        return sorted(x.row() for x in self.selectedIndexes())

    def choose(self, rows: list[int]) -> None:
        self.blockSignals(True)
        self.clearSelection()
        for r in rows:
            if 0 <= r < self.count():
                self.item(r).setSelected(True)
        self.blockSignals(False)
        if rows and rows[0] < self.count():
            self.scrollToItem(self.item(rows[0]))
        self.viewport().update()

    def show_current(self, i: int) -> None:
        """The view moved on to page *i*: follow, but keep a selection of several pages."""
        if len(self.rows()) <= 1:
            self.blockSignals(True)
            self.setCurrentRow(i)
            self.blockSignals(False)
            self.scrollToItem(self.item(i))
        self.viewport().update()

    def _menu(self, pos: QPoint) -> None:
        if self.itemAt(pos) is not None:
            self.tab.menus.thumbnail().exec(self.viewport().mapToGlobal(pos))

    def keyPressEvent(self, e: Any) -> None:  # noqa: N802
        if e.key() == Qt.Key.Key_Delete:
            self.tab.commands.action("pages.delete").trigger()
        else:
            super().keyPressEvent(e)

    # ------------------------------------------------------ drag, drop
    def startDrag(self, _actions: Any) -> None:  # noqa: N802
        rows = self.rows()
        if not rows or self.tab.read_only:
            return
        d = QDrag(self)
        data = QMimeData()
        data.setData(DRAG, ",".join(map(str, rows)).encode())
        d.setMimeData(data)
        d.setPixmap(self.picture(rows[0]) or self.draw(rows[0]))
        d.exec(Qt.DropAction.MoveAction)

    def mouseMoveEvent(self, e: Any) -> None:  # noqa: N802
        if e.buttons() & Qt.MouseButton.LeftButton and self._press is not None and (e.position().toPoint() - self._press).manhattanLength() > 12:
            self._press = None
            self.startDrag(None)
            return
        if not e.buttons():
            super().mouseMoveEvent(e)

    def mousePressEvent(self, e: Any) -> None:  # noqa: N802
        it = self.itemAt(e.position().toPoint())
        self._press = e.position().toPoint() if it is not None and e.button() == Qt.MouseButton.LeftButton else None
        if it is not None and it.isSelected() and not e.modifiers() and len(self.rows()) > 1:
            return                     # may become a drag of all chosen pages; otherwise see the release
        super().mousePressEvent(e)

    def mouseReleaseEvent(self, e: Any) -> None:  # noqa: N802
        it = self.itemAt(e.position().toPoint())
        if self._press is not None and it is not None and not e.modifiers() and len(self.rows()) > 1 and e.button() == Qt.MouseButton.LeftButton:
            self.setCurrentRow(self.row(it))
        self._press = None
        super().mouseReleaseEvent(e)

    def _gap(self, y: float) -> int:
        for i in range(self.count()):
            r = self.visualItemRect(self.item(i))
            if y < r.center().y():
                return i
        return self.count()

    def dragEnterEvent(self, e: Any) -> None:  # noqa: N802
        if e.mimeData().hasFormat(DRAG) and e.source() is self:
            e.acceptProposedAction()
        else:
            e.ignore()

    def dragMoveEvent(self, e: Any) -> None:  # noqa: N802
        self._drop = self._gap(e.position().y())
        y = e.position().y()
        bar = self.verticalScrollBar()
        if y < 24 or y > self.viewport().height() - 24:
            bar.setValue(bar.value() + (-18 if y < 24 else 18))
        self.viewport().update()
        e.acceptProposedAction()

    def dragLeaveEvent(self, _e: Any) -> None:  # noqa: N802
        self._drop = -1
        self.viewport().update()

    def dropEvent(self, e: Any) -> None:  # noqa: N802
        to, self._drop = self._gap(e.position().y()), -1
        rows = [int(x) for x in bytes(e.mimeData().data(DRAG)).decode().split(",")]
        e.setDropAction(Qt.DropAction.IgnoreAction)
        e.accept()
        QTimer.singleShot(0, lambda: self.tab.ctl.page.move(rows, to))

    def paintEvent(self, e: Any) -> None:  # noqa: N802
        super().paintEvent(e)
        if self._drop >= 0:
            p = QPainter(self.viewport())
            r = self.visualItemRect(self.item(min(self._drop, self.count() - 1)))
            y = r.top() + 1 if self._drop < self.count() else r.bottom() - 1
            p.fillRect(QRect(8, y, self.viewport().width() - 16, 3), ACCENT)
            p.end()


class _Page(QWidget):
    title = ""

    def __init__(self, tab: "PdfTab") -> None:
        super().__init__()
        self.tab = tab
        self.v = QVBoxLayout(self)
        self.v.setContentsMargins(6, 6, 6, 4)
        self.v.setSpacing(4)
        lab = QLabel(self.title)
        lab.setObjectName("PanelTitle")
        self.v.addWidget(lab)
        self.build()

    def bar(self, *tools: QWidget) -> None:
        h = QHBoxLayout()
        h.setSpacing(1)
        for t in tools:
            h.addWidget(t)
        h.addStretch(1)
        self.v.addLayout(h)

    def build(self) -> None:
        raise NotImplementedError

    def sync(self) -> None:
        """The document changed."""


class ThumbPage(_Page):
    title = tr("Trang##pages")

    def build(self) -> None:
        a = self.tab.commands.action
        tools = []
        for cid in ("pages.insert_blank", "pages.duplicate", "pages.delete", "pages.rotate_right", "pages.up", "pages.down"):
            b = QToolButton()
            b.setDefaultAction(a(cid))
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
            b.setIconSize(QSize(16, 16))
            b.setAutoRaise(True)
            tools.append(b)
        self.bar(*tools)
        self.list = Thumbs(self.tab)
        self.v.addWidget(self.list, 1)


class MarkPage(_Page):
    title = tr("Dấu trang")

    def build(self) -> None:
        self.busy = False
        b = QToolButton()
        b.setDefaultAction(self.tab.commands.action("view.add_bookmark"))
        b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
        b.setIconSize(QSize(16, 16))
        b.setAutoRaise(True)
        self.bar(b, tool("v_edittext", tr("Đổi tên"), self.rename), tool("prev", tr("Lên một cấp"), lambda: self.shift(-1)), tool("next", tr("Xuống một cấp"), lambda: self.shift(1)),
                 tool("trash", tr("Xóa dấu trang"), self.delete))
        self.tree = QTreeWidget()
        self.tree.setHeaderHidden(True)
        self.tree.setEditTriggers(QAbstractItemView.EditTrigger.EditKeyPressed)
        self.tree.itemClicked.connect(lambda it, _c: self.go(it))
        self.tree.itemChanged.connect(self._changed)
        self.v.addWidget(self.tree, 1)
        self.none = QLabel(tr("Chưa có dấu trang. Nhấn Ctrl+B để đánh dấu chỗ đang xem."))
        self.none.setWordWrap(True)
        self.none.setObjectName("Muted")
        self.v.addWidget(self.none)
        self.items: list[QTreeWidgetItem] = []

    def sync(self) -> None:
        self.busy = True
        keep = self.row()
        self.tree.clear()
        self.items, chain = [], []
        self.marks = outline.marks(self.tab.pdf.doc)
        for m in self.marks:
            it = QTreeWidgetItem([m.title])
            it.setToolTip(0, tr("{title} (trang {n})", title=m.title, n=m.page) if m.page > 0 else m.title)
            it.setFlags(it.flags() | Qt.ItemFlag.ItemIsEditable)
            chain = chain[:m.level - 1]
            chain[-1].addChild(it) if chain else self.tree.addTopLevelItem(it)
            chain.append(it)
            self.items.append(it)
        if len(self.items) < 200:
            self.tree.expandAll()
        self.none.setVisible(not self.items)
        if 0 <= keep < len(self.items):
            self.tree.setCurrentItem(self.items[keep])
        self.busy = False

    def row(self) -> int:
        it = self.tree.currentItem()
        return next((k for k, x in enumerate(self.items) if x is it), -1) if it is not None else -1

    def go(self, it: QTreeWidgetItem) -> None:
        import pymupdf

        k = next((k for k, x in enumerate(self.items) if x is it), -1)
        m = self.marks[k] if k >= 0 else None
        if m is not None and m.page > 0:
            to = m.more.get("to")
            self.tab.view.go_to(m.page - 1, to if isinstance(to, pymupdf.Point) and to.y > 60 else None)
        elif m is not None and m.more.get("uri"):
            self.tab.ctl.view.open_url(m.more["uri"])

    def _changed(self, it: QTreeWidgetItem, _c: int) -> None:
        if not self.busy:
            k = next((k for k, x in enumerate(self.items) if x is it), -1)
            QTimer.singleShot(0, lambda: self._rename(k, it.text(0).strip()) if k >= 0 else None)

    def _rename(self, k: int, title: str) -> None:
        if not title or not self._do(tr("Đổi tên dấu trang"), lambda: outline.rename(self.tab.pdf.doc, k, title)):
            self.sync()

    def _do(self, text: str, fn: Any) -> bool:
        return self.tab.ctl.view.do(text, fn, [], "annotate")

    def rename(self) -> None:
        if self.row() >= 0 and self.tab.may_change("annotate"):
            self.tree.editItem(self.tree.currentItem(), 0)

    def shift(self, d: int) -> None:
        k = self.row()
        if k >= 0:
            self._do(tr("Đổi cấp dấu trang"), lambda: outline.shift(self.tab.pdf.doc, k, d))

    def delete(self) -> None:
        k = self.row()
        if k >= 0:
            self._do(tr("Xóa dấu trang"), lambda: outline.delete(self.tab.pdf.doc, k))


class FilePage(_Page):
    title = tr("Tệp đính kèm")

    def build(self) -> None:
        f = self.tab.ctl.file
        self.bar(tool("plus", tr("Đính kèm tệp..."), f.attach), tool("save", tr("Lưu tệp ra ngoài..."), lambda: self.key() and f.save_attachment(self.key())),
                 tool("trash", tr("Xóa tệp đính kèm"), lambda: self.key() and f.detach(self.key())))
        self.list = QListWidget()
        self.list.itemDoubleClicked.connect(lambda it: f.save_attachment(it.data(Qt.ItemDataRole.UserRole)))
        self.v.addWidget(self.list, 1)
        self.none = QLabel(tr("Tài liệu không có tệp đính kèm."))
        self.none.setWordWrap(True)
        self.none.setObjectName("Muted")
        self.v.addWidget(self.none)

    def key(self) -> str:
        it = self.list.currentItem()
        return it.data(Qt.ItemDataRole.UserRole) if it is not None else ""

    def sync(self) -> None:
        self.list.clear()
        for x in outline.files(self.tab.pdf.doc):
            it = QListWidgetItem(f"{x['name']}\n{human_size(x['size'])}")
            it.setToolTip(x["desc"] or x["name"])
            it.setData(Qt.ItemDataRole.UserRole, x["key"])
            self.list.addItem(it)
        self.none.setVisible(not self.list.count())


class CommentPage(_Page):
    title = tr("Nhận xét")

    def build(self) -> None:
        a = self.tab.ctl.annot
        self.bar(tool("prev", tr("Chú thích trước"), lambda: a.jump(-1)), tool("next", tr("Chú thích sau"), lambda: a.jump(1)), tool("creply", tr("Trả lời"), a.reply),
                 tool("cdelete", tr("Xóa chú thích"), a.delete), tool("txt", tr("Xuất nhận xét"), a.export))
        self.list = QListWidget()
        self.list.setWordWrap(True)
        self.list.setSpacing(3)
        self.list.itemClicked.connect(self._show)
        self.list.itemDoubleClicked.connect(self._open)
        self.v.addWidget(self.list, 1)
        self.none = QLabel(tr("Chưa có nhận xét nào."))
        self.none.setWordWrap(True)
        self.none.setObjectName("Muted")
        self.v.addWidget(self.none)
        self.infos: list[annots.Info] = []

    def sync(self) -> None:
        every = annots.every(self.tab.pdf.doc)
        self.infos = []
        for x in every:                 # replies stand below what they answer
            if not x.reply_to:
                self.infos += [x, *(r for r in every if r.reply_to == x.xref)]
        self.list.clear()
        for x in self.infos:
            head = ("    ↳ " if x.reply_to else "") + (tr("{name}, trang {n}", name=x.name, n=x.page + 1) if not x.reply_to else tr("Trả lời"))
            who = " · ".join(t for t in (x.author, x.when) if t)
            self.list.addItem("\n".join(t for t in (head, who, x.text[:200]) if t))
        self.none.setVisible(not self.infos)

    def _show(self, it: QListWidgetItem) -> None:
        x = self.infos[self.list.row(it)]
        if x.reply_to:
            x = next((p for p in self.infos if p.xref == x.reply_to), x)
        self.tab.ctl.annot.show(x)

    def _open(self, it: QListWidgetItem) -> None:
        x = self.infos[self.list.row(it)]
        self.tab.ctl.annot.open(x.page, x)


PAGES = {"thumbs": (ThumbPage, "p_grid", tr("Ảnh nhỏ của trang")), "bookmarks": (MarkPage, "p_flag", tr("Dấu trang")), "files": (FilePage, "v_clip", tr("Tệp đính kèm")),
         "comments": (CommentPage, "comment", tr("Nhận xét"))}


class NavPanel(QWidget):
    def __init__(self, tab: "PdfTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("SheetProperties")
        self.setMinimumWidth(200)
        self.setMaximumWidth(420)
        h = QHBoxLayout(self)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(0)
        rail = QVBoxLayout()
        rail.setContentsMargins(2, 6, 2, 6)
        rail.setSpacing(2)
        self.group = QButtonGroup(self)
        self.buttons: dict[str, QToolButton] = {}
        self.stack = QStackedWidget()
        self.pages: dict[str, _Page] = {}
        self.stale: set[str] = set()
        self.current = "thumbs"
        for key, (cls, ic, tip) in PAGES.items():
            b = tool(ic, tip, lambda key=key: self.show_page(key))
            b.setCheckable(True)
            b.setIconSize(QSize(18, 18))
            self.group.addButton(b)
            self.buttons[key] = b
            rail.addWidget(b)
            self.pages[key] = cls(tab)
            self.stack.addWidget(self.pages[key])
        rail.addStretch(1)
        h.addLayout(rail)
        h.addWidget(self.stack, 1)
        self.thumbs: Thumbs = self.pages["thumbs"].list
        self.reload()
        self.show_page("thumbs")

    def show_page(self, key: str) -> None:
        self.current = key
        self.buttons[key].setChecked(True)
        self.stack.setCurrentWidget(self.pages[key])
        self._fill()

    def _fill(self) -> None:
        if self.current in self.stale:
            self.stale.discard(self.current)
            self.pages[self.current].sync()

    def reload(self, pages: list[int] | None = None) -> None:
        """The document changed. Lists that are not shown are read again when they are opened."""
        self.thumbs.reload(pages)
        self.stale = {"bookmarks", "files", "comments"}
        self._fill()

    def select_pages(self, rows: list[int]) -> None:
        self.thumbs.choose(rows)
        self.tab.pages_chosen()

    def thumb(self, i: int, draw: bool = True) -> QIcon:
        pm = self.thumbs._pics.get(i) or (self.thumbs.draw(i) if draw else None)
        if pm is None:
            pm = QPixmap(80, 110)
            pm.fill(QColor("#FFFFFF"))
        return QIcon(pm)
