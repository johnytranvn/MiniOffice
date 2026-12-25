"""MiniHub start page: a left rail (Home, Open, Templates, Settings, About) and its pages.

Home has "Create new" cards, recent documents and a drop zone; Open lists every recent
document with search, filter and folder search; Templates builds ready-made documents.
"""
from __future__ import annotations

import time
from pathlib import Path

from PySide6.QtCore import QObject, QRectF, QSize, Qt, QThread, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices, QFont, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QAbstractButton,
    QButtonGroup,
    QComboBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMenu,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QStackedWidget,
    QToolButton,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from minioffice import APP_DISPLAY_NAME, APP_VERSION
from minioffice.core.file_manager import human_size
from minioffice.i18n import tr
from minioffice.services import recent_files
from minioffice.services.search_service import iter_documents
from minioffice.ui.icons import line_icon
from minioffice.ui.legal import legal_html
from minioffice.ui.theme import current_theme

KIND_LABEL = {"writer": tr('Văn bản'), "sheet": tr('Bảng tính'), "slides": tr('Trình chiếu'), "pdf": "PDF", "other": tr('Khác')}
# module -> (badge text, badge colour, light tint used by the thumbnail)
KIND_STYLE = {
    "writer": ("DOCX", "#2B6CB0", "#BFD3EA"),
    "sheet": ("XLSX", "#2F855A", "#C3E3CF"),
    "slides": ("PPTX", "#DD6B20", "#F8D3BC"),
    "pdf": ("PDF", "#C53030", "#F2C4C4"),
}
OPEN_EXTENSIONS = {".docx", ".doc", ".rtf", ".txt", ".html", ".htm", ".md", ".xlsx", ".xlsm", ".xls", ".ods", ".csv",
                   ".pptx", ".ppt", ".odp", ".pdf"}


class _FolderSearch(QObject):
    found = Signal(str)
    finished = Signal(int)

    def __init__(self, root: Path, query: str) -> None:
        super().__init__()
        self.root = root
        self.query = query
        self.cancelled = False

    def run(self) -> None:
        n = 0
        for p in iter_documents(self.root, self.query, cancelled=lambda: self.cancelled):
            self.found.emit(str(p))
            n += 1
        self.finished.emit(n)


def paint_thumbnail(p: QPainter, rect: QRectF, kind: str, accent: str | None = None) -> None:
    """Small picture of a page of each document type (original drawing)."""
    badge, strong, tint = KIND_STYLE[kind]
    tint_c = QColor(accent or tint)
    p.setPen(QPen(QColor("#D9DEE7"), 1))
    p.setBrush(QColor("#FFFFFF"))
    p.drawRoundedRect(rect, 3, 3)
    inner = rect.adjusted(rect.width() * 0.12, rect.height() * 0.12, -rect.width() * 0.12, -rect.height() * 0.1)
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(tint_c)
    if kind == "writer":
        lines = 8
        step = inner.height() / lines
        for i in range(lines):
            w = inner.width() * (0.62 if i in (3, 7) else 1.0)
            p.drawRect(QRectF(inner.left(), inner.top() + i * step, w, step * 0.45))
    elif kind == "sheet":
        cols, rows = 5, 5
        cw, rh = inner.width() / cols, inner.height() / rows
        for r in range(rows):
            for c in range(cols):
                p.drawRect(QRectF(inner.left() + c * cw + 1, inner.top() + r * rh + 1, cw - 2.5, rh - 2.5))
    elif kind == "slides":
        side = inner.width() * 0.2
        for i in range(4):
            p.drawRect(QRectF(inner.left(), inner.top() + i * inner.height() / 4 + 1, side, inner.height() / 4 - 3))
        p.drawRect(QRectF(inner.left() + side + 4, inner.top() + 1, inner.width() - side - 4, inner.height() * 0.8))
    else:
        p.drawRect(QRectF(inner.left(), inner.top(), inner.width() * 0.45, inner.height() * 0.38))
        for i in range(3):
            p.drawRect(QRectF(inner.left() + inner.width() * 0.55, inner.top() + i * inner.height() * 0.13,
                              inner.width() * 0.45, inner.height() * 0.07))
        for i in range(4):
            p.drawRect(QRectF(inner.left(), inner.top() + inner.height() * (0.5 + i * 0.13), inner.width(),
                              inner.height() * 0.07))
    # badge
    f = QFont(p.font())
    f.setBold(True)
    f.setPixelSize(max(9, int(rect.height() * 0.13)))
    p.setFont(f)
    tw = p.fontMetrics().horizontalAdvance(badge) + 10
    th = p.fontMetrics().height() + 2
    br = QRectF(rect.left() - rect.width() * 0.18, rect.top() - th * 0.35, tw, th)
    p.setBrush(QColor(strong))
    p.drawRoundedRect(br, 4, 4)
    p.setPen(QColor("#FFFFFF"))
    p.drawText(br, Qt.AlignmentFlag.AlignCenter, badge)


def writer_preview(data, size: QSize) -> QPixmap:
    """Picture of the top of the first page of a MiniWriter document."""
    from minioffice.modules.writer.docx_session import mm_to_px

    page = data.session.page
    doc = data.qdoc.clone()
    fmt = doc.rootFrame().frameFormat()  # the editor gives its document page margins; the thumbnail adds its own
    for setter in (fmt.setLeftMargin, fmt.setRightMargin, fmt.setTopMargin, fmt.setBottomMargin):
        setter(0)
    doc.rootFrame().setFrameFormat(fmt)
    width = mm_to_px(page.width_mm)
    doc.setTextWidth(width - mm_to_px(page.left_mm) - mm_to_px(page.right_mm))
    height = mm_to_px(page.height_mm)
    scale = size.width() / width
    pix = QPixmap(size * 2)
    pix.setDevicePixelRatio(2.0)
    pix.fill(QColor("#FFFFFF"))
    p = QPainter(pix)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
    p.scale(scale, scale)
    p.translate(mm_to_px(page.left_mm), mm_to_px(page.top_mm))
    doc.drawContents(p, QRectF(0, 0, width, height))
    p.end()
    return pix


class CreateCard(QAbstractButton):
    """A "Create new" card: a page thumbnail with a format badge and a caption."""

    def __init__(self, kind: str, caption: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.kind = kind
        self.setText(caption)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFixedSize(QSize(170, 168))
        self.setAttribute(Qt.WidgetAttribute.WA_Hover)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)

    def paintEvent(self, _e) -> None:
        dark = current_theme() == "dark"
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        hover = self.underMouse() or self.hasFocus()
        bg = QColor("#2A2F3A" if dark else "#F5F6F8")
        if hover:
            bg = QColor("#323846" if dark else "#ECEFF4")
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(bg)
        p.drawRoundedRect(QRectF(self.rect()).adjusted(1, 1, -1, -1), 10, 10)
        page = QRectF(48, 22, 78, 98)
        paint_thumbnail(p, page, self.kind)
        p.setPen(QColor("#E5E7EB" if dark else "#1F2937"))
        f = QFont(self.font())
        f.setPointSizeF(10.5)
        p.setFont(f)
        p.drawText(QRectF(0, 128, self.width(), 28), Qt.AlignmentFlag.AlignCenter, self.text())
        p.end()


class TemplateCard(QAbstractButton):
    def __init__(self, key: str, kind: str, title: str, desc: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.key = key
        self.kind = kind
        self.setText(title)
        self.setToolTip(desc)
        self.desc = desc
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFixedSize(QSize(200, 196))
        self.setAttribute(Qt.WidgetAttribute.WA_Hover)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.preview: QPixmap | None = None

    def paintEvent(self, _e) -> None:
        dark = current_theme() == "dark"
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        hover = self.underMouse() or self.hasFocus()
        p.setPen(QPen(QColor("#2F6FED") if hover else QColor("#3A4050" if dark else "#E1E5EC"), 1))
        p.setBrush(QColor("#2A2F3A" if dark else "#FFFFFF"))
        p.drawRoundedRect(QRectF(self.rect()).adjusted(1, 1, -1, -1), 10, 10)
        page = QRectF(66, 20, 68, 86)
        if self.preview is not None:
            p.setPen(QPen(QColor("#D9DEE7"), 1))
            p.setBrush(QColor("#FFFFFF"))
            p.drawRect(page)
            p.drawPixmap(page.toRect().adjusted(1, 1, 0, 0), self.preview)
            badge, strong, _t = KIND_STYLE[self.kind]
            f = QFont(self.font())
            f.setBold(True)
            f.setPixelSize(11)
            p.setFont(f)
            br = QRectF(page.left() - 12, page.top() - 6, p.fontMetrics().horizontalAdvance(badge) + 10, 16)
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor(strong))
            p.drawRoundedRect(br, 4, 4)
            p.setPen(QColor("#FFFFFF"))
            p.drawText(br, Qt.AlignmentFlag.AlignCenter, badge)
        else:
            paint_thumbnail(p, page, self.kind)
        p.setPen(QColor("#E5E7EB" if dark else "#1F2937"))
        f = QFont(self.font())
        f.setPointSizeF(10)
        f.setBold(True)
        p.setFont(f)
        p.drawText(QRectF(10, 114, self.width() - 20, 22), Qt.AlignmentFlag.AlignCenter, self.text())
        f.setBold(False)
        f.setPointSizeF(8.5)
        p.setFont(f)
        p.setPen(QColor("#9CA3AF" if dark else "#6B7280"))
        p.drawText(QRectF(12, 138, self.width() - 24, 50),
                   Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop | Qt.TextFlag.TextWordWrap, self.desc)
        p.end()


class DropZone(QFrame):
    """Dashed area that accepts dropped files and has an "Open file" button."""

    filesDropped = Signal(list)
    openClicked = Signal()

    def __init__(self, title: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("DropZone")
        self.setAcceptDrops(True)
        self.setProperty("dragging", False)
        v = QVBoxLayout(self)
        v.setContentsMargins(20, 18, 20, 18)
        v.addStretch(1)
        self.title = QLabel(title)
        self.title.setObjectName("DropTitle")
        self.title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        v.addWidget(self.title)
        hint = QLabel(tr("Kéo thả file vào đây hoặc mở một file"))
        hint.setObjectName("Muted")
        hint.setAlignment(Qt.AlignmentFlag.AlignCenter)
        v.addWidget(hint)
        row = QHBoxLayout()
        row.addStretch(1)
        self.button = QPushButton(tr("Mở file"))
        self.button.setObjectName("Primary")
        self.button.setCursor(Qt.CursorShape.PointingHandCursor)
        self.button.setMinimumWidth(110)
        self.button.clicked.connect(self.openClicked.emit)
        row.addWidget(self.button)
        row.addStretch(1)
        v.addSpacing(6)
        v.addLayout(row)
        v.addStretch(1)

    @staticmethod
    def _files(event) -> list[str]:
        md = event.mimeData()
        if not md.hasUrls():
            return []
        return [u.toLocalFile() for u in md.urls() if u.isLocalFile()
                and Path(u.toLocalFile()).suffix.lower() in OPEN_EXTENSIONS]

    def _set_dragging(self, on: bool) -> None:
        self.setProperty("dragging", on)
        self.style().unpolish(self)
        self.style().polish(self)

    def dragEnterEvent(self, event) -> None:
        if self._files(event):
            event.acceptProposedAction()
            self._set_dragging(True)

    def dragLeaveEvent(self, _event) -> None:
        self._set_dragging(False)

    def dropEvent(self, event) -> None:
        self._set_dragging(False)
        files = self._files(event)
        if files:
            event.acceptProposedAction()
            self.filesDropped.emit(files)


class Dashboard(QWidget):
    newRequested = Signal(str)       # module key
    openRequested = Signal(str)      # path ('' = show dialog)
    templateRequested = Signal(str)  # template key
    settingsRequested = Signal()

    PAGES = ("home", "open", "templates", "about")

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("StartPage")
        self._thread: QThread | None = None
        self._search: _FolderSearch | None = None
        root = QHBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)
        root.addWidget(self._build_rail())
        self.pages = QStackedWidget()
        self.pages.setObjectName("StartPages")
        self.pages.addWidget(self._scroll(self._build_home()))
        self.pages.addWidget(self._build_open())
        self.pages.addWidget(self._scroll(self._build_templates()))
        self.pages.addWidget(self._scroll(self._build_about()))
        root.addWidget(self.pages, 1)
        self.show_page("home")

    # ------------------------------------------------------------- rail
    def _build_rail(self) -> QWidget:
        rail = QWidget()
        rail.setObjectName("StartRail")
        rail.setFixedWidth(84)
        v = QVBoxLayout(rail)
        v.setContentsMargins(8, 10, 8, 10)
        v.setSpacing(6)
        self.rail_group = QButtonGroup(self)
        self.rail_buttons: dict[str, QToolButton] = {}
        top = [("home", "home", tr("Trang chủ")), ("open", "folder", tr("Mở")), ("templates", "templates", tr("Mẫu"))]
        bottom = [("settings", "settings", tr("Cài đặt")), ("about", "info", tr("Giới thiệu"))]
        for i, (key, icon, text) in enumerate(top + bottom):
            if i == len(top):
                v.addStretch(1)
            b = QToolButton()
            b.setObjectName("RailButton")
            b.setText(text)
            b.setIcon(line_icon(icon))
            b.setIconSize(QSize(24, 24))
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setFixedSize(QSize(68, 62))
            if key != "settings":
                b.setCheckable(True)
                self.rail_group.addButton(b)
                b.clicked.connect(lambda _=False, k=key: self.show_page(k))
            else:
                b.clicked.connect(self.settingsRequested.emit)
            v.addWidget(b, 0, Qt.AlignmentFlag.AlignHCenter)
            self.rail_buttons[key] = b
        return rail

    def show_page(self, key: str) -> None:
        self.pages.setCurrentIndex(self.PAGES.index(key))
        self.rail_buttons[key].setChecked(True)
        if key in ("home", "open"):
            self.refresh()
        elif key == "about":
            self._fill_about()
        elif key == "templates":
            self._make_previews()

    @staticmethod
    def _scroll(w: QWidget) -> QScrollArea:
        area = QScrollArea()
        area.setWidgetResizable(True)
        area.setFrameShape(QFrame.Shape.NoFrame)
        area.setWidget(w)
        return area

    @staticmethod
    def _page(max_width: int = 1000) -> tuple[QWidget, QVBoxLayout]:
        outer = QWidget()
        outer.setObjectName("StartContent")
        h = QHBoxLayout(outer)
        h.setContentsMargins(24, 24, 24, 24)
        h.addStretch(1)
        inner = QWidget()
        inner.setMaximumWidth(max_width)
        inner.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        h.addWidget(inner, 100)
        h.addStretch(1)
        v = QVBoxLayout(inner)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(10)
        return outer, v

    # ------------------------------------------------------------- home
    def _build_home(self) -> QWidget:
        page, v = self._page()
        title = QLabel(tr("Tạo mới"))
        title.setObjectName("StartTitle")
        v.addWidget(title)
        row = QHBoxLayout()
        row.setSpacing(10)
        self.cards: dict[str, CreateCard] = {}
        for kind, caption, tip in (("writer", tr("Văn bản"), tr("Văn bản mới (MiniWriter)")),
                                   ("sheet", tr("Bảng tính"), tr("Bảng tính mới (MiniSpreadsheet)")),
                                   ("slides", tr("Trình chiếu"), tr("Trình chiếu mới (MiniPresentation)")),
                                   ("pdf", "PDF", tr("PDF trống mới (MiniPDF); mở tệp có sẵn bằng nút Mở"))):
            card = CreateCard(kind, caption)
            card.setToolTip(tip)
            card.clicked.connect(lambda _=False, k=kind: self.newRequested.emit(k))
            row.addWidget(card)
            self.cards[kind] = card
        row.addStretch(1)
        v.addLayout(row)
        v.addSpacing(18)
        head = QHBoxLayout()
        self.recent_title = QLabel(tr("Tài liệu gần đây"))
        self.recent_title.setObjectName("SectionTitle")
        head.addWidget(self.recent_title)
        head.addStretch(1)
        more = QPushButton(tr("Xem tất cả"))
        more.setObjectName("LinkButton")
        more.setCursor(Qt.CursorShape.PointingHandCursor)
        more.clicked.connect(lambda: self.show_page("open"))
        head.addWidget(more)
        self.recent_more = more
        v.addLayout(head)
        self.home_tree = self._make_tree(compact=True)
        self.home_tree.setMinimumHeight(180)
        v.addWidget(self.home_tree)
        self.drop = DropZone(tr("Chưa có tài liệu nào"))
        self.drop.setMinimumHeight(200)
        self.drop.openClicked.connect(lambda: self.openRequested.emit(""))
        self.drop.filesDropped.connect(lambda files: [self.openRequested.emit(f) for f in files])
        v.addWidget(self.drop)
        v.addStretch(1)
        return page

    def _make_tree(self, compact: bool) -> QTreeWidget:
        tree = QTreeWidget()
        tree.setObjectName("RecentList")
        if compact:
            tree.setHeaderLabels([tr('Tên'), tr('Thư mục'), tr('Mở lần cuối')])
            tree.header().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        else:
            tree.setHeaderLabels([tr('Tên'), tr('Loại'), tr('Thư mục'), tr('Mở lần cuối'), tr('Dung lượng')])
            tree.header().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        tree.header().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        tree.setRootIsDecorated(False)
        tree.setIconSize(QSize(18, 22))
        tree.itemActivated.connect(self._activate)
        tree.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        tree.customContextMenuRequested.connect(lambda pos, t=tree: self._menu(t, pos))
        return tree

    # ------------------------------------------------------------- open
    def _build_open(self) -> QWidget:
        page, v = self._page(1200)
        title = QLabel(tr("Mở tài liệu"))
        title.setObjectName("StartTitle")
        v.addWidget(title)
        bar = QHBoxLayout()
        browse = QPushButton(line_icon("folder", "#FFFFFF"), tr('Duyệt tìm file...'))
        browse.setObjectName("Primary")
        browse.clicked.connect(lambda: self.openRequested.emit(""))
        bar.addWidget(browse)
        bar.addStretch(1)
        self.search = QLineEdit()
        self.search.setPlaceholderText(tr('Tìm tài liệu...'))
        self.search.setClearButtonEnabled(True)
        self.search.setMinimumWidth(220)
        self.search.textChanged.connect(self.refresh)
        bar.addWidget(self.search)
        self.kind = QComboBox()
        self.kind.addItem(tr('Tất cả'), "")
        for k in ("writer", "sheet", "slides", "pdf"):
            self.kind.addItem(KIND_LABEL[k], k)
        self.kind.currentIndexChanged.connect(self.refresh)
        bar.addWidget(self.kind)
        self.folder_btn = QPushButton(tr('Tìm trong thư mục...'))
        self.folder_btn.clicked.connect(self._search_folder)
        bar.addWidget(self.folder_btn)
        v.addLayout(bar)
        self.tree = self._make_tree(compact=False)
        v.addWidget(self.tree, 1)
        self.info = QLabel()
        self.info.setObjectName("Muted")
        v.addWidget(self.info)
        return page

    # -------------------------------------------------------- templates
    def _build_templates(self) -> QWidget:
        from minioffice.services.templates import all_templates

        page, v = self._page(1100)
        title = QLabel(tr("Mẫu"))
        title.setObjectName("StartTitle")
        v.addWidget(title)
        sub = QLabel(tr("Mẫu có sẵn trong máy, tạo tài liệu mới chưa lưu để bạn chỉnh sửa."))
        sub.setObjectName("Muted")
        v.addWidget(sub)
        self.template_cards: list[TemplateCard] = []
        for module, heading in (("writer", tr("Văn bản")), ("sheet", tr("Bảng tính")), ("slides", tr("Trình chiếu"))):
            lab = QLabel(heading)
            lab.setObjectName("SectionTitle")
            v.addWidget(lab)
            grid = QGridLayout()
            grid.setHorizontalSpacing(12)
            grid.setVerticalSpacing(12)
            col = 0
            for t in all_templates():
                if t.module != module:
                    continue
                card = TemplateCard(t.key, t.module, t.title, t.description)
                card.clicked.connect(lambda _=False, k=t.key: self.templateRequested.emit(k))
                grid.addWidget(card, col // 4, col % 4)
                self.template_cards.append(card)
                col += 1
            grid.setColumnStretch(4, 1)
            v.addLayout(grid)
        v.addStretch(1)
        return page

    def _make_previews(self) -> None:
        """Render the first page of each document template once, when the page is first shown."""
        from minioffice.services.templates import get_template

        for card in self.template_cards:
            if card.preview is not None or card.kind != "writer":
                continue
            try:
                card.preview = writer_preview(get_template(card.key).build(), QSize(67, 85))
            except Exception:  # noqa: BLE001 - a preview is decoration only
                card.preview = None
            card.update()

    # ------------------------------------------------------------ about
    def _build_about(self) -> QWidget:
        page, v = self._page(760)
        title = QLabel(f"{APP_DISPLAY_NAME} {APP_VERSION}")
        title.setObjectName("StartTitle")
        v.addWidget(title)
        self.about_text = QLabel()
        self.about_text.setWordWrap(True)
        self.about_text.setTextFormat(Qt.TextFormat.RichText)
        self.about_text.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.about_text.setOpenExternalLinks(False)
        v.addWidget(self.about_text)
        v.addStretch(1)
        return page

    def _fill_about(self) -> None:
        from html import escape

        from minioffice.core.paths import app_data_dir
        from minioffice.office_compatibility.conversion_manager import find_libreoffice

        lo = find_libreoffice()
        self.about_text.setText(tr(
            "<p>Bộ ứng dụng văn phòng cá nhân, hoạt động hoàn toàn ngoại tuyến. Tài liệu của bạn không được gửi đi đâu.</p>"
            "<p><b>Thành phần:</b> MiniWriter (văn bản), MiniSpreadsheet (bảng tính), MiniPresentation (trình chiếu), "
            "MiniPDF, Trợ lý AI (tùy chọn, tắt mặc định).</p>"
            "<p><b>Thư viện:</b> Python · PySide6 (Qt) · SQLite · python-docx · openpyxl · python-pptx · PyMuPDF · pypdf · pyHanko</p>"
            "<p><b>LibreOffice:</b> {lo}</p><p><b>Thư mục dữ liệu:</b> {data}</p>"
            "<p>Không liên kết với Microsoft, WPS Office hay ONLYOFFICE. Tương thích định dạng Office ở mức đã "
            "kiểm thử, không phải 100%.</p>",
            lo=escape(str(lo)) if lo else tr("không có (tùy chọn)"), data=escape(str(app_data_dir())))
            + legal_html())

    # ------------------------------------------------------------ data
    def refresh(self, *_args: object) -> None:
        if self._search is not None:
            return
        self.tree.clear()
        items = recent_files.list_recent(self.search.text().strip(), self.kind.currentData() or "")
        for rf in items:
            self.tree.addTopLevelItem(self._item(rf, compact=False))
        self.info.setText(tr('{v} tài liệu', v=len(items)) if items else
                          tr('Chưa có tài liệu gần đây. Hãy tạo mới hoặc mở một tài liệu (có thể kéo thả file vào cửa sổ).'))
        self.home_tree.clear()
        recent = recent_files.list_recent("", "")
        for rf in recent[:8]:
            self.home_tree.addTopLevelItem(self._item(rf, compact=True))
        has = bool(recent)
        self.home_tree.setVisible(has)
        self.recent_title.setVisible(has)
        self.recent_more.setVisible(len(recent) > 8)
        self.drop.title.setText(tr("Mở thêm tài liệu") if has else tr("Chưa có tài liệu nào"))
        self.drop.setMinimumHeight(130 if has else 220)

    @staticmethod
    def _kind_icon(kind: str):
        from PySide6.QtGui import QIcon, QPixmap

        if kind not in KIND_STYLE:
            return QIcon()
        pix = QPixmap(36, 44)
        pix.setDevicePixelRatio(2.0)
        pix.fill(Qt.GlobalColor.transparent)
        p = QPainter(pix)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(KIND_STYLE[kind][1]))
        p.drawRoundedRect(QRectF(1, 1, 16, 20), 2.5, 2.5)
        p.setPen(QPen(QColor("#FFFFFF"), 1.2))
        for y in (7, 10.5, 14):
            p.drawLine(5, int(y), 13, int(y))
        p.end()
        return QIcon(pix)

    def _item(self, rf, compact: bool) -> QTreeWidgetItem:
        when = time.strftime("%d/%m/%Y %H:%M", time.localtime(rf.last_opened))
        name = ("📌 " if rf.pinned else "") + rf.name
        if compact:
            it = QTreeWidgetItem([name, str(Path(rf.path).parent), when])
        else:
            it = QTreeWidgetItem([name, KIND_LABEL.get(rf.kind, rf.kind), str(Path(rf.path).parent), when,
                                  human_size(rf.size)])
        it.setIcon(0, self._kind_icon(rf.kind))
        it.setData(0, Qt.ItemDataRole.UserRole, rf.path)
        it.setData(1, Qt.ItemDataRole.UserRole, rf.pinned)
        if not rf.exists:
            for c in range(it.columnCount()):
                it.setForeground(c, Qt.GlobalColor.gray)
            it.setToolTip(0, tr('File không còn tồn tại'))
        else:
            it.setToolTip(0, rf.path)
        return it

    def _activate(self, item: QTreeWidgetItem) -> None:
        path = item.data(0, Qt.ItemDataRole.UserRole)
        if path:
            self.openRequested.emit(path)

    def _menu(self, tree: QTreeWidget, pos) -> None:
        item = tree.itemAt(pos)
        if item is None:
            return
        path = item.data(0, Qt.ItemDataRole.UserRole)
        pinned = bool(item.data(1, Qt.ItemDataRole.UserRole))
        m = QMenu(self)
        m.addAction(tr('Mở'), lambda: self.openRequested.emit(path))
        m.addAction(tr('Mở thư mục chứa file'), lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(str(Path(path).parent))))
        m.addAction(tr('Bỏ ghim') if pinned else tr('Ghim'), lambda: (recent_files.set_pinned(path, not pinned), self.refresh()))
        m.addAction(tr('Xóa khỏi danh sách'), lambda: (recent_files.remove_recent(path), self.refresh()))
        m.exec(tree.viewport().mapToGlobal(pos))

    # ------------------------------------------------------- folder search
    def _search_folder(self) -> None:
        if self._search is not None:
            self._search.cancelled = True
            return
        folder = QFileDialog.getExistingDirectory(self, tr('Chọn thư mục để tìm tài liệu'), str(Path.home()))
        if not folder:
            return
        self.tree.clear()
        self.info.setText(tr('Đang tìm...'))
        self._thread = QThread(self)
        self._search = _FolderSearch(Path(folder), self.search.text())
        self._search.moveToThread(self._thread)
        self._thread.started.connect(self._search.run)
        self._search.found.connect(self._add_found)
        self._search.finished.connect(self._search_done)
        self._thread.start()

    def _add_found(self, path: str) -> None:
        p = Path(path)
        from minioffice.office_compatibility.format_detector import module_for_extension

        try:
            size = p.stat().st_size
            when = time.strftime("%d/%m/%Y %H:%M", time.localtime(p.stat().st_mtime))
        except OSError:
            size, when = 0, ""
        kind = module_for_extension(p.suffix) or "other"
        it = QTreeWidgetItem([p.name, KIND_LABEL.get(kind, ""), str(p.parent), when, human_size(size)])
        it.setIcon(0, self._kind_icon(kind))
        it.setData(0, Qt.ItemDataRole.UserRole, path)
        self.tree.addTopLevelItem(it)

    def _search_done(self, n: int) -> None:
        if self._thread:
            self._thread.quit()
            self._thread.wait()
        self._thread = None
        self._search = None
        self.info.setText(tr('Tìm thấy {n} tài liệu trong thư mục. Xóa ô tìm kiếm hoặc đổi bộ lọc để quay lại danh sách gần đây.', n=n))

    def shutdown(self) -> None:
        if self._search is not None:
            self._search.cancelled = True
        if self._thread is not None:
            self._thread.quit()
            self._thread.wait(2000)
