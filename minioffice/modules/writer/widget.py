"""MiniWriter: word processor tab with a tabbed ribbon."""
from __future__ import annotations

import re
from pathlib import Path

from lxml import etree

from PySide6.QtCore import QDate, QPointF, Qt, QTimer, QUrl
from PySide6.QtGui import (
    QAction,
    QKeySequence,
    QBrush,
    QColor,
    QFont,
    QImage,
    QTextBlockFormat,
    QTextCharFormat,
    QTextCursor,
    QTextDocument,
    QTextFormat,
    QTextFrameFormat,
    QTextImageFormat,
    QTextLength,
    QTextListFormat,
    QTextOption,
    QTextTableFormat,
)
from PySide6.QtPrintSupport import QPrintDialog, QPrinter
from PySide6.QtWidgets import (
    QApplication,
    QColorDialog,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QGridLayout,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QMenu,
    QMessageBox,
    QSlider,
    QSpinBox,
    QSplitter,
    QFrame,
    QTextEdit,
    QToolButton,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from minioffice.i18n import tr
from minioffice.modules.writer.columns import user_table
from minioffice.modules.writer.layout_ui import LayoutUIMixin
from minioffice.modules.writer.picture_ui import PictureUIMixin
from minioffice.modules.writer import text_tools, writer_io
from minioffice.modules.writer import chrome as wc
from minioffice.modules.writer import dialogs as wd
from minioffice.modules.writer import insert_objects as iobj
from minioffice.modules.writer import tables as wtables
from minioffice.modules.writer.docx_session import (
    NEW_IMG_PREFIX,
    PROP_COMMENT,
    Comment,
    PAPER_SIZES_MM,
    PROP_HR,
    PROP_STYLE,
    ImageEntry,
    mm_to_px,
)
from minioffice.modules.writer.commands import CommandManager, Status
from minioffice.modules.writer.find_replace import FindReplaceDialog
from minioffice.modules.writer.objects_layer import ObjectLayer
from minioffice.modules.writer.shape_ui import ShapeUIMixin
from minioffice.modules.writer.table_ui import TableUIMixin
from minioffice.modules.writer.header.header_bar import HeaderBar
from minioffice.modules.writer.ribbon.ribbon_bar import build_ribbon
from minioffice.modules.writer.sidebar.left_sidebar import LeftSidebar
from minioffice.modules.writer.sidebar.left_sidebar import rail as left_rail
from minioffice.office_compatibility.document_importer import ImportedDocument
from minioffice.office_compatibility.format_detector import DocFormat
from minioffice.ui.document_tab import DocumentTab
from minioffice.ui.icons import line_icon
from minioffice.ui.ribbon import Ribbon, literal_amp

from minioffice.modules.writer.constants import EYE_CARE, FONT_SIZES


def _swatch(color: str):
    from PySide6.QtGui import QIcon, QPixmap

    pix = QPixmap(16, 16)
    pix.fill(QColor(color))
    return QIcon(pix)


SIDE_MARGIN = 4.0  # left/right frame margin of the editor's document (96-DPI px)


class PageOverlay(QWidget):
    """Drawn over the editor: grey gaps between pages, margin corner marks and the optional grid.
    Display only - never printed or saved."""

    GAP = 14

    def __init__(self, editor: "WriterEdit") -> None:
        super().__init__(editor)
        self.editor = editor
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        self.setAttribute(Qt.WidgetAttribute.WA_NoSystemBackground)

    def _paint_header_footer(self, p, tab, k: int, count: int, top: float, left: float, g: dict, font,
                             editing: bool) -> None:
        """Header and footer of page *k* (greyed, like other editors) or the editing frame when it is open."""
        from PySide6.QtCore import QRectF
        from PySide6.QtGui import QPen

        from minioffice.modules.writer import writer_io

        page = tab.data.session.page
        z = g["z"]
        p.save()
        p.translate(left, top)
        p.scale(z, z)
        head, foot = writer_io.header_footer_rects(page, 0, page.body_width_px)
        if editing or getattr(tab, "hf_page", None) is not None:
            pen = QPen(QColor("#7A9CCF"), 1 / z, Qt.PenStyle.DashLine)
            p.setPen(pen)
            p.drawLine(QRectF(head).bottomLeft() + QPointF(-40, 2), QRectF(head).bottomRight() + QPointF(40, 2))
            p.drawLine(QRectF(foot).topLeft() + QPointF(-40, -2), QRectF(foot).topRight() + QPointF(40, -2))
            if editing:
                lab = QFont(font)
                lab.setPixelSize(max(6, round(font.pixelSize() / z * 0.85)))
                p.setFont(lab)
                for rect, text in ((QRectF(head.left() - 40, head.bottom() + 4, 120, 16), tr("Đầu trang")),
                                   (QRectF(foot.left() - 40, foot.top() - 20, 120, 16), tr("Chân trang"))):
                    p.fillRect(rect, QColor("#E8EEF8"))
                    p.setPen(QColor("#4A5D80"))
                    p.drawText(rect, Qt.AlignmentFlag.AlignCenter, text)
                p.restore()
                return  # the editors show the text being edited
        f = QFont(font)
        f.setPixelSize(max(6, round(font.pixelSize() / z)))
        p.setFont(f)
        p.setPen(QColor("#8A929E") if getattr(tab, "hf_page", None) is None else QColor("#B0B6BF"))
        writer_io.draw_header_footer(p, page, k, count, 0, page.body_width_px,
                                     {"title": tab.data.qdoc.metaInformation(QTextDocument.MetaInformation.DocumentTitle)})
        p.restore()

    def paintEvent(self, _e) -> None:  # noqa: N802 - Qt API
        from PySide6.QtCore import QRectF
        from PySide6.QtGui import QPainter, QPen

        tab = self.editor.tab
        doc = self.editor.document()
        ph = doc.pageSize().height()
        vp = self.editor.viewport().geometry()
        scroll = self.editor.verticalScrollBar().value()
        p = QPainter(self)
        fw = self.editor.frameWidth()
        right = self.width() - fw
        if self.editor.verticalScrollBar().isVisible():
            right -= self.editor.verticalScrollBar().width()
        if getattr(tab, "gridlines", False):
            step = 96 / 2.54 / 2 * tab.zoom  # 5 mm
            p.setPen(QPen(QColor(80, 140, 220, 45), 1))
            x = vp.left() + step
            while x < vp.right():
                p.drawLine(int(x), vp.top(), int(x), vp.bottom())
                x += step
            y = vp.top() + step - (scroll % step)
            while y < vp.bottom():
                p.drawLine(vp.left(), int(y), vp.right(), int(y))
                y += step
        if ph > 0 and not tab.web_layout:
            g = tab.page_geometry()
            first = int(scroll // ph)
            last = int((scroll + vp.height()) // ph) + 1
            gap = self.GAP
            bg = QColor(self.palette().window().color())
            mark = QPen(QColor("#B4BCC8"), 1)
            count = max(1, self.editor.document().pageCount())
            hf_font = QFont(doc.defaultFont())
            hf_font.setPixelSize(max(6, round((doc.defaultFont().pointSizeF() - 1) * 96 / 72 * g["z"])))
            editing = getattr(tab, "hf_page", None)
            for k in range(first, min(last, count - 1) + 1):
                top = vp.top() + k * ph - scroll
                body_top, body_bottom = top + g["top"], top + ph - g["bottom"]
                p.setPen(mark)
                for yy, sign in ((body_top, 1), (body_bottom, -1)):
                    for xx, sx in ((vp.left(), -1), (vp.right(), 1)):
                        p.drawLine(int(xx), int(yy), int(xx + sx * 10), int(yy))
                        p.drawLine(int(xx), int(yy), int(xx), int(yy - sign * 10))
                self._paint_header_footer(p, tab, k, count, top, vp.left() + g["left"], g, hf_font,
                                          editing == k)
                if k == 0:
                    continue
                band = QRectF(fw, top - gap / 2, right - fw, gap)
                if band.bottom() < vp.top() or band.top() > vp.bottom():
                    continue
                p.fillRect(band, bg)
                p.setPen(QPen(QColor("#C8CFDA"), 1))
                p.drawLine(band.topLeft(), band.topRight())
                p.drawLine(band.bottomLeft(), band.bottomRight())
        if ph > 0 and not tab.web_layout and hasattr(tab, "line_number_marks"):
            items = tab.line_number_marks()
            if items:
                from minioffice.modules.writer import line_numbers as lnum

                ln_font = QFont(doc.defaultFont())
                ln_font.setPixelSize(max(6, round(doc.defaultFont().pointSizeF() * 96 / 72 * tab.zoom)))
                vis = [m for m in items if scroll - 50 <= m[2] <= scroll + vp.height() + 50]
                lnum.draw(p, vis, ln_font, vp.left(), vp.top() - scroll)
        layer = getattr(tab, "layer", None)
        if layer is not None and (layer.floats or layer.sel or layer.inline_sel or layer.crop
                                  or user_table(self.editor.textCursor()) is not None
                                  or getattr(tab, "table_gridlines", False)):
            from PySide6.QtGui import QRegion

            off = QPointF(vp.topLeft())
            if any(f.behind for f in layer.floats):
                # objects behind the text are drawn by the editor; their parts in the page margins here
                p.save()
                p.setClipRegion(QRegion(self.rect()).subtracted(QRegion(vp)))
                layer.paint_floats(p, True, off)
                p.restore()
            p.setClipRect(QRectF(fw, fw, right - fw, self.height() - 2 * fw))
            layer.paint_overlay(p, off)
        p.end()


class WriterEdit(QTextEdit):
    def __init__(self, tab: "WriterTab") -> None:
        super().__init__()
        self.tab = tab
        self.setAcceptRichText(True)
        self.setLineWrapMode(QTextEdit.LineWrapMode.WidgetWidth)
        self.setTabStopDistance(48)
        self.overlay = PageOverlay(self)
        self.verticalScrollBar().valueChanged.connect(lambda _v: self.overlay.update())
        self.viewport().setMouseTracking(True)

    def paintEvent(self, e) -> None:  # noqa: N802 - Qt API
        layer = getattr(self.tab, "layer", None)
        if layer is not None and any(f.behind for f in layer.floats):
            from PySide6.QtGui import QPainter

            p = QPainter(self.viewport())
            layer.paint_floats(p, True)
            p.end()
        super().paintEvent(e)

    def mouseMoveEvent(self, e) -> None:  # noqa: N802 - Qt API
        if self.tab.layer.move(e):
            return
        super().mouseMoveEvent(e)

    def resizeEvent(self, e) -> None:  # noqa: N802 - Qt API
        super().resizeEvent(e)
        self.overlay.setGeometry(self.rect())
        self.overlay.raise_()
        if hasattr(self.tab, "data"):
            self.tab.apply_pagination()

    def mouseReleaseEvent(self, e) -> None:
        if self.tab.layer.release(e):
            return
        super().mouseReleaseEvent(e)
        self.tab.apply_format_painter()
        if e.button() == Qt.MouseButton.LeftButton and not self.textCursor().hasSelection() and not self.isReadOnly():
            name = self.object_at(e.position().toPoint())
            if name and self.tab.is_control(name):
                QTimer.singleShot(0, lambda: self.tab.activate_control(name))

    def object_at(self, pt) -> str | None:
        """Name of the inline object (picture, control...) drawn under viewport point *pt*."""
        pos = self.cursorForPosition(pt).position()
        for cand in (pos, pos - 1):
            if cand < 0:
                continue
            cur = QTextCursor(self.document())
            cur.setPosition(cand)
            cur.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
            fmt = cur.charFormat()
            if not fmt.isImageFormat():
                continue
            left = self.cursorRect(self._caret(cand))
            right = self.cursorRect(self._caret(cand + 1))
            if left.top() == right.top() and left.left() - 1 <= pt.x() <= right.left() + 1 \
                    and left.top() - 2 <= pt.y() <= left.bottom() + 2:
                return fmt.toImageFormat().name()
        return None

    def _caret(self, pos: int) -> QTextCursor:
        c = QTextCursor(self.document())
        c.setPosition(min(pos, self.document().characterCount() - 1))
        return c

    def wheelEvent(self, e) -> None:
        if e.modifiers() & Qt.KeyboardModifier.ControlModifier:
            dy = e.angleDelta().y()
            if dy:
                self.tab.zoom_step(1 if dy > 0 else -1)
            e.accept()
            return
        super().wheelEvent(e)

    def keyPressEvent(self, e) -> None:
        if self.tab.layer.key(e):
            return
        if self.tab.column_key(e):
            return
        if e.matches(QKeySequence.StandardKey.Undo):
            self.tab.smart_undo()
            return
        if e.matches(QKeySequence.StandardKey.Redo):
            self.tab.smart_redo()
            return
        if e.key() == Qt.Key.Key_Escape and getattr(self.tab, "table_eraser", False):
            self.tab.set_table_eraser(False)
            return
        if e.key() == Qt.Key.Key_Escape and getattr(self.tab, "border_painter", False):
            self.tab.set_border_painter(False)
            return
        if e.key() == Qt.Key.Key_Escape and self.tab.painter_format is not None:
            self.tab.act_painter.setChecked(False)
            self.tab.painter_format = None
            self.viewport().unsetCursor()
            return
        super().keyPressEvent(e)

    def mouseDoubleClickEvent(self, e) -> None:
        if e.button() == Qt.MouseButton.LeftButton and self.tab.layer.double_click(e):
            return
        if e.button() == Qt.MouseButton.LeftButton and not self.isReadOnly():
            k, area = self.tab._page_at_y(e.position().y())
            if area is not None:
                self.tab.edit_header_footer(area, k)
                return
            if self.tab.hf_page is not None:
                self.tab.close_header_footer()
        cur = self.cursorForPosition(e.position().toPoint())
        fmt = cur.charFormat()
        if not fmt.isImageFormat():
            cur.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
            fmt = cur.charFormat()
        if fmt.isImageFormat() and not self.isReadOnly() and self.tab.resize_image(cur):
            return
        super().mouseDoubleClickEvent(e)

    def contextMenuEvent(self, e) -> None:
        layer = self.tab.layer
        if layer.crop is not None:
            layer.apply_crop()
        f = layer.float_at(QPointF(e.pos()), allow_behind=not layer.on_text(QPointF(e.pos())))
        if f is not None:
            if f is not layer.sel:
                layer.select(f)
            self.tab.float_context_menu(self).exec(e.globalPos())
            return
        cur = self.cursorForPosition(e.pos())
        if user_table(self.textCursor()) is None and user_table(cur) is not None:
            self.setTextCursor(cur)  # right-click into a table puts the caret there, like other editors
        table = user_table(self.textCursor())
        picture = None
        if not self.textCursor().hasSelection() or abs(self.textCursor().position() - self.textCursor().anchor()) == 1:
            if not self.textCursor().hasSelection():
                self.setTextCursor(cur)
            picture = self.tab.selected_picture()
        if picture is not None:
            self.setTextCursor(picture[0])  # right-click selects the picture, like other editors
            menu = self.tab.image_context_menu(self, picture[1])
        elif table is not None:
            menu = self.tab.table_context_menu(self)
        else:
            menu = self.createStandardContextMenu(e.pos())
        menu.exec(e.globalPos())

    def mousePressEvent(self, e) -> None:  # noqa: N802 - Qt API
        if self.tab.layer.press(e):
            return
        if getattr(self.tab, "border_painter", False) and e.button() == Qt.MouseButton.LeftButton:
            if self.tab.paint_border_at(e.position()):
                return
        if getattr(self.tab, "table_eraser", False) and e.button() == Qt.MouseButton.LeftButton:
            cur = self.cursorForPosition(e.position().toPoint())
            if user_table(cur) is not None and not self.isReadOnly():
                down = bool(e.modifiers() & Qt.KeyboardModifier.ShiftModifier)
                self.tab.erase_table_line(cur, "down" if down else "right")
                return
        super().mousePressEvent(e)

    def canInsertFromMimeData(self, source) -> bool:
        return source.hasImage() or super().canInsertFromMimeData(source)

    def insertFromMimeData(self, source) -> None:
        if source.hasImage() and not source.hasHtml():
            img = source.imageData()
            if isinstance(img, QImage) and not img.isNull():
                self.tab.insert_qimage(img, "pasted.png")
                return
        super().insertFromMimeData(source)


class WriterTab(TableUIMixin, ShapeUIMixin, LayoutUIMixin, PictureUIMixin, DocumentTab):
    module_key = "writer"
    module_title = tr('Văn bản')
    default_ext = "docx"

    def __init__(self, imported: ImportedDocument | None = None, parent: QWidget | None = None,
                 payload=None) -> None:
        super().__init__(imported, parent)
        self.data: writer_io.WriterData = imported.payload if imported else (payload or writer_io.new_document())
        if imported is None:
            self.source_format = DocFormat.DOCX
        self.find_dialog: FindReplaceDialog | None = None
        self.painter_format: tuple[QTextCharFormat, QTextBlockFormat] | None = None
        self.web_layout = False
        self.eye_care = False
        self._edit_actions: list[QAction] = []
        self._edit_widgets: list[QWidget] = []
        self._syncing = False
        self._page_info = ""

        self.zoom = 1.0
        self._zoom_device: QImage | None = None
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        self.editor = WriterEdit(self)
        self.layer = ObjectLayer(self)
        self.editor.setObjectName("WriterPage")
        self.commands = CommandManager(self)
        self.draw_color = "#000000"
        self.draw_width = 3
        self.restrict_editing = False
        self.gridlines = False
        self.draft = False
        self.ribbon = Ribbon(self, compact=False)
        self._register_header_commands()
        self._register_table_commands()
        self._register_table_advanced_commands()
        self._register_image_commands()
        self._register_float_commands()
        self._register_shape_format_commands()
        self._register_layout_commands()
        self._register_picture_format_commands()
        self._register_hf_commands()
        self.header = HeaderBar(self)
        lay.addWidget(self.header)
        lay.addWidget(self.ribbon)
        self.ribbon_index = build_ribbon(self)
        self.ribbon.collapsedChanged.connect(lambda _c: self.header.sync())
        self.titleChanged.connect(self.header.sync)
        self.header.sync()

        body = QHBoxLayout()
        body.setContentsMargins(0, 0, 0, 0)
        body.setSpacing(0)
        self.left_rail, self.left_buttons = left_rail(self)
        self.nav_btn = self.left_buttons["headings"]
        body.addWidget(self.left_rail)
        self.split = QSplitter(Qt.Orientation.Horizontal)
        self.nav = QTreeWidget()
        self.nav.setObjectName("NavPane")
        self.nav.setHeaderHidden(True)
        self.nav.itemActivated.connect(self._nav_go)
        self.nav.itemClicked.connect(self._nav_go)
        self.left_panel = LeftSidebar(self, self.nav)
        self.split.addWidget(self.left_panel)
        page_area = QWidget()
        page_area.setObjectName("PageArea")
        grid = QGridLayout(page_area)
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setSpacing(0)
        self.hruler = wc.HRuler(self)
        self.vruler = wc.VRuler(self)
        corner = QWidget()
        corner.setObjectName("RulerCorner")
        corner.setFixedSize(wc.RULER + 4, wc.RULER + 4)
        self.ruler_corner = corner
        grid.addWidget(corner, 0, 0)
        grid.addWidget(self.hruler, 0, 1)
        grid.addWidget(self.vruler, 1, 0)
        holder = QWidget()
        holder.setObjectName("PageArea")
        page_lay = QHBoxLayout(holder)
        page_lay.setContentsMargins(12, 10, 12, 0)
        page_lay.addStretch(1)
        page_lay.addWidget(self.editor, 100)
        page_lay.addStretch(1)
        self.page_lay = page_lay
        grid.addWidget(holder, 1, 1)
        self.page_area = page_area
        self.split.addWidget(page_area)
        self.split.setStretchFactor(1, 1)
        self.split.setSizes([220, 900])
        body.addWidget(self.split, 1)
        self.panels = wc.SettingsPanels(self)
        self.panels.hide()
        body.addWidget(self.panels)
        body.addWidget(self._build_right_rail())
        lay.addLayout(body, 1)
        lay.addWidget(self._build_status_bar())

        self.editor.setDocument(self.data.qdoc)
        self.data.qdoc.setParent(self.editor)
        # QTextEdit resets the page height whenever it re-lays the text out; put it back afterwards
        self._pagination_timer = QTimer(self)
        self._pagination_timer.setSingleShot(True)
        self._pagination_timer.setInterval(0)
        self._pagination_timer.timeout.connect(self.apply_pagination)
        self.data.qdoc.documentLayout().documentSizeChanged.connect(self._check_pagination)
        self.editor.installEventFilter(self)
        self.editor.verticalScrollBar().valueChanged.connect(self.vruler.update)
        self.editor.verticalScrollBar().valueChanged.connect(lambda _v: self.layer.place_text_edit())
        self.editor.cursorPositionChanged.connect(self._cursor_moved)
        self.apply_page_view()
        self.data.qdoc.setModified(False)
        self.editor.currentCharFormatChanged.connect(self._sync_format)
        self.editor.cursorPositionChanged.connect(self._sync_block)
        self.data.qdoc.modificationChanged.connect(self._emit_title)
        self._count_timer = QTimer(self)
        self._count_timer.setSingleShot(True)
        self._count_timer.setInterval(400)
        self._count_timer.timeout.connect(self._update_counts)
        self.data.qdoc.contentsChanged.connect(self._count_timer.start)
        self._page_timer = QTimer(self)
        self._page_timer.setSingleShot(True)
        self._page_timer.setInterval(1200)
        self._page_timer.timeout.connect(self._update_pages)
        self.data.qdoc.contentsChanged.connect(self._page_timer.start)
        self.data.qdoc.contentsChanged.connect(self._text_edited)
        self.data.qdoc.contentsChanged.connect(self._schedule_row_heights)
        # setPlainText()/clear() reset the root frame: give the page margins back right away
        self.data.qdoc.contentsChanged.connect(self._check_frame_margins)
        self._nav_timer = QTimer(self)
        self._nav_timer.setSingleShot(True)
        self._nav_timer.setInterval(700)
        self._nav_timer.timeout.connect(self._refresh_left_live)
        self.data.qdoc.contentsChanged.connect(lambda: self.left_panel.isVisible() and self._nav_timer.start())
        self._comment_timer = QTimer(self)
        self._comment_timer.setSingleShot(True)
        self._comment_timer.setInterval(300)
        self._comment_timer.timeout.connect(self.refresh_comments)
        self.data.qdoc.contentsChanged.connect(lambda: self.data.session.comments and self._comment_timer.start())
        self._update_counts()
        self._update_pages()
        self.refresh_comments()
        self._apply_row_heights_on_load()
        self._init_layout_features()
        # table tabs: hidden unless the caret is in a table (also after undo/redo or opening a file)
        self._table_tabs_timer = QTimer(self)
        self._table_tabs_timer.setSingleShot(True)
        self._table_tabs_timer.setInterval(0)
        self._table_tabs_timer.timeout.connect(self.sync_table_tabs)
        self.data.qdoc.contentsChanged.connect(self._table_tabs_timer.start)
        self.sync_table_tabs()
        self._sync_format(self.editor.currentCharFormat())
        self.editor.setFocus()

    # ================================================================ ribbon
    def _act(self, text: str, slot, glyph: str = "", tip: str = "", shortcut=None, checkable=False,
             edit: bool = True, cid: str | None = None, **kw) -> QAction:
        """Register a command (ribbon tab + label is its id) and return its action."""
        return self.commands.add(cid or f"{self.commands.current_tab}:{text}", text, slot, glyph, tip,
                                 shortcut=shortcut, checkable=checkable, edit=edit, **kw)

    def _register_header_commands(self) -> None:
        self.commands.current_tab = tr("Thanh tiêu đề")
        self._act(tr("Lưu"), self.save, "💾", shortcut=None, edit=False, cid="header.save")
        self._act(tr("Hoàn tác"), lambda: self.smart_undo(), "↶", cid="header.undo")
        self._act(tr("Làm lại"), lambda: self.smart_redo(), "↷", cid="header.redo")
        self._act(tr("Tìm kiếm"), lambda: self.show_left("search"), "🔍", edit=False, cid="header.search")
        self._act(tr("In"), self.print_document, "🖨", edit=False, cid="header.print")

    def _menu(self, items: list[tuple[str, object] | None], icon_for=None) -> QMenu:
        m = QMenu(self)
        for item in items:
            if item is None:
                m.addSeparator()
                continue
            text, slot = item
            a = m.addAction(literal_amp(text), slot)
            if icon_for is not None:
                icon = icon_for(text)
                if icon is not None:
                    a.setIcon(icon)
        return m

    def _color_menu(self, colors, apply, none_text: str | None = None, more_title: str = "") -> QMenu:
        m = QMenu(self)
        if none_text:
            m.addAction(none_text, lambda: apply(None))
            m.addSeparator()
        for c in colors:
            m.addAction(_swatch(c), c.upper(), lambda c=c: apply(QColor(c)))
        m.addSeparator()

        def more() -> None:
            col = QColorDialog.getColor(QColor(colors[0]), self, more_title or tr("Chọn màu"))
            if col.isValid():
                apply(col)

        m.addAction(tr("Màu khác..."), more)
        return m

    def _case_menu(self) -> QMenu:
        return self._menu([(tr("CHỮ HOA"), lambda: self.change_case("upper")),
                           (tr("chữ thường"), lambda: self.change_case("lower")),
                           (tr("Viết hoa đầu câu"), lambda: self.change_case("sentence")),
                           (tr("Viết Hoa Mỗi Từ"), lambda: self.change_case("title")),
                           (tr("đẢO cHỮ hOA/tHƯỜNG"), lambda: self.change_case("toggle"))])

    # -------------------------------------------------------------- insert

    def _page_number_menu(self) -> QMenu:
        m = self._menu([(text, lambda k=key: self.set_page_numbers(k)) for text, key in wd.PAGE_NUMBER_PLACES])
        m.addSeparator()
        m.addAction(tr("Kiểu: 1, 2, 3"), lambda: self.set_page_number_format("plain"))
        m.addAction(tr("Kiểu: Trang 1 / N"), lambda: self.set_page_number_format("of"))
        return m

    # -------------------------------------------------------------- layout

    # ----------------------------------------------------------- references

    # --------------------------------------------------------------- review

    # ----------------------------------------------------------------- view

    # ---------------------------------------------------------------- tools

    def _toggle_ai(self) -> None:
        win = self.window()
        if hasattr(win, "toggle_ai"):
            win.toggle_ai()

    # ============================================================ formatting
    def _cursor_for_format(self) -> QTextCursor | None:
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.WordUnderCursor)
            if not cur.hasSelection():
                return None
        return cur

    def _merge(self, *, family: str | None = None, size: float | None = None, bold: bool | None = None,
               italic: bool | None = None, underline: bool | None = None, strike: bool | None = None,
               color: QColor | None = None, background: QColor | None = None, clear_background: bool = False,
               fmt: QTextCharFormat | None = None) -> None:
        if self._syncing or self.editor.isReadOnly():
            return
        if self.layer.format_box(family=family, size=size, bold=bold, italic=italic, underline=underline,
                                 strike=strike, color=color, fmt=fmt):
            return   # text box: its own text gets the formatting
        fmt = fmt or QTextCharFormat()
        if family is not None:
            fmt.setFontFamilies([family])
        if size is not None:
            fmt.setFontPointSize(size)
        if bold is not None:
            fmt.setFontWeight(QFont.Weight.Bold if bold else QFont.Weight.Normal)
        if italic is not None:
            fmt.setFontItalic(italic)
        if underline is not None:
            fmt.setFontUnderline(underline)
        if strike is not None:
            fmt.setFontStrikeOut(strike)
        if color is not None:
            fmt.setForeground(QBrush(color))
        if background is not None:
            fmt.setBackground(QBrush(background))
        elif clear_background:
            fmt.setBackground(QBrush(Qt.BrushStyle.NoBrush))
        cur = self._cursor_for_format()
        if cur is None:
            self.editor.mergeCurrentCharFormat(fmt)
            return
        cur.mergeCharFormat(fmt)
        self.editor.mergeCurrentCharFormat(fmt)
        self.editor.setFocus()

    def _valign(self, mode: str) -> None:
        fmt = QTextCharFormat()
        fmt.setVerticalAlignment({"sup": QTextCharFormat.VerticalAlignment.AlignSuperScript,
                                  "sub": QTextCharFormat.VerticalAlignment.AlignSubScript}.get(
            mode, QTextCharFormat.VerticalAlignment.AlignNormal))
        self._merge(fmt=fmt)
        self._sync_format(self.editor.currentCharFormat())

    def _set_size(self, text: str) -> None:
        try:
            v = float(text.replace(",", "."))
        except ValueError:
            return
        if 1 <= v <= 400:
            self._merge(size=v)

    def _grow(self, step: int) -> None:
        cur = self.editor.textCursor()
        size = cur.charFormat().fontPointSize() or self.data.qdoc.defaultFont().pointSizeF()
        if step > 0:
            new = next((s for s in FONT_SIZES if s > size), size + 4)
        else:
            new = next((s for s in reversed(FONT_SIZES) if s < size), max(1.0, size - 1))
        self._merge(size=float(new))
        self.size_box.setEditText(f"{new:g}")

    def clear_formatting(self) -> None:
        if self.editor.isReadOnly():
            return
        cur = self._cursor_for_format()
        if cur is None:
            self.editor.setCurrentCharFormat(QTextCharFormat())
            return
        cur.setCharFormat(QTextCharFormat())
        self.editor.setCurrentCharFormat(QTextCharFormat())
        self.statusMessage.emit(tr("Đã xóa định dạng ký tự"))

    def change_case(self, mode: str) -> None:
        if self.editor.isReadOnly():
            return
        cur = self._cursor_for_format()
        if cur is None or not text_tools.change_case(cur, mode):
            self.statusMessage.emit(tr("Hãy bôi đen đoạn chữ cần đổi kiểu chữ"))
            return
        self.editor.setTextCursor(cur)

    def paste_plain(self) -> None:
        text = QApplication.clipboard().text()
        if text and not self.editor.isReadOnly():
            self.editor.textCursor().insertText(text, self.editor.currentCharFormat())

    def toggle_format_painter(self, on: bool) -> None:
        if on:
            cur = self.editor.textCursor()
            self.painter_format = (cur.charFormat(), cur.blockFormat())
            self.editor.viewport().setCursor(Qt.CursorShape.PointingHandCursor)
            self.statusMessage.emit(tr("Bôi đen đoạn chữ để áp dụng định dạng (Esc để hủy)"))
        else:
            self.painter_format = None
            self.editor.viewport().unsetCursor()

    def apply_format_painter(self) -> None:
        if self.painter_format is None:
            return
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            return
        cf, bf = self.painter_format
        cur.beginEditBlock()
        cur.setCharFormat(cf)
        blk = QTextBlockFormat()
        blk.setAlignment(bf.alignment())
        blk.setLeftMargin(bf.leftMargin())
        blk.setTextIndent(bf.textIndent())
        blk.setTopMargin(bf.topMargin())
        blk.setBottomMargin(bf.bottomMargin())
        if bf.lineHeightType():
            blk.setLineHeight(bf.lineHeight(), bf.lineHeightType())
        cur.mergeBlockFormat(blk)
        cur.endEditBlock()
        self.painter_format = None
        self.act_painter.setChecked(False)
        self.editor.viewport().unsetCursor()

    def _align(self, al: Qt.AlignmentFlag) -> None:
        if not self.editor.isReadOnly() and not self.layer.align_box(al):
            self.editor.setAlignment(al)

    def sync_box_format(self, fmt: QTextCharFormat) -> None:
        """Show the formatting of the text box text at its caret on the Home tab."""
        self._sync_format(self.layer.box_point_format(fmt))

    def sync_box_align(self) -> None:
        ed = self.layer.text_edit
        if ed is None:
            return
        al = ed.alignment()
        for flag, act in self.align_actions.items():
            if al & flag:
                act.setChecked(True)
                break

    def _line_spacing(self, percent: int) -> None:
        bf = QTextBlockFormat()
        bf.setLineHeight(float(percent), QTextBlockFormat.LineHeightTypes.ProportionalHeight.value)
        self.editor.textCursor().mergeBlockFormat(bf)

    def _para_space(self, before: float | None = None, after: float | None = None) -> None:
        bf = QTextBlockFormat()
        if before is not None:
            bf.setTopMargin(before * 96 / 72)
        if after is not None:
            bf.setBottomMargin(after * 96 / 72)
        self.editor.textCursor().mergeBlockFormat(bf)

    def _shade(self, color: QColor | None) -> None:
        cur = self.editor.textCursor()
        cur.beginEditBlock()
        for b in text_tools.selected_blocks(cur):
            c = QTextCursor(b)
            bf = b.blockFormat()
            if color is None:
                bf.clearProperty(QTextFormat.Property.BackgroundBrush)
            else:
                bf.setBackground(QBrush(color))
            c.setBlockFormat(bf)
        cur.endEditBlock()

    def show_marks(self, on: bool) -> None:
        opt = self.data.qdoc.defaultTextOption()
        flags = opt.flags()
        marks = QTextOption.Flag.ShowTabsAndSpaces | QTextOption.Flag.ShowLineAndParagraphSeparators
        opt.setFlags((flags | marks) if on else (flags & ~marks))
        self.data.qdoc.setDefaultTextOption(opt)
        self.act_marks.setChecked(on)

    def paragraph_dialog(self) -> None:
        cur = self.editor.textCursor()
        dlg = wd.ParagraphDialog(cur.blockFormat(), self)
        if dlg.exec():
            cur.beginEditBlock()
            for b in text_tools.selected_blocks(cur):
                c = QTextCursor(b)
                c.setBlockFormat(dlg.apply_to(b.blockFormat()))
            cur.endEditBlock()

    def sort_paragraphs(self, descending: bool) -> None:
        n = text_tools.sort_paragraphs(self.editor.textCursor(), descending)
        self.statusMessage.emit(tr("Đã sắp xếp {n} đoạn", n=n) if n else
                                tr("Hãy chọn ít nhất 2 đoạn văn (không nằm trong bảng) để sắp xếp"))

    def _set_heading(self, level: int) -> None:
        """Apply a style from the gallery. Choosing the style the paragraph already has turns it back to Normal."""
        current = self.editor.textCursor().blockFormat().headingLevel()
        if level and current == level:
            level = 0
        self._apply_heading(level)
        self.gallery.set_level(min(3, self.editor.textCursor().blockFormat().headingLevel()))

    def _apply_heading(self, level: int) -> None:
        if self.editor.isReadOnly():
            return
        cur = self.editor.textCursor()
        cur.beginEditBlock()
        bf = cur.blockFormat()
        bf.setHeadingLevel(level)
        if level == 0 and bf.hasProperty(PROP_STYLE):
            bf.clearProperty(PROP_STYLE)
        cur.setBlockFormat(bf)
        cf = QTextCharFormat()
        sizes = {1: 16, 2: 13, 3: 12}
        cf.setFontWeight(QFont.Weight.Bold if level else QFont.Weight.Normal)
        if level:
            cf.setFontPointSize(sizes[level])
            cf.setForeground(QBrush(QColor("#1F3864")))
        else:
            cf.setFontPointSize(self.data.qdoc.defaultFont().pointSizeF())
            cf.setForeground(QBrush(QColor("#000000")))
        cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        cur.mergeCharFormat(cf)
        cur.endEditBlock()
        self.editor.setFocus()

    def _list(self, style: QTextListFormat.Style) -> None:
        if self.editor.isReadOnly():
            return
        cur = self.editor.textCursor()
        lst = cur.currentList()
        if lst is not None and lst.format().style() == style:
            # toggle off
            for i in range(lst.count() - 1, -1, -1):
                b = lst.item(i)
                if cur.selectionStart() <= b.position() + b.length() and b.position() <= max(cur.selectionEnd(), cur.position()):
                    lst.remove(b)
                    bc = QTextCursor(b)
                    bf = bc.blockFormat()
                    bf.setIndent(0)
                    bc.setBlockFormat(bf)
            return
        if lst is not None:
            fmt = lst.format()
            fmt.setStyle(style)
            lst.setFormat(fmt)
            return
        fmt = QTextListFormat()
        fmt.setStyle(style)
        fmt.setIndent(1)
        cur.createList(fmt)

    def _indent(self, delta: int) -> None:
        if self.editor.isReadOnly():
            return
        cur = self.editor.textCursor()
        lst = cur.currentList()
        if lst is not None:
            fmt = lst.format()
            fmt.setIndent(max(1, fmt.indent() + delta))
            lst.setFormat(fmt)
            return
        cur.beginEditBlock()
        for b in text_tools.selected_blocks(cur):
            c = QTextCursor(b)
            bf = b.blockFormat()
            bf.setLeftMargin(max(0.0, bf.leftMargin() + delta * 48))
            c.setBlockFormat(bf)
        cur.endEditBlock()

    def _page_break(self) -> None:
        """Like Ctrl+Enter in Word: text after the cursor starts on a new page.

        At the start of a paragraph the page break before that paragraph is toggled instead.
        """
        if self.editor.isReadOnly():
            return
        cur = self.editor.textCursor()
        if cur.positionInBlock() > 0 and cur.currentTable() is None:
            cur.beginEditBlock()
            cur.insertBlock()
            bf = cur.blockFormat()
            bf.setPageBreakPolicy(QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore)
            bf.setHeadingLevel(0)
            cur.setBlockFormat(bf)
            cur.endEditBlock()
            self.editor.setTextCursor(cur)
            self.statusMessage.emit(tr('Đã đặt ngắt trang trước đoạn này'))
            return
        bf = cur.blockFormat()
        on = not (bf.pageBreakPolicy() & QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore)
        bf.setPageBreakPolicy(QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore if on else QTextFormat.PageBreakFlag.PageBreak_Auto)
        cur.setBlockFormat(bf)
        self.statusMessage.emit(tr('Đã đặt ngắt trang trước đoạn này') if on else tr('Đã bỏ ngắt trang'))

    def _sync_format(self, fmt: QTextCharFormat) -> None:
        self._syncing = True
        try:
            font = fmt.font()
            self.act_bold.setChecked(font.bold())
            self.act_italic.setChecked(font.italic())
            self.act_under.setChecked(font.underline())
            self.act_strike.setChecked(font.strikeOut())
            va = fmt.verticalAlignment()
            self.act_sup.setChecked(va == QTextCharFormat.VerticalAlignment.AlignSuperScript)
            self.act_sub.setChecked(va == QTextCharFormat.VerticalAlignment.AlignSubScript)
            fams = fmt.fontFamilies() if fmt.hasProperty(QTextFormat.Property.FontFamilies) else None
            family = fams[0] if fams else self.data.qdoc.defaultFont().family()
            self.font_box.blockSignals(True)
            self.font_box.setCurrentFont(QFont(family))
            self.font_box.blockSignals(False)
            size = fmt.fontPointSize() or self.data.qdoc.defaultFont().pointSizeF()
            self.size_box.setEditText(f"{size:g}")
        finally:
            self._syncing = False

    def _sync_block(self) -> None:
        cur = self.editor.textCursor()
        al = self.editor.alignment()
        for flag, act in self.align_actions.items():
            if al & flag:
                act.setChecked(True)
                break
        level = cur.blockFormat().headingLevel()
        self.gallery.set_level(min(3, level))
        self._update_status_pos()
        if hasattr(self, "para_spins"):
            bf = cur.blockFormat()
            self._syncing = True
            try:
                for key, value in (("left", bf.leftMargin() * 2.54 / 96), ("right", bf.rightMargin() * 2.54 / 96),
                                   ("before", bf.topMargin() * 72 / 96), ("after", bf.bottomMargin() * 72 / 96)):
                    self.para_spins[key].setValue(value)
            finally:
                self._syncing = False

    # ============================================================ page setup
    def apply_page_view(self) -> None:
        """Show the editor as a page of the document's paper size (or full width in web layout)."""
        page = self.data.session.page
        bg = EYE_CARE if self.eye_care else (page.color or "#FFFFFF")
        self.editor.setStyleSheet(f"QTextEdit#WriterPage {{ background: {bg}; color: #000000; border: 1px solid #C8CFDA;"
                                  " selection-background-color: #CFE0FF; selection-color: #000000; }")
        self._sync_frame_margins()
        margin = SIDE_MARGIN
        if self.web_layout:
            self.editor.setMinimumWidth(0)
            self.editor.setMaximumWidth(16777215)
            self.editor.setViewportMargins(12, 0, 12, 0)
        else:
            z = self.zoom
            scroll = self.editor.verticalScrollBar().sizeHint().width()
            width = int(mm_to_px(page.width_mm) * z) + scroll + 2 * self.editor.frameWidth()
            self.editor.setFixedWidth(width)
            left = max(0, int((mm_to_px(page.left_mm) - margin) * z))
            right = max(0, int((mm_to_px(page.right_mm) - margin) * z))
            self.editor.setViewportMargins(left, 0, right, 0)  # the top/bottom margins are part of every page
        self.apply_pagination()
        show_rulers = not self.web_layout and not self.act_read.isChecked() and self.act_rulers.isChecked()
        for w in (self.hruler, self.vruler, self.ruler_corner):
            w.setVisible(show_rulers)
        self.hruler.update()
        self.vruler.update()
        if hasattr(self, "panels"):
            self.panels.sync()
        if hasattr(self, "margin_spins"):
            for key, spin in self.margin_spins.items():
                spin.blockSignals(True)
                spin.setValue(getattr(page, f"{key}_mm") / 10)
                spin.blockSignals(False)

    def _sync_frame_margins(self) -> None:
        """Give every page of the editor the page's real top and bottom margins (room for header and footer).
        Display only: printing and saving use the page setup, not these frame margins."""
        doc = self.data.qdoc
        page = self.data.session.page
        fmt = doc.rootFrame().frameFormat()
        want = (mm_to_px(page.top_mm), mm_to_px(page.bottom_mm), SIDE_MARGIN)
        if (abs(fmt.topMargin() - want[0]) < 0.5 and abs(fmt.bottomMargin() - want[1]) < 0.5
                and abs(fmt.leftMargin() - want[2]) < 0.5 and abs(fmt.rightMargin() - want[2]) < 0.5):
            return
        had_undo, modified = doc.isUndoAvailable(), doc.isModified()
        fmt.setTopMargin(want[0])
        fmt.setBottomMargin(want[1])
        fmt.setLeftMargin(want[2])
        fmt.setRightMargin(want[2])
        doc.rootFrame().setFrameFormat(fmt)
        if not had_undo:
            doc.clearUndoRedoStacks()  # a layout setting, not an edit the user can undo
        doc.setModified(modified)

    def _check_frame_margins(self) -> None:
        fmt = self.data.qdoc.rootFrame().frameFormat()
        if abs(fmt.leftMargin() - SIDE_MARGIN) > 0.5 or abs(fmt.topMargin() - mm_to_px(self.data.session.page.top_mm)) > 0.5:
            QTimer.singleShot(0, self._sync_frame_margins)

    def page_geometry(self) -> dict[str, float]:
        """Page layout of the editor in viewport coordinates (zoom applied)."""
        page = self.data.session.page
        z = self.zoom
        return {"ph": self.data.qdoc.pageSize().height(), "top": mm_to_px(page.top_mm) * z,
                "bottom": mm_to_px(page.bottom_mm) * z, "left": SIDE_MARGIN * z, "width": page.body_width_px * z,
                "scroll": self.editor.verticalScrollBar().value(), "z": z}

    def _check_pagination(self, _size=None) -> None:
        if not self.web_layout and self.data.qdoc.pageSize().height() <= 0:
            self._pagination_timer.start()

    def apply_pagination(self) -> None:
        """Lay the text out in pages of the paper's height so the editor shows separate pages."""
        from PySide6.QtCore import QSizeF

        doc = self.data.qdoc
        width = doc.textWidth() if doc.textWidth() > 0 else doc.pageSize().width()
        if self.web_layout:
            if doc.pageSize().height() > 0:
                doc.setPageSize(QSizeF(width, -1))
        else:
            height = mm_to_px(self.data.session.page.height_mm) * self.zoom
            if abs(doc.pageSize().height() - height) > 0.5 or abs(doc.pageSize().width() - width) > 0.5:
                doc.setPageSize(QSizeF(width, height))
        self.editor.overlay.update()

    def _page_changed(self, message: str) -> None:
        self.data.session.page.changed = True
        self.apply_page_view()
        self.columns_page_changed()
        self.data.qdoc.setModified(True)
        self._page_timer.start()
        self.statusMessage.emit(message)

    def set_margins(self, top: float, bottom: float, left: float, right: float) -> None:
        page = self.data.session.page
        page.top_mm, page.bottom_mm, page.left_mm, page.right_mm = top, bottom, left, right
        self._page_changed(tr("Đã đổi lề trang"))

    def _margin_spin_changed(self, key: str) -> None:
        setattr(self.data.session.page, f"{key}_mm", self.margin_spins[key].value() * 10)
        self._page_changed(tr("Đã đổi lề trang"))

    def set_orientation(self, landscape: bool) -> None:
        page = self.data.session.page
        if page.landscape != landscape:
            page.width_mm, page.height_mm = page.height_mm, page.width_mm
            self._page_changed(tr("Đã đổi hướng giấy"))

    def set_paper(self, name: str) -> None:
        page = self.data.session.page
        w, h = PAPER_SIZES_MM[name]
        if page.landscape:
            w, h = h, w
        page.width_mm, page.height_mm = w, h
        self._page_changed(tr("Khổ giấy: {name}", name=name))

    def page_setup_dialog(self) -> None:
        dlg = wd.PageSetupDialog(self.data.session.page, self)
        if dlg.exec():
            dlg.apply_to(self.data.session.page)
            self._page_changed(tr("Đã cập nhật thiết lập trang"))

    def set_page_color(self, color: QColor | None) -> None:
        page = self.data.session.page
        page.color = color.name().upper() if color is not None and color.name().upper() != "#FFFFFF" else None
        page.color_changed = True
        self.apply_page_view()
        self.data.qdoc.setModified(True)

    def _hf_editable(self) -> bool:
        if self.data.session.page.header_editable:
            return True
        QMessageBox.information(self, tr("Đầu trang và chân trang"),
                                tr("Đầu/chân trang của tài liệu này có hình ảnh, bảng hoặc trường đặc biệt. "
                                   "MiniWriter giữ nguyên chúng khi lưu DOCX nhưng chưa sửa được."))
        return False

    def header_footer_dialog(self) -> None:
        if not self._hf_editable():
            return
        dlg = wd.HeaderFooterDialog(self.data.session.page, self)
        if dlg.exec():
            dlg.apply_to(self.data.session.page)
            self.data.qdoc.setModified(True)
            self.statusMessage.emit(tr("Đã cập nhật đầu trang và chân trang"))

    def set_page_numbers(self, where: str) -> None:
        if not self._hf_editable():
            return
        page = self.data.session.page
        page.page_numbers = where
        page.hf_changed = True
        self.data.qdoc.setModified(True)
        self.statusMessage.emit(tr("Số trang hiển thị khi in, xuất PDF và trong file DOCX") if where != "none"
                                else tr("Đã bỏ số trang"))

    def set_page_number_format(self, fmt: str) -> None:
        if not self._hf_editable():
            return
        page = self.data.session.page
        page.page_number_format = fmt
        if page.page_number_place() is None:
            page.page_numbers = "footer-center"
        page.hf_changed = True
        self.data.qdoc.setModified(True)
        self.statusMessage.emit(tr("Số trang: {v}", v=page.page_number_text(1, 10)))

    def remove_header_footer(self, which: str) -> None:
        if not self._hf_editable():
            return
        page = self.data.session.page
        self._hf_commit()
        for prefix in ("", "first_", "even_"):
            setattr(page, f"{prefix}{which}_text", "")
        place = page.page_number_place()
        if place and place[0] == which:
            page.page_numbers = "none"
        page.hf_changed = True
        self.data.qdoc.setModified(True)
        if self.hf_page is not None and which in self.hf_editors:
            self.hf_editors[which].setPlainText("")
        self.editor.overlay.update()
        self.statusMessage.emit(tr("Đã xóa đầu trang") if which == "header" else tr("Đã xóa chân trang"))

    # ============================================================== inserts
    def insert_blank_page(self) -> None:
        if self.editor.isReadOnly():
            return
        cur = self.editor.textCursor()
        cur.beginEditBlock()
        cur.movePosition(QTextCursor.MoveOperation.EndOfBlock)
        bf = QTextBlockFormat()
        bf.setPageBreakPolicy(QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore)
        cur.insertBlock(bf, QTextCharFormat())
        blank = cur.position()
        cur.insertBlock(bf, QTextCharFormat())
        cur.endEditBlock()
        cur.setPosition(blank)
        self.editor.setTextCursor(cur)
        self.statusMessage.emit(tr("Đã chèn một trang trống"))

    def insert_table_size(self, rows: int, cols: int) -> None:
        if self.editor.isReadOnly():
            return
        tf = QTextTableFormat()
        tf.setBorder(1)
        tf.setBorderBrush(QBrush(QColor("#9aa4b2")))
        tf.setBorderCollapse(True)
        tf.setCellPadding(4)
        tf.setCellSpacing(0)
        tf.setWidth(QTextLength(QTextLength.Type.PercentageLength, 100))
        table = self.editor.textCursor().insertTable(rows, cols, tf)
        self.editor.setTextCursor(table.cellAt(0, 0).firstCursorPosition())  # start typing in the first cell

    def insert_datetime(self) -> None:
        dlg = wd.DateTimeDialog(self)
        if dlg.exec() and dlg.value():
            self.editor.textCursor().insertText(dlg.value(), self.editor.currentCharFormat())

    def insert_symbol(self) -> None:
        dlg = wd.SymbolDialog(self)
        dlg.picked.connect(lambda ch: self.editor.textCursor().insertText(ch, self.editor.currentCharFormat()))
        dlg.exec()

    def insert_hr(self) -> None:
        if self.editor.isReadOnly():
            return
        cur = self.editor.textCursor()
        cur.beginEditBlock()
        cur.movePosition(QTextCursor.MoveOperation.EndOfBlock)
        bf = QTextBlockFormat()
        bf.setProperty(PROP_HR, True)
        bf.setProperty(QTextFormat.Property.BlockTrailingHorizontalRulerWidth, QTextLength(QTextLength.Type.PercentageLength, 100))
        cur.insertBlock(bf, QTextCharFormat())
        cur.insertBlock(QTextBlockFormat(), QTextCharFormat())
        cur.endEditBlock()
        self.editor.setTextCursor(cur)

    def insert_caption(self, kind: str) -> None:
        if self.editor.isReadOnly():
            return
        text, ok = QInputDialog.getText(self, tr("Chú thích"),
                                        tr("Nội dung chú thích (sau \"{label} N:\")", label=text_tools.caption_label(kind)))
        if not ok:
            return
        cur = self.editor.textCursor()
        n = text_tools.insert_caption(cur, kind, text.strip())
        self.editor.setTextCursor(cur)
        self.statusMessage.emit(tr("Đã chèn {label} {n}", label=text_tools.caption_label(kind), n=n))

    def renumber_captions(self) -> None:
        text_tools.renumber_captions(self.data.qdoc)
        self.statusMessage.emit(tr("Đã đánh số lại chú thích"))

    # ------------------------------------------------------------ references
    def insert_toc(self, levels: int = 3) -> None:
        if self.editor.isReadOnly():
            return
        n = text_tools.insert_toc(self.editor.textCursor(), self.data.session.page, levels)
        if not n:
            QMessageBox.information(self, tr("Mục lục"),
                                    tr("Chưa có tiêu đề nào. Hãy đặt kiểu Tiêu đề 1/2/3 cho các đề mục "
                                       "(thẻ Trang đầu → Kiểu) rồi chèn mục lục."))
            return
        self.statusMessage.emit(tr("Đã tạo mục lục với {n} mục", n=n))

    def update_toc(self) -> None:
        if not text_tools.toc_blocks(self.data.qdoc):
            self.statusMessage.emit(tr("Văn bản chưa có mục lục do MiniWriter tạo"))
            return
        self.insert_toc(3)

    def remove_toc(self) -> None:
        n = text_tools.remove_toc(self.data.qdoc)
        self.statusMessage.emit(tr("Đã xóa mục lục") if n else tr("Văn bản chưa có mục lục do MiniWriter tạo"))

    # ---------------------------------------------------------------- review
    def word_count(self) -> None:
        cur = self.editor.textCursor()
        st = text_tools.statistics(self.data.qdoc, self.data.session.page)
        rows = [(tr("Số trang (khi in):"), str(st.pages)), (tr("Số từ:"), f"{st.words:,}"),
                (tr("Số ký tự (không tính khoảng trắng):"), f"{st.chars_no_spaces:,}"),
                (tr("Số ký tự (có khoảng trắng):"), f"{st.chars:,}"), (tr("Số đoạn:"), f"{st.paragraphs:,}")]
        if cur.hasSelection():
            sel = text_tools.statistics(self.data.qdoc, None, cur.selectedText())
            rows.append((tr("Số từ trong phần chọn:"), f"{sel.words:,}"))
        wd.StatsDialog(rows, self).exec()

    def compare_documents(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, tr("So sánh với file"), str(self.path.parent) if self.path else "",
                                              tr("Văn bản (*.docx *.doc *.rtf *.txt *.html *.htm)"))
        if not path:
            return
        from minioffice.office_compatibility.document_importer import ImportError_, import_document

        try:
            other = import_document(Path(path))
        except ImportError_ as exc:
            QMessageBox.warning(self, tr("So sánh văn bản"), str(exc))
            return
        if other.module != "writer":
            QMessageBox.warning(self, tr("So sánh văn bản"), tr("File được chọn không phải văn bản."))
            return
        old_text = other.payload.qdoc.toPlainText()
        html_body, ins, dele = text_tools.compare_html(old_text, self.data.qdoc.toPlainText())
        wd.CompareDialog(tr("So sánh với {name}", name=Path(path).name), html_body, ins, dele, self).exec()

    def set_locked(self, locked: bool) -> None:
        self.editor.setReadOnly(locked or self.act_read.isChecked())
        self._update_edit_enabled()
        self.statusMessage.emit(tr("Đã khóa chỉnh sửa") if locked else tr("Đã mở khóa chỉnh sửa"))

    def _update_edit_enabled(self) -> None:
        on = not self.editor.isReadOnly()
        for a in self._edit_actions:
            a.setEnabled(on)
        for w in self._edit_widgets:
            w.setEnabled(on)

    # ------------------------------------------------------------------ view
    def set_web_layout(self, web: bool) -> None:
        self.draft = False
        self.web_layout = web
        self.act_page_view.setChecked(not web)
        self.act_web_view.setChecked(web)
        self.apply_page_view()

    def set_read_mode(self, on: bool) -> None:
        self.editor.setReadOnly(on or self.act_lock.isChecked())
        self.ribbon.set_collapsed(on)
        self._update_edit_enabled()
        self.apply_page_view()

    # ------------------------------------------------------------------ zoom
    ZOOM_LEVELS = (0.5, 0.75, 0.9, 1.0, 1.1, 1.25, 1.5, 1.75, 2.0, 2.5, 3.0)

    def set_zoom(self, zoom: float) -> None:
        """Display zoom (does not change the document). Text, pictures and tables are laid out for a
        virtual screen of 96 x zoom DPI, so editing, selection and the cursor work at every zoom."""
        zoom = min(3.0, max(0.5, round(zoom, 2)))
        layout = self.data.qdoc.documentLayout()
        if abs(zoom - 1.0) < 1e-6:
            layout.setPaintDevice(None)
            self._zoom_device = None
        else:
            dev = QImage(1, 1, QImage.Format.Format_RGB32)
            dpm = round(96 * zoom / 0.0254)
            dev.setDotsPerMeterX(dpm)
            dev.setDotsPerMeterY(dpm)
            self._zoom_device = dev  # the layout does not own the device: keep it alive
            layout.setPaintDevice(dev)
        self.zoom = zoom
        self.data.qdoc.markContentsDirty(0, self.data.qdoc.characterCount())
        self.apply_page_view()
        self.zoom_btn.setText(tr("Thu phóng {v}%", v=round(zoom * 100)))
        if hasattr(self, "zoom_slider"):
            self.zoom_slider.blockSignals(True)
            self.zoom_slider.setValue(round(zoom * 100))
            self.zoom_slider.blockSignals(False)
        self.editor.ensureCursorVisible()

    def zoom_step(self, direction: int) -> None:
        levels = self.ZOOM_LEVELS
        if direction > 0:
            nxt = next((z for z in levels if z > self.zoom + 1e-6), levels[-1])
        else:
            nxt = next((z for z in reversed(levels) if z < self.zoom - 1e-6), levels[0])
        self.set_zoom(nxt)

    def zoom_fit_width(self) -> None:
        page = self.data.session.page
        avail = self.page_area.width() - (self.vruler.width() if self.vruler.isVisible() else 0) - 40 \
            - self.editor.verticalScrollBar().sizeHint().width()
        self.set_zoom(avail / mm_to_px(page.width_mm))

    def zoom_fit_page(self) -> None:
        page = self.data.session.page
        avail_h = self.editor.height() - 20
        avail_w = self.page_area.width() - 60
        self.set_zoom(min(avail_h / mm_to_px(page.height_mm), avail_w / mm_to_px(page.width_mm)))

    # ------------------------------------------------------------ side rails
    def _build_right_rail(self) -> QWidget:
        rail = QWidget()
        rail.setObjectName("SideRail")
        v = QVBoxLayout(rail)
        v.setContentsMargins(4, 6, 4, 6)
        v.setSpacing(4)
        self.panel_buttons: dict[str, QToolButton] = {}
        for kind, icon, tip in (("text", "text", tr("Cài đặt chữ")), ("paragraph", "paragraph", tr("Cài đặt đoạn văn")), ("table", "table", tr("Cài đặt bảng")),
                                ("image", "image", tr("Cài đặt hình ảnh")), ("shape", "shape", tr("Cài đặt hình vẽ")),
                                ("page", "page", tr("Cài đặt trang"))):
            b = wc.rail_button(icon, tip)
            b.clicked.connect(lambda on, k=kind: self.show_panel(k if on else None))
            v.addWidget(b)
            self.panel_buttons[kind] = b
        v.addStretch(1)
        self.right_rail = rail
        return rail

    def show_panel(self, kind: str | None) -> None:
        for k, b in self.panel_buttons.items():
            b.setChecked(k == kind)
        self.panels.show_kind(kind)

    def _cursor_moved(self) -> None:
        self.hruler.update()
        self.editor.overlay.update()
        self.sync_table_tabs()
        self.sync_picture_tab()
        if hasattr(self, "_ln_cache"):
            self.sync_layout_actions()
        if self.panels.isVisible() and self.panels.current in ("text", "paragraph", "table", "image", "shape"):
            kind = self.context_panel_kind()
            if kind != self.panels.current and self.panels.current != "text":
                self.show_panel(kind)
                return
        self.panels.sync()

    def context_panel_kind(self) -> str:
        """The properties panel that fits what is at the caret (drawing, picture, table or paragraph)."""
        cur = self.panels.panels["image"].image_cursor()
        if cur is not None:
            name = cur.charFormat().toImageFormat().name()
            return "shape" if name in self.data.session.specs else "image"
        if user_table(self.editor.textCursor()) is not None:
            return "table"
        return "paragraph"

    def eventFilter(self, obj, event) -> bool:  # noqa: N802 - Qt API
        from PySide6.QtCore import QEvent

        if obj is self.editor and event.type() in (QEvent.Type.Resize, QEvent.Type.Move, QEvent.Type.Show):
            self.hruler.update()
            self.vruler.update()
            self._hf_place()
            if event.type() == QEvent.Type.Resize and hasattr(self, "data"):
                self._schedule_row_heights()
        layer = getattr(self, "layer", None)
        if layer is not None and obj is layer.text_edit:
            if event.type() == QEvent.Type.FocusOut:
                # a menu, a ribbon button or the window losing focus must not end the editing: only a real
                # move of the keyboard focus to another widget of the window does (clicks on the page are
                # handled by the object layer)
                QTimer.singleShot(0, layer.focus_left_text_edit)
            elif event.type() == QEvent.Type.KeyPress and event.key() == Qt.Key.Key_Escape:
                layer.finish_text_edit()
                return True
        if obj in getattr(self, "hf_editors", {}).values():
            if event.type() == QEvent.Type.FocusIn:
                self._hf_last = next(k for k, e in self.hf_editors.items() if e is obj)
            elif event.type() == QEvent.Type.KeyPress and event.key() == Qt.Key.Key_Escape:
                self.close_header_footer()
                return True
        return super().eventFilter(obj, event)

    # ------------------------------------------------------------ status bar
    def _build_status_bar(self) -> QWidget:
        bar = QWidget()
        bar.setObjectName("WriterStatus")
        h = QHBoxLayout(bar)
        h.setContentsMargins(8, 0, 6, 0)
        h.setSpacing(4)
        self.page_status = QLabel()
        h.addWidget(self.page_status)
        self.count_btn = QToolButton()
        self.count_btn.setAutoRaise(True)
        self.count_btn.setIcon(line_icon("stats"))
        self.count_btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self.count_btn.setToolTip(tr("Thống kê chi tiết"))
        self.count_btn.clicked.connect(self.word_count)
        h.addWidget(self.count_btn)
        self.status = QLabel()
        self.status.setObjectName("Muted")
        h.addWidget(self.status)
        h.addStretch(1)
        self.lang_label = QLabel()
        self.lang_label.setObjectName("Muted")
        self.lang_label.setToolTip(tr("Ngôn ngữ văn bản (đoán từ nội dung)"))
        h.addWidget(self.lang_label)
        self.commands.current_tab = tr("Thanh trạng thái")
        spell = self.commands.add("status.spell", tr("Chính tả"), None, "✓", status=Status.NOT_IMPLEMENTED,
                                  note=tr("Chưa có từ điển kiểm tra chính tả tích hợp (tiếng Việt/tiếng Anh)."),
                                  edit=False)
        spell_btn = QToolButton()
        spell_btn.setAutoRaise(True)
        spell_btn.setDefaultAction(spell)
        spell_btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        h.addWidget(spell_btn)
        h.addSpacing(8)
        for act, icon in ((self.act_page_view, "page"), (self.act_web_view, "web"), (self.act_read, "book")):
            b = QToolButton()
            b.setAutoRaise(True)
            b.setCheckable(True)
            b.setIcon(line_icon(icon))
            b.setToolTip(act.text())
            b.setChecked(act.isChecked())
            b.clicked.connect(lambda _c=False, a=act: a.trigger())
            act.toggled.connect(b.setChecked)
            h.addWidget(b)
        h.addSpacing(8)
        out = QToolButton()
        out.setAutoRaise(True)
        out.setIcon(line_icon("minus"))
        out.setToolTip(tr("Thu nhỏ") + " (Ctrl+Alt+-)")
        out.clicked.connect(lambda: self.zoom_step(-1))
        h.addWidget(out)
        self.zoom_btn = QToolButton()
        self.zoom_btn.setAutoRaise(True)
        self.zoom_btn.setText(tr("Thu phóng {v}%", v=100))
        self.zoom_btn.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        zm = QMenu(self.zoom_btn)
        for z in (0.5, 0.75, 1.0, 1.25, 1.5, 2.0):
            zm.addAction(f"{round(z * 100)}%", lambda z=z: self.set_zoom(z))
        zm.addSeparator()
        zm.addAction(tr("Vừa chiều rộng"), self.zoom_fit_width)
        zm.addAction(tr("Vừa trang"), self.zoom_fit_page)
        self.zoom_btn.setMenu(zm)
        h.addWidget(self.zoom_btn)
        self.zoom_slider = QSlider(Qt.Orientation.Horizontal)
        self.zoom_slider.setRange(50, 300)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setFixedWidth(110)
        self.zoom_slider.setToolTip(tr("Kéo để thu phóng"))
        self.zoom_slider.valueChanged.connect(lambda v: abs(v / 100 - self.zoom) > 0.004 and self.set_zoom(v / 100))
        h.addWidget(self.zoom_slider)
        inn = QToolButton()
        inn.setAutoRaise(True)
        inn.setIcon(line_icon("plus"))
        inn.setToolTip(tr("Phóng to") + " (Ctrl+Alt+=)")
        inn.clicked.connect(lambda: self.zoom_step(1))
        h.addWidget(inn)
        bar.setFixedHeight(28)
        return bar

    def set_full_screen(self, on: bool) -> None:
        win = self.window()
        if on:
            self._was_maximized = win.isMaximized()
            win.showFullScreen()
            self.statusMessage.emit(tr("Nhấn F11 để thoát toàn màn hình"))
        else:
            win.showMaximized() if getattr(self, "_was_maximized", False) else win.showNormal()

    def set_nav_visible(self, on: bool) -> None:
        if on:
            self.show_left("headings")
        elif self.left_panel.current == "headings":
            self.show_left(None)

    def show_left(self, kind: str | None) -> None:
        """Open a page of the left side bar (search, navigation, headings, comments, pages) or close it."""
        for k, b in self.left_buttons.items():
            b.setChecked(k == kind)
        self.left_panel.show_kind(kind)
        on = kind == "headings"
        if hasattr(self, "act_nav") and self.act_nav.isChecked() != on:
            self.act_nav.setChecked(on)

    def refresh_nav(self) -> None:
        self.nav.clear()
        parents: dict[int, QTreeWidgetItem] = {}
        for level, text, block in text_tools.headings(self.data.qdoc, 6):
            item = QTreeWidgetItem([text])
            item.setData(0, Qt.ItemDataRole.UserRole, block.position())
            parent = next((parents[lv] for lv in range(level - 1, 0, -1) if lv in parents), None)
            (parent.addChild(item) if parent else self.nav.addTopLevelItem(item))
            parents[level] = item
            for lv in [k for k in parents if k > level]:
                del parents[lv]
        self.nav.expandAll()
        if not self.nav.topLevelItemCount():
            item = QTreeWidgetItem([tr("(Chưa có tiêu đề)")])
            item.setDisabled(True)
            self.nav.addTopLevelItem(item)

    def _nav_go(self, item: QTreeWidgetItem) -> None:
        pos = item.data(0, Qt.ItemDataRole.UserRole)
        if pos is None:
            return
        cur = self.editor.textCursor()
        cur.setPosition(min(int(pos), self.data.qdoc.characterCount() - 1))
        self.editor.setTextCursor(cur)
        self.editor.ensureCursorVisible()
        self.editor.setFocus()

    def set_eye_care(self, on: bool) -> None:
        self.eye_care = on
        self.apply_page_view()

    # ----------------------------------------------------------------- tools
    def remove_empty_paragraphs(self) -> None:
        n = text_tools.remove_empty_paragraphs(self.data.qdoc)
        self.statusMessage.emit(tr("Đã xóa {n} đoạn trống", n=n))

    def collapse_spaces(self) -> None:
        n = text_tools.collapse_spaces(self.data.qdoc)
        self.statusMessage.emit(tr("Đã sửa {n} chỗ thừa khoảng trắng", n=n))

    def line_breaks_to_paragraphs(self) -> None:
        n = text_tools.line_breaks_to_paragraphs(self.data.qdoc)
        self.statusMessage.emit(tr("Đã đổi {n} ngắt dòng thành ngắt đoạn", n=n))

    # ------------------------------------------------ 1.4 controller commands
    def _refresh_left_live(self) -> None:
        if self.left_panel.current in ("navigation", "headings", "comments"):
            self.left_panel.refresh()

    def window_call(self, method: str, *args) -> None:
        """Run a main-window command (new, open, settings...) when the tab lives in the MiniOffice window."""
        win = self.window()
        fn = getattr(win, method, None)
        if callable(fn):
            fn(*args)
        else:
            self.statusMessage.emit(tr("Lệnh này cần cửa sổ chính MiniOffice"))

    def select_range(self, start: int, end: int) -> None:
        cur = QTextCursor(self.data.qdoc)
        last = self.data.qdoc.characterCount() - 1
        cur.setPosition(min(start, last))
        cur.setPosition(min(end, last), QTextCursor.MoveMode.KeepAnchor)
        self.editor.setTextCursor(cur)
        self.editor.ensureCursorVisible()
        self.editor.setFocus()

    def describe_object(self, name: str) -> str:
        session = self.data.session
        if name in session.specs:
            return iobj.spec_label(session.specs[name])
        if name in session.objects:
            obj = session.objects[name]
            return obj.label or tr("Đối tượng")
        if name in session.images:
            return tr("Ảnh: {v}", v=session.images[name].filename)
        return tr("Ảnh")

    def show_replace(self) -> None:
        self.show_find()
        if self.find_dialog is not None and hasattr(self.find_dialog, "replace_edit"):
            self.find_dialog.replace_edit.setFocus()

    def set_table_borders(self, on: bool) -> None:
        table = user_table(self.editor.textCursor())
        if table is None:
            QMessageBox.information(self, tr("Đường viền"), tr("Hãy đặt con trỏ trong một bảng."))
            return
        tf = table.format()
        tf.setBorder(1 if on else 0)
        tf.setBorderStyle(QTextFrameFormat.BorderStyle.BorderStyle_Solid if on
                          else QTextFrameFormat.BorderStyle.BorderStyle_None)
        table.setFormat(tf)

    def document_properties(self) -> None:
        dlg = wd.PropertiesDialog(self.data.session.core, self._stats_rows(), self)
        if dlg.exec() and not self.editor.isReadOnly():
            new = dlg.values()
            if new != self.data.session.core:
                self.data.session.core.update(new)
                self.data.session.core_changed = True
                self.data.qdoc.setModified(True)

    def _stats_rows(self) -> list[tuple[str, str]]:
        text = self.data.qdoc.toPlainText().replace("\u00ad", "")
        words = len(re.findall(r"\w+", text))
        pages = writer_io.block_pages(self.data.qdoc, self.data.session.page)[0]
        rows = [(tr("Vị trí"), str(self.path) if self.path else tr("Chưa lưu")),
                (tr("Định dạng"), self.source_format.value.upper()),
                (tr("Số trang"), str(pages)), (tr("Số từ"), str(words)), (tr("Số ký tự"), str(len(text))),
                (tr("Số đoạn"), str(self.data.qdoc.blockCount()))]
        if self.path and self.path.exists():
            import datetime as _dt

            st = self.path.stat()
            rows.append((tr("Kích thước file"), f"{st.st_size / 1024:.1f} KB"))
            rows.append((tr("Sửa lần cuối"), _dt.datetime.fromtimestamp(st.st_mtime).strftime("%d/%m/%Y %H:%M")))
        return rows

    # draw
    def draw_tool(self, key: str) -> None:
        from minioffice.modules.writer import drawing

        if key == "select" or self.editor.isReadOnly():
            self.editor.setFocus()
            return
        dlg = drawing.InkDialog(None, key, self.draw_color, self.draw_width, self)
        if dlg.exec() and dlg.spec().get("strokes"):
            self.insert_spec(dlg.spec())
        if hasattr(self, "draw_actions"):
            self.draw_actions["select"].setChecked(True)

    def set_draw_color(self, color: QColor) -> None:
        self.draw_color = color.name().upper()

    def set_draw_width(self, width: float) -> None:
        self.draw_width = int(width)

    # comments
    def _comment_at_cursor(self) -> int | None:
        cur = self.editor.textCursor()
        pos = cur.selectionStart() if cur.hasSelection() else cur.position()
        for cid, spans in text_tools.comment_spans(self.data.qdoc).items():
            if any(a <= pos <= b for a, b in spans):
                return cid
        return None

    def reply_comment(self) -> None:
        import datetime as _dt

        if self.editor.isReadOnly():
            return
        cid = self._comment_at_cursor()
        if cid is None:
            QMessageBox.information(self, tr("Trả lời"), tr("Đặt con trỏ vào đoạn có nhận xét (chữ tô vàng) để trả lời."))
            return
        c = self.data.session.comments[cid]
        author, _ini = self._author()
        dlg = wd.CommentDialog(c.text, "", author, self)
        dlg.setWindowTitle(tr("Trả lời nhận xét"))
        if dlg.exec() and dlg.value():
            stamp = _dt.datetime.now().strftime("%d/%m/%Y %H:%M")
            c.text = f"{c.text}\n↳ {author} ({stamp}): {dlg.value()}"
            self.data.qdoc.setModified(True)
            self.refresh_comments()

    def delete_current_comment(self) -> None:
        cid = self._comment_at_cursor()
        if cid is None:
            QMessageBox.information(self, tr("Xóa nhận xét"), tr("Đặt con trỏ vào đoạn có nhận xét (chữ tô vàng)."))
            return
        self.delete_comment(cid)

    # protection
    def set_restrict_editing(self, on: bool) -> None:
        self.data.session.restrict_editing = bool(on)
        self.data.session.restrict_changed = True
        self.data.qdoc.setModified(True)
        self.statusMessage.emit(tr("Khi lưu DOCX, file sẽ được đánh dấu chỉ đọc cho Word") if on
                                else tr("Đã bỏ đánh dấu chỉ đọc"))

    def security_info(self) -> None:
        rows = [
            tr("Không chạy macro: macro VBA trong file chỉ được giữ nguyên, không bao giờ thực thi."),
            tr("Không gửi dữ liệu ra ngoài: Trợ lý AI mặc định tắt; khi bật, chỉ gửi phần bạn xem trước và bấm Gửi."),
            tr("Không tự tải plugin, không tự mở liên kết khi chưa xác nhận."),
            tr("Sao lưu file cũ trước khi ghi đè; khóa API không ghi vào nhật ký."),
            tr("Đánh dấu chỉ đọc cho Word: {v}", v=tr("bật") if self.data.session.restrict_editing else tr("tắt")),
            tr("Mật khẩu/mã hóa file: chưa hỗ trợ."),
        ]
        QMessageBox.information(self, tr("Bảo mật tài liệu"), "• " + "\n• ".join(rows))

    def plugin_manager(self) -> None:
        wd.PluginDialog(self).exec()

    # ai
    def ai_action(self, key: str) -> None:
        win = self.window()
        if hasattr(win, "ai_run"):
            win.ai_run(key)
        else:
            self._toggle_ai()

    # layout
    def set_paragraph_value(self, key: str, value: float) -> None:
        if self._syncing or self.editor.isReadOnly():
            return
        bf = QTextBlockFormat()
        if key == "left":
            bf.setLeftMargin(value * 96 / 2.54)
        elif key == "right":
            bf.setRightMargin(value * 96 / 2.54)
        elif key == "before":
            bf.setTopMargin(value * 96 / 72)
        else:
            bf.setBottomMargin(value * 96 / 72)
        self.editor.textCursor().mergeBlockFormat(bf)

    def rotate_picture(self, how) -> None:
        from PySide6.QtGui import QTransform

        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
        fmt = cur.charFormat()
        name = fmt.toImageFormat().name() if fmt.isImageFormat() else ""
        entry = self.data.session.images.get(name)
        if entry is None or name in self.data.session.specs:
            QMessageBox.information(self, tr("Xoay"), tr("Hãy chọn một ảnh (bấm ngay trước ảnh rồi Shift+→)."))
            return
        img = QImage.fromData(entry.blob)
        if img.isNull():
            return
        if how in (90, -90):
            img = img.transformed(QTransform().rotate(how))
        else:
            img = img.mirrored(how == "h", how == "v")
        imf = fmt.toImageFormat()
        w, h = imf.width(), imf.height()
        if how in (90, -90):
            w, h = h, w
        self.insert_qimage_at(cur, img, entry.filename, w, h)

    def insert_qimage_at(self, cur: QTextCursor, img: QImage, filename: str, w: float, h: float) -> None:
        from minioffice.modules.writer.docx_writer import _image_png_bytes

        name = f"{NEW_IMG_PREFIX}{self.data.session.next_id()}"
        self.data.session.images[name] = ImageEntry(_image_png_bytes(img), filename, None, w, h)
        self.data.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), img)
        fmt = QTextImageFormat()
        fmt.setName(name)
        fmt.setWidth(w)
        fmt.setHeight(h)
        cur.setCharFormat(fmt)

    # view
    def set_draft(self, on: bool) -> None:
        self.draft = bool(on)
        self.web_layout = bool(on)
        if not on:
            self.act_page_view.setChecked(True)
        self.apply_page_view()

    def set_gridlines(self, on: bool) -> None:
        self.gridlines = bool(on)
        self.editor.overlay.update()

    def set_ribbon_hidden(self, on: bool) -> None:
        self.ribbon.set_collapsed(bool(on))
        if hasattr(self, "act_hide_ribbon") and self.act_hide_ribbon.isChecked() != bool(on):
            self.act_hide_ribbon.setChecked(bool(on))

    # --------------------------------------------------- insert tab objects
    def insert_text_at_cursor(self, text: str) -> None:
        if not self.editor.isReadOnly():
            self.editor.textCursor().insertText(text, self.editor.currentCharFormat())

    def insert_line_break(self) -> None:
        self.insert_text_at_cursor("\u2028")

    def insert_image_clipboard(self) -> None:
        if self.editor.isReadOnly():
            return
        img = QApplication.clipboard().image()
        if img.isNull():
            QMessageBox.information(self, tr("Chèn hình"), tr("Bộ nhớ tạm không có hình ảnh. Hãy sao chép (Ctrl+C) "
                                                               "một hình ảnh trước."))
            return
        self.insert_qimage(img, "clipboard.png")

    def _point_size(self) -> float:
        size = self.editor.currentCharFormat().fontPointSize()
        return size if size > 0 else (self.data.qdoc.defaultFont().pointSizeF() or 11)

    def _add_preview(self, img: QImage, prefix: str) -> str:
        name = f"{prefix}{self.data.session.next_id()}"
        self.data.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), img)
        return name

    def _image_fmt(self, name: str, img: QImage, tip: str = "", middle: bool = False) -> QTextImageFormat:
        w, h = iobj.display_size(img)
        fmt = QTextImageFormat()
        fmt.setName(name)
        fmt.setWidth(w)
        fmt.setHeight(h)
        if tip:
            fmt.setToolTip(tip)
        if middle:
            fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignMiddle)
        return fmt

    def insert_object(self, kind: str, sub=None) -> None:
        """Shape / SmartArt / chart / text art: edit the settings, then insert the drawing."""
        if self.editor.isReadOnly():
            return
        dlg = iobj.ObjectDialog(iobj.default_spec(kind, sub), self)
        if dlg.exec():
            self.insert_spec(dlg.spec())

    def insert_spec(self, spec: dict, cur: QTextCursor | None = None) -> str:
        """Draw *spec* and insert it at the caret, or replace the object selected by *cur*."""
        from minioffice.modules.writer.docx_writer import _image_png_bytes

        img = iobj.render_spec(spec)
        name = self._add_preview(img, NEW_IMG_PREFIX)
        w, h = iobj.display_size(img)
        max_w = self.data.session.page.body_width_px - 10
        if w > max_w:
            h, w = h * max_w / w, max_w
        self.data.session.images[name] = ImageEntry(_image_png_bytes(img), f"{spec['kind']}.png", None, w, h)
        self.data.session.specs[name] = spec
        fmt = self._image_fmt(name, img, iobj.spec_label(spec) + " — " + tr("nhấp đúp để sửa"))
        fmt.setWidth(w)
        fmt.setHeight(h)
        if cur is not None:
            cur.setCharFormat(fmt)
        else:
            self.editor.textCursor().insertImage(fmt)
        self.statusMessage.emit(tr("Đã chèn {v}", v=iobj.spec_label(spec)))
        return name

    def _object_cursor(self, name: str) -> QTextCursor | None:
        """A cursor selecting the object character named *name*."""
        block = self.data.qdoc.begin()
        while block.isValid():
            it = block.begin()
            while not it.atEnd():
                frag = it.fragment()
                cf = frag.charFormat()
                if cf.isImageFormat() and cf.toImageFormat().name() == name:
                    cur = QTextCursor(self.data.qdoc)
                    cur.setPosition(frag.position())
                    cur.setPosition(frag.position() + 1, QTextCursor.MoveMode.KeepAnchor)
                    return cur
                it += 1
            block = block.next()
        return None

    def edit_object(self, name: str) -> bool:
        """Open the editor of the object *name* (drawing, equation, content control). False if it has none."""
        cur = self._object_cursor(name)
        if cur is None:
            return False
        session = self.data.session
        if name in session.specs and session.specs[name].get("kind") == "ink":
            from minioffice.modules.writer import drawing

            dlg = drawing.InkDialog(session.specs[name], "pen", self.draw_color, self.draw_width, self)
            if dlg.exec():
                self.insert_spec(dlg.spec(), cur)
            return True
        if name in session.specs:
            dlg = iobj.ObjectDialog(session.specs[name], self)
            if dlg.exec():
                self.insert_spec(dlg.spec(), cur)
            return True
        obj = session.objects.get(name)
        if obj is None:
            return False
        local = etree.QName(obj.element).localname if isinstance(obj.element.tag, str) else ""
        if local in ("oMath", "oMathPara"):
            from minioffice.modules.writer import equation

            node = equation.from_omml(obj.element)
            if node is None:
                return False
            self.insert_equation(equation.to_source(node), cur)
            return True
        if iobj.control_info(obj.element) is not None:
            self.activate_control(name)
            return True
        return False

    def insert_equation(self, source: str | None = None, cur: QTextCursor | None = None) -> None:
        from minioffice.modules.writer import equation

        if self.editor.isReadOnly():
            return
        dlg = iobj.EquationDialog(source or "", self._point_size(), self)
        if not dlg.exec():
            return
        try:
            node = dlg.node()
        except equation.ParseError:
            return
        img = equation.render(node, self._point_size())
        name = self.data.session.keep_object("pchild", equation.to_omml(node), tr("Phương trình"))
        self.data.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), img)
        fmt = self._image_fmt(name, img, tr("Phương trình (nhấp đúp để sửa)"), middle=True)
        if cur is not None:
            cur.setCharFormat(fmt)
        else:
            self.editor.textCursor().insertImage(fmt)
        self.statusMessage.emit(tr("Đã chèn phương trình (lưu dạng phương trình Word trong DOCX)"))

    def _field_value(self, code: str) -> str:
        import datetime as _dt
        import getpass

        now = _dt.datetime.now()
        if code == "PAGE":
            total, pages = writer_io.block_pages(self.data.qdoc, self.data.session.page)
            n = self.editor.textCursor().blockNumber()
            return str(pages[n] if n < len(pages) else 1)
        if code == "NUMPAGES":
            return str(writer_io.block_pages(self.data.qdoc, self.data.session.page)[0])
        if code == "DATE":
            return now.strftime("%d/%m/%Y")
        if code == "TIME":
            return now.strftime("%H:%M")
        if code in ("AUTHOR", "USERNAME"):
            try:
                return getpass.getuser()
            except Exception:  # noqa: BLE001
                return "MiniOffice"
        if code == "FILENAME":
            return self.path.name if self.path else tr("Chưa lưu")
        if code == "TITLE":
            return self.path.stem if self.path else tr("Chưa có tiêu đề")
        return ""

    def insert_field(self, code: str | None = None) -> None:
        if self.editor.isReadOnly():
            return
        if code is None:
            dlg = iobj.FieldDialog(self)
            if not dlg.exec():
                return
            code = dlg.code()
        value = self._field_value(code)
        el = iobj.build_field(code, value)
        font = self.editor.currentCharFormat().font()
        img = iobj.text_image(value, font)
        name = self.data.session.keep_object("pchild", el, tr("Trường: {v}", v=code))
        self.data.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), img)
        fmt = self._image_fmt(name, img, tr("Trường {code}: Word cập nhật giá trị khi mở/in (F9)", code=code))
        fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignBaseline)
        self.editor.textCursor().insertImage(fmt)

    def insert_control(self, kind: str) -> None:
        if self.editor.isReadOnly():
            return
        items = None
        title = ""
        if kind == "dropdown":
            dlg = iobj.ItemsDialog("", [tr("Lựa chọn 1"), tr("Lựa chọn 2"), tr("Lựa chọn 3")], self)
            if not dlg.exec():
                return
            title, items = dlg.values()
            if not items:
                return
        el = iobj.build_control(kind, title=title, items=items)
        self._put_control(el, None)
        self.statusMessage.emit(tr("Đã chèn điều khiển nội dung: {v}. Bấm vào để chọn/nhập giá trị.",
                                   v=iobj.CONTROLS[kind]))

    def _put_control(self, el, cur: QTextCursor | None) -> None:
        img = iobj.control_image(el, self.editor.currentCharFormat().font() if cur is None else cur.charFormat().font())
        name = self.data.session.keep_object("pchild", el, tr("Điều khiển nội dung"))
        self.data.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), img)
        fmt = self._image_fmt(name, img, tr("Điều khiển nội dung: bấm để chọn/nhập giá trị"))
        fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignBaseline)
        if cur is not None:
            cur.setCharFormat(fmt)
        else:
            self.editor.textCursor().insertImage(fmt)

    def is_control(self, name: str) -> bool:
        obj = self.data.session.objects.get(name)
        return obj is not None and iobj.control_info(obj.element) is not None

    def activate_control(self, name: str) -> bool:
        """Change the value of the content control *name* (toggle, pick, date, text)."""
        import copy as _copy
        import datetime as _dt

        obj = self.data.session.objects.get(name)
        info = iobj.control_info(obj.element) if obj is not None else None
        cur = self._object_cursor(name)
        if info is None or cur is None or self.editor.isReadOnly():
            return False
        el = _copy.deepcopy(obj.element)
        kind = info["type"]
        if kind == "checkbox":
            iobj.set_checkbox(el, not info["checked"])
        elif kind == "dropdown":
            menu = QMenu(self)
            for display, _value in info["items"]:
                menu.addAction(display)
            rect = self.editor.cursorRect(cur)
            chosen = menu.exec(self.editor.viewport().mapToGlobal(rect.bottomLeft()))
            if chosen is None:
                return True
            iobj.set_control_text(el, chosen.text())
        elif kind == "date":
            from PySide6.QtWidgets import QCalendarWidget

            dlg = QDialog(self)
            dlg.setWindowTitle(iobj.CONTROLS["date"])
            lay = QVBoxLayout(dlg)
            cal = QCalendarWidget()
            if info.get("full"):
                try:
                    d = _dt.date.fromisoformat(info["full"][:10])
                    from PySide6.QtCore import QDate

                    cal.setSelectedDate(QDate(d.year, d.month, d.day))
                except ValueError:
                    pass
            cal.activated.connect(dlg.accept)
            lay.addWidget(cal)
            bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            bb.accepted.connect(dlg.accept)
            bb.rejected.connect(dlg.reject)
            lay.addWidget(bb)
            if not dlg.exec():
                return True
            q = cal.selectedDate()
            iobj.set_date(el, _dt.date(q.year(), q.month(), q.day()), info.get("fmt") or "dd/MM/yyyy")
        else:
            text, ok = QInputDialog.getText(self, iobj.CONTROLS["text"], tr("Nội dung:"),
                                            text="" if info.get("placeholder") else info["text"])
            if not ok:
                return True
            iobj.set_control_text(el, text)
        self._put_control(el, cur)
        return True

    def insert_text_box(self, style: str = "border") -> None:
        if self.editor.isReadOnly():
            return
        tf = QTextTableFormat()
        tf.setBorder(1.5 if style != "shade" else 0.75)
        tf.setBorderBrush(QBrush(QColor({"border": "#404040", "shade": "#9DB3D6", "accent": "#2F5597"}[style])))
        tf.setBorderCollapse(True)
        tf.setCellPadding(8)
        tf.setCellSpacing(0)
        tf.setWidth(QTextLength(QTextLength.Type.PercentageLength, 60 if style != "accent" else 100))
        if style == "shade":
            tf.setBackground(QBrush(QColor("#EEF3FB")))
        elif style == "accent":
            tf.setBackground(QBrush(QColor("#FFF8E1")))
        cur = self.editor.textCursor()
        table = cur.insertTable(1, 1, tf)
        cell_cur = table.cellAt(0, 0).firstCursorPosition()
        cell_cur.insertText(tr("Nhập nội dung hộp chữ"))
        cell_cur.movePosition(QTextCursor.MoveOperation.StartOfBlock, QTextCursor.MoveMode.KeepAnchor)
        self.editor.setTextCursor(cell_cur)
        self.statusMessage.emit(tr("Đã chèn hộp chữ (khung một ô, lưu trong DOCX dưới dạng bảng)"))

    def insert_text_from_file(self) -> None:
        from minioffice.office_compatibility.document_importer import import_document

        if self.editor.isReadOnly():
            return
        path, _ = QFileDialog.getOpenFileName(self, tr("Chèn văn bản từ file"), "",
                                              tr("Văn bản (*.docx *.doc *.odt *.rtf *.txt *.md *.html *.htm)"))
        if not path:
            return
        try:
            imported = import_document(Path(path))
            payload = imported.payload
            if not isinstance(payload, writer_io.WriterData):
                raise ValueError(tr("File này không phải văn bản."))
        except Exception as exc:  # noqa: BLE001 - damaged / unsupported files are reported, never crash
            QMessageBox.warning(self, tr("Chèn văn bản từ file"), tr("Không đọc được file: {v}", v=str(exc)))
            return
        n = text_tools.merge_document(self.editor.textCursor(), payload.qdoc, payload.session, self.data.session)
        self.statusMessage.emit(tr("Đã chèn nội dung từ {name}", name=Path(path).name) +
                                (tr(" ({n} đối tượng không chèn được đã được bỏ qua)", n=n) if n else ""))

    # --------------------------------------------------------------- comments
    def _author(self) -> tuple[str, str]:
        import getpass

        try:
            name = getpass.getuser() or "MiniOffice"
        except Exception:  # noqa: BLE001
            name = "MiniOffice"
        initials = "".join(w[0] for w in re.split(r"[\s._-]+", name) if w)[:3].upper() or "MO"
        return name, initials

    def add_comment(self) -> None:
        import datetime as _dt

        if self.editor.isReadOnly():
            return
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.SelectionType.WordUnderCursor)
        if not cur.selectedText().strip():
            QMessageBox.information(self, tr("Nhận xét"), tr("Hãy chọn đoạn văn bản cần nhận xét."))
            return
        author, initials = self._author()
        dlg = wd.CommentDialog(cur.selectedText().replace("\u2029", " "), "", author, self)
        if not dlg.exec() or not dlg.value():
            return
        cid = self.data.session.next_id()
        self.data.session.comments[cid] = Comment(author, initials, dlg.value(),
                                                  _dt.datetime.now(_dt.timezone.utc).isoformat(timespec="seconds"))
        fmt = QTextCharFormat()
        fmt.setProperty(PROP_COMMENT, cid)
        cur.mergeCharFormat(fmt)
        self.editor.setTextCursor(cur)
        self.show_left("comments")
        self.refresh_comments()
        self.statusMessage.emit(tr("Đã thêm nhận xét"))

    def edit_comment(self, cid: int) -> None:
        c = self.data.session.comments.get(cid)
        if c is None or self.editor.isReadOnly():
            return
        spans = text_tools.comment_spans(self.data.qdoc).get(cid, [])
        quote = ""
        if spans:
            cur = QTextCursor(self.data.qdoc)
            cur.setPosition(spans[0][0])
            cur.setPosition(spans[-1][1], QTextCursor.MoveMode.KeepAnchor)
            quote = cur.selectedText().replace("\u2029", " ")
        dlg = wd.CommentDialog(quote, c.text, c.author, self)
        if dlg.exec() and dlg.value():
            c.text = dlg.value()
            self.data.qdoc.setModified(True)
            self.refresh_comments()

    def delete_comment(self, cid: int) -> None:
        if self.editor.isReadOnly():
            return
        text_tools.clear_comment(self.data.qdoc, cid)
        self.data.session.comments.pop(cid, None)
        self.data.qdoc.setModified(True)
        self.refresh_comments()

    def delete_all_comments(self) -> None:
        if self.editor.isReadOnly():
            return
        for cid in list(text_tools.comment_spans(self.data.qdoc)):
            self.delete_comment(cid)
        self.data.session.comments.clear()
        self.refresh_comments()

    def goto_comment(self, cid: int) -> None:
        spans = text_tools.comment_spans(self.data.qdoc).get(cid, [])
        if not spans:
            return
        cur = QTextCursor(self.data.qdoc)
        cur.setPosition(spans[0][0])
        cur.setPosition(spans[-1][1], QTextCursor.MoveMode.KeepAnchor)
        self.editor.setTextCursor(cur)
        self.editor.ensureCursorVisible()

    def refresh_comments(self) -> None:
        """Highlight commented text and refresh the comments panel."""
        sels = []
        if self.data.session.comments:
            for cid, spans in text_tools.comment_spans(self.data.qdoc).items():
                if cid not in self.data.session.comments:
                    continue
                for start, end in spans:
                    sel = QTextEdit.ExtraSelection()
                    sel.cursor = QTextCursor(self.data.qdoc)
                    sel.cursor.setPosition(start)
                    sel.cursor.setPosition(end, QTextCursor.MoveMode.KeepAnchor)
                    sel.format.setBackground(QColor(255, 214, 102, 110))
                    sel.format.setUnderlineStyle(QTextCharFormat.UnderlineStyle.DotLine)
                    sel.format.setUnderlineColor(QColor("#C55A11"))
                    sels.append(sel)
        self.editor.setExtraSelections(sels)
        left = getattr(self, "left_panel", None)
        if left is not None and not left.isHidden() and left.current == "comments":
            left.refresh()

    # ------------------------------------------------------------ inserts
    def insert_image(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, tr('Chèn hình ảnh'), "",
                                              tr('Hình ảnh (*.png *.jpg *.jpeg *.gif *.bmp *.tif *.tiff)'))
        if not path:
            return
        try:
            blob = Path(path).read_bytes()
        except OSError as exc:
            QMessageBox.warning(self, tr('Chèn hình'), str(exc))
            return
        img = QImage.fromData(blob)
        if img.isNull():
            QMessageBox.warning(self, tr('Chèn hình'), tr('Không đọc được file hình ảnh.'))
            return
        self.insert_qimage(img, Path(path).name, blob)

    def insert_qimage(self, img: QImage, filename: str, blob: bytes | None = None) -> None:
        from minioffice.modules.writer.docx_writer import _image_png_bytes

        if blob is None:
            blob = _image_png_bytes(img)
        name = f"{NEW_IMG_PREFIX}{self.data.session.next_id()}"
        w, h = iobj.display_size(img)
        max_w = self.data.session.page.body_width_px - 10
        if w > max_w:
            h = h * max_w / w
            w = max_w
        self.data.session.images[name] = ImageEntry(blob, filename, None, w, h)
        self.data.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), img)
        fmt = QTextImageFormat()
        fmt.setName(name)
        fmt.setWidth(w)
        fmt.setHeight(h)
        self.editor.textCursor().insertImage(fmt)

    def resize_image(self, cur: QTextCursor) -> bool:
        fmt = cur.charFormat().toImageFormat()
        name = fmt.name()
        if self.edit_object(name):
            return True
        if name in self.data.session.objects:
            obj = self.data.session.objects[name]
            QMessageBox.information(self, tr('Đối tượng được giữ nguyên'),
                                    tr('{v}\n\nMiniWriter chưa chỉnh sửa được đối tượng này, nhưng sẽ giữ nguyên nó khi lưu DOCX. Bạn có thể xóa hoặc di chuyển nó cùng văn bản.', v=obj.label or tr('Trường (field)')))
            return True
        dlg = QDialog(self)
        dlg.setWindowTitle(tr('Kích thước hình ảnh'))
        form = QFormLayout(dlg)
        ws, hs = QSpinBox(), QSpinBox()
        for s in (ws, hs):
            s.setRange(8, 4000)
            s.setSuffix(" px")
        ws.setValue(int(fmt.width() or 100))
        hs.setValue(int(fmt.height() or 100))
        ratio = (fmt.height() / fmt.width()) if fmt.width() else 1
        ws.valueChanged.connect(lambda v: hs.setValue(int(v * ratio)))
        form.addRow(tr('Rộng:'), ws)
        form.addRow(tr('Cao:'), hs)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        form.addRow(bb)
        if dlg.exec():
            if not cur.hasSelection():
                cur.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
            fmt.setWidth(ws.value())
            fmt.setHeight(hs.value())
            cur.setCharFormat(fmt)
        return True

    def insert_table(self) -> None:
        dlg = QDialog(self)
        dlg.setWindowTitle(tr('Chèn bảng'))
        form = QFormLayout(dlg)
        rows, cols = QSpinBox(), QSpinBox()
        rows.setRange(1, 500)
        cols.setRange(1, 63)
        rows.setValue(3)
        cols.setValue(3)
        form.addRow(tr('Số hàng:'), rows)
        form.addRow(tr('Số cột:'), cols)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        form.addRow(bb)
        if not dlg.exec():
            return
        self.insert_table_size(rows.value(), cols.value())

    def table_op(self, op: str) -> None:
        cur = self.editor.textCursor()
        table = user_table(cur)
        if table is None:
            return
        cell = table.cellAt(cur)
        r, c = cell.row(), cell.column()
        if op == "row_below":
            table.insertRows(r + cell.rowSpan(), 1)
        elif op == "row_above":
            table.insertRows(r, 1)
        elif op == "col_right":
            table.insertColumns(c + cell.columnSpan(), 1)
        elif op == "col_left":
            table.insertColumns(c, 1)
        elif op == "del_row":
            table.removeRows(r, 1)  # removing the last row removes the table
        elif op == "del_col":
            table.removeColumns(c, 1)
        elif op == "del_table":
            sel = QTextCursor(self.data.qdoc)
            sel.setPosition(table.firstPosition() - 1)
            sel.setPosition(table.lastPosition() + 1, QTextCursor.MoveMode.KeepAnchor)
            sel.removeSelectedText()
        elif op == "distribute_cols":
            wtables.distribute_columns(table)
        elif op.startswith("valign_"):
            wtables.set_vertical_alignment(table, cur, op[7:])
            wtables.mark_edited(table)
        elif op == "merge":
            if cur.hasSelection():
                table.mergeCells(cur)
            else:
                self.statusMessage.emit(tr('Hãy chọn nhiều ô để gộp'))
        elif op == "split":
            table.splitCell(r, c, 1, 1)
        elif op == "bg":
            color = QColorDialog.getColor(QColor("#FFFFFF"), self, tr('Màu nền ô'))
            if color.isValid():
                fmt = cell.format().toTableCellFormat()
                fmt.setBackground(QBrush(color))
                cell.setFormat(fmt)

    # ------------------------------------------------------------ table tools (1.5)
    # ------------------------------------------------------------ header & footer editing on the page
    HF_FIELD_LABELS = (("PAGE", "Số trang"), ("NUMPAGES", "Tổng số trang"), ("DATE", "Ngày hiện tại"),
                       ("TIME", "Giờ hiện tại"), ("TITLE", "Tiêu đề tài liệu"), ("AUTHOR", "Tác giả"),
                       ("FILENAME", "Tên file"))

    def _register_hf_commands(self) -> None:
        """Commands of the contextual "Header & Footer" tab."""
        add = self.commands.add
        self.commands.current_tab = tr("Đầu trang & Chân trang")
        self.hf_page: int | None = None
        self.hf_editors: dict[str, QTextEdit] = {}
        self._hf_last = "header"
        add("hf.edit_header", tr("Sửa đầu trang"), lambda: self.edit_header_footer("header"), "▤")
        add("hf.edit_footer", tr("Sửa chân trang"), lambda: self.edit_header_footer("footer"), "▤")
        add("hf.remove_header", tr("Xóa đầu trang"), lambda: self.remove_header_footer("header"), "✕")
        add("hf.remove_footer", tr("Xóa chân trang"), lambda: self.remove_header_footer("footer"), "✕")
        add("hf.dialog", tr("Hộp thoại đầu & chân trang..."), self.header_footer_dialog, "⚙")
        add("hf.date", tr("Ngày (tự cập nhật)"), lambda: self.hf_insert("{DATE}"), "📅")
        add("hf.time", tr("Giờ (tự cập nhật)"), lambda: self.hf_insert("{TIME}"), "🕒")
        add("hf.today", tr("Ngày hôm nay (cố định)"),
            lambda: self.hf_insert(QDate.currentDate().toString("dd/MM/yyyy")), "📅")
        for code, label in self.HF_FIELD_LABELS:
            add(f"hf.field_{code.lower()}", tr(label), lambda c=code: self.hf_insert("{" + c + "}"), "{}")
        add("hf.image", tr("Ảnh"), None, "🖼", status=Status.NOT_IMPLEMENTED,
            note=tr("Đầu/chân trang của MiniWriter hiện chứa chữ và trường; chưa chèn được ảnh. Ảnh có sẵn trong "
                    "đầu/chân trang của file Word được giữ nguyên khi lưu."))
        add("hf.first_page", tr("Trang đầu khác"), lambda on: self.set_hf_flag("title_pg", on), "▣", checkable=True)
        add("hf.odd_even", tr("Trang chẵn lẻ khác"), lambda on: self.set_hf_flag("even_odd", on), "▥",
            checkable=True)
        add("hf.link_previous", tr("Liên kết với trước"), None, "🔗", status=Status.NOT_IMPLEMENTED,
            note=tr("MiniWriter soạn tài liệu như một phần (section) duy nhất nên không có phần trước để liên kết. "
                    "Đầu/chân trang của các phần sau trong file Word được giữ nguyên."))
        add("hf.close", tr("Đóng đầu & chân trang"), self.close_header_footer, "✕", tip=tr("Thoát sửa đầu/chân trang (Esc)"))

    def _page_at_y(self, y: float) -> tuple[int, str | None]:
        """(page index, "header"/"footer"/None) of viewport y."""
        g = self.page_geometry()
        if g["ph"] <= 0 or self.web_layout:
            return 0, None
        doc_y = y + g["scroll"]
        k = max(0, int(doc_y // g["ph"]))
        off = doc_y - k * g["ph"]
        if off < g["top"]:
            return k, "header"
        if off > g["ph"] - g["bottom"]:
            return k, "footer"
        return k, None

    def _caret_page(self) -> int:
        g = self.page_geometry()
        rect = self.editor.cursorRect()
        return max(0, int((rect.top() + g["scroll"]) // g["ph"])) if g["ph"] > 0 else 0

    def edit_header_footer(self, which: str = "header", page_index: int | None = None) -> None:
        """Edit the header and footer right on the page (contextual tab "Header & Footer")."""
        if self.editor.isReadOnly() or self.web_layout or not self._hf_editable():
            if self.web_layout:
                QMessageBox.information(self, tr("Đầu trang và chân trang"),
                                        tr("Hãy chuyển sang bố cục trang để sửa đầu/chân trang."))
            return
        k = self._caret_page() if page_index is None else page_index
        if self.hf_page is not None:
            self._hf_commit()
            if self.hf_page != k:
                self._hf_remove_editors()
        self.hf_page = k
        page = self.data.session.page
        if not self.hf_editors:
            from PySide6.QtGui import QTextOption

            for key in ("header", "footer"):
                ed = QTextEdit(self.editor.viewport())
                ed.setObjectName(f"HFEditor_{key}")
                ed.setAcceptRichText(False)
                ed.setFrameShape(QFrame.Shape.NoFrame)
                ed.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
                ed.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
                ed.setStyleSheet("QTextEdit { background: rgba(232,238,248,90); color: #000000;"
                                 " border: 1px dashed #7A9CCF; }")
                opt = QTextOption(Qt.AlignmentFlag.AlignHCenter)
                opt.setWrapMode(QTextOption.WrapMode.WordWrap)
                ed.document().setDefaultTextOption(opt)
                ed.document().setDocumentMargin(1)
                ed.installEventFilter(self)
                self.hf_editors[key] = ed
            self.editor.verticalScrollBar().valueChanged.connect(self._hf_place)
        for key, ed in self.hf_editors.items():
            ed.blockSignals(True)
            ed.setPlainText(page.hf_text(key, k))
            ed.blockSignals(False)
            ed.show()
        self._hf_place()
        self.commands.commands["hf.first_page"].action.setChecked(page.title_pg)
        self.commands.commands["hf.odd_even"].action.setChecked(page.even_odd)
        self._show_hf_tab(True)
        target = self.hf_editors[which]
        target.setFocus()
        c = target.textCursor()
        c.movePosition(QTextCursor.MoveOperation.End)
        target.setTextCursor(c)
        self._hf_last = which
        self.editor.overlay.update()
        variant = {"first_": tr("trang đầu"), "even_": tr("trang chẵn")}.get(
            page.hf_attr("header", k).split("header")[0], tr("các trang"))
        self.statusMessage.emit(tr("Đang sửa đầu/chân trang ({v}). Esc hoặc Đóng để quay lại văn bản.", v=variant))

    def _hf_place(self, *_a) -> None:
        if self.hf_page is None or not self.hf_editors:
            return
        from minioffice.modules.writer import writer_io

        g = self.page_geometry()
        page = self.data.session.page
        z = g["z"]
        head, foot = writer_io.header_footer_rects(page, 0, page.body_width_px)
        top = self.hf_page * g["ph"] - g["scroll"]
        font = QFont(self.data.qdoc.defaultFont())
        font.setPixelSize(max(6, round((self.data.qdoc.defaultFont().pointSizeF() - 1) * 96 / 72 * z)))
        for key, rect in (("header", head), ("footer", foot)):
            ed = self.hf_editors[key]
            ed.setFont(font)
            ed.setGeometry(int(g["left"] + rect.left() * z), int(top + rect.top() * z),
                           int(rect.width() * z), max(18, int(rect.height() * z)))

    def _hf_commit(self) -> bool:
        """Copy the editors' text into the page setup. True if something changed."""
        if self.hf_page is None or not self.hf_editors:
            return False
        page = self.data.session.page
        changed = False
        for key, ed in self.hf_editors.items():
            attr = page.hf_attr(key, self.hf_page)
            text = ed.toPlainText().rstrip()
            if getattr(page, attr) != text:
                setattr(page, attr, text)
                changed = True
        if changed:
            page.hf_changed = True
            self.data.qdoc.setModified(True)
        return changed

    def _hf_remove_editors(self) -> None:
        for ed in self.hf_editors.values():
            ed.hide()
            ed.deleteLater()
        if self.hf_editors:
            try:
                self.editor.verticalScrollBar().valueChanged.disconnect(self._hf_place)
            except (RuntimeError, TypeError):
                pass
        self.hf_editors = {}

    def close_header_footer(self) -> None:
        if self.hf_page is None:
            return
        self._hf_commit()
        self._hf_remove_editors()
        self.hf_page = None
        self._show_hf_tab(False)
        self.editor.setFocus()
        self.editor.overlay.update()
        self.statusMessage.emit(tr("Đã cập nhật đầu trang và chân trang"))

    def hf_insert(self, text: str) -> None:
        if self.hf_page is None:
            self.edit_header_footer(self._hf_last)
            if self.hf_page is None:
                return
        ed = self.hf_editors[self._hf_last]
        ed.textCursor().insertText(text)
        ed.setFocus()

    def set_hf_flag(self, attr: str, on: bool) -> None:
        if not self._hf_editable():
            return
        page = self.data.session.page
        self._hf_commit()
        setattr(page, attr, bool(on))
        page.hf_changed = True
        self.data.qdoc.setModified(True)
        if self.hf_page is not None:
            for key, ed in self.hf_editors.items():
                ed.setPlainText(page.hf_text(key, self.hf_page))
        self.editor.overlay.update()

    def set_hf_distance(self, which: str, cm: float) -> None:
        page = self.data.session.page
        if abs(getattr(page, f"{which}_mm") - cm * 10) < 0.01:
            return
        setattr(page, f"{which}_mm", cm * 10)
        page.hf_changed = True
        self.data.qdoc.setModified(True)
        self._hf_place()
        self.editor.overlay.update()

    def _show_hf_tab(self, on: bool) -> None:
        r = self.ribbon
        idx = self.hf_tab_index
        if on:
            if not r.tabs.isTabVisible(idx):
                self._tab_before_hf = r.tabs.currentIndex()
            r.tabs.setTabVisible(idx, True)
            r.tabs.setCurrentIndex(idx)
            spins = getattr(self, "hf_spins", {})
            for key, spin in spins.items():
                spin.blockSignals(True)
                spin.setValue(getattr(self.data.session.page, f"{key}_mm") / 10)
                spin.blockSignals(False)
        else:
            if r.tabs.currentIndex() == idx:
                r.tabs.setCurrentIndex(getattr(self, "_tab_before_hf", self.ribbon_index["home"]))
            r.tabs.setTabVisible(idx, False)

    # ------------------------------------------------------------ pictures (right-click menu)
    def _register_image_commands(self) -> None:
        """Commands of the picture right-click menu."""
        add = self.commands.add
        self.commands.current_tab = tr("Hình ảnh")
        p = self._on_picture
        add("image.cut", tr("Cắt"), lambda: self.editor.cut(), "✂")
        add("image.copy", tr("Sao chép"), lambda: self.editor.copy(), "⧉", edit=False)
        add("image.paste", tr("Dán"), lambda: self.editor.paste(), "📋")
        add("image.print_selection", tr("In vùng chọn"), self.print_selection, "🖨", edit=False)
        inline_note = tr("Hình đang cùng dòng chữ nên không có lớp trên/dưới. Chọn Kiểu ngắt dòng > Trước chữ hoặc "
                         "Sau chữ để hình nổi trên trang, khi đó Sắp xếp sẽ dùng được.")
        for key, label in (("front", tr("Đưa lên trên cùng")), ("back", tr("Đưa xuống dưới cùng")),
                           ("forward", tr("Đưa lên một lớp")), ("backward", tr("Đưa xuống một lớp"))):
            add(f"image.arrange_{key}", label, None, "⧉", status=Status.NOT_IMPLEMENTED, note=inline_note)
        merge_note = tr("Gộp hình (hợp, giao, trừ đường viền) chưa làm: MiniWriter vẽ hình thành ảnh nên chưa ghép "
                        "được đường viền của nhiều hình.")
        for key, label in (("union", tr("Hợp")), ("combine", tr("Kết hợp")), ("fragment", tr("Phân mảnh")),
                           ("intersect", tr("Giao")), ("subtract", tr("Trừ"))):
            add(f"image.merge_{key}", label, None, "⧓", status=Status.NOT_IMPLEMENTED, note=merge_note)
        add("image.wrap_inline", tr("Cùng dòng chữ"), lambda *_a: self._wrap_inline(), "▭", checkable=True)
        wrap_note = tr("Chữ chạy quanh hình (vuông, sát, xuyên qua, trên và dưới) chưa làm. Dùng Trước chữ / Sau chữ "
                       "để đặt hình tự do trên trang.")
        for key, label in (("square", tr("Hình vuông")), ("tight", tr("Sát")), ("through", tr("Xuyên qua")),
                           ("topbottom", tr("Trên và dưới"))):
            add(f"image.wrap_{key}", label, None, "▭", status=Status.NOT_IMPLEMENTED, note=wrap_note)
        for key, label in (("front", tr("Trước chữ")), ("behind", tr("Sau chữ"))):
            add(f"image.wrap_{key}", label, p(lambda b=(key == "behind"): self._picture_to_float(b)), "▭",
                tr("Đưa hình ra khỏi dòng chữ: kéo thả tự do, đổi kích thước, xoay"))
        for key, label, flag in (("left", tr("Căn trái"), Qt.AlignmentFlag.AlignLeft),
                                 ("center", tr("Căn giữa"), Qt.AlignmentFlag.AlignHCenter),
                                 ("right", tr("Căn phải"), Qt.AlignmentFlag.AlignRight)):
            add(f"image.align_{key}", label, p(lambda f=flag: self._align_picture(f)), "≡")
        add("image.rotate_cw", tr("Xoay phải 90°"), p(lambda: self.rotate_picture(90), photo=True), "↻")
        add("image.rotate_ccw", tr("Xoay trái 90°"), p(lambda: self.rotate_picture(-90), photo=True), "↺")
        add("image.flip_h", tr("Lật ngang"), p(lambda: self.rotate_picture("h"), photo=True), "⇋")
        add("image.flip_v", tr("Lật dọc"), p(lambda: self.rotate_picture("v"), photo=True), "⇵")
        add("image.caption", tr("Chèn chú thích"), p(lambda: self.insert_caption("figure")), "🏷")
        add("image.save_as", tr("Lưu thành ảnh..."), p(self.save_picture_as), "💾", edit=False)
        add("image.link", tr("Liên kết..."), p(self.insert_link), "🔗")
        add("image.crop_mode", tr("Cắt"), p(self.start_crop, photo=True), "⌗",
            tr("Cắt ngay trên ảnh: kéo các vạch đen, Enter để áp dụng, Esc để hủy"))
        add("image.crop_fill", tr("Lấp đầy"), p(lambda: self.layer.crop_fill_fit("fill"), photo=True), "▣",
            tr("Ảnh phủ kín khung hiện tại, phần thừa bị cắt"))
        add("image.crop_fit", tr("Vừa khít"), p(lambda: self.layer.crop_fill_fit("fit"), photo=True), "▢",
            tr("Cả ảnh nằm gọn trong khung hiện tại"))
        add("image.crop", tr("Cắt bằng hộp thoại..."), p(self.crop_picture, photo=True), "⌗")
        for key in ("1:1", "4:3", "16:9", "3:4"):
            add(f"image.crop_{key}", tr("Cắt theo tỷ lệ {v}", v=key),
                p(lambda k=key: self.crop_picture_ratio(k), photo=True), "⌗")
        add("image.crop_oval", tr("Cắt theo hình elip"), p(lambda: self.crop_picture_ratio("oval"), photo=True), "◯")
        add("image.actual_size", tr("Kích thước thực"), p(self.picture_actual_size), "⤢")
        add("image.replace_file", tr("Từ file..."), p(lambda: self.replace_picture("file"), photo=True), "🖼")
        add("image.replace_clipboard", tr("Từ bộ nhớ tạm"), p(lambda: self.replace_picture("clipboard"), photo=True),
            "📋")
        add("image.settings", tr("Cài đặt nâng cao của hình ảnh..."), p(self.picture_settings), "⚙")
        add("image.edit_object", tr("Sửa hình vẽ..."), p(self._edit_selected_object), "✎")

    def image_action(self, key: str) -> QAction:
        return self.commands.commands["image." + key].action

    def selected_picture(self) -> tuple[QTextCursor, str] | None:
        """(cursor selecting it, name) of the picture at the caret or selected, or None."""
        cur = self.editor.textCursor()
        cands = []
        if cur.hasSelection() and abs(cur.position() - cur.anchor()) == 1:
            c = QTextCursor(cur)
            c.setPosition(min(cur.position(), cur.anchor()))
            cands.append(c)
        else:
            cands.append(QTextCursor(cur))
            prev = QTextCursor(cur)
            if prev.movePosition(QTextCursor.MoveOperation.PreviousCharacter):
                cands.append(prev)
        for c in cands:
            c.clearSelection()
            if not c.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor):
                continue
            fmt = c.charFormat()
            if fmt.isImageFormat():
                name = fmt.toImageFormat().name()
                if name in self.data.session.images and name not in self.data.session.objects:
                    return c, name
        return None

    def _on_picture(self, fn, photo: bool = False):
        """Run *fn* only when a picture is selected (*photo*: a real picture, not a MiniOffice drawing)."""
        def run(*_a):
            sel = self.selected_picture()
            if sel is None:
                QMessageBox.information(self, tr("Hình ảnh"), tr("Hãy chọn một hình ảnh (bấm chuột phải vào ảnh)."))
                return
            if photo and sel[1] in self.data.session.specs:
                QMessageBox.information(self, tr("Hình ảnh"),
                                        tr("Lệnh này dùng cho ảnh chụp/ảnh từ file. Hình vẽ, SmartArt và biểu đồ được "
                                           "sửa bằng \"Sửa hình vẽ...\"."))
                return
            self.editor.setTextCursor(sel[0])
            fn()
        return run

    def _wrap_inline(self) -> None:
        self.image_action("wrap_inline").setChecked(True)
        self.statusMessage.emit(tr("Hình đang ở kiểu Cùng dòng chữ."))

    def _align_picture(self, flag) -> None:
        bf = QTextBlockFormat()
        bf.setAlignment(flag)
        self.editor.textCursor().mergeBlockFormat(bf)

    def _edit_selected_object(self) -> None:
        sel = self.selected_picture()
        if sel is not None and not self.edit_object(sel[1]):
            self.resize_image(sel[0])

    def _picture_image(self, name: str) -> QImage:
        entry = self.data.session.images[name]
        img = QImage.fromData(entry.blob)
        if img.isNull():
            res = self.data.qdoc.resource(QTextDocument.ResourceType.ImageResource, QUrl(name))
            img = res if isinstance(res, QImage) else QImage()
        return img

    def _put_picture(self, cur: QTextCursor, img: QImage, w: float, h: float, *, blob: bytes | None = None,
                     filename: str | None = None) -> str:
        """Replace the picture selected by *cur* with *img*, keeping its alternative text and link."""
        from minioffice.modules.writer.docx_writer import _image_png_bytes

        old_fmt = cur.charFormat()
        old = self.data.session.images.get(old_fmt.toImageFormat().name())
        name = f"{NEW_IMG_PREFIX}{self.data.session.next_id()}"
        entry = ImageEntry(blob or _image_png_bytes(img), filename or (old.filename if old else "image.png"), None,
                           w, h)
        if old is not None:
            entry.title, entry.descr = old.title, old.descr
        self.data.session.images[name] = entry
        self.data.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), img)
        fmt = QTextImageFormat()
        fmt.setName(name)
        fmt.setWidth(w)
        fmt.setHeight(h)
        if old_fmt.isAnchor():
            fmt.setAnchor(True)
            fmt.setAnchorHref(old_fmt.anchorHref())
        cur.setCharFormat(fmt)
        return name

    def save_picture_as(self) -> None:
        cur, name = self.selected_picture()
        entry = self.data.session.images[name]
        base = Path(entry.filename or "image.png").stem or "image"
        path, _f = QFileDialog.getSaveFileName(self, tr("Lưu thành ảnh"), base + ".png",
                                               "PNG (*.png);;JPEG (*.jpg *.jpeg);;BMP (*.bmp)")
        if not path:
            return
        if not Path(path).suffix:
            path += ".png"
        img = self._picture_image(name)
        orig_ext = Path(entry.filename or "").suffix.lower()
        try:
            if orig_ext and orig_ext == Path(path).suffix.lower() and not QImage.fromData(entry.blob).isNull():
                Path(path).write_bytes(entry.blob)  # same format: keep the original bytes
            elif img.isNull() or not img.save(path):
                raise OSError(tr("Không ghi được ảnh."))
        except OSError as exc:
            QMessageBox.warning(self, tr("Lưu thành ảnh"), str(exc))
            return
        self.statusMessage.emit(tr("Đã lưu ảnh: {v}", v=path))

    def crop_picture(self) -> None:
        from minioffice.modules.writer import image_tools

        cur, name = self.selected_picture()
        img = self._picture_image(name)
        if img.isNull():
            return
        dlg = image_tools.CropDialog(img, self)
        if not dlg.exec():
            return
        self._apply_crop(cur, img, image_tools.crop(img, dlg.rect()))

    def crop_picture_ratio(self, key: str) -> None:
        from minioffice.modules.writer import image_tools

        cur, name = self.selected_picture()
        img = self._picture_image(name)
        if img.isNull():
            return
        if key == "oval":
            self._apply_crop(cur, img, image_tools.crop_ellipse(img))
            return
        a, b = (int(v) for v in key.split(":"))
        self._apply_crop(cur, img, image_tools.crop(img, image_tools.ratio_rect(img.width(), img.height(), a / b)))

    def _apply_crop(self, cur: QTextCursor, img: QImage, out: QImage) -> None:
        fmt = cur.charFormat().toImageFormat()
        scale = (fmt.width() / img.width()) if fmt.width() > 0 and img.width() else 1.0
        stem = Path(self.data.session.images[fmt.name()].filename or "image").stem
        self._put_picture(cur, out, out.width() * scale, out.height() * scale, filename=f"{stem}.png")
        self.statusMessage.emit(tr("Đã cắt ảnh"))

    def picture_actual_size(self) -> None:
        cur, name = self.selected_picture()
        img = self._picture_image(name)
        if name in self.data.session.specs:
            w, h = iobj.display_size(img)
        else:
            w, h = float(img.width()), float(img.height())
        if w <= 0 or h <= 0:
            return
        max_w = self.data.session.page.body_width_px
        if w > max_w:
            h, w = h * max_w / w, max_w
            self.statusMessage.emit(tr("Ảnh rộng hơn trang nên được thu vừa chiều rộng trang."))
        fmt = cur.charFormat().toImageFormat()
        fmt.setWidth(w)
        fmt.setHeight(h)
        cur.setCharFormat(fmt)

    def replace_picture(self, source: str) -> None:
        cur, name = self.selected_picture()
        blob, filename = None, "clipboard.png"
        if source == "file":
            path, _f = QFileDialog.getOpenFileName(self, tr("Thay ảnh"), "",
                                                   tr('Hình ảnh (*.png *.jpg *.jpeg *.gif *.bmp *.tif *.tiff)'))
            if not path:
                return
            try:
                blob = Path(path).read_bytes()
            except OSError as exc:
                QMessageBox.warning(self, tr("Thay ảnh"), str(exc))
                return
            img = QImage.fromData(blob)
            filename = Path(path).name
        else:
            img = QApplication.clipboard().image()
        if img.isNull():
            QMessageBox.information(self, tr("Thay ảnh"), tr("Không có ảnh hợp lệ để thay."))
            return
        fmt = cur.charFormat().toImageFormat()
        w = fmt.width() if fmt.width() > 0 else min(img.width(), self.data.session.page.body_width_px)
        self._put_picture(cur, img, w, w * img.height() / max(1, img.width()), blob=blob, filename=filename)
        self.statusMessage.emit(tr("Đã thay ảnh"))

    def picture_settings(self) -> None:
        from minioffice.modules.writer import image_tools
        from PySide6.QtCore import QSize

        cur, name = self.selected_picture()
        entry = self.data.session.images[name]
        img = self._picture_image(name)
        is_spec = name in self.data.session.specs
        natural = QSize(*(round(v) for v in iobj.display_size(img))) if is_spec else img.size()
        fmt = cur.charFormat().toImageFormat()
        dlg = image_tools.ImageSettingsDialog(fmt.width() or natural.width(), fmt.height() or natural.height(),
                                              natural, entry.title or "", "" if is_spec else (entry.descr or ""),
                                              alt_descr=not is_spec, parent=self)
        if not dlg.exec():
            return
        w, h, title, descr = dlg.values()
        entry.title = title
        if not is_spec:
            entry.descr = descr
        fmt.setWidth(w)
        fmt.setHeight(h)
        if not is_spec:
            fmt.setToolTip(title)
        cur.setCharFormat(fmt)
        self.data.qdoc.setModified(True)

    def image_context_menu(self, parent: QWidget, name: str) -> QMenu:
        """Right-click menu of a picture, in the order used by common office suites."""
        menu = QMenu(parent)
        ro = self.editor.isReadOnly()
        spec = name in self.data.session.specs
        if spec:
            menu.addAction(self.image_action("edit_object"))
            menu.addSeparator()
        for k in ("cut", "copy", "paste"):
            menu.addAction(self.image_action(k))
        self.image_action("cut").setEnabled(not ro)
        self.image_action("paste").setEnabled(not ro and self.editor.canPaste())
        menu.addAction(self.image_action("print_selection"))
        menu.addSeparator()

        def sub(title: str, keys) -> QMenu:
            m = menu.addMenu(title)
            for k in keys:
                if k is None:
                    m.addSeparator()
                else:
                    m.addAction(self.image_action(k))
            return m

        sub(tr("Sắp xếp"), ("arrange_front", "arrange_back", "arrange_forward", "arrange_backward"))
        sub(tr("Căn chỉnh"), ("align_left", "align_center", "align_right"))
        sub(tr("Gộp hình"), ("merge_union", "merge_combine", "merge_fragment", "merge_intersect", "merge_subtract"))
        self.image_action("wrap_inline").setChecked(True)
        sub(tr("Kiểu ngắt dòng"), ("wrap_inline", None, "wrap_square", "wrap_tight", "wrap_through", "wrap_topbottom",
                                   None, "wrap_front", "wrap_behind"))
        rot = sub(tr("Xoay"), ("rotate_cw", "rotate_ccw", None, "flip_h", "flip_v"))
        menu.addSeparator()
        menu.addAction(self.image_action("caption"))
        menu.addSeparator()
        menu.addAction(self.image_action("save_as"))
        menu.addAction(self.image_action("link"))
        menu.addSeparator()
        crop = sub(tr("Cắt"), ("crop_mode", "crop_fill", "crop_fit", None, "crop", None, "crop_1:1", "crop_4:3",
                               "crop_16:9", "crop_3:4", None, "crop_oval"))
        menu.addAction(self.image_action("actual_size"))
        repl = sub(tr("Thay ảnh"), ("replace_file", "replace_clipboard"))
        menu.addSeparator()
        menu.addAction(self.image_action("settings"))
        for m in (rot, crop, repl):
            m.setEnabled(not spec and not ro)
            if spec:
                m.setToolTip(tr("Dùng \"Sửa hình vẽ...\" cho hình vẽ, SmartArt và biểu đồ."))
        for k in ("align_left", "align_center", "align_right", "caption", "link", "actual_size", "settings",
                  "wrap_front", "wrap_behind"):
            self.image_action(k).setEnabled(not ro)
        return menu

    # ------------------------------------------------------------ objects on the page
    def _picture_to_float(self, behind: bool) -> None:
        sel = self.selected_picture()
        if sel is None:
            sel_cur = self._spec_cursor()
            if sel_cur is None:
                return
            sel = (sel_cur, sel_cur.charFormat().toImageFormat().name())
        self.layer.to_float(sel[0], behind)

    def _spec_cursor(self) -> QTextCursor | None:
        cur = self.panels.panels["image"].image_cursor()
        return cur if cur is not None and cur.charFormat().toImageFormat().name() in self.data.session.images else None

    def start_crop(self) -> None:
        if not self.layer.start_crop():
            QMessageBox.information(self, tr("Cắt ảnh"), tr("Hãy chọn một ảnh chụp/ảnh từ file để cắt."))

    def crop_selected(self, mode: str) -> None:
        """Insert > Picture > crop / fill / fit for the selected picture (inline or floating)."""
        if self.editor.isReadOnly():
            return
        ok = self.layer.start_crop() if mode == "crop" else self.layer.crop_fill_fit(mode)
        if not ok:
            QMessageBox.information(self, tr("Cắt ảnh"), tr("Hãy bấm chọn một ảnh chụp/ảnh từ file trước (hình vẽ, "
                                                          "SmartArt, biểu đồ không cắt được)."))

    def float_selected(self, behind: bool) -> None:
        if self.editor.isReadOnly():
            return
        if self.layer.sel is not None:
            self.layer.set_wrap("behind" if behind else "front")
            return
        cur = self.layer.inline_sel or self._spec_cursor()
        if cur is None or self.layer.to_float(cur, behind) is None:
            QMessageBox.information(self, tr("Hình nổi"), tr("Hãy bấm chọn một ảnh hoặc hình vẽ trước."))

    def _object_cursor_at(self, pt) -> QTextCursor | None:
        """Cursor selecting the inline picture under viewport point *pt*."""
        name = self.editor.object_at(pt.toPoint())
        if not name:
            return None
        pos = self.editor.cursorForPosition(pt.toPoint()).position()
        for cand in (pos, pos - 1):
            if cand < 0:
                continue
            cur = QTextCursor(self.data.qdoc)
            cur.setPosition(cand)
            cur.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
            if cur.charFormat().isImageFormat() and cur.charFormat().toImageFormat().name() == name:
                return cur
        return None

    def _text_edited(self) -> None:
        layer = self.layer
        layer.undo_ready = False
        if layer.inline_sel is not None and not layer.inline_sel.charFormat().isImageFormat():
            layer.inline_sel = None
        if layer.floats or layer.inline_sel is not None:
            self.editor.overlay.update()

    def object_selection_changed(self) -> None:
        self.sync_shape_tab()
        self.sync_picture_tab()
        if self.layer.sel is not None and self.panels.isVisible() and self.panels.current in ("image", "shape"):
            self.panels.sync()
        self.editor.overlay.update()

    def insert_floating_textbox(self, style: str = "border") -> None:
        """Text box placed freely on the page: drag to move, handles to resize/rotate, type to fill it."""
        if self.editor.isReadOnly():
            return
        spec = iobj.default_spec("textbox", style)
        f = self.layer.add_float(iobj.render_spec(spec), spec)
        self.layer.start_text_edit(f)
        self.statusMessage.emit(tr("Đã chèn hộp chữ: gõ nội dung, kéo viền để di chuyển, kéo ô vuông để đổi cỡ"))

    def insert_floating_textart(self, style: int = 0) -> None:
        if self.editor.isReadOnly():
            return
        dlg = iobj.ObjectDialog(iobj.default_spec("textart", style), self)
        if dlg.exec():
            spec = dlg.spec()
            self.layer.add_float(iobj.render_spec(spec), spec)
            self.statusMessage.emit(tr("Đã chèn chữ nghệ thuật: kéo để di chuyển, kéo ô vuông để phóng to/thu nhỏ"))

    def _register_float_commands(self) -> None:
        """Commands of the right-click menu of a floating object (text box, text art, shape, picture)."""
        add = self.commands.add
        self.commands.current_tab = tr("Hình nổi")
        L = self.layer

        def on(fn):
            def run(*_a):
                if L.sel is None:
                    QMessageBox.information(self, tr("Hình nổi"), tr("Hãy chọn một hộp chữ, chữ nghệ thuật hoặc hình "
                                                                     "nổi trên trang."))
                    return
                fn()
            return run

        add("obj.edit", tr("Sửa nội dung..."), on(lambda: L.edit(L.sel)), "✎")
        add("obj.cut", tr("Cắt"), on(lambda: (L.copy(L.sel), L.delete(L.sel))), "✂")
        add("obj.copy", tr("Sao chép"), on(lambda: L.copy(L.sel)), "⧉", edit=False)
        add("obj.paste", tr("Dán"), lambda: L.paste(), "📋")
        add("obj.delete", tr("Xóa"), on(lambda: L.delete(L.sel)), "🗑")
        for key, label in (("front", tr("Đưa lên trên cùng")), ("back", tr("Đưa xuống dưới cùng")),
                           ("forward", tr("Đưa lên một lớp")), ("backward", tr("Đưa xuống một lớp"))):
            add(f"obj.arrange_{key}", label, on(lambda k=key: L.arrange(k)), "⧉")
        for key, label in (("left", tr("Căn trái")), ("center", tr("Căn giữa")), ("right", tr("Căn phải")),
                           ("top", tr("Căn trên")), ("middle", tr("Căn giữa theo chiều dọc")),
                           ("bottom", tr("Căn dưới"))):
            add(f"obj.align_{key}", label, on(lambda k=key: L.align(k)), "≡", tr("Căn theo lề trang"))
        add("obj.wrap_inline", tr("Cùng dòng chữ"), on(lambda: L.set_wrap("inline")), "▭", checkable=True)
        add("obj.wrap_front", tr("Trước chữ"), on(lambda: L.set_wrap("front")), "▭", checkable=True)
        add("obj.wrap_behind", tr("Sau chữ"), on(lambda: L.set_wrap("behind")), "▭", checkable=True)
        add("obj.rotate_cw", tr("Xoay phải 90°"), on(lambda: L.rotate(90)), "↻")
        add("obj.rotate_ccw", tr("Xoay trái 90°"), on(lambda: L.rotate(-90)), "↺")
        add("obj.flip_h", tr("Lật ngang"), on(lambda: L.flip(True)), "⇋")
        add("obj.flip_v", tr("Lật dọc"), on(lambda: L.flip(False)), "⇵")
        add("obj.caption", tr("Chèn chú thích"), on(self._float_caption), "🏷")
        add("obj.save_as", tr("Lưu thành ảnh..."), on(self._float_save_as), "💾", edit=False)
        add("obj.link", tr("Liên kết..."), None, "🔗", status=Status.NOT_IMPLEMENTED,
            note=tr("Liên kết gắn trên hình nổi chưa làm; hãy đặt liên kết trên chữ hoặc trên ảnh cùng dòng."))
        add("obj.edit_points", tr("Sửa điểm"), None, "✐", status=Status.NOT_IMPLEMENTED,
            note=tr("Sửa từng điểm của đường viền hình chưa làm."))
        add("obj.crop", tr("Cắt"), on(self.start_crop), "⌗", tr("Cắt ngay trên ảnh nổi"))
        add("obj.crop_fill", tr("Lấp đầy"), on(lambda: L.crop_fill_fit("fill")), "▣")
        add("obj.crop_fit", tr("Vừa khít"), on(lambda: L.crop_fill_fit("fit")), "▢")
        add("obj.settings", tr("Cài đặt nâng cao của hình..."), on(lambda: L.settings()), "⚙")

    def _float_caption(self) -> None:
        cur = QTextCursor(self.layer.sel.anchor)
        cur.movePosition(QTextCursor.MoveOperation.EndOfBlock)
        self.editor.setTextCursor(cur)
        self.layer.select(None)
        self.insert_caption("figure")

    def _float_save_as(self) -> None:
        img = self.layer.image(self.layer.sel.name)
        path, _f = QFileDialog.getSaveFileName(self, tr("Lưu thành ảnh"), "image.png",
                                               "PNG (*.png);;JPEG (*.jpg *.jpeg);;BMP (*.bmp)")
        if not path:
            return
        if not Path(path).suffix:
            path += ".png"
        if img.isNull() or not img.save(path):
            QMessageBox.warning(self, tr("Lưu thành ảnh"), tr("Không ghi được ảnh."))
            return
        self.statusMessage.emit(tr("Đã lưu ảnh: {v}", v=path))

    def float_context_menu(self, parent: QWidget) -> QMenu:
        """Right-click menu of a floating object, in the order used by common office suites."""
        menu = QMenu(parent)
        f = self.layer.sel
        ro = self.editor.isReadOnly()
        spec = self.data.session.specs.get(f.name) if f is not None else None
        act = self.commands.commands

        def a(cid):
            return act["obj." + cid].action

        for cid, cmd in act.items():
            if cid.startswith("obj.") and cmd.status != Status.NOT_IMPLEMENTED:
                cmd.action.setEnabled(not ro or cid in ("obj.copy", "obj.save_as"))
        if spec is not None:
            a("edit").setText(tr("Sửa chữ trong hộp") if spec.get("kind") == "textbox" else tr("Sửa nội dung..."))
            menu.addAction(a("edit"))
            menu.addSeparator()
        for k in ("cut", "copy", "paste"):
            menu.addAction(a(k))
        a("paste").setEnabled(not ro and self.layer.clip is not None)
        menu.addAction(a("delete"))
        menu.addSeparator()

        def sub(title, keys, prefix="obj."):
            m = menu.addMenu(title)
            for k in keys:
                if k is None:
                    m.addSeparator()
                else:
                    m.addAction(act[prefix + k].action)
            return m

        sub(tr("Sắp xếp"), ("arrange_front", "arrange_back", "arrange_forward", "arrange_backward"))
        sub(tr("Căn chỉnh"), ("align_left", "align_center", "align_right", None, "align_top", "align_middle",
                              "align_bottom"))
        sub(tr("Gộp hình"), ("merge_union", "merge_combine", "merge_fragment", "merge_intersect", "merge_subtract"),
            "image.")
        for k in ("inline", "front", "behind"):
            a("wrap_" + k).setChecked(f is not None and ((k == "behind") == f.behind) and k != "inline")
        wrap = sub(tr("Kiểu ngắt dòng"), ("wrap_inline", None))
        for k in ("square", "tight", "through", "topbottom"):
            wrap.addAction(act["image.wrap_" + k].action)
        wrap.addSeparator()
        wrap.addAction(a("wrap_front"))
        wrap.addAction(a("wrap_behind"))
        sub(tr("Xoay"), ("rotate_cw", "rotate_ccw", None, "flip_h", "flip_v"))
        if spec is None:
            crop = sub(tr("Cắt"), ("crop", "crop_fill", "crop_fit"))
            crop.setEnabled(not ro)
        menu.addSeparator()
        menu.addAction(a("caption"))
        menu.addAction(a("save_as"))
        menu.addAction(a("link"))
        menu.addAction(a("edit_points"))
        menu.addSeparator()
        menu.addAction(a("settings"))
        return menu

    def _register_table_commands(self) -> None:
        """Commands of the table menu (Insert > Table) and of the table right-click menu."""
        self.table_eraser = False
        add = self.commands.add
        self.commands.current_tab = tr("Bảng")
        t = self._in_table
        add("table.custom", tr("Chèn bảng tùy chỉnh..."), self.insert_table, "▦")
        add("table.draw", tr("Vẽ bảng"), self.draw_table, "✏", tr("Vẽ khung, hàng và cột bằng chuột rồi chèn bảng"),
            status=Status.PROTOTYPE, note=tr("Vẽ trong khung vẽ rồi chèn vào chỗ con trỏ; chưa vẽ trực tiếp lên trang."))
        add("table.erase", tr("Tẩy bảng"), self.set_table_eraser, "⌫",
            tr("Bấm vào một ô để xóa đường kẻ bên phải (gộp với ô bên phải); Shift+bấm để xóa đường kẻ bên dưới. "
               "Esc để thoát."), checkable=True, status=Status.PROTOTYPE,
            note=tr("Xóa một đường kẻ bằng cách gộp hai ô cạnh nhau; chưa xóa riêng đường viền ngoài."))
        add("table.text_to_table", tr("Chuyển văn bản thành bảng..."), self.convert_text_to_table, "⇥")
        add("table.table_to_text", tr("Chuyển bảng thành văn bản"), t(self.convert_table_to_text), "¶")
        add("table.spreadsheet", tr("Chèn bảng tính..."), self.insert_spreadsheet, "▤",
            tr("Chèn dữ liệu trang tính đầu của file XLSX/XLSM/CSV thành bảng (không chạy macro, công thức lấy kết quả đã lưu)"))
        for what, label in (("cell", tr("Chọn ô")), ("row", tr("Chọn hàng")), ("column", tr("Chọn cột")),
                            ("table", tr("Chọn bảng"))):
            add(f"table.select_{what}", label, t(lambda w=what: self.select_table_part(w)), "⬚", edit=False)
        for op, label, glyph in (("row_above", tr("Chèn hàng phía trên"), "⤒"), ("row_below", tr("Chèn hàng phía dưới"), "⤓"),
                                 ("col_left", tr("Chèn cột bên trái"), "⇤"), ("col_right", tr("Chèn cột bên phải"), "⇥"),
                                 ("del_row", tr("Xóa hàng"), "✕"), ("del_col", tr("Xóa cột"), "✕"),
                                 ("del_table", tr("Xóa bảng"), "✕"), ("merge", tr("Gộp ô"), "⊞"),
                                 ("distribute_cols", tr("Phân bố đều cột"), "⇹"), ("bg", tr("Màu nền ô..."), "▧")):
            add(f"table.{op}", label, t(lambda o=op: self.table_op(o)), glyph)
        add("table.split", tr("Tách ô..."), t(self.split_cell_dialog), "⊟")
        add("table.distribute_rows", tr("Phân bố đều hàng"), t(self.table_distribute_rows), "⇳",
            tr("Cho các hàng đang chọn (hoặc cả bảng) cùng chiều cao"))
        for where, label in (("top", tr("Căn trên")), ("middle", tr("Căn giữa theo chiều dọc")), ("bottom", tr("Căn dưới"))):
            add(f"table.valign_{where}", label, t(lambda w=where: self.table_op("valign_" + w)), "↕")
        for d, label in (("90", tr("Xoay chữ 90°")), ("270", tr("Xoay chữ 270°"))):
            add(f"table.textdir_{d}", label, None, "↻", status=Status.NOT_IMPLEMENTED,
                note=tr("Chữ xoay dọc trong ô chưa được khung soạn thảo hỗ trợ; hướng chữ có sẵn trong file Word được giữ "
                        "nguyên khi lưu."))
        add("table.caption", tr("Chèn chú thích"), t(self.insert_table_caption), "🏷")
        add("table.settings", tr("Cài đặt nâng cao của bảng..."), t(lambda: self.table_properties()), "⚙")
        add("table.paragraph", tr("Cài đặt nâng cao của đoạn văn..."), self.paragraph_dialog, "¶")
        add("table.print_selection", tr("In vùng chọn"), self.print_selection, "🖨", edit=False)
        add("table.comment", tr("Thêm nhận xét"), self.add_comment, "💬")

    def _in_table(self, fn):
        def run(*_a):
            if user_table(self.editor.textCursor()) is None:
                self.statusMessage.emit(tr("Hãy đặt con trỏ trong một bảng."))
                QMessageBox.information(self, tr("Bảng"), tr("Hãy đặt con trỏ trong một bảng."))
                return
            fn()
        return run

    def table_action(self, key: str) -> QAction:
        return self.commands.commands["table." + key].action

    def table_context_menu(self, parent: QWidget) -> QMenu:
        """Right-click menu of a table, in the order used by common office suites."""
        menu = QMenu(parent)
        ed = self.editor
        cur = ed.textCursor()
        ro = ed.isReadOnly()
        for text, slot, glyph, enabled in ((tr("Cắt"), ed.cut, "✂", cur.hasSelection() and not ro),
                                           (tr("Sao chép"), ed.copy, "⧉", cur.hasSelection()),
                                           (tr("Dán"), ed.paste, "📋", ed.canPaste() and not ro)):
            a = menu.addAction(text, slot)
            a.setEnabled(enabled)
        menu.addAction(self.table_action("print_selection"))
        menu.addSeparator()
        sub = menu.addMenu(tr("Chọn"))
        for k in ("select_cell", "select_row", "select_column", "select_table"):
            sub.addAction(self.table_action(k))
        sub = menu.addMenu(tr("Chèn"))
        for k in ("row_above", "row_below", "col_left", "col_right"):
            sub.addAction(self.table_action(k))
        sub = menu.addMenu(tr("Xóa"))
        for k in ("del_row", "del_col", "del_table"):
            sub.addAction(self.table_action(k))
        menu.addSeparator()
        merge = self.table_action("merge")
        merge.setEnabled(not ro and cur.hasComplexSelection())
        menu.addAction(merge)
        menu.addAction(self.table_action("split"))
        menu.addSeparator()
        menu.addAction(self.table_action("distribute_rows"))
        menu.addAction(self.table_action("distribute_cols"))
        menu.addSeparator()
        sub = menu.addMenu(tr("Căn chữ trong ô"))
        for k in ("valign_top", "valign_middle", "valign_bottom"):
            sub.addAction(self.table_action(k))
        sub = menu.addMenu(tr("Hướng chữ"))
        horiz = sub.addAction(tr("Ngang"))
        horiz.setCheckable(True)
        horiz.setChecked(True)
        horiz.setEnabled(False)
        sub.addAction(self.table_action("textdir_90"))
        sub.addAction(self.table_action("textdir_270"))
        menu.addSeparator()
        menu.addAction(self.table_action("caption"))
        menu.addAction(self.table_action("bg"))
        menu.addSeparator()
        menu.addAction(self.table_action("settings"))
        menu.addAction(self.table_action("table_to_text"))
        menu.addSeparator()
        menu.addAction(self.table_action("comment"))
        menu.addAction(self.table_action("paragraph"))
        sub = menu.addMenu(tr("Định dạng theo kiểu"))
        for action in self.style_actions.values():
            sub.addAction(action)
        return menu

    def select_table_part(self, what: str) -> None:
        table = user_table(self.editor.textCursor())
        if table is not None:
            self.editor.setTextCursor(wtables.select(table, self.editor.textCursor(), what))

    def split_cell_dialog(self) -> None:
        cur = self.editor.textCursor()
        table = user_table(cur)
        if table is None or self.editor.isReadOnly():
            return
        cell = table.cellAt(cur)
        dlg = wtables.SplitCellDialog(max(cell.rowSpan(), 10), max(cell.columnSpan(), 10), self)
        dlg.rows.setValue(cell.rowSpan() if cell.rowSpan() > 1 else 1)
        dlg.cols.setValue(cell.columnSpan() if cell.columnSpan() > 1 else 2)
        if not dlg.exec():
            return
        edit = QTextCursor(cur)
        edit.beginEditBlock()
        try:
            ok = wtables.split_cell(table, cell.row(), cell.column(), dlg.rows.value(), dlg.cols.value())
        finally:
            edit.endEditBlock()
        if ok:
            wtables.mark_edited(table)

    def insert_table_caption(self) -> None:
        """Numbered "Bảng N:" caption in a new paragraph right below the table."""
        table = user_table(self.editor.textCursor())
        if table is None or self.editor.isReadOnly():
            return
        label = text_tools.caption_label("table")
        text, ok = QInputDialog.getText(self, tr("Chú thích"), tr("Nội dung chú thích (sau \"{label} N:\")", label=label))
        if not ok:
            return
        cur = QTextCursor(self.data.qdoc)
        cur.setPosition(table.lastPosition() + 1)  # start of the paragraph after the table
        cur.beginEditBlock()
        try:
            cur.insertBlock()  # keep that paragraph; the caption takes the new empty one above it
            cur.movePosition(QTextCursor.MoveOperation.PreviousBlock)
            bf = QTextBlockFormat()
            bf.setProperty(text_tools.PROP_CAPTION, "table")
            bf.setAlignment(Qt.AlignmentFlag.AlignHCenter)
            cur.setBlockFormat(bf)
            cf = QTextCharFormat()
            cf.setFontItalic(True)
            cur.insertText(f"{label} 0: {text.strip()}".rstrip() + ("" if text.strip() else " "), cf)
            n = text_tools.renumber_captions(self.data.qdoc, cur.block())
        finally:
            cur.endEditBlock()
        self.editor.setTextCursor(cur)
        self.statusMessage.emit(tr("Đã chèn {label} {n}", label=label, n=n))

    def draw_table(self) -> None:
        if self.editor.isReadOnly():
            return
        dlg = wtables.DrawTableDialog(self)
        if dlg.exec() and dlg.canvas.box is not None:
            rows, widths = dlg.canvas.grid()
            cur = self.editor.textCursor()
            table = cur.insertTable(rows, len(widths), wtables.default_format(len(widths), widths))
            wtables.mark_edited(table)
            self.editor.setTextCursor(table.cellAt(0, 0).firstCursorPosition())

    def set_table_eraser(self, on: bool) -> None:
        self.table_eraser = bool(on)
        act = self.commands.commands["table.erase"].action
        if act.isChecked() != self.table_eraser:
            act.setChecked(self.table_eraser)
        if self.table_eraser:
            self.editor.viewport().setCursor(Qt.CursorShape.PointingHandCursor)
            self.statusMessage.emit(tr("Tẩy bảng: bấm vào ô để gộp với ô bên phải, Shift+bấm để gộp với ô bên dưới, Esc để thoát"))
        else:
            self.editor.viewport().unsetCursor()

    def erase_table_line(self, cur: QTextCursor, direction: str) -> bool:
        table = user_table(cur)
        if table is None:
            return False
        cell = table.cellAt(cur)
        edit = QTextCursor(cur)
        edit.beginEditBlock()
        try:
            ok = wtables.merge_with_neighbour(table, cell.row(), cell.column(), direction)
        finally:
            edit.endEditBlock()
        if not ok:
            self.statusMessage.emit(tr("Không có ô cùng kích thước ở bên cạnh để gộp"))
        return ok

    def convert_text_to_table(self) -> None:
        cur = self.editor.textCursor()
        if self.editor.isReadOnly():
            return
        if not cur.hasSelection() or user_table(cur) is not None:
            QMessageBox.information(self, tr("Chuyển văn bản thành bảng"),
                                    tr("Hãy bôi đen các đoạn văn (ngoài bảng) muốn chuyển; mỗi đoạn thành một hàng, "
                                       "cột được tách bằng dấu Tab, dấu phẩy, dấu chấm phẩy hoặc ký tự bạn chọn."))
            return
        dlg = wtables.TextToTableDialog(cur.selectedText(), self)
        if dlg.exec():
            table = wtables.text_to_table(cur, dlg.separator())
            if table is not None:
                self.editor.setTextCursor(table.cellAt(0, 0).firstCursorPosition())

    def convert_table_to_text(self) -> None:
        table = user_table(self.editor.textCursor())
        if table is not None and not self.editor.isReadOnly():
            wtables.table_to_text(table, "\t")

    def insert_spreadsheet(self) -> None:
        if self.editor.isReadOnly():
            return
        path, _ = QFileDialog.getOpenFileName(self, tr("Chèn bảng tính"), "",
                                              tr("Bảng tính (*.xlsx *.xlsm *.csv *.tsv)"))
        if not path:
            return
        try:
            rows = wtables.spreadsheet_rows(path)
        except Exception as exc:  # noqa: BLE001 - damaged or untrusted file
            QMessageBox.warning(self, tr("Chèn bảng tính"), tr("Không đọc được file: {e}", e=str(exc)[:200]))
            return
        if not rows:
            QMessageBox.information(self, tr("Chèn bảng tính"), tr("Trang tính đầu tiên không có dữ liệu."))
            return
        self.insert_rows_as_table(rows)
        if len(rows) >= wtables.MAX_IMPORT_ROWS:
            self.statusMessage.emit(tr("Chỉ chèn {n} hàng đầu", n=wtables.MAX_IMPORT_ROWS))

    def insert_rows_as_table(self, rows: list[list[str]]):
        ncols = max(len(r) for r in rows)
        cur = self.editor.textCursor()
        cur.beginEditBlock()
        try:
            table = cur.insertTable(len(rows), ncols, wtables.default_format(ncols))
            wtables.fill_table(table, rows)
        finally:
            cur.endEditBlock()
        return table

    def print_selection(self) -> None:
        cur = self.editor.textCursor()
        if not cur.hasSelection():
            QMessageBox.information(self, tr("In vùng chọn"), tr("Hãy chọn nội dung cần in."))
            return
        doc = QTextDocument()
        doc.setDefaultFont(self.data.qdoc.defaultFont())
        doc.setDocumentMargin(0)
        QTextCursor(doc).insertFragment(cur.selection())
        for name, entry in self.data.session.images.items():
            res = self.data.qdoc.resource(QTextDocument.ResourceType.ImageResource, QUrl(name))
            if res is not None:
                doc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), res)
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        dlg = QPrintDialog(printer, self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            writer_io.render_pages(doc, self.data.session.page, printer)

    def insert_link(self) -> None:
        cur = self.editor.textCursor()
        url, ok = QInputDialog.getText(self, tr('Chèn liên kết'), tr('Địa chỉ (URL hoặc #bookmark):'),
                                       text=cur.charFormat().anchorHref() if cur.charFormat().isAnchor() else "https://")
        if not ok:
            return
        url = url.strip()
        fmt = QTextCharFormat()
        if not url:
            fmt.setAnchor(False)
            fmt.setAnchorHref("")
            fmt.setFontUnderline(False)
            cur.mergeCharFormat(fmt)
            return
        if not re.match(r"^(https?://|mailto:|#)", url, re.I):
            QMessageBox.warning(self, tr('Liên kết'), tr('Chỉ hỗ trợ liên kết http(s)://, mailto: hoặc #bookmark.'))
            return
        fmt.setAnchor(True)
        fmt.setAnchorHref(url)
        fmt.setFontUnderline(True)
        fmt.setForeground(QBrush(QColor("#0563C1")))
        if not cur.hasSelection():
            cur.insertText(url, fmt)
        else:
            cur.mergeCharFormat(fmt)

    # ------------------------------------------------------ find & status
    def show_find(self) -> None:
        if self.find_dialog is None:
            self.find_dialog = FindReplaceDialog(self.editor, self)
        sel = self.editor.textCursor().selectedText()
        if sel and "\u2029" not in sel:
            self.find_dialog.find_edit.setText(sel)
        self.find_dialog.show()
        self.find_dialog.raise_()
        self.find_dialog.find_edit.setFocus()

    def _update_counts(self) -> None:
        text = self.data.qdoc.toPlainText().replace("\u00ad", "")
        words = len(re.findall(r"\w+", text))
        self._counts = tr("{words} từ · {chars} ký tự", words=f"{words:,}", chars=f"{len(text.replace(chr(10), '')):,}")
        sample = text[:4000]
        vi = re.search("[ăâđêôơưạảấầẩẫậắằẳẵặẹẻẽếềểễệỉịọỏốồổỗộớờởỡợụủứừửữựỳỵỷỹ]", sample.lower())
        self.lang_label.setText(tr("Tiếng Việt") if vi or not sample.strip() else "English (US)")
        self._update_status_pos()

    def _update_status_pos(self) -> None:
        cur = self.editor.textCursor()
        self.count_btn.setText(getattr(self, "_counts", ""))
        self.status.setText(tr("Dòng {line}, cột {col}", line=cur.blockNumber() + 1, col=cur.positionInBlock() + 1))
        if getattr(self, "_block_pages", None) and cur.blockNumber() < len(self._block_pages):
            self.page_status.setText(tr("Trang {n}/{total}", n=self._block_pages[cur.blockNumber()],
                                        total=self._page_total))

    def _update_pages(self) -> None:
        """Page count as printed (recomputed in the background after edits; skipped for huge documents)."""
        if self.data.qdoc.blockCount() > 4000:
            self._block_pages = None
            self.page_status.setText("")
            return
        self._page_total, self._block_pages = writer_io.block_pages(self.data.qdoc, self.data.session.page)
        self._update_status_pos()

    # ---------------------------------------------------------- document
    def is_modified(self) -> bool:
        return self.data.qdoc.isModified()

    def set_unmodified(self) -> None:
        self.data.qdoc.setModified(False)

    def payload(self) -> writer_io.WriterData:
        return self.data

    def extra_save_notes(self, fmt: DocFormat) -> list[str]:
        notes = []
        if fmt in (DocFormat.TXT,) and (self.data.session.images or self.data.qdoc.rootFrame().childFrames()):
            notes.append(tr('TXT chỉ lưu chữ: hình ảnh, bảng và định dạng sẽ không được lưu.'))
        if fmt == DocFormat.HTML and self.data.session.images:
            notes.append(tr('HTML lưu tham chiếu hình ảnh nội bộ; hình ảnh có thể không hiển thị khi mở ở chương trình khác.'))
        if fmt in (DocFormat.TXT, DocFormat.HTML) and self.data.session.objects:
            notes.append(tr('{v} đối tượng được giữ nguyên (biểu đồ, trường...) chỉ được lưu trong DOCX.', v=len(self.data.session.objects)))
        return notes

    def after_save(self, path: Path, fmt: DocFormat) -> None:
        if fmt == DocFormat.DOCX:
            self.data.session.template = path

    def export_pdf(self) -> None:
        start = str(self.path.with_suffix(".pdf")) if self.path else "van_ban.pdf"
        path, _ = QFileDialog.getSaveFileName(self, tr('Xuất PDF'), start, "PDF (*.pdf)")
        if not path:
            return
        if not path.lower().endswith(".pdf"):
            path += ".pdf"
        from minioffice.core.file_manager import FileAccessError, safe_save

        try:
            safe_save(Path(path), lambda tmp: writer_io.export_pdf(self.data.qdoc, tmp, self.data.session.page,
                                                                          self._print_floats()), backup=False)
        except (OSError, FileAccessError) as exc:
            QMessageBox.critical(self, tr('Xuất PDF'), tr('Không xuất được PDF: {exc}', exc=exc))
            return
        note = tr(' (đối tượng được giữ nguyên hiển thị dạng khung)') if self.data.session.objects else ""
        self.statusMessage.emit(tr('Đã xuất PDF: {path}{note}', path=path, note=note))

    def print_document(self) -> None:
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        dlg = QPrintDialog(printer, self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            writer_io.render_pages(self.data.qdoc, self.data.session.page, printer, floats=self._print_floats())

    def _print_floats(self) -> list:
        """Floating objects for printing / PDF: (anchor block number, object, picture)."""
        return [(f.anchor.blockNumber(), f, self.layer.image(f.name), self.data.session.specs.get(f.name))
                for f in self.data.session.floats if not f.hidden]

    def ai_context_text(self) -> str:
        cur = self.editor.textCursor()
        if cur.hasSelection():
            return cur.selectedText().replace("\u2029", "\n").replace("\u2028", "\n")
        return self.data.qdoc.toPlainText().replace("\u00ad", "")

    def ai_insert_text(self, text: str) -> bool:
        cur = self.editor.textCursor()
        cur.beginEditBlock()
        for i, line in enumerate(text.split("\n")):
            if i:
                cur.insertBlock()
            cur.insertText(line)
        cur.endEditBlock()
        return True
