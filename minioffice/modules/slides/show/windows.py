"""Windows of the slide show: what the audience sees, and the presenter view."""
from __future__ import annotations

import datetime as _dt
from typing import Any

from PySide6.QtCore import QPointF, QRectF, QSize, Qt, QTimer
from PySide6.QtGui import QActionGroup, QColor, QKeySequence, QPainter, QPixmap, QShortcut
from PySide6.QtWidgets import QHBoxLayout, QInputDialog, QLabel, QListWidget, QListWidgetItem, QMenu, QPlainTextEdit, QSizePolicy, QToolButton, QVBoxLayout, QWidget

from minioffice.i18n import tr
from minioffice.modules.slides.render import RenderOptions
from minioffice.modules.slides.resources.icons import icon
from minioffice.modules.slides.show.engine import TOOLS, Show


def clock(seconds: float) -> str:
    s = int(seconds)
    return f"{s // 3600:02d}:{s // 60 % 60:02d}:{s % 60:02d}"


class Screen(QWidget):
    """Paints the running show and handles mouse and keyboard."""

    def __init__(self, show: Show, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.show_ = show
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setAttribute(Qt.WidgetAttribute.WA_OpaquePaintEvent)
        show.changed.connect(self.update)
        self.digits = ""

    def paintEvent(self, _e: Any) -> None:  # noqa: N802 - Qt API
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        self.show_.paint(p, QRectF(self.rect()))

    def _slide_pos(self, pos: QPointF) -> QPointF:
        r = self.show_.target(QRectF(self.rect()))
        k = r.width() / self.show_.stage.w
        return QPointF((pos.x() - r.x()) / k, (pos.y() - r.y()) / k)

    def mousePressEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        s, at = self.show_, self._slide_pos(e.position())
        if e.button() == Qt.MouseButton.RightButton:
            self.menu().exec(e.globalPosition().toPoint())
        elif e.button() == Qt.MouseButton.LeftButton:
            if s.tool in ("pen", "highlighter", "eraser") and not s.blank and not s.at_end:
                s.ink_press(at)
            else:
                s.click(at)

    def mouseMoveEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        s, at = self.show_, self._slide_pos(e.position())
        if s.tool == "laser":
            s.laser = at
            s.changed.emit()
        elif e.buttons() & Qt.MouseButton.LeftButton and s.tool != "arrow":
            s.ink_move(at)
        elif s.tool == "arrow" and not s.at_end:
            hit = s.hit(at)
            self.setCursor(Qt.CursorShape.PointingHandCursor if hit is not None and s.link_of(hit) is not None else Qt.CursorShape.ArrowCursor)
        self.moved()

    def moved(self) -> None: ...

    def mouseReleaseEvent(self, _e: Any) -> None:  # noqa: N802 - Qt API
        self.show_.ink_release()

    def wheelEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        self.show_.next() if e.angleDelta().y() < 0 else self.show_.previous()

    def keyPressEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        s, k = self.show_, e.key()
        K = Qt.Key
        ctrl = bool(e.modifiers() & Qt.KeyboardModifier.ControlModifier)
        if e.text().isdigit() and not ctrl:
            self.digits += e.text()
            return
        if k in (K.Key_Return, K.Key_Enter) and self.digits:
            s.go_to(int(self.digits) - 1)
            self.digits = ""
            return
        self.digits = ""
        if ctrl:
            tool = {K.Key_L: "laser", K.Key_P: "pen", K.Key_I: "highlighter", K.Key_E: "eraser", K.Key_A: "arrow"}.get(k)
            if tool:
                s.set_tool("arrow" if s.tool == tool else tool)
            return
        if k == K.Key_Escape:
            s.set_tool("arrow") if s.tool != "arrow" else s.close()
        elif k in (K.Key_Right, K.Key_Down, K.Key_Space, K.Key_PageDown, K.Key_Return, K.Key_Enter, K.Key_N):
            s.next()
        elif k in (K.Key_Left, K.Key_Up, K.Key_Backspace, K.Key_PageUp, K.Key_P):
            s.previous()
        elif k == K.Key_Home:
            s.first()
        elif k == K.Key_End:
            s.last()
        elif k in (K.Key_B, K.Key_Period):
            s.set_blank("black")
        elif k in (K.Key_W, K.Key_Comma):
            s.set_blank("white")
        elif k == K.Key_S:
            s.pause()
        elif k == K.Key_E:
            s.clear_ink()
        elif k == K.Key_G:
            self.all_slides()
        else:
            super().keyPressEvent(e)

    def menu(self) -> QMenu:
        s, m = self.show_, QMenu(self)
        m.addAction(tr("Tiếp"), s.next)
        m.addAction(tr("Trước"), s.previous)
        m.addAction(tr("Đi tới slide..."), self.ask_slide)
        m.addAction(tr("Xem tất cả slide"), self.all_slides)
        m.addSeparator()
        t = m.addMenu(tr("Con trỏ và bút"))
        g = QActionGroup(t)
        for key, name in TOOLS.items():
            a = t.addAction(name, lambda k=key: s.set_tool(k))
            a.setCheckable(True)
            a.setChecked(s.tool == key)
            g.addAction(a)
        t.addAction(tr("Xóa nét vẽ trên slide"), s.clear_ink)
        m.addAction(tr("Màn hình đen"), lambda: s.set_blank("black"))
        m.addAction(tr("Màn hình trắng"), lambda: s.set_blank("white"))
        m.addAction(tr("Tiếp tục") if s.paused else tr("Tạm dừng"), lambda: s.pause())
        m.addSeparator()
        m.addAction(tr("Kết thúc trình chiếu"), s.close)
        return m

    def ask_slide(self) -> None:
        n, ok = QInputDialog.getInt(self, tr("Đi tới slide"), tr("Số slide:"), self.show_.index + 1, 1, len(self.show_.doc))
        if ok:
            self.show_.go_to(n - 1)

    def all_slides(self) -> None:
        self.grid = SlideGrid(self.show_, self.window())
        self.grid.show()
        self.grid.setFocus()


class SlideGrid(QListWidget):
    """Every slide as a small picture, on top of the show; pick one to go there."""

    def __init__(self, show: Show, parent: QWidget) -> None:
        super().__init__(parent)
        self.show_ = show
        self.setViewMode(QListWidget.ViewMode.IconMode)
        self.setResizeMode(QListWidget.ResizeMode.Adjust)
        self.setMovement(QListWidget.Movement.Static)
        w = 220
        self.setIconSize(QSize(w, round(w * show.renderer.slide_h / show.renderer.slide_w)))
        self.setSpacing(12)
        self.setStyleSheet("QListWidget{background:#20242A;color:white;border:none} QListWidget::item:selected{background:#D9572B}")
        for i, s in enumerate(show.doc.slides):
            pm = QPixmap.fromImage(show.renderer.render_image(s, w, RenderOptions(edit_mode=False)))
            self.addItem(QListWidgetItem(pm, f"{i + 1}. {show.doc.slide_title(s)}"[:32]))
        self.setCurrentRow(show.index)
        self.itemClicked.connect(self._pick)
        self.itemActivated.connect(self._pick)
        self.setGeometry(parent.rect())

    def _pick(self, it: Any) -> None:
        self.show_.go_to(self.row(it))
        self._done()

    def _done(self) -> None:
        self.hide()
        self.deleteLater()

    def keyPressEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        self._done() if e.key() == Qt.Key.Key_Escape else super().keyPressEvent(e)


class AudienceWindow(Screen):
    """Full screen, the pointer hides after a moment."""

    def __init__(self, show: Show) -> None:
        super().__init__(show)
        self.setWindowTitle(tr('Trình chiếu - MiniPresentation'))
        self._hide = QTimer(self)
        self._hide.setSingleShot(True)
        self._hide.setInterval(2500)
        self._hide.timeout.connect(lambda: self.setCursor(Qt.CursorShape.BlankCursor) if show.tool in ("arrow", "laser") else None)
        show.slideChanged.connect(self._cursor)
        self._cursor()

    def _cursor(self) -> None:
        t = self.show_.tool
        self.setCursor(Qt.CursorShape.BlankCursor if t == "laser" else (Qt.CursorShape.CrossCursor if t != "arrow" else Qt.CursorShape.ArrowCursor))
        self._hide.start()

    def moved(self) -> None:
        self._hide.start()

    def closeEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        self.show_.close()
        super().closeEvent(e)


class PresenterWindow(QWidget):
    """Current slide, next slide, notes, clock and tools, for the person speaking."""

    def __init__(self, show: Show, notes: Any) -> None:
        super().__init__()
        self.show_, self.notes_of = show, notes
        self.setObjectName("PresenterView")
        self.setWindowTitle(tr("Chế độ diễn giả - MiniPresentation"))
        self.resize(1180, 700)
        self.setStyleSheet("#PresenterView{background:#23272E} QLabel{color:#E8EAED;background:transparent} QToolButton{color:#E8EAED;background:#343A43;border:1px solid #474E59;border-radius:5px;padding:5px 9px}"
                           "QToolButton:hover{background:#434B57} QToolButton:checked{background:#D9572B;border-color:#D9572B} QPlainTextEdit{background:#2C313A;color:#F1F3F4;border:1px solid #474E59}")
        lay = QVBoxLayout(self)
        top = QHBoxLayout()
        self.timer, self.where, self.now = QLabel(), QLabel(), QLabel()
        self.timer.setStyleSheet("font-size:22px;font-weight:600")
        self.now.setStyleSheet("font-size:16px")
        self.where.setStyleSheet("font-size:16px")
        top.addWidget(self.timer)
        self.pause = self._button(tr("Tạm dừng"), "p_pause", show.pause)
        top.addWidget(self.pause)
        top.addStretch(1)
        top.addWidget(self.where)
        top.addStretch(1)
        top.addWidget(self.now)
        lay.addLayout(top)
        mid = QHBoxLayout()
        self.screen_ = Screen(show)
        self.screen_.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        mid.addWidget(self.screen_, 3)
        side = QVBoxLayout()
        side.addWidget(QLabel(tr("Slide tiếp theo")))
        self.next = QLabel()
        self.next.setMinimumSize(300, 170)
        self.next.setAlignment(Qt.AlignmentFlag.AlignCenter)
        side.addWidget(self.next)
        side.addWidget(QLabel(tr("Ghi chú")))
        self.text = QPlainTextEdit()
        self.text.setReadOnly(True)
        self.text.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.size_ = 15
        side.addWidget(self.text, 1)
        zoom = QHBoxLayout()
        zoom.addWidget(self._button("A-", "", lambda: self._font(-1)))
        zoom.addWidget(self._button("A+", "", lambda: self._font(1)))
        zoom.addStretch(1)
        side.addLayout(zoom)
        mid.addLayout(side, 2)
        lay.addLayout(mid, 1)
        bar = QHBoxLayout()
        bar.addStretch(1)
        self.tools = {}
        for key, name, ic in (("arrow", TOOLS["arrow"], "p_cursor"), ("laser", TOOLS["laser"], "p_laser"), ("pen", TOOLS["pen"], "p_pen"), ("highlighter", TOOLS["highlighter"], "p_marker"),
                              ("eraser", TOOLS["eraser"], "p_eraser")):
            b = self._button("", ic, lambda k=key: show.set_tool(k), name)
            b.setCheckable(True)
            self.tools[key] = b
            bar.addWidget(b)
        bar.addSpacing(16)
        bar.addWidget(self._button(tr("Trước"), "p_prev", show.previous))
        bar.addWidget(self._button(tr("Tiếp"), "p_next", show.next))
        bar.addSpacing(16)
        bar.addWidget(self._button(tr("Tất cả slide"), "p_grid", self.screen_.all_slides))
        self.black = self._button(tr("Màn hình đen"), "p_black", lambda: show.set_blank("black"))
        bar.addWidget(self.black)
        bar.addWidget(self._button(tr("Kết thúc"), "p_stop", show.close))
        bar.addStretch(1)
        lay.addLayout(bar)
        show.slideChanged.connect(self.sync)
        self._clock = QTimer(self)
        self._clock.setInterval(500)
        self._clock.timeout.connect(self._time)
        self._clock.start()
        QShortcut(QKeySequence("Ctrl+W"), self, show.close)
        self._font(0)
        self.sync()
        self._time()
        self.screen_.setFocus()

    def _button(self, text: str, ic: str, fn: Any, tip: str = "") -> QToolButton:
        b = QToolButton()
        b.setText(text)
        b.setToolTip(tip or text)
        b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        if ic:
            b.setIcon(icon(ic, "#E8EAED"))
            b.setIconSize(QSize(18, 18))
        b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon if text and ic else (Qt.ToolButtonStyle.ToolButtonTextOnly if text else Qt.ToolButtonStyle.ToolButtonIconOnly))
        b.clicked.connect(lambda _=False: fn())
        return b

    def _font(self, d: int) -> None:
        self.size_ = max(9, min(40, self.size_ + d * 2))
        f = self.text.font()
        f.setPointSize(self.size_)
        self.text.setFont(f)

    def _time(self) -> None:
        self.timer.setText(clock(self.show_.elapsed()))
        self.now.setText(_dt.datetime.now().strftime("%H:%M"))

    def sync(self) -> None:
        s = self.show_
        self.where.setText(tr("Hết bài trình chiếu") if s.at_end else tr("Slide {v} trên {n}", v=s.index + 1, n=len(s.doc)))
        self.pause.setText(tr("Tiếp tục") if s.paused else tr("Tạm dừng"))
        for k, b in self.tools.items():
            b.setChecked(k == s.tool)
        self.text.setPlainText("" if s.at_end else self.notes_of(s.slide()) or tr("(Slide này không có ghi chú)"))
        i = None if s.at_end else s.next_index()
        if i is None:
            self.next.setPixmap(QPixmap())
            self.next.setText(tr("(Hết)"))
        else:
            self.next.setPixmap(QPixmap.fromImage(s.renderer.render_image(s.doc.slides[i], 300, RenderOptions(edit_mode=False))))

    def keyPressEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        self.screen_.keyPressEvent(e)

    def closeEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        self.show_.close()
        super().closeEvent(e)


class RehearseBar(QWidget):
    """Small window with the time of this slide and of the whole rehearsal."""

    def __init__(self, show: Show, parent: QWidget) -> None:
        super().__init__(parent)
        self.show_ = show
        self.setAutoFillBackground(True)
        pal = self.palette()
        pal.setColor(self.backgroundRole(), QColor("#2C313A"))
        self.setPalette(pal)
        lay = QHBoxLayout(self)
        self.label = QLabel()
        self.label.setStyleSheet("color:white;font-size:16px")
        lay.addWidget(self.label)
        t = QTimer(self)
        t.setInterval(200)
        t.timeout.connect(self._sync)
        t.start()
        self._sync()

    def _sync(self) -> None:
        self.label.setText(tr("Slide này: {a}   Tổng: {b}", a=clock(self.show_.slide_elapsed()), b=clock(self.show_.elapsed())))
        self.adjustSize()
        self.move(12, 12)
