"""The running slide show: which slide, which effects, ink, pointer, clock. Windows only paint it and pass on input."""
from __future__ import annotations

import time
from typing import Any

from PySide6.QtCore import QObject, QPointF, QRectF, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QPainter, QPainterPath, QPen, QPixmap

from minioffice.i18n import tr
from minioffice.modules.slides import objects
from minioffice.modules.slides.animation import transitions as trn
from minioffice.modules.slides.animation.stage import Stage
from minioffice.modules.slides.oox import child, tag
from minioffice.modules.slides.render import media_kind, nv, shape_id
from minioffice.modules.slides.show.media import Player

TOOLS = {"arrow": tr("Con trỏ"), "laser": tr("Con trỏ laser"), "pen": tr("Bút"), "highlighter": tr("Bút dạ quang"), "eraser": tr("Tẩy")}


class Show(QObject):
    changed = Signal()              # something to repaint
    slideChanged = Signal()
    finished = Signal()

    def __init__(self, doc: Any, renderer: Any, order: list[int], start: int = 0, width: int = 1280, loop: bool = False, animate: bool = True, timings: bool = True,
                 rehearse: bool = False) -> None:
        super().__init__()
        self.doc, self.renderer = doc, renderer
        self.order = order or list(range(len(doc)))
        self.pos = max(0, min(start, len(self.order) - 1))
        self.width, self.loop, self.animate, self.timings, self.rehearse = max(320, width), loop, animate, timings, rehearse
        self.stage: Stage | None = None
        self.blank = ""                      # "", "black", "white"
        self.at_end = False
        self.paused = False
        self.tool = "arrow"
        self.pen_color = QColor("#E5484D")
        self.laser: QPointF | None = None    # in slide coordinates
        self.ink: dict[int, list[tuple[QPainterPath, QColor, float, float]]] = {}
        self.stroke: QPainterPath | None = None
        self.times: dict[int, float] = {}
        self.player = Player(self.changed.emit, self)
        self._trans: tuple[trn.Transition, QPixmap | None, float] | None = None
        self._auto: float | None = None
        self._slide_time = 0.0
        self._total = 0.0
        self._last = time.monotonic()
        self._timer = QTimer(self)
        self._timer.setInterval(16)
        self._timer.timeout.connect(self._tick)
        self._enter(None)
        self._timer.start()

    # ----------------------------------------------------------- state
    @property
    def index(self) -> int:
        """Position in the presentation of the slide being shown."""
        return self.order[self.pos]

    def slide(self) -> Any:
        return self.doc.slides[self.index]

    def next_index(self) -> int | None:
        if self.pos + 1 < len(self.order):
            return self.order[self.pos + 1]
        return self.order[0] if self.loop else None

    def elapsed(self) -> float:
        return self._total

    def slide_elapsed(self) -> float:
        return self._slide_time

    # ---------------------------------------------------------- moving
    def _enter(self, old: QPixmap | None, done: bool = False) -> None:
        self.player.stop()
        slide = self.slide()
        self.at_end, self.blank = False, ""
        self.stage = Stage(self.renderer, slide, self.width, self.animate)
        t = trn.read(slide)
        self._auto = t.after if self.timings and not self.rehearse else None
        self._slide_time = 0.0
        self._trans = (t, old, 0.0) if old is not None and t.kind != "none" and self.animate and not done else None
        if done:
            self.stage.finish_all()
        elif self._trans is None:
            self.stage.begin()
        if t.sound_rid and not done:
            try:
                self.player.sound(slide.part.related_part(t.sound_rid).blob)
            except KeyError:
                pass
        self.slideChanged.emit()
        self.changed.emit()

    def _note_time(self) -> None:
        self.times[self.index] = self.times.get(self.index, 0.0) + self._slide_time

    def _go(self, pos: int, done: bool = False, transition: bool = True) -> None:
        old = self.stage.picture() if transition and self.stage is not None and not self.at_end else None
        self._note_time()
        self.pos = pos
        self._enter(old, done)

    def next(self) -> None:
        """What a click, Space or the right arrow does."""
        if self.blank:
            self.unblank()
            return
        if self.at_end:
            self.close()
            return
        if self._trans is not None:
            self._trans = None
            self.stage.begin()
            self.changed.emit()
            return
        if self.stage.advance():
            self.changed.emit()
            return
        self.next_slide()

    def next_slide(self) -> None:
        if self.pos + 1 < len(self.order):
            self._go(self.pos + 1)
        elif self.loop:
            self._go(0)
        else:
            self._note_time()
            self._slide_time = 0.0
            self.at_end = True
            self.player.stop()
            self.slideChanged.emit()
            self.changed.emit()

    def previous(self) -> None:
        if self.blank:
            self.unblank()
        elif self.at_end:
            self.at_end = False
            self._enter(None, done=True)
        elif self._trans is None and self.stage.back():
            self.changed.emit()
        elif self.pos > 0:
            self._go(self.pos - 1, done=True, transition=False)

    def go_to(self, index: int) -> None:
        """Show the slide at *index* of the presentation, also when it is not part of the show."""
        if not 0 <= index < len(self.doc):
            return
        if index in self.order:
            self._go(self.order.index(index))
        else:
            self.order.insert(self.pos + 1, index)
            self._go(self.pos + 1)

    def first(self) -> None:
        self._go(0)

    def last(self) -> None:
        self._go(len(self.order) - 1)

    def go(self, delta: int) -> None:
        self.next() if delta > 0 else self.previous()

    def close(self) -> None:
        if self._timer.isActive():
            self._note_time() if not self.at_end else None
            self._timer.stop()
            self.player.stop()
            self.finished.emit()

    # ----------------------------------------------------------- modes
    def set_blank(self, mode: str) -> None:
        self.blank = "" if self.blank == mode else mode
        self.changed.emit()

    def unblank(self) -> None:
        self.blank = ""
        self.changed.emit()

    def pause(self, on: bool | None = None) -> None:
        self.paused = not self.paused if on is None else on
        self.slideChanged.emit()

    def set_tool(self, tool: str) -> None:
        self.tool, self.laser = tool, None
        self.slideChanged.emit()
        self.changed.emit()

    # ------------------------------------------------------------ time
    def _tick(self) -> None:
        now = time.monotonic()
        self.step(min(0.25, now - self._last))
        self._last = now

    def step(self, dt: float) -> None:
        if self.paused or self.at_end or self.stage is None:
            return
        self._total += dt
        self._slide_time += dt
        if self._trans is not None:
            t, old, at = self._trans
            at += dt
            self._trans = (t, old, at) if at < max(0.05, t.duration) else None
            if self._trans is None:
                self.stage.begin()
            self.changed.emit()
            return
        if self.stage.busy():
            self.stage.tick(dt)
            self.changed.emit()
        elif self._auto is not None and self._slide_time >= self._auto and not self.blank:
            if not self.stage.advance():
                self.next_slide()
            self.changed.emit()

    # ----------------------------------------------------------- input
    def hit(self, at: QPointF) -> Any | None:
        own = self.renderer.owner(self.slide())
        for e in reversed(objects.objects(self.slide())):
            f = self.renderer.frame(e, own)
            if f is not None and not objects.is_hidden(e) and QRectF(0, 0, f.w, f.h).contains(f.transform().inverted()[0].map(at)):
                return e
        return None

    def click(self, at: QPointF) -> None:
        """A click on the slide: triggers, media and links first, otherwise the next step."""
        if not self.at_end and not self.blank and self._trans is None:
            e = self.hit(at)
            if e is not None:
                c = objects.core(e)
                if self.stage.trigger(shape_id(c)):
                    self.changed.emit()
                    return
                if media_kind(c) and self.player.toggle(self.slide(), e, shape_id(c)):
                    return
                if self.follow(e):
                    return
        self.next()

    def link_of(self, e: Any) -> Any | None:
        c = objects.core(e)
        node = child(nv(c), "hlinkClick")
        return node if node is not None else next((h for h in c.iter(tag("a:hlinkClick"))), None)

    def follow(self, e: Any) -> bool:
        node = self.link_of(e)
        if node is None:
            return False
        act = node.get("action", "")
        rel = self.slide().part.rels._rels.get(node.get(tag("r:id"), ""))
        if "hlinkshowjump" in act:
            how = act.rpartition("=")[2]
            {"nextslide": self.next_slide, "previousslide": lambda: self.pos > 0 and self._go(self.pos - 1, True), "firstslide": self.first, "lastslide": self.last,
             "endshow": self.close}.get(how, lambda: None)()
            return True
        if "hlinksldjump" in act and rel is not None and not rel.is_external:
            i = next((k for k, s in enumerate(self.doc.slides) if s.part is rel.target_part), None)
            if i is not None:
                self.go_to(i)
            return True
        if rel is not None and rel.is_external and rel.target_ref.lower().startswith(("http://", "https://", "mailto:")):
            from PySide6.QtCore import QUrl
            from PySide6.QtGui import QDesktopServices

            QDesktopServices.openUrl(QUrl(rel.target_ref))
            return True
        return False

    def ink_press(self, at: QPointF) -> None:
        if self.tool == "eraser":
            self.erase(at)
        else:
            self.stroke = QPainterPath(at)

    def ink_move(self, at: QPointF) -> None:
        if self.tool == "eraser":
            self.erase(at)
        elif self.stroke is not None:
            self.stroke.lineTo(at)
            self.changed.emit()

    def ink_release(self) -> None:
        if self.stroke is not None and self.stroke.elementCount() > 1:
            wide = self.tool == "highlighter"
            self.ink.setdefault(self.index, []).append((self.stroke, QColor("#FFE14D") if wide else self.pen_color, 18 if wide else 3, 0.45 if wide else 1.0))
        self.stroke = None
        self.changed.emit()

    def erase(self, at: QPointF) -> None:
        r = QRectF(at.x() - 8, at.y() - 8, 16, 16)
        items = self.ink.get(self.index, [])
        left = [s for s in items if not s[0].intersects(r) and not any(r.contains(QPointF(s[0].elementAt(i).x, s[0].elementAt(i).y)) for i in range(s[0].elementCount()))]
        if len(left) != len(items):
            self.ink[self.index] = left
            self.changed.emit()

    def clear_ink(self) -> None:
        self.ink.pop(self.index, None)
        self.changed.emit()

    # ----------------------------------------------------------- paint
    def target(self, area: QRectF) -> QRectF:
        """Where the slide goes inside *area*."""
        w, h = self.stage.w, self.stage.h
        k = min(area.width() / w, area.height() / h)
        return QRectF(area.center().x() - w * k / 2, area.center().y() - h * k / 2, w * k, h * k)

    def paint(self, p: QPainter, area: QRectF) -> None:
        p.fillRect(area, QColor("white") if self.blank == "white" else QColor("black"))
        if self.blank or self.stage is None:
            return
        if self.at_end:
            p.setPen(QColor("white"))
            p.drawText(area, Qt.AlignmentFlag.AlignCenter, tr('Kết thúc trình chiếu. Nhấp chuột hoặc nhấn Esc để thoát.'))
            return
        r = self.target(area)
        if self._trans is not None:
            t, old, at = self._trans
            trn.paint(p, r, old, self._first_picture(), t, at / max(0.05, t.duration))
        else:
            self.stage.paint(p, r)
            self._paint_video(p, r)
        p.save()
        p.setClipRect(r)
        p.translate(r.topLeft())
        k = r.width() / self.stage.w
        p.scale(k, k)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        strokes = list(self.ink.get(self.index, []))
        if self.stroke is not None:
            wide = self.tool == "highlighter"
            strokes.append((self.stroke, QColor("#FFE14D") if wide else self.pen_color, 18 if wide else 3, 0.45 if wide else 1.0))
        for path, color, width, alpha in strokes:
            c = QColor(color)
            c.setAlphaF(alpha)
            p.strokePath(path, QPen(c, width, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
        if self.laser is not None and self.tool == "laser":
            p.setPen(Qt.PenStyle.NoPen)
            for size, a in ((13, 60), (8, 120), (4, 255)):
                p.setBrush(QColor(255, 40, 40, a))
                p.drawEllipse(self.laser, size, size)
        p.restore()

    def _first_picture(self) -> QPixmap:
        if getattr(self, "_pic_for", None) is not self.stage:
            self._pic_for, self._pic = self.stage, self.stage.picture()
        return self._pic

    def _paint_video(self, p: QPainter, r: QRectF) -> None:
        if not self.player.frames:
            return
        own, k = self.renderer.owner(self.slide()), r.width() / self.stage.w
        for sid, img in self.player.frames.items():
            e = objects.find(self.slide(), sid)
            f = self.renderer.frame(e, own) if e is not None else None
            if f is not None:
                p.save()
                p.translate(r.topLeft())
                p.scale(k, k)
                p.setTransform(f.transform(), True)
                p.drawImage(QRectF(0, 0, f.w, f.h), img)
                p.restore()
