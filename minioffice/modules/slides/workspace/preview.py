"""Plays a transition or the effects of the slide on top of the canvas; any click or key ends it."""
from __future__ import annotations

import time
from typing import Any

from PySide6.QtCore import QRectF, Qt, QTimer
from PySide6.QtGui import QColor, QPainter, QPixmap
from PySide6.QtWidgets import QWidget

from minioffice.modules.slides.animation import transitions as trn
from minioffice.modules.slides.animation.stage import Stage
from minioffice.modules.slides.render import RenderOptions


class Preview(QWidget):
    def __init__(self, canvas: Any) -> None:
        old = getattr(canvas, "preview", None)
        if old is not None:
            old.end()
        super().__init__(canvas.viewport())
        canvas.preview = self
        self.canvas, self.tab = canvas, canvas.tab
        self.area = QRectF(canvas.viewportTransform().mapRect(self.tab.scene.paper.rect()))
        self.setGeometry(canvas.viewport().rect())
        self.stage: Stage | None = None
        self.kind: trn.Transition | None = None
        self.old: QPixmap | None = None
        self.new: QPixmap | None = None
        self.at = 0.0
        self.rest = 0.0
        self.last = time.monotonic()
        self.timer = QTimer(self)
        self.timer.setInterval(16)
        self.timer.timeout.connect(self._tick)

    def _pic(self, slide: Any) -> QPixmap:
        w = max(1, round(self.area.width() * self.devicePixelRatioF()))
        return QPixmap.fromImage(self.tab.renderer.render_image(slide, w, RenderOptions(edit_mode=False)))

    def transition(self, t: trn.Transition) -> None:
        if t.kind == "none":
            self.end()
            return
        i = self.tab.current_index()
        self.kind = t
        self.old = self._pic(self.tab.doc.slides[i - 1]) if i > 0 else None
        self.new = self._pic(self.tab.current_slide())
        self._go()

    def effects(self, ids: list[str] | None = None) -> None:
        self.stage = Stage(self.tab.renderer, self.tab.current_slide(), round(self.area.width() * self.devicePixelRatioF()), only=ids)
        self.stage.begin()
        if not self.stage.busy():
            self.stage.advance()
        self._go()

    def _go(self) -> None:
        self.show()
        self.raise_()
        self.last = time.monotonic()
        self.timer.start()

    def _tick(self) -> None:
        now = time.monotonic()
        dt, self.last = min(0.1, now - self.last), now
        self.step(dt)

    def step(self, dt: float) -> None:
        if self.kind is not None:
            self.at += dt
            if self.at > self.kind.duration + 0.15:
                self.end()
                return
        elif not self.stage.tick(dt):
            self.rest += dt
            if self.rest > 0.25:
                self.rest = 0.0
                if not self.stage.advance():
                    self.end()
                    return
        self.update()

    def paintEvent(self, _e: Any) -> None:  # noqa: N802 - Qt API
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        p.fillRect(self.rect(), self.canvas.backgroundBrush())
        p.fillRect(self.area, QColor("white"))
        if self.kind is not None and self.new is not None:
            trn.paint(p, self.area, self.old, self.new, self.kind, min(1.0, self.at / max(0.05, self.kind.duration)))
        elif self.stage is not None:
            self.stage.paint(p, self.area)

    def mousePressEvent(self, _e: Any) -> None:  # noqa: N802 - Qt API
        self.end()

    def keyPressEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        self.end() if e.key() == Qt.Key.Key_Escape else super().keyPressEvent(e)

    def end(self) -> None:
        self.timer.stop()
        if getattr(self.canvas, "preview", None) is self:
            self.canvas.preview = None
        self.hide()
        self.deleteLater()
