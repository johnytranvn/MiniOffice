"""Plays a slide: pictures of its objects are moved, faded and clipped as the effects ask. Used by preview and slide show."""
from __future__ import annotations

import math
from dataclasses import dataclass, field
from typing import Any

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QPainter, QPainterPath, QPixmap

from minioffice.modules.slides import objects
from minioffice.modules.slides.animation import effects as fx
from minioffice.modules.slides.animation.transitions import clip
from minioffice.modules.slides.oox import child, local
from minioffice.modules.slides.render import PX, RenderOptions, shape_id


@dataclass
class Pose:
    visible: bool = True
    opacity: float = 1.0
    dx: float = 0.0
    dy: float = 0.0
    scale: float = 1.0
    rot: float = 0.0
    clips: list[tuple[str, str, float]] = field(default_factory=list)


@dataclass
class Layer:
    pix: QPixmap
    rect: QRectF            # place on the slide, in pixels at 96 dpi
    sid: str = ""           # "" = objects that never move
    para: int | None = None
    pose: Pose = field(default_factory=Pose)


@dataclass
class _Run:
    effect: fx.Effect
    begin: float
    end: float


def path_point(path: str, t: float) -> QPointF:
    """Point of a motion path (fractions of the slide) at progress *t*."""
    pp, words, i, cmd = QPainterPath(QPointF(0, 0)), path.replace(",", " ").split(), 0, "L"
    try:
        while i < len(words):
            w = words[i]
            if w[0].isalpha():
                cmd = w.upper()
                i += 1
                if cmd == "Z":
                    pp.closeSubpath()
                continue
            n = 6 if cmd == "C" else 2
            v = [float(x) for x in words[i:i + n]]
            i += n
            if cmd == "M":
                pp.moveTo(v[0], v[1])
                cmd = "L"
            elif cmd == "C":
                pp.cubicTo(*v)
            else:
                pp.lineTo(v[0], v[1])
    except (ValueError, TypeError):
        return QPointF()
    return pp.pointAtPercent(max(0.0, min(1.0, t))) if pp.elementCount() > 1 else QPointF()


class Stage:
    def __init__(self, renderer: Any, slide: Any, width: int, animate: bool = True, only: list[str] | None = None) -> None:
        self.r, self.slide = renderer, slide
        self.w, self.h = renderer.slide_w / PX, renderer.slide_h / PX
        self.k = max(1, width) / self.w
        self.effects = fx.read(slide) if animate else []
        have = {shape_id(objects.core(e)) for e in objects.objects(slide)}
        self.effects = [e for e in self.effects if e.sid in have and (only is None or e.sid in only)]
        self.steps = fx.groups([e for e in self.effects if not e.trigger])
        self.triggers: dict[str, list] = {}
        for t in dict.fromkeys(e.trigger for e in self.effects if e.trigger):
            self.triggers[t] = fx.groups([e for e in self.effects if e.trigger == t])
        self.auto = bool(self.steps and self.steps[0][0][0].start != "click")
        self.next = 0
        self.time = 0.0
        self.runs: list[_Run] = []
        self.done: list[fx.Effect] = []
        self.layers: list[Layer] = []
        self._trigger_at: dict[str, int] = {}
        self._render()
        self._settle()

    # -------------------------------------------------------- pictures
    def _pixmap(self, w: float, h: float) -> QPixmap:
        pm = QPixmap(max(1, math.ceil(w * self.k)), max(1, math.ceil(h * self.k)))
        pm.fill(Qt.GlobalColor.transparent)
        return pm

    def _render(self) -> None:
        own = self.r.owner(self.slide)
        moving = {e.sid for e in self.effects}
        full = QRectF(0, 0, self.w, self.h)
        opts = RenderOptions(edit_mode=False)
        base = Layer(self._pixmap(self.w, self.h), full)
        p = self._painter(base.pix, full)
        self.r.paint_background(p, own)
        self.r.paint_decorations(p, own, opts)
        p.end()
        self.layers = [base]
        for el in objects.objects(self.slide):
            c = objects.core(el)
            sid = shape_id(c)
            if sid not in moving:
                if self.layers[-1].sid:
                    self.layers.append(Layer(self._pixmap(self.w, self.h), full))
                p = self._painter(self.layers[-1].pix, full)
                self.r.paint_element(p, el, own, opts)
                p.end()
                continue
            f = self.r.frame(el, own)
            if f is None:
                continue
            paras = sorted({e.para for e in self.effects if e.sid == sid and e.para is not None})
            pad = 60
            box = f.bounds().adjusted(-pad, -pad, pad, pad)
            if local(c) == "graphicFrame":
                box.setBottom(max(box.bottom(), self.h))
            if paras:
                n = len([x for x in child(c, "txBody") if local(x) == "p"])
                for part in [None, *range(n)]:
                    o = RenderOptions(edit_mode=False, paras={sid: {part}} if part is not None else {}, hide_text=sid if part is None else None)
                    lay = Layer(self._pixmap(box.width(), box.height()), box, sid, part if part is not None else -1)
                    p = self._painter(lay.pix, box)
                    if part is None:
                        self.r.paint_element(p, el, own, o)
                    else:
                        self._text_only(p, c, own, f, o)
                    p.end()
                    self.layers.append(lay)
            else:
                lay = Layer(self._pixmap(box.width(), box.height()), box, sid)
                p = self._painter(lay.pix, box)
                self.r.paint_element(p, el, own, opts)
                p.end()
                self.layers.append(lay)

    def _text_only(self, p: QPainter, el: Any, own: Any, f: Any, o: RenderOptions) -> None:
        p.setTransform(f.transform(), True)
        self.r._text(p, el, own, f, o)

    def _painter(self, pm: QPixmap, box: QRectF) -> QPainter:
        p = QPainter(pm)
        self.r.hints(p)
        p.scale(self.k, self.k)
        p.translate(-box.topLeft())
        return p

    # ------------------------------------------------------------ time
    def _layers_of(self, e: fx.Effect) -> list[Layer]:
        """An effect without paragraph moves the whole object; with one, the shape itself stays."""
        return [x for x in self.layers if x.sid == e.sid and (e.para is None or x.para == e.para)]

    def _settle(self) -> None:
        """Poses from the finished and the running effects."""
        for lay in self.layers:
            if lay.sid:
                first = next((e for e in self.effects if lay in self._layers_of(e) and e.cls in ("entr", "exit")), None)
                lay.pose = Pose(visible=first is None or first.cls == "exit")
        for e in self.done:
            self._pose(e, 1.0)
        for r in self.runs:
            if self.time >= r.begin:
                d = max(1e-6, r.effect.duration)
                t = (self.time - r.begin) / d
                self._pose(r.effect, 1.0 if self.time >= r.end else t % 1.0)

    def _pose(self, e: fx.Effect, t: float) -> None:
        for lay in self._layers_of(e):
            q = lay.pose
            out = e.cls == "exit"
            if e.cls in ("entr", "exit"):
                q.visible = not (out and t >= 1)
                u = 1 - t if out else t
                if u >= 1:
                    q.opacity, q.clips = 1.0, []
                    continue
                k = e.kind
                if k in ("fade", "other", "float", "zoom"):
                    q.opacity = u
                if k == "zoom":
                    q.scale *= max(0.001, u)
                elif k == "float":
                    q.dy += (1 - u) * (0.1 if e.option == "up" else -0.1) * self.h
                elif k == "fly":
                    r = lay.rect
                    s = (1 - u)
                    q.dx += s * {"l": -r.right(), "r": self.w - r.left()}.get(e.option, 0.0)
                    q.dy += s * {"t": -r.bottom(), "b": self.h - r.top()}.get(e.option, 0.0)
                elif k == "wipe":
                    q.clips = [("wipe", {"b": "u", "t": "d", "l": "r", "r": "l"}[e.option], u)]
                elif k == "split":
                    q.clips = [("split", e.option, u)]
                elif k == "bounce":
                    q.dx += -(1 - min(1.0, u / 0.91)) * 0.25 * self.w
                    for a, b, hgt in ((0.0, 0.332, 0.5), (0.332, 0.664, 1 / 3), (0.664, 0.83, 1 / 9), (0.83, 0.912, 1 / 27)):
                        if a <= u < b:
                            q.dy -= math.sin(math.pi * (0.5 + (u - a) / (b - a) / 2 if a == 0 else (u - a) / (b - a))) * hgt * self.h * 0.6
                    q.opacity = min(1.0, u / 0.15)
            elif e.kind == "spin":
                q.rot += float(e.option or 360) * t
            elif e.kind == "grow":
                q.scale *= 1 + (float(e.option or 150) / 100 - 1) * t
            elif e.kind == "path":
                s = t * t * (3 - 2 * t)
                pt = path_point(e.path, s)
                q.dx += pt.x() * self.w
                q.dy += pt.y() * self.h
            elif e.cls == "emph":  # unknown emphasis: a short pulse
                q.scale *= 1 + 0.08 * math.sin(math.pi * t)

    def _start(self, click: list[list[fx.Effect]]) -> None:
        self._finish_runs()
        at = self.time
        for step in click:
            end = at
            for e in step:
                b = at + e.delay
                r = _Run(e, b, b + max(0.001, e.duration) * max(1.0, e.repeat))
                self.runs.append(r)
                end = max(end, r.end)
            at = end
        self._settle()

    def _finish_runs(self) -> None:
        self.done += [r.effect for r in self.runs]
        self.runs = []

    def begin(self) -> None:
        """The slide is shown: effects that do not wait for a click start."""
        if self.auto and self.next == 0:
            self.next = 1
            self._start(self.steps[0])

    def advance(self) -> bool:
        """The next click. False when the slide has nothing left to play."""
        if self.busy():
            self._finish_runs()
            self._settle()
            if self.next >= len(self.steps):
                return True
        if self.next < len(self.steps):
            self.next += 1
            self._start(self.steps[self.next - 1])
            return True
        return False

    def back(self) -> bool:
        if self.next <= (1 if self.auto else 0):
            return False
        self.next -= 1
        self.runs = []
        self.done = [e for click in self.steps[:self.next] for step in click for e in step]
        self._settle()
        return True

    def trigger(self, sid: str) -> bool:
        clicks = self.triggers.get(sid)
        if not clicks:
            return False
        i = self._trigger_at.get(sid, 0)
        if i >= len(clicks):
            i = 0
            mine = {id(e) for c in clicks for s in c for e in s}
            self._finish_runs()
            self.done = [e for e in self.done if id(e) not in mine]
        self._trigger_at[sid] = i + 1
        self._start(clicks[i])
        return True

    def finish_all(self) -> None:
        self.runs, self.next = [], len(self.steps)
        self.done = [e for click in self.steps for step in click for e in step]
        self._settle()

    def busy(self) -> bool:
        return any(self.time < r.end for r in self.runs)

    def tick(self, seconds: float) -> bool:
        """Move on in time; True while something is moving."""
        if not self.runs:
            return False
        self.time += seconds
        self._settle()
        if not self.busy():
            self._finish_runs()
            return False
        return True

    # ----------------------------------------------------------- paint
    def paint(self, p: QPainter, target: QRectF) -> None:
        p.save()
        p.setClipRect(target, Qt.ClipOperation.IntersectClip)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        p.translate(target.topLeft())
        s = target.width() / self.w
        p.scale(s, s)
        for lay in self.layers:
            q = lay.pose
            if not q.visible:
                continue
            p.save()
            c = lay.rect.center()
            p.translate(c.x() + q.dx, c.y() + q.dy)
            p.rotate(q.rot)
            p.scale(q.scale, q.scale)
            p.translate(-c)
            for kind, o, t in q.clips:
                p.setClipPath(clip(lay.rect.adjusted(60, 60, -60, -60), kind, o, t), Qt.ClipOperation.IntersectClip)
            p.setOpacity(max(0.0, min(1.0, q.opacity)))
            w, h = lay.pix.width() / self.k, lay.pix.height() / self.k
            p.drawPixmap(QRectF(lay.rect.x(), lay.rect.y(), w, h), lay.pix, QRectF(lay.pix.rect()))
            p.restore()
        p.restore()

    def picture(self) -> QPixmap:
        pm = QPixmap(max(1, round(self.w * self.k)), max(1, round(self.h * self.k)))
        pm.fill(Qt.GlobalColor.white)
        p = QPainter(pm)
        self.paint(p, QRectF(pm.rect()))
        p.end()
        return pm


