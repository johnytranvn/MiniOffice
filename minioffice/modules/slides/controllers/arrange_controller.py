"""Place of objects: moving, size, order, alignment, distribution, groups, rotation and flips."""
from __future__ import annotations

import copy
from typing import Any

from PySide6.QtWidgets import QInputDialog

from minioffice.i18n import tr
from minioffice.modules.slides import objects
from minioffice.modules.slides.animation import effects as fx
from minioffice.modules.slides.controllers.base import Controller
from minioffice.modules.slides.oox import tag
from minioffice.modules.slides.render import Frame, shape_id


class ArrangeController(Controller):
    to_slide = False     # align to the slide even when several objects are selected

    def set_frames(self, frames: dict[str, Frame], text: str, merge: str = "") -> None:
        with self.tab.change(text, merge=merge):
            for sid, f in frames.items():
                el = objects.find(self.slide, sid)
                if el is not None:
                    objects.set_frame(el, f)
            self._connectors(frames)

    def _connectors(self, moved: dict[str, Frame]) -> None:
        """Connectors that are glued to a moved object follow it."""
        from PySide6.QtCore import QPointF

        for el in objects.objects(self.slide):
            c = objects.core(el)
            st, en = next(c.iter(tag("a:stCxn")), None), next(c.iter(tag("a:endCxn")), None)
            sid = shape_id(c)
            if (st is None and en is None) or sid in moved or not any(x is not None and x.get("id") in moved for x in (st, en)):
                continue
            f = self.frame(el)
            a = QPointF(f.x + (f.w if f.flip_h else 0), f.y + (f.h if f.flip_v else 0))
            b = QPointF(f.x + (0 if f.flip_h else f.w), f.y + (0 if f.flip_v else f.h))
            ends = []
            for x, old in ((st, a), (en, b)):
                g = self.frame(objects.find(self.slide, x.get("id"))) if x is not None and objects.find(self.slide, x.get("id")) is not None else None
                if g is None:
                    ends.append(old)
                    continue
                k = int(x.get("idx", 0)) % 4
                ends.append(g.transform().map(QPointF(*((g.w / 2, 0), (0, g.h / 2), (g.w / 2, g.h), (g.w, g.h / 2))[k])))
            a, b = ends
            objects.set_frame(el, Frame(min(a.x(), b.x()), min(a.y(), b.y()), abs(a.x() - b.x()), abs(a.y() - b.y()), 0, a.x() > b.x(), a.y() > b.y()))

    def _frames(self) -> dict[str, Frame]:
        return {shape_id(objects.core(e)): copy.copy(f) for e in self.els() if (f := self.frame(e)) is not None}

    def nudge(self, dx: float, dy: float) -> None:
        fs = self._frames()
        for f in fs.values():
            f.x, f.y = f.x + dx, f.y + dy
        if fs:
            self.set_frames(fs, tr("Di chuyển"), merge="nudge" + ",".join(fs))

    def resize_by(self, dw: float, dh: float) -> None:
        fs = self._frames()
        for f in fs.values():
            f.w, f.h = max(4.0, f.w + dw), max(4.0, f.h - dh)
        if fs:
            self.set_frames(fs, tr("Đổi kích thước"), merge="size" + ",".join(fs))

    def set_values(self, **kw: float) -> None:
        """x, y, w, h (pixels) or rot (degrees) from the properties panel."""
        fs = self._frames()
        for sid, f in fs.items():
            old = copy.copy(f)
            for k, v in kw.items():
                setattr(f, k, v)
            el = objects.find(self.slide, sid)
            if objects.keeps_ratio(el) and old.w > 0 and old.h > 0:
                if "w" in kw and "h" not in kw:
                    f.h = old.h * f.w / old.w
                elif "h" in kw and "w" not in kw:
                    f.w = old.w * f.h / old.h
        if fs:
            self.set_frames(fs, tr("Vị trí và kích thước"), merge="values" + ",".join([*fs, *kw]))

    # ----------------------------------------------------------- order
    def _order(self, how: str, text: str) -> None:
        els = self.els()
        if els:
            with self.tab.change(text):
                objects.reorder(self.slide, els, how)

    def front(self) -> None:
        self._order("front", tr("Đưa lên trên cùng"))

    def back(self) -> None:
        self._order("back", tr("Đưa xuống dưới cùng"))

    def forward(self) -> None:
        self._order("forward", tr("Đưa lên trên"))

    def backward(self) -> None:
        self._order("backward", tr("Đưa xuống dưới"))

    # ----------------------------------------------------------- align
    def align_to_slide(self, on: bool) -> None:
        self.to_slide = on

    def align(self, how: str) -> None:
        """left, center, right, top, middle or bottom."""
        fs = self._frames()
        if not fs:
            return
        paper = self.tab.scene.paper.rect()
        box = paper if self.to_slide or len(fs) == 1 else objects.bounds(list(fs.values()))
        for f in fs.values():
            b = f.bounds()
            f.x += {"left": box.left() - b.left(), "center": box.center().x() - b.center().x(), "right": box.right() - b.right()}.get(how, 0.0)
            f.y += {"top": box.top() - b.top(), "middle": box.center().y() - b.center().y(), "bottom": box.bottom() - b.bottom()}.get(how, 0.0)
        self.set_frames(fs, tr("Căn đối tượng"))

    def distribute(self, how: str) -> None:
        """Equal gaps, horizontally ("h") or vertically ("v")."""
        fs = self._frames()
        if len(fs) < (2 if self.to_slide else 3):
            self.say(tr("Hãy chọn từ 3 đối tượng trở lên để chia đều"))
            return
        paper = self.tab.scene.paper.rect()
        horiz = how == "h"
        items = sorted(fs.values(), key=lambda f: f.bounds().center().x() if horiz else f.bounds().center().y())
        size = [f.bounds().width() if horiz else f.bounds().height() for f in items]
        box = paper if self.to_slide else objects.bounds(items)
        start, total = (box.left(), box.width()) if horiz else (box.top(), box.height())
        gap = (total - sum(size)) / (len(items) + 1 if self.to_slide else len(items) - 1)
        at = start + (gap if self.to_slide else 0)
        for f, s in zip(items, size):
            b = f.bounds()
            if horiz:
                f.x += at - b.left()
            else:
                f.y += at - b.top()
            at += s + gap
        self.set_frames(fs, tr("Chia đều"))

    def same_size(self, which: str) -> None:
        fs = self._frames()
        if len(fs) < 2:
            self.say(tr("Hãy chọn từ 2 đối tượng trở lên"))
            return
        first = next(iter(fs.values()))
        for f in fs.values():
            if which in ("w", "both"):
                f.w = first.w
            if which in ("h", "both"):
                f.h = first.h
        self.set_frames(fs, tr("Cùng kích thước"))

    # ---------------------------------------------------------- groups
    def group(self) -> None:
        els = self.els()
        if len(els) < 2:
            self.say(tr("Hãy chọn từ 2 đối tượng trở lên để nhóm"))
            return
        with self.tab.change(tr("Nhóm")):
            g = objects.group(self.slide, els, self.renderer, self.own)
            fx.prune(self.slide)
        self.tab.sel.set([shape_id(g)])

    def ungroup(self) -> None:
        els = [e for e in self.els() if objects.kind_of(e) == "group"]
        if not els:
            self.say(tr("Đối tượng đang chọn không phải nhóm"))
            return
        out: list[Any] = []
        with self.tab.change(tr("Bỏ nhóm")):
            for g in els:
                out += objects.ungroup(objects.core(g), self.renderer, self.own)
            fx.prune(self.slide)
        self.tab.sel.set([shape_id(objects.core(e)) for e in out])

    # -------------------------------------------------------- rotation
    def rotate(self, deg: float) -> None:
        fs = self._frames()
        for f in fs.values():
            f.rot = (f.rot + deg) % 360
        if fs:
            self.set_frames(fs, tr("Xoay"))

    def rotate_dialog(self) -> None:
        fs = self._frames()
        if fs:
            v, ok = QInputDialog.getDouble(self.tab, tr("Xoay"), tr("Góc xoay (độ):"), next(iter(fs.values())).rot, -360, 360, 1)
            if ok:
                for f in fs.values():
                    f.rot = v % 360
                self.set_frames(fs, tr("Xoay"))

    def flip(self, axis: str) -> None:
        fs = self._frames()
        for f in fs.values():
            if axis == "h":
                f.flip_h = not f.flip_h
            else:
                f.flip_v = not f.flip_v
            f.rot = -f.rot % 360
        if fs:
            self.set_frames(fs, tr("Lật"))

    # --------------------------------------------------------- objects
    def keep_ratio(self, on: bool) -> None:
        els = self.els()
        if els:
            with self.tab.change(tr("Khóa tỷ lệ")):
                for e in els:
                    objects.set_keep_ratio(e, on)

    def rename(self, sid: str, name: str) -> None:
        with self.tab.change(tr("Đổi tên đối tượng")):
            objects.set_name(objects.find(self.slide, sid), name)

    def set_visible(self, sid: str, on: bool) -> None:
        from minioffice.modules.slides.render import nv

        with self.tab.change(tr("Ẩn/hiện đối tượng")):
            c = nv(objects.core(objects.find(self.slide, sid)))
            if on:
                c.attrib.pop("hidden", None)
            else:
                c.set("hidden", "1")

    def selection_pane(self, on: bool = True) -> None:
        self.tab.right.show_page("objects" if on else None)
