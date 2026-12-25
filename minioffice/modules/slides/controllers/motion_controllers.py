"""Transitions and animations of the current slide."""
from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtWidgets import QFileDialog

from minioffice.i18n import tr
from minioffice.modules.slides import objects
from minioffice.modules.slides.animation import effects as fx
from minioffice.modules.slides.animation import transitions as trn
from minioffice.modules.slides.controllers.base import Controller
from minioffice.modules.slides.render import shape_id


class TransitionController(Controller):
    def current(self) -> trn.Transition:
        return trn.read(self.slide) if self.slide is not None else trn.Transition()

    def _set(self, merge: str = "", **kw: Any) -> None:
        if self.slide is None or not self.tab.may_change():
            return
        slides = self.tab.chosen_slides()
        with self.tab.change(tr("Hiệu ứng chuyển slide"), slides=slides, merge=merge):
            for s in slides:
                t = trn.read(s)
                for k, v in kw.items():
                    setattr(t, k, v)
                trn.write(s, t)

    def apply(self, kind: str, _on: bool = True) -> None:
        name, options, dur = trn.TRANSITIONS[kind]
        self._set(kind=kind, option=next(iter(options), ""), duration=dur or 0.7)
        if kind != "none" and self.slide is not None:
            self.preview()

    def option(self, key: str) -> None:
        self._set(option=key)
        self.preview()

    def duration(self, seconds: float) -> None:
        self._set("tdur", duration=seconds)

    def on_click(self, on: bool) -> None:
        self._set(on_click=on)

    def after(self, seconds: float | None) -> None:
        self._set("tafter", after=seconds)

    def sound(self, key: str) -> None:
        """A built-in sound, "" for none, or "file" to choose a WAV file."""
        if self.slide is None or not self.tab.may_change():
            return
        if key == "file":
            path = QFileDialog.getOpenFileName(self.tab, tr("Âm thanh chuyển slide"), "", tr("Âm thanh WAV (*.wav)"))[0]
            if not path:
                return
            name, blob = Path(path).name, Path(path).read_bytes()
        elif key:
            name, blob = trn.SOUNDS[key], trn.builtin_sound(key)
        slides = self.tab.chosen_slides()
        with self.tab.change(tr("Âm thanh chuyển slide"), slides=slides):
            for s in slides:
                t = trn.read(s)
                t.sound, t.sound_rid = (name, trn.add_sound(s, name, blob)) if key else ("", "")
                trn.write(s, t)

    def to_all(self) -> None:
        if self.slide is None or not self.tab.may_change():
            return
        t = trn.read(self.slide)
        blob = self.slide.part.related_part(t.sound_rid).blob if t.sound_rid else b""
        with self.tab.change(tr("Áp dụng cho tất cả"), slides=list(self.doc.slides)):
            for s in self.doc.slides:
                if s is not self.slide:
                    n = trn.Transition(**{**t.__dict__})
                    if t.kind == "other":
                        n.kind, n.raw = "fade", None
                    n.sound_rid = trn.add_sound(s, t.sound, blob) if blob else ""
                    trn.write(s, n)
        self.say(tr("Đã áp dụng hiệu ứng chuyển cho {n} slide", n=len(self.doc)))

    def preview(self) -> None:
        if self.slide is not None:
            self.tab.canvas.play_transition(self.current())


class AnimationController(Controller):
    def list(self) -> list[fx.Effect]:
        return fx.read(self.slide) if self.slide is not None else []

    def badges(self) -> list[tuple[str, str]]:
        """Numbers shown beside the animated objects: the click that starts them."""
        out, n = [], 0
        for e in self.list():
            if e.trigger:
                out.append(("⚡", e.sid))
                continue
            n += e.start == "click"
            out.append((str(n), e.sid))
        return list(dict.fromkeys(out))

    def _write(self, items: list[fx.Effect], text: str, merge: str = "") -> None:
        with self.tab.change(text, merge=merge):
            fx.write(self.slide, items)

    def _ids(self) -> list[str]:
        self.tab.finish_editing(select=True)
        return [shape_id(objects.core(e)) if objects.core(e) is not e else shape_id(e) for e in self.els()]

    def add(self, kind: str, exit_: bool = False) -> None:
        """A further effect on the selected objects."""
        ids = self._ids()
        if ids:
            items = self.list()
            for k, sid in enumerate(ids):
                items.append(fx.make(sid, kind, exit_, start="click" if k == 0 else "with"))
            self._write(items, tr("Thêm hoạt ảnh"))
            self._added(ids, items)
            self.preview(ids)

    def apply(self, kind: str, _on: bool = True) -> None:
        """Replace the effects of the selected objects; "none" removes them."""
        if kind == "none":
            self.remove()
            return
        ids = self._ids()
        if ids:
            items = self.list()
            at = min((k for k, e in enumerate(items) if e.sid in ids), default=len(items))
            rest = [e for e in items if e.sid not in ids]
            at = min(at, len(rest))
            rest[at:at] = [fx.make(sid, kind, start="click" if k == 0 else "with") for k, sid in enumerate(ids)]
            self._write(rest, tr("Thêm hoạt ảnh"))
            self.preview(ids)

    def by_paragraph(self) -> None:
        """Bring in the text of the object one paragraph at a time, with its present effect."""
        ids = self._ids()
        if not ids:
            return
        items = self.list()
        for sid in ids:
            el = objects.find(self.slide, sid)
            n = len(objects.core(el).findall(".//{*}txBody/{*}p")) if el is not None else 0
            if n < 2:
                continue
            old = next((e for e in items if e.sid == sid and e.cls == "entr"), fx.make(sid, "fade"))
            at = next((k for k, e in enumerate(items) if e.sid == sid), len(items))
            items = [e for e in items if not (e.sid == sid and e.cls == "entr")]
            items[at:at] = [old.copy(para=k, start="click", raw=None) for k in range(n)]
        self._write(items, tr("Hiệu ứng theo đoạn"))

    def remove(self, index: int | None = None) -> None:
        items = self.list()
        if index is not None:
            if self.tab.may_change() and 0 <= index < len(items):
                items.pop(index)
                self._write(items, tr("Xóa hoạt ảnh"))
            return
        ids = self._ids()
        if ids:
            left = [e for e in items if e.sid not in ids]
            if len(left) == len(items):
                self.say(tr("Đối tượng này chưa có hoạt ảnh"))
            else:
                self._write(left, tr("Xóa hoạt ảnh"))

    def clear(self) -> None:
        if self.list() and self.tab.may_change():
            self._write([], tr("Xóa hoạt ảnh"))

    def _added(self, ids: list[str], items: list[fx.Effect]) -> None:
        """Settings made right after adding an effect belong to it, not to older ones of the same object."""
        self._fresh = (self.slide, set(ids), len(items), list(range(len(items) - len(ids), len(items))))

    def chosen(self) -> list[int]:
        """Positions of the effects that settings apply to: the rows chosen in the pane, or those of the selection."""
        rows = self.tab.right.effect_rows() if self.tab.right is not None else []
        if rows:
            return rows
        ids = {shape_id(objects.core(e)) for e in self.tab.selected()} | set(self.tab.sel.ids)
        items = self.list()
        slide, of, count, fresh = getattr(self, "_fresh", (None, set(), 0, []))
        if slide is not None and self.slide is not None and slide._element is self.slide._element and of <= ids and count == len(items):
            return fresh
        return [k for k, e in enumerate(items) if e.sid in ids]

    def set(self, merge: str = "", rows: list[int] | None = None, **kw: Any) -> None:
        rows = self.chosen() if rows is None else rows
        if not rows:
            self.say(tr("Hãy chọn một đối tượng có hoạt ảnh"))
            return
        if not self.tab.may_change():
            return
        items = self.list()
        if "option" in kw:      # effects of another kind do not know it
            rows = [k for k in rows if kw["option"] in fx.EFFECTS.get(items[k].kind, ("", "", {}))[2]]
        for k in rows:
            for name, v in kw.items():
                setattr(items[k], name, v)
            if "option" in kw and items[k].kind == "path":
                items[k].path = fx.PATHS.get(kw["option"], items[k].path)
        self._write(items, tr("Thiết lập hoạt ảnh"), merge)

    def option(self, key: str) -> None:
        self.set(option=key)
        self.preview()

    def start(self, how: str) -> None:
        self.set(start=how)

    def duration(self, seconds: float) -> None:
        self.set("adur", duration=seconds)

    def delay(self, seconds: float) -> None:
        self.set("adelay", delay=seconds)

    def trigger(self, sid: str) -> None:
        """Start by clicking the object *sid* ("" = in the normal order)."""
        self.set(trigger=sid, start="click")

    def move(self, step: int, row: int | None = None) -> None:
        rows = [row] if row is not None else self.chosen()[:1]
        items = self.list()
        if rows and self.tab.may_change():
            a, b = rows[0], rows[0] + step
            if 0 <= b < len(items):
                items.insert(b, items.pop(a))
                self._write(items, tr("Đổi thứ tự hoạt ảnh"))
                self.tab.right.select_effect(b)
        elif not rows:
            self.say(tr("Hãy chọn một đối tượng có hoạt ảnh"))

    def reorder(self, order: list[int]) -> None:
        items = self.list()
        if sorted(order) == list(range(len(items))) and self.tab.may_change():
            self._write([items[k] for k in order], tr("Đổi thứ tự hoạt ảnh"))

    def painter(self) -> None:
        """Copy the effects of the selected object to the object clicked next."""
        ids = self._ids()
        got = [e for e in self.list() if e.sid in ids[:1]]
        if not got:
            if ids:
                self.say(tr("Đối tượng này chưa có hoạt ảnh"))
            return

        def paint(sid: str | None) -> None:
            self.tab.canvas.set_tool(None)
            if sid and self.tab.may_change():
                rest = [e for e in self.list() if e.sid != sid]
                self._write(rest + [e.copy(sid=sid, raw=None, para=None) for e in got], tr("Chép hoạt ảnh"))

        self.tab.canvas.set_tool(("pick", paint))
        self.say(tr("Nhấp vào đối tượng cần chép hoạt ảnh"))

    def motion_path(self, key: str) -> None:
        ids = self._ids()
        if ids:
            items = self.list()
            for k, sid in enumerate(ids):
                items.append(fx.make(sid, "path", start="click" if k == 0 else "with").copy(option=key, path=fx.PATHS[key]))
            self._write(items, tr("Đường chuyển động"))
            self._added(ids, items)
            self.preview(ids)

    def custom_path(self) -> None:
        """Draw the way by hand: the object follows the line."""
        ids = self._ids()
        if not ids:
            return

        def done(points: list[Any]) -> None:
            if len(points) < 2:
                return
            r, a = self.tab.scene.paper.rect(), points[0]
            path = "M 0 0 " + " ".join(f"L {(q.x() - a.x()) / r.width():.5f} {(q.y() - a.y()) / r.height():.5f}" for q in points[1:]) + " E"
            items = self.list()
            for k, sid in enumerate(ids):
                items.append(fx.make(sid, "path", start="click" if k == 0 else "with").copy(option="", path=path))
            self._write(items, tr("Đường chuyển động"))
            self.preview(ids)

        self.tab.canvas.set_tool(("path", done))
        self.say(tr("Giữ chuột và vẽ đường chuyển động trên slide"))

    def pane(self, _on: bool = True) -> None:
        self.tab.right.toggle_page("animation")

    def preview(self, ids: list[str] | None = None) -> None:
        if self.slide is not None and self.list():
            self.tab.canvas.play_effects(ids)
        elif self.slide is not None:
            self.say(tr("Slide này chưa có hoạt ảnh"))
