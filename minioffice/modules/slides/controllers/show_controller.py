"""Slide Show tab: starting shows, custom shows, settings, presenter view and rehearsal."""
from __future__ import annotations

from typing import Any

from PySide6.QtWidgets import QApplication, QInputDialog

from minioffice.i18n import tr
from minioffice.modules.slides import objects, showprops
from minioffice.modules.slides.animation import transitions as trn
from minioffice.modules.slides.controllers.base import Controller
from minioffice.modules.slides.show.engine import Show
from minioffice.modules.slides.show.windows import AudienceWindow, PresenterWindow, RehearseBar


class ShowController(Controller):
    def __init__(self, hub: Any) -> None:
        super().__init__(hub)
        self.running: Show | None = None
        self.windows: list[Any] = []
        self.presenter = False                # preference of this session

    # ------------------------------------------------------- starting
    def visible(self) -> list[int]:
        return [i for i, s in enumerate(self.doc.slides) if not self.doc.is_hidden(s)]

    def from_start(self) -> None:
        p = showprops.read(self.doc)
        order = self.visible()
        if p.which == "range":
            order = [i for i in order if p.first <= i + 1 <= p.last]
        elif p.which == "custom":
            order = next((s for c, _n, s in showprops.custom_shows(self.doc) if c == p.custom), order)
        self.start(order, 0)

    def from_current(self) -> None:
        i = self.tab.current_index()
        order = self.visible()
        if i not in order:
            order = sorted([*order, i])
        self.start(order, order.index(i))

    def custom(self, sid: str) -> None:
        order = next((s for c, _n, s in showprops.custom_shows(self.doc) if c == sid), [])
        if order:
            self.start(order, 0)
        else:
            self.say(tr("Bài trình chiếu tùy chỉnh này không còn slide nào"))

    def start(self, order: list[int], pos: int, rehearse: bool = False, presenter: bool | None = None) -> Show | None:
        if not len(self.doc) or not order:
            self.say(tr("Không có slide nào để trình chiếu") if not len(self.doc) else tr("Mọi slide đang bị ẩn"))
            return None
        self.end()
        self.tab.finish_editing()
        p = showprops.read(self.doc)
        screens = QApplication.screens()
        here = self.tab.window().screen() or screens[0]
        with_notes = (self.presenter if presenter is None else presenter) and not rehearse
        target = next((s for s in screens if s is not here), here) if len(screens) > 1 else here
        g = target.geometry()
        width = round(g.width() * target.devicePixelRatio())
        s = Show(self.doc, self.renderer, order, pos, width, p.loop or p.kind == "kiosk", p.animate, p.timings, rehearse)
        self.running = s
        s.finished.connect(self._finished)
        audience = AudienceWindow(s)
        audience.setWindowIcon(self.tab.window().windowIcon())
        self.windows = [audience]
        audience.setGeometry(g)
        if p.kind == "browse" or (with_notes and len(screens) == 1):
            audience.resize(round(g.width() * 0.5), round(g.width() * 0.5 * self.renderer.slide_h / self.renderer.slide_w))
            audience.show()
        else:
            audience.showFullScreen()
        if with_notes:
            pw = PresenterWindow(s, self.doc.notes_text)
            self.windows.append(pw)
            pw.setGeometry(here.availableGeometry().adjusted(40, 60, -40, -40))
            pw.show()
            pw.activateWindow()
            pw.screen_.setFocus()
        else:
            audience.activateWindow()
            audience.setFocus()
        if rehearse:
            RehearseBar(s, audience).show()
        self.tab.sync_actions()
        return s

    def _finished(self) -> None:
        s, self.running = self.running, None
        wins, self.windows = self.windows, []
        for w in wins:
            w.close()
            w.deleteLater()
        if s is None:
            return
        self.tab.go_to(min(s.index, len(self.doc) - 1))
        if any(s.ink.values()) and not self.tab.read_only and self.tab.ask(tr("Nét vẽ khi trình chiếu"), tr("Giữ lại các nét vẽ trên slide?")):
            self.keep_ink(s)
        if s.rehearse and s.times:
            total = round(sum(s.times.values()))
            if self.tab.ask(tr("Diễn tập"), tr("Thời gian trình bày: {m} phút {s} giây. Dùng thời gian của từng slide để tự động chuyển slide?", m=total // 60, s=total % 60)):
                self.use_times(s.times)
        self.tab.sync_actions()

    def keep_ink(self, s: Show) -> None:
        with self.tab.change(tr("Nét vẽ khi trình chiếu"), slides=[self.doc.slides[i] for i in s.ink]):
            for i, strokes in s.ink.items():
                for path, color, width, alpha in strokes:
                    objects.freeform(self.doc.slides[i], path, color.name()[1:].upper(), width, name=tr("Nét vẽ"), alpha=alpha)

    def use_times(self, times: dict[int, float]) -> None:
        if not self.tab.may_change():
            return
        with self.tab.change(tr("Thời gian diễn tập"), slides=[self.doc.slides[i] for i in times]):
            for i, sec in times.items():
                t = trn.read(self.doc.slides[i])
                t.after = round(max(1.0, sec), 1)
                trn.write(self.doc.slides[i], t)

    # -------------------------------------------------- while running
    def _run(self, name: str, *args: Any) -> None:
        if self.running is None:
            self.say(tr("Chưa trình chiếu. Nhấn F5 để bắt đầu."))
        else:
            getattr(self.running, name)(*args)
            self.tab.sync_actions()

    def pause(self) -> None:
        self._run("pause", True)

    def resume(self) -> None:
        self._run("pause", False)

    def next(self) -> None:
        self._run("next")

    def previous(self) -> None:
        self._run("previous")

    def black(self) -> None:
        self._run("set_blank", "black")

    def white(self) -> None:
        self._run("set_blank", "white")

    def tool(self, key: str) -> None:
        self._run("set_tool", key)

    def end(self) -> None:
        if self.running is not None:
            self.running.close()

    def go_to(self) -> None:
        """Slide to jump to, in the running show or to start from."""
        n, ok = QInputDialog.getInt(self.tab, tr("Đi tới slide"), tr("Số slide:"), self.tab.current_index() + 1, 1, max(1, len(self.doc)))
        if ok:
            if self.running is not None:
                self.running.go_to(n - 1)
            else:
                self.tab.go_to(n - 1)

    def all_slides(self) -> None:
        if self.running is not None:
            self.windows[-1].screen_.all_slides() if len(self.windows) > 1 else self.windows[0].all_slides()
        else:
            self.hub.view.sorter()

    # -------------------------------------------------------- settings
    def presenter_view(self, on: bool) -> None:
        self.presenter = on
        self.say(tr("Lần trình chiếu tới sẽ mở kèm chế độ diễn giả") if on else tr("Đã tắt chế độ diễn giả"))

    def rehearse(self) -> None:
        self.start(self.visible(), 0, rehearse=True)

    def setup(self) -> None:
        from minioffice.modules.slides.dialogs.show_dialogs import SetupDialog

        dlg = SetupDialog(showprops.read(self.doc), showprops.custom_shows(self.doc), len(self.doc), self.presenter, self.tab)
        if self.tab.run(dlg):
            self.presenter = dlg.presenter()
            self.set_props(dlg.props())
            self.tab.sync_actions()

    def set_props(self, p: showprops.ShowProps) -> None:
        if p != showprops.read(self.doc) and self.tab.may_change():
            with self.tab.change(tr("Thiết lập trình chiếu")):
                showprops.write(self.doc, p)

    def loop(self, on: bool) -> None:
        p = showprops.read(self.doc)
        p.loop = on
        self.set_props(p)

    def timings(self, on: bool) -> None:
        p = showprops.read(self.doc)
        p.timings = on
        self.set_props(p)

    def custom_shows(self) -> None:
        from minioffice.modules.slides.dialogs.show_dialogs import CustomShowsDialog

        shows = showprops.custom_shows(self.doc)
        dlg = CustomShowsDialog(shows, self.doc, self.tab)
        ok = self.tab.run(dlg)
        if dlg.shows() != shows and self.tab.may_change():
            with self.tab.change(tr("Trình chiếu tùy chỉnh")):
                showprops.set_custom_shows(self.doc, dlg.shows())
        if ok and dlg.start():
            self.custom(dlg.start())
