"""Views, zoom, guides, colour mode, windows and which parts of the interface are shown."""
from __future__ import annotations

from typing import Any

from PySide6.QtWidgets import QInputDialog

from minioffice.i18n import tr
from minioffice.modules.slides.controllers.base import Controller

STEPS = (0.1, 0.25, 0.33, 0.5, 0.67, 0.75, 0.9, 1.0, 1.25, 1.5, 2.0, 3.0, 4.0)


class ViewController(Controller):
    # ----------------------------------------------------------- modes
    def normal(self, _on: bool = True) -> None:
        self.tab.set_view_mode("normal")

    def sorter(self, _on: bool = True) -> None:
        self.tab.set_view_mode("sorter")

    def notes_page(self, _on: bool = True) -> None:
        self.tab.set_view_mode("notes")

    def reading(self, _on: bool = True) -> None:
        self.tab.set_view_mode("reading")

    # ------------------------------------------------------------ show
    def option(self, key: str, on: bool) -> None:
        self.tab.opts[key] = on
        self.tab.options_changed()

    def ruler(self, on: bool) -> None:
        self.option("ruler", on)

    def grid(self, on: bool) -> None:
        self.option("grid", on)

    def guides(self, on: bool) -> None:
        if on and not self.tab.guides:
            r = self.tab.scene.paper.rect()
            self.tab.guides += [("v", r.width() / 2), ("h", r.height() / 2)]
        self.option("guides", on)

    def snap_grid(self, on: bool) -> None:
        self.option("snap_grid", on)

    def smart_guides(self, on: bool) -> None:
        self.option("smart", on)

    def add_guide(self, kind: str, value: float | None = None) -> None:
        r = self.tab.scene.paper.rect()
        self.tab.guides.append((kind, value if value is not None else (r.width() if kind == "v" else r.height()) / 2))
        self.option("guides", True)

    def clear_guides(self) -> None:
        self.tab.guides.clear()
        self.option("guides", False)

    def grid_size(self) -> None:
        v, ok = QInputDialog.getDouble(self.tab, tr("Lưới"), tr("Khoảng cách lưới (cm):"), self.tab.grid / 96 * 2.54, 0.1, 10, 2)
        if ok:
            self.tab.grid = v / 2.54 * 96
            self.tab.options_changed()

    def navigation(self, on: bool) -> None:
        self.tab.panel.setVisible(on)
        self.tab.sync_actions()

    def notes(self, on: bool) -> None:
        self.tab.show_notes(on)

    def right_panel(self, on: bool) -> None:
        self.tab.right.show_page("auto" if on else None)
        self.tab.sync_actions()

    def format_object(self) -> None:
        self.tab.right.show_page("object")

    def collapse_ribbon(self, on: bool) -> None:
        self.tab.ribbon.set_collapsed(on)

    # ------------------------------------------------------------ zoom
    def set_zoom(self, z: float) -> None:
        self.tab.canvas.set_zoom(max(0.1, min(4.0, z)))

    def zoom_step(self, d: int) -> None:
        z = self.tab.canvas.zoom()
        nxt = [s for s in STEPS if s > z + 0.005] if d > 0 else [s for s in reversed(STEPS) if s < z - 0.005]
        if nxt:
            self.set_zoom(nxt[0])

    def zoom_in(self) -> None:
        self.zoom_step(1)

    def zoom_out(self) -> None:
        self.zoom_step(-1)

    def zoom_100(self) -> None:
        self.set_zoom(1.0)

    def fit(self) -> None:
        self.tab.canvas.fit_slide()

    def zoom_dialog(self) -> None:
        v, ok = QInputDialog.getInt(self.tab, tr("Thu phóng"), tr("Mức thu phóng (%):"), round(self.tab.canvas.zoom() * 100), 10, 400)
        if ok:
            self.set_zoom(v / 100)

    def zoom_selection(self) -> None:
        items = self.tab.canvas.items_selected()
        if not items:
            self.say(tr("Hãy chọn một đối tượng trên slide trước"))
            return
        from minioffice.modules.slides import objects

        b = objects.bounds([i.frame for i in items])
        vp = self.tab.canvas.viewport()
        self.set_zoom(min((vp.width() - 60) / max(1.0, b.width()), (vp.height() - 60) / max(1.0, b.height())))
        self.tab.canvas.centerOn(b.center())

    # ---------------------------------------------------------- colour
    def color_mode(self, mode: str) -> None:
        """"color", "gray" or "bw": only how the slides are shown."""
        self.tab.color_mode = mode
        self.renderer.color_mode = mode
        self.tab.refresh(everything=True)
        self.tab.panel.mark_all()

    # --------------------------------------------------------- windows
    def new_window(self) -> Any:
        from minioffice.modules.slides.navigation.views import SlideWindow

        win = SlideWindow(self.tab, len(self.tab.windows) + 2)
        self.tab.windows.append(win)
        win.show()
        return win

    def _tabs(self) -> Any | None:
        return getattr(self.tab.window(), "tabs", None)

    def arrange_all(self) -> None:
        """Main window on the left, further windows of the presentation on the right."""
        if not self.tab.windows:
            self.new_window()
        main = self.tab.window()
        g = main.screen().availableGeometry()
        main.showNormal()
        w = g.width() // 2
        main.setGeometry(g.x(), g.y() + 30, w, g.height() - 30)
        h = (g.height() - 30) // len(self.tab.windows)
        for k, win in enumerate(self.tab.windows):
            win.setGeometry(g.x() + w, g.y() + 30 + k * h, g.width() - w, h - 30)
            win.raise_()

    def open_windows(self) -> list[tuple[str, int]]:
        tabs = self._tabs()
        return [(tabs.tabText(i), i) for i in range(1, tabs.count())] if tabs is not None else []

    def switch_to(self, index: int) -> None:
        tabs = self._tabs()
        if tabs is not None:
            tabs.setTabVisible(index, True)
            tabs.setCurrentIndex(index)

    def full_screen(self, on: bool) -> None:
        win = self.tab.window()
        win.showFullScreen() if on else win.showNormal()

    def toggle_theme(self) -> None:
        fn = getattr(self.tab.window(), "toggle_theme", None)
        if fn is not None:
            fn()
