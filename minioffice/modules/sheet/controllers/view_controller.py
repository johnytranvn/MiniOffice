"""Views, zoom, frozen panes, split, windows and which parts of the interface are shown."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import QEvent, QObject
from PySide6.QtWidgets import QInputDialog, QMainWindow

from minioffice.i18n import tr
from minioffice.modules.sheet.controllers.base import Controller

STEPS = (0.25, 0.5, 0.67, 0.75, 0.8, 0.9, 1.0, 1.1, 1.25, 1.5, 1.75, 2.0, 2.5, 3.0, 4.0)


class ViewController(Controller):
    def __init__(self, hub: Any) -> None:
        super().__init__(hub)
        self.saved: dict[str, dict] = {}
        self.windows: list[QMainWindow] = []

    # ----------------------------------------------------------- modes
    def normal(self, _on: bool = True) -> None:
        self.tab.set_view_mode("normal")

    def page_layout(self, _on: bool = True) -> None:
        self.tab.set_view_mode("page")

    def break_preview(self, _on: bool = True) -> None:
        self.tab.set_view_mode("breaks")

    # ------------------------------------------------------------ show
    def formula_bar(self, on: bool) -> None:
        self.tab.formula_bar.setVisible(on)

    def gridlines(self, on: bool) -> None:
        self.ws.sheet_view.showGridLines = on
        self._saved_view_changed()
        self.tab.workspace.refresh()

    def headings(self, on: bool) -> None:
        self.ws.sheet_view.showRowColHeaders = on
        self._saved_view_changed()
        self.tab.workspace.load_sizes()

    def _saved_view_changed(self) -> None:
        self.tab.mark_dirty()
        self.tab.sync_view_actions()

    def navigation(self, on: bool) -> None:
        self.tab.left.show_page("nav" if on else None)

    def right_panel(self, on: bool) -> None:
        self.tab.right.set_open(on)
        self.tab.sync_view_actions()

    def collapse_ribbon(self, on: bool) -> None:
        self.tab.ribbon.set_collapsed(on)

    # ------------------------------------------------------------ zoom
    def set_zoom(self, z: float) -> None:
        z = max(0.25, min(4.0, z))
        if abs(z - self.tab.zoom) < 0.001:
            return
        self.tab.zoom = z
        for m in self.tab.models.values():
            m.zoom = z
        self.ws.sheet_view.zoomScale = round(z * 100)
        self.tab.zoom_changed()

    def zoom_step(self, d: int) -> None:
        z = self.tab.zoom
        nxt = [s for s in STEPS if s > z + 0.005] if d > 0 else [s for s in reversed(STEPS) if s < z - 0.005]
        if nxt:
            self.set_zoom(nxt[0])

    def zoom_in(self) -> None:
        self.zoom_step(1)

    def zoom_out(self) -> None:
        self.zoom_step(-1)

    def zoom_100(self) -> None:
        self.set_zoom(1.0)

    def zoom_dialog(self) -> None:
        v, ok = QInputDialog.getInt(self.tab, tr("Thu phóng"), tr("Mức thu phóng (%):"), round(self.tab.zoom * 100), 25, 400)
        if ok:
            self.set_zoom(v / 100)

    def zoom_selection(self) -> None:
        a = self.sel.used(self.sel.bounds())
        m, vp = self.tab.metrics(), self.tab.view.viewport()
        w = m.x(a[3] + 1) - m.x(a[1])
        h = m.y(a[2] + 1) - m.y(a[0])
        if w > 0 and h > 0:
            self.set_zoom(int(min(vp.width() / (w + 20), vp.height() / (h + 20)) * 100) / 100)
            view = self.tab.view
            view.scrollTo(self.model.index(a[2] - 1, a[3] - 1))
            view.scrollTo(self.model.index(a[0] - 1, a[1] - 1), view.ScrollHint.PositionAtTop)
            view.horizontalScrollBar().setValue(int(m.x(a[1]) * self.tab.zoom))

    # ---------------------------------------------------------- freeze
    def freeze_at(self, rows: int, cols: int) -> None:
        from openpyxl.utils.cell import get_column_letter

        if self.tab.workspace.second is not None:
            self.split(False)
        self.ws.freeze_panes = f"{get_column_letter(cols + 1)}{rows + 1}" if rows or cols else None
        self.tab.view.verticalScrollBar().setValue(0)
        self.tab.view.horizontalScrollBar().setValue(0)
        self.tab.workspace.load_sizes()
        self._saved_view_changed()

    def freeze_panes(self, _on: bool = True) -> None:
        if self.tab.frozen() != (0, 0):
            self.freeze_at(0, 0)
            return
        r, c = self.sel.current()
        kind = self.sel.kind()
        rows, cols = (0 if kind == "cols" else r - 1), (0 if kind == "rows" else c - 1)
        if not rows and not cols:
            rows = 1
        m, z, vp = self.tab.metrics(), self.tab.zoom, self.tab.view.viewport()
        if m.y(rows + 1) * z > vp.height() * 0.9 or m.x(cols + 1) * z > vp.width() * 0.9:
            self.tab.info(tr("Phần cố định sẽ chiếm gần hết cửa sổ. Hãy chọn ô gần góc trên bên trái hơn."))
            self.tab.sync_view_actions()
            return
        self.freeze_at(rows, cols)

    def freeze_top_row(self) -> None:
        self.freeze_at(1, 0)

    def freeze_first_column(self) -> None:
        self.freeze_at(0, 1)

    def split(self, on: bool) -> None:
        if on and self.tab.frozen() != (0, 0):
            self.freeze_at(0, 0)
        self.tab.workspace.split(on)
        self.tab.sync_view_actions()

    # --------------------------------------------------------- windows
    def new_window(self) -> QMainWindow:
        from minioffice.modules.sheet.workspace.grid_view import GridView

        win = QMainWindow(self.tab.window())
        win.setWindowTitle(self.tab.display_name() + " - " + tr("cửa sổ {n}", n=len(self.windows) + 2))
        win.resize(900, 600)
        view = GridView(self.tab)
        view.setModel(self.model)
        view.setSelectionModel(self.tab.view.selectionModel())
        win.setCentralWidget(view)
        self.tab.workspace.extra.append(view)
        self.windows.append(win)
        self._watch = _CloseWatch(lambda w: self._closed(w))
        win.installEventFilter(self._watch)
        self.tab.workspace.load_sizes()
        win.show()
        return win

    def _closed(self, win: Any) -> None:
        if win in self.windows:
            self.windows.remove(win)
            view = win.centralWidget()
            self.tab.workspace.extra = [v for v in self.tab.workspace.extra if v is not view]
            win.deleteLater()

    def close_windows(self) -> None:
        for w in list(self.windows):
            w.close()

    def _tabs(self) -> Any | None:
        return getattr(self.tab.window(), "tabs", None)

    def hide_window(self) -> None:
        tabs = self._tabs()
        i = tabs.indexOf(self.tab) if tabs is not None else -1
        if i > 0:
            tabs.setCurrentIndex(0)
            tabs.setTabVisible(i, False)

    def unhide_window(self) -> None:
        tabs = self._tabs()
        hidden = {tabs.tabText(i): i for i in range(tabs.count()) if not tabs.isTabVisible(i)} if tabs is not None else {}
        if not hidden:
            self.say(tr("Không có cửa sổ nào đang ẩn"))
            return
        name, ok = QInputDialog.getItem(self.tab, tr("Hiện cửa sổ"), tr("Bảng tính đang ẩn:"), list(hidden), 0, False)
        if ok:
            tabs.setTabVisible(hidden[name], True)
            tabs.setCurrentIndex(hidden[name])

    def open_windows(self) -> list[tuple[str, int]]:
        """Documents to switch to; choosing a hidden one shows it again."""
        tabs = self._tabs()
        return [(tabs.tabText(i) + ("" if tabs.isTabVisible(i) else "  " + tr("(đang ẩn)")), i) for i in range(1, tabs.count())] if tabs is not None else []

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

    # ---------------------------------------------------- custom views
    def custom_views(self) -> None:
        from minioffice.modules.sheet.dialogs.view_dialogs import CustomViewsDialog

        self.tab.run(CustomViewsDialog(self, self.tab))

    def save_view(self, name: str) -> None:
        v = self.tab.view
        self.saved[name] = {"sheet": self.ws, "zoom": self.tab.zoom, "freeze": self.tab.frozen(), "area": self.sel.bounds(),
                            "scroll": (v.horizontalScrollBar().value(), v.verticalScrollBar().value()), "mode": self.tab.view_mode}

    def restore_view(self, name: str) -> None:
        s = self.saved[name]
        if s["sheet"] not in self.doc.wb.worksheets:
            self.say(tr("Trang tính của chế độ xem này không còn"))
            return
        self.tab.show_sheet(s["sheet"])
        self.set_zoom(s["zoom"])
        if self.tab.frozen() != s["freeze"]:
            self.freeze_at(*s["freeze"])
        self.tab.set_view_mode(s["mode"])
        self.sel.select(s["area"], scroll=False)
        self.tab.view.horizontalScrollBar().setValue(s["scroll"][0])
        self.tab.view.verticalScrollBar().setValue(s["scroll"][1])


class _CloseWatch(QObject):
    def __init__(self, done: Any) -> None:
        super().__init__()
        self.done = done

    def eventFilter(self, obj: Any, e: QEvent) -> bool:  # noqa: N802 - Qt API
        if e.type() == QEvent.Type.Close:
            self.done(obj)
        return False


