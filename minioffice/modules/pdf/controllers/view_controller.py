"""Views, zoom, search, navigation and which parts of the interface are shown."""
from __future__ import annotations

from typing import Any

import pymupdf
from PySide6.QtCore import QTimer, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import QInputDialog

from minioffice.i18n import tr
from minioffice.modules.pdf import outline, textsel
from minioffice.modules.pdf.controllers.base import Controller

STEPS = (0.1, 0.25, 0.33, 0.5, 0.67, 0.75, 0.9, 1.0, 1.25, 1.5, 2.0, 3.0, 4.0, 6.0, 8.0, 12.0, 16.0)
MAX_HITS = 5000


class ViewController(Controller):
    def __init__(self, hub: Any) -> None:
        super().__init__(hub)
        self.options = {"case": False, "whole": False, "accents": False, "regex": False}
        self._query: tuple | None = None
        self._next = 0
        self._timer = QTimer(self.tab)
        self._timer.setInterval(0)
        self._timer.timeout.connect(self._search_more)

    # ----------------------------------------------------------- tools
    def tool(self, name: str, on: bool = True) -> None:
        """Switch a tool on; pressing its button again goes back to selecting."""
        needs = {"note": "annotate", "textnote": "annotate", "ink": "annotate", "rect": "annotate", "ellipse": "annotate", "line": "annotate", "arrow": "annotate", "polygon": "annotate",
                 "polyline": "annotate", "highlight": "annotate", "select": "", "hand": "", "snapshot": "copy"}.get(name, "modify")
        if not on and name != "select" or needs == "copy" and not self.tab.allowed("copy") or needs not in ("", "copy") and not self.tab.may_change(needs):
            self.tools.use("select")
            return
        if name == "redact" and self.tools.text_parts():
            self.hub.protect.mark_selection()
        self.tools.use(name, sticky=name in ("edit_text", "text", "textnote", "ink", "redact", "field", "object"))

    # ------------------------------------------------------------ zoom
    def set_zoom(self, z: float) -> None:
        self.view.set_zoom(z)

    def _step(self, d: int) -> None:
        z = self.view.zoom
        nxt = [s for s in STEPS if s > z + 0.005] if d > 0 else [s for s in reversed(STEPS) if s < z - 0.005]
        if nxt:
            self.set_zoom(nxt[0])

    def zoom_in(self) -> None:
        self._step(1)

    def zoom_out(self) -> None:
        self._step(-1)

    def actual(self) -> None:
        self.set_zoom(1.0)

    def fit_page(self) -> None:
        self.view.fit_page()

    def fit_width(self) -> None:
        self.view.fit_width()

    def rotate(self) -> None:
        self.view.set_turn(self.view.turn + 90)
        self.tab.sync_actions()

    def mode(self, name: str, _on: bool = True) -> None:
        self.view.set_mode(name)
        self.tab.sync_actions()

    # ------------------------------------------------------ navigation
    def go(self, n: int) -> None:
        """To page *n* (1-based)."""
        self.view.go_to(max(1, min(self.doc.page_count, n)) - 1)

    def previous(self) -> None:
        self.view.step_page(-1)

    def next(self) -> None:
        self.view.step_page(1)

    def first(self) -> None:
        self.view.go_to(0)

    def last(self) -> None:
        self.view.go_to(self.doc.page_count - 1)

    def follow(self, link: dict) -> None:
        """Open a link: a place in the document, or after a question a web or mail address. Links that start programs or files are not opened."""
        if link.get("page", -1) >= 0 and link.get("kind") in (pymupdf.LINK_GOTO, pymupdf.LINK_NAMED):
            to = link.get("to")
            self.view.go_to(link["page"], to if isinstance(to, pymupdf.Point) and (to.x or to.y) else None)
        elif link.get("uri"):
            self.open_url(link["uri"])
        else:
            self.tab.info(tr("MiniPDF không mở loại liên kết này (liên kết tới tệp hoặc chương trình khác)."))

    def open_url(self, url: str) -> None:
        url = outline.clean_url(url)
        if not url:
            self.tab.info(tr("MiniPDF không mở loại liên kết này (liên kết tới tệp hoặc chương trình khác)."))
        elif self.tab.ask(tr("Mở liên kết"), tr("Mở địa chỉ này trong trình duyệt?\n\n{url}", url=url)):
            QDesktopServices.openUrl(QUrl(url))

    def add_bookmark(self) -> None:
        i = self.pno
        p = self.view.from_window(i, self.view.page_rect(i).topLeft())
        top = self.view.from_window(i, self.view.viewport().rect().topLeft().toPointF())
        text = self.tools.selected_text().replace("\n", " ").strip()[:80] or tr("Trang {n}", n=i + 1)
        title, ok = QInputDialog.getText(self.tab, tr("Thêm dấu trang"), tr("Tên dấu trang:"), text=text)
        if ok and title.strip():
            y = max(0.0, top.y if top.y > p.y else 0.0)
            if self.do(tr("Thêm dấu trang"), lambda: outline.add(self.doc, title.strip(), i, y), [], "annotate"):
                self.show_nav("bookmarks")

    # ---------------------------------------------------------- search
    def find(self) -> None:
        self.tab.show_find()

    def set_option(self, key: str, on: bool) -> None:
        self.options[key] = on
        self._query = None

    def start_search(self) -> None:
        """Look through the document; the first pages at once, the rest while the window stays usable."""
        text = self.tab.search_box.text().strip()
        query = (text, *self.options.values())
        if query == self._query:
            return
        self._query, self._next = query, 0
        self.view.hits, self.view.current_hit = [], -1
        if text:
            self._first = self.pno
            for _ in range(20):
                self._search_more()
                if self._next >= self.doc.page_count:
                    break
            if self._next < self.doc.page_count:
                self._timer.start()
        self.view.viewport().update()
        self.tab.status.sync()

    def searched(self) -> bool:
        """The whole document has been looked through for the present text."""
        return self._query is not None and self._query[0] == self.tab.search_box.text().strip() and self._next >= self.doc.page_count

    def _search_more(self) -> None:
        if self._query is None or self._next >= self.doc.page_count or len(self.view.hits) >= MAX_HITS:
            self._timer.stop()
            self.tab.status.sync()
            return
        i, o = self._next, self.options
        self._next += 1
        try:
            t = self.view.text(i) if i in self.view._texts else textsel.read(self.doc[i])
        except Exception:  # noqa: BLE001 - damaged page
            return
        for a, b in textsel.find(t, self._query[0], o["case"], o["whole"], o["accents"], o["regex"]):
            self.view.hits.append((i, textsel.rects(t, a, b)))
        if self._next % 20 == 0:
            self.tab.status.sync()

    def _finish_search(self, forward: bool) -> None:
        """Search on until the next place to go to is known."""
        while self._next < self.doc.page_count and not self.view.hits:
            self._search_more()
        if not forward or self.view.current_hit + 1 >= len(self.view.hits):
            while self._next < self.doc.page_count and len(self.view.hits) < MAX_HITS:
                self._search_more()

    def _jump(self, d: int) -> None:
        if not self.tab.search_box.text().strip():
            self.find()
            return
        self.start_search()
        self._finish_search(d > 0)
        hits = self.view.hits
        if not hits:
            self.say(tr("Không tìm thấy \"{text}\"", text=self.tab.search_box.text().strip()))
            self.view.viewport().update()
            return
        k = self.view.current_hit
        if k < 0:
            k = next((n for n, (p, _r) in enumerate(hits) if p >= self.pno), 0) if d > 0 else next((n for n in reversed(range(len(hits))) if hits[n][0] <= self.pno), len(hits) - 1)
        else:
            k = (k + d) % len(hits)
        self.view.current_hit = k
        page, rects = hits[k]
        self.view.go_to(page, rects[0].tl if rects else None)
        self.tab.status.sync()

    def find_next(self) -> None:
        self._jump(1)

    def find_prev(self) -> None:
        self._jump(-1)

    def end_search(self) -> None:
        self._timer.stop()
        self._query = None
        self.view.hits, self.view.current_hit = [], -1
        self.view.viewport().update()
        self.tab.status.sync()

    def document_changed(self) -> None:
        """Places found before may be wrong now."""
        if self._query is not None:
            self.end_search()

    # ------------------------------------------------------------ show
    def show_nav(self, key: str) -> None:
        self.tab.nav.show_page(key)
        self.navigation(True)

    def navigation(self, on: bool) -> None:
        self.tab.nav.setVisible(on)
        self.tab.sync_actions()

    def right_panel(self, on: bool) -> None:
        self.tab.right.show_page("auto" if on else None)
        self.tab.sync_actions()

    def show_props(self, key: str = "auto") -> None:
        self.tab.right.show_page(key)

    def rulers(self, on: bool) -> None:
        self.tab.show_rulers(on)

    def collapse_ribbon(self, on: bool) -> None:
        self.tab.ribbon.set_collapsed(on)

    def full_screen(self, on: bool) -> None:
        self.tab.full_screen(on)

    def escape(self) -> None:
        if self.tab.find_bar.isVisible():
            self.tab.find_bar.close_bar()
        elif self.tab.is_full:
            self.full_screen(False)

    def toggle_theme(self) -> None:
        fn = getattr(self.tab.window(), "toggle_theme", None)
        if fn is not None:
            fn()
