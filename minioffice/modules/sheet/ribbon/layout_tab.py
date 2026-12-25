"""Ribbon tab: Layout."""
from __future__ import annotations

from PySide6.QtWidgets import QInputDialog, QMenu

from minioffice.i18n import tr
from minioffice.modules.sheet.printing import MARGINS, PAPERS
from minioffice.modules.sheet.ribbon.base import RibbonTab


class LayoutTab(RibbonTab):
    key = "layout"

    def build(self, page) -> None:
        p, o = self.ctl.page, self.ctl.obj
        g = page.group(tr("Thiết lập trang"))
        self.large(g, "layout.margins", self._radio([(k, text, lambda k=k: p.margins(k)) for k, (text, _m) in MARGINS.items()], self._margin,
                                                    (tr("Lề tùy chỉnh..."), p.dialog)))
        self.large(g, "layout.orientation", self._radio([("portrait", tr("Dọc"), lambda: p.orientation("portrait")),
                                                         ("landscape", tr("Ngang"), lambda: p.orientation("landscape"))],
                                                        lambda: self.tab.ws.page_setup.orientation or "portrait"))
        self.large(g, "layout.size", self._radio([(k, f"{v[0]}  ({v[1] / 10:g} × {v[2] / 10:g} cm)", lambda k=k: p.paper(k)) for k, v in PAPERS.items()],
                                                 lambda: int(self.tab.ws.page_setup.paperSize or 9), (tr("Thiết lập trang..."), p.dialog)))
        self.large(g, "layout.area", self.menu((tr("Đặt vùng in theo vùng chọn"), p.set_area), (tr("Bỏ vùng in"), p.clear_area)))
        self.large(g, "layout.titles", self.menu("layout.titles", (tr("Đầu trang và chân trang..."), p.header_footer)))
        self.large(g, "layout.breaks", self.menu((tr("Chèn ngắt trang trước ô đang chọn"), p.insert_break), (tr("Bỏ ngắt trang tại ô đang chọn"), p.remove_break),
                                                 (tr("Bỏ mọi ngắt trang"), p.reset_breaks), None, "view.breaks"))
        g = page.group(tr("Vừa trang"))
        for i, (cid, menu) in enumerate((("layout.width", self._pages(True)), ("layout.height", self._pages(False)), ("layout.scale", self._scale()))):
            if i == 0:
                g.new_column()
            elif i == 1:
                g.new_row()
            else:
                g.new_column()
            self.small(g, cid, menu, text=True)
        g = page.group(tr("Tùy chọn trang tính"))
        self.rows(g, ["layout.gridlines", "layout.headings"], ["layout.print_grid", "layout.print_heads"])
        g = page.group(tr("Sắp xếp"))
        self.large(g, "layout.forward")
        self.large(g, "layout.backward")
        self.large(g, "layout.align", self.menu(*((text, lambda k=k: o.align(k)) for k, text in (
            ("left", tr("Căn trái")), ("center", tr("Căn giữa")), ("right", tr("Căn phải")), ("top", tr("Căn trên")),
            ("middle", tr("Căn giữa theo chiều dọc")), ("bottom", tr("Căn dưới"))))))
        self.rows(g, ["layout.group"], ["layout.ungroup"])
        self.large(g, "layout.rotate", self.menu((tr("Xoay phải 90°"), lambda: o.rotate(90)), (tr("Xoay trái 90°"), lambda: o.rotate(-90)),
                                                 (tr("Xoay 180°"), lambda: o.rotate(180)), None, (tr("Góc khác..."), self._angle)))

    def _radio(self, items: list, now, *extra) -> QMenu:
        """A menu whose current choice is ticked when it opens."""
        m = QMenu(self.tab)
        for key, text, fn in items:
            a = m.addAction(text)
            a.triggered.connect(lambda _c=False, fn=fn: fn())
            a.setCheckable(True)
            a.setData(key)
        if extra:
            m.addSeparator()
            for text, fn in extra:
                m.addAction(text).triggered.connect(lambda _c=False, fn=fn: fn())
        m.aboutToShow.connect(lambda: [a.setChecked(a.data() == now()) for a in m.actions() if a.isCheckable()])
        return m

    def _margin(self) -> str:
        m = self.tab.ws.page_margins
        now = (m.left, m.right, m.top, m.bottom)
        return next((k for k, v in MARGINS.items() if all(abs(a - b) < 0.01 for a, b in zip(v[1], now))), "")

    def _pages(self, wide: bool) -> QMenu:
        p = self.ctl.page

        def now() -> int:
            props, ps = self.tab.ws.sheet_properties.pageSetUpPr, self.tab.ws.page_setup
            v = ps.fitToWidth if wide else ps.fitToHeight
            return (1 if v is None else int(v)) if props and props.fitToPage else 0

        return self._radio([(n, tr("Tự động") if not n else tr("{n} trang", n=n), lambda n=n: p.fit(width=n) if wide else p.fit(height=n)) for n in range(0, 7)], now)

    def _scale(self) -> QMenu:
        return self._radio([(n, f"{n}%", lambda n=n: self.ctl.page.scale(n)) for n in (50, 60, 70, 80, 90, 100, 120, 150, 200)],
                           lambda: int(self.tab.ws.page_setup.scale or 100), (tr("Tỷ lệ khác..."), self._other_scale))

    def _other_scale(self) -> None:
        v, ok = QInputDialog.getInt(self.tab, tr("Tỷ lệ in"), tr("Tỷ lệ (%):"), int(self.tab.ws.page_setup.scale or 100), 10, 400)
        if ok:
            self.ctl.page.scale(v)

    def _angle(self) -> None:
        v, ok = QInputDialog.getDouble(self.tab, tr("Xoay"), tr("Góc (độ):"), 0, -360, 360, 1)
        if ok:
            self.ctl.obj.rotate(v, absolute=True)
