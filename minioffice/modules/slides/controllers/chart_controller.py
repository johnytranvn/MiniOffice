"""Charts on slides: inserting, data, type, colours and parts."""
from __future__ import annotations

from typing import Any, Callable

from minioffice.i18n import tr
from minioffice.modules.slides import charts, objects
from minioffice.modules.slides.controllers.base import Controller
from minioffice.modules.slides.oox import tag
from minioffice.modules.slides.render import shape_id


class ChartController(Controller):
    def insert(self, kind: str) -> None:
        if self.slide is None or not self.tab.may_change():
            return
        from minioffice.modules.slides.dialogs.chart_dialog import ChartDialog

        dlg = ChartDialog(charts.default(kind), self.own.theme, self.tab)
        if self.tab.run(dlg):
            self.add(dlg.spec())

    def add(self, spec: charts.ChartSpec) -> None:
        self.tab.finish_editing()
        w, h = self.renderer.slide_w, self.renderer.slide_h
        with self.tab.change(tr("Chèn biểu đồ")):
            el = charts.insert(self.slide, spec, int(w * 0.14), int(h * 0.24), int(w * 0.72), int(h * 0.66))
            ref = next(el.iter(tag("c:chart")))
            charts.recolor(self.slide.part.related_part(ref.get(tag("r:id"))), "theme")
        self.tab.sel.set([shape_id(el)])

    def part(self, change: bool = True) -> Any | None:
        for e in self.els(change=change):
            c = objects.core(e)
            if objects.kind_of(c) == "chart":
                ref = next(c.iter(tag("c:chart")), None)
                return self.slide.part.related_part(ref.get(tag("r:id")))
        self.say(tr("Hãy chọn một biểu đồ"))
        return None

    def spec(self) -> charts.ChartSpec | None:
        p = self.part(change=False)
        return charts.read(p, self.own.theme) if p is not None else None

    def _do(self, op: Callable[[Any], None], text: str, merge: str = "") -> None:
        p = self.part()
        if p is None:
            return
        with self.tab.change(text, merge=merge):
            op(p)
            charts.fresh(p)

    def edit_data(self) -> None:
        from minioffice.modules.slides.dialogs.chart_dialog import ChartDialog

        p = self.part()
        if p is None:
            return
        old = charts.read(p, self.own.theme)
        dlg = ChartDialog(old, self.own.theme, self.tab)
        if self.tab.run(dlg):
            self.update(dlg.spec())

    def update(self, new: charts.ChartSpec) -> None:
        def op(p: Any) -> None:
            old = charts.read(p, self.own.theme)
            if (old.kind, old.cats, old.series) != (new.kind, new.cats, new.series):
                charts.replace(p, new)
            charts.apply(p, new)
        self._do(op, tr("Sửa biểu đồ"))

    def set_kind(self, kind: str) -> None:
        s = self.spec()
        if s is not None and s.kind != kind:
            if not kind.startswith("scatter") and s.kind.startswith("scatter"):
                s.cats = [str(c) for c in s.cats]
            if s.kind == "pie" and len(s.series) == 1:
                s.series = charts.stored_series(self.part(), s)
            s.kind = kind
            self.update(s)

    def option(self, **kw: Any) -> None:
        """title, legend, labels, grid, x_title, y_title"""
        s = self.spec()
        if s is None:
            return
        for k, v in kw.items():
            setattr(s, k, v)
        self._do(lambda p: charts.apply(p, s), tr("Thành phần biểu đồ"), "chart" + ",".join(kw))

    def palette(self, key: str) -> None:
        self._do(lambda p: charts.recolor(p, key), tr("Màu biểu đồ"))

    def series_color(self, index: int, value: str) -> None:
        self._do(lambda p: charts.series_color(p, index, value), tr("Màu biểu đồ"))

    def style(self, key: str) -> None:
        self._do(lambda p: charts.style(p, key), tr("Kiểu biểu đồ"))


