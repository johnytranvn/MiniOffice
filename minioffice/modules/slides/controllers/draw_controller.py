"""Drawing by hand: pens, eraser, and strokes stored as native free-form shapes."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QColor, QPainterPath, QPen

from minioffice.i18n import tr
from minioffice.modules.slides import objects
from minioffice.modules.slides.controllers.base import Controller
from minioffice.modules.slides.oox import to_qcolor
from minioffice.modules.slides.render import shape_id

INK = "Ink"
PENS = {"pen": {"color": "C00000", "width": 3.0, "alpha": 1.0}, "pencil": {"color": "595959", "width": 1.5, "alpha": 0.85},
        "highlighter": {"color": "FFE600", "width": 16.0, "alpha": 0.45}}


class DrawController(Controller):
    def __init__(self, hub: Any) -> None:
        super().__init__(hub)
        self.kind = "pen"
        self.pens = {k: dict(v) for k, v in PENS.items()}
        self._erased: list[str] = []

    # ----------------------------------------------------------- tools
    def select(self, _on: bool = True) -> None:
        self.tab.canvas.set_tool(None)

    def use(self, kind: str, _on: bool = True) -> None:
        """pen, pencil or highlighter"""
        if self.tab.may_change():
            self.kind = kind
            self.tab.canvas.set_tool(("pen", kind))
        self.tab.sync_actions()

    def eraser(self, _on: bool = True) -> None:
        if self.tab.may_change():
            self.tab.canvas.set_tool(("eraser",))
        self.tab.sync_actions()

    def shape(self, key: str, _on: bool = True) -> None:
        self.hub.insert.shape(key)

    def pen(self) -> QPen:
        p = self.pens[self.kind]
        c = QColor(to_qcolor(p["color"], self.own.theme))
        c.setAlphaF(p["alpha"])
        return QPen(c, p["width"], Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)

    # ------------------------------------------------------ properties
    def _on_selection(self) -> bool:
        return bool(self.tab.sel.ids) and (self.tab.canvas.tool is None or self.tab.canvas.tool[0] not in ("pen", "eraser"))

    def color(self, value: str | None) -> None:
        """Stroke colour: of the selected objects, or of the pen when a pen is active."""
        if self._on_selection():
            self.hub.fmt.line(value)
        elif value:
            self.pens[self.kind]["color"] = value
            self.say(tr("Màu bút: {v}", v=value))

    def width(self, pt: float) -> None:
        if self._on_selection():
            self.hub.fmt.line_width(pt)
        else:
            self.pens[self.kind]["width"] = pt / 0.75

    def transparency(self, percent: float) -> None:
        if self._on_selection():
            self.hub.fmt.alpha(percent)
        else:
            self.pens[self.kind]["alpha"] = 1 - percent / 100

    def dash(self, dash: str) -> None:
        self.hub.fmt.line_dash(dash)

    # --------------------------------------------------------- strokes
    def add_stroke(self, path: QPainterPath, slide: Any = None) -> None:
        if path.elementCount() < 2 or path.length() < 1:
            return
        p = self.pens[self.kind]
        with self.tab.change(tr("Nét vẽ")):
            objects.freeform(self.slide, path, p["color"], p["width"], name=f"{INK} {len(self.strokes()) + 1}", alpha=p["alpha"])

    def strokes(self) -> list[Any]:
        return [e for e in objects.objects(self.slide) if objects.name_of(e).startswith(INK + " ")] if self.slide is not None else []

    def erase_at(self, at: QPointF, slack: float) -> None:
        item = self.tab.scene.at(at, slack)
        if item is not None and item.sid not in self._erased and objects.name_of(item.el).startswith(INK + " "):
            self._erased.append(item.sid)
            item.setOpacity(0.15)

    def erase_done(self) -> None:
        gone, self._erased = self._erased, []
        if gone:
            with self.tab.change(tr("Tẩy nét vẽ")):
                for e in self.strokes():
                    if shape_id(e) in gone:
                        e.getparent().remove(e)
        self.tab.sel.prune({shape_id(e) for e in objects.objects(self.slide)})

    def clear(self) -> None:
        got = self.strokes()
        if not got:
            self.say(tr("Slide này chưa có nét vẽ"))
        elif self.tab.may_change():
            with self.tab.change(tr("Xóa mọi nét vẽ")):
                for e in got:
                    e.getparent().remove(e)
            self.tab.sel.prune({shape_id(e) for e in objects.objects(self.slide)})
