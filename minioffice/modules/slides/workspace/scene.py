"""Scene of the slide being edited: one item per object, kept while its XML is unchanged."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from lxml import etree
from PySide6.QtCore import QPointF, QRectF
from PySide6.QtGui import QColor, QPainter, QPainterPath, QPainterPathStroker, QPixmap
from PySide6.QtWidgets import QGraphicsItem, QGraphicsScene

from minioffice.modules.slides import objects
from minioffice.modules.slides.oox import child, tag
from minioffice.modules.slides.render import PX, Frame, RenderOptions, shape_id

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.widget import SlidesTab

MARGIN = 420.0   # working area around the slide


class SlideItem(QGraphicsItem):
    """Paper: background plus what comes from layout and master."""

    def __init__(self, tab: "SlidesTab") -> None:
        super().__init__()
        self.tab = tab
        self.setZValue(-10)
        self._pix: QPixmap | None = None
        self._key: Any = None

    def rect(self) -> QRectF:
        w, h = self.tab.doc.size
        return QRectF(0, 0, w / PX, h / PX)

    def boundingRect(self) -> QRectF:  # noqa: N802 - Qt API
        return self.rect().adjusted(-6, -6, 10, 10)

    def forget(self) -> None:
        self._key = None
        self.update()

    def paint(self, p: QPainter, _opt: Any, _w: Any = None) -> None:
        r = self.rect()
        for i in range(4):
            p.fillRect(r.translated(1 + i, 1 + i), QColor(0, 0, 0, 18))
        slide, own = self.tab.current_slide(), self.tab.scene.own
        if slide is None or own is None:
            return
        k = max(0.1, p.worldTransform().m11())
        key = (round(k, 3), id(slide), self.tab.renderer.color_mode)
        if key != self._key or self._pix is None:
            self._pix = QPixmap(max(1, round(r.width() * k)), max(1, round(r.height() * k)))
            self._pix.fill(QColor("white"))
            q = QPainter(self._pix)
            self.tab.renderer.hints(q)
            q.scale(self._pix.width() / r.width(), self._pix.height() / r.height())
            self.tab.renderer.paint_background(q, own)
            self.tab.renderer.paint_decorations(q, own, RenderOptions(edit_mode=False))
            q.end()
            self._key = key
        p.drawPixmap(r, self._pix, QRectF(self._pix.rect()))


class ShapeItem(QGraphicsItem):
    def __init__(self, tab: "SlidesTab", el: Any, frame: Frame) -> None:
        super().__init__()
        self.tab, self.el, self.frame = tab, el, frame
        self.sid = shape_id(objects.core(el))
        self.kind = objects.kind_of(el)
        self.hide_text: str | None = None
        self.key: Any = None
        self._layout: Any = None
        self.setCacheMode(QGraphicsItem.CacheMode.DeviceCoordinateCache)
        self.set_frame(frame)

    def set_frame(self, f: Frame) -> None:
        if (f.w, f.h, f.flip_h, f.flip_v) != (self.frame.w, self.frame.h, self.frame.flip_h, self.frame.flip_v):
            self.prepareGeometryChange()
            self.update()
        self.frame = f
        self.setPos(f.x, f.y)
        self.setTransformOriginPoint(f.w / 2, f.h / 2)
        self.setRotation(f.rot)

    def pad(self) -> float:
        el = objects.core(self.el)
        pad = 10.0
        for e in el.iter(tag("a:ln")):
            pad = max(pad, int(e.get("w", 0) or 0) / PX * 4 + 8)
        for e in el.iter(tag("a:outerShdw"), tag("a:glow")):
            pad = max(pad, (int(e.get("blurRad", 0)) * 1.5 + int(e.get("dist", 0)) + int(e.get("rad", 0)) * 2) / PX + 10)
        return pad

    def boundingRect(self) -> QRectF:  # noqa: N802 - Qt API
        p = self.pad()
        h = self.frame.h
        if self.kind in ("text", "shape", "table"):
            h = max(h, self.content_height())
        return QRectF(-p, -p, self.frame.w + 2 * p, h + 2 * p)

    def content_height(self) -> float:
        """Text may run out of the frame at the bottom."""
        if self.kind == "table":
            lay = self.table()
            return lay.ys[-1] if lay is not None else 0
        return self.frame.h * 1.0 + (400 if child(self.el, "txBody") is not None and self.frame.h < 60 else 0)

    def table(self) -> Any | None:
        if self.kind != "table":
            return None
        if self._layout is None:
            from minioffice.modules.slides.tables import TableLayout

            self._layout = TableLayout(self.tab.renderer, objects.core(self.el), self.tab.scene.own)
        return self._layout

    def paint(self, p: QPainter, _opt: Any, _w: Any = None) -> None:
        r = self.tab.renderer
        r.hints(p)
        opts = RenderOptions(edit_mode=True, hide_text=self.hide_text)
        p.save()
        if objects.is_hidden(self.el):
            p.restore()
            return
        r.paint_local(p, objects.core(self.el), self.tab.scene.own, self.frame, opts)
        p.restore()

    def hit(self, pos: QPointF, slack: float) -> bool:
        """Is the scene position on the object? Empty shapes without fill are only hit on their outline."""
        q = self.mapFromScene(pos)
        f = self.frame
        rect = QRectF(0, 0, f.w, max(f.h, self.table().ys[-1]) if self.kind == "table" else f.h)
        if self.kind not in ("shape", "line"):
            return rect.adjusted(-slack, -slack, slack, slack).contains(q)
        el = objects.core(self.el)
        path, _extra, line = self.tab.renderer.outline(el, self.tab.scene.own, f)
        if not line and path.contains(q):
            if self.tab.renderer._fill_of(el, self.tab.scene.own)[0] is not None or any((t.text or "").strip() for t in el.iter(tag("a:t"))):
                return True
        s = QPainterPathStroker()
        s.setWidth(max(2 * slack, 4))
        return s.createStroke(path).contains(q)

    def outline_path(self) -> QPainterPath:
        return self.mapToScene(self.tab.renderer.outline(objects.core(self.el), self.tab.scene.own, self.frame)[0])


class SlideScene(QGraphicsScene):
    def __init__(self, tab: "SlidesTab") -> None:
        super().__init__(tab)
        self.tab = tab
        self.own: Any = None
        self.paper = SlideItem(tab)
        self.addItem(self.paper)
        self.shapes: list[ShapeItem] = []
        self.setItemIndexMethod(QGraphicsScene.ItemIndexMethod.NoIndex)
        self.resize_paper()

    def resize_paper(self) -> None:
        r = self.paper.rect()
        self.paper.prepareGeometryChange()
        self.setSceneRect(r.adjusted(-MARGIN, -MARGIN, MARGIN, MARGIN))
        self.paper.forget()

    def _key(self, el: Any) -> tuple:
        extra = 0
        for c in el.iter(tag("c:chart")):
            rel = self.own.part.rels._rels.get(c.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"))
            extra = hash(rel.target_part.blob) if rel is not None else 0
        return etree.tostring(el), extra

    def sync(self, everything: bool = False) -> None:
        """Bring the items in line with the slide; unchanged objects keep their picture."""
        slide = self.tab.current_slide()
        old = {} if everything else {i.key: i for i in self.shapes}
        self.own = self.tab.renderer.owner(slide) if slide is not None else None
        keep: list[ShapeItem] = []
        for el in objects.objects(slide) if slide is not None else []:
            key = self._key(el)
            item = old.pop(key, None)
            if item is None:
                f = self.tab.renderer.frame(el, self.own)
                if f is None:
                    continue
                item = ShapeItem(self.tab, el, f)
                item.key = key
                self.addItem(item)
            else:
                item.el = el
                f = self.tab.renderer.frame(el, self.own)
                item.set_frame(f if f is not None else item.frame)
            keep.append(item)
        for item in self.shapes:
            if item not in keep:
                self.removeItem(item)
        for z, item in enumerate(keep):
            item.setZValue(z)
        self.shapes = keep
        if everything:
            self.paper.forget()

    def item_of(self, sid: str) -> ShapeItem | None:
        return next((i for i in self.shapes if i.sid == sid), None)

    def at(self, pos: QPointF, slack: float = 4) -> ShapeItem | None:
        return next((i for i in reversed(self.shapes) if not objects.is_hidden(i.el) and i.hit(pos, slack)), None)


