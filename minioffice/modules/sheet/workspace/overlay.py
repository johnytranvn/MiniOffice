"""What the grid draws over the cells: selection, copy frame, formula references, filter and list buttons, comment
marks, trace arrows, page breaks and floating objects. Also finds which of these is under the mouse."""
from __future__ import annotations

import math
from typing import TYPE_CHECKING, Any

from openpyxl.utils.cell import range_boundaries
from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QPainter, QPainterPath, QPen, QPolygonF
from PySide6.QtWidgets import QMenu

from minioffice.i18n import tr
from minioffice.modules.sheet import formula as fx
from minioffice.modules.sheet import objects as ob
from minioffice.modules.sheet import validation
from minioffice.ui.theme import PALETTES, current_theme

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.workspace.grid_view import GridView

BUTTON = 15.0
GRIPS = ("nw", "n", "ne", "e", "se", "s", "sw", "w")


def paint(view: "GridView", p: QPainter, rows: list[int], cols: list[int], painter: Any) -> None:
    tab = view.tab
    if not rows or not cols:
        return
    _comment_marks(view, p, rows, cols)
    _changed_marks(view, p, rows, cols)
    if tab.view_mode == "breaks":
        _page_breaks(view, p)
    _filter_buttons(view, p, rows, cols)
    _selection(view, p)
    _list_button(view, p)
    _references(view, p)
    if tab.arrows:
        _arrows(view, p)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
    _objects(view, p)
    if tab.show_comments:
        _comment_boxes(view, p)


# ------------------------------------------------------------- selection
def _colors() -> dict[str, str]:
    return PALETTES[current_theme()]


def _selection(view: "GridView", p: QPainter) -> None:
    tab, sel = view.tab, view.tab.sel
    accent = QColor(_colors()["accent"])
    soft = QColor(accent)
    soft.setAlphaF(0.14)
    areas = sel.areas()
    cur = sel.grow_merged(sel.current() * 2)
    cur_rect = view.area_rect(cur)
    clip = QRectF(view.viewport().rect()).adjusted(-50, -50, 50, 50)
    many = len(areas) > 1
    objects = bool(tab.ctl.obj.selected)
    for a in areas:
        rect = view.area_rect(a).intersected(clip)
        if rect.isEmpty():
            continue
        if a != cur:
            path = QPainterPath()
            path.addRect(rect)
            hole = QPainterPath()
            hole.addRect(cur_rect)
            p.fillPath(path.subtracted(hole), soft)
        if not objects:
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.setPen(QPen(accent, 1 if many else 2))
            p.drawRect(rect.adjusted(-0.5, -0.5, -0.5, -0.5))
    if many and not objects:
        p.setPen(QPen(accent, 2))
        p.drawRect(cur_rect.adjusted(-0.5, -0.5, -0.5, -0.5))
    if not objects and not many:
        h = fill_handle(view)
        if not h.isEmpty():
            p.fillRect(h.adjusted(-1, -1, 1, 1), QColor(_colors()["bg"]))
            p.fillRect(h, accent)
    clip_area = tab.ctl.clip.marked()
    if clip_area:
        p.setPen(QPen(accent, 2, Qt.PenStyle.DashLine))
        for a in clip_area:
            p.drawRect(view.area_rect(a).intersected(clip).adjusted(1, 1, -2, -2))
    d = view._drag
    if d and d["kind"] == "fill" and d["dst"]:
        p.setPen(QPen(QColor(_colors()["muted"]), 2, Qt.PenStyle.DotLine))
        p.drawRect(view.area_rect(d["dst"]).adjusted(0, 0, -1, -1))


def fill_handle(view: "GridView") -> QRectF:
    sel = view.tab.sel
    if len(sel.raw()) != 1 or sel.kind() not in ("cell", "range") or view.tab.read_only:
        return QRectF()
    r = view.area_rect(sel.areas()[0])
    return QRectF(r.right() - 4, r.bottom() - 4, 6, 6)


def _references(view: "GridView", p: QPainter) -> None:
    tab = view.tab
    for ref, _a, _b, color in tab.ref_spans:
        try:
            sheet, addr = fx.split_sheet(ref)
            names = tab.doc.engine.names
            if addr.upper() in names:
                sheet, addr = fx.split_sheet(names[addr.upper()])
            m = tab.model()
            area = fx.parse_area(addr.replace("$", ""), m.rowCount(), m.columnCount())
        except Exception:  # noqa: BLE001 - an unfinished reference is simply not marked
            continue
        if area is None or (sheet or tab.edit_sheet()) != tab.ws.title:
            continue
        rect = view.area_rect(area).adjusted(0, 0, -1, -1)
        c = QColor(color)
        p.setPen(QPen(c, 2))
        c.setAlphaF(0.10)
        p.setBrush(c)
        p.drawRect(rect)
        p.setBrush(QColor(color))
        for q in (rect.topLeft(), rect.topRight(), rect.bottomLeft(), rect.bottomRight()):
            p.fillRect(QRectF(q.x() - 2.5, q.y() - 2.5, 5, 5), QColor(color))
    p.setBrush(Qt.BrushStyle.NoBrush)


# --------------------------------------------------------------- buttons
def filter_cells(ws: Any) -> dict[tuple[int, int], tuple[str, Any]]:
    """Cells that carry a filter button -> (column letter range, owner: the sheet's filter or a table)."""
    out = {}
    refs = [(ws.auto_filter.ref, None)] if ws.auto_filter.ref else []
    refs += [(t.autoFilter.ref or t.ref, t) for t in ws.tables.values() if t.autoFilter is not None and t.headerRowCount != 0]
    for ref, table in refs:
        try:
            c1, r1, c2, _r2 = range_boundaries(ref)
        except ValueError:
            continue
        for c in range(c1, min(c2, c1 + 500) + 1):
            out[(r1, c)] = (ref, table)
    return out


def _button_rect(view: "GridView", r: int, c: int) -> QRectF:
    x, y, w, h = view.x(c), view.y(r), view.w(c), view.h(r)
    s = min(BUTTON * max(0.8, min(1.4, view.zoom)), h - 2, w - 2)
    return QRectF(x + w - s - 2, y + h - s - 2, s, s)


def _draw_button(p: QPainter, r: QRectF, active: bool) -> None:
    c = _colors()
    p.save()
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setPen(QPen(QColor(c["accent"] if active else c["border"]), 1))
    p.setBrush(QColor(c["selection"] if active else c["panel"]))
    p.drawRoundedRect(r, 2, 2)
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(QColor(c["accent"] if active else c["text"]))
    m = r.center()
    s = r.width() / 4
    if active:  # a funnel
        p.drawPolygon(QPolygonF([QPointF(m.x() - s * 1.4, m.y() - s), QPointF(m.x() + s * 1.4, m.y() - s), QPointF(m.x() + s * 0.35, m.y() + s * 0.3),
                                 QPointF(m.x() + s * 0.35, m.y() + s * 1.4), QPointF(m.x() - s * 0.35, m.y() + s), QPointF(m.x() - s * 0.35, m.y() + s * 0.3)]))
    else:
        p.drawPolygon(QPolygonF([QPointF(m.x() - s, m.y() - s / 2), QPointF(m.x() + s, m.y() - s / 2), QPointF(m.x(), m.y() + s * 0.7)]))
    p.restore()


def _filter_buttons(view: "GridView", p: QPainter, rows: list[int], cols: list[int]) -> None:
    cells = filter_cells(view.tab.ws)
    for (r, c), (ref, table) in cells.items():
        if rows[0] <= r <= rows[-1] and cols[0] <= c <= cols[-1] and view.w(c) > 6:
            _draw_button(p, _button_rect(view, r, c), view.tab.ctl.data.is_filtered(ref, table, c))


def _list_rect(view: "GridView") -> QRectF | None:
    r, c = view.tab.sel.current()
    dv = validation.rule_at(view.tab.ws, r, c) if view.tab.ws.data_validations.dataValidation else None
    if dv is None or dv.type != "list":
        return None
    a = view.area_rect(view.tab.sel.grow_merged((r, c, r, c)))
    s = min(18.0, a.height())
    return QRectF(a.right() + 1, a.bottom() - s, s, s - 1)


def _list_button(view: "GridView", p: QPainter) -> None:
    r = _list_rect(view)
    if r is not None:
        _draw_button(p, r, False)


def button_at(view: "GridView", pos: QPointF, cell: tuple[int, int]) -> bool:
    """Handle a click on a filter or list button."""
    lr = _list_rect(view)
    if lr is not None and lr.contains(pos):
        open_choices(view, *view.tab.sel.current())
        return True
    got = filter_cells(view.tab.ws).get(cell)
    if got is not None and _button_rect(view, *cell).contains(pos):
        view.tab.ctl.data.filter_popup(cell[1], got[0], got[1], view.viewport().mapToGlobal(
            QPointF(view.x(cell[1]), view.y(cell[0]) + view.h(cell[0])).toPoint()))
        return True
    return False


def open_choices(view: "GridView", r: int, c: int) -> None:
    """Drop-down of a list validation."""
    tab = view.tab
    if (r, c) in filter_cells(tab.ws):
        ref, table = filter_cells(tab.ws)[(r, c)]
        tab.ctl.data.filter_popup(c, ref, table, view.viewport().mapToGlobal(QPointF(view.x(c), view.y(r) + view.h(r)).toPoint()))
        return
    items = validation.choices(tab.doc, tab.ws, r, c)
    if not items:
        return
    menu = QMenu(tab)
    for text in items[:200]:
        menu.addAction(text.replace("&", "&&"), lambda t=text: tab.commit_text(r, c, t))
    menu.exec(view.viewport().mapToGlobal(QPointF(view.x(c), view.y(r) + view.h(r)).toPoint()))


# -------------------------------------------------------------- comments
def _comment_marks(view: "GridView", p: QPainter, rows: list[int], cols: list[int]) -> None:
    cells = view.tab.ws._cells
    if not view.tab.ctl.review.any_comment():
        return
    p.save()
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(QColor("#E0492F"))
    for r in rows:
        for c in cols:
            cell = cells.get((r, c))
            if cell is not None and getattr(cell, "comment", None) is not None:
                x, y = view.x(c) + view.w(c) - 1, view.y(r)
                p.drawPolygon(QPolygonF([QPointF(x - 7, y), QPointF(x, y), QPointF(x, y + 7)]))
    p.restore()


def _changed_marks(view: "GridView", p: QPainter, rows: list[int], cols: list[int]) -> None:
    changes = view.tab.ctl.review.changed_cells()
    if not changes:
        return
    p.save()
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.setPen(QPen(QColor("#E69500"), 1.5, Qt.PenStyle.DashLine))
    for r, c in changes:
        if rows[0] <= r <= rows[-1] and cols[0] <= c <= cols[-1]:
            p.drawRect(QRectF(view.x(c), view.y(r), view.w(c) - 1, view.h(r) - 1).adjusted(1, 1, -1, -1))
    p.restore()


def _comment_boxes(view: "GridView", p: QPainter) -> None:
    f = QFont()
    f.setPointSizeF(8.5)
    p.setFont(f)
    vp = QRectF(view.viewport().rect())
    for r, c, comment in view.tab.ctl.review.comments():
        x, y = view.x(c) + view.w(c), view.y(r)
        if not vp.adjusted(-200, -100, 100, 100).contains(QPointF(x, y)):
            continue
        text = (f"{comment.author}\n" if comment.author else "") + comment.text
        need = p.boundingRect(QRectF(0, 0, 176, 400), int(Qt.TextFlag.TextWordWrap), text)
        box = QRectF(x + 12, max(2.0, y - 6), 190, min(180.0, need.height() + 12))
        p.setPen(QPen(QColor("#B89B3E"), 1))
        p.drawLine(QPointF(x - 1, y + 1), box.topLeft() + QPointF(0, 8))
        p.setBrush(QColor("#FFF8D6"))
        p.drawRoundedRect(box, 3, 3)
        p.setPen(QColor("#3A3320"))
        p.drawText(box.adjusted(7, 6, -7, -6), int(Qt.TextFlag.TextWordWrap), text)


# ----------------------------------------------------- arrows and breaks
def _arrows(view: "GridView", p: QPainter) -> None:
    p.save()
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    blue, red = QColor(_colors()["accent"]), QColor("#C0392B")
    for src, dst, bad in view.tab.arrows:   # src: area, dst: cell
        color = red if bad else blue
        a = view.area_rect(src)
        start = QPointF(view.x(src[1]) + view.w(src[1]) / 2, view.y(src[0]) + view.h(src[0]) / 2)
        end = QPointF(view.x(dst[1]) + view.w(dst[1]) / 2, view.y(dst[0]) + view.h(dst[0]) / 2)
        p.setPen(QPen(color, 1.6))
        p.setBrush(Qt.BrushStyle.NoBrush)
        if src[:2] != src[2:]:
            p.drawRect(a.adjusted(1, 1, -2, -2))
        p.drawLine(start, end)
        p.setBrush(color)
        p.drawEllipse(start, 3, 3)
        ang = math.atan2(end.y() - start.y(), end.x() - start.x())
        p.drawPolygon(QPolygonF([end, *(QPointF(end.x() - 10 * math.cos(ang + s), end.y() - 10 * math.sin(ang + s)) for s in (0.4, -0.4))]))
    p.restore()


def _page_breaks(view: "GridView", p: QPainter) -> None:
    pages = view.tab.pages().pages
    p.save()
    vp = QRectF(view.viewport().rect())
    color = QColor(_colors()["accent"])
    used = QRectF()
    for i, pg in enumerate(pages):
        rect = view.area_rect((pg.rows[0], pg.cols[0], pg.rows[-1], pg.cols[-1]))
        used = used.united(rect)
        if not rect.intersects(vp):
            continue
        p.setPen(QPen(color, 2, Qt.PenStyle.DashLine))
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawRect(rect.adjusted(0, 0, -1, -1))
        f = QFont()
        f.setPixelSize(int(max(14, min(60, rect.width() / 7))))
        p.setFont(f)
        soft = QColor(_colors()["muted"])
        soft.setAlphaF(0.35)
        p.setPen(soft)
        p.drawText(rect, int(Qt.AlignmentFlag.AlignCenter), tr("Trang {n}", n=i + 1))
    outside = QPainterPath()
    outside.addRect(vp)
    inner = QPainterPath()
    inner.addRect(used)
    shade = QColor("#808894")
    shade.setAlphaF(0.22)
    p.fillPath(outside.subtracted(inner), shade)
    p.restore()


# --------------------------------------------------------------- objects
def all_objects(ws: Any) -> list[Any]:
    """Back to front: the order in which openpyxl saves them (charts, then pictures)."""
    return [*ws._charts, *ws._images]


def _object_image(view: "GridView", obj: Any, w: float, h: float) -> Any:
    tab = view.tab
    if ob.kind_of(obj) != "chart":
        return ob.qimage(obj)
    key = (id(obj), tab.doc.epoch, round(w), round(h))
    got = tab.chart_cache.get(id(obj))
    dragging = any(v._drag and v._drag["kind"] == "object" for v in tab.workspace.views())
    if got is not None and (got[0] == key or dragging):
        return got[1]
    img = ob.render_chart(tab.doc, tab.ws, obj, w, h)
    tab.chart_cache[id(obj)] = (key, img, obj)
    return img


def _objects(view: "GridView", p: QPainter) -> None:
    tab, z = view.tab, view.zoom
    vp = QRectF(view.viewport().rect())
    accent = QColor(_colors()["accent"])
    for obj in all_objects(tab.ws):
        r = view.dragged_rect(obj)
        if not r.adjusted(-60, -60, 60, 60).intersects(vp):
            continue
        img = _object_image(view, obj, r.width() / z, r.height() / z)
        rot = ob.rotation(obj)
        p.save()
        if rot:
            p.translate(r.center())
            p.rotate(rot)
            p.translate(-r.center())
        if img is None or img.isNull():
            p.setPen(QPen(QColor("#9AA3AF"), 1, Qt.PenStyle.DashLine))
            p.setBrush(QColor("#F4F6F9"))
            p.drawRect(r)
            p.setPen(QColor("#4B5563"))
            p.drawText(r.adjusted(8, 8, -8, -8), int(Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap),
                       tr("Đối tượng này chưa vẽ được trong MiniSpreadsheet; nội dung vẫn được giữ khi lưu."))
        else:
            p.drawImage(r, img)
            if ob.kind_of(obj) == "chart":
                p.setPen(QPen(QColor("#C8CED8"), 1))
                p.setBrush(Qt.BrushStyle.NoBrush)
                p.drawRect(r)
        p.restore()
    sel = tab.ctl.obj.selected
    for obj in sel:
        r = view.dragged_rect(obj)
        p.setPen(QPen(accent, 1.5))
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawRect(r)
        if len(sel) == 1:
            p.setPen(QPen(accent, 1.2))
            p.setBrush(QColor("#FFFFFF"))
            for q in handles(r).values():
                p.drawEllipse(q, 4, 4)


def handles(r: QRectF) -> dict[str, QPointF]:
    c = r.center()
    return {"nw": r.topLeft(), "n": QPointF(c.x(), r.top()), "ne": r.topRight(), "e": QPointF(r.right(), c.y()),
            "se": r.bottomRight(), "s": QPointF(c.x(), r.bottom()), "sw": r.bottomLeft(), "w": QPointF(r.left(), c.y())}


def handle_at(view: "GridView", pos: QPointF) -> str:
    sel = view.tab.ctl.obj.selected
    if len(sel) != 1 or not view.tab.can_edit_objects():
        return ""
    return next((k for k, q in handles(view.object_rect(sel[0])).items() if (q - pos).manhattanLength() < 9), "")


def object_at(view: "GridView", pos: QPointF) -> Any | None:
    ws = view.tab.ws
    if not ws._images and not ws._charts:
        return None
    return next((o for o in reversed(all_objects(ws)) if view.object_rect(o).contains(pos)), None)


def resized(r: QRectF, grip: str, d: QPointF, keep_ratio: bool = False) -> QRectF:
    """*r* moved by *d* (no grip) or resized by dragging one of its handles."""
    if not grip:
        return r.translated(d)
    out = QRectF(r)
    if "e" in grip:
        out.setRight(max(out.left() + 8, out.right() + d.x()))
    if "w" in grip:
        out.setLeft(min(out.right() - 8, out.left() + d.x()))
    if "s" in grip:
        out.setBottom(max(out.top() + 8, out.bottom() + d.y()))
    if "n" in grip:
        out.setTop(min(out.bottom() - 8, out.top() + d.y()))
    if keep_ratio and len(grip) == 2 and r.height() > 0:
        h = out.width() * r.height() / r.width()
        if "n" in grip:
            out.setTop(out.bottom() - h)
        else:
            out.setBottom(out.top() + h)
    return out
