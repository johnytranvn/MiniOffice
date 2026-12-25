"""Tables on slides: styles, layout, drawing and structural edits (rows, columns, merging, borders)."""
from __future__ import annotations

import copy
from typing import Any

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QIcon, QPainter, QPainterPath, QPen, QPixmap

from minioffice.i18n import tr
from minioffice.modules.slides.oox import FILLS, TCPR_ORDER, _mix, child, drop, local, put, read_color, solid, tag, xml
from minioffice.modules.slides.textmodel import K, StyleChain, TextDoc

# Built-in table styles by accent: id -> (family, accent key). PowerPoint knows them by these ids.
STYLES: dict[str, tuple[str, str]] = {
    "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}": ("medium2", "accent1"), "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}": ("medium2", "accent2"),
    "{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}": ("medium2", "accent3"), "{00A15C55-8517-42AA-B614-E9B94910E393}": ("medium2", "accent4"),
    "{7DF18680-E054-41AD-8BC1-D1AEF772440D}": ("medium2", "accent5"), "{93296810-A885-4BE3-A3E7-6D5BEEA58F35}": ("medium2", "accent6"),
    "{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}": ("medium2", "dk1"),
    "{3C2FFA5D-87B4-456A-9821-1D502468CF0F}": ("themed1", "accent1"), "{69012ECD-51FC-41F1-AA8D-1B2483CD663E}": ("light2", "accent1"),
    "{9D7B030F-B1BA-407E-8F92-B9E4F3A0F9C5}": ("light1", "dk1"), "{3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5}": ("light1", "accent1"),
    "{0E3FDE45-AF77-4B5C-9715-49D594BDF05E}": ("light1", "accent2"), "{C083E6E3-FA7D-4D7B-A595-EF9225AFEA82}": ("light1", "accent3"),
    "{616DA210-FB5B-4158-B5E0-FEB733F419BA}": ("light3", "dk1"), "{BC89EF96-8CEA-46FF-86C4-4CE0E7609802}": ("light3", "accent1"),
    "{5940675A-B579-460E-94D1-54222C63F5DA}": ("grid", "dk1"), "{2D5ABB26-0587-4C30-8999-92F81FD0307C}": ("none", "dk1"),
}
DEFAULT_STYLE = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"
FLAGS = ("firstRow", "lastRow", "bandRow", "firstCol", "lastCol", "bandCol")


_FAMILIES = {"medium2": tr("Vừa"), "themed1": tr("Theo chủ đề"), "light1": tr("Nhạt 1"), "light2": tr("Nhạt 2"), "light3": tr("Nhạt 3"), "grid": tr("Chỉ có lưới"), "none": tr("Không kiểu")}


def style_names() -> list[tuple[str, str]]:
    """(id, name) of the built-in styles, for the gallery."""
    out = []
    for sid, (family, key) in STYLES.items():
        name = _FAMILIES[family]
        if family not in ("grid", "none"):
            name += " - " + (tr("màu nhấn {n}", n=key[-1]) if key.startswith("accent") else tr("đen"))
        out.append((sid, name))
    return out


def style_icon(sid: str, theme: Any) -> QIcon:
    """A small table drawn in the style."""
    family, key = STYLES[sid]
    c = theme.get(key) or QColor("#444444")
    pm = QPixmap(60, 40)
    pm.fill(QColor("white"))
    p = QPainter(pm)
    dark = family in ("medium2", "themed1", "light2")
    for r in range(5):
        y = 2 + r * 7.2
        cell = QRectF(2, y, 56, 7.2)
        if r == 0 and dark:
            p.fillRect(cell, c)
        elif family == "medium2":
            p.fillRect(cell, _mix(c, 1.0, 0.4 if r % 2 else 0.2))
        elif r % 2 and family in ("light1", "light3", "themed1"):
            p.fillRect(cell, _mix(c, 1.0, 0.2))
        p.setPen(QPen(QColor("white") if r == 0 and dark else QColor("#555555"), 1))
        for j in range(4):
            p.drawLine(QPointF(5 + j * 14, y + 4), QPointF(12 + j * 14, y + 4))
        p.setPen(QPen(QColor("white") if family == "medium2" else c, 1))
        if family in ("grid", "light3", "medium2") or (family in ("light1", "light2", "themed1") and r in (0, 1)):
            p.drawLine(QPointF(2, y), QPointF(58, y))
    if family != "none":
        p.setPen(QPen(c, 1))
        p.drawLine(QPointF(2, 38), QPointF(58, 38))
    if family in ("grid", "light3"):
        for j in range(5):
            p.drawLine(QPointF(2 + j * 14, 2), QPointF(2 + j * 14, 38))
    p.end()
    return QIcon(pm)


def tbl_of(el: Any) -> Any | None:
    """<a:tbl> of a graphic frame element."""
    return next(el.iter(tag("a:tbl")), None) if local(el) == "graphicFrame" else None


def rows_of(tbl: Any) -> list[Any]:
    return [r for r in tbl if local(r) == "tr"]


def cells_of(tr_: Any) -> list[Any]:
    return [c for c in tr_ if local(c) == "tc"]


def style_id(tbl: Any) -> str:
    pr = child(tbl, "tblPr")
    s = child(pr, "tableStyleId") if pr is not None else None
    return (s.text or "").strip() if s is not None else ""


def flag(tbl: Any, name: str) -> bool:
    pr = child(tbl, "tblPr")
    return pr is not None and pr.get(name) in ("1", "true")


class TableLayout:
    """Column and row positions (rows grow with their text) of a table element, in pixels."""

    def __init__(self, renderer: Any, el: Any, own: Any) -> None:
        self.r, self.el, self.own = renderer, el, own
        self.tbl = tbl_of(el)
        grid = child(self.tbl, "tblGrid")
        self.cols = [int(g.get("w", 0)) / 9525 for g in grid] if grid is not None else []
        self.rows = rows_of(self.tbl)
        self.family, self.accent = STYLES.get(style_id(self.tbl), ("none", "dk1") if not style_id(self.tbl) else ("medium2", "accent1"))
        self.docs: dict[tuple[int, int], TextDoc] = {}
        self.heights = [int(r.get("h", 0)) / 9525 for r in self.rows]
        for i, row in enumerate(self.rows):
            for j, tc in enumerate(cells_of(row)):
                if j >= len(self.cols) or tc.get("hMerge") or tc.get("vMerge"):
                    continue
                d = self.doc(i, j, tc)
                ins = self.insets(tc)
                need = d.text_height() / K + ins[1] + ins[3]
                span = int(tc.get("rowSpan", 1))
                if span == 1:
                    self.heights[i] = max(self.heights[i], need)
                elif sum(self.heights[i:i + span]) < need and i + span <= len(self.heights):
                    self.heights[i + span - 1] += need - sum(self.heights[i:i + span])
        self.xs = [0.0]
        for w in self.cols:
            self.xs.append(self.xs[-1] + w)
        self.ys = [0.0]
        for h in self.heights:
            self.ys.append(self.ys[-1] + h)

    @staticmethod
    def insets(tc: Any) -> list[float]:
        pr = child(tc, "tcPr")
        return [float((pr.get(n) if pr is not None else None) or d) / 9525 for n, d in (("marL", 91440), ("marT", 45720), ("marR", 91440), ("marB", 45720))]

    def chain(self, i: int, j: int, tc: Any) -> StyleChain:
        body = child(tc, "txBody")
        if body is None:
            body = xml("<a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>")
            tc.insert(0, body)
        th = self.own.theme
        head = flag(self.tbl, "firstRow") and i == 0
        side = (flag(self.tbl, "firstCol") and j == 0) or (flag(self.tbl, "lastCol") and j == len(self.cols) - 1) or (flag(self.tbl, "lastRow") and i == len(self.rows) - 1)
        color = th.get("bg1") if (head or side) and self.family in ("medium2", "themed1") or head and self.family == "light2" else th.get("tx1")
        if self.family == "light3" and head:
            color = th.get("tx1" if self.accent == "dk1" else self.accent)
        st = child(self.own.master._element, "txStyles")
        defaults = [child(st, "otherStyle") if st is not None else None, child(self.r.prs._element, "defaultTextStyle")]
        ch = StyleChain(th, body, [], defaults, None, {"bold": head or side})
        ch.color = color
        return ch

    def doc(self, i: int, j: int, tc: Any) -> TextDoc:
        ins = self.insets(tc)
        w = sum(self.cols[j:j + int(tc.get("gridSpan", 1))]) - ins[0] - ins[2]
        d = self.docs[(i, j)] = TextDoc(self.chain(i, j, tc), w * K, 1e7, self.r.tone, self.own.number)
        return d

    def cell_rect(self, i: int, j: int) -> QRectF:
        tc = cells_of(self.rows[i])[j]
        j2, i2 = min(len(self.cols), j + int(tc.get("gridSpan", 1))), min(len(self.rows), i + int(tc.get("rowSpan", 1)))
        return QRectF(QPointF(self.xs[j], self.ys[i]), QPointF(self.xs[j2], self.ys[i2]))

    def text_origin(self, i: int, j: int) -> QPointF:
        tc = cells_of(self.rows[i])[j]
        r, ins = self.cell_rect(i, j), self.insets(tc)
        pr = child(tc, "tcPr")
        free = r.height() - ins[1] - ins[3] - self.docs[(i, j)].text_height() / K
        k = {"ctr": 0.5, "b": 1.0}.get(pr.get("anchor", "t") if pr is not None else "t", 0.0)
        return QPointF(r.x() + ins[0], r.y() + ins[1] + max(0.0, free) * k)

    def cell_at(self, pos: QPointF) -> tuple[int, int] | None:
        if not (0 <= pos.x() <= self.xs[-1] and 0 <= pos.y() <= self.ys[-1]):
            return None
        j = max(0, next((k for k, x in enumerate(self.xs[1:]) if pos.x() <= x), len(self.cols) - 1))
        i = max(0, next((k for k, y in enumerate(self.ys[1:]) if pos.y() <= y), len(self.rows) - 1))
        return owner_cell(self.tbl, i, j)

    # --------------------------------------------------------- drawing
    def fill(self, i: int, j: int) -> QColor | None:
        """Colour the table style gives a cell."""
        t = self.own.theme
        c = t.get(self.accent) or QColor("#4472C4")
        head = flag(self.tbl, "firstRow") and i == 0
        last = flag(self.tbl, "lastRow") and i == len(self.rows) - 1
        side = (flag(self.tbl, "firstCol") and j == 0) or (flag(self.tbl, "lastCol") and j == len(self.cols) - 1)
        band_r = flag(self.tbl, "bandRow") and (i - (1 if flag(self.tbl, "firstRow") else 0)) % 2 == 0
        band_c = flag(self.tbl, "bandCol") and (j - (1 if flag(self.tbl, "firstCol") else 0)) % 2 == 0
        band = band_r or band_c
        if self.family == "medium2":
            return c if head or last or side else _mix(c, 1.0, 0.4 if band else 0.2)
        if self.family == "themed1":
            return c if head else (_alpha(c, 0.4) if band else None)
        if self.family == "light1":
            return _alpha(c, 0.2) if band and not (head or last) else None
        if self.family == "light2":
            return c if head else None
        if self.family == "light3":
            return _alpha(c, 0.2) if band and not (head or last) else None
        return None

    def edges(self, i: int, j: int, i2: int, j2: int) -> dict[str, tuple[QColor, float] | None]:
        """Lines the table style draws around a cell: lnL, lnR, lnT, lnB."""
        t = self.own.theme
        c, white, dark = t.get(self.accent) or QColor("#4472C4"), t.get("bg1") or QColor("white"), t.get("tx1") or QColor("black")
        n, m = len(self.rows), len(self.cols)
        head = flag(self.tbl, "firstRow")
        if self.family == "medium2":
            thick = (white, 4.0)
            return {"lnL": (white, 1.33), "lnR": (white, 1.33), "lnT": thick if head and i == 1 else (white, 1.33), "lnB": thick if head and i2 == 1 else (white, 1.33)}
        if self.family in ("grid", "light3", "themed1"):
            col = dark if self.family == "grid" else c
            return {k: (col, 1.33) for k in ("lnL", "lnR", "lnT", "lnB")}
        if self.family == "light1":
            return {"lnL": None, "lnR": None, "lnT": (c, 1.33) if i == 0 or (head and i == 1) else None, "lnB": (c, 1.33) if i2 == n or (head and i2 == 1) else None}
        if self.family == "light2":
            return {"lnL": (c, 1.33) if j == 0 else None, "lnR": (c, 1.33) if j2 == m else None, "lnT": (c, 1.33), "lnB": (c, 1.33)}
        return {}

    def paint(self, p: QPainter, opts: Any, sid: str = "") -> None:
        cells = []
        for i, row in enumerate(self.rows):
            for j, tc in enumerate(cells_of(row)):
                if (i, j) in self.docs:
                    cells.append((i, j, tc, self.cell_rect(i, j)))
        for i, j, tc, rect in cells:
            pr = child(tc, "tcPr")
            own_fill = child(pr, *FILLS) if pr is not None else None
            path = QPainterPath()
            path.addRect(rect)
            if own_fill is not None:
                self.r._fill_path(p, path, rect, own_fill, self.own, self.own.theme)
            else:
                c = self.fill(i, j)
                if c is not None:
                    p.fillRect(rect, self.r.tone(c))
        for i, j, tc, rect in cells:
            i2, j2 = i + int(tc.get("rowSpan", 1)), j + int(tc.get("gridSpan", 1))
            style = self.edges(i, j, i2, j2)
            pr = child(tc, "tcPr")
            ends = {"lnL": (rect.topLeft(), rect.bottomLeft()), "lnR": (rect.topRight(), rect.bottomRight()), "lnT": (rect.topLeft(), rect.topRight()),
                    "lnB": (rect.bottomLeft(), rect.bottomRight())}
            drawn = False
            for name, (a, b) in ends.items():
                ln = child(pr, name) if pr is not None else None
                f = child(ln, *FILLS) if ln is not None else None
                if f is not None:
                    if local(f) != "noFill":
                        p.setPen(self.r.make_pen(ln, read_color(f, self.own.theme) or QColor("black"), max(0.5, int(ln.get("w", 12700)) / 9525)))
                        p.drawLine(a, b)
                        drawn = True
                elif style.get(name):
                    p.setPen(QPen(self.r.tone(style[name][0]), style[name][1]))
                    p.drawLine(a, b)
                    drawn = True
            if not drawn and opts.edit_mode:
                p.setPen(QPen(QColor(150, 160, 180, 130), 0.7, Qt.PenStyle.DotLine))
                p.setBrush(Qt.BrushStyle.NoBrush)
                p.drawRect(rect)
        for i, j, tc, _rect in cells:
            if opts.hide_text == f"{sid}:{i}:{j}":
                continue
            p.save()
            p.translate(self.text_origin(i, j))
            p.scale(1 / K, 1 / K)
            self.docs[(i, j)].paint(p)
            p.restore()


def _alpha(c: QColor, a: float) -> QColor:
    c = QColor(c)
    c.setAlphaF(a)
    return c


# ----------------------------------------------------------------- editing
def owner_cell(tbl: Any, i: int, j: int) -> tuple[int, int]:
    """The cell that covers position (i, j): a merged area belongs to its top-left cell."""
    rows = rows_of(tbl)
    for a in range(i, -1, -1):
        for b in range(j, -1, -1):
            tc = cells_of(rows[a])[b]
            if a + int(tc.get("rowSpan", 1)) > i and b + int(tc.get("gridSpan", 1)) > j and not tc.get("hMerge") and not tc.get("vMerge"):
                return a, b
    return i, j


def _empty(tc: Any) -> Any:
    cp = copy.deepcopy(tc)
    for a in ("gridSpan", "rowSpan", "hMerge", "vMerge"):
        cp.attrib.pop(a, None)
    body = child(cp, "txBody")
    if body is not None:
        paras = [p for p in body if local(p) == "p"]
        for p in paras[1:]:
            body.remove(p)
        for p in paras[:1]:
            rpr = p.find(f"{tag('a:r')}/{tag('a:rPr')}")
            drop(p, "r", "br", "fld")
            if rpr is not None and child(p, "endParaRPr") is None:
                end = copy.deepcopy(rpr)
                end.tag = tag("a:endParaRPr")
                p.append(end)
    return cp


def insert_row(tbl: Any, at: int, like: int) -> None:
    rows = rows_of(tbl)
    new = copy.deepcopy(rows[like])
    for tc in cells_of(new):
        new.replace(tc, _empty(tc))
    drop(new, "extLst")
    for j, tc in enumerate(cells_of(new)):  # a merged area that crosses the new row grows
        if 0 < at < len(rows):
            a, b = owner_cell(tbl, at, j)
            top = cells_of(rows[a])[b]
            if a < at < a + int(top.get("rowSpan", 1)):
                tc.set("vMerge", "1")
                if j == b:
                    top.set("rowSpan", str(int(top.get("rowSpan")) + 1))
                    if top.get("gridSpan"):
                        tc.set("gridSpan", top.get("gridSpan"))
                else:
                    tc.set("hMerge", "1")
    if at < len(rows):
        rows[at].addprevious(new)
    else:
        rows[-1].addnext(new)


def insert_col(tbl: Any, at: int, like: int) -> None:
    grid = child(tbl, "tblGrid")
    cols = list(grid)
    g = copy.deepcopy(cols[like])
    drop(g, "extLst")
    rows = rows_of(tbl)
    crossing = {}
    for i in range(len(rows)):
        if 0 < at < len(cols):
            a, b = owner_cell(tbl, i, at)
            tc = cells_of(rows[a])[b]
            if b < at < b + int(tc.get("gridSpan", 1)):
                crossing[i] = (a, b, tc)
    for i, row in enumerate(rows):
        cells = cells_of(row)
        new = _empty(cells[like])
        if i in crossing:
            a, _b, tc = crossing[i]
            new.set("hMerge", "1")
            if i == a:
                tc.set("gridSpan", str(int(tc.get("gridSpan")) + 1))
            else:
                new.set("vMerge", "1")
        if at < len(cells):
            cells[at].addprevious(new)
        else:
            cells[-1].addnext(new)
    if at < len(cols):
        cols[at].addprevious(g)
    else:
        grid.append(g)


def split_area(tbl: Any, i: int, j: int) -> bool:
    """Undo the merge of the cell at (i, j)."""
    rows = rows_of(tbl)
    i, j = owner_cell(tbl, i, j)
    tc = cells_of(rows[i])[j]
    h, w = int(tc.get("rowSpan", 1)), int(tc.get("gridSpan", 1))
    for a in range(i, min(i + h, len(rows))):
        for c in cells_of(rows[a])[j:j + w]:
            for n in ("gridSpan", "rowSpan", "hMerge", "vMerge"):
                c.attrib.pop(n, None)
    return h > 1 or w > 1


def merge(tbl: Any, area: tuple[int, int, int, int]) -> None:
    i1, j1, i2, j2 = area
    rows = rows_of(tbl)
    for a in range(i1, i2 + 1):
        for b in range(j1, j2 + 1):
            split_area(tbl, a, b)
    first = cells_of(rows[i1])[j1]
    body = child(first, "txBody")
    for a in range(i1, i2 + 1):
        for b in range(j1, j2 + 1):
            tc = cells_of(rows[a])[b]
            if tc is first:
                continue
            other = child(tc, "txBody")
            if other is not None and any((t.text or "").strip() for t in other.iter(tag("a:t"))):
                blank = not any((t.text or "").strip() for t in body.iter(tag("a:t")))
                if blank:
                    drop(body, "p")
                for p in [p for p in other if local(p) == "p"]:
                    body.append(p)
                other.append(xml("<a:p/>"))
            if b > j1:
                tc.set("hMerge", "1")
            if a > i1:
                tc.set("vMerge", "1")
        if j2 > j1:
            cells_of(rows[a])[j1].set("gridSpan", str(j2 - j1 + 1))
    if i2 > i1:
        for tc in cells_of(rows[i1])[j1:j2 + 1]:
            tc.set("rowSpan", str(i2 - i1 + 1))


def delete_rows(tbl: Any, i1: int, i2: int) -> bool:
    rows = rows_of(tbl)
    if i2 - i1 + 1 >= len(rows):
        return False
    for i in range(i1, i2 + 1):
        for j in range(len(cells_of(rows[i]))):
            split_area(tbl, i, j)
    for r in rows[i1:i2 + 1]:
        tbl.remove(r)
    return True


def delete_cols(tbl: Any, j1: int, j2: int) -> bool:
    grid = child(tbl, "tblGrid")
    cols = list(grid)
    if j2 - j1 + 1 >= len(cols):
        return False
    rows = rows_of(tbl)
    for i in range(len(rows)):
        for j in range(j1, j2 + 1):
            split_area(tbl, i, j)
    for row in rows:
        for tc in cells_of(row)[j1:j2 + 1]:
            row.remove(tc)
    for g in cols[j1:j2 + 1]:
        grid.remove(g)
    return True


def tc_pr(tc: Any) -> Any:
    pr = child(tc, "tcPr")
    if pr is None:
        pr = xml("<a:tcPr/>")
        body = child(tc, "txBody")
        body.addnext(pr) if body is not None else tc.append(pr)
    return pr


def set_cell_fill(tc: Any, fill: Any) -> None:
    pr = tc_pr(tc)
    drop(pr, *FILLS)
    if fill is not None:
        put(pr, copy.deepcopy(fill), TCPR_ORDER)


def set_borders(tbl: Any, area: tuple[int, int, int, int], which: str, color: str | None, width: float, dash: str = "solid") -> None:
    """*which*: all, outside, inside, top, bottom, left, right or none."""
    i1, j1, i2, j2 = area
    rows = rows_of(tbl)

    def line(name: str, on: bool) -> Any:
        ln = xml(f'<a:{name} w="{round(width * 12700)}" cap="flat" cmpd="sng" algn="ctr"/>')
        ln.append(solid(color or "tx1") if on else xml("<a:noFill/>"))
        if on:
            ln.append(xml(f'<a:prstDash val="{dash}"/>'))
        return ln

    def set_(i: int, j: int, name: str, on: bool) -> None:
        if 0 <= i < len(rows) and 0 <= j < len(cells_of(rows[0])):
            put(tc_pr(cells_of(rows[i])[j]), line(name, on), TCPR_ORDER)

    on = which != "none"
    for i in range(i1, i2 + 1):
        for j in range(j1, j2 + 1):
            for name, edge, di, dj, back in (("lnT", i == i1, -1, 0, "lnB"), ("lnB", i == i2, 1, 0, "lnT"), ("lnL", j == j1, 0, -1, "lnR"), ("lnR", j == j2, 0, 1, "lnL")):
                side = {"lnT": "top", "lnB": "bottom", "lnL": "left", "lnR": "right"}[name]
                if which in ("all", "none") or (which == "outside" and edge) or (which == "inside" and not edge) or (which == side and edge):
                    set_(i, j, name, on)
                    set_(i + di, j + dj, back, on)  # both cells share the line


