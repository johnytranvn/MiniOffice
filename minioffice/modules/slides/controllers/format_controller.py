"""Look of shapes: fill, outline, effects, kind of shape, styles."""
from __future__ import annotations

import copy
from typing import Any, Callable

from minioffice.i18n import tr
from minioffice.modules.slides import geometry, objects
from minioffice.modules.slides.controllers.base import Controller
from minioffice.modules.slides.oox import (FILLS, LN_ORDER, SPPR_ORDER, alpha_of, child, color_value, drop, gradient, local, pattern, put, set_alpha, solid, tag,
                                           xml)
from minioffice.modules.slides.tables import cells_of, rows_of, set_cell_fill, tbl_of

DASHES = {"solid": tr("Nét liền"), "sysDot": tr("Chấm tròn"), "sysDash": tr("Gạch ngắn"), "dash": tr("Gạch"), "dashDot": tr("Gạch chấm"), "lgDash": tr("Gạch dài"),
          "lgDashDot": tr("Gạch dài chấm"), "lgDashDotDot": tr("Gạch dài hai chấm")}
WIDTHS = (0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6)
GRADIENTS = {"light": (tr("Sáng dần"), 40), "dark": (tr("Tối dần"), -35)}
PATTERNS = {"pct5": "5%", "pct20": "20%", "pct50": "50%", "pct75": "75%", "ltDnDiag": tr("Chéo xuống mảnh"), "ltUpDiag": tr("Chéo lên mảnh"),
            "wdDnDiag": tr("Chéo xuống rộng"), "wdUpDiag": tr("Chéo lên rộng"), "ltHorz": tr("Ngang mảnh"), "ltVert": tr("Dọc mảnh"), "smGrid": tr("Lưới nhỏ"),
            "lgGrid": tr("Lưới lớn"), "smCheck": tr("Bàn cờ nhỏ"), "lgCheck": tr("Bàn cờ lớn"), "diagCross": tr("Chéo hai chiều"), "openDmnd": tr("Hình thoi")}
SHADOWS = {"": tr("Không đổ bóng"), "br": tr("Dưới bên phải"), "b": tr("Phía dưới"), "bl": tr("Dưới bên trái"), "r": tr("Bên phải"), "center": tr("Quanh hình"),
           "l": tr("Bên trái"), "tr": tr("Trên bên phải"), "t": tr("Phía trên"), "tl": tr("Trên bên trái")}
_DIR = {"br": 45, "b": 90, "bl": 135, "r": 0, "l": 180, "tr": 315, "t": 270, "tl": 225}
STYLES = [("accent1", "fill"), ("accent2", "fill"), ("accent3", "fill"), ("accent4", "fill"), ("accent5", "fill"), ("accent6", "fill"), ("dk1", "fill"),
          ("accent1", "line"), ("accent2", "line"), ("accent3", "line"), ("accent4", "line"), ("accent5", "line"), ("accent6", "line"), ("dk1", "line"),
          ("accent1", "soft"), ("accent2", "soft"), ("accent3", "soft"), ("accent4", "soft"), ("accent5", "soft"), ("accent6", "soft"), ("dk1", "soft"),
          ("accent1", "grad"), ("accent2", "grad"), ("accent3", "grad"), ("accent4", "grad"), ("accent5", "grad"), ("accent6", "grad"), ("dk1", "grad")]


def shapes_in(el: Any) -> list[Any]:
    """The elements with a <spPr> of a selection entry (members of a group included)."""
    c = objects.core(el)
    if local(c) == "grpSp":
        return [s for s in c.iter(tag("p:sp"), tag("p:pic"), tag("p:cxnSp"))]
    return [c] if local(c) in ("sp", "pic", "cxnSp") else []


class FormatController(Controller):
    fill_color = "accent1"
    line_color = "accent1"

    def each(self, op: Callable[[Any, Any], None], text: str, merge: str = "", need: str = "shape") -> None:
        """Run ``op(shape element, spPr)`` on every selected shape."""
        self.tab.finish_editing(select=True)
        els = self.els()
        if not els:
            return
        got = [s for e in els for s in shapes_in(e)]
        if not got:
            self.say(tr("Đối tượng này không có thuộc tính đó"))
            return
        with self.tab.change(text, merge=merge):
            for s in got:
                op(s, child(s, "spPr"))

    # ------------------------------------------------------------ fill
    def _fill(self, make: Callable[[], Any], text: str = "", merge: str = "") -> None:
        text = text or tr("Màu nền")
        els = self.els()
        tables = [tbl_of(objects.core(e)) for e in els if tbl_of(objects.core(e)) is not None]
        if tables:
            area = self.tab.sel.cells
            with self.tab.change(text, merge=merge):
                for tbl in tables:
                    for i, row in enumerate(rows_of(tbl)):
                        for j, tc in enumerate(cells_of(row)):
                            if area is None or (area[0] <= i <= area[2] and area[1] <= j <= area[3]):
                                set_cell_fill(tc, make())
            return

        def op(s: Any, pr: Any) -> None:
            if local(s) == "cxnSp":
                return
            drop(pr, *FILLS)
            put(pr, make(), SPPR_ORDER)
        if els:
            self.each(op, text, merge)

    def fill(self, value: str | None) -> None:
        if value:
            self.fill_color = value
        self._fill(lambda: solid(value), merge="fill")

    def fill_last(self) -> None:
        self.fill(self.fill_color)

    def fill_gradient(self, a: str, b: str, angle: float = 90, radial: bool = False) -> None:
        self._fill(lambda: gradient([(0, a), (1, b)], angle, radial), tr("Nền chuyển màu"), "gradient")

    def fill_pattern(self, name: str, fg: str = "", bg: str = "lt1") -> None:
        self._fill(lambda: pattern(name, fg or self.fill_color, bg), tr("Nền hoa văn"))

    def fill_picture(self, path: str = "") -> None:
        if not path:
            path = self.hub.insert.ask_image()
        if not path or self.slide is None:
            return
        try:
            _part, rid = self.slide.part.get_or_add_image_part(path)
        except Exception as exc:  # noqa: BLE001 - any unreadable picture
            self.tab.info(tr("Không chèn được hình: {exc}", exc=exc))
            return
        self._fill(lambda: xml(f'<a:blipFill rotWithShape="1"><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>'), tr("Nền hình ảnh"))

    def alpha(self, percent: float) -> None:
        """Transparency of the fill (pictures: of the picture), 0..100."""
        keep = 1 - max(0.0, min(100.0, percent)) / 100

        def op(s: Any, pr: Any) -> None:
            if local(s) == "pic":
                set_alpha(child(s, "blipFill"), keep)
                return
            f = child(pr, *FILLS)
            if f is None:
                style, col = self.renderer._fill_of(s, self.own)
                if style is None:
                    return
                ref = child(child(s, "style"), "fillRef") if child(s, "style") is not None else None
                f = put(pr, solid(color_value(ref) or col.name()[1:].upper()), SPPR_ORDER)
            set_alpha(f, keep)
        self.each(op, tr("Độ trong suốt"), "alpha")

    def fill_info(self) -> tuple[str, str | None, float]:
        """(kind of fill, colour, transparency in percent) of the first selected shape."""
        for e in self.tab.selected():
            for s in shapes_in(e):
                f = child(s, "blipFill") if local(s) == "pic" else self.renderer._fill_of(s, self.own)[0]
                if f is None:
                    return "none", None, 0.0
                ref = child(child(s, "style"), "fillRef") if child(s, "style") is not None else None
                col = color_value(child(child(f, "gsLst"), "gs") if local(f) == "gradFill" else f)
                if col in (None, "phClr"):
                    col = color_value(ref) if ref is not None else None
                a = alpha_of(f)
                if local(f) == "blipFill":
                    m = next(f.iter(tag("a:alphaModFix")), None)
                    a = int(m.get("amt", 100000)) / 100000 if m is not None else 1.0
                return {"solidFill": "solid", "gradFill": "gradient", "pattFill": "pattern", "blipFill": "picture"}.get(local(f), "solid"), col, round((1 - a) * 100, 1)
        return "none", None, 0.0

    # --------------------------------------------------------- outline
    def _line(self, op: Callable[[Any, Any], None], text: str, merge: str = "") -> None:
        def run(s: Any, pr: Any) -> None:
            ln = child(pr, "ln")
            if ln is None:
                ln = put(pr, xml("<a:ln/>"), SPPR_ORDER)
            op(s, ln)
        self.each(run, text, merge)

    def _ensure_color(self, s: Any, ln: Any) -> None:
        """An outline with only a width would be invisible on shapes without a style."""
        if child(ln, *FILLS) is None and self.renderer._pen_of(s, self.own)[0] is None:
            put(ln, solid("dk1"), LN_ORDER)

    def line(self, value: str | None) -> None:
        if value:
            self.line_color = value

        def op(_s: Any, ln: Any) -> None:
            drop(ln, *FILLS)
            put(ln, solid(value), LN_ORDER)
        self._line(op, tr("Màu viền"), "line")

    def line_last(self) -> None:
        self.line(self.line_color)

    def line_width(self, pt: float) -> None:
        def op(s: Any, ln: Any) -> None:
            ln.set("w", str(round(pt * 12700)))
            if child(ln, "noFill") is not None and pt > 0:
                drop(ln, "noFill")
            self._ensure_color(s, ln)
        self._line(op, tr("Độ dày viền"), "linewidth")

    def line_dash(self, dash: str) -> None:
        self._line(lambda s, ln: (put(ln, xml(f'<a:prstDash val="{dash}"/>'), LN_ORDER), self._ensure_color(s, ln)), tr("Kiểu nét"))

    def line_arrows(self, head: str | None, tail: str | None) -> None:
        def op(_s: Any, ln: Any) -> None:
            for name, v in (("headEnd", head), ("tailEnd", tail)):
                if v is not None:
                    put(ln, xml(f'<a:{name} type="{v}"/>'), LN_ORDER)
        self._line(op, tr("Đầu mũi tên"))

    def line_info(self) -> tuple[str | None, float, str]:
        for e in self.tab.selected():
            for s in shapes_in(e):
                pen, ln = self.renderer._pen_of(s, self.own)
                if pen is None:
                    return None, 0.0, "solid"
                col = color_value(child(ln, "solidFill")) if ln is not None and child(ln, "solidFill") is not None else pen.color().name()[1:].upper()
                d = child(ln, "prstDash") if ln is not None else None
                return col, round(pen.widthF() * 0.75, 2), d.get("val", "solid") if d is not None else "solid"
        return None, 0.0, "solid"

    # --------------------------------------------------------- effects
    def _effect(self, name: str, new: Any | None, text: str, merge: str = "") -> None:
        order = ["blur", "fillOverlay", "glow", "innerShdw", "outerShdw", "prstShdw", "reflection", "softEdge"]

        def op(_s: Any, pr: Any) -> None:
            lst = child(pr, "effectLst")
            if lst is None:
                lst = put(pr, xml("<a:effectLst/>"), SPPR_ORDER)
            drop(lst, name)
            if new is not None:
                put(lst, copy.deepcopy(new), order)
        self.each(op, text, merge)

    def shadow(self, where: str, color: str = "000000", blur: float = 5, distance: float = 3, alpha: float = 40) -> None:
        new = None
        if where:
            d = 0 if where == "center" else distance
            new = xml(f'<a:outerShdw blurRad="{round(blur * 12700)}" dist="{round(d * 12700)}" dir="{_DIR.get(where, 0) * 60000}" algn="ctr" rotWithShape="0"/>')
            new.append(solid(color, alpha / 100)[0])
        self._effect("outerShdw", new, tr("Đổ bóng"), "shadow")

    def shadow_info(self) -> str:
        for e in self.tab.selected():
            for s in shapes_in(e):
                lst = child(child(s, "spPr"), "effectLst")
                sh = child(lst, "outerShdw") if lst is not None else None
                if sh is None:
                    return ""
                if int(sh.get("dist", 0)) == 0:
                    return "center"
                a = int(sh.get("dir", 0)) / 60000
                return min(_DIR, key=lambda k: abs((_DIR[k] - a + 180) % 360 - 180))
        return ""

    def glow(self, color: str | None, size: float = 8) -> None:
        new = None
        if color:
            new = xml(f'<a:glow rad="{round(size * 12700)}"/>')
            new.append(solid(color, 0.4)[0])
        self._effect("glow", new, tr("Quầng sáng"))

    def soft_edge(self, size: float) -> None:
        self._effect("softEdge", xml(f'<a:softEdge rad="{round(size * 12700)}"/>') if size else None, tr("Làm mềm cạnh"))

    # ---------------------------------------------------- shape, style
    def change_shape(self, key: str) -> None:
        prst = geometry.BY_KEY.get(key)
        if prst is None:
            return

        def op(s: Any, pr: Any) -> None:
            if local(s) == "cxnSp":
                return
            drop(pr, "custGeom", "prstGeom")
            put(pr, xml(f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>'), SPPR_ORDER)
        self.each(op, tr("Đổi hình"))

    def adjust(self, value: float) -> None:
        """First yellow handle of PowerPoint: roundness, thickness... in percent."""
        def op(_s: Any, pr: Any) -> None:
            g = child(pr, "prstGeom")
            if g is None:
                return
            name = {"rightArrow": "adj1", "leftArrow": "adj1", "upArrow": "adj1", "downArrow": "adj1", "round2SameRect": "adj1"}.get(g.get("prst"), "adj")
            drop(g, "avLst")
            g.append(xml(f'<a:avLst><a:gd name="{name}" fmla="val {round(value * 1000)}"/></a:avLst>'))
        self.each(op, tr("Chỉnh dáng hình"), "adjust")

    def style(self, index: int) -> None:
        key, kind = STYLES[index]
        from minioffice.modules.slides.textmodel import body_runs

        def op(s: Any, pr: Any) -> None:
            line_only = local(s) in ("cxnSp", "pic")
            if not line_only:
                drop(pr, *FILLS)
                fill = {"fill": lambda: solid(key), "line": lambda: solid("lt1"), "soft": lambda: solid(key + ("+80" if key != "dk1" else "+90")),
                        "grad": lambda: gradient([(0, key + "+30"), (1, key)], 90)}[kind]()
                put(pr, fill, SPPR_ORDER)
            ln = xml('<a:ln w="19050"/>')
            ln.append(solid(key if line_only or kind in ("line", "soft") else None))
            put(pr, ln, SPPR_ORDER)
            body = child(s, "txBody")
            if body is not None:
                for r in body_runs(body):
                    drop(r, *FILLS)
                    put(r, solid("lt1" if kind in ("fill", "grad") else "dk1"), ["ln", *FILLS, "effectLst", "highlight", "latin", "ea", "cs", "hlinkClick"])
        self.each(op, tr("Kiểu hình"))

    def clear(self) -> None:
        """Back to the look given by the theme."""
        def op(s: Any, pr: Any) -> None:
            drop(pr, *(() if local(s) == "pic" else FILLS), "ln", "effectLst")
        self.each(op, tr("Xóa định dạng hình"))

    def default_style(self) -> None:
        """New shapes will look like the selected one."""
        els = [s for e in self.els(change=False) for s in shapes_in(e)]
        if els:
            pr = child(els[0], "spPr")
            self.hub.insert.look = [copy.deepcopy(c) for c in pr if local(c) in ("solidFill", "gradFill", "pattFill", "noFill", "ln", "effectLst")]
            self.say(tr("Hình mới sẽ dùng kiểu của hình đang chọn (trong phiên làm việc này)"))
