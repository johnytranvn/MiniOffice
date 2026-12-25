"""Pictures: replace, crop, corrections, transparency, saving."""
from __future__ import annotations

import copy
from typing import Any, Callable

from PySide6.QtWidgets import QFileDialog

from minioffice.i18n import tr
from minioffice.modules.slides import objects
from minioffice.modules.slides.controllers.base import Controller
from minioffice.modules.slides.oox import child, drop, local, tag, xml

RECOLOR = {"": tr("Màu gốc"), "gray": tr("Thang xám"), "bw": tr("Đen trắng"), "sepia": tr("Nâu cổ điển"), "wash": tr("Mờ nhạt"), "accent1": tr("Màu nhấn 1"),
           "accent2": tr("Màu nhấn 2"), "accent3": tr("Màu nhấn 3"), "accent4": tr("Màu nhấn 4"), "accent5": tr("Màu nhấn 5"), "accent6": tr("Màu nhấn 6")}
BLIP_ORDER = ["alphaModFix", "biLevel", "clrChange", "duotone", "grayscl", "lum", "extLst"]


class PictureController(Controller):
    def pictures(self, change: bool = True) -> list[Any]:
        got = [objects.core(e) for e in self.els(change=change) if local(objects.core(e)) == "pic"]
        if not got and self.tab.selected():
            self.say(tr("Hãy chọn một hình ảnh"))
        return got

    def _each(self, op: Callable[[Any], None], text: str, merge: str = "") -> None:
        pics = self.pictures()
        if pics:
            with self.tab.change(text, merge=merge):
                for p in pics:
                    op(p)

    # ------------------------------------------------------------ crop
    def crop(self, on: bool = True) -> None:
        if not on:
            self.finish_crop()
            return
        items = [i for i in self.tab.canvas.items_selected() if local(objects.core(i.el)) == "pic"]
        if not items or not self.pictures():
            self.tab.sync_actions()
            return
        self.tab.canvas.start_crop(items[0])
        self.tab.canvas.setFocus()
        self.say(tr("Kéo các nút để cắt, kéo trong ảnh để dời, Enter để xong, Esc để thôi"))

    def finish_crop(self, keep: bool = True) -> None:
        c = self.tab.canvas.end_crop()
        self.tab.sync_actions()
        if c is None or not keep:
            return
        full, box, item = c["full"], c["box"], c["item"]
        values = {"l": (box.left() - full.left()) / full.width(), "t": (box.top() - full.top()) / full.height(),
                  "r": (full.right() - box.right()) / full.width(), "b": (full.bottom() - box.bottom()) / full.height()}
        f = copy.copy(item.frame)
        mid = f.transform().map(box.center())
        f.w, f.h = box.width(), box.height()
        f.x, f.y = mid.x() - f.w / 2, mid.y() - f.h / 2
        with self.tab.change(tr("Cắt hình")):
            self._src(objects.core(item.el), values)
            objects.set_frame(item.el, f)

    @staticmethod
    def _src(pic: Any, v: dict[str, float]) -> None:
        fill = child(pic, "blipFill")
        drop(fill, "srcRect")
        if any(abs(x) > 0.0005 for x in v.values()):
            attrs = " ".join(f'{k}="{round(x * 100000)}"' for k, x in v.items() if abs(x) > 0.0005)
            child(fill, "blip").addnext(xml(f"<a:srcRect {attrs}/>"))

    def crop_ratio(self, ratio: float) -> None:
        """Largest centred part with the given width : height."""
        for p in self.pictures():
            img = self.renderer.image(child(p, "blipFill"), self.own.part, self.own.theme)
            if img is None:
                continue
            f = copy.copy(self.frame(p))
            w, h = img.width(), img.height()
            cx, cy = (0.0, (1 - w / ratio / h) / 2) if w / h < ratio else ((1 - h * ratio / w) / 2, 0.0)
            c = f.rect().center()
            f.h = f.w / ratio
            f.x, f.y = c.x() - f.w / 2, c.y() - f.h / 2
            with self.tab.change(tr("Cắt hình")):
                self._src(p, {"l": cx, "r": cx, "t": cy, "b": cy})
                objects.set_frame(p, f)

    def crop_shape(self, key: str) -> None:
        self.hub.fmt.change_shape(key)

    # --------------------------------------------------------- replace
    def replace(self) -> None:
        if self.pictures():
            path = self.hub.insert.ask_image()
            if path:
                self.replace_with(path)

    def replace_with(self, path: str) -> None:
        """Another picture in the same place: same width, height by its own proportions."""
        try:
            part, rid = self.slide.part.get_or_add_image_part(path)
        except Exception as exc:  # noqa: BLE001 - any unreadable picture
            self.tab.info(tr("Không chèn được hình: {exc}", exc=exc))
            return
        w, h = part.image.size

        def op(p: Any) -> None:
            blip = child(child(p, "blipFill"), "blip")
            blip.set(tag("r:embed"), rid)
            drop(blip, "extLst")
            self._src(p, {})
            f = copy.copy(self.frame(p))
            nh = f.w * h / max(1, w)
            f.y += (f.h - nh) / 2
            f.h = nh
            objects.set_frame(p, f)
        self._each(op, tr("Thay hình"))

    def reset(self) -> None:
        def op(p: Any) -> None:
            drop(child(child(p, "blipFill"), "blip"), "alphaModFix", "biLevel", "duotone", "grayscl", "lum")
            drop(child(p, "spPr"), "ln", "effectLst")
        self._each(op, tr("Đặt lại hình"))

    def original_size(self) -> None:
        def op(p: Any) -> None:
            img = self.renderer.image(child(p, "blipFill"), self.own.part, self.own.theme)
            if img is None:
                return
            f = copy.copy(self.frame(p))
            paper = self.tab.scene.paper.rect()
            k = min(1.0, paper.width() / img.width(), paper.height() / img.height())
            c = f.rect().center()
            f.w, f.h = img.width() * k, img.height() * k
            f.x, f.y = c.x() - f.w / 2, c.y() - f.h / 2
            self._src(p, {})
            objects.set_frame(p, f)
        self._each(op, tr("Kích thước gốc"))

    # ----------------------------------------------------- corrections
    @staticmethod
    def _blip_put(p: Any, new: Any | None, *names: str) -> None:
        from minioffice.modules.slides.oox import put

        blip = child(child(p, "blipFill"), "blip")
        drop(blip, *names)
        if new is not None:
            put(blip, new, BLIP_ORDER)

    def light(self, bright: float | None = None, contrast: float | None = None) -> None:
        """-100..100 percent."""
        def op(p: Any) -> None:
            old = child(child(child(p, "blipFill"), "blip"), "lum")
            b = bright * 1000 if bright is not None else float(old.get("bright", 0)) if old is not None else 0
            c = contrast * 1000 if contrast is not None else float(old.get("contrast", 0)) if old is not None else 0
            self._blip_put(p, xml(f'<a:lum bright="{round(b)}" contrast="{round(c)}"/>') if b or c else None, "lum")
        self._each(op, tr("Độ sáng và tương phản"), "light")

    def light_info(self) -> tuple[float, float]:
        for e in self.tab.selected():
            c = objects.core(e)
            if local(c) == "pic":
                lum = child(child(child(c, "blipFill"), "blip"), "lum")
                return (int(lum.get("bright", 0)) / 1000, int(lum.get("contrast", 0)) / 1000) if lum is not None else (0.0, 0.0)
        return 0.0, 0.0

    def recolor_info(self) -> str:
        """Key of RECOLOR that the selected picture uses."""
        for e in self.tab.selected():
            c = objects.core(e)
            if local(c) == "pic":
                blip = child(child(c, "blipFill"), "blip")
                duo, lum = child(blip, "duotone"), child(blip, "lum")
                if child(blip, "grayscl") is not None:
                    return "gray"
                if child(blip, "biLevel") is not None:
                    return "bw"
                if duo is not None:
                    return duo[0].get("val", "") if local(duo[0]) == "schemeClr" else "sepia"
                if lum is not None and lum.get("bright") == "70000" and lum.get("contrast") == "-70000":
                    return "wash"
        return ""

    def recolor(self, how: str) -> None:
        def op(p: Any) -> None:
            new = {"": None, "gray": "<a:grayscl/>", "bw": '<a:biLevel thresh="50000"/>', "wash": '<a:lum bright="70000" contrast="-70000"/>',
                   "sepia": '<a:duotone><a:srgbClr val="3B2A14"/><a:srgbClr val="FFF3DC"/></a:duotone>'}.get(
                how, f'<a:duotone><a:schemeClr val="{how}"><a:lumMod val="50000"/></a:schemeClr><a:prstClr val="white"/></a:duotone>')
            self._blip_put(p, xml(new) if new else None, "duotone", "grayscl", "biLevel", *(("lum",) if how in ("wash", "") else ()))
        self._each(op, tr("Đổi màu hình"))

    def save_as(self) -> None:
        for p in self.pictures(change=False)[:1]:
            blip = child(child(p, "blipFill"), "blip")
            part = self.slide.part.related_part(blip.get(tag("r:embed")))
            ext = part.partname.ext
            out, _f = QFileDialog.getSaveFileName(self.tab, tr("Lưu hình ảnh"), f"hinh_anh.{ext}", f"*.{ext}")
            if out:
                from pathlib import Path

                try:
                    Path(out).write_bytes(part.blob)
                except OSError as exc:
                    self.tab.info(str(exc))
                    return
                self.say(tr("Đã lưu bản sao: {path}", path=out))

    def properties(self) -> None:
        if self.pictures(change=False):
            self.tab.right.show_page("object")

    def alt_text(self) -> None:
        from PySide6.QtWidgets import QInputDialog

        from minioffice.modules.slides.render import nv

        for e in self.els()[:1]:
            c = nv(objects.core(e))
            text, ok = QInputDialog.getMultiLineText(self.tab, tr("Văn bản thay thế"), tr("Mô tả cho người dùng trình đọc màn hình:"), c.get("descr", ""))
            if ok:
                with self.tab.change(tr("Văn bản thay thế")):
                    nv(objects.core(e)).set("descr", text)
