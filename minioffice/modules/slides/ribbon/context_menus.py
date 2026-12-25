"""Right-click menus; their entries depend on what was clicked."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from PySide6.QtWidgets import QMenu

from minioffice.i18n import tr
from minioffice.modules.slides import objects, smartart
from minioffice.modules.slides.ribbon import menus

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.widget import SlidesTab


class ContextMenus:
    def __init__(self, tab: "SlidesTab") -> None:
        self.tab = tab

    def _menu(self, *items: Any) -> QMenu:
        m = menus.menu_of(self.tab, [self.tab.commands.action(i) if isinstance(i, str) else i for i in items])
        m.aboutToHide.connect(m.deleteLater)
        return m

    def _sub(self, title: str, m: QMenu, ic: str = "") -> QMenu:
        return menus.titled(m, title, ic)

    def text(self) -> QMenu:
        """While text is being typed."""
        t = self.tab
        extra: list[Any] = []
        if t.canvas.editor is not None and t.canvas.editor.host.kind == "table":
            extra = [self._sub(tr("Bảng"), self._table()), None]
        return self._menu("home.cut", "home.copy", "home.paste", "home.paste_special", None, *extra, self._sub(tr("Màu chữ"), menus.ColorMenu(t, t.ctl.txt.color, tr("Theo chủ đề")), "fontcolor"),
                          self._sub(tr("Gạch đầu dòng"), menus.bullets(t), "p_bullets"), self._sub(tr("Đánh số"), menus.numbering(t), "p_numbers"), "home.paragraph", None,
                          "insert.link", "insert.symbol", None, "home.select_all")

    def _table(self) -> QMenu:
        return menus.menu_of(self.tab, [i if i is None else self.tab.commands.action(i) for i in (
            "table.row_above", "table.row_below", "table.col_left", "table.col_right", None, "table.delete_rows", "table.delete_cols", "table.delete_table", None, "table.merge", "table.split", None,
            "table.even_rows", "table.even_cols", "table.clear_cells")])

    def canvas(self) -> QMenu:
        """On the slide: of the selected object, or of the slide itself."""
        t = self.tab
        els = t.selected()
        if not els:
            return self._menu("home.paste", "home.paste_special", None, "home.new_slide", self._sub(tr("Bố cục"), menus.layouts(t, t.ctl.slides.set_layout), "p_layout"), "home.reset", None,
                              "design.format_back", self._sub(tr("Kiểu nền"), menus.backgrounds(t), "p_back"), None, "view.ruler", "view.grid", "view.guides", None, "insert.comment", "home.select_all")
        kinds = {objects.kind_of(e) for e in els}
        kind = next(iter(kinds)) if len(kinds) == 1 else "mixed"
        own: list[Any] = []
        if kind == "table":
            own = [self._sub(tr("Bảng"), self._table(), "table"), None]
        elif kind == "chart":
            own = ["chart.data", self._sub(tr("Đổi loại"), menus.chart_kinds(t, t.ctl.chart.set_kind), "c_column"), None]
        elif kind == "picture":
            own = ["insert.image_replace", "insert.image_crop", "pic.alt", "pic.save", None]
        elif kind == "group" and len(els) == 1 and smartart.spec_of(els[0]) is not None:
            own = ["insert.smartart_edit", None]
        elif kind == "shape":
            own = [self._sub(tr("Đổi hình"), menus.shapes(t, t.ctl.fmt.change_shape), "shapes"), None]
        return self._menu("home.cut", "home.copy", "home.paste", "home.duplicate", "home.delete", None, *own, "home.front", "home.forward", "home.backward", "home.back", None, "home.group", "home.ungroup",
                          self._sub(tr("Căn chỉnh"), menus.align(t), "alignobj"), self._sub(tr("Xoay"), menus.rotate(t), "rotate"), None, self._sub(tr("Thêm hoạt ảnh"), menus.add_effect(t), "p_addanim"),
                          "insert.link", "insert.comment", None, "shape.pane")

    def thumbnail(self) -> QMenu:
        """On a slide of the left panel or the sorter."""
        t = self.tab
        return self._menu("home.new_slide", "home.dup_slide", "home.del_slide", None, "home.cut_slide", "home.copy_slide", "home.paste_slide", None, "home.rename_slide", "home.hide_slide",
                          self._sub(tr("Bố cục"), menus.layouts(t, t.ctl.slides.set_layout), "p_layout"),
                          self._sub(tr("Di chuyển"), menus.menu_of(t, [t.commands.action(c) for c in ("home.move_up", "home.move_down", "home.move_first", "home.move_last")]), "p_moveup"), None,
                          self._sub(tr("Phần"), menus.section(t), "p_section"), "design.format_back", None, "show.current")

    def section(self) -> QMenu:
        m = menus.section(self.tab)
        m.aboutToHide.connect(m.deleteLater)
        return m
