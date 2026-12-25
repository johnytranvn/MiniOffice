"""Menus shared by the ribbon, the header, the context menus and the panels."""
from __future__ import annotations

from pathlib import Path
from typing import TYPE_CHECKING, Any

from PySide6.QtWidgets import QMenu

from minioffice.i18n import tr
from minioffice.modules.pdf import annots, engines
from minioffice.modules.pdf.resources.icons import icon
from minioffice.modules.sheet.ribbon.menus import ColorMenu, menu_of

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.pdf.widget import PdfTab

__all__ = ["ColorMenu", "menu_of"]


def actions(tab: "PdfTab", *cids: str | None) -> QMenu:
    return menu_of(tab, [None if c is None else tab.commands.action(c) for c in cids])


def recent(tab: "PdfTab") -> QMenu:
    m = QMenu(tab)

    def fill() -> None:
        m.clear()
        for p in tab.ctl.file.recent():
            m.addAction(Path(p).name, lambda p=p: tab.ctl.file.open_path(p)).setToolTip(p)
        if m.isEmpty():
            m.addAction(tr("(Chưa có tệp nào)")).setEnabled(False)
    m.setToolTipsVisible(True)
    m.aboutToShow.connect(fill)
    return m


def export(tab: "PdfTab") -> QMenu:
    return actions(tab, "convert.docx", "convert.xlsx", "convert.pptx", None, "convert.image", "convert.txt", "convert.html", None, "share.export", "share.compress")


def insert_page(tab: "PdfTab") -> QMenu:
    return actions(tab, "pages.insert_blank", "pages.insert_file")


def rotate_page(tab: "PdfTab") -> QMenu:
    return actions(tab, "pages.rotate_right", "pages.rotate_left", "pages.rotate_180", None, "pages.rotate_all")


def shapes(tab: "PdfTab") -> QMenu:
    return actions(tab, "review.rect", "review.ellipse", "review.line", "review.arrow", "review.polygon", "review.polyline")


def stamps(tab: "PdfTab") -> QMenu:
    a = tab.ctl.annot
    items: list[Any] = [(text, lambda k=k: a.use_stamp(k)) for k, (text, _color) in annots.STAMPS.items()]
    return menu_of(tab, [*items, None, (tr("Con dấu tự soạn..."), a.custom_stamp), (tr("Con dấu từ ảnh..."), a.image_stamp, "image")])


def parts(tab: "PdfTab") -> QMenu:
    """Switches for the optional parts."""
    m = QMenu(tab)
    for key, part in engines.PARTS.items():
        a = m.addAction(part.name)
        a.setCheckable(True)
        a.setData(key)
        a.toggled.connect(lambda on, key=key: engines.enable(key, on))
    m.aboutToShow.connect(lambda: [(a.blockSignals(True), a.setChecked(engines.enabled(a.data())), a.blockSignals(False)) for a in m.actions()])
    return m


class ContextMenus:
    """Right-click menus; their entries depend on what was clicked."""

    def __init__(self, tab: "PdfTab") -> None:
        self.tab = tab

    def _menu(self, *items: Any) -> QMenu:
        m = menu_of(self.tab, [self.tab.commands.action(i) if isinstance(i, str) else i for i in items])
        m.aboutToHide.connect(m.deleteLater)
        return m

    def page(self, kind: str, thing: Any) -> QMenu:
        """On a page: of the thing that was clicked, of the selected text, or of the page."""
        t = self.tab
        if kind == "annot":
            return self._menu((tr("Mở ghi chú..."), lambda: t.ctl.annot.open(t.view.tools.sel.page, thing), "comment"), "review.reply", None, "review.props", "review.delete")
        if kind == "object":
            own = [(tr("Sửa chữ..."), t.ctl.edit.edit_own_text, "v_edittext"), None] if thing.tag == "text" else \
                ["edit.replace_image", "edit.save_image", None] if thing.kind == "image" or thing.tag == "image" else []
            return self._menu(*own, "home.copy", "edit.delete", None, "edit.rotate_left", "edit.rotate_right", "edit.flip_h", "edit.flip_v", None, "edit.front", "edit.back", None,
                              (tr("Thuộc tính..."), lambda: t.ctl.view.show_props("object"), "options"))
        if kind == "field":
            return self._menu("forms.properties", "forms.select", None, "edit.delete")
        if kind == "link":
            return self._menu((tr("Mở liên kết"), lambda: t.ctl.view.follow(thing), "linkext"), (tr("Sửa liên kết..."), t.ctl.edit.edit_link, "link"), "edit.delete")
        if t.view.tools.text_parts():
            return self._menu("home.copy", None, "review.highlight", "review.underline", "review.strikeout", "review.squiggly", None,
                              (tr("Đánh dấu để xóa hẳn"), t.ctl.protect.mark_selection, "v_redact"), None, "ai.explain", "ai.translate")
        return self._menu("home.select", "home.hand", None, "home.paste", "home.select_all", None, "review.note", "edit.add_text", "view.add_bookmark", None, self.sub(tr("Xoay trang"), rotate_page(t), "rotate"),
                          "pages.delete", "pages.extract", None, "home.fit_page", "home.fit_width", "home.actual", None, "file.properties")

    def sub(self, title: str, m: QMenu, ic: str = "") -> QMenu:
        m.setTitle(title)
        if ic:
            m.setIcon(icon(ic))
        return m

    def thumbnail(self) -> QMenu:
        t = self.tab
        return self._menu("pages.insert_blank", "pages.insert_file", "pages.duplicate", "pages.delete", None, self.sub(tr("Xoay trang"), rotate_page(t), "rotate"), "pages.extract", "pages.replace",
                          "pages.crop", "pages.resize", None, "pages.up", "pages.down", "pages.reorder")
