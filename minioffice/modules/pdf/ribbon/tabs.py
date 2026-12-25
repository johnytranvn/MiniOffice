"""The thirteen ribbon tabs: which commands stand in which group. Buttons only trigger commands of the command manager."""
from __future__ import annotations

from typing import Any

from minioffice.i18n import tr
from minioffice.modules.pdf.commands.catalog import TAB_TITLES
from minioffice.modules.pdf.ribbon import menus
from minioffice.modules.sheet.ribbon.base import RibbonTab as _SheetRibbonTab


class RibbonTab(_SheetRibbonTab):
    @classmethod
    def title(cls) -> str:
        return TAB_TITLES[cls.key]

    def group(self, page: Any, title: str, *cids: str) -> Any:
        """A group of large buttons."""
        g = page.group(title)
        for cid in cids:
            self.large(g, f"{self.key}.{cid}")
        return g


class FileTab(RibbonTab):
    key = "file"

    def build(self, page: Any) -> None:
        g = self.group(page, tr("Tài liệu"), "new", "open")
        self.large(g, "file.recent", menus.recent(self.tab))
        self.large(g, "file.close")
        g = self.group(page, tr("Lưu"), "save", "save_as")
        self.large(g, "file.export", menus.export(self.tab))
        self.group(page, tr("In"), "print")
        self.group(page, tr("Thông tin"), "properties")


class HomeTab(RibbonTab):
    key = "home"

    def build(self, page: Any) -> None:
        self.group(page, tr("Công cụ"), "select", "hand", "snapshot")
        g = page.group(tr("Chỉnh sửa"))
        self.rows(g, ["home.undo", "home.copy"], ["home.redo", "home.paste"], text=False)
        g = page.group(tr("Thu phóng"))
        self.rows(g, ["home.zoom_in"], ["home.zoom_out"])
        for cid in ("fit_page", "fit_width", "actual", "rotate_view"):
            self.large(g, "home." + cid)
        g = self.group(page, tr("Tìm kiếm"), "find")
        self.rows(g, ["home.find_next"], ["home.find_prev"])
        g = page.group(tr("Trang"))
        for cid in ("pages.insert", "pages.delete", "pages.rotate"):
            self.large(g, cid, {"pages.insert": menus.insert_page, "pages.rotate": menus.rotate_page}.get(cid, lambda _t: None)(self.tab))
        g = page.group(tr("Nhận xét"))
        self.rows(g, ["review.highlight", "review.underline"], ["review.note", "review.ink"], text=False)


class CreateTab(RibbonTab):
    key = "create"

    def build(self, page: Any) -> None:
        self.group(page, tr("Tạo mới"), "blank", "file", "clipboard", "scanner")
        self.group(page, tr("Từ nhiều tệp"), "combine", "images", "office")


class EditTab(RibbonTab):
    key = "edit"

    def build(self, page: Any) -> None:
        self.group(page, tr("Nội dung có sẵn"), "text", "images", "object")
        self.group(page, tr("Thêm"), "add_text", "add_image", "link")
        g = self.group(page, tr("Đối tượng"), "replace_image", "delete")
        self.rows(g, ["edit.rotate_left", "edit.flip_h", "edit.front"], ["edit.rotate_right", "edit.flip_v", "edit.back"], text=False)
        self.group(page, tr("Trang"), "crop")


class ConvertTab(RibbonTab):
    key = "convert"

    def build(self, page: Any) -> None:
        self.group(page, tr("Từ PDF"), "docx", "xlsx", "pptx", "image", "txt", "html")
        self.group(page, tr("Sang PDF"), "from_image", "from_office")
        self.group(page, tr("Bản quét"), "ocr")


class PagesTab(RibbonTab):
    key = "pages"

    def build(self, page: Any) -> None:
        g = page.group(tr("Trang"))
        self.large(g, "pages.insert", menus.insert_page(self.tab))
        self.large(g, "pages.delete")
        self.large(g, "pages.rotate", menus.rotate_page(self.tab))
        self.rows(g, ["pages.extract", "pages.replace"], ["pages.duplicate", "pages.split"])
        g = self.group(page, tr("Thứ tự"), "reorder")
        self.rows(g, ["pages.up"], ["pages.down"])
        self.group(page, tr("Khổ trang"), "crop", "resize")
        g = self.group(page, tr("Trang trí"), "numbers", "header", "watermark")
        self.rows(g, ["pages.background"], ["pages.remove_layers"])


class ReviewTab(RibbonTab):
    key = "review"

    def build(self, page: Any) -> None:
        g = self.group(page, tr("Đánh dấu chữ"), "highlight", "underline", "strikeout")
        g.new_column()
        self.small(g, "review.squiggly")
        self.group(page, tr("Ghi chú"), "note", "text")
        g = page.group(tr("Vẽ"))
        self.large(g, "review.shapes", menus.shapes(self.tab))
        self.large(g, "review.ink")
        self.large(g, "review.stamp", menus.stamps(self.tab))
        g = self.group(page, tr("Quản lý"), "pane", "props")
        self.rows(g, ["review.prev", "review.next", "review.reply"], ["review.delete", "review.export", "review.flatten"], text=False)


class FormsTab(RibbonTab):
    key = "forms"

    def build(self, page: Any) -> None:
        self.group(page, tr("Thêm trường"), "text", "check", "radio", "combo", "list", "button", "signature")
        self.group(page, tr("Trường"), "select", "properties")
        g = self.group(page, tr("Dữ liệu"), "import", "export")
        self.rows(g, ["forms.reset"], ["forms.flatten"])
        g.new_column()
        self.small(g, "forms.highlight", text=True)


class ProtectTab(RibbonTab):
    key = "protect"

    def build(self, page: Any) -> None:
        g = self.group(page, tr("Mật khẩu"), "encrypt", "password", "remove", "permissions")
        self.rows(g, ["protect.no_print"], ["protect.no_edit"])
        self.group(page, tr("Chữ ký số"), "sign", "verify", "make_cert")
        self.group(page, tr("Xóa nội dung nhạy cảm"), "mark", "mark_find", "redact", "clean")


class ShareTab(RibbonTab):
    key = "share"

    def build(self, page: Any) -> None:
        self.group(page, tr("Gửi"), "email", "share", "path")
        self.group(page, tr("Xuất"), "export", "compress")


class ViewTab(RibbonTab):
    key = "view"

    def build(self, page: Any) -> None:
        self.group(page, tr("Kiểu xem"), "single", "continuous", "two", "two_cont")
        self.group(page, tr("Điều hướng"), "thumbs", "bookmarks", "attachments")
        g = self.group(page, tr("Hiện"), "nav", "right_panel", "rulers")
        self.rows(g, ["view.collapse"], ["view.theme"])
        self.group(page, tr("Cửa sổ"), "full")


class PluginsTab(RibbonTab):
    key = "plugins"

    def build(self, page: Any) -> None:
        g = self.group(page, tr("Tiện ích"), "manager", "installed")
        self.large(g, "plugins.toggle", menus.parts(self.tab))
        self.large(g, "plugins.settings")


class AITab(RibbonTab):
    key = "ai"

    def build(self, page: Any) -> None:
        self.group(page, tr("Nội dung##content"), "summarize", "explain", "extract", "translate", "ask")
        self.group(page, tr("Cài đặt"), "settings")


TABS = (FileTab, HomeTab, CreateTab, EditTab, ConvertTab, PagesTab, ReviewTab, FormsTab, ProtectTab, ShareTab, ViewTab, PluginsTab, AITab)
