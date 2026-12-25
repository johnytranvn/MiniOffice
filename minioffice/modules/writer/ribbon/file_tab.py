"""Ribbon tab: File (new, open, recent, save, print, export, properties, settings)."""
from __future__ import annotations

from pathlib import Path

from PySide6.QtWidgets import QMenu

from minioffice.i18n import tr
from minioffice.modules.writer.ribbon.base import RibbonTab


class FileTab(RibbonTab):
    key = "file"

    @staticmethod
    def title() -> str:
        return tr("Tệp")

    def build(self, page) -> None:
        t = self.tab
        self.cmd.current_tab = self.title()
        g = page.group(tr("Tài liệu"))
        new = t._act(tr("Mới"), lambda: t.window_call("new_document", "writer"), "🗋", tr("Văn bản mới"), edit=False)
        g.large(new, t._menu([(tr("Văn bản"), lambda: t.window_call("new_document", "writer")),
                              (tr("Bảng tính"), lambda: t.window_call("new_document", "sheet")),
                              (tr("Trình chiếu"), lambda: t.window_call("new_document", "slides")),
                              None, (tr("Từ mẫu..."), lambda: t.window_call("show_templates"))]))
        g.large(t._act(tr("Mở"), lambda: t.window_call("open_dialog"), "📂", edit=False))
        recent = QMenu(t)
        recent.aboutToShow.connect(lambda m=recent: self._fill_recent(m))
        self._fill_recent(recent)
        g.large(t._act(tr("Gần đây"), None, "🕘", edit=False), recent, popup=True)
        g = page.group(tr("Lưu"))
        g.large(t._act(tr("Lưu"), t.save, "💾", edit=False))
        g.large(t._act(tr("Lưu thành..."), t.save_as, "🖫", edit=False))
        g = page.group(tr("Xuất và in"))
        g.large(t._act(tr("In"), t.print_document, "🖨", edit=False))
        g.large(t._act(tr("Xuất PDF"), t.export_pdf, "PDF", edit=False))
        g = page.group(tr("Thông tin"))
        g.large(t._act(tr("Thuộc tính tài liệu"), t.document_properties, "ⓘ",
                       tr("Tiêu đề, tác giả, chủ đề, từ khóa và thống kê"), edit=False))
        g.large(t._act(tr("Cài đặt"), lambda: t.window_call("open_settings"), "⚙", edit=False))

    def _fill_recent(self, menu: QMenu) -> None:
        from minioffice.services.recent_files import list_recent

        menu.clear()
        try:
            items = list_recent(limit=12)
        except Exception:  # noqa: BLE001 - the history database is optional
            items = []
        for item in items:
            path = getattr(item, "path", str(item))
            menu.addAction(Path(path).name, lambda p=path: self.tab.window_call("open_path", p)).setToolTip(path)
        if not items:
            a = menu.addAction(tr("Chưa có tài liệu gần đây"))
            a.setEnabled(False)
