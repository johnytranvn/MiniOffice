"""Ribbon tab: references."""
from __future__ import annotations


from minioffice.i18n import tr
from minioffice.modules.writer.ribbon.base import RibbonTab


class ReferencesTab(RibbonTab):
    key = "references"

    @staticmethod
    def title() -> str:
        return tr("Tham chiếu")

    def build(self, page) -> None:
        t = self.tab
        self.cmd.current_tab = self.title()
        g = page.group(tr("Mục lục"))
        g.large(t._act(tr("Mục lục"), lambda: t.insert_toc(3), "☰"),
                t._menu([(tr("Mục lục 1 cấp"), lambda: t.insert_toc(1)),
                            (tr("Mục lục 2 cấp"), lambda: t.insert_toc(2)),
                            (tr("Mục lục 3 cấp"), lambda: t.insert_toc(3)),
                            None, (tr("Xóa mục lục"), t.remove_toc)]), popup=False)
        g.small(t._act(tr("Cập nhật mục lục"), t.update_toc, "⟳"), text=True)
        g.new_row()
        g.small(t._act(tr("Xóa mục lục"), t.remove_toc, "✕"), text=True)
        g = page.group(tr("Chú thích"))
        g.large(t._act(tr("Chú thích hình"), lambda: t.insert_caption("figure"), "🏷"))
        g.large(t._act(tr("Chú thích bảng"), lambda: t.insert_caption("table"), "🏷"))
        g.small(t._act(tr("Đánh số lại chú thích"), t.renumber_captions, "⟳"), text=True)
        g = page.group(tr("Chú thích cuối trang"))
        g.large(self.missing("footnote", tr("Chú thích chân trang"), "¹",
                             tr("Chưa tạo được chú thích chân trang mới. Chú thích có sẵn trong file Word được giữ nguyên "
                                "(hiện dạng [chú thích]) khi lưu.")))
        g.large(self.missing("endnote", tr("Chú thích cuối"), "ⁱ",
                             tr("Chưa tạo được chú thích cuối văn bản mới; chú thích có sẵn được giữ nguyên.")))
        g = page.group(tr("Trích dẫn"))
        g.large(self.missing("citation", tr("Trích dẫn"), "❝", tr("Chưa có kho nguồn trích dẫn.")))
        g.large(self.missing("bibliography", tr("Tài liệu tham khảo"), "📚", tr("Chưa có kho nguồn trích dẫn.")))
        g = page.group(tr("Tham chiếu"))
        g.large(self.missing("crossref", tr("Tham chiếu chéo"), "↪",
                             tr("Cần dấu trang (bookmark) và trường REF - chưa hỗ trợ.")))
        g.large(self.missing("index", tr("Chỉ mục"), "🔤", tr("Cần đánh dấu mục từ (trường XE) - chưa hỗ trợ.")))
