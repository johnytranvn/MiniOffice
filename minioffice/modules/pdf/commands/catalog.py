"""Every command of MiniPDF: label, controller method, icon, status and shortcut, tab by tab.

This is the one place that says what is Available, Prototype or Not Implemented; tooltips, the feature report
(tools/command_report.py --pdf) and the tests read it from here.
"""
from __future__ import annotations

from typing import TYPE_CHECKING

from minioffice.i18n import tr
from minioffice.modules.pdf.commands.command_manager import Status

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.pdf.commands.command_manager import PdfCommands

P, N = Status.PROTOTYPE, Status.NOT_IMPLEMENTED
VIEW = {"edit": False}       # works in view-only mode too
LAYOUT_NOTE = tr("Giữ chữ, bảng có đường kẻ và hình ảnh; bố cục phức tạp có thể khác bản gốc.")
AI_NOTE = tr("AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với chữ đang chọn hoặc chữ của tài liệu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.")
OFFICE_NOTE = tr("Dùng bộ dàn trang của MiniOffice, hoặc LibreOffice nếu máy có; phông và bố cục phức tạp có thể khác Microsoft Office.")
SHARE_NOTE = tr("MiniPDF không tự gửi đi đâu.")

TAB_TITLES = {
    "file": tr("Tệp"), "home": tr("Trang đầu"), "create": tr("Tạo PDF"), "edit": tr("Chỉnh sửa##tab"), "convert": tr("Chuyển đổi"), "pages": tr("Bố cục trang"), "review": tr("Nhận xét"),
    "forms": tr("Biểu mẫu"), "protect": tr("Bảo vệ##tab"), "share": tr("Chia sẻ"), "view": tr("Xem"), "plugins": tr("Tiện ích"), "ai": tr("Công cụ AI"),
}


def register(cm: "PdfCommands") -> None:
    c = cm.put
    # -------------------------------------------------------------- Tệp
    cm.current_tab = TAB_TITLES["file"]
    c("file.new", tr("Mới"), "file.new_blank", "new", tr("PDF trống mới"), **VIEW)
    c("file.open", tr("Mở"), "file.open", "open", hint="Ctrl+O", **VIEW)
    c("file.save", tr("Lưu"), "file.save", "save", hint="Ctrl+S", **VIEW)
    c("file.save_as", tr("Lưu thành"), "file.save_as", "saveas", hint="Ctrl+Shift+S", **VIEW)
    c("file.export", tr("Xuất"), None, "download", tr("Xuất sang Word, Excel, PowerPoint, ảnh, văn bản, HTML"), **VIEW)
    c("file.print", tr("In"), "file.print", "print", hint="Ctrl+P", **VIEW)
    c("file.properties", tr("Thuộc tính"), "file.properties", "props", tr("Thuộc tính tài liệu"), shortcut="Ctrl+D", **VIEW)
    c("file.recent", tr("Gần đây"), None, "recent", tr("Tài liệu mở gần đây"), **VIEW)
    c("file.close", tr("Đóng"), "file.close", "close", hint="Ctrl+W", **VIEW)

    # -------------------------------------------------------- Trang đầu
    cm.current_tab = TAB_TITLES["home"]
    c("home.select", tr("Chọn"), "view.tool", "p_cursor", tr("Chọn chữ, chú thích và đối tượng"), args=("select",), checkable=True, shortcut="Ctrl+Shift+V", **VIEW)
    c("home.hand", tr("Bàn tay"), "view.tool", "v_hand", tr("Kéo để di chuyển trang"), args=("hand",), checkable=True, shortcut="Ctrl+Shift+H", **VIEW)
    c("home.snapshot", tr("Chụp vùng"), "view.tool", "v_snapshot", tr("Chụp một vùng của trang vào bộ nhớ tạm"), args=("snapshot",), checkable=True, **VIEW)
    c("home.undo", tr("Hoàn tác"), "edit.undo", "undo", shortcut="Ctrl+Z")
    c("home.redo", tr("Làm lại"), "edit.redo", "redo", shortcut="Ctrl+Y")
    c("home.copy", tr("Sao chép"), "edit.copy", "copy", shortcut="Ctrl+C", **VIEW)
    c("home.paste", tr("Dán"), "edit.paste", "paste", tr("Dán chữ hoặc hình ảnh thành đối tượng mới trên trang"), shortcut="Ctrl+V")
    c("home.select_all", tr("Chọn tất cả"), "edit.select_all", "selectall", shortcut="Ctrl+A", **VIEW)
    c("home.zoom_in", tr("Phóng to"), "view.zoom_in", "zoomin", shortcut="Ctrl+=", **VIEW)
    c("home.zoom_out", tr("Thu nhỏ"), "view.zoom_out", "zoomout", shortcut="Ctrl+-", **VIEW)
    c("home.fit_page", tr("Vừa trang"), "view.fit_page", "v_fitpage", shortcut="Ctrl+0", **VIEW)
    c("home.fit_width", tr("Vừa chiều rộng"), "view.fit_width", "fitwidth", shortcut="Ctrl+2", **VIEW)
    c("home.actual", tr("Cỡ thật"), "view.actual", "zoom100", tr("100%"), shortcut="Ctrl+1", **VIEW)
    c("home.rotate_view", tr("Xoay khung nhìn"), "view.rotate", "rotate", tr("Chỉ xoay khi xem, tài liệu không đổi"), shortcut="Ctrl+Shift++", **VIEW)
    c("home.find", tr("Tìm"), "view.find", "find", hint="Ctrl+F", **VIEW)
    c("home.find_next", tr("Tìm tiếp"), "view.find_next", "next", shortcut="F3", **VIEW)
    c("home.find_prev", tr("Tìm trước"), "view.find_prev", "prev", shortcut="Shift+F3", **VIEW)

    # ----------------------------------------------------------- Tạo PDF
    cm.current_tab = TAB_TITLES["create"]
    c("create.blank", tr("PDF trống"), "file.new", "new", tr("Chọn khổ giấy và số trang"), **VIEW)
    c("create.file", tr("Từ tệp"), "convert.from_file", "importfile", tr("Tạo PDF từ một hay nhiều tệp"), **VIEW)
    c("create.scanner", tr("Từ máy quét"), "convert.from_scanner", "v_scanner", status=P, note=tr("Dùng hộp thoại quét WIA của Windows; chưa thử với máy quét thật."), **VIEW)
    c("create.clipboard", tr("Từ bộ nhớ tạm"), "convert.from_clipboard", "paste", tr("Tạo PDF từ chữ hoặc hình ảnh đã sao chép"), **VIEW)
    c("create.combine", tr("Ghép tệp"), "convert.combine", "consolidate", tr("Ghép nhiều PDF, ảnh và tài liệu Office thành một PDF"), **VIEW)
    c("create.images", tr("Từ hình ảnh"), "convert.from_images", "image", **VIEW)
    c("create.office", tr("Từ Office"), "convert.from_office", "table", tr("Từ Word, Excel, PowerPoint"), status=P, note=OFFICE_NOTE, **VIEW)

    # -------------------------------------------------------- Chỉnh sửa
    cm.current_tab = TAB_TITLES["edit"]
    c("edit.text", tr("Sửa chữ"), "view.tool", "v_edittext", tr("Sửa chữ có sẵn trong trang"), args=("edit_text",), checkable=True, status=P,
      note=tr("Sửa chữ gốc theo từng dòng hoặc đoạn: chữ cũ được lấy ra khỏi trang, chữ mới ghi vào đúng chỗ. Phông nhúng thiếu ký tự sẽ được thay bằng phông gần giống; các dòng khác không tự dàn lại."))
    c("edit.images", tr("Sửa hình ảnh"), "view.tool", "image", tr("Chọn, di chuyển, đổi cỡ, xoay hình ảnh có sẵn"), args=("object",), checkable=True)
    c("edit.add_text", tr("Thêm chữ"), "view.tool", "textbox", tr("Thêm hộp chữ mới lên trang"), args=("text",), checkable=True)
    c("edit.add_image", tr("Thêm ảnh"), "edit.add_image", "p_replaceimg")
    c("edit.link", tr("Thêm liên kết"), "view.tool", "link", args=("link",), checkable=True)
    c("edit.object", tr("Sửa đối tượng"), "view.tool", "p_selobj", tr("Chọn hình ảnh và đối tượng trên trang để di chuyển, đổi cỡ, xoay"), args=("object",), checkable=True, status=P,
      note=tr("Làm việc với hình ảnh, khối (XObject) và những gì MiniPDF đã thêm; chưa chọn được từng nét vẽ rời của trang."))
    c("edit.delete", tr("Xóa đối tượng"), "edit.delete", "trash")
    c("edit.crop", tr("Cắt trang"), "page.crop_tool", "p_crop")
    c("edit.replace_image", tr("Thay ảnh"), "edit.replace_image", "p_replaceimg", tr("Thay hình ảnh đang chọn, giữ vị trí"))
    c("edit.save_image", tr("Lưu ảnh"), "edit.save_image", "save", tr("Lưu hình ảnh đang chọn ra tệp"), **VIEW)
    c("edit.rotate_left", tr("Xoay trái"), "edit.turn", "undo", args=(-90,))
    c("edit.rotate_right", tr("Xoay phải"), "edit.turn", "redo", args=(90,))
    c("edit.flip_h", tr("Lật ngang"), "edit.flip", "p_flip_h", args=(True,))
    c("edit.flip_v", tr("Lật dọc"), "edit.flip", "p_flip_v", args=(False,))
    c("edit.front", tr("Lên trên cùng"), "edit.restack", "p_front", args=(True,))
    c("edit.back", tr("Xuống dưới cùng"), "edit.restack", "p_back_o", args=(False,))

    # ------------------------------------------------------- Chuyển đổi
    cm.current_tab = TAB_TITLES["convert"]
    c("convert.docx", tr("PDF sang Word"), "convert.to", "v_word", args=("docx",), status=P, note=LAYOUT_NOTE, **VIEW)
    c("convert.xlsx", tr("PDF sang Excel"), "convert.to", "v_excel", args=("xlsx",), status=P, note=tr("Nhận bảng có đường kẻ; trang không có bảng được chia cột theo khoảng trống giữa các chữ."), **VIEW)
    c("convert.pptx", tr("PDF sang PowerPoint"), "convert.to", "v_ppt", args=("pptx",), status=P, note=tr("Mỗi trang thành một slide: chữ và ảnh sửa được, nét vẽ thành ảnh nền."), **VIEW)
    c("convert.image", tr("PDF sang ảnh"), "convert.to_images", "image", tr("Mỗi trang thành một ảnh PNG hoặc JPEG"), **VIEW)
    c("convert.txt", tr("PDF sang văn bản"), "convert.to", "txt", args=("txt",), **VIEW)
    c("convert.html", tr("PDF sang HTML"), "convert.to", "p_embed", args=("html",), **VIEW)
    c("convert.from_image", tr("Ảnh sang PDF"), "convert.from_images", "v_topdf", **VIEW)
    c("convert.from_office", tr("Office sang PDF"), "convert.from_office", "pdf", status=P, note=OFFICE_NOTE, **VIEW)
    c("convert.ocr", tr("Nhận dạng chữ (OCR)"), "convert.ocr", "v_ocr", tr("Thêm lớp chữ tìm và chép được vào trang quét"), status=P,
      note=tr("Cần cài Tesseract OCR (miễn phí) trên máy; kết quả phụ thuộc chất lượng bản quét."))

    # ----------------------------------------------------- Bố cục trang
    cm.current_tab = TAB_TITLES["pages"]
    c("pages.insert", tr("Chèn trang"), None, "insert", tr("Chèn trang trống hoặc trang từ tệp khác"))
    c("pages.insert_blank", tr("Trang trống..."), "page.insert_blank", "new")
    c("pages.insert_file", tr("Từ tệp PDF..."), "page.insert_file", "importfile")
    c("pages.delete", tr("Xóa trang"), "page.delete", "delete")
    c("pages.extract", tr("Trích trang"), "page.extract", "v_extract", tr("Lưu các trang đã chọn thành PDF mới"), **VIEW)
    c("pages.split", tr("Tách tệp"), "page.split", "splitcols", tr("Tách PDF thành nhiều tệp"), **VIEW)
    c("pages.replace", tr("Thay trang"), "page.replace", "replace")
    c("pages.rotate", tr("Xoay trang"), None, "rotate")
    c("pages.rotate_right", tr("Xoay phải 90°"), "page.rotate", "redo", args=(90,))
    c("pages.rotate_left", tr("Xoay trái 90°"), "page.rotate", "undo", args=(-90,))
    c("pages.rotate_180", tr("Xoay 180°"), "page.rotate", "rotate", args=(180,))
    c("pages.rotate_all", tr("Xoay mọi trang 90°"), "page.rotate_all", "rotate")
    c("pages.crop", tr("Cắt trang"), "page.crop", "p_crop", tr("Cắt theo lề, hoặc bỏ phần đã cắt"))
    c("pages.resize", tr("Đổi khổ trang"), "page.resize", "pagesize")
    c("pages.reorder", tr("Sắp xếp trang"), "page.reorder", "p_reuse", tr("Đổi vị trí trang; cũng có thể kéo ảnh nhỏ ở bảng bên trái"))
    c("pages.up", tr("Lên trước"), "page.shift", "up", tr("Chuyển trang lên trước"), args=(-1,))
    c("pages.down", tr("Ra sau"), "page.shift", "down", tr("Chuyển trang ra sau"), args=(1,))
    c("pages.duplicate", tr("Nhân đôi"), "page.duplicate", "p_dupslide", tr("Nhân đôi trang"))
    c("pages.numbers", tr("Đánh số trang"), "page.numbers", "p_slidenum")
    c("pages.header", tr("Đầu và chân trang"), "page.header_footer", "p_headfoot")
    c("pages.watermark", tr("Hình mờ"), "page.watermark", "v_watermark")
    c("pages.background", tr("Nền trang"), "page.background", "p_back")
    c("pages.remove_layers", tr("Gỡ lớp đã thêm"), "page.remove_layers", "clear", tr("Gỡ số trang, đầu chân trang, hình mờ hoặc nền do MiniPDF thêm"))

    # --------------------------------------------------------- Nhận xét
    cm.current_tab = TAB_TITLES["review"]
    for key, text, ic in (("highlight", tr("Tô sáng"), "p_highlight"), ("underline", tr("Gạch chân"), "underline"), ("strikeout", tr("Gạch ngang"), "strike"), ("squiggly", tr("Gạch lượn sóng"), "v_squiggly")):
        c(f"review.{key}", text, "annot.markup", ic, tr("Chọn chữ rồi nhấn, hoặc nhấn rồi kéo qua chữ"), args=(key,), checkable=True)
    c("review.note", tr("Ghi chú##tool"), "view.tool", "comment", tr("Ghi chú dán"), args=("note",), checkable=True)
    c("review.text", tr("Chú thích chữ"), "view.tool", "textbox", args=("textnote",), checkable=True)
    c("review.shapes", tr("Hình vẽ"), None, "shapes", tr("Vẽ hình lên trang dưới dạng chú thích"))
    for key, text, ic in (("rect", tr("Hình chữ nhật"), "p_rect"), ("ellipse", tr("Hình elip"), "p_ellipse"), ("line", tr("Đường thẳng"), "p_line"), ("arrow", tr("Mũi tên"), "p_arrow"),
                          ("polygon", tr("Đa giác"), "v_polygon"), ("polyline", tr("Đường gấp khúc##polyline"), "v_polyline")):
        c(f"review.{key}", text, "view.tool", ic, args=(key,), checkable=True)
    c("review.stamp", tr("Con dấu"), None, "v_stamp")
    c("review.ink", tr("Vẽ tay"), "view.tool", "p_pen", args=("ink",), checkable=True)
    c("review.pane", tr("Bảng nhận xét"), "view.show_nav", "cshow", tr("Danh sách ghi chú và chú thích"), args=("comments",), **VIEW)
    c("review.props", tr("Thuộc tính"), "view.show_props", "options", tr("Màu, độ mờ, độ dày của chú thích"), args=("annot",), **VIEW)
    c("review.reply", tr("Trả lời"), "annot.reply", "creply")
    c("review.delete", tr("Xóa chú thích"), "annot.delete", "cdelete")
    c("review.prev", tr("Chú thích trước"), "annot.jump", "prev", args=(-1,), **VIEW)
    c("review.next", tr("Chú thích sau"), "annot.jump", "next", args=(1,), **VIEW)
    c("review.export", tr("Xuất nhận xét"), "annot.export", "txt", tr("Lưu danh sách nhận xét ra tệp văn bản"), **VIEW)
    c("review.flatten", tr("Gộp vào trang"), "annot.flatten", "merge", tr("Biến chú thích thành một phần của trang, không sửa riêng được nữa"))

    # --------------------------------------------------------- Biểu mẫu
    cm.current_tab = TAB_TITLES["forms"]
    c("forms.select", tr("Chọn trường"), "view.tool", "p_selobj", tr("Chọn, di chuyển và đổi cỡ trường"), args=("field",), checkable=True)
    for key, text, ic in (("text", tr("Ô nhập chữ"), "v_f_text"), ("check", tr("Hộp kiểm"), "check"), ("radio", tr("Nút chọn"), "v_f_radio"), ("combo", tr("Danh sách thả"), "v_f_combo"),
                          ("list", tr("Hộp danh sách"), "v_f_list"), ("button", tr("Nút bấm"), "v_f_button"), ("signature", tr("Ô chữ ký"), "v_sign")):
        c(f"forms.{key}", text, "form.new", ic, args=(key,), checkable=True)
    c("forms.properties", tr("Thuộc tính trường"), "form.properties", "options")
    c("forms.import", tr("Nhập dữ liệu"), "form.import_data", "importfile", tr("Điền biểu mẫu từ tệp JSON, CSV hoặc XFDF"))
    c("forms.export", tr("Xuất dữ liệu"), "form.export_data", "download", tr("Lưu dữ liệu biểu mẫu ra JSON, CSV hoặc XFDF"), **VIEW)
    c("forms.reset", tr("Xóa dữ liệu"), "form.reset", "clear", tr("Xóa nội dung đã điền"))
    c("forms.flatten", tr("Gộp vào trang"), "form.flatten", "merge", tr("Biến các trường thành nội dung trang"))
    c("forms.highlight", tr("Tô ô nhập"), "form.highlight", "p_highlight", tr("Tô nhạt các ô có thể điền"), checkable=True, **VIEW)

    # ----------------------------------------------------------- Bảo vệ
    cm.current_tab = TAB_TITLES["protect"]
    c("protect.encrypt", tr("Mã hóa"), "protect.encrypt", "lock", tr("Đặt mật khẩu và quyền, mã hóa AES-256"))
    c("protect.password", tr("Đặt mật khẩu"), "protect.password", "password", tr("Mật khẩu để mở tài liệu"))
    c("protect.remove", tr("Gỡ mật khẩu"), "protect.remove", "unlock")
    c("protect.permissions", tr("Quyền"), "protect.encrypt", "p_security", tr("Chọn những việc người khác được làm"))
    c("protect.no_print", tr("Cấm in"), "protect.restrict", "v_noprint", args=("print",), checkable=True)
    c("protect.no_edit", tr("Cấm sửa"), "protect.restrict", "p_restrict", args=("modify",), checkable=True)
    c("protect.sign", tr("Ký số"), "protect.sign", "v_sign", tr("Ký bằng chứng thư số .p12/.pfx"))
    c("protect.make_cert", tr("Tạo chứng thư"), "protect.make_certificate", "v_cert", tr("Tạo chứng thư tự ký; người nhận phải tự quyết định có tin hay không"), **VIEW)
    c("protect.verify", tr("Kiểm tra chữ ký"), "protect.verify", "p_ok", status=P, note=tr("Kiểm tra toàn vẹn và chuỗi chứng thư trên máy; chưa hỏi máy chủ thu hồi và dấu thời gian vì chạy ngoại tuyến."), **VIEW)
    c("protect.mark", tr("Đánh dấu xóa"), "view.tool", "v_redact", tr("Đánh dấu nội dung nhạy cảm cần xóa hẳn"), args=("redact",), checkable=True)
    c("protect.mark_find", tr("Tìm và đánh dấu"), "protect.mark_find", "find", tr("Đánh dấu mọi chỗ có từ, email, số điện thoại, số căn cước..."))
    c("protect.redact", tr("Áp dụng xóa"), "protect.apply", "v_redactgo", tr("Xóa hẳn nội dung đã đánh dấu khỏi tệp"))
    c("protect.clean", tr("Xóa thông tin ẩn"), "protect.clean", "clearfmt", tr("Xóa siêu dữ liệu, mã script, tệp đính kèm"))

    # ----------------------------------------------------------- Chia sẻ
    cm.current_tab = TAB_TITLES["share"]
    c("share.email", tr("Gửi email"), "file.email", "p_mail", status=P, note=tr("Mở thư mới trong phần mềm email và mở thư mục chứa tệp; bạn tự đính kèm và gửi.") + " " + SHARE_NOTE, **VIEW)
    c("share.path", tr("Chép đường dẫn"), "file.copy_path", "link", **VIEW)
    c("share.export", tr("Xuất tài liệu"), "file.save_copy", "download", tr("Lưu một bản sao, tệp đang mở giữ nguyên"), **VIEW)
    c("share.share", tr("Chia sẻ tệp"), "file.share", "p_url", status=P, note=tr("Chép tệp vào bộ nhớ tạm để dán vào Zalo, email hoặc thư mục.") + " " + SHARE_NOTE, **VIEW)
    c("share.compress", tr("Nén PDF"), "file.compress", "v_compress", tr("Lưu bản nhẹ hơn: giảm độ phân giải ảnh, bỏ dữ liệu thừa"), **VIEW)

    # -------------------------------------------------------------- Xem
    cm.current_tab = TAB_TITLES["view"]
    c("view.single", tr("Một trang"), "view.mode", "v_single", args=("single",), checkable=True, **VIEW)
    c("view.continuous", tr("Cuộn liên tục"), "view.mode", "v_cont", args=("continuous",), checkable=True, **VIEW)
    c("view.two", tr("Hai trang"), "view.mode", "v_two", args=("two",), checkable=True, **VIEW)
    c("view.two_cont", tr("Hai trang liên tục"), "view.mode", "v_twocont", args=("two_cont",), checkable=True, **VIEW)
    c("view.thumbs", tr("Ảnh nhỏ"), "view.show_nav", "p_grid", args=("thumbs",), **VIEW)
    c("view.bookmarks", tr("Dấu trang"), "view.show_nav", "p_flag", args=("bookmarks",), shortcut="Ctrl+Shift+B", **VIEW)
    c("view.attachments", tr("Tệp đính kèm"), "view.show_nav", "v_clip", args=("files",), **VIEW)
    c("view.full", tr("Toàn màn hình"), "view.full_screen", "fullscreen", shortcut="F11", checkable=True, **VIEW)
    c("view.rulers", tr("Thước"), "view.rulers", "ruler", checkable=True, **VIEW)
    c("view.nav", tr("Bảng điều hướng"), "view.navigation", "navpane", checkable=True, **VIEW)
    c("view.right_panel", tr("Bảng thuộc tính"), "view.right_panel", "p_selpane", checkable=True, **VIEW)
    c("view.collapse", tr("Thu gọn ribbon"), "view.collapse_ribbon", "up", checkable=True, **VIEW)
    c("view.theme", tr("Giao diện sáng/tối"), "view.toggle_theme", "sun", **VIEW)
    c("view.add_bookmark", tr("Thêm dấu trang"), "view.add_bookmark", "p_flag", tr("Đánh dấu vị trí đang xem"), shortcut="Ctrl+B")

    # --------------------------------------------------------- Tiện ích
    cm.current_tab = TAB_TITLES["plugins"]
    note = tr("Quản lý các phần mở rộng có sẵn của MiniPDF (OCR, LibreOffice, chữ ký số, AI). MiniOffice không tải hay chạy mã bên ngoài.")
    c("plugins.manager", tr("Quản lý tiện ích"), "file.plugins", "plugin", status=P, note=note, **VIEW)
    c("plugins.installed", tr("Đã cài đặt"), "file.plugins", "installed", status=P, note=note, **VIEW)
    c("plugins.toggle", tr("Bật / tắt"), None, "enable", status=P, note=note, **VIEW)
    c("plugins.settings", tr("Cài đặt tiện ích"), "file.settings", "settings", tr("Đường dẫn Tesseract, ngôn ngữ OCR, tên người nhận xét"), **VIEW)

    # -------------------------------------------------------- Công cụ AI
    cm.current_tab = TAB_TITLES["ai"]
    for key, text, ic, action in (("summarize", tr("Tóm tắt PDF"), "ai_sum", "summarize"), ("explain", tr("Giải thích chữ đang chọn"), "ai_explain", "explain"),
                                  ("extract", tr("Trích thông tin chính"), "ai_table", "extract_info"), ("translate", tr("Dịch"), "ai_translate", "translate"),
                                  ("ask", tr("Hỏi về PDF"), "ai", "ask_document")):
        c(f"ai.{key}", text, "file.ai", ic, args=(action,), status=P, note=AI_NOTE, **VIEW)
    c("ai.settings", tr("Cài đặt AI"), "file.ai_settings", "settings", tr("Bật/tắt AI, địa chỉ máy chủ, khóa API"), **VIEW)
