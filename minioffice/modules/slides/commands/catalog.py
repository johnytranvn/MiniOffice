"""Every command of MiniPresentation: label, controller method, icon, status and shortcut, tab by tab.

This is the one place that says what is Available, Prototype or Not Implemented; tooltips, the feature report
(tools/command_report.py --slides) and the tests read it from here.
"""
from __future__ import annotations

from typing import TYPE_CHECKING

from minioffice.i18n import tr
from minioffice.modules.slides.animation.effects import EFFECTS, EXITS
from minioffice.modules.slides.animation.transitions import TRANSITIONS
from minioffice.modules.slides.charts import KINDS
from minioffice.modules.slides.commands.command_manager import Status

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.commands.command_manager import SlideCommands

P, N = Status.PROTOTYPE, Status.NOT_IMPLEMENTED
VIEW = {"edit": False}       # works in view-only mode too
PLUGIN_NOTE = tr("MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài.")
AI_NOTE = tr("AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.")
THEME_NOTE = tr("Tính theo quy tắc có sẵn trên máy, không dùng AI.")

TAB_TITLES = {
    "file": tr("Tệp"), "home": tr("Trang đầu"), "insert": tr("Chèn"), "draw": tr("Vẽ"), "design": tr("Thiết kế"), "transitions": tr("Chuyển slide"), "animations": tr("Hoạt ảnh"),
    "show": tr("Trình chiếu##show"), "review": tr("Cộng tác"), "protect": tr("Bảo vệ"), "view": tr("Xem"), "plugins": tr("Tiện ích"), "ai": tr("Công cụ AI"),
    "shape": tr("Định dạng hình"), "picture": tr("Định dạng ảnh"), "table": tr("Bảng biểu"), "chart": tr("Biểu đồ"),
}


def register(cm: "SlideCommands") -> None:
    c = cm.put
    # -------------------------------------------------------------- Tệp
    cm.current_tab = TAB_TITLES["file"]
    c("file.new", tr("Mới"), "file.new", "new", tr("Bản trình chiếu mới"), hint="Ctrl+Alt+N", **VIEW)
    c("file.open", tr("Mở"), "file.open", "open", tr("Mở PPTX, PPT, ODP..."), hint="Ctrl+O", **VIEW)
    c("file.recent", tr("Gần đây"), None, "recent", tr("Tài liệu mở gần đây"), **VIEW)
    c("file.save", tr("Lưu"), "file.save", "save", hint="Ctrl+S", **VIEW)
    c("file.save_as", tr("Lưu thành"), "file.save_as", "saveas", hint="Ctrl+Shift+S", **VIEW)
    c("file.save_copy", tr("Lưu bản sao"), "file.save_copy", "copy", tr("Lưu một bản sao, tệp đang mở giữ nguyên"), **VIEW)
    c("file.print", tr("In"), "file.print", "print", hint="Ctrl+P", **VIEW)
    c("file.preview", tr("Xem trước khi in"), "file.preview", "preview", tr("Xem trước, in tờ phát, trang ghi chú và dàn ý"), **VIEW)
    c("file.pdf", tr("Xuất PDF"), "file.export_pdf", "pdf", tr("Xuất các slide ra PDF bằng bộ vẽ của MiniOffice"), **VIEW)
    c("file.images", tr("Xuất ảnh"), "file.export_images", "image", tr("Xuất slide ra PNG hoặc JPEG"), **VIEW)
    c("file.export", tr("Xuất bản trình chiếu"), None, "download", tr("Lưu một bản sao sang định dạng khác"), **VIEW)
    c("file.export_pptx", tr("PowerPoint (*.pptx)"), "file.export", "", args=("pptx",), **VIEW)
    c("file.export_odp", tr("OpenDocument (*.odp)"), "file.export", "", args=("odp",), status=P, note=tr("Cần LibreOffice trên máy; vài hiệu ứng và định dạng có thể đổi khi chuyển."), **VIEW)
    c("file.export_ppt", tr("PowerPoint 97-2003 (*.ppt)"), "file.export", "", args=("ppt",), status=P, note=tr("Cần LibreOffice trên máy; vài hiệu ứng và định dạng có thể đổi khi chuyển."), **VIEW)
    c("file.properties", tr("Thuộc tính"), "file.properties", "props", **VIEW)
    c("file.settings", tr("Cài đặt"), "file.settings", "settings", tr("Cài đặt MiniPresentation"), **VIEW)
    c("file.close", tr("Đóng"), "file.close", "close", hint="Ctrl+W", **VIEW)

    # -------------------------------------------------------- Trang đầu
    cm.current_tab = TAB_TITLES["home"]
    c("home.undo", tr("Hoàn tác"), "edit.undo", "undo", shortcut="Ctrl+Z")
    c("home.redo", tr("Làm lại"), "edit.redo", "redo", shortcut="Ctrl+Y")
    c("home.paste", tr("Dán"), "edit.paste", "paste", shortcut="Ctrl+V")
    c("home.paste_special", tr("Dán đặc biệt"), "edit.paste_special", "pastespecial", shortcut="Ctrl+Alt+V")
    c("home.cut", tr("Cắt"), "edit.cut", "cut", shortcut="Ctrl+X")
    c("home.copy", tr("Sao chép"), "edit.copy", "copy", shortcut="Ctrl+C", **VIEW)
    c("home.painter", tr("Sao chép định dạng"), "edit.painter", "painter", tr("Chép định dạng của đối tượng đang chọn sang đối tượng nhấp tiếp theo"), checkable=True, shortcut="Ctrl+Shift+C")
    c("home.new_slide", tr("Slide mới"), "slides.add", "p_newslide", shortcut="Ctrl+M")
    c("home.dup_slide", tr("Nhân bản slide"), "slides.duplicate", "p_dupslide")
    c("home.del_slide", tr("Xóa slide"), "slides.delete", "p_delslide")
    c("home.reset", tr("Đặt lại"), "slides.reset", "p_reset", tr("Đưa vị trí và định dạng của các ô giữ chỗ về như bố cục"))
    c("home.layout", tr("Bố cục"), None, "p_layout", tr("Bố cục của slide đang chọn"))
    c("home.section", tr("Phần"), None, "p_section", tr("Nhóm slide thành các phần"))
    c("home.section_add", tr("Thêm phần"), "slides.add_section", "p_section")
    c("home.section_rename", tr("Đổi tên phần"), "slides.rename_section", "p_rename")
    c("home.section_remove", tr("Xóa phần"), "slides.remove_section", "")
    c("home.section_remove_all", tr("Xóa mọi phần"), "slides.remove_sections", "")
    c("home.section_collapse", tr("Thu gọn mọi phần"), "slides.collapse_sections", "", **VIEW)
    c("home.section_expand", tr("Mở rộng mọi phần"), "slides.expand_sections", "", **VIEW)
    c("home.reuse", tr("Dùng lại slide"), "slides.reuse", "p_reuse", tr("Chèn slide từ một bản trình chiếu khác"))
    c("home.rename_slide", tr("Đổi tên slide"), "slides.rename", "p_rename")
    c("home.hide_slide", tr("Ẩn slide"), "slides.hide", "p_hideslide", tr("Bỏ qua slide này khi trình chiếu"), checkable=True)
    c("home.copy_slide", tr("Sao chép slide"), "slides.copy", "copy", **VIEW)
    c("home.cut_slide", tr("Cắt slide"), "slides.cut", "cut")
    c("home.paste_slide", tr("Dán slide"), "slides.paste", "paste")
    c("home.move_up", tr("Di chuyển lên"), "slides.move_up", "p_moveup")
    c("home.move_down", tr("Di chuyển xuống"), "slides.move_down", "p_movedown")
    c("home.move_first", tr("Lên đầu"), "slides.move_first", "")
    c("home.move_last", tr("Xuống cuối"), "slides.move_last", "")
    c("home.font_up", tr("Tăng cỡ chữ"), "txt.size_up", "fontup", shortcut="Ctrl+Shift+>")
    c("home.font_down", tr("Giảm cỡ chữ"), "txt.size_down", "fontdown", shortcut="Ctrl+Shift+<")
    c("home.bold", tr("Đậm"), "txt.bold", "bold", shortcut="Ctrl+B", checkable=True)
    c("home.italic", tr("Nghiêng"), "txt.italic", "italic", shortcut="Ctrl+I", checkable=True)
    c("home.underline", tr("Gạch chân"), "txt.underline", "underline", shortcut="Ctrl+U", checkable=True)
    c("home.strike", tr("Gạch ngang chữ"), "txt.strike", "strike", checkable=True)
    c("home.superscript", tr("Chỉ số trên"), "txt.superscript", "p_super", checkable=True)
    c("home.subscript", tr("Chỉ số dưới"), "txt.subscript", "p_sub", checkable=True)
    c("home.font_color", tr("Màu chữ"), "txt.color_last", "fontcolor")
    c("home.highlight", tr("Tô nền chữ"), "txt.highlight_last", "p_highlight")
    c("home.case", tr("Đổi kiểu chữ hoa"), None, "p_case")
    c("home.clear_format", tr("Xóa định dạng chữ"), "txt.clear", "clearfmt", shortcut="Ctrl+Space")
    for key, text, ic, sc in (("left", tr("Căn trái"), "left", "Ctrl+L"), ("center", tr("Căn giữa"), "center", "Ctrl+E"), ("right", tr("Căn phải"), "right", "Ctrl+R"),
                              ("justify", tr("Căn đều"), "justify", "Ctrl+J")):
        c(f"home.{key}", text, "txt.align", ic, args=(key,), shortcut=sc, checkable=True)
    c("home.bullets", tr("Gạch đầu dòng"), "txt.bullets", "p_bullets")
    c("home.numbering", tr("Đánh số"), "txt.numbering", "p_numbers")
    c("home.indent_less", tr("Giảm thụt lề"), "txt.indent_less", "indentless")
    c("home.indent_more", tr("Tăng thụt lề"), "txt.indent_more", "indentmore")
    c("home.line_spacing", tr("Giãn dòng"), None, "p_linespace")
    c("home.para_spacing", tr("Giãn đoạn"), None, "p_paraspace")
    c("home.paragraph", tr("Đoạn văn..."), "txt.paragraph_dialog", "p_paraspace")
    c("home.direction", tr("Hướng chữ"), None, "p_direction")
    c("home.anchor", tr("Căn dọc"), None, "p_anchor", tr("Vị trí chữ trong khung: trên, giữa, dưới"))
    c("home.shapes", tr("Hình khối"), None, "shapes")
    c("home.arrange", tr("Sắp xếp##arrange"), None, "p_arrange")
    c("home.front", tr("Đưa lên trên cùng"), "arrange.front", "p_front")
    c("home.back", tr("Đưa xuống dưới cùng"), "arrange.back", "p_back_o")
    c("home.forward", tr("Đưa lên một lớp"), "arrange.forward", "forward", shortcut="Ctrl+]")
    c("home.backward", tr("Đưa xuống một lớp"), "arrange.backward", "backward", shortcut="Ctrl+[")
    c("home.align", tr("Căn chỉnh"), None, "alignobj")
    for key, text in (("left", tr("Căn mép trái")), ("center", tr("Căn giữa theo chiều ngang")), ("right", tr("Căn mép phải")), ("top", tr("Căn mép trên")),
                      ("middle", tr("Căn giữa theo chiều dọc")), ("bottom", tr("Căn mép dưới"))):
        c(f"home.align_{key}", text, "arrange.align", "p_align_" + key[0], args=(key,))
    c("home.align_slide", tr("Căn theo slide"), "arrange.align_to_slide", "", tr("Bật: căn theo mép slide; tắt: căn các đối tượng với nhau"), checkable=True)
    c("home.dist_h", tr("Dàn đều ngang"), "arrange.distribute", "p_dist_h", args=("h",))
    c("home.dist_v", tr("Dàn đều dọc"), "arrange.distribute", "p_dist_v", args=("v",))
    c("home.same_w", tr("Cùng chiều rộng"), "arrange.same_size", "", args=("w",))
    c("home.same_h", tr("Cùng chiều cao"), "arrange.same_size", "", args=("h",))
    c("home.group", tr("Nhóm"), "arrange.group", "group", shortcut="Ctrl+G")
    c("home.ungroup", tr("Bỏ nhóm"), "arrange.ungroup", "ungroup", shortcut="Ctrl+Shift+G")
    c("home.rotate", tr("Xoay"), "arrange.rotate_dialog", "rotate")
    c("home.rotate_r", tr("Xoay phải 90°"), "arrange.rotate", "rotate", args=(90,))
    c("home.rotate_l", tr("Xoay trái 90°"), "arrange.rotate", "", args=(-90,))
    c("home.flip_h", tr("Lật ngang"), "arrange.flip", "p_flip_h", args=("h",))
    c("home.flip_v", tr("Lật dọc"), "arrange.flip", "p_flip_v", args=("v",))
    c("home.fill", tr("Màu nền hình"), "fmt.fill_last", "fillcolor")
    c("home.outline", tr("Đường viền##outline"), "fmt.line_last", "p_strokecolor")
    c("home.effects", tr("Hiệu ứng hình"), None, "p_effects")
    c("home.quick_style", tr("Kiểu nhanh"), None, "cellstyle")
    c("home.find", tr("Tìm"), "edit.find", "find", shortcut="Ctrl+F", **VIEW)
    c("home.replace", tr("Thay thế"), "edit.replace", "replace", shortcut="Ctrl+H")
    c("home.select_all", tr("Chọn tất cả"), "edit.select_all", "selectall", shortcut="Ctrl+A", **VIEW)
    c("home.select_objects", tr("Chọn đối tượng"), "edit.select_objects", "p_selobj", tr("Về con trỏ chọn; kéo khung quanh các đối tượng để chọn"), **VIEW)
    c("home.sel_pane", tr("Bảng chọn"), "arrange.selection_pane", "p_selpane", tr("Danh sách đối tượng trên slide: chọn, ẩn, đổi tên, đổi thứ tự"), checkable=True, shortcut="Alt+F10", **VIEW)
    c("home.delete", tr("Xóa"), "edit.delete", "trash", hint="Del")
    c("home.duplicate", tr("Nhân đôi"), "edit.duplicate", "copy", shortcut="Ctrl+D")

    # -------------------------------------------------------------- Chèn
    cm.current_tab = TAB_TITLES["insert"]
    c("insert.slide_number", tr("Số slide"), "insert.slide_number", "p_slidenum", tr("Chèn số slide"))
    c("insert.header_footer", tr("Đầu trang và chân trang"), "insert.header_footer", "p_headfoot", tr("Ngày, số slide và chân trang trên các slide"))
    c("insert.table", tr("Bảng"), "table.insert_dialog", "table", tr("Chèn bảng"))
    c("insert.draw_table", tr("Vẽ bảng"), "table.draw", "p_drawtable", tr("Kéo một khung trên slide; số hàng và cột theo kích thước khung"), checkable=False)
    c("insert.table_props", tr("Thuộc tính bảng"), "table.properties", "props", **VIEW)
    c("insert.image", tr("Hình ảnh"), "insert.image", "image", tr("Hình ảnh từ tệp"))
    c("insert.image_url", tr("Ảnh từ địa chỉ web"), "insert.image_url", "p_url", tr("Tải ảnh từ một địa chỉ https"))
    c("insert.image_replace", tr("Thay ảnh"), "picture.replace", "p_replaceimg")
    c("insert.image_crop", tr("Cắt ảnh"), "picture.crop", "p_crop", tr("Kéo khung để cắt, Enter để xong, Esc để bỏ"), checkable=True)
    c("insert.image_props", tr("Thuộc tính ảnh"), "picture.properties", "props", **VIEW)
    c("insert.shapes", tr("Hình khối"), None, "shapes")
    c("insert.icons", tr("Biểu tượng"), "insert.icon", "icons", tr("Biểu tượng vẽ bằng nét, đổi màu được"))
    c("insert.smartart", tr("SmartArt"), "insert.smartart", "p_smartart", tr("Sơ đồ có sẵn: quy trình, chu trình, tổ chức..."), status=P,
      note=tr("Sơ đồ được chèn thành nhóm hình gốc: sửa được từng hình và mở đúng trong PowerPoint, nhưng PowerPoint không coi đó là đối tượng SmartArt."))
    c("insert.smartart_edit", tr("Sửa sơ đồ"), "insert.edit_smartart", "p_rename", tr("Sửa nội dung sơ đồ đã chèn"))
    c("insert.diagram", tr("Sơ đồ"), None, "structure", tr("Chèn nhanh sơ đồ theo nhóm"), status=P,
      note=tr("Sơ đồ được chèn thành nhóm hình gốc: sửa được từng hình và mở đúng trong PowerPoint, nhưng PowerPoint không coi đó là đối tượng SmartArt."))
    for key in ("column", "bar", "line", "pie", "doughnut", "area", "scatter", "combo"):
        name, _t, ic = KINDS[key]
        c(f"insert.chart_{key}", tr("Biểu đồ {name}", name=name[:1].lower() + name[1:]), "chart.insert", ic, args=(key,))
    c("insert.textbox", tr("Hộp văn bản"), "insert.textbox", "textbox")
    c("insert.wordart", tr("Chữ nghệ thuật##wordart"), "insert.wordart", "p_wordart")
    c("insert.link", tr("Liên kết"), "insert.link", "link", tr("Liên kết tới trang web, thư hoặc một slide"), shortcut="Ctrl+K")
    c("insert.unlink", tr("Bỏ liên kết"), "insert.set_link", "", args=("",), tip=tr("Bỏ liên kết khỏi chữ hoặc đối tượng đang chọn"))
    c("insert.equation", tr("Phương trình"), "insert.equation", "equation", status=P,
      note=tr("Phương trình được chèn thành ảnh nét cao; nhấp đúp để sửa lại trong MiniOffice. PowerPoint thấy nó là ảnh, không phải phương trình."))
    c("insert.symbol", tr("Ký hiệu"), "insert.symbol", "symbol")
    c("insert.date", tr("Ngày giờ"), "insert.date", "p_date")
    c("insert.audio", tr("Âm thanh"), "insert.audio", "p_sound", tr("Nhúng MP3, WAV, M4A, OGG..."))
    c("insert.video", tr("Video"), "insert.video", "p_film", tr("Nhúng MP4, MOV, AVI, WMV..."))
    c("insert.screen_record", tr("Ghi màn hình"), None, "p_record", status=N, note=tr("Chưa có bộ ghi màn hình. Hãy ghi bằng công cụ của Windows (Win+G) rồi dùng Chèn > Video."))
    c("insert.voice_record", tr("Ghi âm"), None, "p_mic", status=N, note=tr("Chưa có bộ ghi âm. Hãy ghi bằng ứng dụng ghi âm của Windows rồi dùng Chèn > Âm thanh."))
    c("insert.object", tr("Đối tượng nhúng"), "insert.embed", "p_embed", tr("Nhúng tệp Word, Excel hoặc PowerPoint"), status=P,
      note=tr("Tệp được nhúng và mở được bằng nhấp đúp trong PowerPoint. MiniPresentation chỉ hiện biểu tượng, chưa mở tệp nhúng."))
    c("insert.comment", tr("Bình luận"), "review.add", "comment", shortcut="Ctrl+Alt+M")

    # ---------------------------------------------------------------- Vẽ
    cm.current_tab = TAB_TITLES["draw"]
    c("draw.select", tr("Chọn"), "draw.select", "p_cursor", tr("Con trỏ chọn đối tượng"), checkable=True)
    for key, text, ic in (("pen", tr("Bút mực"), "p_pen"), ("pencil", tr("Bút chì"), "p_pencil"), ("highlighter", tr("Bút dạ quang"), "p_marker")):
        c(f"draw.{key}", text, "draw.use", ic, args=(key,), checkable=True)
    c("draw.eraser", tr("Tẩy"), "draw.eraser", "p_eraser", tr("Tẩy từng nét vẽ tay"), checkable=True)
    for key, text, ic, shape in (("line", tr("Đường thẳng"), "p_line", "line"), ("arrow", tr("Mũi tên"), "p_arrow", "arrow_line"), ("rect", tr("Hình chữ nhật"), "p_rect", "rect"),
                                 ("round", tr("Chữ nhật bo góc"), "p_round", "rounded"), ("ellipse", tr("Hình elip"), "p_ellipse", "ellipse"), ("triangle", tr("Tam giác"), "p_triangle", "triangle")):
        c(f"draw.{key}", text, "draw.shape", ic, args=(shape,), checkable=True)
    c("draw.freeform", tr("Vẽ tự do"), "draw.use", "p_freeform", tr("Vẽ một nét tự do bằng bút"), args=("pen",))
    c("draw.textbox", tr("Hộp văn bản"), "draw.shape", "textbox", args=("textbox",), checkable=True)
    c("draw.color", tr("Màu nét"), None, "p_strokecolor", tr("Màu của bút, hoặc đường viền của đối tượng đang chọn"))
    c("draw.fill", tr("Màu tô"), "fmt.fill_last", "fillcolor", tr("Màu nền của hình đang chọn"))
    c("draw.width", tr("Độ dày nét"), None, "p_width")
    c("draw.dash", tr("Kiểu nét"), None, "p_dash")
    c("draw.alpha", tr("Độ trong suốt"), None, "p_alpha")
    c("draw.effects", tr("Hiệu ứng hình"), None, "p_effects")
    c("draw.clear", tr("Xóa mọi nét vẽ"), "draw.clear", "trash", tr("Xóa mọi nét vẽ tay trên slide này"))

    # ----------------------------------------------------------- Thiết kế
    cm.current_tab = TAB_TITLES["design"]
    c("design.themes", tr("Chủ đề"), None, "p_theme", tr("Bộ chủ đề có sẵn"))
    c("design.create", tr("Tạo chủ đề"), "design.create_theme", "p_themenew", tr("Tự chọn 12 màu và phông chữ"))
    c("design.save", tr("Lưu chủ đề"), "design.save_theme", "p_themesave", tr("Lưu màu, phông và hiệu ứng ra tệp .thmx"), **VIEW)
    c("design.import", tr("Nhập chủ đề"), "design.import_theme", "p_themeopen", tr("Lấy màu và phông từ tệp .thmx, .pptx, .potx"), status=P,
      note=tr("Lấy màu và phông chữ của chủ đề; chưa lấy hình trang trí và bố cục của tệp đó."))
    c("design.colors", tr("Màu##colors"), None, "p_colors", tr("Đổi bộ màu của chủ đề"))
    c("design.fonts", tr("Phông"), None, "p_fonts", tr("Đổi bộ phông của chủ đề"))
    c("design.effects", tr("Hiệu ứng"), None, "p_effects", tr("Bóng và phát sáng mặc định của hình"))
    c("design.backgrounds", tr("Kiểu nền"), None, "p_back")
    c("design.size43", tr("4:3"), "design.size", "p_size43", tr("Khổ slide 4:3"), args=("4x3",))
    c("design.size169", tr("16:9"), "design.size", "p_size169", tr("Khổ slide 16:9"), args=("16x9",))
    c("design.size_custom", tr("Khổ tùy chỉnh"), "design.custom_size", "p_sizecustom")
    c("design.portrait", tr("Dọc"), "design.orientation", "p_portrait", tr("Slide khổ dọc"), args=(True,))
    c("design.landscape", tr("Ngang"), "design.orientation", "p_landscape", tr("Slide khổ ngang"), args=(False,))
    c("design.format_back", tr("Định dạng nền"), "design.format_background", "fillcolor", tr("Màu, chuyển màu, ảnh, hoa văn và độ trong suốt của nền"), **VIEW)
    c("design.back_all", tr("Áp nền cho mọi slide"), "design.back_to_all", "p_applyall")
    c("design.suggest", tr("Gợi ý bố cục"), "design.suggest_layout", "p_magic", tr("Các cách sắp xếp cho nội dung hiện có"), status=P, note=THEME_NOTE)
    c("design.arrange", tr("Sắp xếp nội dung"), "design.tidy", "p_grid", tr("Dàn đều các khối nội dung dưới tiêu đề"))
    c("design.recommend", tr("Gợi ý chủ đề"), "design.recommend", "p_star", tr("Chủ đề hợp với từ ngữ trong bài"), status=P, note=THEME_NOTE)

    # ------------------------------------------------------ Chuyển slide
    cm.current_tab = TAB_TITLES["transitions"]
    for key, (name, _o, _d) in TRANSITIONS.items():
        c(f"trans.{key}", name, "trans.apply", "p_t_" + key, args=(key,), checkable=True)
    c("trans.options", tr("Tùy chọn hiệu ứng"), None, "p_effects", tr("Hướng hoặc kiểu của hiệu ứng"))
    c("trans.sound", tr("Âm thanh"), None, "p_sound", tr("Âm thanh khi chuyển tới slide này"))
    c("trans.on_click", tr("Khi nhấp chuột"), "trans.on_click", "p_cursor", checkable=True)
    c("trans.all", tr("Áp dụng cho tất cả"), "trans.to_all", "p_applyall")
    c("trans.preview", tr("Xem trước"), "trans.preview", "p_play", **VIEW)

    # ---------------------------------------------------------- Hoạt ảnh
    cm.current_tab = TAB_TITLES["animations"]
    c("anim.none", tr("Không có"), "anim.remove", "p_a_none", tr("Xóa hoạt ảnh của đối tượng đang chọn"))
    for key, (name, cls, _o, _d, _i) in EFFECTS.items():
        if cls != "path":
            c(f"anim.{key}", name, "anim.apply", "p_a", args=(key,), checkable=True)
    c("anim.path", tr("Đường chuyển động"), None, "p_path")
    c("anim.path_draw", tr("Tự vẽ đường..."), "anim.custom_path", "p_freeform")
    c("anim.add", tr("Thêm hoạt ảnh"), None, "p_addanim", tr("Thêm một hiệu ứng nữa cho đối tượng, kể cả hiệu ứng thoát"))
    for key in EXITS:
        c(f"anim.exit_{key}", tr("Thoát: {name}", name=EFFECTS[key][0]), "anim.add", "", args=(key, True))
    c("anim.options", tr("Tùy chọn hiệu ứng"), None, "p_effects")
    c("anim.paragraphs", tr("Theo từng đoạn"), "anim.by_paragraph", "p_bullets", tr("Cho chữ xuất hiện lần lượt từng đoạn"))
    c("anim.pane", tr("Bảng hoạt ảnh"), "anim.pane", "p_animpane", checkable=True, **VIEW)
    c("anim.painter", tr("Sao chép hoạt ảnh"), "anim.painter", "painter")
    c("anim.remove", tr("Xóa hoạt ảnh"), "anim.remove", "trash")
    c("anim.trigger", tr("Kích hoạt"), None, "p_trigger", tr("Chạy hiệu ứng khi nhấp vào một đối tượng khác"))
    c("anim.earlier", tr("Chạy sớm hơn"), "anim.move", "up", args=(-1,))
    c("anim.later", tr("Chạy muộn hơn"), "anim.move", "down", args=(1,))
    c("anim.preview", tr("Xem trước"), "anim.preview", "p_play", **VIEW)

    # -------------------------------------------------------- Trình chiếu
    cm.current_tab = TAB_TITLES["show"]
    c("show.start", tr("Từ đầu"), "show.from_start", "p_fromstart", shortcut="F5", **VIEW)
    c("show.current", tr("Từ slide hiện tại"), "show.from_current", "p_fromhere", shortcut="Shift+F5", **VIEW)
    c("show.custom", tr("Trình chiếu tùy chỉnh"), "show.custom_shows", "p_customshow", tr("Chọn một nhóm slide để trình chiếu"), **VIEW)
    c("show.setup", tr("Thiết lập"), "show.setup", "settings", tr("Lặp lại, chạy trong cửa sổ, chọn slide"), **VIEW)
    c("show.presenter", tr("Chế độ diễn giả"), "show.presenter_view", "p_presenter", tr("Mở kèm màn hình riêng có ghi chú, đồng hồ và slide tiếp theo"), checkable=True, **VIEW)
    c("show.rehearse", tr("Diễn tập"), "show.rehearse", "p_rehearse", tr("Đo thời gian từng slide, có thể dùng để tự chuyển slide"))
    c("show.record", tr("Ghi bài trình bày"), None, "p_record", status=N, note=tr("Chưa ghi được giọng nói và hình ảnh. Diễn tập đã lưu được thời gian của từng slide."))
    c("show.timings", tr("Dùng thời gian đã đặt"), "show.timings", "p_duration", checkable=True)
    c("show.loop", tr("Lặp lại đến khi nhấn Esc"), "show.loop", "p_loop", checkable=True)
    c("show.hide_slide", tr("Ẩn slide"), "slides.hide", "p_hideslide", tr("Bỏ qua slide này khi trình chiếu"), checkable=True)
    c("show.pause", tr("Tạm dừng"), "show.pause", "p_pause", hint="S", **VIEW)
    c("show.resume", tr("Tiếp tục"), "show.resume", "p_play", **VIEW)
    c("show.previous", tr("Trước"), "show.previous", "p_prev", **VIEW)
    c("show.next", tr("Tiếp"), "show.next", "p_next", **VIEW)
    c("show.end", tr("Kết thúc"), "show.end", "p_stop", hint="Esc", **VIEW)
    c("show.black", tr("Màn hình đen"), "show.black", "p_black", hint="B", **VIEW)
    c("show.white", tr("Màn hình trắng"), "show.white", "p_white", hint="W", **VIEW)
    c("show.goto", tr("Đi tới slide"), "show.go_to", "p_goto", **VIEW)
    c("show.all", tr("Tất cả slide"), "show.all_slides", "p_grid", **VIEW)
    c("show.notes", tr("Hiện ghi chú"), "view.notes", "p_notes", checkable=True, **VIEW)
    for key, text, ic, k in (("laser", tr("Con trỏ laser"), "p_laser", "Ctrl+L"), ("pen", tr("Bút"), "p_pen", "Ctrl+P"), ("highlighter", tr("Bút dạ quang"), "p_marker", "Ctrl+I")):
        c(f"show.{key}", text, "show.tool", ic, args=(key,), hint=k, **VIEW)

    # ------------------------------------------------------------ Cộng tác
    cm.current_tab = TAB_TITLES["review"]
    c("review.add", tr("Thêm bình luận"), "review.add", "cadd")
    c("review.edit", tr("Sửa bình luận"), "review.edit", "cedit")
    c("review.delete", tr("Xóa bình luận"), "review.delete", "cdelete")
    c("review.reply", tr("Trả lời"), "review.reply", "creply")
    c("review.show", tr("Hiện bình luận"), "review.show_all", "cshow", **VIEW)
    c("review.hide", tr("Ẩn bình luận"), "review.hide_all", "chide", **VIEW)
    c("review.previous", tr("Bình luận trước"), "review.previous", "prev", **VIEW)
    c("review.next", tr("Bình luận sau"), "review.next", "next", **VIEW)
    c("review.pane", tr("Bảng bình luận"), "review.pane", "comment", checkable=True, **VIEW)
    c("review.track", tr("Theo dõi thay đổi"), "review.track", "track", checkable=True, status=P,
      note=tr("Ghi lại danh sách thao tác trong phiên làm việc này. Chưa lưu vào tệp và chưa chấp nhận/từ chối từng thay đổi; dùng Hoàn tác để quay lại."))
    c("review.changes", tr("Danh sách thay đổi"), "review.change_list", "history", status=P,
      note=tr("Ghi lại danh sách thao tác trong phiên làm việc này. Chưa lưu vào tệp và chưa chấp nhận/từ chối từng thay đổi; dùng Hoàn tác để quay lại."), **VIEW)
    c("review.versions", tr("Lịch sử phiên bản"), "review.versions", "recent", tr("Các bản sao lưu MiniOffice giữ mỗi lần lưu đè"), **VIEW)
    c("review.compare", tr("So sánh"), "review.compare", "compare", tr("So sánh với một bản trình chiếu khác"), **VIEW)
    c("review.coauthor", tr("Cùng chỉnh sửa trực tuyến"), None, "ranges", status=N, edit=False, note=tr("MiniOffice chạy hoàn toàn trên máy của bạn và không có máy chủ, nên không có cộng tác trực tuyến."))

    # -------------------------------------------------------------- Bảo vệ
    cm.current_tab = TAB_TITLES["protect"]
    c("protect.read_only", tr("Chỉ đọc"), "protect.read_only", "lock", tr("Khóa chỉnh sửa trong phiên làm việc này"), checkable=True, **VIEW)
    c("protect.final", tr("Đánh dấu bản cuối"), "protect.final", "p_final", tr("Lần mở sau, MiniPresentation mở ở chế độ chỉ đọc"), checkable=True, status=P, edit=False,
      note=tr("Dấu này được lưu trong tệp và MiniPresentation tôn trọng nó; PowerPoint có thể không hiện thanh cảnh báo."))
    c("protect.protect", tr("Bảo vệ bản trình chiếu"), "protect.protect", "protectbook", tr("Đặt mật khẩu để chỉnh sửa; ai cũng xem được"))
    c("protect.unprotect", tr("Bỏ bảo vệ"), "protect.unprotect", "unlock", **VIEW)
    c("protect.password", tr("Mật khẩu mở tệp"), None, "password", status=N, note=tr("Mã hóa tệp PPTX bằng mật khẩu chưa được làm. Mật khẩu chỉnh sửa ở nút Bảo vệ bản trình chiếu không mã hóa nội dung."))
    c("protect.restrict", tr("Hạn chế chỉnh sửa"), "protect.restrict", "p_restrict", tr("Khóa vị trí và kích thước của mọi đối tượng; chữ vẫn sửa được"), checkable=True)
    c("protect.lock", tr("Khóa đối tượng"), "protect.lock", "lock", args=(True,))
    c("protect.unlock", tr("Mở khóa đối tượng"), "protect.lock", "unlock", args=(False,))
    c("protect.security", tr("Kiểm tra tài liệu"), "protect.security", "p_security", tr("Mật khẩu, tác giả, bình luận, ghi chú, slide ẩn, liên kết ra ngoài"), **VIEW)

    # ----------------------------------------------------------------- Xem
    cm.current_tab = TAB_TITLES["view"]
    c("view.normal", tr("Thường"), "view.normal", "p_v_normal", checkable=True, **VIEW)
    c("view.sorter", tr("Sắp xếp slide"), "view.sorter", "p_grid", tr("Mọi slide trên một màn hình, kéo để đổi thứ tự"), checkable=True, **VIEW)
    c("view.notes_page", tr("Trang ghi chú"), "view.notes_page", "p_v_notes", checkable=True, **VIEW)
    c("view.reading", tr("Xem đọc"), "view.reading", "p_v_reading", tr("Trình chiếu ngay trong cửa sổ"), checkable=True, **VIEW)
    c("view.show", tr("Trình chiếu##show"), "show.from_current", "p_fromstart", **VIEW)
    c("view.ruler", tr("Thước kẻ"), "view.ruler", "ruler", checkable=True, **VIEW)
    c("view.grid", tr("Đường lưới"), "view.grid", "grid", checkable=True, shortcut="Shift+F9", **VIEW)
    c("view.guides", tr("Đường gióng"), "view.guides", "p_guides", checkable=True, shortcut="Alt+F9", **VIEW)
    c("view.snap_grid", tr("Bám theo lưới"), "view.snap_grid", "p_snap", checkable=True, **VIEW)
    c("view.smart", tr("Đường gióng thông minh"), "view.smart_guides", "", tr("Bám theo mép và tâm của đối tượng khác khi kéo"), checkable=True, **VIEW)
    c("view.guide_v", tr("Thêm đường gióng dọc"), "view.add_guide", "", args=("v",), **VIEW)
    c("view.guide_h", tr("Thêm đường gióng ngang"), "view.add_guide", "", args=("h",), **VIEW)
    c("view.guide_clear", tr("Xóa mọi đường gióng"), "view.clear_guides", "", **VIEW)
    c("view.grid_size", tr("Khoảng cách lưới..."), "view.grid_size", "", **VIEW)
    c("view.nav", tr("Ngăn slide"), "view.navigation", "navpane", checkable=True, **VIEW)
    c("view.notes", tr("Ghi chú"), "view.notes", "p_notes", tr("Ngăn ghi chú dưới slide"), checkable=True, **VIEW)
    c("view.right_panel", tr("Bảng thuộc tính"), "view.right_panel", "options", checkable=True, **VIEW)
    c("view.zoom", tr("Thu phóng"), "view.zoom_dialog", "zoom", **VIEW)
    c("view.zoom100", tr("100%"), "view.zoom_100", "zoom100", **VIEW)
    c("view.fit", tr("Vừa cửa sổ"), "view.fit", "p_fit", shortcut="Ctrl+0", **VIEW)
    c("view.zoom_in", tr("Phóng to"), "view.zoom_in", "zoomin", shortcut="Ctrl+=", **VIEW)
    c("view.zoom_out", tr("Thu nhỏ"), "view.zoom_out", "zoomout", shortcut="Ctrl+-", **VIEW)
    c("view.zoom_sel", tr("Vừa vùng chọn"), "view.zoom_selection", "zoomsel", **VIEW)
    for key, text, ic in (("color", tr("Màu##colors"), "p_color"), ("gray", tr("Thang độ xám"), "p_gray"), ("bw", tr("Đen trắng"), "p_bw")):
        c(f"view.{key}", text, "view.color_mode", ic, args=(key,), **VIEW)
    c("view.new_window", tr("Cửa sổ mới"), "view.new_window", "newwindow", status=P, note=tr("Mở cửa sổ thứ hai chỉ để xem cùng bản trình chiếu, cập nhật theo khi bạn sửa ở cửa sổ chính."), **VIEW)
    c("view.arrange_all", tr("Sắp xếp cửa sổ"), "view.arrange_all", "p_arrangewin", tr("Đặt cửa sổ chính và cửa sổ xem cạnh nhau"), **VIEW)
    c("view.switch", tr("Chuyển cửa sổ"), None, "switch", **VIEW)
    c("view.full", tr("Toàn màn hình"), "view.full_screen", "fullscreen", shortcut="F11", checkable=True, **VIEW)
    c("view.theme", tr("Sáng / Tối"), "view.toggle_theme", "sun", hint="Ctrl+Shift+T", **VIEW)
    c("view.collapse", tr("Thu gọn ribbon"), "view.collapse_ribbon", "up", shortcut="Ctrl+F1", checkable=True, **VIEW)

    # ------------------------------------------------- thẻ theo ngữ cảnh
    cm.current_tab = TAB_TITLES["shape"]
    c("shape.fill", tr("Màu nền hình"), "fmt.fill_last", "fillcolor")
    c("shape.outline", tr("Đường viền##outline"), "fmt.line_last", "p_strokecolor")
    c("shape.effects", tr("Hiệu ứng hình"), None, "p_effects")
    c("shape.styles", tr("Kiểu nhanh"), None, "cellstyle")
    c("shape.change", tr("Đổi hình"), None, "shapes")
    c("shape.wordart", tr("Kiểu chữ nghệ thuật"), None, "p_wordart")
    c("shape.default", tr("Đặt làm kiểu mặc định"), "fmt.default_style", "check", tr("Hình vẽ sau này trong phiên dùng kiểu của hình đang chọn"))
    c("shape.clear", tr("Bỏ định dạng hình"), "fmt.clear", "clearfmt")
    c("shape.pane", tr("Định dạng đối tượng"), "view.format_object", "options", **VIEW)
    cm.current_tab = TAB_TITLES["picture"]
    c("pic.light", tr("Hiệu chỉnh"), None, "sun", tr("Độ sáng và tương phản"))
    c("pic.recolor", tr("Đổi màu ảnh"), None, "p_colors")
    c("pic.alpha", tr("Độ trong suốt"), None, "p_alpha")
    c("pic.crop_ratio", tr("Cắt theo tỷ lệ"), None, "p_crop")
    c("pic.crop_shape", tr("Cắt theo hình"), None, "shapes")
    c("pic.reset", tr("Đặt lại ảnh"), "picture.reset", "p_reset")
    c("pic.original", tr("Kích thước gốc"), "picture.original_size", "p_fit")
    c("pic.save", tr("Lưu ảnh thành tệp"), "picture.save_as", "download", **VIEW)
    c("pic.alt", tr("Văn bản thay thế"), "picture.alt_text", "comment", tr("Mô tả ảnh cho người dùng trình đọc màn hình"))
    cm.current_tab = TAB_TITLES["table"]
    c("table.styles", tr("Kiểu bảng"), None, "tablestyle")
    for key, text, opt in (("first_row", tr("Hàng tiêu đề"), "firstRow"), ("last_row", tr("Hàng tổng"), "lastRow"), ("band_rows", tr("Hàng xen kẽ"), "bandRow"), ("first_col", tr("Cột đầu"), "firstCol"),
                           ("last_col", tr("Cột cuối"), "lastCol"), ("band_cols", tr("Cột xen kẽ"), "bandCol")):
        c(f"table.{key}", text, "table.option", "", args=(opt,), checkable=True)
    c("table.fill", tr("Tô nền ô"), "fmt.fill_last", "fillcolor")
    c("table.borders", tr("Viền ô"), None, "border_all")
    for key, text, ic in (("row_above", tr("Chèn hàng trên"), "insert"), ("row_below", tr("Chèn hàng dưới"), "insert"), ("col_left", tr("Chèn cột trái"), "insert"), ("col_right", tr("Chèn cột phải"), "insert"),
                          ("delete_rows", tr("Xóa hàng"), "delete"), ("delete_cols", tr("Xóa cột"), "delete"), ("delete_table", tr("Xóa bảng"), "trash"), ("clear_cells", tr("Xóa nội dung ô"), "clear"),
                          ("merge", tr("Gộp ô"), "merge"), ("split", tr("Tách ô"), "table"), ("even_rows", tr("Đều chiều cao hàng"), "rowheight"), ("even_cols", tr("Đều chiều rộng cột"), "colwidth")):
        c(f"table.{key}", text, f"table.{key}", ic)
    c("table.select", tr("Chọn"), None, "selectall", **VIEW)
    cm.current_tab = TAB_TITLES["chart"]
    c("chart.data", tr("Sửa dữ liệu"), "chart.edit_data", "table")
    c("chart.type", tr("Đổi loại"), None, "c_column")
    c("chart.colors", tr("Đổi màu"), None, "p_colors")
    c("chart.style", tr("Kiểu biểu đồ"), None, "chartdesign")
    c("chart.elements", tr("Thành phần"), None, "chartformat", tr("Tiêu đề, chú giải, nhãn, đường lưới"))

    # ----------------------------------------------------------- Tiện ích
    cm.current_tab = TAB_TITLES["plugins"]
    c("plugins.manager", tr("Quản lý tiện ích"), "file.plugin_manager", "plugin", status=P, edit=False, note=tr("Mở được danh sách (hiện trống); chưa cài được tiện ích.") + " " + PLUGIN_NOTE)
    c("plugins.installed", tr("Đã cài đặt"), "file.plugin_manager", "installed", status=P, edit=False, note=tr("Danh sách tiện ích đã cài (hiện trống).") + " " + PLUGIN_NOTE)
    for key, text, ic in (("get", tr("Tải tiện ích"), "store"), ("enable", tr("Bật tiện ích"), "enable"), ("disable", tr("Tắt tiện ích"), "disable"), ("remove", tr("Gỡ tiện ích"), "trash"),
                          ("settings", tr("Cài đặt tiện ích"), "settings")):
        c(f"plugins.{key}", text, None, ic, status=N, note=PLUGIN_NOTE, edit=False)

    # --------------------------------------------------------- Công cụ AI
    cm.current_tab = TAB_TITLES["ai"]
    for key, text, ic, action in (
            ("presentation", tr("Tạo bản trình chiếu"), "ai", "slides"), ("slide", tr("Tạo slide"), "p_ai_slide", "make_slide"), ("rewrite", tr("Viết lại"), "p_rename", "rewrite_slide"),
            ("summarize", tr("Tóm tắt"), "ai_sum", "summarize_slides"), ("translate", tr("Dịch slide"), "ai_translate", "translate_slides"), ("layout", tr("Gợi ý bố cục"), "p_layout", "suggest_layout"),
            ("image", tr("Gợi ý hình ảnh"), "p_ai_image", "suggest_images"), ("notes", tr("Tạo ghi chú"), "p_ai_notes", "speaker_notes"), ("outline", tr("Tạo dàn ý"), "p_ai_outline", "slide_outline"),
            ("improve", tr("Cải thiện thiết kế"), "p_magic", "improve_design"), ("chart", tr("Tạo biểu đồ"), "ai_chart", "slide_chart")):
        c(f"ai.{key}", text, "file.ai", ic, args=(action,), status=P, note=AI_NOTE)
    c("ai.settings", tr("Cài đặt AI"), "file.ai_settings", "settings", tr("Bật/tắt AI, địa chỉ máy chủ, khóa API"), **VIEW)
