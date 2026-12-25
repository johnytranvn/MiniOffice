"""Every command of MiniSpreadsheet: label, controller method, icon, status and shortcut, tab by tab.

This is the one place that says what is Available, Prototype or Not Implemented; tooltips, the feature report
(tools/command_report.py) and the tests read it from here.
"""
from __future__ import annotations

from typing import TYPE_CHECKING

from minioffice.i18n import tr
from minioffice.modules.sheet.commands.command_manager import Status

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.commands.command_manager import SheetCommands

P, N = Status.PROTOTYPE, Status.NOT_IMPLEMENTED
VIEW = {"edit": False}       # works in view-only mode too
PLUGIN_NOTE = tr("MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài.")
AI_NOTE = tr("AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong "
             "Cài đặt và nhấn Gửi.")

TAB_TITLES = {
    "file": tr("Tệp"), "home": tr("Trang đầu"), "insert": tr("Chèn"), "layout": tr("Bố cục"), "formula": tr("Công thức"),
    "data": tr("Dữ liệu"), "review": tr("Cộng tác"), "protect": tr("Bảo vệ"), "view": tr("Xem"), "plugins": tr("Tiện ích"),
    "ai": tr("Công cụ AI"),
}


def register(cm: "SheetCommands") -> None:
    c = cm.put
    # -------------------------------------------------------------- Tệp
    cm.current_tab = TAB_TITLES["file"]
    c("file.new", tr("Mới"), "file.new", "new", tr("Bảng tính mới"), hint="Ctrl+Shift+N", **VIEW)
    c("file.open", tr("Mở"), "file.open", "open", tr("Mở XLSX, XLSM, XLS, ODS, CSV..."), hint="Ctrl+O", **VIEW)
    c("file.recent", tr("Gần đây"), None, "recent", tr("Tài liệu mở gần đây"), **VIEW)
    c("file.save", tr("Lưu"), "file.save", "save", hint="Ctrl+S", **VIEW)
    c("file.save_as", tr("Lưu thành"), "file.save_as", "saveas", hint="Ctrl+Shift+S", **VIEW)
    c("file.download", tr("Tải xuống dạng"), None, "download", tr("Lưu một bản sao sang định dạng khác"), **VIEW)
    c("file.print", tr("In"), "file.print", "print", hint="Ctrl+P", **VIEW)
    c("file.preview", tr("Xem trước khi in"), "file.preview", "preview", **VIEW)
    c("file.pdf", tr("Xuất PDF"), "file.export_pdf", "pdf", hint="Ctrl+Shift+E", **VIEW)
    c("file.props", tr("Thuộc tính"), "file.properties", "props", tr("Tiêu đề, tác giả, từ khóa, thống kê"), **VIEW)
    c("file.settings", tr("Cài đặt bảng tính"), "file.settings", "settings",
      tr("Cách tính, đường lưới, thu phóng, tác giả bình luận"), **VIEW)
    c("file.close", tr("Đóng"), "file.close", "close", tr("Đóng bảng tính"), hint="Ctrl+W", **VIEW)
    c("file.search", tr("Tìm"), "file.search", "find", tr("Tìm trong bảng tính"), hint="Ctrl+F", **VIEW)

    # -------------------------------------------------------- Trang đầu
    cm.current_tab = TAB_TITLES["home"]
    c("home.undo", tr("Hoàn tác"), "clip.undo", "undo", shortcut="Ctrl+Z")
    c("home.redo", tr("Làm lại"), "clip.redo", "redo", shortcut="Ctrl+Y")
    c("home.paste", tr("Dán"), "clip.paste", "paste", hint="Ctrl+V")
    c("home.paste_special", tr("Dán đặc biệt"), "clip.paste_special", "pastespecial",
      tr("Dán giá trị, công thức, định dạng, chuyển vị, cộng trừ nhân chia"), shortcut="Ctrl+Alt+V")
    c("home.cut", tr("Cắt"), "clip.cut", "cut", hint="Ctrl+X")
    c("home.copy", tr("Sao chép"), "clip.copy", "copy", hint="Ctrl+C", **VIEW)
    c("home.painter", tr("Sao chép định dạng"), "clip.painter", "painter",
      tr("Chép định dạng của vùng chọn sang vùng bôi tiếp theo"), checkable=True)
    c("home.clear_format", tr("Xóa định dạng"), "clip.clear_formats", "clearfmt")
    c("home.font_up", tr("Tăng cỡ chữ"), "fmt.font_up", "fontup", shortcut="Ctrl+Shift+.")
    c("home.font_down", tr("Giảm cỡ chữ"), "fmt.font_down", "fontdown", shortcut="Ctrl+Shift+,")
    c("home.bold", tr("In đậm"), "fmt.bold", "bold", shortcut="Ctrl+B", checkable=True)
    c("home.italic", tr("In nghiêng"), "fmt.italic", "italic", shortcut="Ctrl+I", checkable=True)
    c("home.underline", tr("Gạch chân"), "fmt.underline", "underline", shortcut="Ctrl+U", checkable=True)
    c("home.underline2", tr("Gạch chân đôi"), "fmt.double_underline", "underline2", checkable=True)
    c("home.strike", tr("Gạch ngang"), "fmt.strike", "strike", shortcut="Ctrl+5", checkable=True)
    c("home.font_color", tr("Màu chữ"), "fmt.font_color_last", "fontcolor")
    c("home.fill_color", tr("Màu nền ô"), "fmt.fill_color_last", "fillcolor")
    c("home.borders", tr("Đường viền"), "fmt.border_last", "border_all")
    c("home.border_style", tr("Kiểu đường viền"), None, "border_style", tr("Kiểu nét và màu dùng khi kẻ viền"))
    c("home.left", tr("Căn trái"), "fmt.align_left", "left", checkable=True)
    c("home.center", tr("Căn giữa"), "fmt.align_center", "center", checkable=True)
    c("home.right", tr("Căn phải"), "fmt.align_right", "right", checkable=True)
    c("home.top", tr("Căn trên"), "fmt.align_top", "top", checkable=True)
    c("home.middle", tr("Căn giữa theo chiều dọc"), "fmt.align_middle", "middle", checkable=True)
    c("home.bottom", tr("Căn dưới"), "fmt.align_bottom", "bottom", checkable=True)
    c("home.wrap", tr("Xuống dòng tự động"), "fmt.wrap", "wrap", checkable=True)
    c("home.merge", tr("Gộp ô"), "cells.merge_only", "merge", tr("Gộp ô / bỏ gộp, giữ căn lề hiện tại"))
    c("home.merge_center", tr("Gộp và căn giữa"), "cells.merge_center", "mergecenter")
    c("home.orientation", tr("Hướng chữ"), None, "orient")
    c("home.indent_more", tr("Tăng thụt lề"), "fmt.indent_more", "indentmore")
    c("home.indent_less", tr("Giảm thụt lề"), "fmt.indent_less", "indentless")
    for key, text, ic, sc in (("general", tr("Chung"), "general", "Ctrl+Shift+`"), ("number", tr("Số"), "number", "Ctrl+Shift+1"),
                              ("currency", tr("Tiền tệ"), "currency", "Ctrl+Shift+4"), ("accounting", tr("Kế toán"), "accounting", None),
                              ("percent", tr("Phần trăm"), "percent", "Ctrl+Shift+5"), ("date", tr("Ngày"), "date", "Ctrl+Shift+3"),
                              ("time", tr("Giờ"), "time", "Ctrl+Shift+2"), ("fraction", tr("Phân số"), "fraction", None),
                              ("scientific", tr("Khoa học"), "scientific", "Ctrl+Shift+6"), ("text", tr("Dạng văn bản"), "text", None)):
        c(f"home.nf_{key}", text, "fmt.number_format", ic, tr("Định dạng số: {v}", v=text), args=(key,), shortcut=sc)
    c("home.dec_more", tr("Thêm số lẻ"), "fmt.decimals_more", "decmore")
    c("home.dec_less", tr("Bớt số lẻ"), "fmt.decimals_less", "decless")
    c("home.insert_cells", tr("Chèn ô"), "cells.insert_dialog", "insert", shortcut="Ctrl+Shift+=")
    c("home.delete_cells", tr("Xóa ô"), "cells.delete_dialog", "delete", shortcut="Ctrl+-")
    c("home.insert_rows", tr("Chèn hàng"), "cells.insert_rows", "insert")
    c("home.delete_rows", tr("Xóa hàng"), "cells.delete_rows", "delete")
    c("home.insert_cols", tr("Chèn cột"), "cells.insert_cols", "insert")
    c("home.delete_cols", tr("Xóa cột"), "cells.delete_cols", "delete")
    c("home.format_cells", tr("Định dạng ô"), "fmt.format_cells", "format", tr("Số, căn lề, font, viền, nền, bảo vệ"),
      shortcut="Ctrl+1")
    c("home.row_height", tr("Chiều cao hàng"), "cells.row_height", "rowheight")
    c("home.col_width", tr("Độ rộng cột"), "cells.col_width", "colwidth")
    c("home.fit_rows", tr("Tự khớp chiều cao hàng"), "cells.fit_rows", "rowheight")
    c("home.fit_cols", tr("Tự khớp độ rộng cột"), "cells.fit_cols", "colwidth")
    c("home.hide_rows", tr("Ẩn hàng"), "cells.hide_rows", "hide", shortcut="Ctrl+9")
    c("home.unhide_rows", tr("Hiện hàng"), "cells.unhide_rows", "show", shortcut="Ctrl+Shift+9")
    c("home.hide_cols", tr("Ẩn cột"), "cells.hide_cols", "hide")
    c("home.unhide_cols", tr("Hiện cột"), "cells.unhide_cols", "show")
    c("home.autosum", tr("Tự tính tổng"), "fml.autosum", "sum", shortcut="Alt+=")
    c("home.fill", tr("Điền"), None, "fill", tr("Điền xuống, sang phải, lên, sang trái, điền chuỗi"))
    c("home.fill_down", tr("Điền xuống"), "clip.fill_down", "fill", shortcut="Ctrl+D")
    c("home.fill_right", tr("Điền sang phải"), "clip.fill_right", "fill", shortcut="Ctrl+R")
    c("home.clear", tr("Xóa"), None, "clear", tr("Xóa tất cả, định dạng, nội dung, bình luận, liên kết"))
    c("home.sort_asc", tr("Sắp xếp tăng dần"), "data.sort_asc", "sortaz")
    c("home.sort_desc", tr("Sắp xếp giảm dần"), "data.sort_desc", "sortza")
    c("home.find", tr("Tìm"), "file.find", "find", hint="Ctrl+F", **VIEW)
    c("home.replace", tr("Thay thế"), "file.replace", "replace", shortcut="Ctrl+H")
    c("home.select_all", tr("Chọn tất cả"), "clip.select_all", "selectall", hint="Ctrl+A", **VIEW)
    c("home.goto", tr("Đi tới"), "clip.goto", "goto", shortcut="Ctrl+G", **VIEW)
    c("home.select_special", tr("Chọn đặc biệt"), "clip.select_special", "selectspecial",
      tr("Ô trống, công thức, hằng số, lỗi, bình luận..."), **VIEW)
    c("home.condfmt", tr("Định dạng có điều kiện"), None, "condfmt")
    c("home.as_table", tr("Định dạng thành bảng"), "ins.table", "table")
    c("home.cell_styles", tr("Kiểu ô"), None, "cellstyle")
    c("home.table_styles", tr("Kiểu bảng"), None, "tablestyle", tr("Đổi kiểu của bảng chứa ô đang chọn"))

    # ------------------------------------------------------------- Chèn
    cm.current_tab = TAB_TITLES["insert"]
    c("insert.table", tr("Bảng"), "ins.table", "table", tr("Biến vùng dữ liệu thành bảng có lọc và kiểu"), shortcut="Ctrl+T")
    c("insert.pivot", tr("Bảng tổng hợp"), "ins.pivot", "pivot", status=P,
      note=tr("Tạo bảng tổng hợp tĩnh trên trang tính mới (hàng, cột, giá trị). Chưa phải PivotTable của Excel: "
              "không tự cập nhật, không kéo thả trường."))
    c("insert.pivot_rec", tr("Bảng tổng hợp đề xuất"), "ins.pivot_recommended", "pivotrec", status=P,
      note=tr("Đề xuất vài cách tổng hợp dựa trên kiểu dữ liệu từng cột; kết quả là bảng tĩnh."))
    c("insert.image", tr("Hình ảnh"), "ins.image", "image", tr("Chèn ảnh PNG, JPG, GIF, BMP"))
    c("insert.shapes", tr("Hình dạng"), None, "shapes")
    c("insert.icons", tr("Biểu tượng"), "ins.icon", "icons", tr("Chèn biểu tượng có sẵn"))
    c("insert.textbox", tr("Hộp chữ"), "ins.textbox", "textbox")
    for key, text, ic in (("column", tr("Cột"), "c_column"), ("bar", tr("Thanh ngang"), "c_bar"), ("line", tr("Đường"), "c_line"),
                          ("pie", tr("Tròn"), "c_pie"), ("doughnut", tr("Vành khuyên"), "c_doughnut"), ("area", tr("Vùng"), "c_area"),
                          ("scatter", tr("Phân tán"), "c_scatter"), ("combo", tr("Cột và đường"), "c_combo")):
        c(f"insert.chart_{key}", text, "ins.chart", ic, tr("Biểu đồ: {v}", v=text), args=(key,))
    c("insert.chart_design", tr("Thiết kế biểu đồ"), "obj.chart_design", "chartdesign", tr("Loại, dữ liệu, tiêu đề, chú giải của biểu đồ đang chọn"))
    c("insert.chart_format", tr("Định dạng biểu đồ"), "obj.chart_format", "chartformat", tr("Mở bảng thuộc tính biểu đồ"))
    c("insert.link", tr("Liên kết"), "ins.hyperlink", "link", tr("Liên kết tới ô, trang tính, web hoặc email"), shortcut="Ctrl+K")
    c("insert.link_ext", tr("Liên kết ngoài"), "ins.external_link", "linkext", tr("Liên kết tới tệp trên máy hoặc trang web"))
    c("insert.equation", tr("Phương trình"), "ins.equation", "equation")
    c("insert.symbol", tr("Ký hiệu"), "ins.symbol", "symbol")
    c("insert.comment", tr("Bình luận"), "review.add", "comment", shortcut="Shift+F2")
    c("insert.sheet", tr("Trang tính mới"), "cells.add_sheet", "newsheet", shortcut="Shift+F11")

    # ----------------------------------------------------------- Bố cục
    cm.current_tab = TAB_TITLES["layout"]
    c("layout.margins", tr("Lề trang"), None, "margins")
    c("layout.orientation", tr("Hướng giấy"), None, "orientation")
    c("layout.size", tr("Khổ giấy"), None, "pagesize")
    c("layout.area", tr("Vùng in"), None, "printarea")
    c("layout.titles", tr("Tiêu đề in"), "page.print_titles", "printtitles", tr("Hàng/cột lặp lại ở mỗi trang in"))
    c("layout.breaks", tr("Ngắt trang"), None, "pagebreak")
    c("layout.width", tr("Rộng"), None, "fitwidth", tr("Số trang theo chiều ngang"))
    c("layout.height", tr("Cao"), None, "fitheight", tr("Số trang theo chiều dọc"))
    c("layout.scale", tr("Tỷ lệ in"), None, "scale", tr("Tỷ lệ in từ 10% đến 400%"))
    c("layout.gridlines", tr("Hiện đường lưới"), "view.gridlines", "grid", checkable=True, **VIEW)
    c("layout.headings", tr("Hiện tiêu đề hàng/cột"), "view.headings", "headings", checkable=True, **VIEW)
    c("layout.print_grid", tr("In đường lưới"), "page.print_gridlines", "grid", checkable=True)
    c("layout.print_heads", tr("In tiêu đề hàng/cột"), "page.print_headings", "headings", checkable=True)
    c("layout.forward", tr("Đưa lên trên"), "obj.forward", "forward", tr("Đưa đối tượng đang chọn lên trên"))
    c("layout.backward", tr("Đưa xuống dưới"), "obj.backward", "backward", tr("Đưa đối tượng đang chọn xuống dưới"))
    c("layout.align", tr("Căn đối tượng"), None, "alignobj")
    c("layout.group", tr("Nhóm"), "obj.group", "group", status=P,
      note=tr("Các đối tượng trong nhóm được chọn và di chuyển cùng nhau trong phiên làm việc; nhóm chưa được lưu vào tệp."))
    c("layout.ungroup", tr("Bỏ nhóm"), "obj.ungroup", "ungroup", status=P, note=tr("Bỏ nhóm đã tạo trong phiên làm việc."))
    c("layout.rotate", tr("Xoay"), None, "rotate", tr("Xoay ảnh hoặc hình đang chọn"))

    # -------------------------------------------------------- Công thức
    cm.current_tab = TAB_TITLES["formula"]
    c("formula.insert", tr("Chèn hàm"), "fml.insert_function", "fx", shortcut="Shift+F3")
    c("formula.autosum", tr("Tự tính tổng"), "fml.autosum", "sum", hint="Alt+=")
    for key, text, ic in (("financial", tr("Tài chính"), "f_fin"), ("logical", tr("Logic"), "f_logic"), ("text", tr("Hàm văn bản"), "f_text"),
                          ("date", tr("Ngày và giờ"), "f_date"), ("lookup", tr("Tra cứu"), "f_look"), ("math", tr("Hàm toán"), "f_math"),
                          ("stat", tr("Thống kê"), "f_stat"), ("engineering", tr("Kỹ thuật"), "f_eng"),
                          ("info", tr("Thông tin"), "f_info"), ("database", tr("Cơ sở dữ liệu"), "f_db")):
        c(f"formula.cat_{key}", text, None, ic, tr("Các hàm nhóm {v}", v=text))
    c("formula.names", tr("Quản lý tên"), "fml.name_manager", "names", shortcut="Ctrl+F3", **VIEW)
    c("formula.define", tr("Đặt tên"), "fml.define_name", "definename", tr("Đặt tên cho vùng đang chọn"))
    c("formula.use_name", tr("Dùng trong công thức"), None, "useinformula")
    c("formula.names_sel", tr("Tạo từ vùng chọn"), "fml.names_from_selection", "namesel", tr("Đặt tên theo tiêu đề hàng/cột"))
    c("formula.precedents", tr("Ô nguồn"), "fml.trace_precedents", "precedents", tr("Vẽ mũi tên tới các ô mà công thức dùng"), **VIEW)
    c("formula.dependents", tr("Ô phụ thuộc"), "fml.trace_dependents", "dependents", tr("Vẽ mũi tên tới các công thức dùng ô này"), **VIEW)
    c("formula.no_arrows", tr("Bỏ mũi tên"), "fml.remove_arrows", "removearrows", **VIEW)
    c("formula.show", tr("Hiện công thức"), "fml.show_formulas", "showformulas", shortcut="Ctrl+`", checkable=True, **VIEW)
    c("formula.errors", tr("Kiểm tra lỗi"), "fml.error_check", "errorcheck", tr("Tìm các ô có lỗi công thức"), **VIEW)
    c("formula.evaluate", tr("Tính từng bước"), "fml.evaluate_steps", "evaluate", tr("Xem kết quả từng phần của công thức"), **VIEW)
    c("formula.calc_options", tr("Tùy chọn tính"), None, "calc", tr("Tự động hoặc thủ công"))
    c("formula.calc_now", tr("Tính lại ngay"), "fml.calculate_now", "calc", shortcut="F9", **VIEW)
    c("formula.calc_sheet", tr("Tính trang tính"), "fml.calculate_sheet", "calcsheet", shortcut="Shift+F9", **VIEW)
    c("formula.auto", tr("Tính tự động"), "fml.set_automatic", "auto", checkable=True, **VIEW)
    c("formula.manual", tr("Tính thủ công"), "fml.set_manual", "manual", tr("Chỉ tính lại khi nhấn F9"), checkable=True, **VIEW)
    c("formula.args", tr("Đối số hàm"), "fml.function_arguments", "args", tr("Nhập đối số cho hàm tại ô đang chọn"))
    c("formula.builder", tr("Dựng công thức"), "fml.formula_builder", "builder", tr("Ghép công thức từ hàm, tên và vùng, xem trước kết quả"))

    # ---------------------------------------------------------- Dữ liệu
    cm.current_tab = TAB_TITLES["data"]
    c("data.csv", tr("Từ CSV"), "data.import_csv", "csv", tr("Nhập CSV vào trang tính mới"))
    c("data.txt", tr("Từ văn bản"), "data.import_text", "txt", tr("Nhập TXT/TSV, chọn dấu phân cách"))
    c("data.file", tr("Từ bảng tính"), "data.import_file", "importfile", tr("Chép các trang tính từ một tệp XLSX, XLS, ODS khác"))
    c("data.refresh", tr("Làm mới dữ liệu"), "data.refresh", "refresh", status=P,
      note=tr("Đọc lại các tệp đã nhập trong phiên làm việc này. Liên kết nguồn chưa được lưu vào tệp."))
    c("data.sort_asc", tr("Sắp xếp A đến Z"), "data.sort_asc", "sortaz")
    c("data.sort_desc", tr("Sắp xếp Z đến A"), "data.sort_desc", "sortza")
    c("data.sort", tr("Sắp xếp tùy chỉnh"), "data.custom_sort", "customsort", tr("Sắp xếp theo nhiều cột"))
    c("data.filter", tr("Bộ lọc"), "data.toggle_filter", "filter", shortcut="Ctrl+Shift+L", checkable=True)
    c("data.clear_filter", tr("Bỏ lọc"), "data.clear_filter", "clearfilter", tr("Hiện lại mọi hàng, giữ nút lọc"))
    c("data.reapply", tr("Áp dụng lại"), "data.reapply", "reapply", tr("Lọc lại theo điều kiện hiện có"))
    c("data.adv_filter", tr("Lọc nâng cao"), "data.advanced_filter", "advfilter", tr("Lọc theo vùng điều kiện, có thể chép ra chỗ khác"))
    c("data.split", tr("Tách văn bản thành cột"), "data.text_to_columns", "splitcols")
    c("data.dedupe", tr("Xóa trùng lặp"), "data.remove_duplicates", "dedupe")
    c("data.validation", tr("Kiểm tra dữ liệu"), "data.validation", "validation", tr("Giới hạn giá trị được nhập, danh sách chọn"))
    c("data.flash", tr("Điền thông minh"), "data.flash_fill", "flash", shortcut="Ctrl+E", status=P,
      note=tr("Nhận ra các mẫu đơn giản: lấy một phần, ghép cột, đổi hoa thường, chữ cái đầu. Mẫu phức tạp sẽ báo không nhận ra."))
    c("data.consolidate", tr("Hợp nhất"), "data.consolidate", "consolidate", tr("Cộng gộp nhiều vùng thành một bảng"))
    c("data.group", tr("Nhóm"), "data.group", "outline", tr("Nhóm các hàng hoặc cột đang chọn"), shortcut="Alt+Shift+Right")
    c("data.ungroup", tr("Bỏ nhóm"), "data.ungroup", "unoutline", shortcut="Alt+Shift+Left")
    c("data.subtotal", tr("Tổng phụ"), "data.subtotal", "subtotal", tr("Chèn dòng tổng phụ mỗi khi một cột đổi giá trị"))
    c("data.show_detail", tr("Hiện chi tiết"), "data.show_detail", "detailmore")
    c("data.hide_detail", tr("Ẩn chi tiết"), "data.hide_detail", "detailless")
    c("data.whatif", tr("Phân tích giả định"), None, "whatif")
    c("data.goal", tr("Tìm mục tiêu"), "data.goal_seek", "goalseek", tr("Tìm giá trị đầu vào để công thức đạt kết quả mong muốn"))
    c("data.scenarios", tr("Quản lý kịch bản"), "data.scenarios", "scenario", tr("Lưu và áp dụng các bộ giá trị đầu vào"))

    # --------------------------------------------------------- Cộng tác
    cm.current_tab = TAB_TITLES["review"]
    c("review.add", tr("Thêm bình luận"), "review.add", "cadd")
    c("review.edit", tr("Sửa bình luận"), "review.edit", "cedit")
    c("review.delete", tr("Xóa bình luận"), "review.delete", "cdelete")
    c("review.reply", tr("Trả lời"), "review.reply", "creply", status=P,
      note=tr("Câu trả lời được ghi nối vào bình luận của ô (dạng ghi chú), chưa phải chuỗi bình luận của Excel 365."))
    c("review.show", tr("Hiện bình luận"), "review.show_all", "cshow", **VIEW)
    c("review.hide", tr("Ẩn bình luận"), "review.hide_all", "chide", **VIEW)
    c("review.track", tr("Theo dõi thay đổi"), "review.track", "track", checkable=True, status=P,
      note=tr("Ghi lại các lần sửa giá trị ô trong phiên làm việc này và tô sáng ô đã sửa. Danh sách chưa được lưu vào tệp."))
    c("review.accept", tr("Chấp nhận"), "review.accept", "accept", status=P, note=tr("Chấp nhận các thay đổi đã ghi trong phiên làm việc."))
    c("review.reject", tr("Từ chối"), "review.reject", "reject", status=P, note=tr("Trả ô về giá trị trước khi sửa trong phiên làm việc."))
    c("review.history", tr("Lịch sử phiên bản"), "review.versions", "history", tr("Các bản sao lưu MiniOffice tự giữ mỗi khi lưu đè"), **VIEW)
    c("review.compare", tr("So sánh bảng tính"), "review.compare", "compare", tr("Liệt kê các ô khác nhau với một tệp khác"), **VIEW)
    c("review.online", tr("Cộng tác trực tuyến"), None, "p_user", status=N, edit=False,
      note=tr("Cùng sửa trực tuyến cần máy chủ; MiniOffice là ứng dụng ngoại tuyến nên không giả lập tính năng này."))

    # ----------------------------------------------------------- Bảo vệ
    cm.current_tab = TAB_TITLES["protect"]
    c("protect.sheet", tr("Bảo vệ trang tính"), "protect.protect_sheet", "protectsheet")
    c("protect.unsheet", tr("Bỏ bảo vệ trang tính"), "protect.unprotect_sheet", "unlock")
    c("protect.workbook", tr("Bảo vệ sổ tính"), "protect.protect_workbook", "protectbook", tr("Khóa cấu trúc: thêm, xóa, đổi tên trang tính"),
      checkable=True)
    c("protect.password", tr("Mật khẩu mở tệp"), None, "password", status=N, edit=False,
      note=tr("Mã hóa tệp XLSX bằng mật khẩu cần thư viện mã hóa chưa có trong MiniOffice. Bạn vẫn có thể đặt mật khẩu khi "
              "bảo vệ trang tính (chặn sửa, không mã hóa nội dung)."))
    c("protect.lock", tr("Khóa ô"), "protect.lock_cells", "lock", tr("Ô bị khóa khi trang tính được bảo vệ"))
    c("protect.unlock", tr("Mở khóa ô"), "protect.unlock_cells", "unlock", tr("Ô vẫn sửa được khi trang tính được bảo vệ"))
    c("protect.ranges", tr("Vùng được phép sửa"), "protect.allow_ranges", "ranges", status=P,
      note=tr("Mở khóa các vùng bạn chọn để vẫn sửa được khi trang tính được bảo vệ. Chưa có mật khẩu riêng cho từng vùng."))
    c("protect.hide_formulas", tr("Ẩn công thức"), "protect.hide_formulas", "hideformula",
      tr("Ẩn công thức của ô khi trang tính được bảo vệ"), checkable=True)

    # -------------------------------------------------------------- Xem
    cm.current_tab = TAB_TITLES["view"]
    c("view.normal", tr("Thường"), "view.normal", "normal", checkable=True, **VIEW)
    c("view.page", tr("Bố cục trang"), "view.page_layout", "pagelayout", checkable=True, status=P,
      note=tr("Hiện trang in thật với lề và giấy, chỉ để xem; muốn sửa ô hãy quay lại chế độ Thường."), **VIEW)
    c("view.breaks", tr("Xem ngắt trang"), "view.break_preview", "breakpreview", checkable=True, **VIEW)
    c("view.formula_bar", tr("Thanh công thức"), "view.formula_bar", "formulabar", checkable=True, **VIEW)
    c("view.gridlines", tr("Đường lưới"), "view.gridlines", "grid", checkable=True, **VIEW)
    c("view.headings", tr("Tiêu đề hàng/cột"), "view.headings", "headings", checkable=True, **VIEW)
    c("view.nav", tr("Ngăn điều hướng"), "view.navigation", "navpane", checkable=True, **VIEW)
    c("view.ruler", tr("Thước kẻ"), None, "ruler", status=N, edit=False, note=tr("Thước kẻ chỉ có ích ở chế độ Bố cục trang có thể sửa, chưa được làm."))
    c("view.zoom", tr("Thu phóng"), "view.zoom_dialog", "zoom", **VIEW)
    c("view.zoom100", tr("100%"), "view.zoom_100", "zoom100", shortcut="Ctrl+0", **VIEW)
    c("view.zoom_in", tr("Phóng to"), "view.zoom_in", "zoomin", shortcut="Ctrl+Alt+=", **VIEW)
    c("view.zoom_out", tr("Thu nhỏ"), "view.zoom_out", "zoomout", shortcut="Ctrl+Alt+-", **VIEW)
    c("view.zoom_sel", tr("Vừa vùng chọn"), "view.zoom_selection", "zoomsel", **VIEW)
    c("view.new_window", tr("Cửa sổ mới"), "view.new_window", "newwindow", status=P,
      note=tr("Mở cửa sổ thứ hai chỉ để xem cùng bảng tính, cập nhật theo khi bạn sửa ở cửa sổ chính."), **VIEW)
    c("view.freeze", tr("Cố định khung"), "view.freeze_panes", "freeze", tr("Cố định các hàng phía trên và cột bên trái ô đang chọn"), checkable=True, **VIEW)
    c("view.freeze_row", tr("Cố định hàng đầu"), "view.freeze_top_row", "freezerow", **VIEW)
    c("view.freeze_col", tr("Cố định cột đầu"), "view.freeze_first_column", "freezecol", **VIEW)
    c("view.split", tr("Chia khung"), "view.split", "split", tr("Hai khung cuộn độc lập trên cùng một trang tính"), checkable=True, **VIEW)
    c("view.hide_window", tr("Ẩn cửa sổ"), "view.hide_window", "winhide", tr("Ẩn tab của bảng tính này"), **VIEW)
    c("view.unhide_window", tr("Hiện cửa sổ"), "view.unhide_window", "winshow", **VIEW)
    c("view.switch", tr("Chuyển cửa sổ"), None, "switch", **VIEW)
    c("view.show_sheet", tr("Hiện trang tính"), "cells.unhide_sheet", "show")
    c("view.hide_sheet", tr("Ẩn trang tính"), "cells.hide_sheet", "hide")
    c("view.custom", tr("Chế độ xem đã lưu"), "view.custom_views", "customview", status=P,
      note=tr("Lưu trang tính, vị trí, thu phóng và cố định khung để quay lại trong phiên làm việc; chưa lưu vào tệp."), **VIEW)
    c("view.full", tr("Toàn màn hình"), "view.full_screen", "fullscreen", shortcut="F11", checkable=True, **VIEW)
    c("view.theme", tr("Sáng / Tối"), "view.toggle_theme", "sun", hint="Ctrl+Shift+T", **VIEW)
    c("view.collapse", tr("Thu gọn ribbon"), "view.collapse_ribbon", "up", shortcut="Ctrl+F1", checkable=True, **VIEW)
    c("view.right_panel", tr("Bảng thuộc tính"), "view.right_panel", "options", checkable=True, **VIEW)

    # --------------------------------------------------------- Tiện ích
    cm.current_tab = TAB_TITLES["plugins"]
    c("plugins.manager", tr("Quản lý tiện ích"), "file.plugin_manager", "plugin", status=P, edit=False,
      note=tr("Mở được danh sách (hiện trống); chưa cài được tiện ích.") + " " + PLUGIN_NOTE)
    c("plugins.installed", tr("Đã cài đặt"), "file.plugin_manager", "installed", status=P, edit=False,
      note=tr("Danh sách tiện ích đã cài (hiện trống).") + " " + PLUGIN_NOTE)
    for key, text, ic in (("get", tr("Tải tiện ích"), "store"), ("enable", tr("Bật tiện ích"), "enable"),
                          ("disable", tr("Tắt tiện ích"), "disable"), ("remove", tr("Gỡ tiện ích"), "trash"),
                          ("settings", tr("Cài đặt tiện ích"), "settings")):
        c(f"plugins.{key}", text, None, ic, status=N, note=PLUGIN_NOTE, edit=False)

    # ------------------------------------------------------- Công cụ AI
    cm.current_tab = TAB_TITLES["ai"]
    for key, text, ic, action in (
            ("formula", tr("Tạo công thức"), "ai_formula", "formula"), ("explain", tr("Giải thích công thức"), "ai_explain", "explain_formula"),
            ("analyze", tr("Phân tích dữ liệu"), "ai_analyze", "analyze"), ("chart", tr("Gợi ý biểu đồ"), "ai_chart", "chart"),
            ("summarize", tr("Tóm tắt dữ liệu"), "ai_sum", "summarize_data"), ("clean", tr("Làm sạch dữ liệu"), "ai_clean", "clean_data"),
            ("translate", tr("Dịch ô"), "ai_translate", "translate_cells"), ("table", tr("Tạo bảng"), "ai_table", "make_table"),
            ("anomaly", tr("Tìm bất thường"), "ai_anomaly", "anomalies")):
        c(f"ai.{key}", text, "file.ai", ic, args=(action,), status=P, note=AI_NOTE)
    c("ai.settings", tr("Cài đặt AI"), "file.ai_settings", "settings", tr("Bật/tắt AI, địa chỉ máy chủ, khóa API"), **VIEW)
