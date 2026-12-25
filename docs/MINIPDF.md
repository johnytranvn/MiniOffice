# MiniPDF: báo cáo kỹ thuật (MiniOffice 1.12.0)

MiniPDF được xây độc lập bằng Python và PySide6 (Qt Widgets) trong mô-đun `minioffice/modules/pdf` sẵn có. Chỉ cách bố trí ribbon, bảng và
thanh công cụ được tham khảo từ các trình sửa PDF phổ biến; không dùng mã nguồn, logo, tài nguyên hay engine của Nitro PDF.
Bản này xây trên 1.11.0 (bản mới nhất) và phát hành thành 1.12.0; các bản 1.9.1, 1.10 và 1.11 giữ nguyên.

## 1. Kiến trúc

Khi rà mã nguồn, MiniOffice đã có sẵn khung ribbon (`writer/ribbon/base.py`), Command và CommandManager, biểu tượng vẽ bằng Qt, giao diện sáng/tối
(`ui/theme.py`), `DocumentTab` (tab, lưu an toàn, sao lưu, tài liệu gần đây), hộp thoại, dịch `tr()` và phím tắt. MiniPDF dùng lại các phần đó,
không tạo bản thứ hai.

```
Nút ribbon, menu, phím tắt
   -> CommandManager      commands/catalog.py (160 lệnh, trạng thái, chú thích), command_manager.py
   -> Bộ điều khiển       controllers/ (view, edit, annot, page, form, protect, convert, file)
   -> Mô hình tài liệu    pdf_io.PdfDocument (tài liệu, quyền, mật khẩu), history (hoàn tác)
   -> Engine              content, textedit, pages, annots, forms, security, signatures, ocr, convert_out, convert_in
                          (PyMuPDF, pypdf, pyHanko, Tesseract, LibreOffice)
```

| Phần | Vai trò |
|---|---|
| `widget.py` | `PdfTab`: ghép các vùng giao diện, chạy tác vụ, lưu, khôi phục |
| `header/` `ribbon/` `navigation/` `properties/` `statusbar/` | thanh tiêu đề, 13 thẻ, bảng trái (ảnh nhỏ, dấu trang, tệp đính kèm, nhận xét), bảng thuộc tính phải theo đối tượng, thanh trạng thái |
| `workspace/` | vùng trang (dựng trang theo nhu cầu, có bộ nhớ đệm giới hạn), công cụ chuột, thước, ô sửa chữ |
| `controllers/` | xử lý từng nhóm lệnh; nút không chứa logic |
| `textedit.py` / `content.py` | **sửa nội dung gốc** (lấy chữ cũ ra khỏi trang rồi ghi chữ mới) / **nội dung thêm mới** (hộp chữ, ảnh, hình mờ, số trang), có đánh dấu riêng để phân biệt |
| `security.py` `signatures.py` | mã hóa AES-256, quyền, xóa hẳn nội dung có kiểm tra lại; ký và kiểm tra chữ ký thật bằng pyHanko |
| `convert_out.py` `convert_in.py` | mỗi định dạng một engine: DOCX, XLSX, PPTX, ảnh, TXT, HTML; Office, ảnh, văn bản sang PDF |
| `engines.py` | các phần tùy chọn (OCR, LibreOffice, chữ ký số, AI): có trên máy không, đang bật hay tắt |
| `tasks.py` | luồng phụ với tiến độ và nút Hủy |

**Hoàn tác**: mỗi thay đổi lưu một bản chụp tài liệu (bản lớn nằm trong tệp tạm), giữ 5 đến 60 bước tùy dung lượng. Thao tác lỗi giữa chừng
được trả về trạng thái trước đó. Xóa hẳn nội dung, gộp chú thích/biểu mẫu đều hỏi trước.

## 2. Thư viện và giấy phép

| Thư viện | Phiên bản đã thử | Giấy phép | Dùng cho |
|---|---|---|---|
| Python | 3.11 | PSF | |
| PySide6 (Essentials, Addons) | 6.12.1 | LGPLv3 / GPL; riêng Qt Charts chỉ GPLv3 | giao diện |
| PyMuPDF | 2.2 | **AGPLv3 hoặc giấy phép thương mại Artifex** | dựng trang, sửa, chú thích, biểu mẫu, xóa nội dung |
| pypdf | 7.4.0 | BSD-3 | ghép, tách |
| pyHanko, pyhanko-certvalidator | 0.38.2, 0.33.1 | MIT | chữ ký số (mới) |
| cryptography | 51.0.1 | Apache-2.0 / BSD | chứng thư (mới) |
| Pillow | 13.0.0 | MIT-CMU | hình ảnh |
| python-docx, openpyxl, python-pptx | 1.2.0, 3.1.5, 1.0.2 | MIT | chuyển đổi |
| Tesseract OCR (tùy chọn, cài riêng) | 5.x | Apache-2.0 | nhận dạng chữ |
| LibreOffice (tùy chọn, cài riêng) | | MPL-2.0 | thêm cách chuyển Office sang PDF |

PyMuPDF đã có trong MiniOffice từ trước. Từ 1.12.1, MiniOffice phát hành theo AGPLv3 nên dùng PyMuPDF theo nhánh AGPL. **Khi đưa EXE hoặc bộ cài cho
người khác** phải công khai đúng mã nguồn của bản đó; danh sách giấy phép đầy đủ ở [THIRD_PARTY_NOTICES.md](../THIRD_PARTY_NOTICES.md). ReportLab không được dùng vì PyMuPDF đã tạo được PDF mới.

## 3. Cài đặt và chạy

```bat
cd MiniOffice-1.12.0
py -3.11 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python app.py
python app.py "D:\Tai lieu\hop dong.pdf"
```

OCR (tùy chọn): cài Tesseract từ https://github.com/UB-Mannheim/tesseract/wiki, khi cài chọn thêm *Vietnamese*. Nếu cài ở chỗ khác thường lệ, chỉ
đường dẫn trong thẻ **Tiện ích → Cài đặt tiện ích**.

## 4. Tích hợp vào MiniOffice

Gói 1.12.0 đã nối sẵn, chỉ cần chạy. Nếu muốn đưa vào một bản 1.11.0 mà bạn đã tự sửa:

1. Chép nguyên thư mục `minioffice/modules/pdf` và các bài thử `tests/test_pdf_*.py`.
2. Chép những thay đổi trong các tệp ở bảng "Đã sửa" bên dưới (so với 1.11.0).
3. `pip install -r requirements.txt` để có pyHanko và cryptography.

MiniPDF dùng khung ribbon và lệnh của bản 1.10 trở lên, nên **không ghép thẳng vào 1.9.1 được**; với 1.9.1 hãy dùng nguyên bản 1.12.0.
Tài liệu, cài đặt và bản sao lưu nằm trong thư mục dữ liệu riêng nên vẫn dùng tiếp được.

### Tệp mới và tệp đã sửa (so với 1.11.0)

**Đã sửa**

- `CHANGELOG.md`
- `README.md`
- `build/build_exe.py`
- `docs/HUONG_DAN_SU_DUNG.md`
- `installer/MiniOffice.iss`
- `minioffice/__init__.py`
- `minioffice/i18n/en.py`
- `minioffice/modules/ai/prompts.py`
- `minioffice/modules/pdf/pdf_io.py`
- `minioffice/modules/pdf/widget.py`
- `minioffice/office_compatibility/compatibility_checker.py`
- `minioffice/ui/dashboard.py`
- `minioffice/ui/dialogs/settings_dialog.py`
- `minioffice/ui/main_window.py`
- `minioffice/ui/theme.py`
- `requirements.txt`
- `tests/test_compatibility.py`
- `tools/command_report.py`

**Mới**

- `docs/`: MINIPDF.md, PDF_COMMANDS.md
- `minioffice/modules/pdf/`: annots.py, content.py, convert_in.py, convert_out.py, engines.py, fonts.py, forms.py, history.py, ocr.py, outline.py, pages.py, security.py, signatures.py, tasks.py, textbox.py, textedit.py, textsel.py
- `minioffice/modules/pdf/commands/`: __init__.py, catalog.py, command_manager.py
- `minioffice/modules/pdf/controllers/`: __init__.py, annot_controller.py, base.py, convert_controller.py, edit_controller.py, file_controller.py, form_controller.py, page_controller.py, protect_controller.py, view_controller.py
- `minioffice/modules/pdf/dialogs/`: __init__.py, edit_dialogs.py, page_dialogs.py, protect_dialogs.py
- `minioffice/modules/pdf/header/`: __init__.py, header_bar.py
- `minioffice/modules/pdf/navigation/`: __init__.py, panel.py
- `minioffice/modules/pdf/properties/`: __init__.py, panel.py
- `minioffice/modules/pdf/resources/`: __init__.py, icons.py
- `minioffice/modules/pdf/ribbon/`: __init__.py, menus.py, ribbon_bar.py, tabs.py
- `minioffice/modules/pdf/statusbar/`: __init__.py, status_bar.py
- `minioffice/modules/pdf/workspace/`: __init__.py, editors.py, pdf_view.py, rulers.py, tools.py
- `tests/`: test_pdf_features.py, test_pdf_ui.py

## 5. Trạng thái lệnh

160 lệnh: **140 Hoạt động (Available), 20 Thử nghiệm (Prototype), 0 Chưa làm (Not Implemented)**. Từng lệnh và lý do: [PDF_COMMANDS.md](PDF_COMMANDS.md).

## 6. Kết quả kiểm thử

Toàn bộ MiniOffice: **498 bài, đều đạt** (Python 3.11, Linux, 24/12/2026), trong đó 75 bài cho MiniPDF. Bản đóng gói bằng PyInstaller trên Linux
khởi động được và ký, kiểm tra chữ ký được. Chưa build EXE cho Windows.

| # | Trường hợp trong yêu cầu | Kết quả |
|---|---|---|
| 1, 2 | PDF một trang, nhiều trang | Đạt |
| 3 | PDF lớn | Đạt: tệp 1.000 trang, 8 MB mở và hiện trang đầu trong khoảng 0,14 giây; trang chỉ được dựng khi cần |
| 4 | Hình ảnh và bảng | Đạt |
| 5 | Phông đặc biệt | Đạt với phông nhúng thiếu ký tự tiếng Việt (được thay bằng phông gần giống và báo cho người dùng) |
| 6 | Mã hóa bằng mật khẩu | Đạt: mở, sai mật khẩu, quyền giới hạn, lưu lại |
| 7 | Tệp hỏng | Đạt: báo lỗi, không sập |
| 8, 9, 10 | Ghép, tách, xóa, sắp xếp trang | Đạt |
| 11, 12 | Thêm và lưu chú thích | Đạt, còn nguyên sau khi mở lại |
| 13, 14 | Tìm, sao chép, thu phóng, điều hướng | Đạt |
| 15, 16 | Đóng, mở lại; Hoàn tác, Làm lại | Đạt |
| 17 | Rò rỉ bộ nhớ | Đạt: mở, cuộn, đóng tệp 1.000 trang 25 lần, bộ nhớ dừng ở 202 MB từ lần thứ 5 |
| 18 | Windows 10/11 | **Chưa thử.** Mã nguồn được chạy và kiểm thử trên Linux; cần chạy một lượt trên máy Windows của bạn |

## 7. Giới hạn và lỗi còn tồn tại

- **Chưa chạy trên Windows**; quét bằng máy quét (WIA) chưa thử với máy thật.
- Sửa chữ gốc làm theo từng dòng hoặc đoạn; các dòng khác không tự dàn lại. Chưa chọn được từng nét vẽ rời của trang.
- Chuyển PDF sang Word, Excel, PowerPoint giữ chữ, bảng có đường kẻ và hình ảnh, nhưng bố cục phức tạp sẽ khác bản gốc.
- Office sang PDF bằng bộ dàn trang của MiniOffice có thể khác Microsoft Office; chọn LibreOffice trong Cài đặt tiện ích nếu máy có.
- Khi xóa hẳn nội dung, chữ còn lại phía sau trên cùng dòng có thể xê dịch một chút (do thư viện MuPDF). Tệp gốc và bản sao lưu cũ vẫn còn nội dung cũ.
- Chữ ký số dùng tệp `.p12/.pfx`; chưa dùng được chứng thư nằm trong USB token, là loại phổ biến của chữ ký số công cộng ở Việt Nam.
- Kiểm tra chữ ký chạy ngoại tuyến: không hỏi chứng thư đã bị thu hồi hay chưa, không có dấu thời gian của bên thứ ba.
- Sửa một tài liệu đã ký làm chữ ký mất hiệu lực (có hỏi trước). Bản đã ký luôn lưu thành tệp mới.
- Ô chữ ký trống có nhãn "SIGN" bằng tiếng Anh do MuPDF vẽ.
- Gửi email và chia sẻ chỉ mở phần mềm email hoặc chép tệp; người dùng tự gửi.
- MiniPDF không chạy mã script trong PDF và không mở liên kết tới tệp hay chương trình khác.
