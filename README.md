# MiniOffice Personal 1.12.1

> **Dự án thử nghiệm, học tập, phi thương mại.** Phần mềm được cung cấp nguyên trạng, không bảo hành; bạn tự chịu rủi ro khi sử dụng và
> tác giả không chịu trách nhiệm về thiệt hại phát sinh, kể cả mất dữ liệu. Đọc [DISCLAIMER.txt](DISCLAIMER.txt).
> Mã nguồn mở theo [GNU AGPLv3](LICENSE).
>
> *Experimental, educational, non-commercial project, provided as is, without warranty; use at your own risk. Licensed under the GNU AGPLv3.*

Bộ ứng dụng văn phòng cá nhân, chạy ngoại tuyến trên Windows 10/11 64-bit.
Viết bằng Python 3.11 + PySide6 (Qt) + SQLite. Giao diện song ngữ **Tiếng Việt / English**. Lấy cảm hứng từ sự gọn nhẹ của các bộ
office nhỏ, nhưng có giao diện, tên và biểu tượng riêng (không dùng thương hiệu, logo hay
tài nguyên của WPS, ONLYOFFICE hay Microsoft).

Từ bản 1.2, giao diện theo kiểu “tab tài liệu ở trên cùng”: trang bắt đầu có thanh điều hướng bên trái
(Trang chủ, Mở, Mẫu, Cài đặt, Giới thiệu), thẻ **Tạo mới** và vùng kéo thả file; MiniWriter có thanh công cụ
gọn, bộ sưu tập kiểu, thước kẻ, khung cài đặt hai bên và thanh trạng thái có thu phóng.

Từ bản 1.4, MiniWriter được dựng lại theo bố cục kiểu ONLYOFFICE Document Editor (chỉ tái tạo giao diện bằng Python + PySide6,
không dùng máy chủ, mã nguồn, logo hay tài nguyên của ONLYOFFICE): thanh tiêu đề MiniOffice, ribbon **11 thẻ** (Tệp, Trang đầu, Chèn,
Vẽ, Bố cục, Tham chiếu, Cộng tác, Bảo vệ, Xem, Tiện ích, Công cụ AI) dựng lười, thanh trái 5 khung, khung thuộc tính phải theo ngữ
cảnh, trang giấy chia trang thật và thanh trạng thái có thanh trượt thu phóng. Mỗi lệnh đi qua `CommandManager` và có trạng thái
rõ ràng **Hoạt động / Thử nghiệm / Chưa làm** — xem [docs/WRITER_COMMANDS.md](docs/WRITER_COMMANDS.md).

Từ bản 1.10, phần bảng tính là **MiniSpreadsheet**: giao diện mới bằng Qt Widgets theo cách tổ chức của ONLYOFFICE Spreadsheet Editor
(không dùng máy chủ, engine, mã nguồn, logo hay tài nguyên của ONLYOFFICE): thanh tiêu đề, ribbon **11 thẻ** (Tệp, Trang đầu, Chèn, Bố cục,
Công thức, Dữ liệu, Cộng tác, Bảo vệ, Xem, Tiện ích, Công cụ AI), hộp tên và thanh công thức, thanh trái 6 khung, bảng thuộc tính bên phải
theo đối tượng, tab trang tính và thanh trạng thái. Trạng thái từng lệnh: [docs/SPREADSHEET_COMMANDS.md](docs/SPREADSHEET_COMMANDS.md).

Từ 1.11.0, **MiniSlides là MiniPresentation**: ribbon 13 thẻ (Tệp, Trang đầu, Chèn, Vẽ, Thiết kế, Chuyển slide, Hoạt ảnh, Trình chiếu, Cộng tác,
Bảo vệ, Xem, Tiện ích, Công cụ AI). Trạng thái từng lệnh: [docs/PRESENTATION_COMMANDS.md](docs/PRESENTATION_COMMANDS.md).

Từ 1.12.0, **MiniPDF là trình sửa PDF đầy đủ**: ribbon 13 thẻ (Tệp, Trang đầu, Tạo PDF, Chỉnh sửa, Chuyển đổi, Bố cục trang, Nhận xét, Biểu mẫu,
Bảo vệ, Chia sẻ, Xem, Tiện ích, Công cụ AI). Kiến trúc, thư viện, cách tích hợp, kết quả thử và giới hạn: [docs/MINIPDF.md](docs/MINIPDF.md);
trạng thái từng lệnh: [docs/PDF_COMMANDS.md](docs/PDF_COMMANDS.md).

| Phân hệ | Làm được gì |
|---|---|
| **MiniHub** | Trang bắt đầu: thẻ tạo mới (Văn bản, Bảng tính, Trình chiếu, PDF), vùng kéo thả, tài liệu gần đây (ghim, xóa, tìm), trang Mở (lọc, tìm trong thư mục), 8 mẫu có sẵn (công văn hành chính VN, thư, báo cáo, biên bản họp, CV, ngân sách tháng, danh sách công việc, bài trình bày), giới thiệu; tab tài liệu ở trên cùng, menu ☰, giao diện sáng/tối |
| **MiniWriter** | DOCX, TXT, HTML (DOC, RTF qua LibreOffice). Thanh tiêu đề (Lưu, Hoàn tác, Làm lại, Tìm, In, tên tài liệu, chế độ Chỉnh sửa/Chỉ xem), ribbon 11 thẻ dựng lười (cộng thẻ ngữ cảnh Đầu trang & Chân trang khi sửa đầu/chân trang), hộp chữ, chữ nghệ thuật và ảnh nổi kéo thả/đổi cỡ/xoay, cắt ảnh ngay trên trang, mốc cột bảng trên thước, bộ sưu tập kiểu, thước ngang (kéo lề trang, thụt lề đoạn) và dọc, thanh trái (tìm kiếm, điều hướng, tiêu đề, nhận xét, ảnh thu nhỏ trang) và khung phải (chữ, đoạn văn, bảng, hình ảnh, hình vẽ, trang — tự đổi theo con trỏ), trang giấy chia trang có khoảng hở, đường lưới, thanh trạng thái (trang, số từ, ngôn ngữ, chế độ xem, thanh trượt thu phóng 50–300%). Vẽ tay (bút mực, bút chì, dạ quang, tẩy, đường, hình chữ nhật, tròn, mũi tên — vẽ lại được), thuộc tính tài liệu và cờ chỉ đọc lưu vào DOCX, xoay/lật ảnh, thụt lề/khoảng cách đoạn ngay trên ribbon, Công cụ bảng (vẽ/tẩy bảng, chuyển văn bản ↔ bảng, chèn bảng tính, menu chuột phải đầy đủ, tách ô, căn dọc, cài đặt nâng cao), Công cụ AI (tóm tắt, viết lại, dịch, giải thích, tạo văn bản — chỉ gửi khi bạn bấm): font, cỡ, màu, tô sáng, chỉ số trên/dưới, đổi hoa/thường, chổi định dạng, danh sách, giãn dòng, tô nền đoạn, sắp xếp đoạn, kiểu tiêu đề, bảng, ảnh, liên kết, ký hiệu, ngày giờ, đường kẻ, chú thích hình/bảng, hình vẽ, SmartArt, biểu đồ, chữ nghệ thuật (sửa lại được), nhận xét lưu vào DOCX, phương trình Word (OMML), trường (PAGE, DATE…), điều khiển nội dung (hộp kiểm, danh sách, ngày, văn bản), hộp chữ, văn bản từ file, khổ giấy/lề/hướng/màu trang, đầu/chân trang, số trang, mục lục tự động, đếm từ, so sánh văn bản, khóa chỉnh sửa, chế độ đọc, bố cục web, ngăn điều hướng, bảo vệ mắt, công cụ dọn văn bản, tìm/thay thế, in, xuất PDF |
| **MiniSpreadsheet** | XLSX, XLSM, CSV (XLS, ODS qua LibreOffice). Ribbon 11 thẻ, 174 hàm tính được, tên vùng, bảng, lọc và lọc nâng cao, sắp xếp nhiều cột, định dạng có điều kiện, kiểm tra dữ liệu, tổng phụ, hợp nhất, tìm mục tiêu, kịch bản, bảng tổng hợp tĩnh, 12 loại biểu đồ, ảnh, hình, hộp chữ, phương trình, bình luận, bảo vệ, cố định và chia khung, xem trước khi in, ngắt trang, xuất PDF, so sánh hai bảng tính, hoàn tác cho cả thao tác cấu trúc |
| **MiniPresentation** | PPTX (PPT, ODP qua LibreOffice). Ribbon 13 thẻ và 4 thẻ theo đối tượng, sửa chữ ngay trên slide, 142 hình, bảng, 15 loại biểu đồ, SmartArt, chữ nghệ thuật, phương trình, vẽ tay, video và âm thanh nhúng, 12 chủ đề, 10 kiểu chuyển slide, 11 hoạt ảnh (vào, nhấn mạnh, thoát, đường chuyển động) lưu đúng chuẩn PowerPoint, phần, slide ẩn, trang ghi chú, trình chiếu có màn hình diễn giả, diễn tập, trình chiếu tùy chỉnh, bình luận, so sánh, khóa đối tượng, mật khẩu chỉnh sửa, xuất PDF/ảnh/tờ phát |
| **MiniPDF** | Xem, tìm, chép chữ; sửa chữ gốc và hình ảnh, thêm chữ, ảnh, liên kết; chèn, xóa, xoay, cắt, sắp xếp, ghép, tách trang; số trang, đầu/chân trang, hình mờ, nền; tô sáng, ghi chú, hình vẽ, con dấu; tạo và điền biểu mẫu; mật khẩu và quyền AES-256; xóa hẳn nội dung nhạy cảm; ký số bằng .p12/.pfx và kiểm tra chữ ký; chuyển sang/từ Word, Excel, PowerPoint, ảnh, văn bản, HTML; OCR khi có Tesseract; nén; hoàn tác cho mọi thay đổi |
| **MiniAI** | Tùy chọn, **tắt mặc định**. Endpoint tương thích OpenAI (OpenAI, LM Studio, Ollama…). Tóm tắt, viết lại, giải thích, hỗ trợ công thức Excel, phân tích bảng tính, tạo nội dung slide. Chỉ gửi khi bạn bấm, và luôn hỏi xác nhận kèm số ký tự và máy chủ nhận |

## 1. Chạy từ mã nguồn

Cần Python 3.11 64-bit trở lên (đã kiểm thử 3.11 và 3.13; không hỗ trợ 3.10).

```bat
cd MiniOffice
py -3.11 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

Mở file ngay khi khởi động: `python app.py "D:\Tai lieu\bao cao.docx"`.

Trên Linux/macOS thay `.venv\Scripts\activate` bằng `source .venv/bin/activate`.

### LibreOffice (tùy chọn)

Không bắt buộc. Nếu cài [LibreOffice](https://www.libreoffice.org/download/), MiniOffice tự tìm
(registry, Program Files, PATH) hoặc bạn chỉ đường dẫn `soffice.exe` trong **Cài đặt → LibreOffice**.
Nó bổ sung: mở/lưu DOC, RTF, PPT, ODS; nhập XLS giữ định dạng; xuất PDF cho bảng tính và xuất PDF
slide chất lượng cao. LibreOffice chạy ẩn, với hồ sơ tạm riêng, không có mạng.

## 1b. Ngôn ngữ / Language

**Cài đặt → Chung → Ngôn ngữ / Language** chọn Tiếng Việt hoặc English; MiniOffice hỏi khởi động lại để áp dụng.
Có thể ép ngôn ngữ khi chạy bằng biến môi trường `MINIOFFICE_LANG=en` (hoặc `vi`).
Chuỗi gốc viết bằng tiếng Việt trong mã nguồn và đi qua hàm `tr()`; bản dịch tiếng Anh ở
`minioffice/i18n/en.py`. `python tools/i18n_keys.py` liệt kê chuỗi chưa dịch, và `tests/test_i18n.py`
báo lỗi nếu còn chuỗi chưa dịch hoặc sai trường `{...}`.

## 2. Kiểm thử tự động

```bat
pip install -r requirements-dev.txt
python tests\data\generate_test_data.py   :: tạo lại bộ dữ liệu (đã có sẵn trong tests\data)
python -m pytest
```

503 bài kiểm thử: mở → đọc → sửa → lưu file mới → mở lại → so sánh → kiểm tra mất dữ liệu cho
DOCX (đơn giản, bảng, ảnh, phức hợp có header/footer, footnote, hyperlink), XLSX nhiều sheet,
XLSX công thức + biểu đồ + ảnh, XLSM có VBA, PPTX nhiều slide, PPTX có ảnh, PDF nhiều trang,
DOC/RTF/XLS/PPT (khi có LibreOffice), CSV, TXT, file hỏng/rỗng/giả mạo, file lớn
(50.000 dòng XLSX, 3.000 đoạn DOCX, 300 trang PDF), cùng giao diện (cửa sổ chính, các tab),
bấm thử **từng nút và từng mục menu** của Ribbon MiniWriter, khởi động ứng dụng bằng cả hai ngôn ngữ, mô phỏng đổi sang English trong Cài đặt rồi gõ chữ
ở Writer/Sheet/Slides, mở từng mẫu và lưu, thu phóng, thước kẻ và các khung cài đặt; với giao diện 1.4: chuyển cả 11 thẻ (dựng lười,
chiều cao không đổi), thu gọn ribbon, mở/đóng từng khung trái/phải, chia trang khi đổi kích thước, thanh trượt thu phóng, đường lưới,
mọi lệnh "Chưa làm" đều hiện giải thích và không đổi tài liệu, thuộc tính tài liệu và cờ chỉ đọc lưu/mở lại DOCX, vẽ tay chèn và
mở lại, xoay ảnh, trả lời/xóa nhận xét, Công cụ AI không tự gửi, nhãn tiếng Anh của 11 thẻ; công cụ bảng 1.5: bỏ chọn kiểu Tiêu đề,
chuyển văn bản ↔ bảng, chèn bảng tính, vẽ/tẩy bảng, chọn/chèn/xóa/gộp/tách ô, căn dọc, cài đặt nâng cao lưu và mở lại DOCX, chú thích bảng;
chèn đối tượng 1.6: vẽ đủ 142 hình, 37 bố cục SmartArt và 15 loại biểu đồ (cả dữ liệu lạ), thư viện hình và "Dùng gần đây", menu SmartArt/biểu đồ,
nhập số liệu từ CSV, ảnh trong SmartArt lưu/mở lại DOCX, menu chuột phải của ảnh (xoay, cắt, cắt theo tỷ lệ/elip, kích thước thực,
thay ảnh, lưu thành ảnh, căn, chú thích), văn bản thay thế và liên kết của ảnh lưu/mở lại DOCX; trang 1.7: sửa đầu/chân trang ngay
trên trang và thẻ ngữ cảnh, trang đầu khác/chẵn lẻ khác lưu/mở lại DOCX, hộp chữ nổi (gõ, kéo, đổi cỡ, xoay, xóa, hoàn tác), chữ nghệ
thuật nổi, sắp xếp lớp/sao chép/dán, ảnh cùng dòng ↔ hình nổi, tay nắm đổi cỡ ảnh, cắt ảnh trên trang, Lấp đầy/Vừa khít, hình nổi
lưu/mở lại DOCX và có trong PDF, mốc cột bảng trên thước, tay nắm di chuyển/đổi cỡ bảng.
Với MiniSpreadsheet 1.10 (`tests/test_spreadsheet_ui.py`, `tests/test_spreadsheet_features.py`): chuột và bàn phím thật trên 11 thẻ, chọn vùng,
sửa ô, thanh công thức, tab trang tính, menu chuột phải, kéo cột, đổi chế độ sáng/tối; 222 công thức có kết quả đối chiếu với LibreOffice.
Với MiniPDF 1.12 (`tests/test_pdf_ui.py`, `tests/test_pdf_features.py`): từng nhóm lệnh qua giao diện thật, lưu rồi mở lại để kiểm tra, trang xoay 0/90/180/270.
`pytest -m "not slow"` bỏ qua các bài file lớn.

## 3. Build EXE và bộ cài (trên Windows)

Cần **Python 3.11 64-bit** (3.12, 3.13 cũng được). **Python 3.10 không dùng được**: pymupdf 2.2,
pillow 13 và platformdirs 4.15 không có bản cho 3.10, nên `pip install` dừng giữa chừng và bản build
thiếu PySide6 (lỗi "No module named 'PySide6'").

Cách đơn giản nhất, mở PowerShell **thường** (không "Run as administrator"):

```bat
cd C:\duong\dan\MiniOffice
build\build_windows.bat --installer      :: -> dist\MiniOffice-Setup.exe
```

File `.bat` tự tìm Python 3.11/3.12/3.13 qua lệnh `py`, tạo môi trường riêng `.venv`, cài đủ thư viện
vào đó rồi build, nên không đụng tới Python khác trên máy. Làm tay thì tương đương:

```bat
py -3.11 -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements-dev.txt
.venv\Scripts\python.exe build\build_exe.py --installer
```

`build_exe.py` kiểm tra trước phiên bản Python và từng thư viện; thiếu gì nó dừng ngay và in đúng lệnh
cần chạy. Tùy chọn khác: `--backend nuitka` (cần trình biên dịch C), `--clean`, `--no-smoke`.
PowerShell có thể tô đỏ dòng log của PyInstaller ("NativeCommandError"): đó chỉ là log in ra stderr,
không phải lỗi.

- Inno Setup 6: https://jrsoftware.org/isdl.php (script: `installer\MiniOffice.iss`).
- Script build tự chạy thử bản build một lần (khởi động rồi thoát) và báo dung lượng.
- Bộ cài: cài cho người dùng hiện tại (không cần quyền admin, có thể chọn cài cho mọi người),
  shortcut Start Menu, shortcut Desktop (tùy chọn), gỡ cài đặt, không cần Python, không cần
  internet. Gỡ cài đặt giữ lại dữ liệu người dùng trong `%LOCALAPPDATA%\MiniOffice`.
- Nếu không có LibreOffice, trang cuối bộ cài giải thích nó thêm gì và tải ở đâu (không tự mở web).

## 4. Dữ liệu và bảo mật

Thư mục dữ liệu: `%LOCALAPPDATA%\MiniOffice\MiniOffice\` (đổi bằng biến môi trường `MINIOFFICE_HOME`).

| File | Nội dung |
|---|---|
| `config.json` | Cài đặt (không chứa API key) |
| `secrets.bin` | API key, mã hóa bằng Windows DPAPI (chỉ tài khoản Windows của bạn giải mã được) |
| `minioffice.db` | SQLite: lịch sử tài liệu, danh sách bản sao lưu |
| `backups\` | Bản sao lưu tự động trước khi ghi đè tài liệu (mặc định giữ 10 bản/tài liệu) |
| `logs\` | Nhật ký; API key và header Authorization bị che |

- Không gửi dữ liệu tài liệu ra ngoài. Phần mềm không có telemetry, không kiểm tra cập nhật.
  Kết nối mạng duy nhất là MiniAI, chỉ khi bạn bật, bấm gửi và xác nhận.
- Không thực thi macro. File XLSM được giữ nguyên `vbaProject.bin` khi lưu lại XLSM.
- Không tự tải plugin, không tự mở URL: mọi liên kết đều hỏi trước.
- Ghi file an toàn: ghi ra file tạm cùng thư mục rồi thay thế nguyên tử; file cũ được sao lưu trước.
- File không đáng tin: kiểm tra định dạng theo nội dung (không tin phần mở rộng), chống zip-bomb,
  giới hạn kích thước, từ chối đường dẫn thiết bị (`\\.\`, `CON`, `NUL`…), báo lỗi rõ ràng với file hỏng.

## 5. Giới hạn tương thích (nói thật)

MiniOffice **không** tương thích 100% với Microsoft Office. Mỗi khi mở hoặc lưu, nó cho bạn
biết phần nào sửa được, phần nào được giữ nguyên nhưng không sửa được, phần nào bị chuyển đổi hoặc
mất (menu **Công cụ → Thông tin tương thích của tài liệu**). Trước khi lưu sang định dạng làm mất dữ liệu, nó cảnh báo.

- **Writer — giao diện 1.4**: các lệnh *Chưa làm* (Theo dõi thay đổi/Chấp nhận/Từ chối, chữ chạy quanh hình
  (vuông/sát/xuyên/trên-dưới — hình nổi chỉ đặt Trước chữ hoặc Sau chữ), gộp hình, sửa điểm, chú thích chân trang/cuối mới, trích dẫn, tài liệu tham khảo, tham chiếu chéo, chỉ mục, đặt mật khẩu, xem nhiều
  trang cạnh nhau, kiểm tra chính tả, bật/tắt và cài đặt tiện ích) có nút trên ribbon nhưng chỉ hiện giải thích. Vẽ diễn ra trong khung
  vẽ rồi chèn thành hình (chưa vẽ trực tiếp lên trang). Nút thu nhỏ/phóng to/đóng là của khung cửa sổ Windows.
- **Writer — hình nổi 1.7**: hộp chữ lưu thành hộp chữ thật của Word (phông, cỡ, đậm/nghiêng/gạch chân, màu, căn lề theo từng đoạn chữ); chữ nghệ thuật, hình
  vẽ, SmartArt, biểu đồ lưu thành ảnh nổi (chỉ MiniOffice sửa lại được nội dung). Ảnh đã cắt lưu thành ảnh mới: sau khi đóng và mở lại
  file thì không lấy lại được phần đã cắt. Hộp chữ/hình nổi của Word không phải do MiniOffice tạo vẫn là ô giữ chỗ (giữ nguyên khi lưu).
- **Writer — bảng & hộp chữ 1.8**:
  - Chiều cao hàng tối thiểu hiển thị bằng khoảng trống thêm dưới chữ. File DOCX nhận chiều cao hàng thật.
  - Công thức trong bảng là kết quả tĩnh, không phải trường tự cập nhật.
  - Kiểu bảng MiniOffice được ghi thành màu nền, viền và định dạng chữ trực tiếp, không phải kiểu bảng của Word. Tên kiểu không được
    nhớ sau khi mở lại file.
  - Chưa làm: hướng chữ dọc trong ô, chữ chạy quanh hình, nối hộp chữ, nhóm đối tượng.
  - Viền chữ và bóng chữ của hộp chữ chỉ MiniOffice hiển thị; Word thấy chữ thường.
- **Writer — cột, số dòng, ngắt từ, định dạng ảnh 1.9**:
  - Văn bản chia cột được hiển thị bằng một bảng không viền (chữ chảy và tự cân giữa các ô, mỗi trang một hàng). Lưu DOCX thành
    section liên tục có `w:cols` như Word; section cột do Word tạo được đọc lại thành cột. Cột có ngắt cột thủ công của Word được
    cân lại theo cách của MiniOffice. Bảng/hình nổi bên trong vùng chia cột chưa được hỗ trợ (cột chỉ nhận đoạn văn).
  - Ngắt từ dùng từ điển Pyphen (đi kèm bản cài). Chỗ ngắt có thể khác Word đôi chút. Ngắt từ tự động không được ghi vào chữ của
    file; file chỉ nhận cờ `w:autoHyphenation` để Word tự ngắt. Tiếng Việt không bị ngắt.
  - Hiệu ứng ảnh được "nướng" vào ảnh khi lưu (Word thấy đúng hình ảnh, nhưng không phải hiệu ứng ảnh của Word nên không chỉnh
    lại được trong Word). Đặt lại ảnh lấy lại ảnh gốc trong phiên làm việc; sau khi mở lại file, ảnh đã định dạng là ảnh gốc mới.
  - Chưa làm: Bố cục ảnh (ảnh → SmartArt). Bộ sưu tập Kiểu ảnh đã bỏ ở 1.9.1.
- **Writer (DOCX)**: header/footer có ảnh/bảng, style, numbering, section, footnote, field, SmartArt,
  biểu đồ, equation, textbox, comment… được giữ nguyên khi lưu lại DOCX, nhưng không sửa được trong
  MiniWriter (hiển thị dưới dạng ô giữ chỗ). Tracked changes được giữ ở dạng hiện tại, không duyệt được.
  Lưu TXT/HTML làm mất định dạng (có cảnh báo). DOC/RTF cần LibreOffice.
- **MiniSpreadsheet**: công thức luôn được giữ (không thay bằng giá trị). Hàm chưa hỗ trợ tính toán vẫn được giữ và hiển thị giá trị
  đã lưu từ Excel; chưa tính tham chiếu kiểu `Table1[Cột]`, công thức mảng động và phép giao vùng bằng dấu cách. Hình, hộp chữ, phương trình do MiniSpreadsheet chèn
  được lưu thành ảnh (chỉ MiniOffice sửa lại được nội dung). Hình khối/hộp chữ do Excel vẽ, sparkline và slicer có thể mất khi lưu
  (có cảnh báo khi mở). PivotTable của Excel được giữ nguyên nhưng không sửa được; "Bảng tổng hợp" của MiniSpreadsheet là bảng tĩnh.
  Các lệnh *Thử nghiệm* (dấu chấm cam trên biểu tượng) và *Chưa làm* (biểu tượng mờ, vòng tròn xám) đều nói rõ giới hạn khi rê chuột
  hoặc khi bấm. Bảng tính trên 300.000 ô: thao tác cấu trúc (chèn/xóa hàng cột, sắp xếp) không hoàn tác được. XLS không có LibreOffice:
  chỉ đọc giá trị (ô báo lỗi để trống); ODS và lưu XLS cần LibreOffice. XLSM: macro không bao giờ chạy; lưu sang XLSX sẽ bỏ macro (có cảnh báo).
- **Slides**: hiển thị trong MiniOffice là gần đúng (do MiniOffice tự vẽ); file lưu lại giữ nguyên
  slide master, theme, animation, transition, biểu đồ, SmartArt, media. Biểu đồ/SmartArt/media hiện
  là ô giữ chỗ trên canvas. Xuất PDF chính xác nhất khi có LibreOffice. PPT cần LibreOffice.
- **PDF**: sửa chữ theo từng dòng hoặc đoạn, các dòng khác không tự dàn lại; chuyển sang Word/Excel/PowerPoint không giữ được mọi bố cục;
  chứng thư trong USB token chưa dùng được. Danh sách đủ: [docs/MINIPDF.md](docs/MINIPDF.md), mục 7.
- **AI**: chất lượng phụ thuộc mô hình bạn chọn; bạn tự chịu chi phí API.

## 6. Cấu trúc mã nguồn

```
MiniOffice/
  app.py                    điểm khởi chạy
  minioffice/
    app.py                  khởi tạo QApplication
    core/                   paths, config, logger, database (SQLite), file_manager (lưu an toàn)
    services/               backup, recent files, tìm kiếm file
    office_compatibility/   format_detector, document_importer, document_exporter,
                            conversion_manager (LibreOffice), compatibility_checker, loss_warning
    modules/                writer, sheet, slides, pdf, ai (nạp lười khi cần)
      writer/
        widget.py           WriterTab: bộ điều khiển soạn thảo (Editor Controller)
        commands/           Command, Status, CommandManager (nút → lệnh → bộ điều khiển → mô hình tài liệu)
        ribbon/             một lớp RibbonTab cho mỗi thẻ (file_tab.py … ai_tab.py) + ribbon_bar.py
        header/             thanh tiêu đề MiniOffice
        sidebar/            thanh trái (tìm kiếm, điều hướng, tiêu đề, nhận xét, trang)
        chrome.py           khung thuộc tính phải, thước kẻ, bộ sưu tập kiểu
        drawing.py          khung vẽ tay (thẻ Vẽ)
        docx_reader/writer  đọc/ghi DOCX (python-docx + lxml)
      sheet/                (MiniSpreadsheet)
        widget.py           SheetTab: ghép các phần giao diện và nối với bộ điều khiển
        model.py            QAbstractTableModel trên openpyxl; history.py: hoàn tác
        commands/           danh mục lệnh (catalog.py) và SheetCommands
        controllers/        mỗi nhóm việc một bộ điều khiển (ô, định dạng, công thức, dữ liệu, chèn, trang in, bảo vệ...)
        ribbon/             một mô-đun cho mỗi thẻ (file_tab.py … ai_tab.py), menus.py, ribbon_bar.py
        header/ formula_bar/ sidebar/ statusbar/   các vùng giao diện
        workspace/          lưới (QTableView + delegate), tiêu đề hàng/cột, tab trang tính, menu chuột phải, lớp đối tượng nổi
        dialogs/            hộp thoại; resources/icons.py: biểu tượng tự vẽ
        formula.py, functions.py, numfmt.py, condfmt.py, filters.py, printing.py   bộ máy tính, định dạng, lọc, in
      pdf/                  (MiniPDF)
        widget.py           PdfTab: ghép các vùng giao diện
        commands/ controllers/ ribbon/ header/ navigation/ properties/ workspace/ statusbar/ dialogs/
        pdf_io, content, textedit, pages, annots, forms, security, signatures, ocr, convert_in, convert_out   bộ máy PDF
    ui/                     main_window, dashboard, theme, document_tab, dialogs
  assets/icons/             biểu tượng (vẽ bằng tools/make_icon.py)
  tests/                    pytest + tests/data (dữ liệu kiểm thử thật)
  build/build_exe.py        build EXE
  installer/MiniOffice.iss  bộ cài Inno Setup
  docs/HUONG_DAN_SU_DUNG.md hướng dẫn sử dụng
  docs/WRITER_COMMANDS.md   bảng trạng thái mọi lệnh MiniWriter (python tools/command_report.py docs/WRITER_COMMANDS.md)
  docs/SPREADSHEET_COMMANDS.md  trạng thái mọi lệnh MiniSpreadsheet (python tools/command_report.py --sheet docs/SPREADSHEET_COMMANDS.md)
  docs/MINIPDF.md           báo cáo kỹ thuật MiniPDF
  docs/PDF_COMMANDS.md      trạng thái mọi lệnh MiniPDF (python tools/command_report.py --pdf docs/PDF_COMMANDS.md)
```

## 7. Giấy phép và miễn trừ trách nhiệm

Copyright (C) 2026 Các tác giả MiniOffice.

MiniOffice là phần mềm tự do theo **GNU Affero General Public License phiên bản 3** (AGPL-3.0-only), toàn văn trong [LICENSE](LICENSE).
Bạn được dùng, sửa và chia sẻ. Khi phát hành lại, hoặc cho người khác dùng bản đã sửa qua mạng, bạn phải cung cấp mã nguồn theo cùng
giấy phép. Tài liệu bạn tạo bằng MiniOffice là của bạn.

Đây là dự án thử nghiệm, tác giả không nhằm mục đích thương mại và không chịu trách nhiệm khi bạn sử dụng: xem [DISCLAIMER.txt](DISCLAIMER.txt).
Câu này nói về mục đích của tác giả, không phải điều kiện thêm vào AGPLv3.

Thư viện đi kèm và giấy phép của từng thư viện: [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md). Hai thư viện quyết định việc chọn
AGPLv3 là PyMuPDF (AGPL-3.0) và Qt Charts (GPL-3.0).

**Khi đưa bản EXE hoặc bộ cài cho người khác:** build bằng `build/build_exe.py` (nó chép sẵn các tệp giấy phép vào bản build), điền địa chỉ kho mã
vào `SOURCE_URL` trong `minioffice/__init__.py`, và công khai đúng mã nguồn của phiên bản đó.

MiniOffice không liên kết với Microsoft, ONLYOFFICE, WPS Office, Nitro, Adobe hay The Document Foundation.
