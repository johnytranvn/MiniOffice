# Changelog

## 1.12.1 - 2026-12-24

- **Mã nguồn mở theo GNU AGPLv3** (AGPL-3.0-only): thêm `LICENSE`, `DISCLAIMER.txt` (dự án thử nghiệm, phi thương mại, không bảo hành, không chịu
  trách nhiệm) và `THIRD_PARTY_NOTICES.md`, cả hai bằng tiếng Việt và tiếng Anh; thêm thư mục `licenses`.
- Mục Giới thiệu hiện bản quyền, giấy phép và miễn trừ trách nhiệm. Bộ cài hiện tuyên bố này trước khi cài.
- `build_exe.py` chép giấy phép của MiniOffice và của từng thư viện vào bản EXE.
- Sửa thông tin giấy phép: Qt Charts theo GPL-3.0, không phải LGPL.
- Thay thư viện xlrd bằng python-calamine (MIT) khi đọc `.xls` lúc không có LibreOffice, vì một phần xlrd mang điều khoản quảng cáo không dùng chung
  được với AGPLv3. Ô gộp nay được giữ; ô báo lỗi (#N/A...) để trống. Các tính năng khác không đổi so với 1.12.0.

## 1.12.0 - 2026-12-24

- **MiniPDF từ trình xem thành trình sửa PDF**, làm trong mô-đun `modules/pdf` sẵn có: thanh tiêu đề, ribbon 13 thẻ, bảng trái (ảnh nhỏ kéo thả, dấu trang,
  tệp đính kèm, nhận xét), bảng thuộc tính theo đối tượng, thanh trạng thái, giao diện sáng và tối, tiếng Việt và tiếng Anh.
- 160 lệnh nối với bộ điều khiển: 140 Hoạt động, 20 Thử nghiệm, 0 Chưa làm. Danh sách: `docs/PDF_COMMANDS.md`.
- Sửa chữ gốc và hình ảnh, thêm chữ, ảnh, liên kết; quản lý trang; số trang, đầu/chân trang, hình mờ, nền; chú thích lưu trong PDF; biểu mẫu.
- Mật khẩu và quyền AES-256, xóa hẳn nội dung nhạy cảm (có kiểm tra lại), ký số thật bằng `.p12/.pfx` và kiểm tra chữ ký, dọn thông tin ẩn.
- Chuyển PDF sang Word, Excel, PowerPoint, ảnh, văn bản, HTML và ngược lại; OCR khi máy có Tesseract; nén PDF. Tác vụ nặng chạy nền, hủy được.
- Hoàn tác và làm lại cho mọi thay đổi của PDF. Nút PDF ở trang bắt đầu nay tạo PDF trống.
- Nút chọn tròn trong giao diện tối nay có viền rõ (trước đây nút chưa chọn gần như không thấy).
- Thư viện mới: pyHanko, pyhanko-certvalidator (MIT), cryptography (Apache-2.0/BSD).
- Tài liệu mới: `docs/MINIPDF.md`. Kiểm thử mới: `tests/test_pdf_ui.py`, `tests/test_pdf_features.py`.

## 1.11.0 - 2026-12-24

- **MiniSlides nay là MiniPresentation**, giao diện làm lại hoàn toàn trong mô-đun `modules/slides` sẵn có (không tạo dự án mới, không đổi thư viện):
  thanh tiêu đề, ribbon 13 thẻ và 4 thẻ theo đối tượng (mỗi thẻ một mô-đun, dựng lười, thu gọn được), ngăn slide, vùng thiết kế dựng bằng
  QGraphicsView, ghi chú, bảng thuộc tính bên phải, menu chuột phải, thanh trạng thái, giao diện sáng và tối, tiếng Việt và tiếng Anh.
- 370 lệnh nối với bộ điều khiển: 334 Hoạt động, 26 Thử nghiệm, 10 Chưa làm. Danh sách: `docs/PRESENTATION_COMMANDS.md`.
- Sửa chữ ngay trên slide; 142 hình, bảng, 15 loại biểu đồ, SmartArt, chữ nghệ thuật, phương trình, vẽ tay, video và âm thanh nhúng, liên kết.
- 12 chủ đề, 10 kiểu chuyển slide, 11 hoạt ảnh lưu theo chuẩn PowerPoint; trình chiếu có màn hình diễn giả, bút, laser, diễn tập, trình chiếu tùy chỉnh.
- Bình luận, so sánh hai bản, khóa đối tượng, mật khẩu chỉnh sửa (không mã hóa), kiểm tra thông tin riêng tư. Phần, slide ẩn, dùng lại slide.
- Mở và lưu ODP (cần LibreOffice). Trợ lý AI có thêm 10 tác vụ cho slide; AI vẫn tắt mặc định và chỉ gửi khi bạn bấm Gửi.
- Sửa lỗi cũ: bản trình chiếu 16:9 mới tạo có khung tiêu đề và nội dung cao bằng 0 nên chữ dồn lên mép trên. Tệp đã tạo bằng bản cũ được sửa khi mở.
- Sửa lỗi cũ: tệp mới tạo mang tên tác giả của thư viện python-pptx.
- `tr()` nhận ngữ cảnh sau dấu `##` để một từ tiếng Việt có nhiều bản dịch.
- Kiểm thử mới: `tests/test_presentation_ui.py`, `tests/test_presentation_features.py`.

## 1.10.0 - 2026-12-23

- **MiniSheet nay là MiniSpreadsheet**, giao diện làm lại hoàn toàn trong mô-đun `modules/sheet` sẵn có (không tạo mô-đun song song, không đổi thư viện):
  thanh tiêu đề, ribbon 11 thẻ (mỗi thẻ một mô-đun, dựng lười, thu gọn được), hộp tên và thanh công thức, tab trang tính, menu chuột phải theo
  ô/hàng/cột/vùng/đối tượng, thanh trái (Điều hướng, Tìm kiếm, Trang tính, Cấu trúc, Vùng đã đặt tên, Bình luận), bảng thuộc tính phải
  (Ô, Bảng, Biểu đồ, Hình ảnh, Hình dạng), thanh trạng thái, giao diện sáng và tối.
- 247 lệnh nối với bộ điều khiển: 214 Hoạt động, 25 Thử nghiệm, 8 Chưa làm. Danh sách: `docs/SPREADSHEET_COMMANDS.md`.
- Lưới: chọn nhiều vùng, kéo điền, kéo hàng/cột, cố định và chia khung, bảng, nút lọc, định dạng có điều kiện, đối tượng nổi kéo và đổi cỡ được,
  xem ngắt trang và bố cục trang. Cột có độ rộng mặc định tự nới khi số không vừa.
- Bộ tính: 174 hàm (trước đây khoảng 40), tên vùng, dò ô nguồn/phụ thuộc, tính từng bước, tự động/thủ công.
- Hoàn tác nay áp dụng cho cả thao tác cấu trúc: chèn/xóa hàng cột, sắp xếp, gộp ô, trang tính, đối tượng.
- Mở và lưu ODS (cần LibreOffice). Xem trước khi in, vùng in, tiêu đề in, ngắt trang, xuất PDF không cần LibreOffice.
- Trợ lý AI có thêm 7 tác vụ cho bảng tính; AI vẫn tắt mặc định và chỉ gửi khi bạn bấm Gửi.
- Kiểm thử mới: `tests/test_spreadsheet_ui.py`, `tests/test_spreadsheet_features.py`. Hai bài trong `tests/test_sheet.py` dùng VLOOKUP làm ví dụ
  "hàm chưa hỗ trợ" được đổi sang AGGREGATE vì VLOOKUP nay đã tính được.

## 1.9.1 - 2026-12-19

- Bỏ bộ sưu tập **Kiểu ảnh** (14 kiểu) khỏi thẻ Định dạng ảnh theo yêu cầu. Nhóm còn lại đổi tên thành "Viền và hiệu ứng" (Viền ảnh,
  Hiệu ứng ảnh, Bố cục ảnh).
- Sửa treo: cạnh mềm và phát sáng mất 16–45 giây trên ảnh cỡ ảnh chụp (bộ lọc Min/Max của Pillow với nhân lớn). Nay dùng làm mờ +
  ngưỡng, dưới 0,25 giây. Xóa nền (2,8 → 0,3 giây) và hiệu ứng Nét cọ (5,3 → 0,2 giây) cũng nhanh hơn.
- Bấm chọn một ảnh thì thẻ **Định dạng ảnh** hiện ra và được mở luôn, không cần bấm vào thẻ. Ribbon đang thu gọn thì vẫn giữ thu gọn.

## 1.9.0 - 2026-12-19

- **Bố cục → Cột** nay hoạt động (trước đây Chưa làm): Một/Hai/Ba cột, cột trái hẹp, cột phải hẹp, Thêm cột... (1–6 cột, đường kẻ
  giữa, độ rộng/khoảng cách từng cột, phạm vi áp dụng). Chữ chảy từ cột này sang cột kia theo trang, cột cuối tự cân, gõ/xóa thì
  chảy lại ngay, Ctrl+Z hoàn tác đúng thao tác người dùng. Tab, Backspace/Delete ở mép cột, mũi tên lên/xuống đi qua các cột.
  Lưu/mở DOCX bằng section `w:cols`; xuất TXT/HTML/ODT trở về một cột.
- **Bố cục → Số dòng** nay hoạt động: Liên tục, Bắt đầu lại mỗi trang, mỗi phần, Bỏ đánh số đoạn hiện tại, Tùy chọn (bắt đầu từ,
  cách chữ, đếm cách). Hiện trong trình soạn thảo, khi in và xuất PDF; lưu/mở DOCX (`w:lnNumType`, `w:suppressLineNumbers`).
- **Bố cục → Ngắt từ** nay hoạt động: Tự động, Thủ công..., Tùy chọn (ngắt cả chữ HOA, độ dài từ tối thiểu, ngôn ngữ). Dùng dấu
  gạch nối mềm, chỉ hiện ở cuối dòng; tiếng Việt không bị ngắt; Tìm kiếm và đếm từ bỏ qua dấu gạch nối mềm. Lưu DOCX dạng cờ
  `w:autoHyphenation`, gạch nối thủ công dạng `w:softHyphen`. Thêm thư viện `pyphen==0.19.0`.
- **Thẻ ngữ cảnh mới "Định dạng ảnh" (Picture Format)**: chỉ hiện khi chọn một ảnh (cùng dòng hoặc nổi), tự ẩn khi bỏ chọn.
  Xóa nền, Hiệu chỉnh (làm nét/mềm, lưới độ sáng × tương phản), Màu (bão hòa, nhiệt độ màu, tô màu lại), 9 hiệu ứng nghệ thuật,
  Độ trong suốt, Nén ảnh, Đổi ảnh, Đặt lại ảnh; 14 kiểu ảnh, Viền ảnh, Hiệu ứng ảnh (bóng đổ, phản chiếu, phát sáng, cạnh mềm,
  hình dạng); Văn bản thay thế; Vị trí, Ngắt dòng, lớp, Căn, Xoay; Cắt theo tỷ lệ, kích thước cm, Khóa tỷ lệ; hộp thoại Tùy chọn
  hiệu chỉnh ảnh có xem trước. Thẻ Định dạng hình nay chỉ hiện cho hộp chữ/hình vẽ, không hiện cho ảnh.
- 12 bài kiểm thử mới (`tests/test_layout_picture.py`).

## 1.8.2 - 2026-12-19

- Thanh thẻ của ribbon nay trải hết chiều ngang cửa sổ (các thẻ vẫn xếp từ trái sang). Trước đây thanh thẻ chỉ rộng bằng các thẻ
  có lúc mở, nên khi "Thiết kế bảng", "Bố cục bảng" hay "Định dạng hình" hiện ra, chúng bị đẩy ra sau mũi tên cuộn. Mũi tên cuộn
  chỉ còn xuất hiện khi cửa sổ thật sự hẹp hơn tổng độ rộng các thẻ. Áp dụng cho ribbon của mọi mô-đun.

## 1.8.1 - 2026-12-19

- Thẻ "Thiết kế bảng" và "Bố cục bảng" ẩn mặc định, chỉ hiện khi con trỏ ở trong bảng và tự ẩn khi ra ngoài bảng. Nay chúng cũng tự
  cập nhật sau khi xóa bảng, hoàn tác hay làm lại, và khi mở file.

## 1.8.0 - 2026-12-19

- **Bảng nâng cao — thẻ ngữ cảnh "Thiết kế bảng"** (hiện khi con trỏ ở trong bảng):
  - Tùy chọn kiểu bảng: Hàng tiêu đề, Hàng tổng, Hàng xen kẽ, Cột đầu tiên, Cột cuối cùng, Cột xen kẽ.
  - 10 kiểu bảng riêng của MiniOffice (lưới thường, lưới nhạt, không viền, tối giản 3 đường, tiêu đề xanh dương/cam/xanh lá/xám,
    sọc xanh đậm, sọc xanh ngọc) và Xóa kiểu bảng. Kiểu tô nền ô, kẻ viền và làm đậm/đổi màu chữ hàng tiêu đề; đổi tùy chọn thì
    bảng tự tô lại.
  - Tô nền ô (bảng màu, Không tô nền). Đường viền: kiểu nét (liền, gạch, chấm, đôi, gạch chấm), độ dày (¼–6 pt), Màu bút,
    Đường viền ▾ (dưới, trên, trái, phải, không viền, tất cả, ngoài, trong, ngang trong, dọc trong) cho các ô đang chọn,
    **Chổi kẻ viền** (bấm gần cạnh ô để kẻ cạnh đó, Esc để thoát).
  - Viền được lưu theo từng ô.
- **Thẻ ngữ cảnh "Bố cục bảng"**:
  - Chọn ▾, Xem đường lưới (lưới chấm cho ô không viền, không in ra), Thuộc tính.
  - Vẽ bảng, Tẩy; Xóa ▾, chèn hàng trên/dưới, chèn cột trái/phải; Gộp ô, Tách ô, **Tách bảng**.
  - **Chiều cao hàng tối thiểu** và **chiều rộng cột** (cm), Tự khớp ▾ (theo nội dung / theo cửa sổ / độ rộng cố định),
    **Phân bố đều hàng** (trước đây Chưa làm), Phân bố đều cột.
  - Căn chữ 9 vị trí trong ô; Lề ô (lề mặc định 4 cạnh và khoảng cách giữa các ô).
  - **Sắp xếp** theo cột (văn bản hoặc số, tăng/giảm, bỏ qua hàng tiêu đề), Lặp lại hàng tiêu đề, Chuyển thành văn bản.
  - **Công thức** (*thử nghiệm*): =SUM/AVERAGE/MIN/MAX/COUNT/PRODUCT(ABOVE|LEFT). Hiểu số kiểu Việt (1.234,5) và kiểu Anh.
    Kết quả là chữ, không tự cập nhật.
- **Hộp thoại "Thuộc tính bảng"** (thay cho hộp thoại cũ, mở từ nút Thuộc tính hoặc menu chuột phải). Gồm các thẻ:
  - Bảng: chiều rộng ưu tiên %/cm, tự khớp, căn, thụt lề trái, lề ô mặc định, khoảng cách ô, hàng tiêu đề lặp lại.
  - Hàng: chiều cao tối thiểu, lặp làm tiêu đề.
  - Cột: chiều rộng.
  - Ô: lề riêng, căn ngang/dọc.
  - Viền & nền: sơ đồ bấm từng cạnh, mẫu Không/Tất cả/Ngoài/Trong, áp dụng cho ô chọn hoặc cả bảng, nền ô, nền bảng.
  - Văn bản thay thế: tiêu đề, mô tả.
- DOCX của bảng:
  - Ghi: w:tcBorders theo ô, w:trHeight (atLeast), w:tblInd, w:tblCellMar 4 cạnh, w:tcMar, w:tblLook, w:tblCaption/w:tblDescription.
  - Đọc lại được, kể cả viền từng ô và viền không đều của bảng làm bằng Word.
  - Chiều cao hàng hiển thị bằng khoảng trống thêm dưới chữ (Qt không có chiều cao hàng); khoảng trống này không ghi vào file.
- **Hộp chữ nâng cao — thẻ ngữ cảnh "Định dạng hình"** (hiện khi chọn hộp chữ, chữ nghệ thuật, hình hoặc ảnh nổi):
  - Kiểu hình: 12 mẫu, gồm chuyển màu và bo góc đổ bóng.
  - Tô hình ▾: màu, không tô, chuyển màu dọc/ngang/tỏa tròn, độ trong suốt.
  - Viền hình ▾: màu, không viền, độ dày, nét đứt.
  - Hiệu ứng hình ▾: bóng đổ góc dưới phải / phía dưới / mờ xung quanh, bo tròn góc.
  - Kiểu chữ nghệ thuật cho chữ trong hộp: 6 mẫu, Màu chữ, Viền chữ, Bóng chữ.
  - Chữ: Hướng chữ (ngang, xoay 90°, 270°), Căn chữ trên/giữa/dưới, Lề chữ, **Tự giãn theo chữ**.
  - Văn bản thay thế; Vị trí ▾ (9 vị trí trên trang); Ngắt dòng ▾; Đưa lên/xuống một lớp hoặc trên/dưới cùng.
  - **Ngăn chọn**: danh sách đối tượng, chọn, ẩn/hiện, đổi thứ tự. Đối tượng ẩn không in, lưu bằng docPr hidden.
  - Căn, Xoay ▾; Kích thước (chiều cao/rộng cm).
- **Hộp thoại "Hộp chữ - Cài đặt nâng cao"** (thay hộp thoại cũ). Gồm các thẻ:
  - Kích thước (khóa tỷ lệ, tự giãn).
  - Vị trí.
  - Bao quanh chữ (cùng dòng / trước / sau chữ).
  - Xoay.
  - Nền & đường viền (không tô / màu đơn / chuyển màu, màu thứ hai, hướng, độ trong suốt, viền, độ dày, kiểu nét, bóng đổ, bo góc).
  - Hộp chữ (lề chữ 4 cạnh, hướng chữ, căn dọc).
  - Văn bản thay thế.
- DOCX của hộp chữ: a:gradFill, độ trong suốt, a:prstDash, roundRect, a:effectLst (outerShdw/glow), lề chữ, vert/vert270,
  spAutoFit, title, hidden. Đã kiểm bằng LibreOffice: hộp chữ hiện đúng màu chuyển, nét đứt, bóng, chữ dọc. Hình vẽ (shape) cũng dùng
  được tô chuyển màu, nét đứt và bóng đổ.
- *Chưa làm* (bấm để xem giải thích): hướng chữ dọc trong ô bảng, chữ chạy vòng quanh hình (vuông/sát/trên và dưới), nối chữ giữa các
  hộp (Tạo liên kết), nhóm đối tượng. Chữ xoay 90°/270° hiện ngang trong lúc gõ, xoay lại khi gõ xong.
- 285 bài kiểm thử.

## 1.7.2 - 2026-12-19

- Sửa lỗi ứng dụng tự thoát khi gõ trong hộp chữ: một phím mà ô nhập của hộp chữ không dùng (phím chức năng, tổ hợp Ctrl/Alt chưa
  gán, phím đặc biệt của bộ gõ) bị chuyển qua lại giữa hộp chữ và trang mãi không dừng.
- Hộp chữ có định dạng chữ: khi đang gõ trong hộp, các nút của thẻ Trang đầu (phông chữ, cỡ chữ, tăng/giảm cỡ, đậm, nghiêng, gạch
  chân, gạch ngang, màu chữ, căn trái/giữa/phải/đều, Ctrl+B/I/U) áp dụng cho đoạn chữ đang bôi đen trong hộp; thẻ Trang đầu hiện đúng
  định dạng tại con trỏ của hộp. Khi chỉ chọn hộp (chưa vào sửa), định dạng áp dụng cho toàn bộ chữ trong hộp. Định dạng được lưu vào
  DOCX (mỗi đoạn chữ một kiểu riêng trong hộp chữ thật của Word) và đọc lại, kể cả khi sửa trong Word. Bấm nút trên ribbon không làm
  thoát chế độ sửa hộp chữ.
- 273 bài kiểm thử.

## 1.7.1 - 2026-12-19

- Sửa: khi gõ chữ trong hộp chữ nổi, hình hộp chữ vẽ đè lên ô nhập nên không thấy con trỏ và chữ vừa gõ, trông như gõ rất chậm.
  Nay trong lúc sửa chỉ hiện ô nhập (viền nét đứt) với con trỏ và chữ đang gõ.
- Sửa: bấm nút trên ribbon hay mở menu làm hộp chữ thoát chế độ sửa. Nay chỉ thoát khi bấm ra ngoài trang, nhấn Esc hoặc chuyển sang
  ô nhập khác; nếu con trỏ bàn phím quay về trang thì phím gõ vẫn vào hộp chữ. Gõ phím khi hộp chữ đang được chọn sẽ viết tiếp vào cuối.
- 271 bài kiểm thử.

## 1.7.0 - 2026-12-19

- Trang soạn thảo hiển thị lề thật: lề trên/dưới là vùng đầu trang/chân trang của mỗi trang, chữ đầu/chân trang hiện mờ ngay trên trang.
- **Đầu trang & Chân trang**: nhấp đúp vào lề trên/dưới (hoặc Chèn → Đầu & chân trang) để sửa ngay trên trang, có đường viền nét đứt và
  nhãn "Đầu trang"/"Chân trang". Thẻ ngữ cảnh **Đầu trang & Chân trang** hiện ra khi đang sửa: Đầu & chân trang ▾ (sửa, xóa, hộp
  thoại), Số trang ▾, Ngày & giờ ▾ (tự cập nhật hoặc cố định), Trường ▾ (trang, tổng số trang, ngày, giờ, tiêu đề, tác giả, tên file),
  Đầu trang cách mép trên / Chân trang cách mép dưới (cm), Trang đầu khác, Trang chẵn lẻ khác, Đóng (hoặc Esc). Lưu DOCX bằng trường
  thật của Word (PAGE, NUMPAGES, DATE, TIME, TITLE, AUTHOR, FILENAME), đầu/chân trang riêng cho trang đầu và trang chẵn, khoảng cách
  đầu/chân trang; đọc lại được. *Chưa làm*: chèn ảnh vào đầu/chân trang, Liên kết với phần trước (MiniWriter soạn một phần duy nhất).
- **Hộp chữ nổi** (Chèn → Hộp chữ ▾: có viền, tô nền, nhấn mạnh, không viền): gõ chữ ngay trong hộp; bấm để chọn, kéo để di chuyển,
  kéo 8 ô vuông để phóng to/thu nhỏ (chữ tự xuống dòng theo khung), kéo chấm tròn để xoay (Shift: bước 15°), phím mũi tên để dịch
  (Ctrl: 1 px), Delete để xóa, Ctrl+Z để hoàn tác, Enter/F2 hoặc nhấp đúp để sửa chữ. Lưu DOCX thành **hộp chữ thật của Word**
  (Word, LibreOffice sửa được chữ) kèm ảnh dự phòng. Khung chữ cũ (bảng 1 ô) vẫn còn trong menu.
- **Chữ nghệ thuật nổi**: chèn nổi trên trang, kéo để di chuyển, kéo góc để phóng to/thu nhỏ giữ tỷ lệ, xoay; nhấp đúp để sửa.
- Menu chuột phải của hình nổi: Sửa nội dung, Cắt, Sao chép, Dán, Xóa; Sắp xếp ▸ (lên trên cùng, xuống dưới cùng, lên/xuống một lớp);
  Căn chỉnh ▸ (trái, giữa, phải, trên, giữa dọc, dưới theo lề trang); Kiểu ngắt dòng ▸ (Cùng dòng chữ, Trước chữ, Sau chữ); Xoay ▸
  (90°, lật ảnh); Chèn chú thích; Lưu thành ảnh; Cài đặt nâng cao của hình (vị trí cm so với lề/mép trang/đoạn văn, kích thước, góc
  xoay, kiểu ngắt dòng, văn bản thay thế). *Chưa làm* (bấm để xem giải thích): Gộp hình, Liên kết trên hình nổi, Sửa điểm, chữ chạy quanh
  hình (vuông, sát, xuyên qua, trên và dưới).
- Ảnh cùng dòng chữ: bấm để chọn → 8 ô vuông kéo đổi kích thước (góc giữ tỷ lệ, Shift để kéo tự do); Kiểu ngắt dòng → Trước chữ/Sau chữ
  biến ảnh (và hình vẽ, SmartArt, biểu đồ) thành hình nổi kéo thả được, và ngược lại.
- **Cắt ảnh ngay trên trang** (chuột phải → Cắt ▸ Cắt, Chèn → Hình ảnh ▾ → Cắt ảnh đang chọn, hoặc nút Cắt trong khung Cài đặt hình ảnh):
  cả ảnh hiện mờ, phần giữ lại có vạch cắt đen; kéo vạch để cắt, kéo ảnh để dời trong khung, Enter áp dụng, Esc hủy. Ảnh gốc được giữ
  để cắt lại (lấy lại phần đã bỏ) cho tới khi đóng file. **Lấp đầy** (ảnh phủ kín khung) và **Vừa khít** (cả ảnh nằm trong khung).
- DOCX: hình nổi lưu thành wp:anchor (Trước chữ/Sau chữ, vị trí, góc xoay, thứ tự lớp), đọc lại được; ảnh nổi kiểu Trước/Sau chữ trong file
  Word được mở thành hình nổi kéo thả được, phần còn lại của XML gốc (hiệu ứng, vùng cắt) được giữ khi lưu. In và xuất PDF có hình nổi.
  Lưu TXT/HTML khi có hình nổi sẽ báo hình nổi không được giữ.
- **Bảng**: khi con trỏ trong bảng, thước ngang hiện mốc từng cột — kéo mốc để nới/thu hẹp cột (cột bên cạnh bù lại; mốc cuối đổi chiều rộng
  bảng). Tay nắm ✥ ở góc trên trái: bấm để chọn cả bảng, kéo thả để di chuyển bảng tới đoạn khác (Ctrl+Z để hoàn tác). Ô vuông ở góc dưới
  phải: kéo để thu nhỏ/phóng to cả bảng.
- 270 bài kiểm thử (thêm 12 cho đầu/chân trang, hình nổi, cắt ảnh, bảng và lưu/mở lại DOCX).

## 1.6.0 - 2026-12-19

- Chèn → Hình vẽ ▾ thành thư viện 142 hình (vẽ bằng mã riêng) chia 8 nhóm: Hình cơ bản, Mũi tên khối, Toán học, Lưu đồ, Sao và
  băng rôn, Chú thích, Nút, Đường kẻ; thêm nhóm Dùng gần đây. Hộp thoại Hình vẽ liệt kê hình theo nhóm có biểu tượng. Hình đã lưu
  bằng bản cũ vẫn mở và sửa được.
- Chèn → SmartArt ▾: menu theo 9 nhóm (Danh sách, Quy trình, Chu trình, Phân cấp, Quan hệ, Ma trận, Kim tự tháp, Hình ảnh, Khác),
  mỗi nhóm là lưới ảnh thu nhỏ; 37 bố cục (trước đây 5). Bố cục Hình ảnh cho chọn ảnh từng mục, lưu trong DOCX và mở lại được.
- Chèn → Biểu đồ ▾: menu theo 6 nhóm có ảnh thu nhỏ, 15 loại (cột/thanh nhóm-chồng-100%, đường, đường có điểm, đường cong, vùng,
  vùng chồng, tròn, vành khuyên, phân tán, phân tán có đường nối). Tùy chọn mới: chú giải (trên/dưới/trái/phải/ẩn), nhãn dữ liệu,
  đường lưới, tên trục, 6 bảng màu, Nhập từ bảng tính (XLSX/XLSM/CSV, không chạy macro). Biểu đồ "bar" của bản cũ vẫn vẽ là biểu đồ cột.
- Menu chuột phải của ảnh: Cắt, Sao chép, Dán, In vùng chọn; Sắp xếp ▸, Căn chỉnh ▸, Gộp hình ▸, Kiểu ngắt dòng ▸, Xoay ▸; Chèn chú
  thích; Lưu thành ảnh; Liên kết; Cắt ▸ (cắt ảnh bằng khung kéo có tỷ lệ, cắt nhanh 1:1/4:3/16:9/3:4, cắt elip); Kích thước thực;
  Thay ảnh ▸ (từ file, bộ nhớ tạm); Cài đặt nâng cao của hình ảnh (kích thước, giữ tỷ lệ, văn bản thay thế). Chưa làm (mục mờ, bấm
  để xem giải thích): Sắp xếp lớp, Gộp hình, các kiểu ngắt dòng khác "Cùng dòng chữ" — MiniWriter chưa có hình nổi.
- DOCX: lưu và đọc văn bản thay thế (tiêu đề, mô tả) của ảnh; liên kết trên ảnh được lưu thành w:hyperlink và đọc lại.
- Sửa: khung xem trước trong hộp thoại Hình vẽ/SmartArt/Biểu đồ có thể bị cắt mất phần phải khi mở lần đầu.
- 258 bài kiểm thử (thêm 11 cho thư viện hình, SmartArt, biểu đồ và menu ảnh).

## 1.5.0 - 2026-12-19

- Sửa: bộ sưu tập kiểu (Thường, Tiêu đề 1–3) có thể sáng nhiều nút cùng lúc và không bỏ chọn được. Nay chỉ sáng kiểu của
  đoạn đang đứng; bấm lại kiểu Tiêu đề đang áp dụng thì đoạn trở về Thường.
- Bảng — Chèn → Bảng ▾: lưới chọn kích thước, Chèn bảng tùy chỉnh..., Vẽ bảng (thử nghiệm: vẽ khung, hàng, cột trong khung vẽ, độ
  rộng cột theo đường kẻ), Tẩy bảng (thử nghiệm: bấm ô để gộp với ô bên phải, Shift+bấm với ô bên dưới), Chuyển văn bản thành bảng
  (Tab, phẩy, chấm phẩy hoặc ký tự khác), Chuyển bảng thành văn bản, Chèn bảng tính (trang tính đầu của XLSX/XLSM/CSV, không chạy macro).
- Menu chuột phải của bảng: Cắt, Sao chép, Dán, In vùng chọn; Chọn ▸ (ô, hàng, cột, bảng); Chèn ▸ (hàng trên/dưới, cột trái/phải);
  Xóa ▸ (hàng, cột, bảng); Gộp ô; Tách ô... (tách được cả ô chưa gộp, tự thêm đường lưới); Phân bố đều cột; Căn chữ trong ô ▸
  (trên, giữa, dưới); Chèn chú thích (Bảng N: ngay dưới bảng); Màu nền ô; Cài đặt nâng cao của bảng (chiều rộng tự động/%/cm, căn
  bảng, độ dày và màu viền, lề trong ô, khoảng cách ô, hàng tiêu đề lặp lại, nền bảng); Chuyển bảng thành văn bản; Thêm nhận xét;
  Cài đặt nâng cao của đoạn văn; Định dạng theo kiểu ▸. Chưa làm (nút nói rõ): Phân bố đều hàng, Xoay chữ 90°/270°.
- DOCX: bảng tạo hoặc sửa trong MiniWriter lưu độ rộng, căn bảng, viền, lề ô, độ rộng cột, hàng tiêu đề lặp lại và căn dọc ô;
  khi mở file Word, MiniWriter đọc căn bảng, bảng không viền, hàng tiêu đề và căn dọc ô.
- Khung Cài đặt bảng bên phải thêm: Chọn bảng, Phân bố đều cột, Căn giữa theo chiều dọc, Tách ô..., Cài đặt nâng cao, Chèn chú thích.
- 247 bài kiểm thử (thêm 15 cho bảng và bộ sưu tập kiểu).

## 1.4.0 - 2026-12-18

- MiniWriter dựng lại giao diện theo bố cục kiểu ONLYOFFICE Document Editor — chỉ tái tạo giao diện bằng Python + PySide6,
  thương hiệu MiniOffice, không dùng máy chủ/mã nguồn/logo/tài nguyên của ONLYOFFICE:
  - Thanh tiêu đề: logo MiniOffice (vẽ bằng mã), Lưu, Hoàn tác, Làm lại, Tìm, In, tên tài liệu, chế độ Chỉnh sửa/Chỉ xem,
    nút thu gọn ribbon.
  - Ribbon 11 thẻ, mỗi thẻ một lớp `RibbonTab` trong `modules/writer/ribbon/`: Tệp, Trang đầu, Chèn, Vẽ, Bố cục, Tham chiếu,
    Cộng tác, Bảo vệ, Xem, Tiện ích, Công cụ AI. Thẻ dựng khi mở lần đầu; chiều cao ribbon cố định (tính lại khi đổi giao diện).
  - Kiến trúc lệnh: nút → `Command` → `CommandManager` → `WriterTab` (bộ điều khiển) → tài liệu. Mỗi lệnh có trạng thái
    Hoạt động / Thử nghiệm (chấm cam) / Chưa làm (mờ, vòng xám, bấm chỉ hiện giải thích). Bảng trạng thái sinh tự động:
    `docs/WRITER_COMMANDS.md` (125 hoạt động, 5 thử nghiệm, 21 chưa làm).
  - Thanh trái: Tìm kiếm (kết quả trực tiếp), Điều hướng (tiêu đề, bảng, đối tượng, liên kết, nhận xét), Tiêu đề, Nhận xét,
    Trang (ảnh thu nhỏ). Khung phải: Chữ, Đoạn văn, Bảng, Hình ảnh, Hình vẽ, Trang — tự đổi theo vị trí con trỏ.
  - Vùng soạn thảo chia trang thật (khoảng hở xám giữa các trang), dấu góc lề, đường lưới 5 mm.
  - Thanh trạng thái: ngôn ngữ văn bản, nút Chính tả (chưa làm, nói rõ), thanh trượt thu phóng.
- Tính năng mới: thẻ Vẽ (khung vẽ tay: bút mực, bút chì, dạ quang, tẩy, đường, chữ nhật, tròn, mũi tên; lưu trong DOCX, nhấp đúp
  để vẽ tiếp); Thuộc tính tài liệu (tiêu đề, tác giả, chủ đề, từ khóa, ghi chú → core properties DOCX); Hạn chế chỉnh sửa (cờ chỉ
  đọc documentProtection trong DOCX, không mật khẩu); Bảo mật tài liệu; Trả lời/Xóa nhận xét tại con trỏ; thụt lề và khoảng cách
  đoạn ngay trên thẻ Bố cục; xoay/lật ảnh; Đường viền (thử nghiệm); Công cụ AI thêm Dịch và Tạo văn bản (vẫn tắt mặc định,
  chỉ gửi khi bấm Gửi và xác nhận); Tệp → Gần đây, Mới từ mẫu.
- Sửa lỗi: di chuyển con trỏ từ tiêu đề sang đoạn thường có thể làm bộ sưu tập kiểu áp kiểu Tiêu đề cho đoạn đó;
  màu chữ trong bộ sưu tập kiểu không đổi khi chuyển sáng/tối.
- 232 bài kiểm thử (thêm 28 cho giao diện mới).

## 1.3.0 - 2026-12-18

- MiniWriter — thẻ **Chèn** làm lại đầy đủ theo bố cục quen thuộc (tự thiết kế, không dùng tài nguyên của ONLYOFFICE/WPS/Microsoft):
  - Trang trống, Ngắt ▾ (trang, dòng), Bảng ▾, Hình ảnh ▾ (file, bộ nhớ tạm).
  - Hình vẽ ▾ (20 hình), SmartArt ▾ (5 bố cục), Biểu đồ ▾ (cột/đường/tròn, nhập số liệu), Chữ nghệ thuật ▾ (6 kiểu):
    hộp thoại có xem trước, nhấp đúp để sửa lại; lưu trong DOCX dưới dạng ảnh kèm thông số trong mô tả ảnh nên vẫn sửa lại được
    sau khi mở lại file.
  - Nhận xét: thêm/sửa/xóa, tô vàng chữ có nhận xét, khung Nhận xét ở thanh phải; đọc và ghi nhận xét thật của Word
    (tên, thời gian), lưu lại không bị nhân đôi nhận xét cũ.
  - Đầu & chân trang ▾ (sửa, xóa đầu trang, xóa chân trang); Số trang ▾: đầu/chân trang × trái/giữa/phải, kiểu "Trang 1 / N"
    (trường PAGE + NUMPAGES), hiện đúng khi in/xuất PDF. File cũ (số trang "giữa/phải chân trang") vẫn đọc đúng.
  - Hộp chữ ▾ (khung một ô), Văn bản từ file (chèn nội dung file khác kèm định dạng, ảnh, nhận xét), Trường ▾ (8 trường Word).
  - Phương trình ▾ (Alt+=): cú pháp gõ nhanh + nút chèn mẫu, 8 công thức mẫu, xem trước; lưu thành phương trình Word gốc (OMML);
    phương trình có sẵn trong file Word nay được vẽ ra (trước đây chỉ là ô giữ chỗ) và sửa được.
  - Ký hiệu ▾ (22 ký hiệu hay dùng + bảng đầy đủ). Điều khiển nội dung ▾: hộp kiểm, danh sách thả xuống, chọn ngày, văn bản thuần
    (điều khiển thật của Word, bấm để chọn/nhập giá trị); điều khiển trong file Word cũng dùng được.
  - Trường đơn giản (fldSimple) trong file Word hiển thị như chữ thay vì ô giữ chỗ.
  - Chưa làm: Chữ hoa đầu đoạn (Drop Cap) — lý do ghi trong hướng dẫn.
- Sửa lỗi hiển thị: dấu "&" trong nhãn nút (ví dụ "Date & time", "Header & Footer") bị Qt ẩn đi.
- 204 bài kiểm thử (thêm 30 cho thẻ Chèn: phương trình, đối tượng vẽ, nhận xét, số trang, văn bản từ file, bấm hộp kiểm...).

## 1.2.0 - 2026-12-18

- Giao diện mới, gọn và sáng (tự thiết kế, không dùng logo hay tài nguyên của ONLYOFFICE/WPS/Microsoft):
  - Tab tài liệu nằm trên cùng, tab đầu là trang bắt đầu MiniOffice; mỗi tab có biểu tượng theo loại tài liệu.
    Menu Tệp/Chỉnh sửa/Xem/Công cụ/Trợ giúp nằm trong nút ☰ ở góc phải (phím tắt vẫn giữ nguyên), cạnh nút Trợ lý AI và nút sáng/tối.
  - Trang bắt đầu có thanh bên trái: Trang chủ, Mở, Mẫu, Cài đặt, Giới thiệu. Trang chủ có thẻ "Tạo mới"
    (Văn bản, Bảng tính, Trình chiếu, PDF), tài liệu gần đây và vùng kéo thả file có nút "Mở file".
  - 8 mẫu có sẵn, tạo tài liệu mới chưa lưu: Công văn hành chính (thể thức VN, lề 2-2-3-1,5 cm), Thư công việc, Báo cáo,
    Biên bản cuộc họp, Sơ yếu lý lịch, Ngân sách tháng (công thức tự tính), Danh sách công việc, Bài trình bày 6 trang.
- MiniWriter:
  - Thanh truy cập nhanh: Lưu, In, Hoàn tác, Làm lại. Ribbon gọn (bỏ tên nhóm, thân ribbon bo góc); nhãn nút không còn bị cắt
    ("P...h"), trang ribbon rộng hơn cửa sổ thì cuộn ngang.
  - Bộ sưu tập kiểu: Thường, Tiêu đề 1, 2, 3 hiển thị xem trước, tự đánh dấu kiểu của đoạn đang đứng.
  - Thước ngang: kéo mép vùng trắng để đổi lề trái/phải, kéo tam giác để đổi thụt lề trái, dòng đầu, thụt phải. Thước dọc theo cuộn trang.
    Bật/tắt ở Xem → Thước kẻ.
  - Khung trái: Tìm và thay thế, Ngăn điều hướng, Thống kê. Khung phải: Cài đặt đoạn văn (giãn dòng, khoảng cách, thụt lề, căn lề),
    Cài đặt bảng (chèn/xóa hàng cột, gộp/tách ô, màu nền ô), Cài đặt hình ảnh (rộng/cao, giữ tỷ lệ), Cài đặt trang
    (khổ giấy, hướng, lề, màu trang, đầu/chân trang).
  - Thanh trạng thái: Trang x/y, số từ (bấm để xem thống kê), dòng/cột, nút Bố cục trang / Bố cục web / Chế độ đọc, thu phóng
    50–300% (nút −/+, menu mức, Vừa chiều rộng, Vừa trang, Ctrl + lăn chuột, Ctrl+Alt+= / Ctrl+Alt+- / Ctrl+0). Thu phóng chỉ đổi cách hiển thị,
    không đổi tài liệu, bản in hay PDF.
  - Chèn bảng xong con trỏ nằm ở ô đầu tiên.
- Lỗi "chuyển sang English thì không gõ được, nút bị mờ": không tái hiện được trên máy kiểm thử (Linux, chế độ offscreen):
  ở English, Writer/Sheet/Slides đều gõ được và không nút nào bị vô hiệu. Đã sửa những điểm có thể gây ra hiện tượng này trên Windows:
  khi đổi ngôn ngữ và khởi động lại, phiên bản mới chỉ được mở sau khi phiên bản cũ đã thoát hẳn, và cửa sổ mới được đưa lên trước,
  nhận bàn phím; biểu tượng nút đậm hơn. Thêm kiểm thử mô phỏng đúng tình huống: chọn English trong Cài đặt (file cấu hình),
  khởi động, gõ chữ ở Writer/Sheet/Slides và kiểm tra không có nút nào bị mờ.
- Sửa chuỗi chưa dịch: "Ghim", "Cao:", "Trường (field)".

## 1.1.0 - 2026-12-17

- Giao diện song ngữ Tiếng Việt / English: chọn trong Cài đặt → Chung → "Ngôn ngữ / Language" (áp dụng sau khi khởi động lại, có nút khởi động lại ngay). Toàn bộ ~780 chuỗi giao diện đã dịch; kiểm thử tự động báo lỗi nếu có chuỗi chưa dịch.
- MiniWriter có thanh Ribbon 7 thẻ: Trang đầu, Chèn, Bố cục trang, Tham chiếu, Xem lại, Xem, Công cụ.
  - Trang đầu: dán chỉ văn bản, chổi định dạng, tăng/giảm cỡ chữ, đổi chữ hoa/thường, xóa định dạng, chỉ số trên/dưới, bảng màu tô sáng và màu chữ, kiểu danh sách (chấm, vòng, vuông, 1/a/A/i/I), giãn dòng, khoảng cách đoạn, tô nền đoạn, sắp xếp đoạn A→Z theo thứ tự tiếng Việt, hiện ký tự định dạng, hộp thoại Đoạn văn, nút Tiêu đề 1/2/3.
  - Chèn: trang trống, ngắt trang, bảng chọn nhanh kích thước, hình ảnh, liên kết, đầu/chân trang, số trang, ngày giờ, ký hiệu, đường kẻ ngang, chú thích hình/bảng tự đánh số.
  - Bố cục trang: lề (mẫu sẵn, gồm mẫu văn bản hành chính VN, và ô nhập trực tiếp), hướng giấy, khổ giấy (A3, A4, A5, B5, Letter, Legal, tùy chỉnh), màu trang. Trang soạn thảo hiển thị đúng khổ và lề.
  - Tham chiếu: mục lục tự động 1–3 cấp có số trang, cập nhật, xóa; chú thích hình/bảng và đánh số lại.
  - Xem lại: đếm từ (số trang khi in, từ, ký tự, đoạn), so sánh văn bản với file khác, khóa chỉnh sửa.
  - Xem: bố cục trang / bố cục web, chế độ đọc, toàn màn hình (F11), ngăn điều hướng theo tiêu đề, chế độ bảo vệ mắt.
  - Công cụ: xóa đoạn trống, xóa khoảng trắng thừa, đổi ngắt dòng thành ngắt đoạn, xuất PDF, in, Trợ lý AI.
- DOCX lưu đúng: khổ giấy, hướng, lề, màu trang, tô nền đoạn, bỏ tô sáng, đầu/chân trang và số trang (trường PAGE), mục lục có dấu chấm dẫn. Đầu/chân trang có hình ảnh/bảng của file gốc được giữ nguyên và không bị ghi đè.
- In và xuất PDF của MiniWriter theo đúng khổ giấy, lề, đầu/chân trang và số trang; thanh trạng thái hiện "Trang x/y".

## 1.0.0 - 2026-12-17

Phiên bản đầu tiên.

- MiniHub: trang chủ, tài liệu gần đây (SQLite, ghim, tìm), tìm file trong thư mục, tab, giao diện sáng/tối, cài đặt, bật/tắt phân hệ, kéo thả file.
- MiniWriter: DOCX/TXT/HTML (DOC/RTF qua LibreOffice), định dạng chữ và đoạn, danh sách, ảnh, bảng, liên kết, tìm/thay thế, in, xuất PDF/ODT; giữ nguyên các phần DOCX không sửa được.
- MiniSheet: XLSX/XLSM/XLS/CSV, nhiều trang tính, định dạng, gộp ô, sắp xếp, lọc, công thức (37 hàm), biểu đồ cột/đường/tròn, hoàn tác; giữ công thức và macro VBA (không chạy).
- MiniSlides: PPTX (PPT qua LibreOffice), thêm/xóa/nhân bản/sắp xếp slide, bố cục, ảnh, hình, hộp chữ, ghi chú, trình chiếu, xuất PDF.
- MiniPDF: xem, thu phóng, tìm, gộp, tách, trích, xoay, in, xuất ảnh, PDF có mật khẩu.
- MiniAI: tùy chọn, tắt mặc định, endpoint tương thích OpenAI, xác nhận trước mỗi lần gửi, API key mã hóa DPAPI.
- Office Compatibility Engine: nhận dạng định dạng theo nội dung, báo cáo tương thích, cảnh báo mất dữ liệu trước khi lưu, chuyển đổi qua LibreOffice.
- An toàn: ghi nguyên tử, sao lưu trước khi ghi đè, che API key trong log, không chạy macro, không tự mở URL, chống zip-bomb.
- 135 bài kiểm thử pytest với dữ liệu Office thật; script build EXE (PyInstaller/Nuitka) và bộ cài Inno Setup.
