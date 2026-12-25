# Hướng dẫn sử dụng MiniOffice Personal 1.12.1

> MiniOffice là dự án thử nghiệm, phi thương mại, cung cấp nguyên trạng và không bảo hành. Bạn tự chịu rủi ro khi sử dụng; hãy giữ bản sao của
> tài liệu quan trọng. Giấy phép: GNU AGPLv3. Chi tiết trong `DISCLAIMER.txt` và `LICENSE`.

## Cài đặt

1. Chạy `MiniOffice-Setup.exe`. Không cần quyền quản trị, không cần internet, không cần Python.
2. Chọn có tạo biểu tượng ngoài Desktop hay không. Biểu tượng trong Start Menu luôn được tạo.
3. (Tùy chọn) Cài LibreOffice nếu bạn hay làm việc với file `.doc`, `.rtf`, `.ppt` hoặc cần xuất PDF từ bảng tính.
4. Gỡ cài đặt: Settings → Apps → MiniOffice Personal → Uninstall. Dữ liệu của bạn (lịch sử, cài đặt,
   bản sao lưu) ở `%LOCALAPPDATA%\MiniOffice` không bị xóa; xóa thư mục đó nếu muốn dọn hẳn.

## Trang chủ (MiniHub)

Tab đầu tiên (MiniOffice) là trang bắt đầu. Mỗi tài liệu mở thành một tab ở hàng trên cùng; góc phải có nút
Trợ lý AI, nút giao diện sáng/tối và nút **☰** chứa menu Tệp, Chỉnh sửa, Xem, Công cụ, Trợ giúp.

Thanh bên trái của trang bắt đầu:

- **Trang chủ**: thẻ **Tạo mới** (Văn bản, Bảng tính, Trình chiếu, PDF trống), danh sách tài liệu gần đây
  và vùng kéo thả. Thả file vào vùng nét đứt (hoặc bất kỳ đâu trong cửa sổ) để mở, hoặc bấm **Mở file**.
- **Mở**: toàn bộ tài liệu gần đây, ô tìm theo tên, bộ lọc loại, **Tìm trong thư mục** (liệt kê tài liệu Office/PDF trong
  một thư mục), nút **Duyệt tìm file...**. Nhấp đúp để mở, chuột phải để ghim, mở thư mục chứa hoặc xóa khỏi danh sách.
- **Mẫu**: bấm một mẫu để tạo tài liệu mới chưa lưu: Công văn hành chính (thể thức Việt Nam), Thư công việc, Báo cáo,
  Biên bản cuộc họp, Sơ yếu lý lịch, Ngân sách tháng, Danh sách công việc, Bài trình bày cơ bản.
- **Cài đặt** (Ctrl+,): giao diện sáng/tối, ngôn ngữ, số tài liệu gần đây, sao lưu, LibreOffice, trợ lý AI,
  bật/tắt từng phân hệ, xóa lịch sử.
- **Giới thiệu**: phiên bản, thư viện dùng, LibreOffice, thư mục dữ liệu.

## Ngôn ngữ

**Cài đặt → Chung → Ngôn ngữ / Language**: chọn Tiếng Việt hoặc English, bấm Lưu, rồi chọn khởi động lại.

## MiniWriter

Từ bản 1.4, MiniWriter có bố cục kiểu trình soạn thảo web hiện đại (tham khảo cách sắp xếp của ONLYOFFICE Document Editor,
nhưng toàn bộ giao diện được viết lại bằng Python + PySide6, dùng thương hiệu MiniOffice; không dùng máy chủ, mã nguồn,
logo hay hình ảnh của ONLYOFFICE). Từ trên xuống:

- **Thanh tiêu đề**: logo MiniOffice, Lưu, Hoàn tác, Làm lại, Tìm, In, tên tài liệu (có dấu ● khi chưa lưu), ô chọn chế độ
  **Chỉnh sửa / Chỉ xem**, nút ⌃ thu gọn ribbon. Các nút thu nhỏ/phóng to/đóng là của khung cửa sổ Windows.
- **Ribbon 11 thẻ** (cộng các thẻ ngữ cảnh Đầu trang & chân trang, Thiết kế bảng, Bố cục bảng, Định dạng hình, Định dạng ảnh chỉ hiện khi cần): Tệp, Trang đầu, Chèn, Vẽ, Bố cục, Tham chiếu, Cộng tác, Bảo vệ, Xem, Tiện ích, Công cụ AI. Thẻ chỉ được dựng
  khi mở lần đầu (khởi động nhanh); mọi thẻ cao bằng nhau nên chuyển thẻ không làm cửa sổ nhảy. Nhấp đúp tên thẻ để thu gọn.
- **Trạng thái nút**: nút bình thường là đã làm xong; nút có **chấm cam** là *Thử nghiệm* (làm được một phần, di chuột để đọc phần
  nào chưa có); nút **mờ có vòng xám** là *Chưa làm* — bấm vào chỉ hiện thông báo giải thích, không làm gì với tài liệu.
  Danh sách đầy đủ: [WRITER_COMMANDS.md](WRITER_COMMANDS.md) (sinh tự động từ mã).
- **Thanh trái** (bấm biểu tượng để mở, bấm lần nữa để đóng): 🔍 Tìm kiếm (gõ là tìm, danh sách kết quả, bấm để nhảy tới),
  Điều hướng (tiêu đề, bảng, hình và đối tượng, liên kết, nhận xét), ¶ Tiêu đề (cây tiêu đề — cũng là Xem → Ngăn điều hướng),
  💬 Nhận xét (thêm, sửa, xóa, xóa tất cả), Trang (ảnh thu nhỏ các trang như khi in, bấm để tới trang).
- **Khung thuộc tính phải**: Chữ (phông, cỡ, B/I/U/S, màu, tô sáng, xóa định dạng), Đoạn văn, Bảng, Hình ảnh, Hình vẽ (sửa hình
  vẽ/SmartArt/biểu đồ/chữ nghệ thuật/hình vẽ tay), Trang. Khi đang mở, khung tự chuyển theo vị trí con trỏ (trong bảng → Bảng,
  cạnh ảnh → Hình ảnh, cạnh hình vẽ → Hình vẽ).
- **Vùng soạn thảo**: trang giấy trắng theo đúng khổ và lề trên nền xám, **chia trang có khoảng hở giữa các trang**, góc lề được
  đánh dấu, thước ngang/dọc, cuộn và thu phóng. Xem → Đường lưới hiện lưới 5 mm (không in).
- **Thanh trạng thái**: Trang x/y, số từ · ký tự (bấm để xem thống kê), dòng/cột, ngôn ngữ văn bản (đoán từ nội dung),
  Chính tả (chưa có từ điển — nút nói rõ), ba chế độ xem, nút −/+, mức thu phóng và **thanh trượt thu phóng** 50–300%.

- **Thước kẻ**: kéo mép vùng trắng của thước ngang để đổi lề trái/phải; kéo tam giác trên (dòng đầu), tam giác dưới bên trái
  (thụt lề trái) hoặc tam giác dưới bên phải (thụt lề phải) để đổi thụt lề các đoạn đang chọn. Ẩn/hiện ở **Xem → Thước kẻ**.
- Thu phóng: Ctrl + lăn chuột, Ctrl+Alt+= , Ctrl+Alt+- , Ctrl+0. Thu phóng chỉ thay đổi cách hiển thị, không ảnh hưởng bản in hay PDF.

Các thẻ:

- **Tệp**: Mới ▾ (văn bản, bảng tính, trình chiếu, từ mẫu), Mở, Gần đây ▾, Lưu, Lưu thành..., In, Xuất PDF,
  **Thuộc tính tài liệu** (tiêu đề, tác giả, chủ đề, từ khóa, ghi chú — lưu vào DOCX; kèm thống kê), Cài đặt.
- **Trang đầu**: Dán (có "Dán chỉ văn bản"), Cắt, Sao chép, Chổi định dạng (bấm, rồi bôi đen chữ cần áp dụng; Esc để hủy);
  phông, cỡ chữ, tăng/giảm cỡ (Ctrl+] / Ctrl+[), đổi chữ hoa/thường, xóa định dạng (Ctrl+Space), đậm/nghiêng/gạch chân/gạch ngang,
  chỉ số trên/dưới, màu tô sáng, màu chữ; danh sách chấm/số (nhiều kiểu), thụt lề, giãn dòng và khoảng cách đoạn, tô nền đoạn,
  sắp xếp đoạn A→Z/Z→A, căn lề, hiện ký tự định dạng (¶), hộp thoại **Đoạn văn...**; bộ sưu tập kiểu Thường / Tiêu đề 1–3
  (Ctrl+Alt+0..3) — bấm lại kiểu Tiêu đề đang dùng để trở về Thường; Đường viền ▾ (*thử nghiệm*: đường kẻ dưới đoạn, bật/tắt viền bảng); Tìm (Ctrl+F), Thay thế (Ctrl+H),
  Chọn tất cả, Dọn văn bản ▾ (xóa đoạn trống, xóa khoảng trắng thừa, ngắt dòng → ngắt đoạn).
- **Chèn** (sắp xếp theo thứ tự quen thuộc của các bộ văn phòng):
  - **Trang trống**, **Ngắt** ▾: ngắt trang (Ctrl+Enter), ngắt dòng (Shift+Enter).
  - **Bảng** ▾: rê chuột trên lưới để chọn kích thước, hoặc:
    - *Chèn bảng tùy chỉnh...* (số hàng, số cột);
    - *Vẽ bảng* (thử nghiệm): kéo chuột vẽ khung, kẻ đường ngang thành hàng, đường dọc thành cột, Tẩy để xóa một đường, rồi Chèn;
    - *Tẩy bảng* (thử nghiệm): bấm vào một ô để xóa đường kẻ bên phải (gộp với ô bên phải), Shift+bấm để xóa đường kẻ bên dưới, Esc để thoát;
    - *Chuyển văn bản thành bảng...*: bôi đen các đoạn, mỗi đoạn thành một hàng, cột tách bằng Tab/phẩy/chấm phẩy/ký tự khác;
      *Chuyển bảng thành văn bản* làm ngược lại (cột cách nhau bằng Tab);
    - *Chèn bảng tính...*: lấy trang tính đầu của file XLSX/XLSM/CSV (tối đa 500 hàng × 40 cột; macro không chạy, công thức lấy giá trị đã lưu).
  - **Chuột phải vào bảng**: Cắt/Sao chép/Dán, In vùng chọn; Chọn ▸ ô/hàng/cột/bảng; Chèn ▸ hàng trên/dưới, cột trái/phải;
    Xóa ▸ hàng/cột/bảng; Gộp ô (chọn nhiều ô trước); Tách ô... (ô thường cũng tách được — bảng tự thêm đường lưới); Phân bố đều cột;
    Căn chữ trong ô ▸ trên/giữa/dưới; Chèn chú thích ("Bảng N:" ngay dưới bảng); Màu nền ô; **Cài đặt nâng cao của bảng**
    (chiều rộng tự động/%/cm, căn bảng trái/giữa/phải, độ dày và màu viền — 0 là không viền, lề trong ô, khoảng cách giữa ô,
    số hàng tiêu đề lặp lại khi bảng sang trang, màu nền bảng); Thêm nhận xét; Cài đặt nâng cao của đoạn văn; Định dạng theo kiểu ▸.
    Chưa làm: Phân bố đều hàng, Xoay chữ trong ô (nút hiện giải thích). Các thiết lập trên được lưu vào DOCX và đọc lại được.
  - **Hình ảnh** ▾: từ file hoặc từ bộ nhớ tạm. Nhấp đúp vào ảnh để đổi kích thước.
  - **Chuột phải vào ảnh**: Cắt/Sao chép/Dán, In vùng chọn; Căn chỉnh ▸ trái/giữa/phải; Xoay ▸ phải/trái 90°, lật ngang/dọc;
    Chèn chú thích ("Hình N:" dưới ảnh); Lưu thành ảnh... (PNG/JPG/BMP; cùng định dạng thì giữ nguyên dữ liệu gốc); Liên kết...
    (http(s)://, mailto: hoặc #bookmark; lưu vào DOCX, MiniWriter không tự mở liên kết); Cắt ▸ *Cắt ảnh...* (kéo khung, tỷ lệ tự do/1:1/4:3/3:2/16:9/3:4/9:16, nhập số px),
    cắt nhanh theo tỷ lệ, cắt theo hình elip; Kích thước thực; Thay ảnh ▸ từ file/bộ nhớ tạm (giữ chiều rộng, văn bản thay thế và
    liên kết); **Cài đặt nâng cao của hình ảnh** (rộng/cao, giữ tỷ lệ, kích thước thực, văn bản thay thế: tiêu đề và mô tả — lưu vào
    DOCX). Kiểu ngắt dòng hiện chỉ có *Cùng dòng chữ*; Sắp xếp lớp, Gộp hình và các kiểu ngắt dòng khác **chưa làm** (mục mờ, bấm sẽ
    giải thích) vì MiniWriter chưa có hình nổi — hình nổi trong file Word vẫn được giữ nguyên khi lưu. Với hình vẽ/SmartArt/biểu đồ,
    menu có thêm *Sửa hình vẽ...* ở đầu; các mục chỉ dành cho ảnh chụp (xoay, cắt, thay ảnh) bị mờ.
  - **Hình vẽ** ▾: thư viện 142 hình chia 8 nhóm — Hình cơ bản, Mũi tên khối, Toán học, Lưu đồ, Sao và băng rôn, Chú thích, Nút,
    Đường kẻ — kèm nhóm **Dùng gần đây** (12 hình mới dùng trong phiên làm việc), và đường kẻ ngang toàn dòng. Rê chuột lên biểu tượng
    để xem tên. Trong hộp thoại có thể đổi hình, màu nền/viền, độ dày viền, chữ trong hình.
  - **SmartArt** ▾: 9 nhóm có ảnh thu nhỏ — Danh sách, Quy trình, Chu trình, Phân cấp, Quan hệ (Venn, hội tụ, cân bằng, mũi tên đối
    nghịch, bia), Ma trận, Kim tự tháp (cả phễu), Hình ảnh (chọn ảnh cho từng mục; ảnh được thu nhỏ còn tối đa 160 px để file gọn),
    Khác — tổng cộng 37 bố cục. Mỗi dòng một mục; hộp thoại ghi rõ bố cục dùng các dòng thế nào (thụt lề = cấp con, dòng đầu = mục giữa...).
  - **Biểu đồ** ▾: 6 nhóm có ảnh thu nhỏ — Cột (nhóm, chồng, chồng 100%), Thanh ngang (nhóm, chồng, chồng 100%), Đường (thường,
    có điểm đánh dấu, cong mượt), Vùng (thường, chồng), Tròn (tròn, vành khuyên), Phân tán (điểm, có đường nối). Hộp thoại: bảng số
    liệu (thêm/bớt hàng và chuỗi, nhấp đúp tiêu đề cột để đổi tên), **Nhập từ bảng tính...** (XLSX/XLSM/CSV: hàng đầu là tên chuỗi,
    cột đầu là nhãn), vị trí chú giải, bảng màu, nhãn dữ liệu (chưa có cho biểu đồ vùng), đường lưới, tên trục.
  - **Chữ nghệ thuật** ▾ (6 kiểu): nhập chữ rồi chữ nghệ thuật **nổi trên trang** — kéo để di chuyển, kéo góc để phóng to/thu nhỏ
    (giữ tỷ lệ), kéo chấm tròn để xoay, chuột phải giống hộp chữ. "Chữ nghệ thuật cùng dòng chữ..." chèn như một ký tự trong dòng. Mỗi đối tượng hình vẽ/SmartArt/biểu đồ/chữ nghệ thuật có hộp thoại xem trước; **nhấp đúp để sửa
    lại** bất cứ lúc nào, kể cả sau khi đóng và mở lại file DOCX. Trong DOCX chúng được lưu dưới dạng hình ảnh (Word và phần mềm
    khác hiển thị đúng hình, nhưng chỉ MiniOffice sửa lại được nội dung; đây không phải SmartArt/biểu đồ gốc của Word).
  - **Nhận xét** (Ctrl+Alt+M): chọn đoạn chữ → nhập nhận xét. Chữ có nhận xét được tô vàng; khung **Nhận xét** bên phải
    (nút 💬 trên thanh phải) liệt kê tất cả nhận xét: bấm để đi tới, nhấp đúp hoặc "Sửa" để sửa, "Xóa", "Xóa tất cả".
    Nhận xét được lưu thành nhận xét thật của Word (tên người nhận xét, thời gian); nhận xét có sẵn trong file Word cũng đọc được.
  - **Liên kết** (Ctrl+K).
  - **Đầu & chân trang**: **nhấp đúp vào lề trên hoặc lề dưới của trang** (hoặc bấm nút này) để gõ đầu/chân trang ngay trên trang.
    Khi đang sửa, thẻ **Đầu trang & Chân trang** hiện ra: Số trang ▾, Ngày & giờ ▾ (tự cập nhật hoặc ngày hôm nay cố định), Trường ▾
    (Trang, Tổng số trang, Ngày, Giờ, Tiêu đề, Tác giả, Tên file — hiện dạng `{PAGE}`… khi sửa, thành giá trị thật trên trang, khi in
    và trong Word), khoảng cách đầu trang/chân trang tới mép giấy (cm), **Trang đầu khác** (trang bìa có đầu/chân trang riêng hoặc để
    trống), **Trang chẵn lẻ khác**, Đóng (hoặc Esc, hoặc nhấp đúp vào thân văn bản). *Chưa làm*: Ảnh trong đầu/chân trang, Liên kết
    với trước. **Số trang** ▾: đầu hoặc chân trang × trái/giữa/phải, kiểu "1, 2, 3" hoặc "Trang 1 / N".
  - **Hộp chữ** ▾ (có viền, tô nền, nhấn mạnh, không viền): hộp chữ **nổi trên trang**. Sau khi chèn, gõ chữ luôn; bấm ra ngoài hoặc
    Esc để xong. Bấm vào hộp để chọn: kéo để di chuyển, kéo 8 ô vuông để phóng to/thu nhỏ (chữ tự xuống dòng), kéo chấm tròn phía trên
    để xoay (giữ Shift: bước 15°), phím mũi tên để dịch, Delete để xóa, Ctrl+Z để hoàn tác, nhấp đúp/Enter để sửa chữ, gõ phím để thay
    chữ. **Định dạng chữ trong hộp**: khi đang gõ, bôi đen chữ rồi dùng thẻ Trang đầu (phông, cỡ, đậm, nghiêng, gạch chân, màu
    chữ, căn lề, Ctrl+B/I/U); khi chỉ chọn hộp, định dạng áp dụng cho cả hộp. Chuột phải: Sắp xếp lớp, Căn theo lề, Kiểu ngắt dòng (Cùng dòng chữ / Trước chữ / Sau chữ), Xoay, Chèn chú thích, Lưu thành
    ảnh, Cài đặt nâng cao (vị trí, kích thước, góc xoay, văn bản thay thế). Hộp chữ được lưu thành hộp chữ thật của Word. "Khung chữ
    trong dòng (bảng 1 ô)" kiểu cũ vẫn có ở cuối menu.
  - **Ngày giờ**, **Văn bản từ file** (chèn toàn bộ nội dung một file DOCX/ODT/TXT/HTML/MD…, giữ định dạng, ảnh, nhận xét),
    **Trường** ▾ (PAGE, NUMPAGES, DATE, TIME, AUTHOR, FILENAME, TITLE, USERNAME — Word cập nhật giá trị khi mở/in hoặc F9).
  - **Phương trình** ▾ (Alt+=): gõ công thức dạng `x = (-b \pm sqrt(b^2-4a c))/(2a)` hoặc bấm các nút phân số, mũ, chỉ số,
    căn, tổng, tích phân, giới hạn, ký hiệu Hy Lạp…; xem trước ngay. Có 8 công thức mẫu. Lưu thành **phương trình Word thật**
    (OMML), mở bằng Word vẫn sửa được; phương trình trong file Word cũng hiển thị và sửa được trong MiniWriter (nhấp đúp).
  - **Ký hiệu** ▾: 22 ký hiệu hay dùng hoặc "Ký hiệu khác..." (bảng ký hiệu, nhập mã Unicode).
  - **Điều khiển nội dung** ▾: hộp kiểm (bấm để đánh dấu ☒/☐), danh sách thả xuống, chọn ngày (lịch), văn bản thuần —
    là điều khiển nội dung thật của Word, dùng để làm biểu mẫu.
  - **Ảnh**: bấm vào ảnh để chọn, kéo 8 ô vuông để đổi kích thước (góc giữ tỷ lệ). **Cắt ảnh**: chuột phải → Cắt ▸ Cắt (hoặc Hình ảnh ▾ →
    Cắt ảnh đang chọn) — cả ảnh hiện mờ, kéo các vạch đen để cắt, kéo ảnh để dời, Enter để áp dụng, Esc để hủy; cắt lại được để lấy
    lại phần đã bỏ cho tới khi đóng file. **Lấp đầy**: ảnh phủ kín khung hiện tại; **Vừa khít**: cả ảnh nằm trong khung. Kiểu ngắt
    dòng → Trước chữ / Sau chữ để ảnh nổi, kéo thả tự do.
  - **Bảng**: khi con trỏ ở trong bảng, thước ngang có mốc cho từng cột — kéo mốc để cột rộng/hẹp hơn (mốc cuối đổi chiều rộng bảng).
    Tay nắm ✥ ở góc trên trái bảng: bấm để chọn cả bảng, kéo thả vào đoạn khác để di chuyển bảng. Ô vuông góc dưới phải: kéo để thu
    nhỏ/phóng to cả bảng.
  - **Bảng nâng cao (1.8)** — khi con trỏ ở trong bảng có thêm hai thẻ:
    - **Thiết kế bảng**:
      - Tùy chọn kiểu bảng: hàng tiêu đề, hàng tổng, hàng/cột xen kẽ, cột đầu/cuối.
      - Kiểu bảng: 10 mẫu, ▤ Tất cả kiểu, Xóa kiểu bảng.
      - Tô nền ô.
      - Đường viền: chọn kiểu nét, độ dày, Màu bút, rồi bấm Đường viền ▾ để kẻ cho các ô đang chọn. **Chổi kẻ viền**: bấm gần cạnh ô
        nào thì kẻ cạnh đó, Esc để thoát.
      - Viền & nền... mở hộp thoại có sơ đồ bấm từng cạnh.
    - **Bố cục bảng**:
      - Chọn, Xem đường lưới, Thuộc tính; Vẽ/Tẩy.
      - Chèn/xóa hàng, cột; Gộp/Tách ô, **Tách bảng** (ngay trên hàng có con trỏ).
      - ↕ chiều cao hàng tối thiểu, ↔ chiều rộng cột (cm); Tự khớp ▾; Phân bố đều hàng/cột.
      - 9 nút căn chữ trong ô; Lề ô.
      - **Sắp xếp** (theo cột, chữ hoặc số); Lặp lại hàng tiêu đề; Chuyển thành văn bản.
      - **Công thức** (=SUM(ABOVE), =AVERAGE(LEFT)…; kết quả là chữ, bấm lại để tính lại).
    - **Thuộc tính bảng** (nút Thuộc tính hoặc chuột phải → Cài đặt nâng cao của bảng) có các thẻ Bảng, Hàng, Cột, Ô, Viền & nền,
      Văn bản thay thế. Mọi thứ được lưu vào DOCX.
  - **Hộp chữ nâng cao (1.8)** — khi chọn một hộp chữ, chữ nghệ thuật, hình hoặc ảnh nổi, thẻ **Định dạng hình** hiện ra:
    - Kiểu hình (12 mẫu).
    - Tô hình ▾: màu, chuyển màu, độ trong suốt.
    - Viền hình ▾: màu, độ dày, nét đứt.
    - Hiệu ứng hình ▾: bóng đổ, bo góc.
    - Kiểu chữ nghệ thuật (6 mẫu), Màu chữ, Viền chữ, Bóng chữ.
    - Hướng chữ (ngang/xoay 90°/270°), Căn chữ trên/giữa/dưới, Lề chữ, **Tự giãn theo chữ**.
    - Văn bản thay thế; Vị trí ▾ (9 vị trí); Ngắt dòng ▾; Đưa lên/xuống lớp.
    - **Ngăn chọn**: danh sách đối tượng, bỏ dấu để ẩn, ▲▼ đổi thứ tự.
    - Căn, Xoay; ↕ ↔ kích thước (cm).
    - Hộp thoại **Cài đặt nâng cao** (chuột phải hoặc các mục "...khác") có các thẻ Kích thước, Vị trí, Bao quanh chữ, Xoay, Nền &
      đường viền, Hộp chữ, Văn bản thay thế.
  - **Định dạng ảnh (1.9)** — bấm chọn một ảnh (ảnh cùng dòng chữ hoặc ảnh nổi), thẻ **Định dạng ảnh** hiện ra ở cuối ribbon và
    **được mở ngay** (vẫn chuyển sang thẻ khác được khi ảnh còn đang chọn); bấm ra chỗ khác thì thẻ tự ẩn. Hộp chữ, hình vẽ, SmartArt và biểu đồ vẫn dùng thẻ Định dạng hình.
    - **Điều chỉnh**: Xóa nền ▾ (làm trong suốt phần nền đồng màu nối với mép ảnh, 3 mức độ lệch màu; Giữ lại nền), Hiệu chỉnh ▾
      (làm nét/làm mềm, lưới 5×5 độ sáng × độ tương phản), Màu ▾ (độ bão hòa, nhiệt độ màu, tô màu lại: thang xám, sepia, mờ nhạt,
      đen trắng, 4 màu ánh), Hiệu ứng nghệ thuật ▾ (làm mờ, phác thảo bút chì, nét vẽ, chạm nổi, áp phích, khảm, viền phát sáng,
      nét cọ, hạt phim), Độ trong suốt ▾, **Nén ảnh** (220/150/96 ppi, ảnh này hoặc mọi ảnh), Đổi ảnh ▾ (từ file, từ bộ nhớ tạm, giữ
      kích thước), Đặt lại ảnh ▾ (bỏ mọi hiệu chỉnh, hoặc cả kích thước). **Tùy chọn hiệu chỉnh ảnh...** có thanh trượt và ảnh
      xem trước.
    - **Viền và hiệu ứng**: Viền ảnh ▾ (màu, độ dày, nét đứt). Hiệu ứng ảnh ▾ (bóng đổ, phản chiếu, phát sáng, cạnh mềm, hình
      dạng bo góc/elip). *Chưa làm*: Bố cục ảnh (biến ảnh thành SmartArt). Bộ sưu tập Kiểu ảnh đã bỏ ở bản 1.9.1.
    - **Trợ năng**: Văn bản thay thế. **Sắp xếp**: Vị trí ▾ (9 vị trí, ảnh cùng dòng sẽ thành ảnh nổi), Ngắt dòng ▾ (cùng dòng chữ,
      trước chữ, sau chữ), Đưa lên/xuống lớp, Ngăn chọn, Căn, Xoay/lật. **Kích thước**: Cắt ▾ (cắt trên ảnh, lấp đầy, vừa khít,
      cắt theo tỷ lệ 1:1, 4:3, 16:9, 3:4, elip), ↕ ↔ (cm), **Khóa tỷ lệ**, Kích thước khác...
    - Mỗi thao tác là một bước hoàn tác (Ctrl+Z). Trong phiên làm việc, Đặt lại ảnh luôn lấy lại ảnh gốc. Khi lưu, hiệu ứng được
      "nướng" vào ảnh (Word thấy đúng như MiniOffice); sau khi đóng và mở lại file thì ảnh đã định dạng trở thành ảnh gốc mới.
  - Chưa có: **Chữ hoa đầu đoạn (Drop Cap)** — trình soạn thảo của MiniWriter chưa cho chữ chạy vòng quanh một chữ cái lớn,
    nên nút này không được đưa vào thay vì làm giả.
- **Vẽ**: Chọn, Bút mực, Bút chì, Bút dạ quang, Tẩy, Đường thẳng, Hình chữ nhật, Hình tròn, Mũi tên; Màu bút ▾, Độ dày nét ▾.
  Bấm một công cụ sẽ mở **khung vẽ**: vẽ bằng chuột/bút cảm ứng (đổi công cụ, màu, nét, hoàn tác, xóa hết ngay trong khung), bấm
  **Chèn** để đặt hình vẽ vào chỗ con trỏ. Hình vẽ lưu trong DOCX dạng ảnh kèm dữ liệu nét vẽ: nhấp đúp để vẽ tiếp, kể cả sau khi
  mở lại file. (Chưa vẽ trực tiếp lên trang — trình soạn thảo chưa có lớp vẽ trôi nổi.)
- **Bố cục**: Lề, Hướng giấy, Khổ giấy, Thiết lập trang..., Màu trang, Ngắt ▾ (trang, dòng); Thụt trái/phải (cm),
  Khoảng cách trước/sau (pt) cho đoạn đang chọn; Căn đối tượng ▾ và Xoay ▾ (xoay 90°, lật ngang/dọc ảnh đang chọn).
  **Cột ▾ (1.9)**: Một, Hai, Ba, Trái (cột trái hẹp), Phải (cột phải hẹp), Thêm cột... (1–6 cột, đường kẻ giữa, độ rộng và
  khoảng cách từng cột, áp dụng cho khối cột này / văn bản đã chọn / toàn bộ / từ điểm này trở đi). Chọn vài đoạn rồi chọn số
  cột để chỉ chia các đoạn đó; không chọn gì thì chia cả văn bản. Chữ tự chảy sang cột sau khi đầy trang và **tự cân** ở trang
  cuối; gõ thêm hay xóa thì chữ chảy lại ngay; Ctrl+Z hoàn tác đúng thao tác của bạn. Lưu DOCX thành section có w:cols, mở lại
  vẫn là cột. **Số dòng ▾**: Không, Liên tục, Bắt đầu lại mỗi trang, Bắt đầu lại mỗi phần, Bỏ đánh số đoạn hiện tại, Tùy chọn
  (bắt đầu từ, cách chữ, đếm cách). Số dòng hiện ở lề trái, cả khi in và xuất PDF, và được lưu vào DOCX. **Ngắt từ ▾**: Không,
  Tự động, Thủ công... (chọn chỗ ngắt từng từ), Tùy chọn (ngắt cả từ viết HOA, độ dài từ tối thiểu, ngôn ngữ: Anh Mỹ/Anh Anh/
  Pháp/Đức...). Tiếng Việt không bị ngắt. Dấu gạch nối chỉ hiện khi từ thực sự bị ngắt ở cuối dòng; Tìm kiếm và đếm từ bỏ qua
  nó. *Chưa làm*: Ngắt dòng quanh hình (vuông/sát/xuyên qua), Nhóm. Đưa lên trên/xuống dưới dùng được cho hình
  nổi qua menu chuột phải của hình.
- **Tham chiếu**: Mục lục (1–3 cấp, có số trang khi in), Cập nhật/Xóa mục lục, Chú thích hình/bảng, Đánh số lại chú thích.
  *Chưa làm*: Chú thích chân trang/cuối văn bản mới, Trích dẫn, Tài liệu tham khảo, Tham chiếu chéo, Chỉ mục (chú thích có sẵn trong
  file Word vẫn được giữ).
- **Cộng tác**: Thêm nhận xét, Trả lời (*thử nghiệm*: câu trả lời được nối vào cuối nhận xét kèm tên và giờ), Xóa nhận xét,
  Xóa tất cả, Khung nhận xét, So sánh văn bản (phần thêm tô xanh, phần xóa tô đỏ), Đếm từ.
  *Chưa làm*: Theo dõi thay đổi, Chấp nhận, Từ chối (thay đổi đã theo dõi trong file Word được giữ nguyên khi lưu).
- **Bảo vệ**: Chỉ đọc (khóa chỉnh sửa trong phiên), **Hạn chế chỉnh sửa** (lưu cờ chỉ đọc vào DOCX: Word mở file ở chế độ chỉ đọc —
  không có mật khẩu, người dùng Word tắt được), Bảo mật tài liệu (tóm tắt các biện pháp an toàn của MiniOffice).
  *Chưa làm*: Đặt mật khẩu (mã hóa DOCX cần thư viện mã hóa Office; MiniOffice không giả vờ khóa file).
- **Xem**: Bố cục trang, Bố cục web, Bản nháp (*thử nghiệm*: chạy liền không chia trang), Chế độ đọc, Toàn màn hình (F11),
  Ngăn điều hướng, Ký tự định dạng, Thước kẻ, Đường lưới, Ẩn ribbon, Thu phóng (phóng to, thu nhỏ, 100%, vừa chiều rộng,
  một trang), Chế độ bảo vệ mắt. *Chưa làm*: Nhiều trang cạnh nhau.
- **Tiện ích**: MiniOffice **chưa có hệ thống plugin** và theo chính sách an toàn không tự tải, cài hay chạy mã bên ngoài.
  Quản lý tiện ích / Đã cài đặt mở danh sách (trống); Bật/Tắt và Cài đặt tiện ích là *Chưa làm*.
- **Công cụ AI**: Tóm tắt, Viết lại, Dịch, Giải thích, Tạo văn bản — mở bảng Trợ lý AI với tác vụ đã chọn và lấy đoạn đang chọn
  (hoặc cả văn bản). **AI mặc định tắt**; không có gì được gửi đi cho đến khi bạn bật AI trong Cài đặt, bấm Gửi và xác nhận.
- In và xuất PDF dùng đúng khổ giấy, lề, đầu/chân trang và số trang của tài liệu. Thanh trạng thái hiện "Trang x/y" khi in.
- Các phần MiniWriter không sửa được (chú thích chân trang, SmartArt, biểu đồ, phương trình…) hiển thị dưới dạng ô giữ chỗ và
  được ghi lại nguyên vẹn khi lưu DOCX. Đầu/chân trang có hình ảnh hoặc bảng được giữ nguyên nhưng không sửa được. Hình nổi
  (hộp chữ, chữ nghệ thuật, ảnh) in và xuất PDF đúng vị trí.

## MiniSpreadsheet

Mở bằng thẻ **Bảng tính** ở Trang chủ, `Ctrl+Shift+N`, hoặc mở file XLSX, XLSM, XLS, ODS, CSV (XLS có định dạng và ODS cần LibreOffice).

**Màn hình.** Từ trên xuống: thanh tiêu đề (Lưu, Hoàn tác, Làm lại, In, Tìm, tên file, chế độ Chỉnh sửa/Chỉ xem, toàn màn hình), ribbon 11 thẻ,
hộp tên và thanh công thức, lưới ô, tab trang tính, thanh trạng thái. Bên trái có 6 khung: Điều hướng, Tìm kiếm, Trang tính, Cấu trúc sổ tính,
Vùng đã đặt tên, Bình luận. Bên phải là bảng thuộc tính, tự đổi theo ô, bảng, biểu đồ, ảnh hoặc hình đang chọn. Bấm lại biểu tượng để đóng khung.
`Ctrl+F1` hoặc nhấp đúp vào tên thẻ để thu gọn ribbon. Cửa sổ hẹp thì ribbon cuộn ngang.

**Dấu trên biểu tượng.** Chấm cam: lệnh *Thử nghiệm*, dùng được nhưng có giới hạn (rê chuột để đọc). Biểu tượng mờ có vòng xám: *Chưa làm*, bấm vào
chỉ hiện giải thích và không đổi tài liệu.

- **Nhập và sửa**: gõ vào ô, nhấp đúp hoặc F2 để sửa; Enter xuống, Tab sang phải, Esc hủy, Alt+Enter xuống dòng trong ô.
- **Công thức** bắt đầu bằng `=`, đối số ngăn cách bằng dấu phẩy: `=SUM(B2:B10)`, `=IF(C2>100,"Cao","Thấp")`, `='Doanh thu'!B5`. Khi đang gõ công thức, bấm hoặc kéo
  trên lưới để chèn địa chỉ. Nút **fx** (Shift+F3) mở danh sách hàm; thẻ Công thức có Đối số hàm, Dựng công thức, Dò ô nguồn, Tính từng bước.
- **Hộp tên**: gõ `D20`, `B2:D9` hoặc tên vùng rồi Enter để đi tới; gõ tên mới để đặt tên cho vùng đang chọn.
- **Chọn**: kéo chuột, Shift+bấm, Ctrl+bấm để chọn nhiều vùng, bấm tiêu đề để chọn hàng/cột. Thanh trạng thái hiện tổng, trung bình, số ô.
- **Hàng và cột**: kéo mép tiêu đề để đổi kích thước, nhấp đúp mép để tự khớp; chuột phải để chèn, xóa, ẩn, hiện. Thẻ Xem có Cố định khung và Chia khung.
- **Điền**: kéo góc dưới phải của vùng chọn để điền chuỗi số, ngày, tháng; Ctrl+D, Ctrl+R; Ctrl+E điền thông minh theo mẫu.
- **Dữ liệu**: Bộ lọc (Ctrl+Shift+L), Sắp xếp tùy chỉnh, Lọc nâng cao, Tách văn bản thành cột, Xóa trùng lặp, Kiểm tra dữ liệu, Tổng phụ, Nhóm, Hợp nhất,
  Tìm mục tiêu, Kịch bản.
- **Bảng, biểu đồ, hình**: chọn vùng rồi vào thẻ Chèn. Kéo để di chuyển, kéo các chấm tròn để đổi cỡ, sửa chi tiết ở bảng thuộc tính bên phải.
- **Trang tính**: `+` để thêm, nhấp đúp tab để đổi tên, kéo để đổi thứ tự, chuột phải để nhân đôi, tô màu, ẩn, bảo vệ.
- **In**: thẻ Bố cục đặt khổ giấy, lề, vùng in, tiêu đề in, ngắt trang; Tệp → Xem trước khi in. Xuất PDF không cần LibreOffice.
- **Bảo vệ**: khóa trang tính (ô nào cần sửa thì Mở khóa ô trước), khóa cấu trúc sổ tính. Mật khẩu chỉ chặn sửa, không mã hóa nội dung.
- **Công cụ AI**: mở Trợ lý AI với vùng đang chọn. AI mặc định tắt và chỉ gửi khi bạn bấm Gửi.
- File XLSM: macro không bao giờ chạy. Lưu lại dạng XLSM giữ macro; lưu XLSX sẽ bỏ macro (có cảnh báo).

Danh sách đầy đủ lệnh và trạng thái: [SPREADSHEET_COMMANDS.md](SPREADSHEET_COMMANDS.md).

## MiniPresentation

Màn hình gồm thanh tiêu đề (lưu, hoàn tác, chế độ Chỉnh sửa/Chỉ xem/Trình chiếu), ribbon 13 thẻ, ngăn slide bên trái, vùng thiết kế, ghi chú phía dưới,
bảng thuộc tính bên phải và thanh trạng thái. Chọn hình, ảnh, bảng hoặc biểu đồ thì có thêm một thẻ riêng. Ctrl+F1 hoặc nhấp đúp vào tên thẻ để thu gọn ribbon.
Chấm cam trên biểu tượng là lệnh **thử nghiệm**, vòng xám là lệnh **chưa làm**; rê chuột để đọc lý do.

- **Slide**: Slide mới (Ctrl+M), nhân bản, xóa, ẩn, kéo thả để đổi thứ tự, chia phần, dùng lại slide từ tệp khác. Chuột phải vào hình thu nhỏ để có đủ lệnh.
- **Chữ**: nhấp đúp vào khung để sửa ngay trên slide, Esc để xong. Trong bảng, Tab sang ô kế tiếp, ở ô cuối thì thêm hàng.
- **Đối tượng**: kéo để di chuyển (tự bám mép và tâm), kéo nút để đổi cỡ (Shift giữ tỷ lệ), nút tròn để xoay, Ctrl+G nhóm, Ctrl+Shift+G bỏ nhóm,
  phím mũi tên dịch từng bước, Ctrl+D nhân đôi. Bảng chọn (thẻ Trang đầu) để ẩn, đổi tên, đổi thứ tự.
- **Biểu đồ và bảng**: Chèn → chọn loại; Sửa dữ liệu mở bảng số ngay trong MiniOffice, dán được từ MiniSpreadsheet hoặc Excel.
- **Thiết kế**: 12 chủ đề, đổi màu, phông, nền, khổ 16:9, 4:3 hoặc tùy chỉnh. Gợi ý bố cục và Gợi ý chủ đề tính trên máy, không dùng AI.
- **Chuyển slide và Hoạt ảnh**: chọn hiệu ứng là xem trước ngay. Bảng hoạt ảnh đổi thứ tự, thời lượng, độ trễ, cách bắt đầu. PowerPoint đọc được các hiệu ứng này.
- **Trình chiếu**: F5 từ đầu, Shift+F5 từ slide hiện tại, Esc thoát, B màn hình đen, W màn hình trắng, gõ số rồi Enter để nhảy tới slide.
  Chế độ diễn giả mở thêm màn hình có ghi chú, đồng hồ và slide kế tiếp. Diễn tập đo thời gian từng slide.
- **Bảo vệ**: khóa đối tượng, đánh dấu bản cuối, mật khẩu chỉnh sửa. Mật khẩu này chỉ chặn sửa, **không mã hóa** nội dung tệp.
- **Xuất**: PDF, tờ phát, trang ghi chú, dàn ý, ảnh PNG/JPEG. ODP và PPT cần LibreOffice.
- **Chưa có**: chữ chạy quanh ảnh (định dạng PPTX không có khái niệm này; ảnh nằm trước hoặc sau chữ), ghi màn hình, ghi âm, cùng chỉnh sửa trực tuyến, mã hóa tệp.

Danh sách đầy đủ lệnh và trạng thái: [PRESENTATION_COMMANDS.md](PRESENTATION_COMMANDS.md).

## MiniPDF

- **Xem**: cuộn liên tục, một trang, hai trang; Ctrl+lăn chuột, Ctrl+0 vừa trang, Ctrl+2 vừa chiều rộng, Ctrl+1 cỡ thật; gõ số trang ở thanh dưới; F11 toàn
  màn hình. Ctrl+F tìm chữ (gõ không dấu vẫn thấy). Kéo qua chữ rồi Ctrl+C để chép; **Chụp vùng** chép một vùng thành ảnh.
- **Sửa chữ gốc**: thẻ Chỉnh sửa → **Sửa chữ**, nhấn vào dòng cần sửa (giữ Ctrl để sửa cả đoạn), gõ rồi nhấn ra ngoài. **Thêm chữ** tạo hộp chữ mới, không
  đụng tới chữ gốc. **Sửa hình ảnh** để chọn, kéo, đổi cỡ, thay ảnh có sẵn.
- **Trang**: thẻ Bố cục trang để chèn, xóa, trích, tách, thay, xoay, cắt, đổi khổ, đánh số, thêm đầu/chân trang, hình mờ, nền. Kéo ảnh nhỏ ở bảng trái để
  đổi thứ tự. Cắt trang chỉ ẩn phần bị cắt.
- **Ghép tệp**: thẻ Tạo PDF → Ghép tệp nhận PDF, ảnh, Word, Excel, PowerPoint. Kết quả là tài liệu mới.
- **Nhận xét**: tô sáng, gạch, ghi chú, hình, vẽ tay, con dấu; bảng Nhận xét bên trái liệt kê tất cả và cho trả lời.
- **Biểu mẫu**: điền thẳng trên trang; thẻ Biểu mẫu để tạo ô nhập, hộp kiểm, danh sách, nút, ô chữ ký và nhập/xuất dữ liệu.
- **Bảo vệ**: Mã hóa (mật khẩu mở, mật khẩu chủ sở hữu, quyền). *Quên mật khẩu thì không lấy lại được.*
- **Xóa nội dung nhạy cảm**: Đánh dấu xóa hoặc Tìm và đánh dấu, xem lại, rồi **Áp dụng xóa**. Chữ và ảnh bị lấy hẳn khỏi tệp. Nên lưu thành tệp mới và xóa
  bản cũ, vì tệp gốc và bản sao lưu tự động vẫn còn nội dung.
- **Ký số**: cần tệp chứng thư `.p12` hoặc `.pfx`. Chưa có thì **Tạo chứng thư** (tự ký, không có giá trị như chữ ký số công cộng). Chữ ký trong USB token chưa
  dùng được. **Kiểm tra chữ ký** nói rõ nội dung có bị sửa không và có xác minh được người ký không.
- **Chuyển đổi**: sang Word, Excel, PowerPoint, ảnh, văn bản, HTML; hãy xem lại bố cục sau khi chuyển. Trang quét cần **Nhận dạng chữ (OCR)** trước; cài
  Tesseract kèm tiếng Việt.
- **Chia sẻ**: Gửi email mở thư mới để bạn tự đính kèm; Chia sẻ tệp chép tệp để dán vào Zalo hoặc email. MiniPDF không tự gửi đi đâu.
- Mọi thay đổi đều hoàn tác được bằng Ctrl+Z cho đến khi đóng tệp (giữ tối đa 60 bước gần nhất, ít hơn với tệp lớn).

Lệnh và trạng thái: [PDF_COMMANDS.md](PDF_COMMANDS.md). Giới hạn đã biết: [MINIPDF.md](MINIPDF.md).

## Trợ lý AI (tùy chọn)

1. **Cài đặt → Trợ lý AI**: bật, nhập endpoint (ví dụ `https://api.openai.com/v1` hoặc
   `http://localhost:11434/v1` cho Ollama), tên mô hình và API key.
2. Ctrl+Shift+A mở bảng AI. Chọn tác vụ, bấm **Lấy nội dung** (đoạn chọn, toàn văn bản, vùng ô hoặc slide).
3. Bấm **Gửi**: MiniOffice hiện số ký tự và máy chủ nhận, chỉ gửi khi bạn xác nhận.
4. Kết quả có thể chèn vào tài liệu. API key được mã hóa bằng DPAPI và không bao giờ ghi vào log.

## Lưu và sao lưu

- Ctrl+S lưu đúng định dạng gốc. Trước khi ghi đè, bản cũ được chép vào `backups` (giữ 10 bản/tài liệu).
- Nếu định dạng đích làm mất dữ liệu (ví dụ DOCX → TXT, XLSM → XLSX), MiniOffice liệt kê những gì sẽ mất
  và chỉ lưu khi bạn đồng ý.
- **Công cụ → Thông tin tương thích của tài liệu** cho biết phần nào sửa được, được giữ, bị chuyển đổi hay mất.

## Phím tắt

| Phím | Chức năng |
|---|---|
| Ctrl+N / Ctrl+Shift+N / Ctrl+Alt+N | Văn bản / Bảng tính / Trình chiếu mới |
| Ctrl+O, Ctrl+S, Ctrl+Shift+S | Mở, Lưu, Lưu thành |
| Ctrl+Shift+E, Ctrl+P | Xuất PDF, In |
| Ctrl+F | Tìm / Thay thế |
| Ctrl+W, Ctrl+Tab, Ctrl+Home | Đóng tab, tab tiếp theo, về Trang chủ |
| Ctrl+Shift+T, Ctrl+Shift+A, Ctrl+, | Sáng/tối, Trợ lý AI, Cài đặt |
| F1, F5 | Danh sách phím tắt, Trình chiếu |
| Alt+= , Ctrl+Alt+M (Writer) | Chèn phương trình, thêm nhận xét |
| Ctrl+1, Ctrl+T, Ctrl+Shift+L (bảng tính) | Định dạng ô, tạo bảng, bật lọc |
| Alt+= , Shift+F3, F9 (bảng tính) | Tự tính tổng, chèn hàm, tính lại |
| Ctrl+G, Ctrl+PageUp/PageDown (bảng tính) | Đi tới ô, đổi trang tính |
| Shift+F2, Shift+F11 (bảng tính) | Bình luận, thêm trang tính |
| Ctrl+0 / Ctrl+1 / Ctrl+2, F3, F11 (PDF) | Vừa trang / cỡ thật / vừa chiều rộng, tìm tiếp, toàn màn hình |
| Ctrl+B, Ctrl+Shift+B, Ctrl+D (PDF) | Thêm dấu trang, bảng dấu trang, thuộc tính tài liệu |
