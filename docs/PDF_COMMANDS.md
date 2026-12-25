# MiniPDF - trạng thái lệnh / command status

Sinh tự động bởi `tools/command_report.py` từ CommandManager (không viết tay).

**Hoạt động**: 140 · **Thử nghiệm**: 20 · **Chưa làm**: 0

## Thử nghiệm

- **Tạo PDF → Từ máy quét**: Dùng hộp thoại quét WIA của Windows; chưa thử với máy quét thật.
- **Tạo PDF → Từ Office**: Dùng bộ dàn trang của MiniOffice, hoặc LibreOffice nếu máy có; phông và bố cục phức tạp có thể khác Microsoft Office.
- **Chỉnh sửa → Sửa chữ**: Sửa chữ gốc theo từng dòng hoặc đoạn: chữ cũ được lấy ra khỏi trang, chữ mới ghi vào đúng chỗ. Phông nhúng thiếu ký tự sẽ được thay bằng phông gần giống; các dòng khác không tự dàn lại.
- **Chỉnh sửa → Sửa đối tượng**: Làm việc với hình ảnh, khối (XObject) và những gì MiniPDF đã thêm; chưa chọn được từng nét vẽ rời của trang.
- **Chuyển đổi → PDF sang Word**: Giữ chữ, bảng có đường kẻ và hình ảnh; bố cục phức tạp có thể khác bản gốc.
- **Chuyển đổi → PDF sang Excel**: Nhận bảng có đường kẻ; trang không có bảng được chia cột theo khoảng trống giữa các chữ.
- **Chuyển đổi → PDF sang PowerPoint**: Mỗi trang thành một slide: chữ và ảnh sửa được, nét vẽ thành ảnh nền.
- **Chuyển đổi → Office sang PDF**: Dùng bộ dàn trang của MiniOffice, hoặc LibreOffice nếu máy có; phông và bố cục phức tạp có thể khác Microsoft Office.
- **Chuyển đổi → Nhận dạng chữ (OCR)**: Cần cài Tesseract OCR (miễn phí) trên máy; kết quả phụ thuộc chất lượng bản quét.
- **Bảo vệ → Kiểm tra chữ ký**: Kiểm tra toàn vẹn và chuỗi chứng thư trên máy; chưa hỏi máy chủ thu hồi và dấu thời gian vì chạy ngoại tuyến.
- **Chia sẻ → Gửi email**: Mở thư mới trong phần mềm email và mở thư mục chứa tệp; bạn tự đính kèm và gửi. MiniPDF không tự gửi đi đâu.
- **Chia sẻ → Chia sẻ tệp**: Chép tệp vào bộ nhớ tạm để dán vào Zalo, email hoặc thư mục. MiniPDF không tự gửi đi đâu.
- **Tiện ích → Quản lý tiện ích**: Quản lý các phần mở rộng có sẵn của MiniPDF (OCR, LibreOffice, chữ ký số, AI). MiniOffice không tải hay chạy mã bên ngoài.
- **Tiện ích → Đã cài đặt**: Quản lý các phần mở rộng có sẵn của MiniPDF (OCR, LibreOffice, chữ ký số, AI). MiniOffice không tải hay chạy mã bên ngoài.
- **Tiện ích → Bật / tắt**: Quản lý các phần mở rộng có sẵn của MiniPDF (OCR, LibreOffice, chữ ký số, AI). MiniOffice không tải hay chạy mã bên ngoài.
- **Công cụ AI → Tóm tắt PDF**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với chữ đang chọn hoặc chữ của tài liệu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Giải thích chữ đang chọn**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với chữ đang chọn hoặc chữ của tài liệu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Trích thông tin chính**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với chữ đang chọn hoặc chữ của tài liệu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Dịch**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với chữ đang chọn hoặc chữ của tài liệu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Hỏi về PDF**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với chữ đang chọn hoặc chữ của tài liệu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.

## Chưa làm


## Tất cả lệnh / All commands

| Thẻ / Tab | Lệnh / Command | Trạng thái / Status | Ghi chú / Note |
|---|---|---|---|
| Tệp | Mới | Hoạt động |  |
| Tệp | Mở | Hoạt động |  |
| Tệp | Lưu | Hoạt động |  |
| Tệp | Lưu thành | Hoạt động |  |
| Tệp | Xuất | Hoạt động |  |
| Tệp | In | Hoạt động |  |
| Tệp | Thuộc tính | Hoạt động |  |
| Tệp | Gần đây | Hoạt động |  |
| Tệp | Đóng | Hoạt động |  |
| Trang đầu | Chọn | Hoạt động |  |
| Trang đầu | Bàn tay | Hoạt động |  |
| Trang đầu | Chụp vùng | Hoạt động |  |
| Trang đầu | Hoàn tác | Hoạt động |  |
| Trang đầu | Làm lại | Hoạt động |  |
| Trang đầu | Sao chép | Hoạt động |  |
| Trang đầu | Dán | Hoạt động |  |
| Trang đầu | Chọn tất cả | Hoạt động |  |
| Trang đầu | Phóng to | Hoạt động |  |
| Trang đầu | Thu nhỏ | Hoạt động |  |
| Trang đầu | Vừa trang | Hoạt động |  |
| Trang đầu | Vừa chiều rộng | Hoạt động |  |
| Trang đầu | Cỡ thật | Hoạt động |  |
| Trang đầu | Xoay khung nhìn | Hoạt động |  |
| Trang đầu | Tìm | Hoạt động |  |
| Trang đầu | Tìm tiếp | Hoạt động |  |
| Trang đầu | Tìm trước | Hoạt động |  |
| Tạo PDF | PDF trống | Hoạt động |  |
| Tạo PDF | Từ tệp | Hoạt động |  |
| Tạo PDF | Từ máy quét | Thử nghiệm | Dùng hộp thoại quét WIA của Windows; chưa thử với máy quét thật. |
| Tạo PDF | Từ bộ nhớ tạm | Hoạt động |  |
| Tạo PDF | Ghép tệp | Hoạt động |  |
| Tạo PDF | Từ hình ảnh | Hoạt động |  |
| Tạo PDF | Từ Office | Thử nghiệm | Dùng bộ dàn trang của MiniOffice, hoặc LibreOffice nếu máy có; phông và bố cục phức tạp có thể khác Microsoft Office. |
| Chỉnh sửa | Sửa chữ | Thử nghiệm | Sửa chữ gốc theo từng dòng hoặc đoạn: chữ cũ được lấy ra khỏi trang, chữ mới ghi vào đúng chỗ. Phông nhúng thiếu ký tự sẽ được thay bằng phông gần giống; các dòng khác không tự dàn lại. |
| Chỉnh sửa | Sửa hình ảnh | Hoạt động |  |
| Chỉnh sửa | Thêm chữ | Hoạt động |  |
| Chỉnh sửa | Thêm ảnh | Hoạt động |  |
| Chỉnh sửa | Thêm liên kết | Hoạt động |  |
| Chỉnh sửa | Sửa đối tượng | Thử nghiệm | Làm việc với hình ảnh, khối (XObject) và những gì MiniPDF đã thêm; chưa chọn được từng nét vẽ rời của trang. |
| Chỉnh sửa | Xóa đối tượng | Hoạt động |  |
| Chỉnh sửa | Cắt trang | Hoạt động |  |
| Chỉnh sửa | Thay ảnh | Hoạt động |  |
| Chỉnh sửa | Lưu ảnh | Hoạt động |  |
| Chỉnh sửa | Xoay trái | Hoạt động |  |
| Chỉnh sửa | Xoay phải | Hoạt động |  |
| Chỉnh sửa | Lật ngang | Hoạt động |  |
| Chỉnh sửa | Lật dọc | Hoạt động |  |
| Chỉnh sửa | Lên trên cùng | Hoạt động |  |
| Chỉnh sửa | Xuống dưới cùng | Hoạt động |  |
| Chuyển đổi | PDF sang Word | Thử nghiệm | Giữ chữ, bảng có đường kẻ và hình ảnh; bố cục phức tạp có thể khác bản gốc. |
| Chuyển đổi | PDF sang Excel | Thử nghiệm | Nhận bảng có đường kẻ; trang không có bảng được chia cột theo khoảng trống giữa các chữ. |
| Chuyển đổi | PDF sang PowerPoint | Thử nghiệm | Mỗi trang thành một slide: chữ và ảnh sửa được, nét vẽ thành ảnh nền. |
| Chuyển đổi | PDF sang ảnh | Hoạt động |  |
| Chuyển đổi | PDF sang văn bản | Hoạt động |  |
| Chuyển đổi | PDF sang HTML | Hoạt động |  |
| Chuyển đổi | Ảnh sang PDF | Hoạt động |  |
| Chuyển đổi | Office sang PDF | Thử nghiệm | Dùng bộ dàn trang của MiniOffice, hoặc LibreOffice nếu máy có; phông và bố cục phức tạp có thể khác Microsoft Office. |
| Chuyển đổi | Nhận dạng chữ (OCR) | Thử nghiệm | Cần cài Tesseract OCR (miễn phí) trên máy; kết quả phụ thuộc chất lượng bản quét. |
| Bố cục trang | Chèn trang | Hoạt động |  |
| Bố cục trang | Trang trống... | Hoạt động |  |
| Bố cục trang | Từ tệp PDF... | Hoạt động |  |
| Bố cục trang | Xóa trang | Hoạt động |  |
| Bố cục trang | Trích trang | Hoạt động |  |
| Bố cục trang | Tách tệp | Hoạt động |  |
| Bố cục trang | Thay trang | Hoạt động |  |
| Bố cục trang | Xoay trang | Hoạt động |  |
| Bố cục trang | Xoay phải 90° | Hoạt động |  |
| Bố cục trang | Xoay trái 90° | Hoạt động |  |
| Bố cục trang | Xoay 180° | Hoạt động |  |
| Bố cục trang | Xoay mọi trang 90° | Hoạt động |  |
| Bố cục trang | Cắt trang | Hoạt động |  |
| Bố cục trang | Đổi khổ trang | Hoạt động |  |
| Bố cục trang | Sắp xếp trang | Hoạt động |  |
| Bố cục trang | Lên trước | Hoạt động |  |
| Bố cục trang | Ra sau | Hoạt động |  |
| Bố cục trang | Nhân đôi | Hoạt động |  |
| Bố cục trang | Đánh số trang | Hoạt động |  |
| Bố cục trang | Đầu và chân trang | Hoạt động |  |
| Bố cục trang | Hình mờ | Hoạt động |  |
| Bố cục trang | Nền trang | Hoạt động |  |
| Bố cục trang | Gỡ lớp đã thêm | Hoạt động |  |
| Nhận xét | Tô sáng | Hoạt động |  |
| Nhận xét | Gạch chân | Hoạt động |  |
| Nhận xét | Gạch ngang | Hoạt động |  |
| Nhận xét | Gạch lượn sóng | Hoạt động |  |
| Nhận xét | Ghi chú | Hoạt động |  |
| Nhận xét | Chú thích chữ | Hoạt động |  |
| Nhận xét | Hình vẽ | Hoạt động |  |
| Nhận xét | Hình chữ nhật | Hoạt động |  |
| Nhận xét | Hình elip | Hoạt động |  |
| Nhận xét | Đường thẳng | Hoạt động |  |
| Nhận xét | Mũi tên | Hoạt động |  |
| Nhận xét | Đa giác | Hoạt động |  |
| Nhận xét | Đường gấp khúc | Hoạt động |  |
| Nhận xét | Con dấu | Hoạt động |  |
| Nhận xét | Vẽ tay | Hoạt động |  |
| Nhận xét | Bảng nhận xét | Hoạt động |  |
| Nhận xét | Thuộc tính | Hoạt động |  |
| Nhận xét | Trả lời | Hoạt động |  |
| Nhận xét | Xóa chú thích | Hoạt động |  |
| Nhận xét | Chú thích trước | Hoạt động |  |
| Nhận xét | Chú thích sau | Hoạt động |  |
| Nhận xét | Xuất nhận xét | Hoạt động |  |
| Nhận xét | Gộp vào trang | Hoạt động |  |
| Biểu mẫu | Chọn trường | Hoạt động |  |
| Biểu mẫu | Ô nhập chữ | Hoạt động |  |
| Biểu mẫu | Hộp kiểm | Hoạt động |  |
| Biểu mẫu | Nút chọn | Hoạt động |  |
| Biểu mẫu | Danh sách thả | Hoạt động |  |
| Biểu mẫu | Hộp danh sách | Hoạt động |  |
| Biểu mẫu | Nút bấm | Hoạt động |  |
| Biểu mẫu | Ô chữ ký | Hoạt động |  |
| Biểu mẫu | Thuộc tính trường | Hoạt động |  |
| Biểu mẫu | Nhập dữ liệu | Hoạt động |  |
| Biểu mẫu | Xuất dữ liệu | Hoạt động |  |
| Biểu mẫu | Xóa dữ liệu | Hoạt động |  |
| Biểu mẫu | Gộp vào trang | Hoạt động |  |
| Biểu mẫu | Tô ô nhập | Hoạt động |  |
| Bảo vệ | Mã hóa | Hoạt động |  |
| Bảo vệ | Đặt mật khẩu | Hoạt động |  |
| Bảo vệ | Gỡ mật khẩu | Hoạt động |  |
| Bảo vệ | Quyền | Hoạt động |  |
| Bảo vệ | Cấm in | Hoạt động |  |
| Bảo vệ | Cấm sửa | Hoạt động |  |
| Bảo vệ | Ký số | Hoạt động |  |
| Bảo vệ | Tạo chứng thư | Hoạt động |  |
| Bảo vệ | Kiểm tra chữ ký | Thử nghiệm | Kiểm tra toàn vẹn và chuỗi chứng thư trên máy; chưa hỏi máy chủ thu hồi và dấu thời gian vì chạy ngoại tuyến. |
| Bảo vệ | Đánh dấu xóa | Hoạt động |  |
| Bảo vệ | Tìm và đánh dấu | Hoạt động |  |
| Bảo vệ | Áp dụng xóa | Hoạt động |  |
| Bảo vệ | Xóa thông tin ẩn | Hoạt động |  |
| Chia sẻ | Gửi email | Thử nghiệm | Mở thư mới trong phần mềm email và mở thư mục chứa tệp; bạn tự đính kèm và gửi. MiniPDF không tự gửi đi đâu. |
| Chia sẻ | Chép đường dẫn | Hoạt động |  |
| Chia sẻ | Xuất tài liệu | Hoạt động |  |
| Chia sẻ | Chia sẻ tệp | Thử nghiệm | Chép tệp vào bộ nhớ tạm để dán vào Zalo, email hoặc thư mục. MiniPDF không tự gửi đi đâu. |
| Chia sẻ | Nén PDF | Hoạt động |  |
| Xem | Một trang | Hoạt động |  |
| Xem | Cuộn liên tục | Hoạt động |  |
| Xem | Hai trang | Hoạt động |  |
| Xem | Hai trang liên tục | Hoạt động |  |
| Xem | Ảnh nhỏ | Hoạt động |  |
| Xem | Dấu trang | Hoạt động |  |
| Xem | Tệp đính kèm | Hoạt động |  |
| Xem | Toàn màn hình | Hoạt động |  |
| Xem | Thước | Hoạt động |  |
| Xem | Bảng điều hướng | Hoạt động |  |
| Xem | Bảng thuộc tính | Hoạt động |  |
| Xem | Thu gọn ribbon | Hoạt động |  |
| Xem | Giao diện sáng/tối | Hoạt động |  |
| Xem | Thêm dấu trang | Hoạt động |  |
| Tiện ích | Quản lý tiện ích | Thử nghiệm | Quản lý các phần mở rộng có sẵn của MiniPDF (OCR, LibreOffice, chữ ký số, AI). MiniOffice không tải hay chạy mã bên ngoài. |
| Tiện ích | Đã cài đặt | Thử nghiệm | Quản lý các phần mở rộng có sẵn của MiniPDF (OCR, LibreOffice, chữ ký số, AI). MiniOffice không tải hay chạy mã bên ngoài. |
| Tiện ích | Bật / tắt | Thử nghiệm | Quản lý các phần mở rộng có sẵn của MiniPDF (OCR, LibreOffice, chữ ký số, AI). MiniOffice không tải hay chạy mã bên ngoài. |
| Tiện ích | Cài đặt tiện ích | Hoạt động |  |
| Công cụ AI | Tóm tắt PDF | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với chữ đang chọn hoặc chữ của tài liệu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Giải thích chữ đang chọn | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với chữ đang chọn hoặc chữ của tài liệu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Trích thông tin chính | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với chữ đang chọn hoặc chữ của tài liệu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Dịch | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với chữ đang chọn hoặc chữ của tài liệu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Hỏi về PDF | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với chữ đang chọn hoặc chữ của tài liệu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Cài đặt AI | Hoạt động |  |
