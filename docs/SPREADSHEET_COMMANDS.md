# MiniSpreadsheet - trạng thái lệnh / command status

Sinh tự động bởi `tools/command_report.py` từ CommandManager (không viết tay).

**Hoạt động**: 214 · **Thử nghiệm**: 25 · **Chưa làm**: 8

## Thử nghiệm

- **Chèn → Bảng tổng hợp**: Tạo bảng tổng hợp tĩnh trên trang tính mới (hàng, cột, giá trị). Chưa phải PivotTable của Excel: không tự cập nhật, không kéo thả trường.
- **Chèn → Bảng tổng hợp đề xuất**: Đề xuất vài cách tổng hợp dựa trên kiểu dữ liệu từng cột; kết quả là bảng tĩnh.
- **Bố cục → Nhóm**: Các đối tượng trong nhóm được chọn và di chuyển cùng nhau trong phiên làm việc; nhóm chưa được lưu vào tệp.
- **Bố cục → Bỏ nhóm**: Bỏ nhóm đã tạo trong phiên làm việc.
- **Dữ liệu → Làm mới dữ liệu**: Đọc lại các tệp đã nhập trong phiên làm việc này. Liên kết nguồn chưa được lưu vào tệp.
- **Dữ liệu → Điền thông minh**: Nhận ra các mẫu đơn giản: lấy một phần, ghép cột, đổi hoa thường, chữ cái đầu. Mẫu phức tạp sẽ báo không nhận ra.
- **Cộng tác → Trả lời**: Câu trả lời được ghi nối vào bình luận của ô (dạng ghi chú), chưa phải chuỗi bình luận của Excel 365.
- **Cộng tác → Theo dõi thay đổi**: Ghi lại các lần sửa giá trị ô trong phiên làm việc này và tô sáng ô đã sửa. Danh sách chưa được lưu vào tệp.
- **Cộng tác → Chấp nhận**: Chấp nhận các thay đổi đã ghi trong phiên làm việc.
- **Cộng tác → Từ chối**: Trả ô về giá trị trước khi sửa trong phiên làm việc.
- **Bảo vệ → Vùng được phép sửa**: Mở khóa các vùng bạn chọn để vẫn sửa được khi trang tính được bảo vệ. Chưa có mật khẩu riêng cho từng vùng.
- **Xem → Bố cục trang**: Hiện trang in thật với lề và giấy, chỉ để xem; muốn sửa ô hãy quay lại chế độ Thường.
- **Xem → Cửa sổ mới**: Mở cửa sổ thứ hai chỉ để xem cùng bảng tính, cập nhật theo khi bạn sửa ở cửa sổ chính.
- **Xem → Chế độ xem đã lưu**: Lưu trang tính, vị trí, thu phóng và cố định khung để quay lại trong phiên làm việc; chưa lưu vào tệp.
- **Tiện ích → Quản lý tiện ích**: Mở được danh sách (hiện trống); chưa cài được tiện ích. MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài.
- **Tiện ích → Đã cài đặt**: Danh sách tiện ích đã cài (hiện trống). MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài.
- **Công cụ AI → Tạo công thức**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Giải thích công thức**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Phân tích dữ liệu**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Gợi ý biểu đồ**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Tóm tắt dữ liệu**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Làm sạch dữ liệu**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Dịch ô**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Tạo bảng**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Tìm bất thường**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.

## Chưa làm

- **Cộng tác → Cộng tác trực tuyến**: Cùng sửa trực tuyến cần máy chủ; MiniOffice là ứng dụng ngoại tuyến nên không giả lập tính năng này.
- **Bảo vệ → Mật khẩu mở tệp**: Mã hóa tệp XLSX bằng mật khẩu cần thư viện mã hóa chưa có trong MiniOffice. Bạn vẫn có thể đặt mật khẩu khi bảo vệ trang tính (chặn sửa, không mã hóa nội dung).
- **Xem → Thước kẻ**: Thước kẻ chỉ có ích ở chế độ Bố cục trang có thể sửa, chưa được làm.
- **Tiện ích → Tải tiện ích**: MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài.
- **Tiện ích → Bật tiện ích**: MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài.
- **Tiện ích → Tắt tiện ích**: MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài.
- **Tiện ích → Gỡ tiện ích**: MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài.
- **Tiện ích → Cài đặt tiện ích**: MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài.

## Tất cả lệnh / All commands

| Thẻ / Tab | Lệnh / Command | Trạng thái / Status | Ghi chú / Note |
|---|---|---|---|
| Tệp | Mới | Hoạt động |  |
| Tệp | Mở | Hoạt động |  |
| Tệp | Gần đây | Hoạt động |  |
| Tệp | Lưu | Hoạt động |  |
| Tệp | Lưu thành | Hoạt động |  |
| Tệp | Tải xuống dạng | Hoạt động |  |
| Tệp | In | Hoạt động |  |
| Tệp | Xem trước khi in | Hoạt động |  |
| Tệp | Xuất PDF | Hoạt động |  |
| Tệp | Thuộc tính | Hoạt động |  |
| Tệp | Cài đặt bảng tính | Hoạt động |  |
| Tệp | Đóng | Hoạt động |  |
| Tệp | Tìm | Hoạt động |  |
| Trang đầu | Hoàn tác | Hoạt động |  |
| Trang đầu | Làm lại | Hoạt động |  |
| Trang đầu | Dán | Hoạt động |  |
| Trang đầu | Dán đặc biệt | Hoạt động |  |
| Trang đầu | Cắt | Hoạt động |  |
| Trang đầu | Sao chép | Hoạt động |  |
| Trang đầu | Sao chép định dạng | Hoạt động |  |
| Trang đầu | Xóa định dạng | Hoạt động |  |
| Trang đầu | Tăng cỡ chữ | Hoạt động |  |
| Trang đầu | Giảm cỡ chữ | Hoạt động |  |
| Trang đầu | In đậm | Hoạt động |  |
| Trang đầu | In nghiêng | Hoạt động |  |
| Trang đầu | Gạch chân | Hoạt động |  |
| Trang đầu | Gạch chân đôi | Hoạt động |  |
| Trang đầu | Gạch ngang | Hoạt động |  |
| Trang đầu | Màu chữ | Hoạt động |  |
| Trang đầu | Màu nền ô | Hoạt động |  |
| Trang đầu | Đường viền | Hoạt động |  |
| Trang đầu | Kiểu đường viền | Hoạt động |  |
| Trang đầu | Căn trái | Hoạt động |  |
| Trang đầu | Căn giữa | Hoạt động |  |
| Trang đầu | Căn phải | Hoạt động |  |
| Trang đầu | Căn trên | Hoạt động |  |
| Trang đầu | Căn giữa theo chiều dọc | Hoạt động |  |
| Trang đầu | Căn dưới | Hoạt động |  |
| Trang đầu | Xuống dòng tự động | Hoạt động |  |
| Trang đầu | Gộp ô | Hoạt động |  |
| Trang đầu | Gộp và căn giữa | Hoạt động |  |
| Trang đầu | Hướng chữ | Hoạt động |  |
| Trang đầu | Tăng thụt lề | Hoạt động |  |
| Trang đầu | Giảm thụt lề | Hoạt động |  |
| Trang đầu | Chung | Hoạt động |  |
| Trang đầu | Số | Hoạt động |  |
| Trang đầu | Tiền tệ | Hoạt động |  |
| Trang đầu | Kế toán | Hoạt động |  |
| Trang đầu | Phần trăm | Hoạt động |  |
| Trang đầu | Ngày | Hoạt động |  |
| Trang đầu | Giờ | Hoạt động |  |
| Trang đầu | Phân số | Hoạt động |  |
| Trang đầu | Khoa học | Hoạt động |  |
| Trang đầu | Dạng văn bản | Hoạt động |  |
| Trang đầu | Thêm số lẻ | Hoạt động |  |
| Trang đầu | Bớt số lẻ | Hoạt động |  |
| Trang đầu | Chèn ô | Hoạt động |  |
| Trang đầu | Xóa ô | Hoạt động |  |
| Trang đầu | Chèn hàng | Hoạt động |  |
| Trang đầu | Xóa hàng | Hoạt động |  |
| Trang đầu | Chèn cột | Hoạt động |  |
| Trang đầu | Xóa cột | Hoạt động |  |
| Trang đầu | Định dạng ô | Hoạt động |  |
| Trang đầu | Chiều cao hàng | Hoạt động |  |
| Trang đầu | Độ rộng cột | Hoạt động |  |
| Trang đầu | Tự khớp chiều cao hàng | Hoạt động |  |
| Trang đầu | Tự khớp độ rộng cột | Hoạt động |  |
| Trang đầu | Ẩn hàng | Hoạt động |  |
| Trang đầu | Hiện hàng | Hoạt động |  |
| Trang đầu | Ẩn cột | Hoạt động |  |
| Trang đầu | Hiện cột | Hoạt động |  |
| Trang đầu | Tự tính tổng | Hoạt động |  |
| Trang đầu | Điền | Hoạt động |  |
| Trang đầu | Điền xuống | Hoạt động |  |
| Trang đầu | Điền sang phải | Hoạt động |  |
| Trang đầu | Xóa | Hoạt động |  |
| Trang đầu | Sắp xếp tăng dần | Hoạt động |  |
| Trang đầu | Sắp xếp giảm dần | Hoạt động |  |
| Trang đầu | Tìm | Hoạt động |  |
| Trang đầu | Thay thế | Hoạt động |  |
| Trang đầu | Chọn tất cả | Hoạt động |  |
| Trang đầu | Đi tới | Hoạt động |  |
| Trang đầu | Chọn đặc biệt | Hoạt động |  |
| Trang đầu | Định dạng có điều kiện | Hoạt động |  |
| Trang đầu | Định dạng thành bảng | Hoạt động |  |
| Trang đầu | Kiểu ô | Hoạt động |  |
| Trang đầu | Kiểu bảng | Hoạt động |  |
| Chèn | Bảng | Hoạt động |  |
| Chèn | Bảng tổng hợp | Thử nghiệm | Tạo bảng tổng hợp tĩnh trên trang tính mới (hàng, cột, giá trị). Chưa phải PivotTable của Excel: không tự cập nhật, không kéo thả trường. |
| Chèn | Bảng tổng hợp đề xuất | Thử nghiệm | Đề xuất vài cách tổng hợp dựa trên kiểu dữ liệu từng cột; kết quả là bảng tĩnh. |
| Chèn | Hình ảnh | Hoạt động |  |
| Chèn | Hình dạng | Hoạt động |  |
| Chèn | Biểu tượng | Hoạt động |  |
| Chèn | Hộp chữ | Hoạt động |  |
| Chèn | Cột | Hoạt động |  |
| Chèn | Thanh ngang | Hoạt động |  |
| Chèn | Đường | Hoạt động |  |
| Chèn | Tròn | Hoạt động |  |
| Chèn | Vành khuyên | Hoạt động |  |
| Chèn | Vùng | Hoạt động |  |
| Chèn | Phân tán | Hoạt động |  |
| Chèn | Cột và đường | Hoạt động |  |
| Chèn | Thiết kế biểu đồ | Hoạt động |  |
| Chèn | Định dạng biểu đồ | Hoạt động |  |
| Chèn | Liên kết | Hoạt động |  |
| Chèn | Liên kết ngoài | Hoạt động |  |
| Chèn | Phương trình | Hoạt động |  |
| Chèn | Ký hiệu | Hoạt động |  |
| Chèn | Bình luận | Hoạt động |  |
| Chèn | Trang tính mới | Hoạt động |  |
| Bố cục | Lề trang | Hoạt động |  |
| Bố cục | Hướng giấy | Hoạt động |  |
| Bố cục | Khổ giấy | Hoạt động |  |
| Bố cục | Vùng in | Hoạt động |  |
| Bố cục | Tiêu đề in | Hoạt động |  |
| Bố cục | Ngắt trang | Hoạt động |  |
| Bố cục | Rộng | Hoạt động |  |
| Bố cục | Cao | Hoạt động |  |
| Bố cục | Tỷ lệ in | Hoạt động |  |
| Bố cục | Hiện đường lưới | Hoạt động |  |
| Bố cục | Hiện tiêu đề hàng/cột | Hoạt động |  |
| Bố cục | In đường lưới | Hoạt động |  |
| Bố cục | In tiêu đề hàng/cột | Hoạt động |  |
| Bố cục | Đưa lên trên | Hoạt động |  |
| Bố cục | Đưa xuống dưới | Hoạt động |  |
| Bố cục | Căn đối tượng | Hoạt động |  |
| Bố cục | Nhóm | Thử nghiệm | Các đối tượng trong nhóm được chọn và di chuyển cùng nhau trong phiên làm việc; nhóm chưa được lưu vào tệp. |
| Bố cục | Bỏ nhóm | Thử nghiệm | Bỏ nhóm đã tạo trong phiên làm việc. |
| Bố cục | Xoay | Hoạt động |  |
| Công thức | Chèn hàm | Hoạt động |  |
| Công thức | Tự tính tổng | Hoạt động |  |
| Công thức | Tài chính | Hoạt động |  |
| Công thức | Logic | Hoạt động |  |
| Công thức | Hàm văn bản | Hoạt động |  |
| Công thức | Ngày và giờ | Hoạt động |  |
| Công thức | Tra cứu | Hoạt động |  |
| Công thức | Hàm toán | Hoạt động |  |
| Công thức | Thống kê | Hoạt động |  |
| Công thức | Kỹ thuật | Hoạt động |  |
| Công thức | Thông tin | Hoạt động |  |
| Công thức | Cơ sở dữ liệu | Hoạt động |  |
| Công thức | Quản lý tên | Hoạt động |  |
| Công thức | Đặt tên | Hoạt động |  |
| Công thức | Dùng trong công thức | Hoạt động |  |
| Công thức | Tạo từ vùng chọn | Hoạt động |  |
| Công thức | Ô nguồn | Hoạt động |  |
| Công thức | Ô phụ thuộc | Hoạt động |  |
| Công thức | Bỏ mũi tên | Hoạt động |  |
| Công thức | Hiện công thức | Hoạt động |  |
| Công thức | Kiểm tra lỗi | Hoạt động |  |
| Công thức | Tính từng bước | Hoạt động |  |
| Công thức | Tùy chọn tính | Hoạt động |  |
| Công thức | Tính lại ngay | Hoạt động |  |
| Công thức | Tính trang tính | Hoạt động |  |
| Công thức | Tính tự động | Hoạt động |  |
| Công thức | Tính thủ công | Hoạt động |  |
| Công thức | Đối số hàm | Hoạt động |  |
| Công thức | Dựng công thức | Hoạt động |  |
| Dữ liệu | Từ CSV | Hoạt động |  |
| Dữ liệu | Từ văn bản | Hoạt động |  |
| Dữ liệu | Từ bảng tính | Hoạt động |  |
| Dữ liệu | Làm mới dữ liệu | Thử nghiệm | Đọc lại các tệp đã nhập trong phiên làm việc này. Liên kết nguồn chưa được lưu vào tệp. |
| Dữ liệu | Sắp xếp A đến Z | Hoạt động |  |
| Dữ liệu | Sắp xếp Z đến A | Hoạt động |  |
| Dữ liệu | Sắp xếp tùy chỉnh | Hoạt động |  |
| Dữ liệu | Bộ lọc | Hoạt động |  |
| Dữ liệu | Bỏ lọc | Hoạt động |  |
| Dữ liệu | Áp dụng lại | Hoạt động |  |
| Dữ liệu | Lọc nâng cao | Hoạt động |  |
| Dữ liệu | Tách văn bản thành cột | Hoạt động |  |
| Dữ liệu | Xóa trùng lặp | Hoạt động |  |
| Dữ liệu | Kiểm tra dữ liệu | Hoạt động |  |
| Dữ liệu | Điền thông minh | Thử nghiệm | Nhận ra các mẫu đơn giản: lấy một phần, ghép cột, đổi hoa thường, chữ cái đầu. Mẫu phức tạp sẽ báo không nhận ra. |
| Dữ liệu | Hợp nhất | Hoạt động |  |
| Dữ liệu | Nhóm | Hoạt động |  |
| Dữ liệu | Bỏ nhóm | Hoạt động |  |
| Dữ liệu | Tổng phụ | Hoạt động |  |
| Dữ liệu | Hiện chi tiết | Hoạt động |  |
| Dữ liệu | Ẩn chi tiết | Hoạt động |  |
| Dữ liệu | Phân tích giả định | Hoạt động |  |
| Dữ liệu | Tìm mục tiêu | Hoạt động |  |
| Dữ liệu | Quản lý kịch bản | Hoạt động |  |
| Cộng tác | Thêm bình luận | Hoạt động |  |
| Cộng tác | Sửa bình luận | Hoạt động |  |
| Cộng tác | Xóa bình luận | Hoạt động |  |
| Cộng tác | Trả lời | Thử nghiệm | Câu trả lời được ghi nối vào bình luận của ô (dạng ghi chú), chưa phải chuỗi bình luận của Excel 365. |
| Cộng tác | Hiện bình luận | Hoạt động |  |
| Cộng tác | Ẩn bình luận | Hoạt động |  |
| Cộng tác | Theo dõi thay đổi | Thử nghiệm | Ghi lại các lần sửa giá trị ô trong phiên làm việc này và tô sáng ô đã sửa. Danh sách chưa được lưu vào tệp. |
| Cộng tác | Chấp nhận | Thử nghiệm | Chấp nhận các thay đổi đã ghi trong phiên làm việc. |
| Cộng tác | Từ chối | Thử nghiệm | Trả ô về giá trị trước khi sửa trong phiên làm việc. |
| Cộng tác | Lịch sử phiên bản | Hoạt động |  |
| Cộng tác | So sánh bảng tính | Hoạt động |  |
| Cộng tác | Cộng tác trực tuyến | Chưa làm | Cùng sửa trực tuyến cần máy chủ; MiniOffice là ứng dụng ngoại tuyến nên không giả lập tính năng này. |
| Bảo vệ | Bảo vệ trang tính | Hoạt động |  |
| Bảo vệ | Bỏ bảo vệ trang tính | Hoạt động |  |
| Bảo vệ | Bảo vệ sổ tính | Hoạt động |  |
| Bảo vệ | Mật khẩu mở tệp | Chưa làm | Mã hóa tệp XLSX bằng mật khẩu cần thư viện mã hóa chưa có trong MiniOffice. Bạn vẫn có thể đặt mật khẩu khi bảo vệ trang tính (chặn sửa, không mã hóa nội dung). |
| Bảo vệ | Khóa ô | Hoạt động |  |
| Bảo vệ | Mở khóa ô | Hoạt động |  |
| Bảo vệ | Vùng được phép sửa | Thử nghiệm | Mở khóa các vùng bạn chọn để vẫn sửa được khi trang tính được bảo vệ. Chưa có mật khẩu riêng cho từng vùng. |
| Bảo vệ | Ẩn công thức | Hoạt động |  |
| Xem | Thường | Hoạt động |  |
| Xem | Bố cục trang | Thử nghiệm | Hiện trang in thật với lề và giấy, chỉ để xem; muốn sửa ô hãy quay lại chế độ Thường. |
| Xem | Xem ngắt trang | Hoạt động |  |
| Xem | Thanh công thức | Hoạt động |  |
| Xem | Đường lưới | Hoạt động |  |
| Xem | Tiêu đề hàng/cột | Hoạt động |  |
| Xem | Ngăn điều hướng | Hoạt động |  |
| Xem | Thước kẻ | Chưa làm | Thước kẻ chỉ có ích ở chế độ Bố cục trang có thể sửa, chưa được làm. |
| Xem | Thu phóng | Hoạt động |  |
| Xem | 100% | Hoạt động |  |
| Xem | Phóng to | Hoạt động |  |
| Xem | Thu nhỏ | Hoạt động |  |
| Xem | Vừa vùng chọn | Hoạt động |  |
| Xem | Cửa sổ mới | Thử nghiệm | Mở cửa sổ thứ hai chỉ để xem cùng bảng tính, cập nhật theo khi bạn sửa ở cửa sổ chính. |
| Xem | Cố định khung | Hoạt động |  |
| Xem | Cố định hàng đầu | Hoạt động |  |
| Xem | Cố định cột đầu | Hoạt động |  |
| Xem | Chia khung | Hoạt động |  |
| Xem | Ẩn cửa sổ | Hoạt động |  |
| Xem | Hiện cửa sổ | Hoạt động |  |
| Xem | Chuyển cửa sổ | Hoạt động |  |
| Xem | Hiện trang tính | Hoạt động |  |
| Xem | Ẩn trang tính | Hoạt động |  |
| Xem | Chế độ xem đã lưu | Thử nghiệm | Lưu trang tính, vị trí, thu phóng và cố định khung để quay lại trong phiên làm việc; chưa lưu vào tệp. |
| Xem | Toàn màn hình | Hoạt động |  |
| Xem | Sáng / Tối | Hoạt động |  |
| Xem | Thu gọn ribbon | Hoạt động |  |
| Xem | Bảng thuộc tính | Hoạt động |  |
| Tiện ích | Quản lý tiện ích | Thử nghiệm | Mở được danh sách (hiện trống); chưa cài được tiện ích. MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài. |
| Tiện ích | Đã cài đặt | Thử nghiệm | Danh sách tiện ích đã cài (hiện trống). MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài. |
| Tiện ích | Tải tiện ích | Chưa làm | MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài. |
| Tiện ích | Bật tiện ích | Chưa làm | MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài. |
| Tiện ích | Tắt tiện ích | Chưa làm | MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài. |
| Tiện ích | Gỡ tiện ích | Chưa làm | MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài. |
| Tiện ích | Cài đặt tiện ích | Chưa làm | MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài. |
| Công cụ AI | Tạo công thức | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Giải thích công thức | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Phân tích dữ liệu | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Gợi ý biểu đồ | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Tóm tắt dữ liệu | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Làm sạch dữ liệu | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Dịch ô | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Tạo bảng | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Tìm bất thường | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với dữ liệu đang chọn; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Cài đặt AI | Hoạt động |  |
