# MiniPresentation - trạng thái lệnh / command status

Sinh tự động bởi `tools/command_report.py` từ CommandManager (không viết tay).

**Hoạt động**: 334 · **Thử nghiệm**: 26 · **Chưa làm**: 10

## Thử nghiệm

- **Tệp → OpenDocument (*.odp)**: Cần LibreOffice trên máy; vài hiệu ứng và định dạng có thể đổi khi chuyển.
- **Tệp → PowerPoint 97-2003 (*.ppt)**: Cần LibreOffice trên máy; vài hiệu ứng và định dạng có thể đổi khi chuyển.
- **Chèn → SmartArt**: Sơ đồ được chèn thành nhóm hình gốc: sửa được từng hình và mở đúng trong PowerPoint, nhưng PowerPoint không coi đó là đối tượng SmartArt.
- **Chèn → Sơ đồ**: Sơ đồ được chèn thành nhóm hình gốc: sửa được từng hình và mở đúng trong PowerPoint, nhưng PowerPoint không coi đó là đối tượng SmartArt.
- **Chèn → Phương trình**: Phương trình được chèn thành ảnh nét cao; nhấp đúp để sửa lại trong MiniOffice. PowerPoint thấy nó là ảnh, không phải phương trình.
- **Chèn → Đối tượng nhúng**: Tệp được nhúng và mở được bằng nhấp đúp trong PowerPoint. MiniPresentation chỉ hiện biểu tượng, chưa mở tệp nhúng.
- **Thiết kế → Nhập chủ đề**: Lấy màu và phông chữ của chủ đề; chưa lấy hình trang trí và bố cục của tệp đó.
- **Thiết kế → Gợi ý bố cục**: Tính theo quy tắc có sẵn trên máy, không dùng AI.
- **Thiết kế → Gợi ý chủ đề**: Tính theo quy tắc có sẵn trên máy, không dùng AI.
- **Cộng tác → Theo dõi thay đổi**: Ghi lại danh sách thao tác trong phiên làm việc này. Chưa lưu vào tệp và chưa chấp nhận/từ chối từng thay đổi; dùng Hoàn tác để quay lại.
- **Cộng tác → Danh sách thay đổi**: Ghi lại danh sách thao tác trong phiên làm việc này. Chưa lưu vào tệp và chưa chấp nhận/từ chối từng thay đổi; dùng Hoàn tác để quay lại.
- **Bảo vệ → Đánh dấu bản cuối**: Dấu này được lưu trong tệp và MiniPresentation tôn trọng nó; PowerPoint có thể không hiện thanh cảnh báo.
- **Xem → Cửa sổ mới**: Mở cửa sổ thứ hai chỉ để xem cùng bản trình chiếu, cập nhật theo khi bạn sửa ở cửa sổ chính.
- **Tiện ích → Quản lý tiện ích**: Mở được danh sách (hiện trống); chưa cài được tiện ích. MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài.
- **Tiện ích → Đã cài đặt**: Danh sách tiện ích đã cài (hiện trống). MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài.
- **Công cụ AI → Tạo bản trình chiếu**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Tạo slide**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Viết lại**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Tóm tắt**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Dịch slide**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Gợi ý bố cục**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Gợi ý hình ảnh**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Tạo ghi chú**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Tạo dàn ý**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Cải thiện thiết kế**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.
- **Công cụ AI → Tạo biểu đồ**: AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi.

## Chưa làm

- **Chèn → Ghi màn hình**: Chưa có bộ ghi màn hình. Hãy ghi bằng công cụ của Windows (Win+G) rồi dùng Chèn > Video.
- **Chèn → Ghi âm**: Chưa có bộ ghi âm. Hãy ghi bằng ứng dụng ghi âm của Windows rồi dùng Chèn > Âm thanh.
- **Trình chiếu → Ghi bài trình bày**: Chưa ghi được giọng nói và hình ảnh. Diễn tập đã lưu được thời gian của từng slide.
- **Cộng tác → Cùng chỉnh sửa trực tuyến**: MiniOffice chạy hoàn toàn trên máy của bạn và không có máy chủ, nên không có cộng tác trực tuyến.
- **Bảo vệ → Mật khẩu mở tệp**: Mã hóa tệp PPTX bằng mật khẩu chưa được làm. Mật khẩu chỉnh sửa ở nút Bảo vệ bản trình chiếu không mã hóa nội dung.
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
| Tệp | Lưu bản sao | Hoạt động |  |
| Tệp | In | Hoạt động |  |
| Tệp | Xem trước khi in | Hoạt động |  |
| Tệp | Xuất PDF | Hoạt động |  |
| Tệp | Xuất ảnh | Hoạt động |  |
| Tệp | Xuất bản trình chiếu | Hoạt động |  |
| Tệp | PowerPoint (*.pptx) | Hoạt động |  |
| Tệp | OpenDocument (*.odp) | Thử nghiệm | Cần LibreOffice trên máy; vài hiệu ứng và định dạng có thể đổi khi chuyển. |
| Tệp | PowerPoint 97-2003 (*.ppt) | Thử nghiệm | Cần LibreOffice trên máy; vài hiệu ứng và định dạng có thể đổi khi chuyển. |
| Tệp | Thuộc tính | Hoạt động |  |
| Tệp | Cài đặt | Hoạt động |  |
| Tệp | Đóng | Hoạt động |  |
| Trang đầu | Hoàn tác | Hoạt động |  |
| Trang đầu | Làm lại | Hoạt động |  |
| Trang đầu | Dán | Hoạt động |  |
| Trang đầu | Dán đặc biệt | Hoạt động |  |
| Trang đầu | Cắt | Hoạt động |  |
| Trang đầu | Sao chép | Hoạt động |  |
| Trang đầu | Sao chép định dạng | Hoạt động |  |
| Trang đầu | Slide mới | Hoạt động |  |
| Trang đầu | Nhân bản slide | Hoạt động |  |
| Trang đầu | Xóa slide | Hoạt động |  |
| Trang đầu | Đặt lại | Hoạt động |  |
| Trang đầu | Bố cục | Hoạt động |  |
| Trang đầu | Phần | Hoạt động |  |
| Trang đầu | Thêm phần | Hoạt động |  |
| Trang đầu | Đổi tên phần | Hoạt động |  |
| Trang đầu | Xóa phần | Hoạt động |  |
| Trang đầu | Xóa mọi phần | Hoạt động |  |
| Trang đầu | Thu gọn mọi phần | Hoạt động |  |
| Trang đầu | Mở rộng mọi phần | Hoạt động |  |
| Trang đầu | Dùng lại slide | Hoạt động |  |
| Trang đầu | Đổi tên slide | Hoạt động |  |
| Trang đầu | Ẩn slide | Hoạt động |  |
| Trang đầu | Sao chép slide | Hoạt động |  |
| Trang đầu | Cắt slide | Hoạt động |  |
| Trang đầu | Dán slide | Hoạt động |  |
| Trang đầu | Di chuyển lên | Hoạt động |  |
| Trang đầu | Di chuyển xuống | Hoạt động |  |
| Trang đầu | Lên đầu | Hoạt động |  |
| Trang đầu | Xuống cuối | Hoạt động |  |
| Trang đầu | Tăng cỡ chữ | Hoạt động |  |
| Trang đầu | Giảm cỡ chữ | Hoạt động |  |
| Trang đầu | Đậm | Hoạt động |  |
| Trang đầu | Nghiêng | Hoạt động |  |
| Trang đầu | Gạch chân | Hoạt động |  |
| Trang đầu | Gạch ngang chữ | Hoạt động |  |
| Trang đầu | Chỉ số trên | Hoạt động |  |
| Trang đầu | Chỉ số dưới | Hoạt động |  |
| Trang đầu | Màu chữ | Hoạt động |  |
| Trang đầu | Tô nền chữ | Hoạt động |  |
| Trang đầu | Đổi kiểu chữ hoa | Hoạt động |  |
| Trang đầu | Xóa định dạng chữ | Hoạt động |  |
| Trang đầu | Căn trái | Hoạt động |  |
| Trang đầu | Căn giữa | Hoạt động |  |
| Trang đầu | Căn phải | Hoạt động |  |
| Trang đầu | Căn đều | Hoạt động |  |
| Trang đầu | Gạch đầu dòng | Hoạt động |  |
| Trang đầu | Đánh số | Hoạt động |  |
| Trang đầu | Giảm thụt lề | Hoạt động |  |
| Trang đầu | Tăng thụt lề | Hoạt động |  |
| Trang đầu | Giãn dòng | Hoạt động |  |
| Trang đầu | Giãn đoạn | Hoạt động |  |
| Trang đầu | Đoạn văn... | Hoạt động |  |
| Trang đầu | Hướng chữ | Hoạt động |  |
| Trang đầu | Căn dọc | Hoạt động |  |
| Trang đầu | Hình khối | Hoạt động |  |
| Trang đầu | Sắp xếp | Hoạt động |  |
| Trang đầu | Đưa lên trên cùng | Hoạt động |  |
| Trang đầu | Đưa xuống dưới cùng | Hoạt động |  |
| Trang đầu | Đưa lên một lớp | Hoạt động |  |
| Trang đầu | Đưa xuống một lớp | Hoạt động |  |
| Trang đầu | Căn chỉnh | Hoạt động |  |
| Trang đầu | Căn mép trái | Hoạt động |  |
| Trang đầu | Căn giữa theo chiều ngang | Hoạt động |  |
| Trang đầu | Căn mép phải | Hoạt động |  |
| Trang đầu | Căn mép trên | Hoạt động |  |
| Trang đầu | Căn giữa theo chiều dọc | Hoạt động |  |
| Trang đầu | Căn mép dưới | Hoạt động |  |
| Trang đầu | Căn theo slide | Hoạt động |  |
| Trang đầu | Dàn đều ngang | Hoạt động |  |
| Trang đầu | Dàn đều dọc | Hoạt động |  |
| Trang đầu | Cùng chiều rộng | Hoạt động |  |
| Trang đầu | Cùng chiều cao | Hoạt động |  |
| Trang đầu | Nhóm | Hoạt động |  |
| Trang đầu | Bỏ nhóm | Hoạt động |  |
| Trang đầu | Xoay | Hoạt động |  |
| Trang đầu | Xoay phải 90° | Hoạt động |  |
| Trang đầu | Xoay trái 90° | Hoạt động |  |
| Trang đầu | Lật ngang | Hoạt động |  |
| Trang đầu | Lật dọc | Hoạt động |  |
| Trang đầu | Màu nền hình | Hoạt động |  |
| Trang đầu | Đường viền | Hoạt động |  |
| Trang đầu | Hiệu ứng hình | Hoạt động |  |
| Trang đầu | Kiểu nhanh | Hoạt động |  |
| Trang đầu | Tìm | Hoạt động |  |
| Trang đầu | Thay thế | Hoạt động |  |
| Trang đầu | Chọn tất cả | Hoạt động |  |
| Trang đầu | Chọn đối tượng | Hoạt động |  |
| Trang đầu | Bảng chọn | Hoạt động |  |
| Trang đầu | Xóa | Hoạt động |  |
| Trang đầu | Nhân đôi | Hoạt động |  |
| Chèn | Số slide | Hoạt động |  |
| Chèn | Đầu trang và chân trang | Hoạt động |  |
| Chèn | Bảng | Hoạt động |  |
| Chèn | Vẽ bảng | Hoạt động |  |
| Chèn | Thuộc tính bảng | Hoạt động |  |
| Chèn | Hình ảnh | Hoạt động |  |
| Chèn | Ảnh từ địa chỉ web | Hoạt động |  |
| Chèn | Thay ảnh | Hoạt động |  |
| Chèn | Cắt ảnh | Hoạt động |  |
| Chèn | Thuộc tính ảnh | Hoạt động |  |
| Chèn | Hình khối | Hoạt động |  |
| Chèn | Biểu tượng | Hoạt động |  |
| Chèn | SmartArt | Thử nghiệm | Sơ đồ được chèn thành nhóm hình gốc: sửa được từng hình và mở đúng trong PowerPoint, nhưng PowerPoint không coi đó là đối tượng SmartArt. |
| Chèn | Sửa sơ đồ | Hoạt động |  |
| Chèn | Sơ đồ | Thử nghiệm | Sơ đồ được chèn thành nhóm hình gốc: sửa được từng hình và mở đúng trong PowerPoint, nhưng PowerPoint không coi đó là đối tượng SmartArt. |
| Chèn | Biểu đồ cột | Hoạt động |  |
| Chèn | Biểu đồ thanh ngang | Hoạt động |  |
| Chèn | Biểu đồ đường | Hoạt động |  |
| Chèn | Biểu đồ tròn | Hoạt động |  |
| Chèn | Biểu đồ vành khuyên | Hoạt động |  |
| Chèn | Biểu đồ vùng | Hoạt động |  |
| Chèn | Biểu đồ phân tán | Hoạt động |  |
| Chèn | Biểu đồ cột và đường | Hoạt động |  |
| Chèn | Hộp văn bản | Hoạt động |  |
| Chèn | Chữ nghệ thuật | Hoạt động |  |
| Chèn | Liên kết | Hoạt động |  |
| Chèn | Bỏ liên kết | Hoạt động |  |
| Chèn | Phương trình | Thử nghiệm | Phương trình được chèn thành ảnh nét cao; nhấp đúp để sửa lại trong MiniOffice. PowerPoint thấy nó là ảnh, không phải phương trình. |
| Chèn | Ký hiệu | Hoạt động |  |
| Chèn | Ngày giờ | Hoạt động |  |
| Chèn | Âm thanh | Hoạt động |  |
| Chèn | Video | Hoạt động |  |
| Chèn | Ghi màn hình | Chưa làm | Chưa có bộ ghi màn hình. Hãy ghi bằng công cụ của Windows (Win+G) rồi dùng Chèn > Video. |
| Chèn | Ghi âm | Chưa làm | Chưa có bộ ghi âm. Hãy ghi bằng ứng dụng ghi âm của Windows rồi dùng Chèn > Âm thanh. |
| Chèn | Đối tượng nhúng | Thử nghiệm | Tệp được nhúng và mở được bằng nhấp đúp trong PowerPoint. MiniPresentation chỉ hiện biểu tượng, chưa mở tệp nhúng. |
| Chèn | Bình luận | Hoạt động |  |
| Vẽ | Chọn | Hoạt động |  |
| Vẽ | Bút mực | Hoạt động |  |
| Vẽ | Bút chì | Hoạt động |  |
| Vẽ | Bút dạ quang | Hoạt động |  |
| Vẽ | Tẩy | Hoạt động |  |
| Vẽ | Đường thẳng | Hoạt động |  |
| Vẽ | Mũi tên | Hoạt động |  |
| Vẽ | Hình chữ nhật | Hoạt động |  |
| Vẽ | Chữ nhật bo góc | Hoạt động |  |
| Vẽ | Hình elip | Hoạt động |  |
| Vẽ | Tam giác | Hoạt động |  |
| Vẽ | Vẽ tự do | Hoạt động |  |
| Vẽ | Hộp văn bản | Hoạt động |  |
| Vẽ | Màu nét | Hoạt động |  |
| Vẽ | Màu tô | Hoạt động |  |
| Vẽ | Độ dày nét | Hoạt động |  |
| Vẽ | Kiểu nét | Hoạt động |  |
| Vẽ | Độ trong suốt | Hoạt động |  |
| Vẽ | Hiệu ứng hình | Hoạt động |  |
| Vẽ | Xóa mọi nét vẽ | Hoạt động |  |
| Thiết kế | Chủ đề | Hoạt động |  |
| Thiết kế | Tạo chủ đề | Hoạt động |  |
| Thiết kế | Lưu chủ đề | Hoạt động |  |
| Thiết kế | Nhập chủ đề | Thử nghiệm | Lấy màu và phông chữ của chủ đề; chưa lấy hình trang trí và bố cục của tệp đó. |
| Thiết kế | Màu | Hoạt động |  |
| Thiết kế | Phông | Hoạt động |  |
| Thiết kế | Hiệu ứng | Hoạt động |  |
| Thiết kế | Kiểu nền | Hoạt động |  |
| Thiết kế | 4:3 | Hoạt động |  |
| Thiết kế | 16:9 | Hoạt động |  |
| Thiết kế | Khổ tùy chỉnh | Hoạt động |  |
| Thiết kế | Dọc | Hoạt động |  |
| Thiết kế | Ngang | Hoạt động |  |
| Thiết kế | Định dạng nền | Hoạt động |  |
| Thiết kế | Áp nền cho mọi slide | Hoạt động |  |
| Thiết kế | Gợi ý bố cục | Thử nghiệm | Tính theo quy tắc có sẵn trên máy, không dùng AI. |
| Thiết kế | Sắp xếp nội dung | Hoạt động |  |
| Thiết kế | Gợi ý chủ đề | Thử nghiệm | Tính theo quy tắc có sẵn trên máy, không dùng AI. |
| Chuyển slide | Không có | Hoạt động |  |
| Chuyển slide | Mờ dần | Hoạt động |  |
| Chuyển slide | Đẩy | Hoạt động |  |
| Chuyển slide | Quét | Hoạt động |  |
| Chuyển slide | Tách | Hoạt động |  |
| Chuyển slide | Hé lộ | Hoạt động |  |
| Chuyển slide | Thanh ngẫu nhiên | Hoạt động |  |
| Chuyển slide | Hình khối | Hoạt động |  |
| Chuyển slide | Lật mở | Hoạt động |  |
| Chuyển slide | Che phủ | Hoạt động |  |
| Chuyển slide | Chớp sáng | Hoạt động |  |
| Chuyển slide | Tùy chọn hiệu ứng | Hoạt động |  |
| Chuyển slide | Âm thanh | Hoạt động |  |
| Chuyển slide | Khi nhấp chuột | Hoạt động |  |
| Chuyển slide | Áp dụng cho tất cả | Hoạt động |  |
| Chuyển slide | Xem trước | Hoạt động |  |
| Hoạt ảnh | Không có | Hoạt động |  |
| Hoạt ảnh | Xuất hiện | Hoạt động |  |
| Hoạt ảnh | Mờ dần | Hoạt động |  |
| Hoạt ảnh | Bay vào | Hoạt động |  |
| Hoạt ảnh | Nổi lên | Hoạt động |  |
| Hoạt ảnh | Tách | Hoạt động |  |
| Hoạt ảnh | Quét | Hoạt động |  |
| Hoạt ảnh | Phóng to | Hoạt động |  |
| Hoạt ảnh | Nảy | Hoạt động |  |
| Hoạt ảnh | Xoay tròn | Hoạt động |  |
| Hoạt ảnh | Phóng to/thu nhỏ | Hoạt động |  |
| Hoạt ảnh | Đường chuyển động | Hoạt động |  |
| Hoạt ảnh | Tự vẽ đường... | Hoạt động |  |
| Hoạt ảnh | Thêm hoạt ảnh | Hoạt động |  |
| Hoạt ảnh | Thoát: Xuất hiện | Hoạt động |  |
| Hoạt ảnh | Thoát: Mờ dần | Hoạt động |  |
| Hoạt ảnh | Thoát: Bay vào | Hoạt động |  |
| Hoạt ảnh | Thoát: Nổi lên | Hoạt động |  |
| Hoạt ảnh | Thoát: Tách | Hoạt động |  |
| Hoạt ảnh | Thoát: Quét | Hoạt động |  |
| Hoạt ảnh | Thoát: Phóng to | Hoạt động |  |
| Hoạt ảnh | Thoát: Nảy | Hoạt động |  |
| Hoạt ảnh | Tùy chọn hiệu ứng | Hoạt động |  |
| Hoạt ảnh | Theo từng đoạn | Hoạt động |  |
| Hoạt ảnh | Bảng hoạt ảnh | Hoạt động |  |
| Hoạt ảnh | Sao chép hoạt ảnh | Hoạt động |  |
| Hoạt ảnh | Xóa hoạt ảnh | Hoạt động |  |
| Hoạt ảnh | Kích hoạt | Hoạt động |  |
| Hoạt ảnh | Chạy sớm hơn | Hoạt động |  |
| Hoạt ảnh | Chạy muộn hơn | Hoạt động |  |
| Hoạt ảnh | Xem trước | Hoạt động |  |
| Trình chiếu | Từ đầu | Hoạt động |  |
| Trình chiếu | Từ slide hiện tại | Hoạt động |  |
| Trình chiếu | Trình chiếu tùy chỉnh | Hoạt động |  |
| Trình chiếu | Thiết lập | Hoạt động |  |
| Trình chiếu | Chế độ diễn giả | Hoạt động |  |
| Trình chiếu | Diễn tập | Hoạt động |  |
| Trình chiếu | Ghi bài trình bày | Chưa làm | Chưa ghi được giọng nói và hình ảnh. Diễn tập đã lưu được thời gian của từng slide. |
| Trình chiếu | Dùng thời gian đã đặt | Hoạt động |  |
| Trình chiếu | Lặp lại đến khi nhấn Esc | Hoạt động |  |
| Trình chiếu | Ẩn slide | Hoạt động |  |
| Trình chiếu | Tạm dừng | Hoạt động |  |
| Trình chiếu | Tiếp tục | Hoạt động |  |
| Trình chiếu | Trước | Hoạt động |  |
| Trình chiếu | Tiếp | Hoạt động |  |
| Trình chiếu | Kết thúc | Hoạt động |  |
| Trình chiếu | Màn hình đen | Hoạt động |  |
| Trình chiếu | Màn hình trắng | Hoạt động |  |
| Trình chiếu | Đi tới slide | Hoạt động |  |
| Trình chiếu | Tất cả slide | Hoạt động |  |
| Trình chiếu | Hiện ghi chú | Hoạt động |  |
| Trình chiếu | Con trỏ laser | Hoạt động |  |
| Trình chiếu | Bút | Hoạt động |  |
| Trình chiếu | Bút dạ quang | Hoạt động |  |
| Cộng tác | Thêm bình luận | Hoạt động |  |
| Cộng tác | Sửa bình luận | Hoạt động |  |
| Cộng tác | Xóa bình luận | Hoạt động |  |
| Cộng tác | Trả lời | Hoạt động |  |
| Cộng tác | Hiện bình luận | Hoạt động |  |
| Cộng tác | Ẩn bình luận | Hoạt động |  |
| Cộng tác | Bình luận trước | Hoạt động |  |
| Cộng tác | Bình luận sau | Hoạt động |  |
| Cộng tác | Bảng bình luận | Hoạt động |  |
| Cộng tác | Theo dõi thay đổi | Thử nghiệm | Ghi lại danh sách thao tác trong phiên làm việc này. Chưa lưu vào tệp và chưa chấp nhận/từ chối từng thay đổi; dùng Hoàn tác để quay lại. |
| Cộng tác | Danh sách thay đổi | Thử nghiệm | Ghi lại danh sách thao tác trong phiên làm việc này. Chưa lưu vào tệp và chưa chấp nhận/từ chối từng thay đổi; dùng Hoàn tác để quay lại. |
| Cộng tác | Lịch sử phiên bản | Hoạt động |  |
| Cộng tác | So sánh | Hoạt động |  |
| Cộng tác | Cùng chỉnh sửa trực tuyến | Chưa làm | MiniOffice chạy hoàn toàn trên máy của bạn và không có máy chủ, nên không có cộng tác trực tuyến. |
| Bảo vệ | Chỉ đọc | Hoạt động |  |
| Bảo vệ | Đánh dấu bản cuối | Thử nghiệm | Dấu này được lưu trong tệp và MiniPresentation tôn trọng nó; PowerPoint có thể không hiện thanh cảnh báo. |
| Bảo vệ | Bảo vệ bản trình chiếu | Hoạt động |  |
| Bảo vệ | Bỏ bảo vệ | Hoạt động |  |
| Bảo vệ | Mật khẩu mở tệp | Chưa làm | Mã hóa tệp PPTX bằng mật khẩu chưa được làm. Mật khẩu chỉnh sửa ở nút Bảo vệ bản trình chiếu không mã hóa nội dung. |
| Bảo vệ | Hạn chế chỉnh sửa | Hoạt động |  |
| Bảo vệ | Khóa đối tượng | Hoạt động |  |
| Bảo vệ | Mở khóa đối tượng | Hoạt động |  |
| Bảo vệ | Kiểm tra tài liệu | Hoạt động |  |
| Xem | Thường | Hoạt động |  |
| Xem | Sắp xếp slide | Hoạt động |  |
| Xem | Trang ghi chú | Hoạt động |  |
| Xem | Xem đọc | Hoạt động |  |
| Xem | Trình chiếu | Hoạt động |  |
| Xem | Thước kẻ | Hoạt động |  |
| Xem | Đường lưới | Hoạt động |  |
| Xem | Đường gióng | Hoạt động |  |
| Xem | Bám theo lưới | Hoạt động |  |
| Xem | Đường gióng thông minh | Hoạt động |  |
| Xem | Thêm đường gióng dọc | Hoạt động |  |
| Xem | Thêm đường gióng ngang | Hoạt động |  |
| Xem | Xóa mọi đường gióng | Hoạt động |  |
| Xem | Khoảng cách lưới... | Hoạt động |  |
| Xem | Ngăn slide | Hoạt động |  |
| Xem | Ghi chú | Hoạt động |  |
| Xem | Bảng thuộc tính | Hoạt động |  |
| Xem | Thu phóng | Hoạt động |  |
| Xem | 100% | Hoạt động |  |
| Xem | Vừa cửa sổ | Hoạt động |  |
| Xem | Phóng to | Hoạt động |  |
| Xem | Thu nhỏ | Hoạt động |  |
| Xem | Vừa vùng chọn | Hoạt động |  |
| Xem | Màu | Hoạt động |  |
| Xem | Thang độ xám | Hoạt động |  |
| Xem | Đen trắng | Hoạt động |  |
| Xem | Cửa sổ mới | Thử nghiệm | Mở cửa sổ thứ hai chỉ để xem cùng bản trình chiếu, cập nhật theo khi bạn sửa ở cửa sổ chính. |
| Xem | Sắp xếp cửa sổ | Hoạt động |  |
| Xem | Chuyển cửa sổ | Hoạt động |  |
| Xem | Toàn màn hình | Hoạt động |  |
| Xem | Sáng / Tối | Hoạt động |  |
| Xem | Thu gọn ribbon | Hoạt động |  |
| Định dạng hình | Màu nền hình | Hoạt động |  |
| Định dạng hình | Đường viền | Hoạt động |  |
| Định dạng hình | Hiệu ứng hình | Hoạt động |  |
| Định dạng hình | Kiểu nhanh | Hoạt động |  |
| Định dạng hình | Đổi hình | Hoạt động |  |
| Định dạng hình | Kiểu chữ nghệ thuật | Hoạt động |  |
| Định dạng hình | Đặt làm kiểu mặc định | Hoạt động |  |
| Định dạng hình | Bỏ định dạng hình | Hoạt động |  |
| Định dạng hình | Định dạng đối tượng | Hoạt động |  |
| Định dạng ảnh | Hiệu chỉnh | Hoạt động |  |
| Định dạng ảnh | Đổi màu ảnh | Hoạt động |  |
| Định dạng ảnh | Độ trong suốt | Hoạt động |  |
| Định dạng ảnh | Cắt theo tỷ lệ | Hoạt động |  |
| Định dạng ảnh | Cắt theo hình | Hoạt động |  |
| Định dạng ảnh | Đặt lại ảnh | Hoạt động |  |
| Định dạng ảnh | Kích thước gốc | Hoạt động |  |
| Định dạng ảnh | Lưu ảnh thành tệp | Hoạt động |  |
| Định dạng ảnh | Văn bản thay thế | Hoạt động |  |
| Bảng biểu | Kiểu bảng | Hoạt động |  |
| Bảng biểu | Hàng tiêu đề | Hoạt động |  |
| Bảng biểu | Hàng tổng | Hoạt động |  |
| Bảng biểu | Hàng xen kẽ | Hoạt động |  |
| Bảng biểu | Cột đầu | Hoạt động |  |
| Bảng biểu | Cột cuối | Hoạt động |  |
| Bảng biểu | Cột xen kẽ | Hoạt động |  |
| Bảng biểu | Tô nền ô | Hoạt động |  |
| Bảng biểu | Viền ô | Hoạt động |  |
| Bảng biểu | Chèn hàng trên | Hoạt động |  |
| Bảng biểu | Chèn hàng dưới | Hoạt động |  |
| Bảng biểu | Chèn cột trái | Hoạt động |  |
| Bảng biểu | Chèn cột phải | Hoạt động |  |
| Bảng biểu | Xóa hàng | Hoạt động |  |
| Bảng biểu | Xóa cột | Hoạt động |  |
| Bảng biểu | Xóa bảng | Hoạt động |  |
| Bảng biểu | Xóa nội dung ô | Hoạt động |  |
| Bảng biểu | Gộp ô | Hoạt động |  |
| Bảng biểu | Tách ô | Hoạt động |  |
| Bảng biểu | Đều chiều cao hàng | Hoạt động |  |
| Bảng biểu | Đều chiều rộng cột | Hoạt động |  |
| Bảng biểu | Chọn | Hoạt động |  |
| Biểu đồ | Sửa dữ liệu | Hoạt động |  |
| Biểu đồ | Đổi loại | Hoạt động |  |
| Biểu đồ | Đổi màu | Hoạt động |  |
| Biểu đồ | Kiểu biểu đồ | Hoạt động |  |
| Biểu đồ | Thành phần | Hoạt động |  |
| Tiện ích | Quản lý tiện ích | Thử nghiệm | Mở được danh sách (hiện trống); chưa cài được tiện ích. MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài. |
| Tiện ích | Đã cài đặt | Thử nghiệm | Danh sách tiện ích đã cài (hiện trống). MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài. |
| Tiện ích | Tải tiện ích | Chưa làm | MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài. |
| Tiện ích | Bật tiện ích | Chưa làm | MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài. |
| Tiện ích | Tắt tiện ích | Chưa làm | MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài. |
| Tiện ích | Gỡ tiện ích | Chưa làm | MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài. |
| Tiện ích | Cài đặt tiện ích | Chưa làm | MiniOffice chưa có hệ thống plugin và theo chính sách an toàn không tự tải hay chạy mã bên ngoài. |
| Công cụ AI | Tạo bản trình chiếu | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Tạo slide | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Viết lại | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Tóm tắt | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Dịch slide | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Gợi ý bố cục | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Gợi ý hình ảnh | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Tạo ghi chú | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Tạo dàn ý | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Cải thiện thiết kế | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Tạo biểu đồ | Thử nghiệm | AI mặc định tắt. Lệnh này mở bảng Trợ lý AI với nội dung bản trình chiếu; chỉ gửi đi khi bạn đã bật AI trong Cài đặt và nhấn Gửi. |
| Công cụ AI | Cài đặt AI | Hoạt động |  |

