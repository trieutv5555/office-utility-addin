# Office Utility Add-in 2.3.2

Tiện ích tiếng Việt cho Microsoft Excel và Word. Không VBA, không gửi nội dung tài liệu hay tọa độ GPS ra máy chủ.

- **Excel:** Kiểm tra hành trình GPS; Thiết lập trang in.
- **Word:** Tối ưu trang in; Thiết lập trang in; AutoFit bảng.

## Thiết lập trang in

Chọn khổ A4/A3/Letter/Legal, hướng giấy, lề và (Excel) tỷ lệ co giãn, căn giữa, vùng in, hàng tiêu đề lặp. Nhập vùng in bằng hai địa chỉ ô hoặc dùng vùng đang chọn. Chọn lề Tùy chỉnh để nhập từng cạnh. Để trống hàng tiêu đề để giữ thiết lập hiện tại.

Word Fix Print Layout phân tích từng section, cảnh báo bảng vượt khổ, đề xuất khổ/hướng/lề và lặp dòng đầu bảng. Xác nhận từng nhóm thay đổi, có khôi phục trong phiên. AutoFit bảng Word là tiện ích riêng. Không tự phân tích ngắt trang thực tế; kiểm tra Ctrl+P trước khi in.

Yêu cầu ExcelApi 1.9 cho thiết lập in; WordApiDesktop 1.3 cho lề và WordApi 1.3 cho AutoFit bảng. Một số chế độ AutoFit cần WordApiDesktop 1.4.

## GPS

Giữ nguyên thuật toán nhận diện chuyến và cấu hình lưu cục bộ.

## Cài đặt và cập nhật

Cài qua INSTALL_ADDIN.bat. Kiểm thử: `node tests/regression.js` (mô phỏng, chưa thay thế kiểm thử trên Office thực tế).

Phiên bản trong HTML, version.json và query asset phải đồng nhất. Add-in kiểm tra bản mới khi mở và mỗi 2 phút khi hiển thị. Bấm Tải bản mới hoặc Tải lại để cập nhật; không tự tải lại khi thao tác đang chạy.

Từ 2.2.18, đã gỡ Smart Fit Excel khỏi giao diện và mã nguồn. Không tự điều chỉnh kích thước hàng/cột; thao tác định dạng trước đó trong workbook không bị hoàn tác khi cập nhật.

2.2.19: Excel đọc thiết lập khi mở mục in; thêm số trang ngang/dọc tùy chỉnh, A5, xóa vùng in, lặp/xóa hàng và cột tiêu đề, đường lưới, đen trắng, tiêu đề hàng/cột, thứ tự in. Xác nhận, kiểm tra trạng thái cũ và đọc lại sau áp dụng; khôi phục trong phiên. Lệnh xóa vùng/tiêu đề bằng chuỗi rỗng cần xác minh trên Office thực tế. Không đổi GPS, Word Fix Print Layout hoặc AutoFit bảng Word.

2.2.20: Thiết lập in Excel áp dụng sheet hiện tại, sheet chọn hoặc tất cả sheet không ẩn (tối đa 100). Giữ vùng in và tiêu đề riêng mặc định; vùng có dữ liệu tính riêng từng sheet, vùng thủ công dùng chung địa chỉ khi xác nhận. Tùy chọn nâng cao chỉ sao chép hàng loạt nếu bật. Xác minh từng sheet, thử hoàn tác nếu lỗi, khôi phục lần áp dụng trong phiên. Giao diện gọn, nhóm tiêu đề/nâng cao thu gọn, thanh áp dụng cố định. Lưu cấu hình cá nhân chưa triển khai.

2.3.0: cấu hình in cá nhân (tối đa 10 mỗi host, localStorage, không lưu vùng in/nội dung); sao chép cấu hình sheet nguồn; Excel đầu/chân trang mặc định theo 6 vị trí và mã &P/&N, giữ kiểu trang đầu/chẵn/lẻ và ảnh; Word đọc từng section, A5, khoảng cách đầu/chân trang, xác minh/khôi phục thiết lập trong phiên. AutoFit Word vẫn độc lập, không ghép vào thao tác có khôi phục. Chưa sửa nội dung đầu/chân trang Word hoặc đánh số trang Word. Ctrl+P xác nhận thực tế.

2.3.1: tăng cỡ chữ báo cáo GPS từ 10 lên 11 pt, giữ Times New Roman và thuật toán.

2.3.2: tên sheet báo cáo GPS là Tách Chuyến; chuẩn hóa tên báo cáo hiện có khi xác nhận cập nhật. Không đổi thuật toán.
