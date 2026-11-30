# Office Utility Add-in 2.2.9

Hai tiện ích: kiểm tra hành trình GPS (Excel) và tối ưu trang in cơ bản (Excel, Word).

GPS giữ thuật toán và cấu hình cục bộ. In: khổ A4/A3/Letter/Legal, hướng giấy, lề, tỷ lệ, căn giữa, vùng in Excel và AutoFit bảng Word. Không phân tích ngắt trang thực tế; kiểm tra Ctrl+P trước khi in. ExcelApi 1.9 cho thiết lập in; WordApiDesktop 1.3 cho lề. Không VBA, không gửi tài liệu ra máy chủ.

Cài qua INSTALL_ADDIN.bat; kiểm thử `node tests/regression.js` (mô phỏng, chưa chạy Office thực tế).

Tối ưu trang in Excel: nhập Từ ô và Đến ô rồi bấm Tối ưu. Nếu để trống, dùng vùng in hiện tại hoặc vùng dữ liệu. Thiết lập trang in là nơi chỉnh tay và đặt hàng tiêu đề lặp (ví dụ `4` hoặc `4:5`).

Nếu Office không trả về tỷ lệ in hợp lệ, giữ nguyên tỷ lệ và vẫn phân tích các thiết lập khác.



Ưu tiên ít trang khi tỷ lệ tương đương; tính số cột hiển thị (tối đa 512 cột), cảnh báo ô gộp bị cắt nếu API hỗ trợ.


Cập nhật: phiên bản trong HTML và version.json phải trùng, tăng query asset mỗi lần phát hành. Add-in kiểm tra bản mới khi mở và mỗi 2 phút khi hiển thị. Bấm Tải bản mới hoặc Tải lại để mở URL mới, không xóa cache Office. Bản trước 2.1.6 cần tải lại/xóa cache một lần để nhận cơ chế này. Không tự tải lại khi thao tác đang chạy.


Giao diện tách riêng: Excel có GPS, Tối ưu trang in, Thiết lập trang in; Word có Thiết lập trang in và AutoFit bảng. Chuyển mục cuộn lên đầu, không đổi thuật toán hoặc cấu hình đã lưu.


Smart Fit độc lập (ExcelApi 1.13): AutoFit sau xác nhận, khoảng đệm theo Scale, giữ ô gộp/hàng cột ẩn và định dạng, đo toàn vùng sử dụng trên trục đã chọn, khôi phục kích thước trong phiên. Không tự đổi thiết lập in hoặc Wrap Text. Giới hạn 2.000 hàng, 150 cột, 200.000 ô; Ctrl+P để xác nhận.

Word Fix Print Layout (WordApiDesktop 1.3, WordApi 1.3): phân tích theo section, chọn khổ A4 hoặc giữ, hướng tự động dựa trên chiều rộng bảng, chọn lề, cảnh báo bảng vượt vùng soạn thảo, khoảng cách đoạn lớn, section chẵn/lẻ; chọn lặp dòng đầu từng bảng. Xác nhận từng nhóm và khôi phục thiết lập trong phiên. Không tự đổi chiều rộng bảng, khoảng cách đoạn, ngắt trang hay số trang; section phức tạp được giữ nguyên. Print Health Score tạm hoãn.

Khi vùng in dự kiến chỉ tràn nhẹ sang trang 2, Tối ưu tự đo AutoFit các dòng dữ liệu có viền và thu vừa đủ. Mức đệm là số lớn hơn giữa 1,5 pt và 5% chiều cao AutoFit. Nếu thiếu khoảng trống, khôi phục chiều cao. Dùng Ctrl+P để kiểm tra kết quả thực tế.
