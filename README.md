# Office Utility Add-in 2.2.4

Hai tiện ích: kiểm tra hành trình GPS (Excel) và tối ưu trang in cơ bản (Excel, Word).

GPS giữ thuật toán và cấu hình cục bộ. In: khổ A4/A3/Letter/Legal, hướng giấy, lề, tỷ lệ, căn giữa, vùng in Excel và AutoFit bảng Word. Không phân tích ngắt trang thực tế; kiểm tra Ctrl+P trước khi in. ExcelApi 1.9 cho thiết lập in; WordApiDesktop 1.3 cho lề. Không VBA, không gửi tài liệu ra máy chủ.

Cài qua INSTALL_ADDIN.bat; kiểm thử `node tests/regression.js` (mô phỏng, chưa chạy Office thực tế).

Fix Print Layout: phân tích A4 ngang/dọc, xác nhận từng nhóm thay đổi, khôi phục trong phiên. Không chỉnh ô, không tự chọn A3; tỷ lệ chỉ ước tính.

Nếu Office không trả về tỷ lệ in hợp lệ, giữ nguyên tỷ lệ và vẫn phân tích các thiết lập khác.

Excel: so sánh lề hiện tại, 1 cm, 1,27 cm, 1,5 cm và lề thông thường; ưu tiên giữ bố cục tốt. Không tự đề xuất lề mới dưới 1 cm. Kiểm tra giới hạn máy in bằng Ctrl+P.

Khi chưa đặt vùng in, Fix Print Layout cho phép nhập địa chỉ A1 hoặc dùng vùng dữ liệu tự động, phân tích lại trước khi xác nhận.

Ưu tiên ít trang khi tỷ lệ tương đương; tính số cột hiển thị (tối đa 512 cột), cảnh báo ô gộp bị cắt nếu API hỗ trợ.

Ba mục tiêu tối ưu (bảo toàn, cân đối, tiết kiệm); chọn trực tiếp cấu hình lề và xem tỷ lệ/số trang ước tính trước khi xác nhận. Không tự đổi dữ liệu.

Cập nhật: phiên bản trong HTML và version.json phải trùng, tăng query asset mỗi lần phát hành. Add-in kiểm tra bản mới khi mở và mỗi 2 phút khi hiển thị. Bấm Tải bản mới hoặc Tải lại để mở URL mới, không xóa cache Office. Bản trước 2.1.6 cần tải lại/xóa cache một lần để nhận cơ chế này. Không tự tải lại khi thao tác đang chạy.

Fix Print Layout luôn hiển thị lựa chọn vùng in: giữ nguyên (mặc định nếu đã đặt), tự động theo dữ liệu hoặc nhập địa chỉ. Phân tích lại trước khi xác nhận; có thể khôi phục vùng cũ trong phiên.

Giao diện tách riêng: Excel có GPS, Tối ưu trang in, Thiết lập trang in; Word có Thiết lập trang in và AutoFit bảng. Chuyển mục cuộn lên đầu, không đổi thuật toán hoặc cấu hình đã lưu.

Fix Print Layout: nhập Từ ô/Đến ô riêng, tự ghép địa chỉ và hỗ trợ Enter để phân tích; có thể dùng một vùng đang chọn trong Excel. Nếu vùng chọn thay đổi sau phân tích thì yêu cầu phân tích lại.

Smart Fit độc lập (ExcelApi 1.13): AutoFit sau xác nhận, khoảng đệm theo Scale, giữ ô gộp/hàng cột ẩn và định dạng, đo toàn vùng sử dụng trên trục đã chọn, khôi phục kích thước trong phiên. Không tự đổi thiết lập in hoặc Wrap Text. Giới hạn 2.000 hàng, 150 cột, 200.000 ô; Ctrl+P để xác nhận.

Word Fix Print Layout (WordApiDesktop 1.3, WordApi 1.3): phân tích theo section, chọn khổ A4 hoặc giữ, hướng tự động dựa trên chiều rộng bảng, chọn lề, cảnh báo bảng vượt vùng soạn thảo, khoảng cách đoạn lớn, section chẵn/lẻ; chọn lặp dòng đầu từng bảng. Xác nhận từng nhóm và khôi phục thiết lập trong phiên. Không tự đổi chiều rộng bảng, khoảng cách đoạn, ngắt trang hay số trang; section phức tạp được giữ nguyên. Print Health Score tạm hoãn.

Excel Fix Print Layout: tùy chọn thu gọn hàng để dồn 2 trang về 1 khi phần tràn ước tính không quá 20%; giữ Scale, không đổi font, đo AutoFit sau xác nhận, giảm tối đa 15% và thêm đệm. Bảo vệ 5 hàng đầu/cuối, hàng ẩn/gộp, tiêu đề/tổng/ký tên theo nhận diện, dữ liệu ngoài vùng; bỏ qua sheet có hình, ngắt trang thủ công hoặc tiêu đề lặp. Không đủ điều kiện thì giữ nguyên chiều cao; khôi phục trong phiên. Ctrl+P để xác nhận thực tế.

Dồn trang Excel: luôn nêu lý do nếu không đủ điều kiện; hỗ trợ số hàng cuối thực tế trên trang 2 theo Ctrl+P khi giữ nguyên thiết lập in. Vẫn giữ AutoFit, giới hạn 15%, bảo vệ hàng và rollback nếu không đủ.

Dồn trang: kiểm tra từng ô có nội dung/công thức nếu hướng chữ toàn hàng không đồng nhất; không loại dữ liệu chỉ vì chữ đậm; thống kê lý do bỏ qua hàng. Tự động giữ lề hiện tại nếu không giảm Scale, không tăng trang và tăng chiều cao hữu dụng. Giữ giới hạn 15%, AutoFit và khôi phục.

Dồn trang 2.2.4: bảo vệ hàng không có đường viền bảng, hàng có chữ đậm trong vùng in, hàng ẩn/gộp/chữ xoay; bỏ giới hạn cứng 15% và bảo vệ 5 hàng đầu/cuối. AutoFit đo toàn vùng sử dụng ngang, kể cả dữ liệu/công thức ngoài vùng in; phân bổ mức giảm vừa đủ theo khoảng trống thực tế, có đệm và khôi phục nếu không đạt. Các giới hạn vùng và kiểm tra Ctrl+P vẫn giữ.
