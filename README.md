# Office Utility Add-in 2.2.17

Hai tiện ích: kiểm tra hành trình GPS (Excel) và tối ưu trang in cơ bản (Excel, Word).

GPS giữ thuật toán và cấu hình cục bộ. In: khổ A4/A3/Letter/Legal, hướng giấy, lề, tỷ lệ, căn giữa, vùng in Excel và AutoFit bảng Word. Không phân tích ngắt trang thực tế; kiểm tra Ctrl+P trước khi in. ExcelApi 1.9 cho thiết lập in; WordApiDesktop 1.3 cho lề. Không VBA, không gửi tài liệu ra máy chủ.

Cài qua INSTALL_ADDIN.bat; kiểm thử `node tests/regression.js` (mô phỏng, chưa chạy Office thực tế).

Thiết lập trang in Excel: nhập vùng từ A1 đến ô cuối, chọn hướng giấy và chế độ co giãn. Nhập hàng tiêu đề lặp ngay dưới vùng in. Chọn lề Tùy chỉnh để nhập kích thước từng cạnh.

Cập nhật: phiên bản trong HTML và version.json phải trùng, tăng query asset mỗi lần phát hành. Add-in kiểm tra bản mới khi mở và mỗi 2 phút khi hiển thị. Bấm Tải bản mới hoặc Tải lại để mở URL mới, không xóa cache Office. Bản trước 2.1.6 cần tải lại/xóa cache một lần để nhận cơ chế này. Không tự tải lại khi thao tác đang chạy.


Giao diện tách riêng: Excel có GPS, Smart Fit, Thiết lập trang in; Word có Thiết lập trang in và AutoFit bảng. Chuyển mục cuộn lên đầu, không đổi thuật toán hoặc cấu hình đã lưu.


Smart Fit độc lập (ExcelApi 1.13): AutoFit sau xác nhận, khoảng đệm theo Scale, giữ ô gộp/hàng cột ẩn và định dạng, đo toàn vùng sử dụng trên trục đã chọn, khôi phục kích thước trong phiên. Không tự đổi thiết lập in hoặc Wrap Text. Giới hạn 2.000 hàng, 150 cột, 200.000 ô; Ctrl+P để xác nhận.

Word Fix Print Layout (WordApiDesktop 1.3, WordApi 1.3): phân tích theo section, chọn khổ A4 hoặc giữ, hướng tự động dựa trên chiều rộng bảng, chọn lề, cảnh báo bảng vượt vùng soạn thảo, khoảng cách đoạn lớn, section chẵn/lẻ; chọn lặp dòng đầu từng bảng. Xác nhận từng nhóm và khôi phục thiết lập trong phiên. Không tự đổi chiều rộng bảng, khoảng cách đoạn, ngắt trang hay số trang; section phức tạp được giữ nguyên. Print Health Score tạm hoãn.

### Quy tắc Smart Fit khi chọn Cân đối để in

1. **Đo cột theo nội dung.** Excel đo từng đoạn có dữ liệu ngoài ô gộp ngang. Lấy chiều rộng lớn nhất đo được trên cả phần có dữ liệu của cột, kể cả ngoài vùng in, vì chỉnh cột sẽ ảnh hưởng toàn sheet.
2. **Giữ khoảng đệm tối thiểu.** Cột thu gọn theo AutoFit cộng số lớn hơn giữa 2 pt và 3% chiều rộng đo được, làm tròn lên nửa pt. Khoảng đệm có thể cao hơn nếu giấy còn chỗ. Cột được bảo vệ có thể cần giữ chiều rộng cũ.
3. **Tìm tỷ lệ ngang nguyên cao nhất** theo chiều rộng khổ giấy trừ lề, tới 100% trong mục tiêu co vừa trang. Tính cả những cột giữ nguyên. Nếu nhiều bộ chiều rộng cho cùng tỷ lệ, dùng phần giấy còn dư để giữ thêm khoảng đệm, tối đa theo mức đệm của chế độ cân đối.
4. **Giữ các cột đang có nguy cơ nới quá mức.** Nếu mở rộng mọi cột theo số đo sẽ làm bảng rộng hơn cả vùng giấy lẫn bố cục hiện tại, giữ chiều rộng cũ cho các cột cần nới ở mức tối thiểu, rồi cân đối các cột còn lại. Kiểm tra các ô dài trong Ctrl+P vì phần nội dung vốn chưa vừa cột có thể vẫn cần xử lý.
5. **Ưu tiên xuống dòng có sẵn.** Một cột đã bật Wrap Text có thể giữ chiều rộng cũ khi tất cả các hàng dữ liệu liên quan đều có thể căn lại. Ở chế độ cân đối, hàng đủ điều kiện chỉ tăng chiều cao nếu nội dung cần thêm chỗ. Bỏ qua hàng ẩn, hàng có ô gộp, cột ẩn và cột có ô gộp chỉ trong một cột.
6. **Kiểm tra sau khi áp dụng.** Hiển thị kích thước thay đổi và tỷ lệ co vừa trang ước tính trước/sau. Smart Fit để Excel giữ các thiết lập in đang có. Tỷ lệ trên Ctrl+P còn phụ thuộc chiều dọc, ngắt trang, nội dung ô gộp và thiết lập máy in. Có thể khôi phục các kích thước đã đổi trong phiên.
