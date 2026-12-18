## T-history — Ghép Charging và Discharging

Dùng khi hai giai đoạn thí nghiệm nằm ở hai file riêng và cần biểu đồ liên tục theo thời gian tương đối. Hỗ trợ .xlsx, .xls, .xlsm, .csv phù hợp với bộ đọc logger.

### Thao tác

1. Tải **spec_charging.xlsx** vào Charging file và **spec_discharging.xlsx** vào Discharging file.
2. Kiểm tra hai biểu đồ preview. Mỗi file cần ít nhất hai mẫu thời gian hợp lệ.
3. Chọn Common sensors; chỉ cảm biến có cùng tên cột trong hai file và có dữ liệu hợp lệ mới được nối. Xem danh sách không khớp nếu thiếu.
4. Kéo Charging end và Discharging end. Điểm cắt tính bằng **phút từ đầu mỗi file**; vùng đỏ bị loại, giữ cả mẫu đúng tại điểm cắt nếu có. Mỗi giai đoạn phải còn ít nhất hai mẫu.
5. Sensor labels (JSON): đổi tên hiển thị, không đổi tên cột Excel.
6. Mean time mặc định 5 phút, 0 giữ dữ liệu gốc. Mỗi giai đoạn được lấy trung bình độc lập, không trộn qua điểm nối.
7. Temperature scale đặt bước chia nhiệt độ; X-axis time format Minutes hoặc Hours áp dụng cả hai preview và biểu đồ cuối. Đơn vị slider luôn là phút.
8. Hide connecting line between charging and discharging: chỉ ngắt đường nối trên hình, không xóa mẫu hay tạo thêm khoảng trống trong Excel.
9. Nhấn Run T-history, tải Download PNG và Download joined Excel.

### Hiểu kết quả nối

Ví dụ Charging 08:00–08:30, Discharging hôm sau 10:00–10:30, mẫu mỗi 5 phút. Nếu giữ 20 phút sạc và 25 phút xả, sạc kết thúc 08:20; mẫu xả đầu tiên được tịnh tiến đến 08:25. Khoảng thời gian tương đối bên trong mỗi giai đoạn được bảo toàn. File nối giữ cột datetime và cảm biến đã chọn; không phải nhật ký thời gian gốc.

### Lỗi thường gặp

- Không có cảm biến chung: chuẩn hóa tên cột ở hai file; nhãn hiển thị JSON không thay thế việc thống nhất tên cột gốc.
- Slider quá ngắn: kéo để giữ ít nhất hai mẫu mỗi giai đoạn.
- Sửa cắt/nhãn/tham số sau khi chạy: kết quả cũ bị xóa để tránh nhầm; nhấn Run T-history lại.
- Đường nối nhảy nhiệt độ: kiểm tra hai điểm cuối/đầu và bật Hide connecting line nếu muốn tách thể hiện hai giai đoạn.
