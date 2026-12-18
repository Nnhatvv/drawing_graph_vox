## Energy — Điện năng tiêu thụ

### Daily Energy Consumption (không ghi Google Drive)

Chọn đúng một file .xlsx, .xls hoặc .csv có chỉ số điện năng tích lũy (kWh). Không dùng cột công suất tức thời kW làm EPI.

| Data Source | Cột thời gian | Cột điện năng |
|---|---|---|
| ERA | Datetime | energy_kwh |
| VEEVOX | Time | Điện Năng Tiêu Thụ(EPI) |
| VOX Cool | Datetime hoặc Time | Total Import CT |
| Custom | Nhập tên cột đúng | Nhập tên cột đúng |

Auto nhận diện khi chỉ có một bộ cột khớp; nếu trùng nhiều nguồn, chọn nguồn hoặc Custom. Excel có nhiều sheet phù hợp thì nhập tên sheet; Custom mặc định đọc sheet đầu tiên; CSV không có sheet.

1. Upload **energy_vox_cool.csv** và chọn Daily Energy Consumption.
2. Data Source = VOX Cool hoặc Auto. Sai lệch mốc 00:00 mặc định 5 phút (0 yêu cầu đúng mốc; tối đa 60).
3. Start và tải Excel.
4. Kiểm tra ba sheet: Raw Data là dữ liệu gốc; DailyEnergy có ngày, mốc EPI, Energy (kWh) và Status; DataQuality ghi mẫu bất thường.

### Nguyên tắc tính

Điện năng ngày = EPI tại 00:00 ngày tiếp theo − EPI tại 00:00 ngày hiện tại.

| Datetime | Total Import CT (kWh) |
|---|---:|
| 2026-01-01 00:00 | 1000 |
| 2026-01-02 00:00 | 1082 |
| 2026-01-03 00:00 | 1155 |

Kết quả ngày 01/01: 82 kWh; ngày 02/01: 73 kWh; ngày 03/01 chưa đủ mốc cuối nên không có điện năng xác định. Khi không có mẫu đúng 00:00, dùng mẫu thực gần nhất trong dung sai, không nội suy.

| Status | Ý nghĩa |
|---|---|
| OK | Hai mẫu đúng 00:00 |
| Approximate | Ít nhất một mốc lấy mẫu gần 00:00 |
| Missing data | Thiếu mốc đầu hoặc cuối |
| Probable reset | Có khả năng công tơ reset; không tự ước tính trong cấu hình hiện tại |
| Unconfirmed anomaly | Bất thường chưa xác nhận, cần kiểm tra dữ liệu |
| EPI decrease | Giá trị cuối thấp hơn đầu |
| Temporary or invalid sample | Có mẫu lỗi được đánh dấu hoặc loại bỏ |

Không coi ô điện năng trống là 0. Kiểm tra DataQuality trước khi tổng hợp tháng.

### Customer Report (có tác động Google Drive)

Chế độ báo cáo khách hàng hiện có luồng cập nhật báo cáo sáu khung giờ: 09:30–11:30, 11:30–17:00, 17:00–20:00, 20:00–22:00, 22:00–04:00, 04:00–09:30. Chọn đúng khách hàng và dữ liệu thật, xác minh quyền kết nối Drive và file đích trước khi Start. Không sử dụng bộ dữ liệu mẫu cho Customer Report.

### Lỗi thường gặp

- Thiếu EPI hoặc sai nguồn: kiểm tra đúng tên/đơn vị cột, chọn Custom nếu cần.
- Không nhận diện sheet: nhập tên sheet chính xác.
- Timestamp trùng nhưng EPI khác nhau: rà soát dữ liệu gốc, không xóa tùy tiện.
- Missing data: bổ sung dữ liệu mốc 00:00 kế tiếp; chỉ tăng dung sai khi phù hợp chu kỳ lấy mẫu.
