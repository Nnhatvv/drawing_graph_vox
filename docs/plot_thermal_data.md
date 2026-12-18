## Plot Thermal Data — Vẽ biểu đồ nhiệt độ và công suất

### 1. Chuẩn bị dữ liệu

Ưu tiên Excel .xlsx với cột thời gian (datetime, Time, Timestamp, Thời gian) và các cột số. Tab cũng nhận .xls, .csv, .txt, .mdsc ở bộ chọn file, nhưng bộ đọc tùy chế độ; không phải mọi file CSV/TXT đều tương thích. Với DSC, dùng tab DSC Analysis riêng.

| datetime | sensor1 | sensor2 | Active Import Power |
|---|---:|---:|---:|
| 2026-01-01 08:00:00 | -10.2 | -9.5 | 2.4 |
| 2026-01-01 08:05:00 | -12.0 | -11.1 | 2.5 |
| 2026-01-01 08:10:00 | -13.1 | -12.2 | 0.5 |

Nhiệt độ tính bằng °C; công suất phải là kW khi dùng chế độ Power. File mẫu **thermal.xlsx** có cột thời gian, cảm biến, công suất và Mode. Không trộn công suất tức thời với điện năng tích lũy kWh.

### 2. Chọn chế độ xử lý

| Chế độ | Ý nghĩa |
|---|---|
| Laboratory | Dữ liệu thí nghiệm/logger; tập trung đường nhiệt độ; không tính thời gian OFF |
| VOX Cool | Có bước tải và ghép dữ liệu Blynk; cần cấu hình kết nối hợp lệ |
| VEEVOX | Dữ liệu nền tảng VEEVOX; có đường xử lý CSV riêng |
| IoT | So sánh hai cảm biến, sai lệch signed/absolute |
| Power | Vẽ nhiệt độ và công suất thành hai đồ thị chung trục thời gian; cần cả hai loại dữ liệu |
| AI | Xử lý theo chế độ AI; sử dụng dữ liệu có Mode khi vẽ theo phân đoạn AI |

### 3. Thao tác vẽ

1. Upload file; chọn Laboratory hoặc Power cho thermal.xlsx.
2. Row start discharging: 0 dùng toàn bộ file với tiêu đề Charging; 1 dùng toàn bộ file với tiêu đề Discharging. Giá trị lớn hơn 1 hiện chỉ giữ phần đầu trước vị trí đó; dùng tab T-history nếu cần ghép sạc/xả.
3. X-axis time format: Minutes/Hours là thời gian tương đối từ đầu dữ liệu; Datetime hiển thị thời điểm thực.
4. Mean time (Minutes): 5 lấy trung bình từng khoảng 5 phút; 0 giữ mẫu gốc. Trung bình có thể làm giảm đỉnh ngắn.
5. Temp Min/Max Limit: -999 tự động; Temperature Scale đặt bước chia nhiệt độ.
6. Nhập tiêu đề, tên người thực hiện hoặc bỏ chọn Hiển thị người thực hiện.
7. Chọn chế độ vẽ: Vẽ cả file, Vẽ Theo ngày, Vẽ cả hai, Vẽ theo số giờ đầu (nhập số giờ muốn cắt), AI (phân đoạn theo Mode), SPEC (chế độ cũ; ưu tiên tab T-history).
8. Kiểm tra Sensor labels và các tùy chọn, nhấn Run.

### 4. Nhãn và tùy chỉnh

Sensor labels (JSON) dùng tên cột gốc làm khóa, giá trị làm tên trên biểu đồ:

```json
{
  "sensor1": "Nhiệt độ pin lạnh",
  "sensor2": "Nhiệt độ giữa kho"
}
```

Sensor labels 2 (JSON) dành cho công suất, trạng thái thiết bị hoặc cột trục phụ. Dùng dấu nháy kép, không có dấu phẩy thừa. Tự động nhận diện cột sẽ bổ sung các tên nhiệt độ/công suất phổ biến; nếu muốn kiểm soát cột bằng JSON, bỏ chọn tự động nhận diện.

Advanced Settings: tên trục, kích thước chữ, độ dày/kiểu đường, marker, font, VI/EN, DPI, vị trí chú thích. Giới hạn trục Y phải: Auto hoặc Manual (Min nhỏ hơn Max). Lấp ô dữ liệu trống dùng giá trị trước đó, có thể che khuất khoảng mất dữ liệu; tắt nếu cần kiểm tra chất lượng.

IoT Mode Settings: nhập tên hai cột ở Comparing sensor 1/2; chọn signed (sai lệch có dấu) hoặc absolute (trị tuyệt đối), giới hạn sai lệch và tùy chọn Fill between.

### 5. Thời gian OFF và vượt ngưỡng

- Power: OFF khi công suất dưới 1 kW theo logic hiện tại (với thermal.xlsx, đặt OFF time value = 10 phút để thử); chỉ phù hợp nếu ngưỡng đó phản ánh đúng trạng thái máy.
- Laboratory không tính OFF; Laboratory và Power không tính thời gian nhiệt độ trên ngưỡng. AI không chạy logic OFF/vượt ngưỡng thông thường.
- Với chế độ được hỗ trợ, OFF time value là thời lượng tối thiểu của khoảng OFF (phút) trong chế độ Power; Above Temperature Reference đặt nhiệt độ tham chiếu, Above Temp. min duration time đặt thời lượng tối thiểu. Kiểm tra trạng thái và khoảng cách mẫu trước khi kết luận.

### 6. Kết quả và xử lý lỗi

- Charts: xem ảnh; Download Charts: PNG cho một biểu đồ, ZIP cho nhiều biểu đồ.
- Export PowerPoint: bật trước khi Run để xuất PPTX; Download Excel tải dữ liệu đầu ra khi có file; riêng VOX Cool có thể có Blynk CSV.
- Không tìm thấy cột: kiểm tra tiêu đề thời gian, tên cảm biến, giá trị số, JSON và chế độ.
- Power thiếu dữ liệu: cần ít nhất một cột nhiệt độ và một cột công suất được nhận diện.
- Lỗi tên người thực hiện: sửa tên mặc định hoặc tắt hiển thị.
