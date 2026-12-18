## Analyst — Phân tích, kiểm tra và xử lý dữ liệu

Tab nhận Excel .xlsx, .xls logger và CSV tùy chế độ. Một số chế độ đọc Excel trực tiếp, nên ưu tiên .xlsx. Chọn dữ liệu, chọn Chế độ xử lý dữ liệu, thiết lập tham số tương ứng, nhấn Start, xem kết quả và tải Excel nếu chế độ có xuất file.

### Các chế độ

| Chế độ | Cách dùng và đầu ra |
|---|---|
| Time over | Excel có Time và Nhiệt độ kho đông(temperature_chn1); tính thời gian trên -18°C và nhiệt độ trung bình ngày, sheet cal_temp |
| Door | Excel có Time và Cửa kho đông(magnet_chn2), giá trị opened/closed; tính số lần mở và thời gian mở cửa, sheet cal_door |
| Merge Data | Nhiều file cùng thời gian; file đầu làm chuẩn, ghép các cột theo thời điểm gần nhau trong Merge time (Seconds) |
| Join Data | Nối nhiều file theo thời gian từ cũ đến mới và giữ cấu trúc cột file chuẩn |
| Cut Data | Cắt file đầu tiên theo hai mốc bắt đầu/kết thúc (bao gồm hai đầu nếu có mẫu) |
| Split By Mode | Chia file đầu theo các đoạn Mode liên tiếp thành nhiều sheet; cần cột Mode |
| Phase Transition Time | Tính thời lượng nhiệt độ trong khoảng Low/High Trans. Temp. cho sensor1–8; kết quả hiển thị trên web, không xuất Excel |
| Check Time | Kiểm tra khoảng mất mẫu, mẫu trùng và thời gian quay ngược |
| Delete 0 | Xử lý các dòng temp1–4 đồng thời bằng 0 và đánh dấu theo logic hiện tại; kiểm tra file đầu ra trước khi dùng |
| SPEC Join | Nối file theo thứ tự thời gian bắt đầu, dịch file sau nối tiếp cuối file trước, giữ khoảng cách mẫu nội bộ; không giữ thời điểm tuyệt đối của file sau |

### Ví dụ thực hành

- Dùng thermal.xlsx cho Cut Data (01/01/2026 08:05 đến 08:25), Split By Mode hoặc Check Time.
- Dùng analyst_coldroom.xlsx cho Time over và Door.
- Dùng spec_charging.xlsx và spec_discharging.xlsx cho Join Data hoặc SPEC Join. Join Data giữ dòng thời gian thực, SPEC Join dịch thời gian nối tiếp.
- Merge Data: đặt dung sai 300 giây nếu hai logger lệch không quá 5 phút; giảm dung sai nếu chu kỳ nhỏ để tránh ghép nhầm.

### Check Time

Chọn A-Z khi dữ liệu gốc tăng dần, Z-A khi file ghi từ mới đến cũ. Time diff (min) for Check Time đặt khoảng kiểm tra. Màu đỏ: thiếu trên một ngày; cam: thiếu timestamp; vàng: trùng timestamp; tím: thời gian quay ngược/reset logger. Kiểm tra dòng trước và sau vùng đánh dấu.

### Phase Transition Time

Nhập Low Trans. Temp. và High Trans. Temp. theo vật liệu PCM. Các thông số Char./Dischar. Trans. Time 1/2 là thời gian tham chiếu (phút, nhập số khác 0; dùng cho sensor2/7 và sensor3/8) để so sánh; không phải ngưỡng nhiệt độ. Fill in the data if any rows are missing lấp ô trống bằng giá trị trước đó (không tạo thêm timestamp), vì vậy ghi nhận khi dùng kết quả trong báo cáo.

### Xử lý sự cố

Nếu thiếu cột, kiểm tra tên và kiểu dữ liệu của chế độ chọn. Nếu Merge cho nhiều ô trống, kiểm tra hai file có khoảng thời gian giao nhau và dung sai. Nếu kết quả Cut rỗng, xem múi giờ và khoảng thời gian file. Time over dùng ngưỡng -18°C cố định trong mã hiện tại; Low/High Trans. Temp. chỉ phục vụ Phase Transition Time.
