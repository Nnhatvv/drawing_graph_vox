## Graph Cost — Biểu đồ dòng tiền chiết khấu tích lũy

Tab vẽ hai phương án với 10 giá trị mỗi phương án tương ứng 10 năm, không tự tính chiết khấu hoặc ROI. Chuẩn bị các giá trị đã tính sẵn bằng VNĐ.

### Cách dùng

1. Upload file Excel .xlsx/.xlsm (ví dụ **graph_cost.xlsx**).
2. Chọn Sheet. File mẫu có sheet Cashflow.
3. Nhập vùng dữ liệu phương án 1 (mặc định G86:P86) và phương án 2 (mặc định G62:P62). Mỗi vùng phải đúng 10 ô số trên một hàng.
4. Nhập nhãn hai phương án, chẳng hạn Phương án A và Phương án B, hoặc Default để dùng nhãn mặc định.
5. Chọn VI/EN rồi mở Chart settings để tùy chỉnh.
6. Nhấn Tạo biểu đồ, xem preview và tải PNG.

### Thiết lập hình

- X/Y axis title: Default dùng tên theo ngôn ngữ; nhập tên riêng nếu cần.
- Y-axis scale mode: Auto chọn bước chia theo số khoảng mục tiêu, Manual nhập bước chia VNĐ (ví dụ 50.000.000).
- Đệm trên/dưới: tăng nếu nhãn cột sát mép trục.
- Font Style, Fontweight, cỡ chữ tick/legend/value/title, chiều rộng/cao ảnh, DPI (300 phù hợp báo cáo in thông thường).
- Hiển thị giá trị trên cột: bật/tắt; nhãn tính theo triệu VNĐ chuyển số trên cột sang triệu, không thay đổi dữ liệu gốc hoặc trục VNĐ.
- PNG nền trong suốt: phù hợp chèn slide; bỏ chọn nếu cần nền trắng.

### Kiểm tra dữ liệu

1. Kiểm tra năm 1–10 đúng thứ tự trái sang phải.
2. Giá trị âm vẫn được hiển thị dưới đường 0, kiểm tra cả hai phương án.
3. Không nhập dữ liệu đã chia triệu nếu muốn trục VNĐ đúng.
4. Nếu ô công thức chưa có giá trị cache, mở Excel, tính lại, lưu file rồi tải lên.
5. Nếu báo sai vùng, kiểm tra 10 ô cùng hàng (G86:P86 có đúng 10 cột).
