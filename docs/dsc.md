## DSC Analysis — Phân tích nhiệt lượng quét vi sai

Dùng cho file .mdsc/.txt từ định dạng STA được hỗ trợ hoặc Excel .xlsx/.xls. Ưu tiên dữ liệu có thời gian phút, nhiệt độ °C, DSC mW và Segment nếu có.

| Time_min | Temperature | DSC_mW | Segment |
|---:|---:|---:|---:|
| 0 | -10 | 0.12 | 2 |
| 0.5 | -9 | 0.15 | 2 |

### 1. Chọn segment để vẽ

1. Upload một hoặc nhiều file DSC. Ví dụ **dsc.xlsx** trong bộ mẫu chứa đường thu nhiệt giả lập.
2. Web tự phát hiện Segment và hiển thị số mẫu, phạm vi nhiệt độ từng segment. File STA dùng tiêu đề `//Segment 0:`, `//Segment 1:`...; Excel có thể dùng cột Segment dạng số nguyên không âm. Nếu không có cột Segment, chọn All data.
3. Trong **Segments to plot**, tích một hoặc nhiều segment cần vẽ. Mỗi segment là một đường riêng trên cùng biểu đồ, không nối đường giữa các segment. Khi nhiều file được tải, chỉ các segment chung xuất hiện trong danh sách; mỗi file cho một PNG.
4. Mặc định chọn Segment 2 nếu có (giữ hành vi cũ); nếu không, chọn segment cuối. Không suy diễn mỗi segment luôn là thu/tỏa nhiệt.
5. Khi chỉ cần đường DSC, đặt cả Exothermic peak segment và Endothermic peak segment là Không phân tích đỉnh. Không cần nhập Enthalpy trong trường hợp này.

Ví dụ một phép thử ba giai đoạn có thể có Segment 0 (gia nhiệt ban đầu), Segment 1 (làm lạnh), Segment 2 (gia nhiệt lại). Kiểm tra chương trình thực tế của máy trước khi xác định loại đỉnh; thứ tự segment có thể thay đổi giữa phép thử.

### 2. Phân tích đỉnh chuyển pha (tùy chọn)

- Exothermic peak segment: chọn segment cần phân tích tỏa nhiệt, hoặc Không phân tích đỉnh.
- Endothermic peak segment: chọn segment cần phân tích thu nhiệt, hoặc Không phân tích đỉnh.
- Chỉ có thể phân tích segment đã chọn để vẽ. Khi bỏ chọn một segment, lựa chọn phân tích đỉnh tương ứng được xóa. Mặc định giữ phân tích thu nhiệt Segment 2 (hoặc All data cho file không phân đoạn) như trước; đổi nếu phép thử có cấu hình khác.
- Enthalpy (J/g): bắt buộc nhập tay giá trị lớn hơn 0 khi bật phân tích đỉnh. Dùng kết quả thực nghiệm đã xác nhận; với file mẫu có thể nhập 100 để thử giao diện, không phải kết quả đo thật.
- Sample Mass (mg): nhập khối lượng thực; 0 đọc từ file STA nếu có. Với Excel/dữ liệu không có khối lượng, mã có mặc định 1 mg; nên nhập chính xác để tránh sai diễn giải. Mẫu giả lập dùng 10 mg.
- Label for Phase: nhãn bổ sung cho đường thu nhiệt.
- Exo/Endo Temp Min/Max: cả hai bằng 0 để tự động; nếu nhập tay, Min phải nhỏ hơn Max (có thể nhập 0°C làm một giới hạn). Tự động nhận diện peak thu/tỏa nhiệt, đường cơ sở có độ dốc và vùng tín hiệu ổn định hai phía; không dừng ở đáy peak chỉ vì độ dốc nhỏ. Làm mượt chỉ dùng để dò giới hạn; tích phân vẫn dùng dữ liệu đo theo thời gian.
- Nếu chỉ nhập Enthalpy và để giới hạn tự động, web cảnh báo cần kiểm tra lại, hiển thị khoảng nhiệt độ đề xuất khi vẽ. Enthalpy nhập tay không xác nhận Integration, Peak Value, Origin Point hoặc End Point. Nếu không nhận diện được vùng ổn định hai phía, web yêu cầu nhập tay thay vì dùng toàn bộ segment hoặc một khoảng rất hẹp. Với peak chồng lấn, nền cong hoặc thiếu một phần peak, luôn kiểm tra thủ công.

### 3. Tùy chỉnh và xuất ảnh

1. Chart Title: để trống cho biểu đồ không tiêu đề hoặc nhập tiêu đề riêng.
2. Advanced Settings: Temp Min/Max -999 tự động; Temperature Scale, DSC Scale (mW), nhãn trục, DPI; Integration, Peak Value, Origin Point, End Point = 0 tự động, giá trị khác 0 ghi đè khi cần.
3. Nhập tên người thực hiện nếu bật hiển thị, nhấn Run DSC Plot.
4. DSC Charts hiển thị ảnh xem trước; **Download PNG** tải từng ảnh PNG. Không xuất Excel, PowerPoint hoặc ZIP ở tab này.

### Lưu ý và lỗi thường gặp

Kiểm tra dấu và quy ước thu/tỏa nhiệt của máy đo, khoảng tích phân, khối lượng và giá trị Enthalpy trước khi báo cáo. Không dùng dữ liệu mẫu để kết luận tính chất PCM. Nếu báo thiếu cột, kiểm tra Temperature/DSC_mW (hoặc tên tương đương). Nếu thiếu Time_min, chương trình tạo bước thời gian mặc định 0,3 giây; nên cung cấp thời gian đo thực. Nếu không có segment chung, hãy vẽ từng file. Nếu không xác định được đỉnh, kiểm tra phân đoạn, phạm vi nhiệt độ, dữ liệu số và đường cơ sở.
