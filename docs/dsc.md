## DSC Analysis — Phân tích nhiệt lượng quét vi sai

Dùng cho file .mdsc/.txt từ định dạng STA được hỗ trợ hoặc Excel .xlsx/.xls. Ưu tiên dữ liệu có thời gian phút, nhiệt độ °C, DSC mW và Segment nếu có.

| Time_min | Temperature | DSC_mW | Segment |
|---:|---:|---:|---:|
| 0 | -10 | 0.12 | 2 |
| 0.5 | -9 | 0.15 | 2 |

### Thao tác

1. Upload file hoặc các file cùng phép thử. Ví dụ **dsc.xlsx** chứa đường thu nhiệt giả lập.
2. Chart Title: để trống cho chuẩn SPEC không tiêu đề hoặc nhập tiêu đề riêng.
3. **Enthalpy (J/g): bắt buộc nhập tay giá trị lớn hơn 0** từ kết quả phân tích thực nghiệm đã xác nhận; với file mẫu có thể nhập 100 để thử UI, không phải kết quả đo thật.
4. Sample Mass (mg): nhập khối lượng thực; 0 đọc từ file STA nếu có. Với Excel/dữ liệu không có khối lượng, mã có mặc định 1 mg; nên nhập chính xác để tránh sai diễn giải. Mẫu giả lập dùng 10 mg.
5. Chọn Label for Phase. Bật Exothermic (Seg 1) cho tỏa nhiệt, Endothermic (Seg 2) cho thu nhiệt; bật ít nhất một loại. Nếu có Segment, kiểm tra phân đoạn theo đúng file nguồn.
6. Exo/Endo Temp Min/Max: 0 để tự động hoặc chọn khoảng chuyển pha; với mẫu chọn Endo -5 đến 15°C.
7. Advanced Settings: Temp Min/Max -999 tự động; Temperature Scale, DSC Scale (mW), nhãn trục, DPI; các tham số Integration, Peak Value, Origin Point, End Point = 0 tự động, giá trị khác 0 ghi đè khi cần.
8. Nhập tên người thực hiện nếu bật hiển thị, chọn Export PowerPoint nếu cần, nhấn Run DSC Plot.

### Kết quả và lưu ý

DSC Charts hiển thị đường cong và thông tin đỉnh nếu xác định được; Download Chart (PNG/ZIP), Download Excel (dữ liệu xử lý — khi chạy nhiều file có thể là file cuối), Download PPTX nếu bật. Kiểm tra dấu và quy ước thu/tỏa nhiệt của máy đo, khoảng tích phân, khối lượng và giá trị Enthalpy trước khi báo cáo. Không dùng dữ liệu mẫu để kết luận tính chất PCM.

Nếu báo thiếu cột, kiểm tra Temperature/DSC_mW (hoặc tên tương đương). Nếu thiếu Time_min, chương trình tạo bước thời gian mặc định 0,3 giây; nên cung cấp thời gian đo thực. Nếu không xác định được đỉnh, kiểm tra phân đoạn, phạm vi nhiệt độ, dữ liệu số và đường cơ sở.
