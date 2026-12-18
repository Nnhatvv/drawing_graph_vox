"""In-app Vietnamese user guide and downloadable synthetic examples."""
import csv
import io
import math
import tempfile
from datetime import datetime, timedelta
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

import gradio as gr
from openpyxl import Workbook

DOCS = Path(__file__).resolve().parent / "docs"
GUIDES = (
    ("Tổng quan", "overview.md"),
    ("Plot Thermal Data", "plot_thermal_data.md"),
    ("🌡️ T-history", "spec.md"),
    ("Analyst", "analyst.md"),
    ("Energy", "energy.md"),
    ("Graph Cost", "graph_cost.md"),
    ("DSC Analysis", "dsc.md"),
)
QUICK_GUIDES = {
    "plot": "1. Upload Excel có thời gian và cảm biến.\n2. Chọn chế độ, đơn vị X và Mean time.\n3. Kiểm tra nhãn JSON, tên người thực hiện và nhấn Run.\n4. Tải PNG/ZIP hoặc Excel; bật Export PowerPoint trước khi chạy nếu cần PPTX.",
    "spec": "1. Tải hai file Charging/Discharging.\n2. Chọn cảm biến chung và kéo điểm kết thúc từng giai đoạn (phút).\n3. Vùng đỏ bị loại bỏ; mỗi giai đoạn cần ít nhất hai mẫu.\n4. Nhấn Run T-history, tải PNG và Excel nối.",
    "dsc": "1. Upload file DSC/STA hoặc Excel.\n2. Chọn các segment cần vẽ. Nhập Enthalpy (J/g) lớn hơn 0 nếu phân tích đỉnh, và khối lượng mẫu thực.\n3. Chọn segment Exo/Endo nếu cần phân tích đỉnh, rồi nhấn Run DSC Plot.\n4. Nếu để cả Temp Min/Max bằng 0, kiểm tra cảnh báo và khoảng tự động trước khi tải PNG; Enthalpy nhập tay không xác nhận các thông số peak.",
}


def build_quick_help(key):
    """Render tips without changing inputs/outputs or computation callbacks."""
    with gr.Accordion("ℹ️ Hướng dẫn nhanh", open=False):
        gr.Markdown(QUICK_GUIDES[key] + "\n\nXem chi tiết và tải dữ liệu mẫu tại tab **📖 Help**.")


def _workbook_bytes(headers, rows, sheet="Data"):
    wb = Workbook()
    try:
        ws = wb.active
        ws.title = sheet
        ws.append(headers)
        for row in rows:
            ws.append(row)
        buffer = io.BytesIO()
        wb.save(buffer)
        return buffer.getvalue()
    finally:
        wb.close()


def _cashflow_bytes():
    wb = Workbook()
    try:
        ws = wb.active
        ws.title = "Cashflow"
        for i in range(10):
            ws.cell(86, 7 + i, -150_000_000 + i * 40_000_000)
            ws.cell(62, 7 + i, -100_000_000 + i * 29_000_000)
        buffer = io.BytesIO()
        wb.save(buffer)
        return buffer.getvalue()
    finally:
        wb.close()


def create_example_zip():
    """Generate a small ZIP per request, without real customer data or server credentials."""
    folder = Path(tempfile.mkdtemp(prefix="drawing_help_"))
    path = folder / "drawing_graph_vox_examples.zip"
    start = datetime(2026, 1, 1, 8)
    times = [start + timedelta(minutes=5 * i) for i in range(7)]
    energy = io.StringIO()
    writer = csv.writer(energy, lineterminator="\n")
    writer.writerow(["Datetime", "Total Import CT"])
    writer.writerows([
        ("2026-01-01 00:00:00", 1000),
        ("2026-01-01 12:00:00", 1041),
        ("2026-01-02 00:00:00", 1082),
        ("2026-01-02 12:00:00", 1118),
        ("2026-01-03 00:00:00", 1155),
    ])
    with ZipFile(path, "w", compression=ZIP_DEFLATED) as archive:
        archive.writestr("thermal.xlsx", _workbook_bytes(
            ["datetime", "sensor1", "sensor2", "Active Import Power", "Mode"],
            [(t, -10-i, -9-i, 2.4 if i < 3 else 0.5, 1 if i < 3 else 2)
             for i, t in enumerate(times)]))
        archive.writestr("spec_charging.xlsx", _workbook_bytes(
            ["datetime", "sensor1", "sensor2"],
            [(t, 2-i*3, 3-i*2) for i, t in enumerate(times)]))
        archive.writestr("spec_discharging.xlsx", _workbook_bytes(
            ["datetime", "sensor1", "sensor2"],
            [(t + timedelta(days=1, hours=2), -16+i*2, -9+i*1.5)
             for i, t in enumerate(times)]))
        archive.writestr("analyst_coldroom.xlsx", _workbook_bytes(
            ["Time", "Nhiệt độ kho đông(temperature_chn1)", "Cửa kho đông(magnet_chn2)"],
            [(t, -20+i, "opened" if 2 <= i <= 3 else "closed")
             for i, t in enumerate(times)]))
        archive.writestr("energy_vox_cool.csv", energy.getvalue())
        archive.writestr("graph_cost.xlsx", _cashflow_bytes())
        archive.writestr("dsc.xlsx", _workbook_bytes(
            ["Time_min", "Temperature", "DSC_mW", "Segment"],
            [(i*0.5, -10+i*0.5, round(0.12 - 3*math.exp(-(((-10+i*0.5)-5)/3)**2), 5), 2)
             for i in range(61)]))
        archive.writestr("README.txt",
            "Dữ liệu giả lập để thực hành theo tab Help. Giải nén trước khi upload.\n"
            "Không dùng cho Customer Report (có ghi Google Drive) hay báo cáo thực tế.\n"
            "Energy: ngày 01/01 = 82 kWh, 02/01 = 73 kWh; ngày 03/01 thiếu mốc cuối.\n")
    return str(path)


def build_help_tab():
    """Render all guides as independently navigable tabs."""
    gr.Markdown("# 📖 Hướng dẫn sử dụng")
    with gr.Tabs():
        for label, filename in GUIDES:
            with gr.Tab(label):
                gr.Markdown((DOCS / filename).read_text(encoding="utf-8"))
                if filename == "overview.md":
                    download_btn = gr.Button("📥 Tạo bộ dữ liệu mẫu (ZIP)")
                    examples = gr.File(label="Tải dữ liệu mẫu", interactive=False)
                    download_btn.click(create_example_zip, inputs=[], outputs=examples)
