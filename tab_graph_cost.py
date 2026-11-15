"""Graph cost: read two 10-year cash-flow rows from an Excel file and plot them.

Drop this file next to app.py as `tab_graph_cost.py` and call
`build_graph_cost_tab()` inside your Gradio tab.
"""

from __future__ import annotations

import math
import re
import tempfile
from pathlib import Path

import gradio as gr
import matplotlib
matplotlib.use("Agg")  # Safe for servers, Render and Gradio
import matplotlib.pyplot as plt
import numpy as np
from matplotlib import font_manager
from matplotlib.ticker import FuncFormatter, MaxNLocator
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

FONT_DIR = Path(__file__).resolve().parent / "fonts"
DEFAULT_RANGES = ("G62:P62", "G86:P86")
_FONT_READY = False


def available_fonts() -> list[str]:
    """Use the very same ./fonts/*.ttf directory as app.py."""
    global _FONT_READY
    if not _FONT_READY:
        if FONT_DIR.is_dir():
            for font_file in FONT_DIR.iterdir():
                if font_file.is_file() and font_file.suffix.lower() == ".ttf":
                    try:
                        font_manager.fontManager.addfont(str(font_file))
                    except (OSError, RuntimeError, ValueError):
                        pass  # A broken font should not prevent the tab from opening.
        _FONT_READY = True
    names = {"DejaVu Sans"}
    names.update(f.name for f in font_manager.fontManager.ttflist)
    return sorted(names, key=str.casefold)


def _file_path(file_value):
    if not file_value:
        raise gr.Error("Vui lòng tải lên file Excel (.xlsx hoặc .xlsm).")
    if isinstance(file_value, str):
        path = Path(file_value)
    elif hasattr(file_value, "name"):
        path = Path(file_value.name)
    else:
        raise gr.Error("Không nhận dạng được file tải lên.")
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise gr.Error("Chỉ hỗ trợ file Excel .xlsx hoặc .xlsm.")
    return path


def read_sheet_names(file_value):
    """Called after upload; default to the fourth sheet if it exists."""
    if not file_value:
        return gr.update(choices=[], value=None)
    path = _file_path(file_value)
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            sheets = wb.sheetnames
        finally:
            wb.close()
    except Exception as exc:
        raise gr.Error(f"Không đọc được tên sheet trong Excel: {exc}") from exc
    return gr.update(choices=sheets, value=sheets[3] if len(sheets) >= 4 else sheets[0])


def _read_row(ws, address: str, name: str) -> np.ndarray:
    address = str(address or "").strip().upper().replace("$", "")
    if not re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]*:[A-Z]{1,3}[1-9][0-9]*", address):
        raise gr.Error(f"{name}: vùng dữ liệu phải có dạng G62:P62.")
    min_col, min_row, max_col, max_row = range_boundaries(address)
    if min_row != max_row or (max_col - min_col + 1) != 10:
        raise gr.Error(f"{name}: cần đúng 10 ô nằm trên cùng một hàng (10 năm).")
    values = []
    for row in ws.iter_rows(min_row=min_row, max_row=max_row,
                            min_col=min_col, max_col=max_col, values_only=True):
        for index, v in enumerate(row, 1):
            coordinate = ws.cell(row=min_row, column=min_col + index - 1).coordinate
            if v is None or isinstance(v, bool):
                raise gr.Error(
                    f"{name}: ô {coordinate} đang trống hoặc chưa có kết quả tính công thức. "
                    "Hãy mở file trong Excel, tính lại, lưu file rồi tải lên."
                )
            if isinstance(v, str):
                # Recognize simple thousands-separated strings, but not ambiguous decimals.
                s = v.strip().replace(" ", "")
                if re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3})+", s):
                    s = s.replace(",", "")
                elif re.fullmatch(r"[+-]?\d{1,3}(?:\.\d{3})+", s):
                    s = s.replace(".", "")
                v = s
            try:
                number = float(v)
            except (ValueError, TypeError) as exc:
                raise gr.Error(f"{name}: ô {coordinate} không phải số: {v!r}") from exc
            if not math.isfinite(number):
                raise gr.Error(f"{name}: ô {coordinate} chứa giá trị không hợp lệ.")
            values.append(number)
    return np.array(values, dtype=float)


def _fmt(value: float, language: str) -> str:
    text = f"{value:,.0f}"
    return text.replace(",", ".") if language == "VI" else text


def create_cash_flow_chart(
    values_35,
    values_15,
    *,
    label_35="Mức tiết kiệm 35%",
    label_15="Mức tiết kiệm 15%",
    language="VI",
    x_title="Default",
    y_title="Default",
    font_family="Times New Roman",
    font_weight="bold",
    tick_size=16,
    legend_size=15,
    value_size=14,
    axis_title_size=18,
    width=16,
    height=8,
    dpi=300,
    show_values=True,
    value_in_millions=True,
    transparent=True,
):
    """Return an exported PNG file path; never mutate global matplotlib rcParams."""
    a, b = np.asarray(values_35, dtype=float), np.asarray(values_15, dtype=float)
    if a.shape != (10,) or b.shape != (10,) or not (np.isfinite(a).all() and np.isfinite(b).all()):
        raise gr.Error("Mỗi phương án phải có đúng 10 giá trị số hợp lệ.")
    language = str(language).upper()
    x_title = ("Năm" if language == "VI" else "Year") if str(x_title or "").strip().lower() in ("", "default") else x_title.strip()
    y_title = ("Dòng tiền chiết khấu tích lũy (VNĐ)" if language == "VI" else "Cumulative discounted cash flow (VND)") if str(y_title or "").strip().lower() in ("", "default") else y_title.strip()

    fig = None
    try:
        with plt.rc_context({"font.family": font_family, "font.weight": font_weight, "axes.unicode_minus": False}):
            fig, ax = plt.subplots(figsize=(width, height), dpi=100)
            x = np.arange(10)
            bar_width = 0.38
            bars_a = ax.bar(x - bar_width / 2, a, bar_width, color="#042698", label=label_35, zorder=3)
            bars_b = ax.bar(x + bar_width / 2, b, bar_width, color="#2E8B57", label=label_15, zorder=3)
            ax.axhline(0, color="black", linewidth=1.1, zorder=4)
            ax.grid(axis="y", alpha=0.25, zorder=0)
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.spines["left"].set_alpha(0.35)
            ax.spines["bottom"].set_alpha(0.35)

            all_values = np.concatenate((a, b, [0.0]))
            low, high = float(np.min(all_values)), float(np.max(all_values))
            span = max(high - low, 1.0)
            # Reserve vertical space for data labels and keep zero in view.
            pad = span * (0.14 if show_values else 0.06)
            ax.set_ylim(low - pad, high + pad)
            ax.yaxis.set_major_locator(MaxNLocator(nbins=8, steps=[1, 2, 2.5, 5, 10]))
            ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: _fmt(v, language)))
            ax.set_xticks(x)
            ax.set_xticklabels([f"{x_title} {year}" for year in range(1, 11)])
            ax.set_ylabel(y_title, fontsize=axis_title_size, fontweight=font_weight, labelpad=12)
            ax.tick_params(axis="both", labelsize=tick_size, length=0, pad=8)
            for tick_label in [*ax.get_xticklabels(), *ax.get_yticklabels()]:
                tick_label.set_fontweight(font_weight)

            if show_values:
                for bars, values in ((bars_a, a), (bars_b, b)):
                    for bar, value in zip(bars, values):
                        displayed = value / 1_000_000 if value_in_millions else value
                        ax.annotate(
                            _fmt(displayed, language),
                            xy=(bar.get_x() + bar.get_width() / 2, value),
                            xytext=(0, 6 if value >= 0 else -6),
                            textcoords="offset points", ha="center",
                            va="bottom" if value >= 0 else "top",
                            fontsize=value_size, fontweight=font_weight,
                            color="black", clip_on=False,
                        )
            ax.legend(loc="upper left", frameon=False,
                      prop={"family": font_family, "size": legend_size, "weight": font_weight})
            fig.tight_layout(pad=2.0)
            out_dir = Path(tempfile.mkdtemp(prefix="graph_cost_"))
            out_path = out_dir / "graph_cost.png"
            fig.savefig(out_path, dpi=int(dpi), transparent=transparent, bbox_inches="tight", pad_inches=0.25)
            return str(out_path)
    finally:
        if fig is not None:
            plt.close(fig)


def run_graph_cost(file_value, sheet, range_35, range_15, label_35, label_15,
                   language, x_title, y_title, font_family, font_weight,
                   tick_size, legend_size, value_size, axis_title_size,
                   width, height, dpi, show_values, value_in_millions, transparent):
    path = _file_path(file_value)
    try:
        wb = load_workbook(path, data_only=True, read_only=True)
        try:
            if not sheet or sheet not in wb.sheetnames:
                raise gr.Error("Vui lòng chọn một sheet hợp lệ.")
            ws = wb[sheet]
            values_35 = _read_row(ws, range_35, "Phương án 1")
            values_15 = _read_row(ws, range_15, "Phương án 2")
        finally:
            wb.close()
    except gr.Error:
        raise
    except Exception as exc:
        raise gr.Error(f"Không đọc được dữ liệu Excel: {exc}") from exc

    try:
        width, height, dpi = float(width), float(height), int(dpi)
        if not (6 <= width <= 24 and 4 <= height <= 16 and 72 <= dpi <= 600):
            raise ValueError("Kích thước hoặc DPI ngoài phạm vi hỗ trợ.")
        result = create_cash_flow_chart(
            values_35, values_15,
            label_35=str(label_35 or ""), label_15=str(label_15 or ""),
            language=language, x_title=x_title, y_title=y_title,
            font_family=font_family, font_weight=font_weight,
            tick_size=float(tick_size), legend_size=float(legend_size),
            value_size=float(value_size), axis_title_size=float(axis_title_size),
            width=width, height=height, dpi=dpi,
            show_values=show_values, value_in_millions=value_in_millions,
            transparent=transparent,
        )
        return result, result
    except gr.Error:
        raise
    except Exception as exc:
        raise gr.Error(f"Không tạo được biểu đồ: {exc}") from exc


def build_graph_cost_tab():
    """Build this UI *inside* a `with gr.Tab(...):` context."""
    gr.Markdown("### 📈 Graph Cost — Dòng tiền chiết khấu tích lũy")
    excel_file = gr.File(label="Upload Excel (.xlsx / .xlsm)", file_types=[".xlsx", ".xlsm"], type="filepath")
    with gr.Row():
        sheet = gr.Dropdown(label="Sheet", choices=[], interactive=True)
        language = gr.Radio(["VI", "EN"], label="Language", value="VI")
    excel_file.change(read_sheet_names, inputs=excel_file, outputs=sheet)

    with gr.Row():
        with gr.Column():
            range_35 = gr.Textbox(label="Vùng dữ liệu phương án 1", value="G62:P62")
            label_35 = gr.Textbox(label="Nhãn phương án 1", value="Mức tiết kiệm 35%")
        with gr.Column():
            range_15 = gr.Textbox(label="Vùng dữ liệu phương án 2", value="G86:P86")
            label_15 = gr.Textbox(label="Nhãn phương án 2", value="Mức tiết kiệm 15%")

    with gr.Accordion("⚙️ Chart settings", open=False):
        with gr.Row():
            x_title = gr.Textbox(label="X axis title", value="Default")
            y_title = gr.Textbox(label="Y axis title", value="Default")
        with gr.Row():
            fonts = available_fonts()
            default_font = "Times New Roman" if "Times New Roman" in fonts else "DejaVu Sans"
            font_family = gr.Dropdown(fonts, value=default_font, label="Font Style")
            font_weight = gr.Radio(["bold", "normal"], value="bold", label="Fontweight")
        with gr.Row():
            tick_size = gr.Number(label="Axis tick font size", value=16, minimum=1, maximum=50)
            legend_size = gr.Number(label="Legend font size", value=15, minimum=1, maximum=50)
            value_size = gr.Number(label="Value label font size", value=14, minimum=1, maximum=50)
            axis_title_size = gr.Number(label="Axis title font size", value=18, minimum=1, maximum=50)
        with gr.Row():
            width = gr.Number(label="Chart width (inch)", value=16, minimum=6, maximum=24)
            height = gr.Number(label="Chart height (inch)", value=8, minimum=4, maximum=16)
            dpi = gr.Number(label="DPI Setting", value=300, minimum=72, maximum=600, precision=0)
        with gr.Row():
            show_values = gr.Checkbox(label="Hiển thị giá trị trên cột", value=True)
            value_in_millions = gr.Checkbox(label="Nhãn giá trị tính theo triệu VNĐ", value=True)
            transparent = gr.Checkbox(label="PNG nền trong suốt", value=True)

    with gr.Accordion("ℹ️ Hướng dẫn", open=False):
        gr.Markdown(
            "Tải file Excel, chọn sheet (mặc định sheet thứ 4 nếu có), kiểm tra hai vùng "
            "`G62:P62` (35%) và `G86:P86` (15%), tùy chỉnh nhãn rồi nhấn **Tạo biểu đồ**. "
            "Mỗi vùng phải có đúng 10 ô số tương ứng 10 năm. Nếu vùng chứa công thức, "
            "Excel phải được tính và lưu trước khi tải lên. "
            "`Default` trên tiêu đề trục sẽ tự chọn VI/EN. "
            "Khi bật 'theo triệu VNĐ', chỉ nhãn trên cột được chia cho 1.000.000; trục Y vẫn dùng VNĐ."
        )
    run_btn = gr.Button("🚀 Tạo biểu đồ", variant="primary")
    preview = gr.Image(label="Xem trước biểu đồ", type="filepath", interactive=False)
    download = gr.File(label="Tải biểu đồ PNG")
    run_btn.click(
        fn=run_graph_cost,
        inputs=[excel_file, sheet, range_35, range_15, label_35, label_15,
                language, x_title, y_title, font_family, font_weight,
                tick_size, legend_size, value_size, axis_title_size,
                width, height, dpi, show_values, value_in_millions, transparent],
        outputs=[preview, download],
    )
    return download


if __name__ == "__main__":
    with gr.Blocks(title="Graph Cost - Demo") as demo:
        build_graph_cost_tab()
    demo.launch()
