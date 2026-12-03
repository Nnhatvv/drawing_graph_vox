import gradio as gr
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from matplotlib.ticker import MaxNLocator
from matplotlib import font_manager
import matplotlib as mpl
from matplotlib.ticker import MultipleLocator

import math, os, datetime, tempfile
import re
from PIL import Image
import json
import zipfile
import traceback
from zoneinfo import ZoneInfo
import shutil
import ast
import numpy as np

from types import SimpleNamespace

from auto_mode_image_report_v8_parallel_cache import split_data_by_mode_segments

#!pip install python-pptx
# from google.colab import userdata
# BLYNK_TOKEN_API=userdata.get('BLYNK_TOKEN_API')

# #BLYNK_TOKEN_API = os.environ["BLYNK_TOKEN_API"]

#BLYNK_TOKEN_API =""

from csv_excel_grouper import CSVExcelGrouper
from generator import images_to_pptx_from_paths,extract_off_periods, plot_off_time_from_raw, extract_temp_above_periods, plot_temp_above_time_from_raw,add_18line_column,draw_ex,draw_comparison_chart_sensor
from blynk_loader import merge_blynk_pins, merge_into_excel
from utils_df import cut_df_by_hours,install_dependencies, get_secrets
from tab_processed_data import build_stats_tab
from tab_consumption_data import build_consumption_tab
from tab_graph_cost import build_graph_cost_tab

#install_dependencies()
BLYNK_TOKEN_API = get_secrets()

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
# ===================== CORE PLOT FUNCTION =====================




def collect_plot_inputs(*args):
    return dict(zip(PLOT_INPUTS.keys(), args))

def clear_files():

    DATA_DIR = os.getcwd()
    #DATA_DIR = "data"
    EXTS = (".csv", ".png")

    deleted = 0
    if os.path.exists(DATA_DIR):
        for f in os.listdir(DATA_DIR):
            if f.lower().endswith(EXTS):
                os.remove(os.path.join(DATA_DIR, f))
                deleted += 1

    return f"Deleted {deleted} files"
def parse_linestyles(text: str):
    """
    Chuyển textarea Gradio thành list linestyle
    """
    lines = text.splitlines()
    styles = []

    for line in lines:
        s = line.strip()
        if not s:
            continue

        # bỏ dấu phẩy ở cuối
        if s.endswith(","):
            s = s[:-1]

        # bỏ dấu nháy
        s = s.strip('"').strip("'")

        if s:
            styles.append(s)

    return styles
### Load font
font_dir = "fonts"
for font in os.listdir(font_dir):
    if font.lower().endswith(".ttf"):
        font_manager.fontManager.addfont(os.path.join(font_dir, font))


### Load setting
def load_config(config_path="setting_default.json"):
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)

user_config_setting = load_config()

process_mode_setting = user_config_setting["process_mode"]
x_type_setting = user_config_setting["x_type"]
show_executor_setting = user_config_setting["show_executor"]
labels_dict = user_config_setting["labels"]
labels_input_setting = json.dumps(
    labels_dict,
    indent=4,
    ensure_ascii=False
)
### Load setting
def parse_sta_txt_to_df(filepath: str):
    """Đọc file Raw Data (.txt) của máy STA/DSC trả về DataFrame, tên mẫu và khối lượng (mg)."""
    with open(filepath, "r", encoding="utf-8", errors="ignore") as f:
        lines = f.readlines()

    sample_name = os.path.splitext(os.path.basename(filepath))[0]
    sample_mass = 1.0
    current_seg = 0
    rows = []
    data_pattern = re.compile(
        r"^\s*(\d+)\s+([-+]?\d*\.?\d+)\s+([-+]?\d*\.?\d+)\s+([-+]?\d*\.?\d+)\s*$"
    )

    for line in lines:
        m_sn = re.search(r"//Sample Name\s*:\s*(.+)", line)
        if m_sn:
            sample_name = m_sn.group(1).strip()
        m_sm = re.search(r"//Sample Mass\s*:\s*([\d.]+)", line)
        if m_sm:
            sample_mass = float(m_sm.group(1))
        m_seg = re.search(r"//Segment\s+(\d+)\s*:", line)
        if m_seg:
            current_seg = int(m_seg.group(1))
            continue
        m_d = data_pattern.match(line)
        if m_d:
            rows.append((current_seg, float(m_d.group(2)), float(m_d.group(3)), float(m_d.group(4))))

    df = pd.DataFrame(rows, columns=["Segment", "Time_min", "Temperature", "DSC_mW"])
    return df, sample_name, sample_mass

def auto_find_integration_bounds(t_arr, dsc_arr, mode='endo', slope_threshold=0.03):
    """
    Tự động quét sang 2 bên đỉnh peak để tìm nhiệt độ bắt đầu (Min) và kết thúc (Max) của vùng tích phân.
    Hỗ trợ cả chiều gia nhiệt (tăng dần) và làm lạnh (giảm dần).
    """
    if len(dsc_arr) < 20:
        return float(np.min(t_arr)), float(np.max(t_arr))

    # Nếu nhiệt độ đang chạy theo chiều giảm dần (Segment 1 - Exo), đảo ngược mảng để quét chuẩn
    is_descending = t_arr[0] > t_arr[-1]
    if is_descending:
        t_work = t_arr[::-1]
        dsc_work = dsc_arr[::-1]
    else:
        t_work = t_arr
        dsc_work = dsc_arr

    # Làm mượt tín hiệu DSC để tránh nhiễu cục bộ
    y_smooth = pd.Series(dsc_work).rolling(window=10, min_periods=1, center=True).mean().values

    # Tìm index của đỉnh Peak
    peak_idx = int(np.argmin(y_smooth)) if mode == 'endo' else int(np.argmax(y_smooth))

    # Tính đạo hàm dy/dT
    unique_mask = np.concatenate(([True], np.abs(np.diff(t_work)) > 1e-5))
    t_u = t_work[unique_mask]
    y_u = y_smooth[unique_mask]

    if len(t_u) < 5:
        return float(np.min(t_arr)), float(np.max(t_arr))

    grad = np.gradient(y_u, t_u)
    grad_full = np.interp(t_work, t_u, grad)

    # 1. Quét sang trái tìm Min
    left_idx = 0
    for i in range(peak_idx, 0, -1):
        if abs(grad_full[i]) < slope_threshold:
            left_idx = max(0, i - 5)
            break

    # 2. Quét sang phải tìm Max
    right_idx = len(t_work) - 1
    for i in range(peak_idx, len(t_work)):
        if abs(grad_full[i]) < slope_threshold:
            right_idx = min(len(t_work) - 1, i + 5)
            break

    return float(t_work[left_idx]), float(t_work[right_idx])

def analyze_dsc_peak(seg_df: pd.DataFrame, t_range: tuple, mode: str = "exo", mass_mg: float = 1.0):
    """Tính Integration (mJ), Enthalpy (J/g), Peak Value, Origin Point và End Point."""
    t_min, t_max = min(t_range), max(t_range)
    sub = seg_df[(seg_df["Temperature"] >= t_min) & (seg_df["Temperature"] <= t_max)].copy().reset_index(drop=True)
    if len(sub) < 5:
        return None

    t_sec = sub["Time_min"].values * 60.0
    temp = sub["Temperature"].values
    dsc = sub["DSC_mW"].values

    baseline = dsc[0] + (dsc[-1] - dsc[0]) * (t_sec - t_sec[0]) / (t_sec[-1] - t_sec[0])
    diff = dsc - baseline

    peak_idx = int(np.argmax(diff)) if mode == "exo" else int(np.argmin(diff))
    integration_mj = float(np.trapezoid(np.abs(diff), t_sec)) if hasattr(np, "trapezoid") else float(np.trapz(np.abs(diff), t_sec))
    enthalpy_jg = integration_mj / mass_mg if mass_mg > 0 else 0.0

    

    def find_tangent_intersect(time_arr, t_arr, y_arr, b_arr):
        n = len(y_arr)
        if n < 5:
            return float(t_arr[0]), float(b_arr[0]), float(t_arr[0]), float(y_arr[0])

        # 1. Làm mượt nhẹ chuỗi DSC để khử nhiễu bậc thang
        win = min(7, n if n % 2 == 1 else n - 1)
        y_smooth = pd.Series(y_arr).rolling(window=win, center=True, min_periods=1).mean().values

        # 2. Tính đạo hàm theo THỜI GIAN (dDSC / dt) giống phần mềm gốc của máy DSC
        grad_time = np.gradient(y_smooth, time_arr)
        idx = int(np.argmax(np.abs(grad_time)))

        # 3. Hồi quy tuyến tính theo thời gian quanh điểm uốn (±4 điểm)
        i1 = max(0, idx - 4)
        i2 = min(n, idx + 5)
        time_win = time_arr[i1:i2]
        y_win = y_smooth[i1:i2]

        if np.ptp(time_win) > 1e-6 and len(time_win) >= 2:
            slope, intercept = np.polyfit(time_win, y_win, 1)

            # Đường baseline theo thời gian
            if abs(time_arr[-1] - time_arr[0]) > 1e-6:
                b_slope = (b_arr[-1] - b_arr[0]) / (time_arr[-1] - time_arr[0])
                b_intercept = b_arr[0] - b_slope * time_arr[0]
            else:
                b_slope = 0.0
                b_intercept = float(b_arr[idx])

            # 4. Tìm THỜI ĐIỂM giao cắt (time_intersect) giữa tiếp tuyến và baseline
            if abs(slope - b_slope) > 1e-6:
                time_intersect = (b_intercept - intercept) / (slope - b_slope)
                y_intersect = slope * time_intersect + intercept

                # 5. Nội suy tuyến tính từ thời điểm giao cắt sang NHIỆT ĐỘ (Onset/Endset Temp)
                temp_intersect = float(np.interp(time_intersect, time_arr, t_arr))
                return (
                    temp_intersect,
                    float(y_intersect),
                    float(t_arr[idx]),
                    float(y_smooth[idx]),
                )

        return float(t_arr[0]), float(b_arr[0]), float(t_arr[0]), float(y_arr[0])

    # onset_temp, onset_y, tan1_t, tan1_y = find_tangent_intersect(temp[:peak_idx + 1], dsc[:peak_idx + 1], baseline[:peak_idx + 1])
    # endset_temp, endset_y, tan2_t, tan2_y = find_tangent_intersect(temp[peak_idx:], dsc[peak_idx:], baseline[peak_idx:])
    
    onset_temp, onset_y, tan1_t, tan1_y = find_tangent_intersect(
        t_sec[:peak_idx + 1], temp[:peak_idx + 1], dsc[:peak_idx + 1], baseline[:peak_idx + 1]
    )
    endset_temp, endset_y, tan2_t, tan2_y = find_tangent_intersect(
        t_sec[peak_idx:], temp[peak_idx:], dsc[peak_idx:], baseline[peak_idx:]
    )

    return {
        "sub": sub,
        "baseline": baseline,
        "peak_temp": float(temp[peak_idx]),
        "peak_dsc": float(dsc[peak_idx]),
        "onset_temp": onset_temp,
        "onset_y": onset_y,
        "tan1": (tan1_t, tan1_y),
        "endset_temp": endset_temp,
        "endset_y": endset_y,
        "tan2": (tan2_t, tan2_y),
        "integration_mj": integration_mj,
        "enthalpy_jg": enthalpy_jg,
    }
def normalize_dsc_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Tự động chuẩn hóa tên cột Temperature, DSC_mW, Time_min từ file Excel/CSV/TXT."""
    df = df.copy()
    col_map = {}
    for c in df.columns:
        cl = str(c).strip().lower()
        if cl in ("temperature", "temp", "temp/°c", "temp_c", "nhiệt độ") or cl.startswith("temp"):
            if "Temperature" not in col_map.values():
                col_map[c] = "Temperature"
        elif cl in ("dsc_mw", "dsc", "dsc/mw", "dsc (mw)") or cl.startswith("dsc"):
            if "DSC_mW" not in col_map.values():
                col_map[c] = "DSC_mW"
        elif cl in ("time_min", "time/min", "time", "phút"):
            if "Time_min" not in col_map.values():
                col_map[c] = "Time_min"

    df = df.rename(columns=col_map)

    if "Temperature" not in df.columns or "DSC_mW" not in df.columns:
        raise gr.Error(
            f"File thiếu cột Nhiệt độ hoặc DSC. Các cột hiện có trong file: {list(df.columns)}"
        )

    # Nếu chưa có Time_min nhưng có cột datetime, tự tính Time_min từ datetime
    if "Time_min" not in df.columns:
        if "datetime" in df.columns:
            dt_series = pd.to_datetime(df["datetime"], format="mixed", errors="coerce")
            df["Time_min"] = (dt_series - dt_series.iloc[0]).dt.total_seconds() / 60.0
        else:
            df["Time_min"] = np.arange(len(df)) * (0.3 / 60.0)

    df["Temperature"] = pd.to_numeric(df["Temperature"], errors="coerce")
    df["DSC_mW"] = pd.to_numeric(df["DSC_mW"], errors="coerce")
    df["Time_min"] = pd.to_numeric(df["Time_min"], errors="coerce")
    return df.dropna(subset=["Temperature", "DSC_mW"]).reset_index(drop=True)

def draw_dsc_chart(df: pd.DataFrame, graph_title: str, config: dict):
    """Vẽ biểu đồ DSC (mW) theo Nhiệt độ (°C), trục Y màu đen."""
    df = normalize_dsc_columns(df)
    cfg = SimpleNamespace(**config)
    font_ps = SimpleNamespace(**cfg.font_param)
    dsc_ps = SimpleNamespace(**cfg.dsc_param)

    mpl.rcParams["font.family"] = font_ps.fontstyle
    fig, ax = plt.subplots(figsize=(15, 7.8))
    fig.patch.set_facecolor("white")
    ax.set_facecolor("white")

    sample_name = dsc_ps.sample_name or cfg.file_stub
    mass_mg = float(dsc_ps.sample_mass_mg) if dsc_ps.sample_mass_mg > 0 else 1.0
    lw = font_ps.plot_width
    fw = font_ps.fontweight

    # 1. Vẽ đường cong DSC
    # if "Segment" in df.columns:
    #     seg_styles = [
    #         (0, "#0022ff", f"{sample_name}[1]-DSC"),
    #         (1, "#111111", f"{sample_name}[2]-DSC"),
    #         (2, "#ff3b00", dsc_ps.label_phase or f"{sample_name}[3]-DSC"),
    #     ]
    #     for seg_id, color, lbl in seg_styles:
    #         sub_seg = df[df["Segment"] == seg_id]
    #         if not sub_seg.empty:
    #             ax.plot(sub_seg["Temperature"], sub_seg["DSC_mW"], color=color, linewidth=lw, label=lbl)
    #     seg_endo = df[df["Segment"] == 2] if not df[df["Segment"] == 2].empty else df
    # else:
    #     ax.plot(df["Temperature"], df["DSC_mW"], color="#ff3b00", linewidth=lw, label=f"{sample_name}-DSC")
    #     seg_endo = df
    
    # 1. Xác định các Segment cần vẽ dựa trên checkbox Exo / Endo
    if "Segment" in df.columns:
        seg_exo = df[df["Segment"] == 1]
        seg_endo = df[df["Segment"] == 2]

        if dsc_ps.enable_exo and not seg_exo.empty:
            ax.plot(
                seg_exo["Temperature"],
                seg_exo["DSC_mW"],
                color="#111111",
                linewidth=lw,
                label=f"{sample_name}[2]-DSC" if dsc_ps.enable_endo else (dsc_ps.label_phase or f"{sample_name}[2]-DSC"),
            )

        if dsc_ps.enable_endo and not seg_endo.empty:
            ax.plot(
                seg_endo["Temperature"],
                seg_endo["DSC_mW"],
                color="#ff3b00",
                linewidth=lw,
                label=dsc_ps.label_phase or f"{sample_name}[3]-DSC",
            )

        if not dsc_ps.enable_exo and not dsc_ps.enable_endo:
            raise gr.Error("Vui lòng chọn ít nhất một đỉnh (Exothermic hoặc Endothermic) để vẽ.")
    else:
        line_color = "#111111" if (dsc_ps.enable_exo and not dsc_ps.enable_endo) else "#ff3b00"
        ax.plot(
            df["Temperature"],
            df["DSC_mW"],
            color=line_color,
            linewidth=lw,
            label=dsc_ps.label_phase or f"{sample_name}-DSC",
        )
        seg_exo = df
        seg_endo = df

    info_fontsize = max(12, font_ps.legend_size - 2)

    # Hàm phụ trợ vẽ vùng tích phân, tiếp tuyến và textbox cho từng đỉnh
    def render_peak_overlay(peak_res, color_hex, text_dx, text_dy):
        sub_p, base_p = peak_res["sub"], peak_res["baseline"]
        ax.plot(sub_p["Temperature"], base_p, color=color_hex, linestyle="--", linewidth=1.0)
        ax.fill_between(sub_p["Temperature"], base_p, sub_p["DSC_mW"], color="#f0f0f0", alpha=0.55)
        for idx in range(0, len(sub_p), max(1, len(sub_p) // 18)):
            ax.plot(
                [sub_p["Temperature"].iloc[idx]] * 2,
                [base_p[idx], sub_p["DSC_mW"].iloc[idx]],
                color="#999999",
                linestyle="--",
                linewidth=0.6,
                alpha=0.7,
            )
        for end_i in [0, -1]:
            ax.plot(
                [sub_p["Temperature"].iloc[end_i]] * 2,
                [base_p[end_i] - 0.7, base_p[end_i] + 0.7],
                color="#1a45ff",
                linewidth=1.1,
            )
        ax.plot(peak_res["peak_temp"], peak_res["peak_dsc"], marker="x", markersize=7, color=color_hex, markeredgewidth=1.5)
        ax.plot([peak_res["onset_temp"], peak_res["tan1"][0]], [peak_res["onset_y"], peak_res["tan1"][1]], color=color_hex, linestyle="--", linewidth=0.9)
        ax.plot([peak_res["endset_temp"], peak_res["tan2"][0]], [peak_res["endset_y"], peak_res["tan2"][1]], color=color_hex, linestyle="--", linewidth=0.9)

        integ_val = dsc_ps.integration_dsc if dsc_ps.integration_dsc != 0 else peak_res["integration_mj"]
        enth_val = float(dsc_ps.enthalpy_dsc)
        peak_val = dsc_ps.peak_value_dsc if dsc_ps.peak_value_dsc != 0 else peak_res["peak_temp"]
        orig_val = dsc_ps.origin_point_dsc if dsc_ps.origin_point_dsc != 0 else peak_res["onset_temp"]
        end_val = dsc_ps.end_point_dsc if dsc_ps.end_point_dsc != 0 else peak_res["endset_temp"]

        info_text = (
            f"All Info Of Peak:\n"
            f"Integration:{integ_val:.3f}mJ\n"
            f"Enthalpy:{enth_val:.3f}J/g\n"
            f"Peak Value:{peak_val:.3f}°C\n"
            f"Origin Point:{orig_val:.3f}°C\n"
            f"End Point:{end_val:.3f}°C"
        )
        print(f"Debug Info: {info_text}")

        peak_x, peak_y = peak_res["peak_temp"], peak_res["peak_dsc"]
        ax.annotate(
            info_text,
            xy=(peak_x, peak_y),
            xytext=(peak_x + text_dx, peak_y + text_dy),
            textcoords="data",
            fontsize=info_fontsize,
            fontweight=fw,
            color=color_hex,
            va="top",
            ha="left",
            linespacing=1.4,
            arrowprops=dict(arrowstyle="-", linestyle="--", color=color_hex, linewidth=0.8, shrinkA=8, shrinkB=4),
            bbox=dict(facecolor="white", edgecolor="none", alpha=0.85, pad=2),
        )

    # 2A. Tính và vẽ vùng tích phân đỉnh Tỏa nhiệt (Exothermic - màu đen)
    if dsc_ps.enable_exo and not seg_exo.empty:
        if dsc_ps.exo_t_min == 0 and dsc_ps.exo_t_max == 0:
            exo_min, exo_max = auto_find_integration_bounds(
                seg_exo["Temperature"].values,
                seg_exo["DSC_mW"].values,
                mode="exo",
            )
        else:
            exo_min, exo_max = dsc_ps.exo_t_min, dsc_ps.exo_t_max

        p1 = analyze_dsc_peak(seg_exo, (exo_min, exo_max), mode="exo", mass_mg=mass_mg)
        if p1:
            # Đặt textbox sang bên phải đỉnh Exo (vùng trống từ -26°C đến -5°C, phía trên đường cong)
            render_peak_overlay(p1, color_hex="#111111", text_dx=12.0, text_dy=-1.5)

    # 2B. Tính và vẽ vùng tích phân đỉnh Thu nhiệt (Endothermic - màu cam đỏ)
    if dsc_ps.enable_endo and not seg_endo.empty:
        if dsc_ps.endo_t_min == 0 and dsc_ps.endo_t_max == 0:
            t_min, t_max = auto_find_integration_bounds(
                seg_endo["Temperature"].values,
                seg_endo["DSC_mW"].values,
                mode="endo",
            )
        else:
            t_min, t_max = dsc_ps.endo_t_min, dsc_ps.endo_t_max

        p2 = analyze_dsc_peak(seg_endo, (t_min, t_max), mode="endo", mass_mg=mass_mg)
        if p2:
            render_peak_overlay(p2, color_hex="#ff3b00", text_dx=11.5, text_dy=9.5)


    # 3. Nhãn trục & định dạng chuẩn SPEC (trục X và trục Y đều màu đen)
    x_lbl = ("Temperature (°C)" if cfg.language == "EN" else "Nhiệt độ (°C)") if cfg.x_axis_title == "Default" else cfg.x_axis_title
    y_lbl = "DSC (mW)" if cfg.y_axis_title in ("", "Default") else cfg.y_axis_title
    ax.set_xlabel(x_lbl, fontsize=font_ps.label_size, fontweight=fw, labelpad=font_ps.labelpad_x_title, color="#111111")
    ax.set_ylabel(y_lbl, fontsize=font_ps.label_size, fontweight=fw, labelpad=font_ps.labelpad_y_title, color="#111111")

    if graph_title and graph_title.strip():
        ax.set_title(graph_title, fontsize=font_ps.title_size, fontweight=fw)

    if cfg.offset_min != -999 and cfg.offset_max != -999:
        ax.set_xlim(cfg.offset_min, cfg.offset_max)

    # Nới nhẹ khoảng trống phía trên trục Y để mũi tên Exothermic không đè vào đỉnh peak
    y_bot, y_top = ax.get_ylim()
    ax.set_ylim(y_bot, y_top + 0.12 * (y_top - y_bot))

    # Mũi tên Exothermic góc trên bên trái
    x_left, x_right = ax.get_xlim()
    y_bot, y_top = ax.get_ylim()
    y_span = y_top - y_bot
    x_span = x_right - x_left
    ax.annotate("", xy=(x_left + 0.025 * x_span, y_top - 0.03 * y_span),
                xytext=(x_left + 0.025 * x_span, y_top - 0.11 * y_span),
                arrowprops=dict(arrowstyle="-|>", color="#1b7a2b", lw=1.3, mutation_scale=12))
    ax.text(x_left + 0.035 * x_span, y_top - 0.045 * y_span, "Exothermic",
            fontsize=max(10, font_ps.label_size - 4), fontweight=fw, color="#111111")

    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#111111")
    ax.spines["left"].set_linewidth(1.2)
    ax.spines["bottom"].set_color("#111111")
    ax.spines["bottom"].set_linewidth(1.2)

    major_step = cfg.scale_temp if cfg.scale_temp >= 1 else 10
    ax.xaxis.set_major_locator(MultipleLocator(major_step))
    ax.xaxis.set_minor_locator(MultipleLocator(max(1, major_step / 5)))
    ax.tick_params(axis="y", colors="#111111", labelsize=font_ps.label_size)
    ax.tick_params(axis="x", colors="#111111", labelsize=font_ps.label_size)

    ax.set_axisbelow(True)
    ax.yaxis.grid(True, which="major", linestyle="--", linewidth=0.8, color="#cbd5e1", alpha=0.75)

    for lbl in ax.get_xticklabels() + ax.get_yticklabels():
        lbl.set_fontweight(fw)

    ax.legend(loc="upper right", frameon=True, fancybox=False, edgecolor="#cccccc",
              prop={"weight": fw, "size": font_ps.legend_size})

    if font_ps.show_executor:
        draw_ex(ax, cfg.file_stub, font_ps.executor_name)

    clean_title = (graph_title or f"{sample_name}_DSC").replace("\n", " - ").replace("\r", "")
    safe_name = re.sub(r'[\\/*?:"<>|]', "-", clean_title).strip() or "DSC_Chart"
    img_path = f"{safe_name}.png"
    plt.savefig(img_path, dpi=getattr(font_ps, "dpi_setting", 300), bbox_inches="tight")
    plt.close()
    return img_path

def ve_bieu_do(
    df,
    graph_title,
    mode_label,
    off_time_mode,
    config
):
    # =====================================================
    # CONFIG
    # =====================================================

    cfg = SimpleNamespace(**config)

    font_ps = SimpleNamespace(**cfg.font_param)

    # =====================================================
    # LOAD CONFIG
    # =====================================================
    labels = cfg.labels
    labels2 = cfg.labels2

    x_time_type = cfg.x_time_type
    mean_time = cfg.mean_time

    label_position = cfg.label_position

    offset_temp_min = cfg.offset_min
    offset_temp_max = cfg.offset_max

    scale_temp = cfg.scale_temp

    x_axis_title = cfg.x_axis_title
    y_axis_title = cfg.y_axis_title
    x2_axis_title = cfg.x2_axis_title
    language = cfg.language

    file_stub = cfg.file_stub

    off_time_value = cfg.off_time_value
    off_time_position = cfg.off_time_position
    off_time_font_size = cfg.off_time_font_size

    above_temp_ref = cfg.above_temp_ref
    above_time_position = cfg.above_time_position
    above_time_font_size = cfg.above_time_font_size

    is_ffill_value = cfg.is_ffill_value

    # =====================================================
    # FONT / STYLE PARAM
    # =====================================================
    mpl.rcParams["font.family"] = font_ps.fontstyle
    
    front_size_label = font_ps.label_size

    front_size_title = font_ps.title_size

    front_size_legend = font_ps.legend_size

    plot_graph_width_def = font_ps.plot_width

    dpi_setting = getattr(font_ps, "dpi_setting", 300)

    fontweight_def = font_ps.fontweight

    labelpad_x_title = font_ps.labelpad_x_title

    labelpad_y_title = font_ps.labelpad_y_title

    above_time_min_duration = font_ps.above_time_duration

    executor_name = font_ps.executor_name
    show_executor = font_ps.show_executor

    line_style_enable = font_ps.line_style_enable

    linestyle_list = font_ps.linestyle_list

    markers_list = font_ps.markers_list

    split_labels = font_ps.split_labels

    ####### COMPARING MODE ######
    comparing_sensor = cfg.process_mode_value

    if comparing_sensor == "IoT":
        return draw_comparison_chart_sensor(
            df=df,
            graph_title=graph_title,
            mode_label=mode_label,
            off_time_mode=off_time_mode,
            config=config
        )
    
    if comparing_sensor == "DSC":
        return draw_dsc_chart(
            df=df,
            graph_title=graph_title,
            config=config
        )
####### RUN PLOT ######
    
    if is_ffill_value:
        df= df.ffill() # lấp các ô trống
        #gr.Info(f"Đã lấp ô trống {is_ffill_value}")

    # df = df.sort_values("datetime")
    # df.set_index("datetime", inplace=True)
    if off_time_mode >=2:
      df = add_18line_column(df, value =above_temp_ref)


    df = df.sort_values("datetime").copy()
    df = df.set_index("datetime")


    if mean_time == 0:
      df_resampled = df
    else:
      df_resampled = df.resample(f"{mean_time}min").mean(numeric_only=True)

    df_resampled["phút"] = (df_resampled.index - df_resampled.index[0]).total_seconds() / 60
    df_resampled["giờ"] = df_resampled["phút"] / 60

    fig, ax1 = plt.subplots(figsize=(14, 8))

    duration_hours = df_resampled["giờ"].iloc[-1]

    # -------- X axis --------
    x_axis_title_default = ""
    if x_time_type == "Minutes":
        x_data = df_resampled["phút"]
        x_axis_title_default = "Time (Minutes)" if language == "EN" else "Thời gian (Phút)"
        ax1.xaxis.set_major_locator(MaxNLocator(nbins=9, integer=True))

    elif x_time_type == "Hours":
        x_data = df_resampled["giờ"]
        x_axis_title_default = "Time (Hours)" if language == "EN" else "Thời gian (Giờ)"
        ax1.xaxis.set_major_locator(MaxNLocator(nbins=9, integer=True))

    else:
        x_data = df_resampled.index
        x_axis_title_default = "Time" if language == "EN" else "Thời gian"
        ax1.xaxis.set_major_formatter(mdates.DateFormatter('%Hh %d-%m'))
        ax1.xaxis.set_major_locator(mdates.AutoDateLocator())
        plt.setp(ax1.xaxis.get_majorticklabels(), rotation=90)
    if x_axis_title != "Default":
      ax1.set_xlabel(x_axis_title, fontweight=fontweight_def, fontsize=front_size_label,labelpad=labelpad_x_title)
    else:
      ax1.set_xlabel(x_axis_title_default, fontweight=fontweight_def, fontsize=front_size_label,labelpad=labelpad_x_title )

    # -------- Plot sensors --------

    plot_sensors = list(labels.keys())
    plot_sensors = [s for s in plot_sensors if s in df_resampled.columns]
    # for i, sensor in enumerate(plot_sensors):
    #     ax1.plot(
    #         x_data,
    #         df_resampled[sensor],
    #         label=labels[sensor],
    #         color=f"C{i}",
    #         linewidth=plot_graph_width_def
    #     )


    try:
        LINESTYLES = linestyle_list
    except Exception as e:
        raise gr.Error(f"Lỗi định dạng Line style list: {e}")
    try:
         MARKERS = markers_list
    except Exception as e:
        raise gr.Error(f"Lỗi định dạng Marker list: {e}")

    try:
      if line_style_enable == True:
        for i, sensor in enumerate(plot_sensors):
            ax1.plot(
                x_data,
                df_resampled[sensor],
                label=labels.get(sensor, sensor),
                color=f"C{i}",
                linestyle=LINESTYLES[i % len(LINESTYLES)],
                marker=MARKERS[i % len(MARKERS)],
                linewidth=plot_graph_width_def
            )
      else:
        for i, sensor in enumerate(plot_sensors):
            ax1.plot(
                x_data,
                df_resampled[sensor],
                label=labels.get(sensor, sensor),
                color=f"C{i}",
                linewidth=plot_graph_width_def
            )
    except Exception as e:
      raise gr.Error(f"Lỗi style: {e}")

    # missing = set(labels.keys()) - set(df_resampled.columns)
    # if missing:
    #     gr.Warning(f"Không tìm thấy dữ liệu cho: {', '.join(sorted(missing))}")


    y_axis_title_display = ("Temperature (°C)" if language == "EN" else "Nhiệt độ (°C)") if not str(y_axis_title or "").strip() or str(y_axis_title).strip() == "Default" else y_axis_title
    ax1.set_ylabel(y_axis_title_display, fontweight=fontweight_def, fontsize=front_size_label,labelpad=labelpad_y_title)
    
    
    if cfg.plot_mode == "SPEC":
        # Grid giống biểu đồ DSC
        ax1.set_axisbelow(True)
        ax1.yaxis.grid(
            True,
            which="major",
            linestyle="--",
            linewidth=0.8,
            color="#cbd5e1",
            alpha=0.75
        )
    else:
        # Giữ nguyên kiểu grid cũ cho các chế độ khác
        ax1.grid(axis="y")

    if plot_sensors:
      data = df_resampled[plot_sensors]

      if  offset_temp_min == -999:
          min_temp = data.min().min()
      else:
          min_temp = offset_temp_min
      if offset_temp_max == -999:
          max_temp = data.max().max()
      else:
          max_temp = offset_temp_max

      ax1.set_ylim(min_temp, max_temp)

      start = math.floor(min_temp / scale_temp) * scale_temp
      end = math.ceil(max_temp / scale_temp) * scale_temp

      if isinstance(scale_temp, int) or scale_temp == int(scale_temp):
          # Số nguyên → range() → tick hiển thị số nguyên (20, 25, 30)
          ax1.set_yticks(range(int(start), int(end) + 1, int(scale_temp)))
      else:
          # Số thực → np.arange() → tick hiển thị số thực (20.1, 20.2, 20.3)
          ticks = np.arange(start, end + scale_temp * 0.5, scale_temp)
          ticks = np.round(ticks, 10)  # tránh floating point rác như 20.100000000001
          ax1.set_yticks(ticks)

    ax1.set_title(graph_title, fontweight=fontweight_def,  fontsize=front_size_title)

    ax1.margins(x=0)  # thêm padding rất nhỏ để không bị mất label đầu tiên
    ax1.margins(y=0)  # thêm padding rất nhỏ để không bị mất label đầu tiên

    # làm số vạch chia đậm
    ax1.tick_params(axis='both',labelsize=front_size_label)
    for labell in ax1.get_xticklabels():
        labell.set_fontweight(fontweight_def)
    for labell in ax1.get_yticklabels():
        labell.set_fontweight(fontweight_def)

    energy_cols = [
    col for col in labels2.keys()
    if col in df_resampled.columns
]
    try:
        lines_2, labels_2 = [], []

        if energy_cols:
            ax2 = ax1.twinx()

            colors_ax2 = plt.cm.Dark2.colors  # 8 màu đậm, khác tab10

            for i, col in enumerate(energy_cols):
                ax2.plot(
                    x_data,
                    df_resampled[col],
                    label=labels2[col],
                    color=colors_ax2[i % len(colors_ax2)], linewidth=2.5
                )

            if x2_axis_title=="Default":
                if ("Active Import Power" in energy_cols) and ("Compressor" in energy_cols):
                    # Cột "Active Import Power" có trong file dữ liệu và đã được đưa vào energy_cols
                    x2_axis_title = "Power (kW) and Operating Status" if language == "EN" else "Công suất (kW) và Trạng thái hoạt động"
            
                elif "Active Import Power" in energy_cols:
                    x2_axis_title = "Power (kW)" if language == "EN" else "Công suất (kW)"
                else:
                    x2_axis_title = "Operating Status" if language == "EN" else "Trạng thái hoạt động"
                
            ax2.set_ylabel(x2_axis_title,  fontsize=front_size_label, fontweight=fontweight_def,labelpad=labelpad_y_title) 
               

            #from matplotlib.ticker import MaxNLocator

            ax2.set_ylim(0 , 25)
            ax2.yaxis.set_major_locator(MaxNLocator(nbins='auto', prune=None, steps=[1, 2, 5, 10]))

            # Gộp legend
            lines_2, labels_2 = ax2.get_legend_handles_labels()
            

            ax2.margins(x=0)  # thêm padding rất nhỏ để không bị mất label đầu tiên
            ax2.margins(y=0)  # thêm padding rất nhỏ để không bị mất label đầu tiên

            # làm số vạch chia đậm
            ax2.tick_params(axis='both', labelsize=front_size_label)
            for labell in ax2.get_xticklabels():
                labell.set_fontweight(fontweight_def)
            for labell in ax2.get_yticklabels():
                labell.set_fontweight(fontweight_def)
        # else:
        #     ax1.legend(loc=label_position, prop={'weight': fontweight_def, 'size':front_size_legend})


        lines_1 , labels_1 = ax1.get_legend_handles_labels() # Lấy label và line ax1
        
        if split_labels:
            all_lines = lines_1 
            all_labels = labels_1

            if energy_cols:
                all_lines = lines_1 + lines_2
                all_labels = labels_1 + labels_2
        
            mid = len(all_lines) // 2

            legend1 = ax1.legend(
                all_lines[:mid],
                all_labels[:mid],
                loc='lower left',
                prop={'weight': fontweight_def, 'size': front_size_legend}
            )

            legend2 = ax1.legend(
                all_lines[mid:],
                all_labels[mid:],
                loc='lower right',
                prop={'weight': fontweight_def, 'size': front_size_legend}
            )

            ax1.add_artist(legend1)
        else:
            if energy_cols:
                ax2.legend(lines_1 + lines_2, labels_1 + labels_2, loc=label_position, prop={'weight': fontweight_def})
            else:
                ax1.legend(loc=label_position, prop={'weight': fontweight_def, 'size':front_size_legend})


    except Exception as e:
      raise gr.Warning(f"Lỗi: {e}")

       # --- VẼ THỜI GIAN OFF ---
    if off_time_mode == 1 or off_time_mode == 3: # 1 = "Tính thời gian OFF"
      #gr.Info("Tính thời gian OFF")
      # 3️⃣ tính OFF từ RAW
      df_raw = df.copy()
      try:
        off_periods = extract_off_periods(
                df_raw,
                power_threshold=1,
                min_duration_min=off_time_value,
            )
        plot_off_time_from_raw(
              ax=ax1,
              off_periods=off_periods,
              df_raw=df_raw,
              x_time_type=x_time_type,
              off_time_position=off_time_position,
              off_time_font_size=off_time_font_size
            )
      except Exception as e:
        raise gr.Error(f"Không tìm thấy bất kỳ cột Công suất nào")
    if off_time_mode >= 2:
          if "sensor1" in df.columns:
              temp_coll= "sensor1"
          if "Nhiệt độ kho đông(temperature_chn1)" in df.columns:
              temp_coll= "Nhiệt độ kho đông(temperature_chn1)"


          df_raw = df.copy()
          temp_periods = extract_temp_above_periods(
              df_raw=df_raw,
              temp_col=temp_coll,
              threshold=above_temp_ref,
              min_duration_min=above_time_min_duration,
          )

          plot_temp_above_time_from_raw(
              ax=ax1,
              temp_periods=temp_periods,
              df_raw=df_raw,
              x_time_type=x_time_type,
              label_position=above_time_position,
              font_size=above_time_font_size,
              threshold=above_temp_ref
          )
    try:
      if show_executor == True:
        draw_ex(ax1, file_stub,executor_name)
    except Exception as e:
      raise gr.Warning(f"Lỗi: {e}")

    # =====================================================
    # TẠO TÊN FILE PNG AN TOÀN
    # =====================================================

    # Nếu tiêu đề trống hoặc chỉ chứa khoảng trắng
    if not graph_title or not graph_title.strip():
        now = datetime.datetime.now(ZoneInfo("Asia/Ho_Chi_Minh"))
        safe_name = now.strftime("unnamed_chart_%Y-%m-%d_%H-%M-%S")
    else:
        clean_title = graph_title.replace("\n", " - ").replace("\r", "")
        safe_name = re.sub(r'[\\/*?:"<>|]', "-", clean_title)
        safe_name = re.sub(r'\s+', ' ', safe_name).strip()

    img_path = f"{safe_name}.png"

    plt.savefig(img_path, dpi=dpi_setting, bbox_inches="tight")
    plt.close()

    return img_path

def build_iot_config(
    compare_sensor_1,
    compare_sensor_2,
    compare_error_mode,
    compare_error_limit,
    compare_fill_between,
    iot_error_label_position,
    iot_error_line_label_position,
    
):
    return dict(
        compare_sensor_1  = compare_sensor_1,
        compare_sensor_2  = compare_sensor_2,

        compare_error_mode = compare_error_mode,
        compare_error_limit = compare_error_limit,
        compare_fill_between = compare_fill_between,  
        iot_error_label_position = iot_error_label_position,
        iot_error_line_label_position = iot_error_line_label_position,
    )

def build_font_config(
    title_graph_size,
    labels_graph_size,
    legend_graph_size,
    plot_graph_width,
    fontweight,
    fontstyle,
    executor_name,
    show_executor,
    line_style,
    linestyle_list,
    markers_list,
    labelpad_x_title,
    labelpad_y_title,
    above_time_duration,
    dpi_setting,
    split_labels,
):

    return dict(

        title_size=title_graph_size,
        label_size=labels_graph_size,
        legend_size=legend_graph_size,

        plot_width=plot_graph_width,

        fontweight=fontweight,
        fontstyle=fontstyle,

        executor_name=executor_name,
        show_executor=show_executor,

        line_style_enable=line_style,

        linestyle_list=linestyle_list,
        markers_list=markers_list,

        labelpad_x_title=labelpad_x_title,
        labelpad_y_title=labelpad_y_title,

        above_time_duration=above_time_duration,   

        dpi_setting=dpi_setting,

        split_labels=split_labels,
    )

def build_plot_config(
    labels,
    labels2,
    x_time_type,
    mean_time,
    label_position,
    offset_min,
    offset_max,
    scale_temp,
    x_axis_title,
    y_axis_title,
    x2_axis_title,
    file_stub,
    off_time_value,
    off_time_position,
    off_time_font_size,
    above_temp_ref,
    above_time_position,
    above_time_font_size,
    process_mode_value,
    is_ffill_value,
    iot_param,
    font_param,
    language,
    plot_mode
):

    return dict(

        labels=labels,
        labels2=labels2,

        x_time_type=x_time_type,
        mean_time=mean_time,

        label_position=label_position,

        offset_min=offset_min,
        offset_max=offset_max,

        scale_temp=scale_temp,

        x_axis_title=x_axis_title,
        y_axis_title=y_axis_title,
        x2_axis_title=x2_axis_title,

        file_stub=file_stub,

        off_time_value=off_time_value,
        off_time_position=off_time_position,
        off_time_font_size=off_time_font_size,

        above_temp_ref=above_temp_ref,
        above_time_position=above_time_position,
        above_time_font_size=above_time_font_size,
        process_mode_value=process_mode_value,

        is_ffill_value =is_ffill_value,

        iot_param= iot_param,

        font_param=font_param,
        language=language,
        
        plot_mode=plot_mode,
    )

# ===================== MAIN HANDLER =====================

def run_plot(config):
 try:
    excel_file = config["excel_file"]
    row_start_discharging = config["row_start"]

    plot_mode = config["plot_mode"]
    x_time_type = config["x_type"]
    mean_time = config["mean_time"]

    label_position = config["label_position"]

    offset_min = config["offset_min"]
    offset_max = config["offset_max"]
    scale_temp = config["scale_temp"]


    charging_title = config["charging_title"]
    discharging_title = config["discharging_title"]

    save_ppt = config["save_ppt"]

    labels_json = config["labels_input"]
    labels2_json = config["labels2_input"]

    x_axis_title = config["x_axis_title"]
    y_axis_title = config["y_axis_title"]
    x2_axis_title = config["x2_axis_title"]
    language = config["language"]
    dpi_setting = config["dpi_setting"]

    process_mode_value = config["process_mode"]

    off_time_value = config["off_time_value"]
    off_time_position = config["off_time_position"]
    off_time_font_size = config["off_time_font_size"]

    off_time_check = config["off_time_check"]

    above_temp_time_check = config["above_temp_time_check"]
    above_temp_ref = config["above_temp_ref"]

    above_time_position = config["above_time_position"]
    above_time_font_size = config["above_time_font_size"]
    above_time_duration = config["above_time_duration"]

    labels_graph_size = config["labels_graph_size"]
    title_graph_size = config["title_graph_size"]
    legend_graph_size = config["legend_graph_size"]

    plot_graph_width = config["plot_graph_width"]

    fontweight = config["fontweight"]

    executor_name = config["executor_name"]
    show_executor = config["show_executor"]

    line_style = config["line_style"]

    linestyle_input = config["linestyle_input"]
    markers_input = config["markers_input"]

    fontstyle = config["fontstyle"]

    labelpad_x_title = config["labelpad_x_title"]
    labelpad_y_title = config["labelpad_y_title"]

    first_hour_cut=config["first_hour_cut"]

    #iot
    compare_sensor_1  = config["compare_sensor_1"]
    compare_sensor_2  = config["compare_sensor_2"]

    compare_error_mode = config["compare_error_mode"]
    compare_error_limit = config["compare_error_limit"]
    compare_fill_between = config["compare_fill_between"]

    iot_error_label_position = config["iot_error_label_position"]
    iot_error_line_label_position = config["iot_error_line_label_position"]

    split_labels = config["split_labels"]

    #
    is_ffill_value = config["is_ffill_value"]

    is_only_ai_label_value = config["is_only_ai_label_value"]
    
    # Kiểm tra nếu chưa đổi tên người thực hiện thì không cho xử lý
    if show_executor == True and executor_name == "Sửa lại thành tên người thực hiện":
            raise gr.Error("Vui lòng đổi lại tên người thực hiện")

    # Bắt buộc nhập Enthalpy thủ công khi chạy chế độ DSC
    if process_mode_value == "DSC":
        enthalpy_val = config.get("enthalpy_dsc")
        if enthalpy_val is None or float(enthalpy_val) <= 0:
            raise gr.Error("Vui lòng nhập giá trị Enthalpy (J/g) trong mục DSC Mode Settings!")
    
    clear_files()
    df = None
    grouper = None
    excel_out_path = None
    blynk_zip_file = None

    temp_excel_path = os.path.join(tempfile.gettempdir(), "file_da_xu_ly_xong.xlsx")
    temp_cutting_path = os.path.join(tempfile.gettempdir(), "cutting_file.xlsx")

    dsc_meta = {"sample_name": "", "sample_mass": 1.0}

    # Kiểm tra nếu có file xlsx thì không xử lý
    check_xlsx = 0
    for f in excel_file:
        filename = os.path.basename(f.name)
        if filename.lower().endswith((".xlsx", ".xls")):
            check_xlsx += 1
            continue
    # if check_xlsx == 1:
    #   process_mode_value_data = "XLSX"

    if process_mode_value == "VEEVOX" and check_xlsx == 0:
      try:
        COLUMN_GROUPS = {
            "Door": [
                "Trạng Thái Cửa Kho Đông(magnet_chn2)",
                "Trạng Thái Cửa Kho Đông(DI_1)",
            ],
            "Temperature": [
                "Nhiệt độ kho đông(temperature_chn1)",
                "Nhiệt Độ Kho Lạnh(AI_1)",
            ],
            "Switch": [
                "Trạng Thái Quạt(switch_1)",
                "Trạng Thái Xả Đá(switch_2)",
                "Trạng Thái Máy Nén(switch_3)",
            ],
            "Power": [
                "Điện Năng Tiêu Thụ(EPI)",
                "Công Suất(P)",
                "Điện Năng Tiêu Thụ(EPI_5_1)",
                "Công Suất(P_5_1)",
            ],
        }

        #gr.Info(f"getcwd {os.getcwd()} listdir {os.listdir()}")

        # excel_file là gr.File(file_count="multiple")
        # file_paths = [f.name for f in excel_file]
        # gr.Info(f"file {file_paths}")


        work_dir = os.getcwd()
        csv_paths = []

        for f in excel_file:
            dst = os.path.join(work_dir, os.path.basename(f.name))
            shutil.copy(f.name, dst)
            csv_paths.append(dst)

        grouper = CSVExcelGrouper(
            input_dir=work_dir,
            output_excel="Combined_Data.xlsx",
            column_groups=COLUMN_GROUPS
        )
       # grouper.run_all()
              # Chuẩn hóa excel_file
        # if isinstance(excel_file, list):
        #     if len(excel_file) == 0:
        #         raise gr.Error("Chưa chọn file")
        #     excel_file_single = excel_file[0]
        # else:
        #   excel_file_single = excel_file
        # grouper = CSVExcelGrouper(
        #     input_excel=excel_file_single,
        #     output_excel="Combined_Data.xlsx",
        #     time_col="Time"
        # )

        # grouper.run_all()



        gr.Info(f"Đang xử lý file CSV thành file EXCEL")
        grouper.run_all()
        #gr.Info(f"Đã xử lý xong. Đang đọc file EXCEL")

        if not os.path.exists(grouper.output_excel):
          raise gr.Error("Không tạo được file Excel từ CSV")
        df = pd.read_excel(grouper.output_excel)

      except Exception as e:
        traceback.print_exc()
        raise gr.Error(f"Lỗi xử lý CSV: {type(e).__name__}: {e}")

    else:
      # Chuẩn hóa excel_file
      if isinstance(excel_file, list):
          if len(excel_file) == 0:
              raise gr.Error("Chưa chọn file")
          excel_file_single = excel_file[0]
      else:
          excel_file_single = excel_file

      dsc_meta = {"sample_name": "", "sample_mass": 1.0}
      if process_mode_value == "DSC" and excel_file_single.name.lower().endswith((".txt", ".mdsc")):
          df, s_name, s_mass = parse_sta_txt_to_df(excel_file_single.name)
          dsc_meta = {"sample_name": s_name, "sample_mass": s_mass}
          df.to_excel(temp_excel_path, index=False)
      else:
        try:
              df = pd.read_excel(excel_file_single.name)
              if process_mode_value == "DSC":
                  try:
                      meta_df = pd.read_excel(excel_file_single.name, sheet_name="Metadata")
                      meta_dict = dict(zip(meta_df["Parameter"], meta_df["Value"]))
                      dsc_meta["sample_name"] = str(meta_dict.get("Sample Name", ""))
                      if pd.notna(meta_dict.get("Sample Mass (mg)")):
                          dsc_meta["sample_mass"] = float(meta_dict["Sample Mass (mg)"])
                  except Exception:
                      pass
        except ValueError as e:
              # ... (giữ nguyên phần đọc file .XLS cũ) ...
          if "Excel file format cannot be determined" in str(e):
              gr.Info(f"Đã tìm thấy file .XLS đang chuyển đổi thành file Excel")

              # xử lý theo ý bạn
              try:
                df_p = pd.read_csv(
                    excel_file_single.name,
                    encoding="gbk",          # logger Trung Quốc
                    sep="\t",              # nhiều khoảng trắng
                    skiprows=1,              # bỏ dòng mô tả đầu
                    na_values=["N/A"],       # chuyển N/A → NaN
                    engine="python"
                )
                # ❗ Bỏ cột đầu tiên (cột thứ tự)
                df_p = df_p.iloc[:, 1:]

                # 1. Kết hợp ngày + giờ = datetime
                df_p["datetime"] = pd.to_datetime(
                    df_p["日期"].astype(str) + " " + df_p["时间"].astype(str),
                    errors="coerce"
                )

                df_p = df_p.drop(columns=["日期", "时间"])
                df_p.insert(0, "datetime", df_p.pop("datetime")) # đưa datetime lên đầu

                # 2. Đổi 通道 → sensor
                df_p = df_p.rename(columns=lambda c: re.sub(r"^通道(\d+)$", r"sensor\1", c))

                # 3. Ép kiểu số cho sensor
                sensor_columns = [c for c in df_p.columns if c.startswith("sensor")]

                df_p[sensor_columns] = df_p[sensor_columns].apply(
                    pd.to_numeric, errors="coerce"
                )

                # 4. Out-of-range → NaN
                # df_p[sensor_columns] = df_p[sensor_columns].where(
                #     (df_p[sensor_columns] >= -100) & (df_p[sensor_columns] <= 150)
                # )

                # 5. Đánh dấu cột >70% NaN
                threshold = 0.70
                df_p = df_p.rename(columns={
                    col: f"NaN{col}" if df_p[col].isna().mean() > threshold else col
                    for col in df_p.columns
                })

                # 6. Xuất Excel sạch
                df_p.to_excel(temp_excel_path, index=False)

                # # (Đọc lại)
                # df = pd.read_excel("/content/file_da_xu_ly_xong.xlsx")
                df = df_p
              except Exception as e:
                  raise gr.Error(f"Lỗi xử lý file, vui lòng chọn đúng file .XLS {e}")
                # df = pd.read_excel(file_path)
          else:
              raise gr.Error(f"Lỗi đọc file, vui lòng chọn đúng file Excel")


    if process_mode_value == "VOX Cool":
      try:
        url_def =BLYNK_TOKEN_API+"31"
        url_comp =BLYNK_TOKEN_API+"32"
        url_fan =BLYNK_TOKEN_API+"20"
        url_power =BLYNK_TOKEN_API+"25"
        url_energy =BLYNK_TOKEN_API+"26"

        urls = {
            "def": url_def,
            "comp": url_comp,
            "fan": url_fan,
            "power": url_power,
            "energy": url_energy,
        }
        gr.Info(f"Đang tải file từ Blynk và gộp file")
        df_sheet2 = merge_blynk_pins(urls)
        excel_out_path = merge_into_excel(
                excel_path=excel_file_single.name,
                sheet2_df=df_sheet2
            )
        gr.Success(f"Đã xử lý file từ Blynk xong")

        def zip_blynk_cache():
          tz = ZoneInfo("Asia/Ho_Chi_Minh")
          ts = datetime.datetime.now(tz).strftime("%Y%m%d_%H%M")

          zip_name = f"blynk_csv_backup_{ts}"
          zip_path = shutil.make_archive(
              zip_name,
              "zip",
              "blynk_cache"
          )

          return os.path.abspath(zip_path)

        blynk_zip_file = zip_blynk_cache()
        if not os.path.exists(blynk_zip_file):
          blynk_zip_file = None

        df = pd.read_excel(excel_file_single.name)

      except Exception as e:
        raise gr.Error(f"Lỗi merge Blynk: {e}")

    # ---- Datetime ----
    if df is None or not isinstance(df, pd.DataFrame):
      raise gr.Error("Không có dữ liệu hợp lệ sau khi đọc file")

    if process_mode_value != "DSC":
        try:
            df['datetime'] = pd.to_datetime(df['datetime'], format='mixed')
        except Exception as e:
            try:
                df['datetime'] = pd.to_datetime(df['datetime'], format='%d/%m/%Y %I:%M %p')
            except Exception as e:
                try:
                    df['datetime'] = pd.to_datetime(df['Time'], format='mixed')
                except Exception as e:
                    try:
                        df['datetime'] = pd.to_datetime(df['Datetime'], format='mixed')
                    except Exception as e:
                        raise gr.Error(f"Lỗi đọc cột thời gian: {e}")


    #gr.Info(f"Đang Vẽ biểu đồ")

    try:
        labels = json.loads(labels_json)
    except Exception as e:
        raise gr.Error(f"Lỗi định dạng labels JSON: {e}")
    try:
        labels2 = json.loads(labels2_json)
    except Exception as e:
        raise gr.Error(f"Lỗi định dạng labels2 JSON: {e}")



    image_paths = []
    #file_stub = os.path.splitext(os.path.basename(excel_file.name))[0]
    try:
      file_stub = os.path.splitext(os.path.basename(excel_file_single.name))[0]
    except Exception as e:
      file_stub = os.path.splitext(os.path.basename(grouper.output_excel))[0]

    # ==========================================================
    # 1️⃣ TÁCH CHARGING / DISCHARGING
    # ==========================================================
    if row_start_discharging == 0 or row_start_discharging == 1:
        df_charging = df
    else:
        df_charging = df.iloc[:row_start_discharging]
    # ==========================================================
    # 2️⃣ PARSE LINESTYLE / MARKERS
    # ==========================================================
    try:
      linestyle_list = ast.literal_eval(linestyle_input)
    except Exception as e:
      #gr.Error(f"Lỗi định dạng Line style: {e}")
      linestyle_list =[None]
    try:
      markers_list = ast.literal_eval(markers_input)
    except Exception as e:
      #gr.Error(f"Lỗi định dạng markers: {e}")
      markers_list=[None]

    # ==========================================================
    # ÁP DỤNG CẤU HÌNH MẶC ĐỊNH CHO CHẾ ĐỘ SPEC
    # ==========================================================
    if plot_mode == "SPEC":
        title_graph_size = 20
        labels_graph_size = 16
        legend_graph_size = 16
        labelpad_x_title = 16
        labelpad_y_title = 16
        language = "EN"
        fontweight = "bold"
        charging_title = ""
        fontstyle = "Arial"
        
    # ==========================================================
    # 3️⃣ FONT / STYLE CONFIG
    # ==========================================================

    font_param = build_font_config(
        title_graph_size,
        labels_graph_size,
        legend_graph_size,

        plot_graph_width,

        fontweight,
        fontstyle,

        executor_name,
        show_executor,

        line_style,

        linestyle_list,
        markers_list,

        labelpad_x_title,
        labelpad_y_title,

        above_time_duration,
        dpi_setting,

        split_labels,
    )
    iot_param= build_iot_config(
        compare_sensor_1,
        compare_sensor_2,
        compare_error_mode,
        compare_error_limit,
        compare_fill_between,
        iot_error_label_position,
        iot_error_line_label_position, 
)
    # ==========================================================
    # 4️⃣ PLOT CONFIG
    # ==========================================================
    if is_only_ai_label_value and  plot_mode == "AI":
        scale_temp=1
        mean_time=10
        # Xóa key xActive Import Power (hoặc Active Import Power nếu có) khỏi labels2
        labels2.pop("Active Import Power", None)

    plot_config = build_plot_config(
        labels,
        labels2,

        x_time_type,
        mean_time,

        label_position,

        offset_min,
        offset_max,

        scale_temp,

        x_axis_title,
        y_axis_title,
        x2_axis_title,

        file_stub,

        off_time_value,
        off_time_position,
        off_time_font_size,

        above_temp_ref,
        above_time_position,
        above_time_font_size,

        process_mode_value,

        is_ffill_value,

        iot_param,

        font_param,
        language,

        plot_mode,
    )
    
    mass_override = config["dsc_sample_mass"]
    final_dsc_mass = mass_override if mass_override and mass_override > 0 else dsc_meta["sample_mass"]
    plot_config["dsc_param"] = dict(
        sample_name=dsc_meta["sample_name"],
        sample_mass_mg=final_dsc_mass,
        enable_exo=config["dsc_enable_exo"],
        exo_t_min=config["dsc_exo_min"],
        exo_t_max=config["dsc_exo_max"],
        enable_endo=config["dsc_enable_endo"],
        endo_t_min=config["dsc_endo_min"],
        endo_t_max=config["dsc_endo_max"],
        label_phase=config["label_phase"],
        integration_dsc=config["integration_dsc"],
        enthalpy_dsc=config["enthalpy_dsc"],
        peak_value_dsc=config["peak_value_dsc"],
        origin_point_dsc=config["origin_point_dsc"],
        end_point_dsc=config["end_point_dsc"]
    )
    # ==========================================================
    # 5️⃣ CHỌN CHẾ ĐỘ VẼ
    # ==========================================================

    off_time_mode = 0

    # ==========================================================
    # OFF TIME MODE
    # ==========================================================

    # 0 = không vẽ
    # 1 = OFF
    # 2 = ABOVE TEMP
    # 3 = cả hai

    if process_mode_value not in ["Laboratory", "AI", "DSC"]:
        if off_time_check and above_temp_time_check:
            off_time_mode = 3

        elif off_time_check:
            off_time_mode = 1

        elif above_temp_time_check:
            off_time_mode = 2

    #gr.Info(f"off_time_mode: {off_time_mode}")
    # ==========================================================
    # VẼ CẢ FILE
    # ==========================================================

    if plot_mode in ["Vẽ cả file", "Vẽ cả hai", "SPEC"]:

        if row_start_discharging == 0:
            g_title = charging_title
            mode_name = "Charging"
        else:
            g_title = discharging_title
            mode_name = "Discharging"

        img = ve_bieu_do(
            df=df_charging,
            graph_title=g_title,
            mode_label=mode_name,
            off_time_mode=off_time_mode,
            config=plot_config
        )
        image_paths.append(img)

    # ==========================================================
    # VẼ THEO NGÀY
    # ==========================================================

    if plot_mode in ["Vẽ Theo ngày (Each day)", "Vẽ cả hai"]:

        df_charging = df_charging.reset_index(drop=True)
        df_charging["date"] = df_charging["datetime"].dt.date

        for ngay, df_ngay in df_charging.groupby("date"):
            df_ngay = df_ngay.copy()
            df_ngay.drop(columns="date", inplace=True)

            # ==============================================
            # TITLE
            # ==============================================
            if row_start_discharging == 0:
                graph_title = f"{charging_title} - {ngay}"
                mode_label = f"Charging_{ngay}"
            else:
                graph_title = f"{discharging_title} - {ngay}"
                mode_label = f"Discharging_{ngay}"

            # ==============================================
            # PLOT
            # ==============================================

            img = ve_bieu_do(
                df=df_ngay,
                graph_title=graph_title,
                mode_label=mode_label,
                off_time_mode=off_time_mode,
                config=plot_config
            )
            image_paths.append(img)

    if plot_mode =="Vẽ theo số giờ đầu":
        df_time_cut = cut_df_by_hours(
            df_charging,
            hours=first_hour_cut
        )
        img = ve_bieu_do(
            df=df_time_cut,
            graph_title=charging_title,
            mode_label="Charging",
            off_time_mode=off_time_mode,
            config=plot_config
        )
        image_paths.append(img)
        df_time_cut.to_excel(temp_cutting_path, index=False)
    
    # ==========================================================
    # VẼ THEO TỪNG PHÂN ĐOẠN MODE (AI)
    # ==========================================================
    # if plot_mode == "AI":
    #     # Xác định cột thời gian đang có trong DataFrame
    #     time_col = "datetime" if "datetime" in df_charging.columns else "Time"

    #     # Lấy danh sách các phân đoạn mode
    #     segments = split_data_by_mode_segments(df_charging, time_col=time_col)

    #     for seg in segments:
    #         # Lọc dữ liệu thuộc khoảng thời gian của từng mode
    #         df_seg = df_charging[
    #             (df_charging[time_col] >= seg["start_time"]) & 
    #             (df_charging[time_col] <= seg["end_time"])
    #         ].copy()

    #         if df_seg.empty:
    #             continue

    #         # Tên biểu đồ lấy theo tiêu đề slide (seg['title'])
    #         graph_title = seg["title"]
    #         mode_label = f"Mode_{seg['mode']}_{seg['start_time'].strftime('%Y%m%d_%H%M%S')}"

    #         img = ve_bieu_do(
    #             df=df_seg,
    #             graph_title=graph_title,
    #             mode_label=mode_label,
    #             off_time_mode=off_time_mode,
    #             config=plot_config
    #         )
    #         image_paths.append(img)
    if plot_mode == "AI":
        # Xác định cột thời gian đang có trong DataFrame
        time_col = "datetime" if "datetime" in df_charging.columns else "Time"

        # Lấy danh sách các phân đoạn mode
        segments = split_data_by_mode_segments(df_charging, time_col=time_col)

        for seg in segments:
            # Lọc dữ liệu thuộc khoảng thời gian của từng mode
            df_seg = df_charging[
                (df_charging[time_col] >= seg["start_time"]) & 
                (df_charging[time_col] <= seg["end_time"])
            ].copy()

            if df_seg.empty:
                continue

            # Tạo bản copy config riêng cho từng segment
            seg_plot_config = dict(plot_config)
            seg_labels2 = dict(plot_config["labels2"])

            # Kiểm tra nếu là chế độ xả (Mode 3) thì xóa Compressor và Defrost
            if seg["mode"] == 3:
                # Xóa các key máy nén và xả đá
                keys_to_remove = [
                    "Compressor", 
                    "Defrost",
                    "s2 - Heater(switch_2)", 
                    "s3 - SV(switch_3)",
                    "Trạng Thái Xả Đá(switch_2)", 
                    "Trạng Thái Máy Nén(switch_3)",
                    "y0", 
                    "y2"
                ]
                for k in keys_to_remove:
                    seg_labels2.pop(k, None)

            seg_plot_config["labels2"] = seg_labels2

            # Tên biểu đồ lấy theo tiêu đề slide (seg['title'])
            graph_title = seg["title"]
            mode_label = f"Mode_{seg['mode']}_{seg['start_time'].strftime('%Y%m%d_%H%M%S')}"

            img = ve_bieu_do(
                df=df_seg,
                graph_title=graph_title,
                mode_label=mode_label,
                off_time_mode=off_time_mode,
                config=seg_plot_config
            )
            image_paths.append(img)
    
    # ==========================================================
    # 6️⃣ ZIP EXPORT
    # ==========================================================
    zip_path = None
    if image_paths:
      if len(image_paths) == 1:
            # Chỉ 1 file → trả thẳng PNG
            zip_path = image_paths[0]
      else: # nhiều file thì nén tạo 1 file zip
        zip_path = f"{file_stub}_charts.zip"
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zipf:
            for img in image_paths:
                zipf.write(img, arcname=os.path.basename(img))

    if image_paths:
        gr.Success(f"Vẽ thành công {len(image_paths)} biểu đồ")
    else:
        raise gr.Error("Không có biểu đồ nào được tạo")

    # ==========================================================
    # 7️⃣ POWERPOINT (OPTIONAL)
    # ==========================================================
    ppt_path = None

    if save_ppt and image_paths:
          ppt_path = images_to_pptx_from_paths(
              image_paths=image_paths,
              output_path=f"{file_stub}.pptx",
              add_title=True
          )

    # ==========================================================
    # 8️⃣ EXCEL FILE (REQUIREMENT)
    # ==========================================================
    if check_xlsx == 0 and grouper is not None:
        excel_out_path = os.path.abspath(grouper.output_excel)
        if not os.path.exists(excel_out_path):
            gr.Info("File Excel output chưa được tạo")
            excel_out_path = None
    else:
        excel_out_path = temp_excel_path
        if not os.path.exists(temp_excel_path):
            excel_out_path = None

    if plot_mode == "Vẽ theo số giờ đầu":
        excel_out_path = temp_cutting_path
       
 except Exception as e:
    raise gr.Error(f"Lỗi run plot {e}")

 return image_paths, ppt_path, zip_path, excel_out_path,blynk_zip_file


# ===================== GRADIO UI =====================
with gr.Blocks(title="Thermal Experiment Plotter"
                    ) as demo:
    
               # ,css=""".gradio-container {
               #          max-width: 1300px;
               #          margin: auto;
               #      } """
    
    gr.Markdown("## 📊 Thermal Experiment Visualization - VOX Cool")
    with gr.Tabs():
      # ===== TAB 1 =====
      with gr.Tab("📊 Plot Thermal Data"):
        with gr.Row():
            #excel_file = gr.File(label="Upload Excel (.xlsx)")
            excel_file = gr.File(
                label="Upload data files (.xlsx, .xls, .csv, .txt, .mdsc)",
                file_types=[".xlsx", ".xls", ".csv", ".txt", ".mdsc"],
                file_count="multiple"
            )
            row_start = gr.Number(label="Row start discharging (0 = only charging, 1 = only discharging)", minimum=0,value=0)

        with gr.Row():
            x_type = gr.Radio(
                ["Minutes", "Hours", "Datetime"],
                label="X-axis time format",
                value=x_type_setting
            )
            mean_time = gr.Number(label="Mean time (Minutes)",
                                  minimum=0,
                                  value=5)
            process_mode = gr.Radio(
            ["Laboratory", "VOX Cool", "VEEVOX","IoT","AI", "DSC"],
            value=process_mode_setting,
            label="Chế độ xử lý dữ liệu"
        )

        with gr.Row():
            # offset_min = gr.Slider(-50, 50, value=-999, label="Temp Min Limit")
            # offset_max = gr.Slider(-50, 50, value=-999, label="Temp Max Limit")
            offset_min = gr.Number(value=-999, label="Temp Min Limit")
            offset_max = gr.Number(value=-999, label="Temp Max Limit")
            scale_temp = gr.Slider(0.1, 20, value=5, step=0.1, label="Temperature Scale")

        charging_title = gr.Textbox(
            value="BIỂU ĐỒ THÍ NGHIỆM",
            label="Charging chart title"
        )
        discharging_title = gr.Textbox(
            value="DISCHARGING CHART",
            label="Discharging chart title"
        )
        with gr.Row():
            executor_name = gr.Textbox(
                value="Sửa lại thành tên người thực hiện",
                label="Tên người thực hiện"
            )
            first_hour_cut = gr.Number(value=0, label="Số giờ đầu tiên muốn cắt")

        with gr.Row():
          plot_mode = gr.Radio(
            ["Vẽ cả file", "Vẽ Theo ngày (Each day)", "Vẽ cả hai","Vẽ theo số giờ đầu","AI","SPEC"],
            value="Vẽ cả file",
            label="Chế độ vẽ biểu đồ"
        )
          label_position = gr.Radio(
                ["upper left", "upper right","lower left", "lower right","best"],
                label="Label position",
                value="best"
            )
          
        labels_input = gr.Textbox(
          label="Sensor labels (JSON)",
          lines=10,
          value=labels_input_setting
    )   

        off_time_check = gr.Checkbox(label="Tính thời gian OFF (Không áp dụng cho Laboratory và ngoài Datetime)", value=True)
        above_temp_time_check = gr.Checkbox(label="Tính thời gian Nhiệt độ trên ngưỡng (Không áp dụng cho Laboratory)", value=False)
        save_ppt = gr.Checkbox(label="Export PowerPoint (.pptx)", value=False)
        show_executor = gr.Checkbox(label="Hiển thị người thực hiện", value=show_executor_setting)
        line_style = gr.Checkbox(label="Line style", value=False)
                

        with gr.Accordion("⚙ Advanced Settings", open=False):
            with gr.Row():
              x_axis_title = gr.Textbox(
                  value="Default",
                  label="X left axis title"
              )
              x2_axis_title = gr.Textbox(
                value="Default", #Công suất (KW) và Trạng thái hoạt động  #Power (KW) and Operation status
                label="X right axis title"
              )
            y_axis_title = gr.Textbox(
                value="Default", # Tự chọn theo Language: VI/EN
                label="Y axis title"
            )
            with gr.Row():
                split_labels = gr.Checkbox(label="Chia đôi labels", value=False)
                is_ffill_value = gr.Checkbox(label="Lấp ô dữ liệu trống", value=True)
                is_only_ai_label_value = gr.Checkbox(label="Chỉ vẽ label AI", value=True)

            with gr.Row("Labels Setting"):
                title_graph_size = gr.Number(
                      label="Title Graph size",
                      minimum=1,
                      value=16 )
                labels_graph_size = gr.Number(
                      label="Labels Graph size",
                      minimum=1,
                      value=12 )
                legend_graph_size = gr.Number(
                      label="Legend Graph size",
                      minimum=1,
                      value=12 )
                labelpad_x_title = gr.Number(
                      label="Labelpad X title",
                      minimum=0,
                      value=15 )
                labelpad_y_title= gr.Number(
                      label="Labelpad Y title",
                      minimum=0,
                      value=15 )
                plot_graph_width = gr.Number(
                      label="Plot Graph width",
                      minimum=1,
                      value=2.5 )
                
            
            with gr.Row():
                fontstyle = gr.Radio(
                    ["DejaVu Sans", "Times New Roman","Arial"],
                    label="Font Style",
                    value="Times New Roman")
                fontweight = gr.Radio(
                    ["bold", "normal"],
                    label="Fontweight",
                    value="normal")
                language = gr.Radio(
                    ["VI", "EN"],
                    label="Language",
                    value="VI")
            # off_time_position = gr.Number(label="OFF time label position",
            #                       minimum=0,
            #                       value=0.25)
            with gr.Row("OFF Time Setting"):
              off_time_value = gr.Number(
                      label="OFF time value",
                      minimum=1,
                      value=30 )
              off_time_position = gr.Slider(0, 1, value=0.25, step=0.01, label="OFF time label position")
              off_time_font_size = gr.Number(
                      label="OFF time font size",
                      minimum=1,
                      value=12 )
            with gr.Row("Above Temperature Time Setting"):
              above_temp_ref = gr.Number(
                      label="Above Temperature Reference",
                      value=-18 )
              above_time_position = gr.Slider(0, 1, value=0.54, step=0.01, label="Above Temp. Label position")
              above_time_font_size = gr.Number(
                      label="Above Temperature time font size",
                      minimum=1,
                      value=11 )
              above_time_duration = gr.Number(
                      label="Above Temp. min duration time",
                      minimum=1,
                      value=10 )

            labels2_input = gr.Textbox(
              label="Sensor labels 2 (JSON)",
              lines=17,
              value="""{
                    "Trạng Thái Cửa Kho Đông(magnet_chn2)":"Cửa kho đông",
                    "Trạng Thái Cửa Kho Đông(DI_1)":"Cửa kho đông",
                    "power_consumption": "Power Consumption",
                    "s1 - Fan(switch_1)": "Chu trình chạy quạt",
                    "s2 - Heater(switch_2)": "Chu trình chạy xả đá",
                    "s3 - SV(switch_3)": "Chu trình chạy máy nén",
                    "Compressor": "Chu trình chạy máy nén",
                    "Fan": "Chu trình chạy quạt",
                    "Defrost": "Chu trình chạy xả đá",
                    "Active Import Power": "Công suất tiêu thụ",
                    "Daily consumption": "Công suất tiêu thụ",
                    "Total Power(P)": "Công suất tiêu thụ",
                    "Công Suất(P)": "Công suất tiêu thụ",
                    "Công Suất(P_5_1)": "Công suất tiêu thụ",
                    "Trạng Thái Quạt(switch_1)": "Chu trình chạy quạt",
                    "Trạng Thái Xả Đá(switch_2)": "Chu trình chạy xả đá",
                    "Trạng Thái Máy Nén(switch_3)": "Chu trình chạy máy nén",
                    "xĐiện Năng Tiêu Thụ(EPI_5_1)":"Điện Năng Tiêu Thụ",
                    "y0": "Chu trình chạy máy nén",
                    "y1": "Chu trình chạy quạt",
                    "y2": "Chu trình chạy xả đá"
              }"""
        )
            linestyle_input = gr.Textbox(
              label="Line style (TEXT)",
              lines=1,
              value=""""--","--","-","-","-","-","--",":"  """
                )
            markers_input = gr.Textbox(
              label="Markers (TEXT)",
              lines=1,
              value=""""None", "None", "None", "x", "None", "*", "None", "None", "+"    """
        )
            dpi_setting = gr.Number(
                      label="DPI Setting",
                      minimum=1,
                      value=300 )

        with gr.Accordion("⚙ IoT Mode Settings", open=False):
            compare_sensor_1 = gr.Textbox(
                value="sensor1",   
                label="Comparing sensor 1"
              )
            compare_sensor_2 = gr.Textbox(
                value="sensor2",   
                label="Comparing sensor 2"
              )
            compare_fill_between = gr.Checkbox(label="Fill between", value=True)
            compare_error_mode = gr.Radio(
                ["signed", "absolute"],
                value="signed",
                label="Comparing error mode"
            )
            compare_error_limit = gr.Slider(-50, 50, value=1.0, label="Comparing error limit")
            iot_error_label_position = gr.Radio(
                ["best","upper left", "upper right","lower left", "lower right"],
                label="IoT Error Label position",
                value="best"
            )
            iot_error_line_label_position = gr.Radio(
                ["best","upper left", "upper right","lower left", "lower right"],
                label="IoT Error Line Label position",
                value="best"
            )
        with gr.Accordion("🔬 DSC Mode Settings (Peak & Enthalpy)", open=False):
            dsc_sample_mass = gr.Number(value=0, label="Sample Mass (mg) [0 = tự đọc từ file .mdsc hoặc .txt]")
            label_phase = gr.Textbox(
                          label="Label for Phase",
                          lines=1,
                          value="Melting Phase"
                    )
            integration_dsc = gr.Number(value=0, label="Integration")
            enthalpy_dsc = gr.Number(
                value=None,
                label="Enthalpy (J/g) * [Bắt buộc nhập thủ công]"
            )
            peak_value_dsc = gr.Number(value=0, label="Peak Value")
            origin_point_dsc = gr.Number(value=0, label="Origin Point")
            end_point_dsc = gr.Number(value=0, label="End Point")

            with gr.Row():
                dsc_enable_exo = gr.Checkbox(label="Tính đỉnh Tỏa nhiệt (Exothermic)", value=False)
                dsc_exo_min = gr.Number(value=0, label="Exo Temp Min (°C) [0 = Tự động]")
                dsc_exo_max = gr.Number(value=0, label="Exo Temp Max (°C) [0 = Tự động]")
            with gr.Row():
                dsc_enable_endo = gr.Checkbox(label="Tính đỉnh Thu nhiệt (Endothermic)", value=True)
                dsc_endo_min = gr.Number(value=0, label="Endo Temp Min (°C) [0 = Tự động]")
                dsc_endo_max = gr.Number(value=0, label="Endo Temp Max (°C) [0 = Tự động]")


        run_btn = gr.Button("🚀 Run")

        gallery = gr.Gallery(label="Charts",height=700 , columns=1)
        png_zip = gr.File(label="Download Charts (PNG/ZIP)")
        output_excel_file = gr.File(label="Download Excel")
        ppt_file = gr.File(label="Download PPTX")
        blynk_zip_file = gr.File(label="Download Blynk CSV data")

        PLOT_INPUTS = {
            "excel_file": excel_file,
            "row_start": row_start,
            "plot_mode": plot_mode,
            "x_type": x_type,
            "mean_time": mean_time,
            "label_position": label_position,
            "offset_min": offset_min,
            "offset_max": offset_max,
            "scale_temp": scale_temp,
            "charging_title": charging_title,
            "discharging_title": discharging_title,
            "save_ppt": save_ppt,
            "labels_input": labels_input,
            "labels2_input": labels2_input,
            "x_axis_title": x_axis_title,
            "y_axis_title": y_axis_title,
            "x2_axis_title": x2_axis_title,
            "process_mode": process_mode,
            "off_time_value": off_time_value,
            "off_time_position": off_time_position,
            "off_time_font_size": off_time_font_size,
            "off_time_check": off_time_check,
            "above_temp_time_check": above_temp_time_check,
            "above_temp_ref": above_temp_ref,
            "above_time_position": above_time_position,
            "above_time_font_size": above_time_font_size,
            "above_time_duration": above_time_duration,
            "labels_graph_size": labels_graph_size,
            "title_graph_size": title_graph_size,
            "legend_graph_size": legend_graph_size,
            "plot_graph_width": plot_graph_width,
            "fontweight": fontweight,
            "executor_name": executor_name,
            "show_executor": show_executor,
            "line_style": line_style,
            "linestyle_input": linestyle_input,
            "markers_input": markers_input,
            "fontstyle": fontstyle,
            "language": language,
            "dpi_setting": dpi_setting,
            "labelpad_x_title": labelpad_x_title,
            "labelpad_y_title": labelpad_y_title,

            "first_hour_cut":first_hour_cut,

            "compare_sensor_1": compare_sensor_1,
            "compare_sensor_2": compare_sensor_2,

            "compare_error_mode": compare_error_mode,
            "compare_error_limit": compare_error_limit,
            "compare_fill_between": compare_fill_between,

            "iot_error_label_position":iot_error_label_position,
            "iot_error_line_label_position":iot_error_line_label_position,

            "split_labels":split_labels,
            "is_ffill_value":is_ffill_value,
            "is_only_ai_label_value":is_only_ai_label_value,

            "dsc_sample_mass": dsc_sample_mass,
            "dsc_enable_exo": dsc_enable_exo,
            "dsc_exo_min": dsc_exo_min,
            "dsc_exo_max": dsc_exo_max,
            "dsc_enable_endo": dsc_enable_endo,
            "dsc_endo_min": dsc_endo_min,
            "dsc_endo_max": dsc_endo_max,
            "label_phase":label_phase,
            "integration_dsc": integration_dsc,
            "enthalpy_dsc": enthalpy_dsc,
            "peak_value_dsc": peak_value_dsc,
            "origin_point_dsc": origin_point_dsc,
            "end_point_dsc": end_point_dsc,

        }
        plot_config_state = gr.State()
        run_btn.click(
            fn=collect_plot_inputs,
            inputs=list(PLOT_INPUTS.values()),
            outputs=plot_config_state
        ).then(
            fn=run_plot,
            inputs=plot_config_state,
            outputs=[
                gallery,
                ppt_file,
                png_zip,
                output_excel_file,
                blynk_zip_file
            ]
        )

        
      # ===== TAB 2 =====
      with gr.Tab("📈 Analyst"):
        build_stats_tab()
        # ===== TAB 3 =====
      try:
        with gr.Tab("⚡ Energy"):
          build_consumption_tab()
      except:
        print("No energy tab")
      try:
            with gr.Tab("📈 Graph cost"):
              build_graph_cost_tab()
      except:
            print("No graph cost tab")

demo.launch() 