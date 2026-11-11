import os
import re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from PIL import Image
import pandas as pd

import gradio as gr
import math
import datetime
import numpy as np
import matplotlib.pyplot as plt
import matplotlib as mpl
import matplotlib.dates as mdates

from types import SimpleNamespace
from zoneinfo import ZoneInfo
from matplotlib.ticker import MaxNLocator

def images_to_pptx_from_paths(
    image_paths,
    output_path,
    add_title=False,
    title_regex=r"(\d{4})-(\d{2})-(\d{2})", # r"Charging\s+(\d{4})-(\d{2})-(\d{2})",
    default_title="BIỂU ĐỒ",
):
    """
    Tạo PowerPoint từ danh sách đường dẫn ảnh.

    Parameters
    ----------
    image_paths : list[str]
        Danh sách path ảnh
    output_path : str
        File pptx xuất ra
    add_title : bool
        Có thêm tiêu đề theo tên file hay không
    """

    if not image_paths:
        raise ValueError("image_paths rỗng")

    prs = Presentation()
    slide_width = prs.slide_width
    slide_height = prs.slide_height
    title_height = Inches(1.0)

    for img in image_paths:
        if not os.path.exists(img):
            continue

        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # ===== Title (optional) =====
        if add_title:
            match = re.search(title_regex, os.path.basename(img))
            if match:
                y, m, d = match.groups()
                title_text = f"NGÀY {d}/{m}/{y}"
            else:
                title_text = default_title

            title_box = slide.shapes.add_textbox(
                Inches(0), Inches(0.2), slide_width, title_height
            )
            tf = title_box.text_frame
            tf.text = title_text
            p = tf.paragraphs[0]
            p.font.bold = True
            p.font.size = Pt(28)
            p.alignment = PP_ALIGN.CENTER

        # ===== Image =====
        with Image.open(img) as im:
            img_w, img_h = im.size

        max_w = slide_width
        max_h = slide_height - (title_height if add_title else 0)

        img_ratio = img_w / img_h
        slide_ratio = max_w / max_h

        if img_ratio > slide_ratio:
            display_w = max_w
            display_h = max_w / img_ratio
        else:
            display_h = max_h
            display_w = max_h * img_ratio

        left = (slide_width - display_w) / 2
        top = (
            title_height if add_title else Inches(0)
        ) + (max_h - display_h) / 2

        slide.shapes.add_picture(
            img, left, top, width=display_w, height=display_h
        )

    prs.save(output_path)
    return output_path


def extract_off_periods(
    df_raw,
    power_threshold=1,
    min_duration_min=10,
    power_cols=("Công Suất(P)", "Total Power(P)", "Daily consumption", "Công Suất(P_5_1)"),
    state_cols=("sub_label", "Compressor", "Trạng Thái Máy Nén(switch_3)", "s3 - SV(switch_3)"),
):
    """Xác định khoảng OFF bằng trạng thái máy nén, fallback công suất.

    Ưu tiên cột trạng thái có dữ liệu 0/1: sub_label > Compressor > VEEVOX switch_3.
    Ô trạng thái trống giữ nguyên trạng thái gần nhất, không giới hạn thời gian.
    OFF kết thúc tại timestamp ON tiếp theo. Nếu chưa có ON, khoảng OFF
    được tính đến timestamp cuối của dữ liệu (incomplete=True).

    Nếu không có cột trạng thái hợp lệ, sử dụng thuật toán công suất cũ:
    OFF khi công suất < power_threshold, kết thúc ở mẫu OFF cuối.
    """
    if df_raw.empty:
        return []
    if not isinstance(df_raw.index, pd.DatetimeIndex):
        raise ValueError("Dữ liệu tính OFF cần DatetimeIndex")

    df = df_raw.sort_index(kind="stable").copy()
    df = df.loc[~df.index.isna()]
    if df.empty:
        return []

    # Ưu tiên cột trạng thái máy nén có ít nhất một giá trị hợp lệ.
    state_col = None
    state = None
    for col in state_cols:
        if col not in df.columns:
            continue
        candidate = pd.to_numeric(df[col], errors="coerce")
        candidate = candidate.where(candidate.isin([0, 1]))
        if candidate.notna().any():
            state_col = col
            state = candidate.ffill()
            break

    if state_col is not None:
        is_off = state.eq(0)
        off_periods = []
        start = None
        prev_off = False

        for timestamp, off in zip(df.index, is_off):
            off = bool(off)
            if off and not prev_off:
                start = timestamp
            elif not off and prev_off and start is not None:
                duration_min = (timestamp - start).total_seconds() / 60
                if duration_min >= min_duration_min:
                    off_periods.append({
                        "start": start,
                        "end": timestamp,
                        "duration_min": duration_min,
                        "incomplete": False,
                        "source": state_col,
                    })
                start = None
            prev_off = off

        if prev_off and start is not None:
            end = df.index[-1]
            duration_min = (end - start).total_seconds() / 60
            if duration_min >= min_duration_min:
                off_periods.append({
                    "start": start,
                    "end": end,
                    "duration_min": duration_min,
                    "incomplete": True,
                    "source": state_col,
                })
        return off_periods

    power_col = next((col for col in power_cols if col in df.columns), None)
    if power_col is None:
        raise ValueError(
            "Không tìm thấy cột trạng thái máy nén hợp lệ "
            "(sub_label/Compressor/switch_3) hoặc cột công suất hỗ trợ. "
            f"Các cột có trong file: {list(df.columns)[:30]}"
        )

    # Tương thích với phương pháp công suất hiện có.
    df = df.ffill()
    power = pd.to_numeric(df[power_col], errors="coerce")
    df["is_off"] = power < power_threshold
    df["grp"] = (df["is_off"] != df["is_off"].shift()).cumsum()

    off_periods = []
    for _, g in df[df["is_off"]].groupby("grp"):
        start = g.index[0]
        end = g.index[-1]
        duration_min = (end - start).total_seconds() / 60
        if duration_min >= min_duration_min:
            off_periods.append({
                "start": start,
                "end": end,
                "duration_min": duration_min,
                "source": power_col,
            })
    return off_periods

def plot_off_time_from_raw(
    ax,
    off_periods,
    df_raw,
    x_time_type,
    off_time_position,
    off_time_font_size
):
    if not off_periods:
        return

    ymin, ymax = ax.get_ylim()
    y_text = ymin + off_time_position * (ymax - ymin)

    t0 = df_raw.index[0]

    for p in off_periods:
        mid_time = p["start"] + (p["end"] - p["start"]) / 2
        dur_min = int(round(p["duration_min"]))

        # ===== X PHẢI CÙNG KIỂU VỚI BIỂU ĐỒ =====
        if x_time_type in (0, "Minutes"):      # Minutes
            x = (mid_time - t0).total_seconds() / 60
        elif x_time_type in (1, "Hours"):    # Hours
            x = (mid_time - t0).total_seconds() / 3600
        else:                     # DateTime
            x = mid_time

        h = dur_min // 60
        m = dur_min % 60
        label = f"{h}h{m:02d}p" if h > 0 else f"{m}p"
        label = f"OFF\n{label}"

        ax.text(
            x,
            y_text,
            label,
            ha="center",
            va="bottom",
            fontsize=off_time_font_size,
            fontweight="bold",
            color="red",
            zorder=100,
            bbox=dict(facecolor="white", alpha=0.75, edgecolor="none"),
            clip_on=True,
        )


def extract_temp_above_periods(
    df_raw,
    temp_col,
    threshold=-18,
    min_duration_min=1,
):
    """
    Trả về danh sách các khoảng nhiệt độ > threshold
    từ lúc vượt ngưỡng đến khi hạ xuống lại

    Returns
    -------
    list of dict:
        {start, end, duration_min}
    """

    df_raw = df_raw.ffill()

    if df_raw.empty:
        print("❌ Không có dữ liệu")
        return []

    if temp_col not in df_raw.columns:
        raise ValueError(f"Không tìm thấy cột nhiệt độ: {temp_col}")

    df = df_raw.copy()

    # ===== ĐIỀU KIỆN NHIỆT ĐỘ =====
    df["is_above"] = df[temp_col] > threshold

    # ===== TẠO GROUP GIỐNG OFF =====
    df["grp"] = (df["is_above"] != df["is_above"].shift()).cumsum()

    periods = []

    for _, g in df[df["is_above"]].groupby("grp"):
        start = g.index[0]
        end = g.index[-1]
        dur_min = (end - start).total_seconds() / 60

        if dur_min >= min_duration_min:
            periods.append({
                "start": start,
                "end": end,
                "duration_min": dur_min
            })

    return periods
def plot_temp_above_time_from_raw(
    ax,
    temp_periods,
    df_raw,
    x_time_type,
    label_position=0.05,
    font_size=10,
    threshold=-18,
):
    if not temp_periods:
        return

    ymin, ymax = ax.get_ylim()
    y_text = ymin + label_position * (ymax - ymin)

    t0 = df_raw.index[0]

    for p in temp_periods:
        mid_time = p["start"] + (p["end"] - p["start"]) / 2
        dur_min = int(round(p["duration_min"]))

        # ===== PHẢI CÙNG HỆ TRỤC X =====
        if x_time_type in (0, "Minutes"):      # Minutes
            x = (mid_time - t0).total_seconds() / 60
        elif x_time_type in (1, "Hours"):    # Hours
            x = (mid_time - t0).total_seconds() / 3600
        else:                     # DateTime
            x = mid_time

        h = dur_min // 60
        m = dur_min % 60
        time_label = f"{h}h{m:02d}p" if h > 0 else f"{m}p"

        label = f"> {threshold}°C\n{time_label}"

        ax.text(
            x,
            y_text,
            label,
            ha="center",
            va="bottom",
            fontsize=font_size,
            fontweight="bold",
            color="darkred",
            zorder=100,
            bbox=dict(facecolor="white", alpha=0.75, edgecolor="none"),
            clip_on=True,
        )

def add_18line_column(
    df,
    col_name: str = "18line",
    value: float = -18,
    inplace: bool = False,
):
    """
    Thêm cột đường nhiệt độ cố định (mặc định -18°C)

    Parameters
    ----------
    df : pandas.DataFrame
    col_name : str
        Tên cột (mặc định '18line')
    value : float
        Giá trị cố định cho toàn bộ cột (mặc định -18)
    inplace : bool
        True  -> sửa trực tiếp df
        False -> trả về bản copy

    Returns
    -------
    pandas.DataFrame
    """

    if not inplace:
        df = df.copy()

    df[col_name] = value
    return df


def draw_ex(ax, file_path,drawer_text):
    from datetime import datetime, timezone, timedelta
    import socket
    import getpass
      # Điền ngày tháng
  # Ngày hiện tại
  # === Thêm ngày & tên file ngay trên biểu đồ ===

    # Tạo timezone GMT+7
    tz = timezone(timedelta(hours=7))
    # Lấy thời gian hiện tại theo GMT+7
    today = datetime.now(tz).strftime("%d/%m/%Y %H:%M:%S")
    basename = os.path.basename(file_path)
    #ax = plt.gca()
    # Ngày ở góc trái dưới
    ax.text(-0.15, -0.20, today, transform=ax.transAxes,
            ha='left', va='bottom', fontsize=9, fontweight='bold')
    # Tên file ở góc phải trên
    ax.text(1.15, 1.19, basename, transform=ax.transAxes,
            ha='right', va='top', fontsize=9, fontweight='bold')
    # Tên người thực hiện
    ax.text(1.15, -0.20, f"Người thực hiện: {drawer_text}",
    transform=ax.transAxes,
    ha='right', va='bottom',
    fontsize=9, fontweight='bold',
    bbox=dict(boxstyle="round,pad=0.2", edgecolor='none', facecolor='white', alpha=0.6))


def draw_comparison_chart_sensor(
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
    iot_cfg = SimpleNamespace(**cfg.iot_param)

    labels = cfg.labels

    x_time_type = cfg.x_time_type
    mean_time = cfg.mean_time

    label_position = cfg.label_position

    offset_temp_min = cfg.offset_min
    offset_temp_max = cfg.offset_max
    scale_temp = cfg.scale_temp

    x_axis_title = cfg.x_axis_title
    y_axis_title = cfg.y_axis_title

    file_stub = cfg.file_stub

    # =====================================================
    # CONFIG RIÊNG CHO SO SÁNH SENSOR
    # =====================================================
    compare_sensor_1 = getattr(iot_cfg, "compare_sensor_1", None)
    compare_sensor_2 = getattr(iot_cfg, "compare_sensor_2", None)

    compare_error_mode = getattr(iot_cfg, "compare_error_mode", "signed")
    compare_error_limit = getattr(iot_cfg, "compare_error_limit", None)
    compare_fill_between = getattr(iot_cfg, "compare_fill_between", True)

    iot_error_label_position = getattr(iot_cfg, "iot_error_label_position", "best")
    iot_error_line_label_position = getattr(iot_cfg, "iot_error_line_label_position", "best")

    # =====================================================
    # FONT / STYLE PARAM
    # =====================================================
    mpl.rcParams["font.family"] = font_ps.fontstyle

    front_size_label = font_ps.label_size
    front_size_title = font_ps.title_size
    front_size_legend = font_ps.legend_size

    plot_graph_width_def = font_ps.plot_width

    fontweight_def = font_ps.fontweight

    labelpad_x_title = font_ps.labelpad_x_title
    labelpad_y_title = font_ps.labelpad_y_title

    executor_name = font_ps.executor_name
    show_executor = font_ps.show_executor

    # =====================================================
    # CHECK CONFIG
    # =====================================================
    if compare_sensor_1 is None or compare_sensor_2 is None:
        raise gr.Error("Thiếu compare_sensor_1 hoặc compare_sensor_2 trong config.")

    if compare_sensor_1 not in df.columns:
        raise gr.Error(f"Không tìm thấy cột compare_sensor_1: {compare_sensor_1}")

    if compare_sensor_2 not in df.columns:
        raise gr.Error(f"Không tìm thấy cột compare_sensor_2: {compare_sensor_2}")

    # =====================================================
    # PREPARE DATA
    # =====================================================
    df = df.ffill()

    df = df.sort_values("datetime").copy()
    df = df.set_index("datetime")

    if mean_time == 0:
        df_resampled = df
    else:
        df_resampled = df.resample(f"{mean_time}T").mean(numeric_only=True)

    df_resampled["phút"] = (
        df_resampled.index - df_resampled.index[0]
    ).total_seconds() / 60

    df_resampled["giờ"] = df_resampled["phút"] / 60

    # =====================================================
    # X AXIS DATA
    # =====================================================
    x_axis_title_default = ""

    if x_time_type == "Minutes":
        x_data = df_resampled["phút"]
        x_axis_title_default = "Thời gian (Phút)"

    elif x_time_type == "Hours":
        x_data = df_resampled["giờ"]
        x_axis_title_default = "Thời gian (Giờ)"

    else:
        x_data = df_resampled.index
        x_axis_title_default = "Thời gian"

    # =====================================================
    # SENSOR DATA
    # =====================================================
    temp_1 = df_resampled[compare_sensor_1]
    temp_2 = df_resampled[compare_sensor_2]

    sensor_1_label = labels.get(compare_sensor_1, compare_sensor_1)
    sensor_2_label = labels.get(compare_sensor_2, compare_sensor_2)

    signed_error = temp_1 - temp_2

    if compare_error_mode == "absolute":
        error_data = signed_error.abs()
        error_label = f"Sai số tuyệt đối |{sensor_1_label} - {sensor_2_label}|"
        error_y_label = "Sai số tuyệt đối (°C)"
    else:
        error_data = signed_error
        error_label = f"Sai số = {sensor_1_label} - {sensor_2_label}"
        error_y_label = "Sai số (°C)"

    avg_error = signed_error.mean()
    mae = signed_error.abs().mean()
    rmse = np.sqrt(np.mean(signed_error ** 2))
    max_abs_error = signed_error.abs().max()

    # =====================================================
    # FIGURE
    # =====================================================
    fig, (ax1, ax_error) = plt.subplots(
        2,
        1,
        figsize=(14, 9),
        sharex=True,
        gridspec_kw={"height_ratios": [2.2, 1]},
        constrained_layout=True
    )

    # =====================================================
    # PLOT TEMPERATURE
    # =====================================================
    ax1.plot(
        x_data,
        temp_1,
        label=sensor_1_label,
        linewidth=plot_graph_width_def,
        color="C0"
    )

    ax1.plot(
        x_data,
        temp_2,
        label=sensor_2_label,
        linewidth=plot_graph_width_def,
        color="C1"
    )

    if compare_fill_between == True:
        ax1.fill_between(
            x_data,
            temp_1,
            temp_2,
            alpha=0.15,
            label="Vùng chênh lệch"
        )

    ax1.set_ylabel(
        y_axis_title,
        fontweight=fontweight_def,
        fontsize=front_size_label,
        labelpad=labelpad_y_title
    )

    ax1.set_title(
        graph_title,
        fontweight=fontweight_def,
        fontsize=front_size_title
    )

    ax1.grid(axis="y", alpha=0.4)

    ax1.legend(
        loc=label_position,
        prop={
            "weight": fontweight_def,
            "size": front_size_legend
        }
    )

    # =====================================================
    # Y LIMIT TEMPERATURE
    # =====================================================
    temp_data = df_resampled[[compare_sensor_1, compare_sensor_2]]

    if offset_temp_min == -999:
        min_temp = temp_data.min().min()
    else:
        min_temp = offset_temp_min

    if offset_temp_max == -999:
        max_temp = temp_data.max().max()
    else:
        max_temp = offset_temp_max

    ax1.set_ylim(min_temp, max_temp)

    start = math.floor(min_temp / scale_temp) * scale_temp
    end = math.ceil(max_temp / scale_temp) * scale_temp

    ax1.set_yticks(
        range(
            int(start),
            int(end) + 1,
            scale_temp
        )
    )

    # =====================================================
    # PLOT ERROR
    # =====================================================
    ax_error.plot(
        x_data,
        error_data,
        label=error_label,
        linewidth=2.2,
        color="C3"
    )

    ax_error.axhline(
        0,
        linestyle="--",
        linewidth=1.2,
        color="black",
        label="Mốc 0°C"
    )

    if compare_error_mode != "absolute":
        ax_error.axhline(
            avg_error,
            linestyle=":",
            linewidth=1.5,
            color="C4",
            label=f"Sai số TB: {avg_error:.2f}°C"
        )

    if compare_error_limit is not None:
        ax_error.axhline(
            compare_error_limit,
            linestyle="--",
            linewidth=1,
            color="gray",
            label=f"Ngưỡng +{compare_error_limit}°C"
        )

        if compare_error_mode != "absolute":
            ax_error.axhline(
                -compare_error_limit,
                linestyle="--",
                linewidth=1,
                color="gray",
                label=f"Ngưỡng -{compare_error_limit}°C"
            )

    ax_error.set_ylabel(
        error_y_label,
        fontweight=fontweight_def,
        fontsize=front_size_label,
        labelpad=labelpad_y_title
    )

    ax_error.grid(axis="y", alpha=0.4)

    ax_error.legend(
        loc=iot_error_line_label_position,
        prop={
            "weight": fontweight_def,
            "size": front_size_legend
        }
    )

    # =====================================================
    # TEXT THỐNG KÊ
    # =====================================================
    stats_text = (
        f"Avg Error = {avg_error:.2f}°C\n"
        f"MAE = {mae:.2f}°C\n"
        f"RMSE = {rmse:.2f}°C\n"
        f"Max |Error| = {max_abs_error:.2f}°C"
    )

    ax_error.text(
        0.99,
        0.95,
        stats_text,
        transform=ax_error.transAxes,
        ha="right",
        va="top",
        fontsize=front_size_label * 0.8,
        fontweight=fontweight_def,
        bbox=dict(
            boxstyle="round",
            facecolor="white",
            alpha=0.75
        )
    )

    # =====================================================
    # X AXIS FORMAT
    # =====================================================
    if x_time_type == "Minutes":
        ax_error.xaxis.set_major_locator(
            MaxNLocator(nbins=9, integer=True)
        )

    elif x_time_type == "Hours":
        ax_error.xaxis.set_major_locator(
            MaxNLocator(nbins=9, integer=True)
        )

    else:
        ax_error.xaxis.set_major_formatter(
            mdates.DateFormatter("%Hh %d-%m")
        )

        ax_error.xaxis.set_major_locator(
            mdates.AutoDateLocator()
        )

        plt.setp(
            ax_error.xaxis.get_majorticklabels(),
            rotation=90
        )

    if x_axis_title != "Default":
        ax_error.set_xlabel(
            x_axis_title,
            fontweight=fontweight_def,
            fontsize=front_size_label,
            labelpad=labelpad_x_title
        )
    else:
        ax_error.set_xlabel(
            x_axis_title_default,
            fontweight=fontweight_def,
            fontsize=front_size_label,
            labelpad=labelpad_x_title
        )

    # =====================================================
    # TICK STYLE
    # =====================================================
    for ax in [ax1, ax_error]:
        ax.tick_params(
            axis="both",
            labelsize=front_size_label
        )

        for labell in ax.get_xticklabels():
            labell.set_fontweight(fontweight_def)

        for labell in ax.get_yticklabels():
            labell.set_fontweight(fontweight_def)

        ax.margins(x=0)

    # =====================================================
    # DRAW EXECUTOR
    # =====================================================
    try:
        if show_executor == True:
            draw_ex(ax1, file_stub, executor_name)
    except Exception as e:
        raise gr.Warning(f"Lỗi: {e}")

    # =====================================================
    # SAVE FILE
    # =====================================================
    if graph_title == "":
        now = datetime.datetime.now(ZoneInfo("Asia/Ho_Chi_Minh"))
        graph_title = now.strftime("unnamed chart %Y-%m-%d %H-%M-%S")

    img_path = f"{graph_title}.png"

    plt.savefig(
        img_path,
        dpi=300,
        bbox_inches="tight"
    )

    plt.close()

    return img_path