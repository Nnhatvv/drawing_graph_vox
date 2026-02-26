import os
import re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from PIL import Image
import pandas as pd


def images_to_pptx_from_paths(
    image_paths,
    output_path,
    add_title=False,
    title_regex=r"Charging\s+(\d{4})-(\d{2})-(\d{2})",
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
    power_cols=("Total Power(P)", "Daily consumption"),
):
    """
    Trả về danh sách các khoảng OFF từ dữ liệu gốc

    Returns
    -------
    list of dict:
        {start, end, duration_min}
    """
    df_raw = df_raw.ffill()
    if df_raw.empty:
        print("❌ Không có dữ liệu")
        return []

    power_col = next(
        (c for c in power_cols if c in df_raw.columns),
        None
    )
    if power_col is None:
        raise ValueError("Không tìm thấy cột power")

    df = df_raw.copy()
    df["is_off"] = df[power_col] < power_threshold
    df["grp"] = (df["is_off"] != df["is_off"].shift()).cumsum()
 
    off_periods = []

    for _, g in df[df["is_off"]].groupby("grp"):
        start = g.index[0]
        end = g.index[-1]
        dur_min = (end - start).total_seconds() / 60
        #print("dur_min = ",dur_min)
        if dur_min >= min_duration_min:
            off_periods.append({
                "start": start,
                "end": end,
                "duration_min": dur_min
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
        if x_time_type == 0:      # Minutes
            x = (mid_time - t0).total_seconds() / 60
        elif x_time_type == 1:    # Hours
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
        if x_time_type == 0:      # Minutes
            x = (mid_time - t0).total_seconds() / 60
        elif x_time_type == 1:    # Hours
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