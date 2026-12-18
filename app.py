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
from tab_dsc import build_dsc_tab
from tab_help import build_help_tab, build_quick_help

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

# ===================== AUTO DATA DETECTION =====================
POWER_COLUMNS = {
    "Active Import Power", "Total Power(P)", "Công Suất(P)",
    "Công Suất(P_5_1)", "power_consumption", "Power (kW)", "Power(kW)",
}

def column_key(name):
    return re.sub(r"\s+", "", str(name)).casefold()


def is_power_column(name):
    return column_key(name) in {column_key(c) for c in POWER_COLUMNS}


def normalize_datetime(df):
    df = df.copy()
    cols = {column_key(c): c for c in df.columns}
    source = next((cols[k] for k in ("datetime", "time", "timestamp", "thờigian") if k in cols), None)
    if source is None:
        raise gr.Error("Không tìm thấy cột thời gian (datetime, Time, Timestamp).")
    raw = df[source]
    if pd.api.types.is_datetime64_any_dtype(raw):
        parsed = pd.to_datetime(raw, errors="coerce")
    elif pd.api.types.is_numeric_dtype(raw):
        # Excel serial dates only; do not interpret arbitrary numbers as timestamps.
        values = pd.to_numeric(raw, errors="coerce")
        parsed = pd.to_datetime(values.where(values.between(20000, 80000)), unit="D", origin="1899-12-30", errors="coerce")
    else:
        text = raw.astype("string").str.strip()
        parsed = pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")
        formats = ("%H:%M:%S %d-%m-%Y", "%H:%M:%S %d/%m/%Y",
                   "%d/%m/%Y %I:%M %p", "%d/%m/%Y %H:%M:%S",
                   "%d-%m-%Y %H:%M:%S", "%Y-%m-%d %H:%M:%S",
                   "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d")
        for fmt in formats:
            mask = parsed.isna() & text.notna()
            if not mask.any():
                break
            parsed.loc[mask] = pd.to_datetime(text[mask], format=fmt, errors="coerce")
        # Protect ISO year-first dates from dayfirst reinterpretation.
        mask = parsed.isna() & text.str.match(r"^\d{4}[-/]", na=False)
        if mask.any():
            parsed.loc[mask] = pd.to_datetime(text[mask], format="mixed", yearfirst=True, dayfirst=False, errors="coerce")
        mask = parsed.isna() & text.notna()
        if mask.any():
            parsed.loc[mask] = pd.to_datetime(text[mask], format="mixed", dayfirst=True, errors="coerce")
    invalid = int(parsed.isna().sum())
    if invalid == len(df):
        raise gr.Error("Không có timestamp hợp lệ.")
    if invalid:
        gr.Warning(f"Bỏ {invalid} dòng có thời gian không hợp lệ.")
    df["datetime"] = parsed
    return df.dropna(subset=["datetime"]).reset_index(drop=True)


def detect_plot_columns(df, labels, labels2, auto_detect=True):
    # Match configured names ignoring case and whitespace, retain custom display names.
    actual = {column_key(c): c for c in df.columns}
    left = {actual[column_key(k)]: v for k, v in labels.items() if column_key(k) in actual}
    right = {actual[column_key(k)]: v for k, v in labels2.items() if column_key(k) in actual}
    if auto_detect:
        for c in df.columns:
            key = column_key(c)
            if is_power_column(c):
                right.setdefault(c, left.pop(c, "Công suất tiêu thụ"))
            elif (re.fullmatch(r"sensor\d+", key) or key.startswith(("nhiệtđộ", "temperature", "temp_"))):
                if c not in right:
                    left.setdefault(c, f"Nhiệt độ {c}" if re.fullmatch(r"sensor\d+", key) else str(c))
    for c in set(left) | set(right):
        if c != "datetime" and not pd.api.types.is_numeric_dtype(df[c]):
            df[c] = pd.to_numeric(df[c].astype("string").str.strip().str.replace(",", ".", regex=False), errors="coerce")
    left = {c: v for c, v in left.items() if c != "datetime" and df[c].notna().any()}
    right = {c: v for c, v in right.items() if c != "datetime" and df[c].notna().any()}
    return left, right


def right_axis_limits(data, mode="Auto", lower=0, upper=25):
    if mode == "Manual":
        if lower is None or upper is None or not math.isfinite(lower) or not math.isfinite(upper) or lower >= upper:
            raise gr.Error("Giới hạn trục Y phải: Min phải nhỏ hơn Max và đều hữu hạn.")
        return lower, upper
    vals = data.to_numpy(dtype=float)
    vals = vals[np.isfinite(vals)]
    if not vals.size:
        return 0, 1
    lo, hi = min(0.0, float(vals.min())), max(0.0, float(vals.max()))
    span = hi - lo
    if span == 0:
        return 0, 1
    step_base = 10 ** math.floor(math.log10(span / 5))
    step = next((m * step_base for m in (1, 2, 2.5, 5, 10) if m * step_base >= span / 5), 10 * step_base)
    return (math.floor((lo - 0.05 * span) / step) * step if lo < 0 else 0,
            math.ceil((hi + 0.05 * span) / step) * step)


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
    
    df = df.sort_values("datetime", kind="stable").copy()
    if is_ffill_value:
        df= df.ffill() # lấp các ô trống
        #gr.Info(f"Đã lấp ô trống {is_ffill_value}")

    # df = df.sort_values("datetime")
    # df.set_index("datetime", inplace=True)
    if off_time_mode >=2:
      df = add_18line_column(df, value =above_temp_ref)


    df = df.sort_values("datetime").copy()
    df = df.set_index("datetime")


    spec_boundary = config.get("spec_boundary")
    if spec_boundary is not None:
        # Average each phase independently, never blend measurements at the join.
        parts = [df.loc[df.index < spec_boundary], df.loc[df.index >= spec_boundary]]
        if mean_time:
            parts = [p.resample(pd.Timedelta(minutes=mean_time), origin="start").mean(numeric_only=True)
                     for p in parts if not p.empty]
        df_resampled = pd.concat(parts)
    elif config.get("spec_preview") and mean_time:
        df_resampled = df.resample(pd.Timedelta(minutes=mean_time), origin="start").mean(numeric_only=True)
    elif mean_time == 0:
      df_resampled = df
    else:
      df_resampled = df.resample(f"{mean_time}min").mean(numeric_only=True)

    df_resampled["phút"] = (df_resampled.index - df_resampled.index[0]).total_seconds() / 60
    df_resampled["giờ"] = df_resampled["phút"] / 60

    separate_power = comparing_sensor == "Power"
    if separate_power:
        if not any(is_power_column(c) and c in df_resampled.columns and df_resampled[c].notna().any() for c in labels2):
            raise gr.Error("Chế độ Power cần ít nhất một cột công suất có dữ liệu hợp lệ.")
        if not any(c in df_resampled.columns and df_resampled[c].notna().any() for c in labels):
            raise gr.Error("Chế độ Power cần ít nhất một cột nhiệt độ có dữ liệu hợp lệ.")
        fig, (ax1, power_ax) = plt.subplots(
            2, 1, figsize=(14, 9), sharex=True,
            gridspec_kw={"height_ratios": [2, 1]},
            layout="constrained"
        )
    else:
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
    time_ax = power_ax if separate_power else ax1
    if x_axis_title != "Default":
      time_ax.set_xlabel(x_axis_title, fontweight=fontweight_def, fontsize=front_size_label,labelpad=labelpad_x_title)
    else:
      time_ax.set_xlabel(x_axis_title_default, fontweight=fontweight_def, fontsize=front_size_label,labelpad=labelpad_x_title)
    if separate_power:
        ax1.tick_params(axis="x", labelbottom=False)
        if x_time_type == "Datetime":
            plt.setp(power_ax.get_xticklabels(), rotation=90)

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

    def plot_sensor(sensor, i, **style):
        if spec_boundary is not None and config.get("spec_break_line"):
            first = df_resampled.index < spec_boundary
            for mask, label in ((first, labels.get(sensor, sensor)), (~first, "_nolegend_")):
                ax1.plot(x_data[mask], df_resampled.loc[mask, sensor], label=label,
                         color=f"C{i}", linewidth=plot_graph_width_def, **style)
        else:
            ax1.plot(x_data, df_resampled[sensor], label=labels.get(sensor, sensor),
                     color=f"C{i}", linewidth=plot_graph_width_def, **style)

    try:
      if line_style_enable == True:
        for i, sensor in enumerate(plot_sensors):
            plot_sensor(sensor, i, linestyle=LINESTYLES[i % len(LINESTYLES)],
                        marker=MARKERS[i % len(MARKERS)])
      else:
        for i, sensor in enumerate(plot_sensors):
            plot_sensor(sensor, i)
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
            ax2 = power_ax if separate_power else ax1.twinx()

            colors_ax2 = plt.cm.Dark2.colors  # 8 màu đậm, khác tab10

            for i, col in enumerate(energy_cols):
                ax2.plot(
                    x_data,
                    df_resampled[col],
                    label=labels2[col],
                    color=colors_ax2[i % len(colors_ax2)], linewidth=2.5
                )

            if not str(x2_axis_title or "").strip() or x2_axis_title == "Default":
                has_power = any(is_power_column(c) for c in energy_cols)
                has_other = any(not is_power_column(c) for c in energy_cols)
                if has_power and has_other:
                    x2_axis_title = "Power (kW) and Operating Status" if language == "EN" else "Công suất (kW) và Trạng thái hoạt động"
                elif has_power:
                    x2_axis_title = "Power (kW)" if language == "EN" else "Công suất (kW)"
                else:
                    x2_axis_title = "Operating Status" if language == "EN" else "Trạng thái hoạt động"

            ax2.set_ylabel(x2_axis_title,  fontsize=front_size_label, fontweight=fontweight_def,labelpad=labelpad_y_title) 
               

            #from matplotlib.ticker import MaxNLocator

            ax2.set_ylim(*right_axis_limits(
                df_resampled[energy_cols], getattr(cfg, "right_axis_mode", "Auto"),
                getattr(cfg, "right_axis_min", 0), getattr(cfg, "right_axis_max", 25)
            ))
            ax2.yaxis.set_major_locator(MaxNLocator(nbins='auto', prune=None, steps=[1, 2, 5, 10]))

            if separate_power:
                ax2.set_axisbelow(True)
                ax2.grid(axis="y", linestyle="--", alpha=0.5)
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
        
        if separate_power:
            if lines_1:
                ax1.legend(lines_1, labels_1, loc=label_position,
                           prop={"weight": fontweight_def, "size": front_size_legend})
            if lines_2:
                ax2.legend(lines_2, labels_2, loc=label_position,
                           prop={"weight": fontweight_def, "size": front_size_legend})
        elif split_labels:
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
      raise gr.Error(f"Lỗi: {e}")

       # --- VẼ THỜI GIAN OFF ---
    if off_time_mode == 1 or off_time_mode == 3: # 1 = "Tính thời gian OFF"
      #gr.Info("Tính thời gian OFF")
      # 3️⃣ tính OFF từ RAW
      df_raw = df.copy()
      try:
        if separate_power:
            # Power OFF: use measured power, not compressor state.
            power_cols = tuple(c for c in energy_cols if is_power_column(c))
            off_periods = extract_off_periods(
                df_raw, power_threshold=1, min_duration_min=off_time_value,
                power_cols=power_cols, state_cols=(),
            )
            # Relative x coordinates use the same origin as the plotted bins.
            annotation_df = df_raw.copy()
            if x_time_type in ("Minutes", "Hours") and df_resampled.index[0] < df_raw.index[0]:
                annotation_df = annotation_df.reindex(df_raw.index.union(pd.DatetimeIndex([df_resampled.index[0]])))
        else:
            off_periods = extract_off_periods(
                df_raw, power_threshold=1, min_duration_min=off_time_value,
            )
            annotation_df = df_raw
        plot_off_time_from_raw(
              ax=power_ax if separate_power else ax1,
              off_periods=off_periods,
              df_raw=annotation_df,
              x_time_type=x_time_type,
              off_time_position=off_time_position,
              off_time_font_size=off_time_font_size
            )
      except Exception as e:
        raise gr.Error(f"Lỗi tính thời gian OFF: {e}")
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
      raise gr.Error(f"Lỗi: {e}")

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

    if config.get("spec_preview"):
        divisor = 60 if x_time_type == "Hours" else 1
        end = (df.index[-1] - df.index[0]).total_seconds() / 60 / divisor
        cut = config.get("spec_cut_minutes")
        if cut is not None:
            cut = min(max(float(cut) / divisor, 0), end)
            ax1.axvline(cut, color="red", linestyle="--", linewidth=1.5)
            if cut < end:
                ax1.axvspan(cut, end, color="red", alpha=.1)
        if end > 0:
            ax1.set_xlim(0, end)
        fig.tight_layout()
        plt.close(fig)
        return fig

    img_path = config.get("output_path") or f"{safe_name}.png"

    fig.savefig(img_path, dpi=dpi_setting, bbox_inches="tight")
    plt.close(fig)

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
        df = normalize_datetime(df)

    #gr.Info(f"Đang Vẽ biểu đồ")

    try:
        labels = json.loads(labels_json)
    except Exception as e:
        raise gr.Error(f"Lỗi định dạng labels JSON: {e}")
    try:
        labels2 = json.loads(labels2_json)
    except Exception as e:
        raise gr.Error(f"Lỗi định dạng labels2 JSON: {e}")



    if process_mode_value != "DSC":
        labels, labels2 = detect_plot_columns(df, labels, labels2, config.get("auto_detect_columns", True))
        if process_mode_value == "Power":
            for c in list(labels):
                if is_power_column(c):
                    labels2.setdefault(c, labels.pop(c))
            labels = {c: v for c, v in labels.items() if c not in labels2}
        if not labels and not labels2:
            raise gr.Error("Không tìm thấy cột nhiệt độ hoặc công suất phù hợp. Kiểm tra Sensor labels JSON.")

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
    
    plot_config.update(
        right_axis_mode=config.get("right_axis_mode", "Auto"),
        right_axis_min=config.get("right_axis_min", 0),
        right_axis_max=config.get("right_axis_max", 25),
    )
    if plot_config["right_axis_mode"] == "Manual":
        right_axis_limits(pd.DataFrame(), "Manual", plot_config["right_axis_min"], plot_config["right_axis_max"])

    if process_mode_value == "DSC":
        mass_override = config["dsc_sample_mass"]

        final_dsc_mass = (
            mass_override
            if mass_override and mass_override > 0
            else dsc_meta["sample_mass"]
        )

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

    if process_mode_value == "Power":
        off_time_mode = 1 if off_time_check else 0
    elif process_mode_value not in ["Laboratory", "AI", "DSC"]:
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
    
    gr.Markdown("## 📊 Thermal Experiment Visualization - VOX Cool · v1.14.1")
    with gr.Tabs():
      # ===== TAB 1 =====
      with gr.Tab("📊 Plot Thermal Data"):
        build_quick_help("plot")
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
            ["Laboratory", "VOX Cool", "VEEVOX", "IoT", "Power", "AI"],
            value=process_mode_setting,
            label="Chế độ xử lý dữ liệu"
        )

        with gr.Row():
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

        off_time_check = gr.Checkbox(label="Tính thời gian OFF (Power: công suất < 1 kW; không áp dụng cho Laboratory)", value=True)
        above_temp_time_check = gr.Checkbox(label="Tính thời gian Nhiệt độ trên ngưỡng (Không áp dụng cho Laboratory, Power)", value=False)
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

            auto_detect_columns = gr.Checkbox(label="Tự động nhận diện cột nhiệt độ và công suất", value=True)
            with gr.Row():
                right_axis_mode = gr.Radio(["Auto", "Manual"], value="Auto", label="Giới hạn trục Y phải")
                right_axis_min = gr.Number(value=0, label="Y phải Min (Manual)")
                right_axis_max = gr.Number(value=25, label="Y phải Max (Manual)")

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
            "auto_detect_columns": auto_detect_columns,
            "right_axis_mode": right_axis_mode,
            "right_axis_min": right_axis_min,
            "right_axis_max": right_axis_max,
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

        
      with gr.Tab("🌡️ T-history"):
        build_quick_help("spec")
        from tab_spec import build_spec_tab
        build_spec_tab(normalize_datetime, ve_bieu_do, build_font_config, build_plot_config, detect_plot_columns, labels_input_setting)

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
      with gr.Tab("🔬 DSC Analysis"):
          build_quick_help("dsc")
          build_dsc_tab(show_executor_setting=show_executor_setting)
      with gr.Tab("📖 Help"):
          build_help_tab()

demo.launch() 