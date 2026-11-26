# ui/stats_tab.py
import gradio as gr
import pandas as pd
import matplotlib.pyplot as plt
import os
import matplotlib.dates as mdates
from matplotlib.ticker import MaxNLocator # Moved this import here
import math
import datetime
import traceback
import re
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import numpy as np
#########
def calc_daily_overtemp_hours_like_old(
    df_raw: pd.DataFrame,
    temp_col: str,
    threshold: float = -18, 
    name_col: str = "OverTemp_hours" ,
):
    """
    Tính tổng thời gian mỗi ngày mà nhiệt độ > threshold
    Returns
    -------
    pandas.DataFrame:
        columns = ["Time", "OverTemp_hours"]
    """
    if df_raw.empty:
        return pd.DataFrame(columns=["Time", name_col])

    if temp_col not in df_raw.columns:
        raise ValueError(f"Không tìm thấy cột nhiệt độ: {temp_col}")

    df = df_raw.copy()

    # ===== ENSURE DATETIME INDEX =====
    if not isinstance(df.index, pd.DatetimeIndex):
        df.index = pd.to_datetime(df.index)

    df["Time"] = pd.to_datetime(df["Time"])
    df = df.set_index("Time")


    df = df.sort_index()
    df[temp_col] = df[temp_col].ffill()

    # ===== DELTA TIME =====
    df["dt_sec"] = df.index.to_series().diff().dt.total_seconds()

    # ===== LOGIC GIỐNG CODE CŨ =====
    prev_over = df[temp_col].shift() > threshold
    curr_over = df[temp_col] > threshold

    df["over_sec"] = df["dt_sec"].where(prev_over & curr_over, 0)

    # ===== BỎ DÒNG ĐẦU (dt = NaN) =====
    df = df.iloc[1:]

    # ===== GOM THEO NGÀY =====
    daily = (
        df["over_sec"]
        .groupby(df.index.date)
        .sum()
        .reset_index()
    )

    daily.columns = ["Time", "OverTemp_sec"]
    daily["Time"] = pd.to_datetime(daily["Time"])
    daily[name_col] = daily["OverTemp_sec"] / 3600

    return daily[["Time", name_col]]
def calc_daily_opendoor_hours(
    df_raw: pd.DataFrame,
    temp_col: str,
    threshold: float = -18,
):
    """
    Tính tổng thời gian mỗi ngày mà nhiệt độ > threshold
    Có thể dùng tính thời gian mở cửa
    Returns
    -------
    pandas.DataFrame:
        columns = ["Time", "OverTemp_hours"]
    """

    if df_raw.empty:
        return pd.DataFrame(columns=["Time", "OverTemp_hours"])

    if temp_col not in df_raw.columns:
        raise ValueError(f"Không tìm thấy cột nhiệt độ: {temp_col}")

    # ===== Chuẩn bị dữ liệu =====

    df = df_raw.copy()
    df[temp_col] = df[temp_col].ffill()

    df["Time"] = pd.to_datetime(df["Time"])
    df = df.set_index("Time")
    df = df.sort_index()

    # ===== Tính delta time (giây) =====
    df["dt_sec"] = df.index.to_series().diff().dt.total_seconds()

    # Dòng đầu tiên không có dt → bỏ
    df = df.iloc[1:]

    # ===== Điều kiện over-temp =====
    df["is_over"] = df[temp_col] > threshold

    # ===== Chỉ giữ thời gian khi over =====
    df["over_sec"] = df["dt_sec"].where(df["is_over"], 0)

    # ===== Gom theo ngày =====
    daily = (
        df["over_sec"]
        .groupby(df.index.date)
        .sum()
        .reset_index()
    )

    daily.columns = ["Time", "OverTemp_sec"]
    daily["Time"] = pd.to_datetime(daily["Time"])
    daily["Open_hours"] = daily["OverTemp_sec"] / 3600

    return daily[["Time", "Open_hours"]]


def count_daily_door_open_events(
    df_raw: pd.DataFrame,
    door_col: str,
):
    if df_raw.empty:
        return pd.DataFrame(columns=["Time", "DoorOpen_count"])

    if door_col not in df_raw.columns:
        raise ValueError(f"Không tìm thấy cột cửa: {door_col}")

    df = df_raw.copy()

    # ===== TIME INDEX =====
    df["Time"] = pd.to_datetime(df["Time"])
    df = df.set_index("Time").sort_index()

    # ===== FIX NA CỬA =====
    df[door_col] = df[door_col].ffill().fillna(0)

    # ===== RISING EDGE =====
    prev_state = df[door_col].shift()
    curr_state = df[door_col]

    df["open_event"] = (prev_state == 0) & (curr_state == 1)

    # ===== GOM THEO NGÀY =====
    daily = (
        df["open_event"]
        .groupby(df.index.date)
        .sum()
        .reset_index()
    )

    daily.columns = ["Time", "DoorOpen_count"]
    daily["Time"] = pd.to_datetime(daily["Time"])

    return daily

def calc_daily_avg_temperature(
    df_raw: pd.DataFrame,
    temp_col: str,
):
    """
    Tính nhiệt độ trung bình theo ngày (time-weighted)
    """

    if df_raw.empty:
        return pd.DataFrame(columns=["Time", "AvgTemp"])

    if temp_col not in df_raw.columns:
        raise ValueError(f"Không tìm thấy cột nhiệt độ: {temp_col}")

    df = df_raw.copy()

    # ===== TIME INDEX =====
    df["Time"] = pd.to_datetime(df["Time"])
    df = df.set_index("Time").sort_index()

    # ===== FILL NHIỆT ĐỘ =====
    df[temp_col] = df[temp_col].ffill()

    # ===== DELTA TIME =====
    df["dt_sec"] = df.index.to_series().diff().dt.total_seconds()

    # bỏ dòng đầu
    df = df.iloc[1:]

    # ===== TÍNH TRỌNG SỐ =====
    df["temp_x_time"] = df[temp_col] * df["dt_sec"]

    # ===== GOM THEO NGÀY =====
    daily = (
        df
        .groupby(df.index.date)
        .agg(
            TempTime=("temp_x_time", "sum"),
            TotalTime=("dt_sec", "sum"),
        )
        .reset_index()
    )

    daily["AvgTemp"] = daily["TempTime"] / daily["TotalTime"]
    daily.rename(columns={"index": "Time"}, inplace=True)
    daily["Time"] = pd.to_datetime(daily["Time"])

    return daily[["Time", "AvgTemp"]]
#########
########### MERGE DATA ###################
def load_logger_file(file_obj,mode=1, nrows=None):
    file_path = file_obj #.name

    ext = os.path.splitext(file_path)[1].lower()

    # =========================
    # CASE 1: FILE .XLS LOGGER
    # =========================
    if ext == ".xls":
        try:
            df_p = pd.read_csv(
                file_path,
                encoding="gbk",      # logger Trung Quốc
                sep="\t",
                skiprows=1,
                na_values=["N/A"],
                engine="python",
                nrows=nrows
            )

            # ❗ Bỏ cột đầu tiên (cột thứ tự)
            df_p = df_p.iloc[:, 1:]

            # 1. ghép ngày + giờ
            df_p["datetime"] = pd.to_datetime(
                df_p["日期"].astype(str) + " " + df_p["时间"].astype(str),
                errors="coerce"
            )

            df_p = df_p.drop(columns=["日期", "时间"])
            df_p.insert(0, "datetime", df_p.pop("datetime"))

            # 2. đổi 通道1 → sensor1
            df_p = df_p.rename(columns=lambda c: re.sub(r"^通道(\d+)$", r"sensor\1", c))

            # 3. ép numeric
            sensor_columns = [c for c in df_p.columns if c.startswith("sensor")]

            df_p[sensor_columns] = df_p[sensor_columns].apply(
                pd.to_numeric,
                errors="coerce"
            )

            # 4. đánh dấu cột NaN >75%
            if mode == 1:
                threshold = 0.75
                df_p = df_p.rename(columns={
                    col: f"NaN_{col}" if df_p[col].isna().mean() > threshold else col
                    for col in df_p.columns
                })

            df = df_p
            print("đã xử lý xong")

        except Exception as e:
            raise RuntimeError(f"Lỗi xử lý file .xls: {e}")

    # =========================
    # CASE 2: FILE EXCEL
    # =========================
    elif ext in [".xlsx", ".xlsm"]:
        df = pd.read_excel(file_path)

    # =========================
    # CASE 3: CSV
    # =========================
    elif ext == ".csv":
        try:
            df = pd.read_excel(file_path)
        except Exception as e:
            print("Lỗi: Không phải định dạng Amigo, đọc CSV bình thường")
            df = pd.read_csv(file_path)

    else:
        raise ValueError("Định dạng file không hỗ trợ")

    return df
# ===== tìm cột datetime =====
def detect_time_column(df):
        # ===== ưu tiên tên cột phổ biến =====
        priority_cols = ["datetime", "Datetime", "TIME", "Time", "time","Log Time"]
        for col in priority_cols:
            if col in df.columns:
                df[col] = pd.to_datetime(df[col], errors="coerce")
                return col
        # ===== nếu không có thì tự detect =====       
        for col in df.columns:
            test = pd.to_datetime(df[col], errors="coerce")
            ratio = test.notna().mean()

            if ratio > 0.8:
                df[col] = test
                return col
        raise ValueError("Không tìm thấy cột datetime")
def merge_logger_files(files, output="merged.xlsx", tolerance_second=5):

    if len(files) < 2:
        raise ValueError("Cần ít nhất 2 file")

    tolerance = f"{tolerance_second}s"

    # ===== file đầu tiên làm base =====
    base_path = files[0].name
    df_base = load_logger_file(base_path)

    time_base = detect_time_column(df_base)
    print("Base time column:", time_base)

    df_base = df_base.sort_values(time_base)

    # ===== merge từng file tiếp theo =====
    for i, f in enumerate(files[1:], start=2):

        file_path = f.name
        df_new = load_logger_file(file_path)

        time_new = detect_time_column(df_new)

        new_time_name = f"Time{i}"

        df_new = df_new.rename(columns={time_new: new_time_name})

        df_new = df_new.sort_values(new_time_name)

        print(f"Merging file {i} → time column:", time_new)

        df_base = pd.merge_asof(
            df_base,
            df_new,
            left_on=time_base,
            right_on=new_time_name,
            direction="nearest",
            tolerance=pd.Timedelta(tolerance),
            suffixes=("", f"_{i}")
        )

    # ===== xuất file =====
    df_base.to_excel(output, index=False)

    print("Merge xong →", output)

    return df_base

################## JOIN DATA KHÔNG TRÙNG + CHỈ GIỮ CỘT CỦA FILE 1 ############

def get_first_time_fast(file_path):
    """
    Chỉ đọc vài dòng đầu để lấy thời gian đầu tiên
    """
    df_head = load_logger_file(file_path, mode=2, nrows=20)
    time_col = detect_time_column(df_head)

    return pd.to_datetime(df_head[time_col].dropna().iloc[0])

def merge_logger_files_keep_file1_columns(files, output="join_data.xlsx"):
    """
    Nối nhiều file logger theo thời gian.

    Nguyên tắc:
    - Sắp xếp file theo thời gian bắt đầu.
    - File đầu tiên sau khi sắp xếp được xem là file chuẩn.
    - Chỉ giữ các cột có trong file đầu tiên.
    - Các file sau chỉ lấy dòng có thời gian chưa tồn tại.
    - Các cột thừa trong file sau sẽ bị bỏ.
    """

    # ===== chuyển object gradio → path =====
    file_paths = [f.name for f in files]

    file_times = []

    # ===== đọc thời gian đầu tiên mỗi file =====
    for file_path in file_paths:
        first_time = get_first_time_fast(file_path)
        file_times.append((first_time, file_path))

    # ===== sort file theo thời gian bắt đầu =====
    file_times.sort(key=lambda x: x[0])
    sorted_files = [f[1] for f in file_times]

    dfs = []
    existing_times = set()

    base_columns = None
    base_time_col = None

    # ===== load từng file theo thứ tự đúng =====
    for i, file_path in enumerate(sorted_files):

        df = load_logger_file(file_path, mode=2)
        time_col = detect_time_column(df)

        # Chuẩn hóa thời gian
        df[time_col] = pd.to_datetime(df[time_col], errors="coerce")
        df = df.dropna(subset=[time_col])
        df = df.sort_values(time_col)

        if i == 0:
            # File đầu tiên là file chuẩn
            base_columns = df.columns.tolist()
            base_time_col = time_col

            df_new = df.copy()

        else:
            # Nếu tên cột thời gian của file sau khác file 1
            # thì đổi về tên cột thời gian của file 1
            if time_col != base_time_col:
                df = df.rename(columns={time_col: base_time_col})
                time_col = base_time_col

            # Chỉ giữ những cột có trong file 1
            available_columns = [col for col in base_columns if col in df.columns]
            df = df[available_columns].copy()

            # Nếu file sau thiếu cột nào so với file 1 thì tự thêm cột rỗng
            for col in base_columns:
                if col not in df.columns:
                    df[col] = np.nan

            # Sắp xếp lại đúng thứ tự cột như file 1
            df = df[base_columns]

            # Chỉ lấy thời gian chưa tồn tại
            df_new = df[~df[base_time_col].isin(existing_times)].copy()

        # Cập nhật danh sách thời gian đã có
        existing_times.update(df_new[base_time_col].tolist())

        dfs.append(df_new)

        print(f"File {i+1}: {file_path}")
        print(f"  Tổng dòng đọc được: {len(df)}")
        print(f"  Dòng mới được nối: {len(df_new)}")

        if i > 0:
            extra_cols = set(load_logger_file(file_path, mode=2, nrows=5).columns) - set(base_columns)
            if len(extra_cols) > 0:
                print(f"  Đã bỏ cột thừa: {list(extra_cols)}")

        print("-" * 50)

    # ===== gộp dữ liệu =====
    merged = pd.concat(dfs, ignore_index=True)

    # ===== xử lý lại thời gian =====
    merged[base_time_col] = pd.to_datetime(merged[base_time_col], errors="coerce")
    merged = merged.dropna(subset=[base_time_col])

    # ===== sắp xếp và xóa trùng lần cuối =====
    merged = merged.sort_values(base_time_col).reset_index(drop=True)
    merged = merged.drop_duplicates(subset=[base_time_col], keep="first")

    # ===== chỉ giữ đúng cột của file 1 =====
    merged = merged[base_columns]

    # ===== xuất file =====
    merged.to_excel(output, index=False)

    print("Đã nối xong dữ liệu.")
    print("Tổng số dòng sau khi nối:", len(merged))
    print("Số cột sau khi nối:", len(merged.columns))
    print("Thời gian từ:", merged[base_time_col].min())
    print("Thời gian đến:", merged[base_time_col].max())

    return merged

################## DELETING ZERO DATA ############
def deleting_zero_data_f(files, output="deleting_zero_data.xlsx"):
    if not files:
        raise ValueError("Danh sách files đang rỗng")

    # Lấy file đầu tiên làm base
    base_path = files[0].name

    df_base = load_logger_file(base_path)

    if df_base.empty:
        raise ValueError("Cảnh báo: Dữ liệu đầu vào đang trống!")
        #return df_base

    time_base = detect_time_column(df_base)
    print("Base time column:", time_base)

    if time_base not in df_base.columns:
        raise ValueError(f"Không tìm thấy cột thời gian: {time_base}")

    df_base = df_base.sort_values(time_base).reset_index(drop=True)

    # Kiểm tra temp1 temp2 temp3 temp4
    temp_cols = ["temp1", "temp2", "temp3", "temp4"]
    missing_cols = [col for col in temp_cols if col not in df_base.columns]
    if missing_cols:
        raise ValueError(f"Thiếu các cột: {missing_cols}")

    # Chuyển về số để xử lý cả trường hợp dữ liệu là chuỗi "0"
    temp_values = df_base[temp_cols].apply(pd.to_numeric, errors="coerce")

    # Dòng nào mà cả 4 cột temp đều bằng 0
    mask_zero_temp = temp_values.eq(0).all(axis=1)

    df_export = df_base.copy()
    
    # SỬA Ở ĐÂY: Dùng np.nan (hoặc None / "") thay vì pd.NA để tránh lỗi tương thích khi to_excel
    df_export.loc[mask_zero_temp, temp_cols] = np.nan 

    # Xuất file Excel
    df_export.to_excel(output, index=False)

    # Bôi vàng các ô temp bị xóa
    try:
        wb = load_workbook(output)
        ws = wb.active

        yellow_fill = PatternFill(
            start_color="FFFF00",
            end_color="FFFF00",
            fill_type="solid"
        )

        # Map tên cột sang số thứ tự cột trong Excel
        col_index_map = {
            cell.value: cell.column
            for cell in ws[1] if cell.value in temp_cols
        }

        for excel_row, is_zero_temp in enumerate(mask_zero_temp.to_numpy(), start=2):
            if is_zero_temp:
                for col in temp_cols:
                    if col in col_index_map: # Kiểm tra an toàn
                        cell = ws.cell(
                            row=excel_row,
                            column=col_index_map[col]
                        )
                        cell.fill = yellow_fill

        wb.save(output)
    except Exception as e:
        print(f"Lỗi khi định dạng Excel: {e}")

    print("Xử lý xong →", output)
    print("Số dòng temp1-temp4 đều bằng 0 đã xử lý:", int(mask_zero_temp.sum()))

    return df_export

################## SPLIT DATA ############

def cut_data_by_time(files, start_time, end_time, output="cut_data.xlsx"):
    """
    Cắt dữ liệu trong khoảng thời gian [start_time, end_time] và xuất ra Excel.

    Parameters
    ----------
    files : list | object | str
        Danh sách file từ gr.File(file_count="multiple"), một file Gradio,
        hoặc đường dẫn file. Chỉ sử dụng file đầu tiên.
    start_time, end_time : str | datetime | pandas.Timestamp
        Thời gian bắt đầu và kết thúc. Hai mốc đều được lấy (inclusive).
    output : str
        Đường dẫn file Excel đầu ra.
    """
    if not files:
        raise ValueError("Chưa chọn file dữ liệu")

    # Chuẩn hóa đầu vào về một file duy nhất
    file_obj = files[0] if isinstance(files, (list, tuple)) else files
    file_path = getattr(file_obj, "name", file_obj)

    if not file_path:
        raise ValueError("Không xác định được đường dẫn file")

    if start_time in (None, "") or end_time in (None, ""):
        raise ValueError("Vui lòng chọn đầy đủ thời gian bắt đầu và kết thúc")

    start_dt = pd.to_datetime(start_time, errors="coerce")
    end_dt = pd.to_datetime(end_time, errors="coerce")

    if pd.isna(start_dt):
        raise ValueError(f"Thời gian bắt đầu không hợp lệ: {start_time}")
    if pd.isna(end_dt):
        raise ValueError(f"Thời gian kết thúc không hợp lệ: {end_time}")
    if start_dt > end_dt:
        raise ValueError("Thời gian bắt đầu phải nhỏ hơn hoặc bằng thời gian kết thúc")

    df = load_logger_file(file_path, mode=2)
    if df.empty:
        raise ValueError("File dữ liệu đang trống")

    time_col = detect_time_column(df)
    df[time_col] = pd.to_datetime(df[time_col], errors="coerce")
    df = df.dropna(subset=[time_col]).copy()

    data_min = df[time_col].min()
    data_max = df[time_col].max()

    mask = df[time_col].between(start_dt, end_dt, inclusive="both")
    df_cut = df.loc[mask].copy().sort_values(time_col).reset_index(drop=True)

    if df_cut.empty:
        raise ValueError(
            "Không có dữ liệu trong khoảng thời gian đã chọn. "
            f"Dữ liệu hiện có từ {data_min} đến {data_max}."
        )

    output_dir = os.path.dirname(output)
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)

    df_cut.to_excel(output, index=False)

    print("Đã cắt dữ liệu:", output)
    print("Cột thời gian:", time_col)
    print("Từ:", df_cut[time_col].min())
    print("Đến:", df_cut[time_col].max())
    print("Số dòng:", len(df_cut))

    return df_cut


def _format_mode_for_sheet(mode_value):
    """Chuẩn hóa giá trị Mode để dùng trong tên sheet Excel."""
    if pd.isna(mode_value):
        return "NA"

    # Tránh tên kiểu 1.0 khi Mode thực tế là số nguyên 1
    if isinstance(mode_value, (int, np.integer)):
        mode_text = str(int(mode_value))
    elif isinstance(mode_value, (float, np.floating)) and float(mode_value).is_integer():
        mode_text = str(int(mode_value))
    else:
        mode_text = str(mode_value).strip()

    # Các ký tự Excel không cho phép trong tên sheet: \ / ? * [ ] :
    mode_text = re.sub(r"[\\/\?\*\[\]:]", "_", mode_text)
    return mode_text or "NA"


def _make_unique_sheet_name(base_name, used_names):
    """Tạo tên sheet duy nhất, tối đa 31 ký tự theo giới hạn Excel."""
    max_len = 31
    base_name = base_name[:max_len]
    candidate = base_name
    counter = 2

    while candidate.lower() in used_names:
        suffix = f"_{counter}"
        candidate = f"{base_name[:max_len - len(suffix)]}{suffix}"
        counter += 1

    used_names.add(candidate.lower())
    return candidate


def split_data_by_mode(files, output="split_by_mode.xlsx", mode_col="Mode"):
    """
    Chia dữ liệu thành nhiều sheet theo từng đoạn Mode liên tiếp.

    Quy tắc tên sheet:
    - Cùng ngày: DDMM_Mode, ví dụ 3107_1
    - Khác ngày: DDMM-DDMM_Mode, ví dụ 3107-0108_3
    - Nếu tên bị trùng: tự thêm _2, _3, ...

    Chỉ sử dụng file đầu tiên nếu người dùng tải nhiều file.
    """
    if not files:
        raise ValueError("Chưa chọn file dữ liệu")

    file_obj = files[0] if isinstance(files, (list, tuple)) else files
    file_path = getattr(file_obj, "name", file_obj)

    if not file_path:
        raise ValueError("Không xác định được đường dẫn file")

    df = load_logger_file(file_path, mode=2)
    if df.empty:
        raise ValueError("File dữ liệu đang trống")

    time_col = detect_time_column(df)

    if mode_col not in df.columns:
        # Cho phép tên cột khác chữ hoa/chữ thường, ví dụ mode hoặc MODE
        mode_matches = [
            col for col in df.columns
            if str(col).strip().lower() == mode_col.lower()
        ]
        if not mode_matches:
            raise ValueError(
                f"Không tìm thấy cột '{mode_col}'. "
                f"Các cột hiện có: {list(df.columns)}"
            )
        mode_col = mode_matches[0]

    df[time_col] = pd.to_datetime(df[time_col], errors="coerce")
    invalid_time_count = int(df[time_col].isna().sum())
    df = df.dropna(subset=[time_col]).copy()

    if df.empty:
        raise ValueError("Không có dòng nào chứa thời gian hợp lệ")

    # Luôn xử lý từ thời gian cũ đến mới để xác định đúng từng chu kỳ Mode.
    df = df.sort_values(time_col, kind="stable").reset_index(drop=True)

    # Dùng chuỗi đặc biệt cho ô Mode trống để các dòng trống liên tiếp nằm cùng một đoạn.
    mode_for_group = df[mode_col].astype("object").where(
        df[mode_col].notna(),
        "__MODE_NA__",
    )
    segment_id = mode_for_group.ne(mode_for_group.shift()).cumsum()

    output_dir = os.path.dirname(output)
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)

    used_names = set()
    segment_summaries = []

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for _, segment in df.groupby(segment_id, sort=False):
            segment = segment.copy().reset_index(drop=True)
            start_dt = segment[time_col].iloc[0]
            end_dt = segment[time_col].iloc[-1]
            mode_value = segment[mode_col].iloc[0]

            start_name = start_dt.strftime("%d%m")
            end_name = end_dt.strftime("%d%m")
            mode_name = _format_mode_for_sheet(mode_value)

            if start_dt.date() == end_dt.date():
                base_sheet_name = f"{start_name}_{mode_name}"
            else:
                base_sheet_name = f"{start_name}-{end_name}_{mode_name}"

            sheet_name = _make_unique_sheet_name(base_sheet_name, used_names)
            segment.to_excel(writer, sheet_name=sheet_name, index=False)

            segment_summaries.append({
                "sheet_name": sheet_name,
                "mode": None if pd.isna(mode_value) else mode_value,
                "start_time": start_dt,
                "end_time": end_dt,
                "rows": len(segment),
            })

    print("Đã chia dữ liệu theo Mode:", output)
    print("Cột thời gian:", time_col)
    print("Cột Mode:", mode_col)
    print("Số sheet đã tạo:", len(segment_summaries))
    if invalid_time_count:
        print("Số dòng bị bỏ do thời gian không hợp lệ:", invalid_time_count)

    return segment_summaries


############# TRANS TIME ################
def calc_time_in_range(df, col, low=-1, high=1):

    # đảm bảo datetime đúng định dạng
    df['datetime'] = pd.to_datetime(df['datetime'])

    # tính khoảng thời gian giữa các mẫu
    df['dt'] = df['datetime'].diff().dt.total_seconds()

    # điều kiện nhiệt độ
    mask = (df[col] >= low) & (df[col] <= high)

    # tổng thời gian (seconds)
    time_in_range = df.loc[mask, 'dt'].sum()

    # # đổi sang giờ phút
    # hours = int(time_in_range // 3600)
    # minutes = int((time_in_range % 3600) // 60)

    # print(f"{col}:")
    # print(f"Total time: {time_in_range:.0f} seconds")
    # print(f"Minutes: {time_in_range/60:.2f}p - Hour: {hours}h{minutes:02d}p\n")

    return time_in_range
############## CHECK TIME ###############


# from openpyxl import load_workbook
# from openpyxl.styles import PatternFill
# import pandas as pd
def highlight_time_gaps(files, output="checked.xlsx", interval=10,time_data_type="A-Z"):

    base_path = files[0].name
    df = load_logger_file(base_path)

    time_col = detect_time_column(df)

    # đảm bảo datetime
    df[time_col] = pd.to_datetime(df[time_col], errors="coerce")

    # ===== tính khoảng cách =====
    df["_diff"] = df[time_col].diff()
    
    if time_data_type == "Z-A":
        expected = pd.Timedelta(f"-{interval}min")
        df["_reset"] = df["_diff"] > pd.Timedelta(0)         # logger reset time
    else: 
        expected = pd.Timedelta(f"{interval}min")
        df["_reset"] = df["_diff"] < pd.Timedelta(0)         # logger reset time

    # ===== detect lỗi =====
    # tolerance = pd.Timedelta("5s")
    # df["_missing"] = df["_diff"] != expected        # sai timestamp

    # lệch hơn 1 day
    long_gap = pd.Timedelta("1D")

    df["_long_missing"] = (
        abs(df["_diff"]) > long_gap
    )

    tolerance = pd.Timedelta("5s")

    df["_duplicate"] = df["_diff"] == pd.Timedelta(0)    # trùng timestamp

#     df["_missing"] = (
#     (abs(df["_diff"] - expected) > tolerance) &
#     (~df["_duplicate"]) &
#     (~df["_reset"])
# )
    df["_missing"] = (
    (abs(df["_diff"] - expected) > tolerance) &
    (~df["_duplicate"]) &
    (~df["_reset"]) &
    (~df["_long_missing"])
)
    

    # dòng đầu không check
    df.loc[df.index[0], ["_long_missing","_missing","_duplicate","_reset"]] = False

    # ===== xuất excel =====
    df.drop(columns=["_long_missing","_diff","_missing","_duplicate","_reset"]).to_excel(output, index=False)

    wb = load_workbook(output)
    ws = wb.active

    # ===== màu =====
    red_fill = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")      # missing
    yellow_fill = PatternFill(start_color="FFF59D", end_color="FFF59D", fill_type="solid")  # duplicate
    purple_fill = PatternFill(start_color="D1C4E9", end_color="D1C4E9", fill_type="solid")  # reset

    orange_fill = PatternFill(start_color="FFCC80",
                          end_color="FFCC80",
                          fill_type="solid")
    
    for i in range(len(df)):

        row = i + 2  # excel row

        if df["_duplicate"].iloc[i]:
            fill = yellow_fill
        elif df["_reset"].iloc[i]:
            fill = purple_fill
        elif df["_long_missing"].iloc[i]:
            fill = red_fill
        elif df["_missing"].iloc[i]:
            fill = orange_fill
        else:
            continue

        for cell in ws[row]:
            cell.fill = fill

    wb.save(output)

    print("File đã kiểm tra:", output)

    return df

def merge_logger_files_spec_join(files, output="spec_join_data.xlsx"):
    """
    Nối nhiều file logger theo thứ tự thời gian và tịnh tiến mốc thời gian (SPEC Join).

    Nguyên tắc:
    - Đọc thời gian đầu tiên của từng file và sắp xếp file từ cũ đến mới (giống Join Data).
    - File đầu tiên sau khi sắp xếp là file chuẩn (giữ nguyên thời gian gốc và danh sách cột).
    - Các file sau: xóa thời gian cũ, tịnh tiến để bắt đầu nối tiếp ngay sau thời điểm
      kết thúc của file trước đó (cộng thêm 1 chu kỳ lấy mẫu, mặc định 1 phút) và giữ nguyên
      khoảng cách thời gian tương đối bên trong file.
    """
    if not files or len(files) < 1:
        raise ValueError("Chưa chọn file dữ liệu")

    file_paths = [f.name for f in files]

    # 1. Đọc thời gian bắt đầu của mỗi file và sắp xếp theo thứ tự thời gian
    file_times = []
    for file_path in file_paths:
        first_time = get_first_time_fast(file_path)
        file_times.append((first_time, file_path))

    file_times.sort(key=lambda x: x[0])
    sorted_files = [f[1] for f in file_times]

    dfs = []
    base_columns = None
    base_time_col = None
    last_time = None
    default_step = pd.Timedelta(minutes=1)

    # 2. Load từng file đã sắp xếp và tịnh tiến thời gian
    for i, file_path in enumerate(sorted_files):
        df = load_logger_file(file_path, mode=2)
        time_col = detect_time_column(df)

        # Chuẩn hóa thời gian và sắp xếp nội bộ file
        df[time_col] = pd.to_datetime(df[time_col], errors="coerce")
        df = df.dropna(subset=[time_col]).sort_values(time_col).reset_index(drop=True)

        if df.empty:
            continue

        if i == 0:
            base_columns = df.columns.tolist()
            base_time_col = time_col
            df_new = df.copy()
        else:
            # Đồng bộ tên cột thời gian về giống file 1
            if time_col != base_time_col:
                df = df.rename(columns={time_col: base_time_col})

            # Chỉ giữ các cột có trong file 1 và bù NaN nếu thiếu
            available_columns = [col for col in base_columns if col in df.columns]
            df = df[available_columns].copy()
            for col in base_columns:
                if col not in df.columns:
                    df[col] = np.nan
            df = df[base_columns]

            # Tính bước nhảy thời gian (ưu tiên chu kỳ lấy mẫu thực tế của file, fallback 1 phút)
            diffs = df[base_time_col].diff().dropna()
            diffs = diffs[diffs > pd.Timedelta(0)]
            step = diffs.median() if not diffs.empty else default_step

            # Xóa thời gian cũ và dời nối tiếp vào cuối file trước
            delta_from_start = df[base_time_col] - df[base_time_col].iloc[0]
            new_start_time = last_time + step
            df[base_time_col] = new_start_time + delta_from_start

            df_new = df.copy()

        last_time = df_new[base_time_col].iloc[-1]
        dfs.append(df_new)

    if not dfs:
        raise ValueError("Không có dữ liệu hợp lệ để nối")

    merged = pd.concat(dfs, ignore_index=True)
    merged = merged[base_columns]
    merged.to_excel(output, index=False)

    return merged

############## RUN ###############
def run_process_data(excel_file_p, process_type, low_temp, high_temp,time_char1,time_char2,time_dischar1,time_dischar2
                     ,is_fill_checked,time_diff,time_data_type,merge_second_time,cut_start_time,cut_end_time):
    try:
        # Chuẩn hóa excel_file
        temp_dir = "/tmp/temp_csv"
        os.makedirs(temp_dir, exist_ok=True)
        excel_path = os.path.join(temp_dir, "processed.xlsx")
        result_text=None

        if process_type == "Cut Data":
            excel_path = os.path.join(temp_dir, "cut_data.xlsx")
            df_cut = cut_data_by_time(
                excel_file_p,
                start_time=cut_start_time,
                end_time=cut_end_time,
                output=excel_path,
            )
            result_text = (
                "### Cut Data Result\n"
                f"- Số dòng: **{len(df_cut)}**<br>"
                f"- Thời gian bắt đầu: **{cut_start_time}**<br>"
                f"- Thời gian kết thúc: **{cut_end_time}**"
            )
            return excel_path, result_text

        elif process_type == "Split By Mode":
            excel_path = os.path.join(temp_dir, "split_by_mode.xlsx")
            segment_summaries = split_data_by_mode(
                excel_file_p,
                output=excel_path,
            )

            summary_lines = [
                "### Split By Mode Result",
                f"- Số sheet đã tạo: **{len(segment_summaries)}**<br>",
            ]
            for item in segment_summaries:
                summary_lines.append(
                    f"- **{item['sheet_name']}**: Mode {item['mode']}, "
                    f"{item['start_time']} → {item['end_time']}, "
                    f"{item['rows']} dòng<br>"
                )
            result_text = "\n".join(summary_lines)
            return excel_path, result_text

        elif process_type == "Merge Data":
            merge_logger_files(excel_file_p, output=excel_path,tolerance_second = merge_second_time)
            return excel_path,result_text

        elif process_type == "Join Data":
            #merge_files_by_time(excel_file_p,excel_path)
            #merge_logger_files_fast(excel_file_p,excel_path)
            excel_path = os.path.join(temp_dir, "join_data.xlsx")
            try:
                merge_logger_files_keep_file1_columns(excel_file_p, excel_path)
            except Exception as e:
                raise gr.Error("join e: ",e)
            return excel_path,result_text
        elif process_type == "SPEC Join":
            excel_path = os.path.join(temp_dir, "spec_join_data.xlsx")
            try:
                df_spec_joined = merge_logger_files_spec_join(excel_file_p, excel_path)
                time_col = detect_time_column(df_spec_joined)
                result_text = (
                    "### SPEC Join Result\n"
                    f"- Số file đã nối: **{len(excel_file_p)}**<br>"
                    f"- Tổng số dòng: **{len(df_spec_joined)}**<br>"
                    f"- Thời gian mới: **{df_spec_joined[time_col].min()}** → **{df_spec_joined[time_col].max()}**"
                )
            except Exception as e:
                raise gr.Error(f"SPEC Join error: {e}")
            return excel_path, result_text
        elif process_type == "Delete 0":
            excel_path = os.path.join(temp_dir,"deleting_zero_data.xlsx")
            try:
                deleting_zero_data_f(excel_file_p, output=excel_path)
            except Exception as e:
                # SỬA Ở ĐÂY: Phải là 1 chuỗi string duy nhất
                raise gr.Error(f"Lỗi Deleting 0: {str(e)}")
                
            if not os.path.exists(excel_path):
                raise gr.Error("Không tạo được file Excel output")
        
            return excel_path,result_text

        elif process_type == "Phase Transition Time":
            df = load_logger_file(excel_file_p[0])
            try:
                df['datetime'] = pd.to_datetime(df['datetime'])
            except:
                raise gr.Error("Không tìm thấy cột datetime trong dữ liệu")

            # lấp các ô trống
            if is_fill_checked == True:
                df= df.ffill() 

            df['dt'] = df['datetime'].diff().dt.total_seconds()

            result_text = "### Result\n"

            for i in range(1, 9):
                col = f"sensor{i}"
                if col in df.columns:   # kiểm tra sensor có tồn tại
                    time_in_range = calc_time_in_range(df, col, low=low_temp, high=high_temp)
                    time_in_range_min = time_in_range/60
                    
                    per1=0
                    per2=0
                    
                    if col == "sensor2" or col == "sensor7":
                        per1 =( (time_in_range_min -  time_char1)/time_char1 )*100
                        per2 =( (time_in_range_min -  time_dischar1)/time_dischar1 )*100
                    elif col == "sensor3" or col == "sensor8":
                        per1 =( (time_in_range_min -  time_char2)/time_char2 )*100
                        per2 =( (time_in_range_min -  time_dischar2)/time_dischar2 )*100
                    
                    time_string = f"Hour: {int(time_in_range // 3600)}h{int((time_in_range % 3600) // 60):02d}p - Charging Minutes: {time_in_range/60:.0f}p ({per1:.2f}%) | Disharging Minutes: {time_in_range/60:.0f}p ({per2:.2f}%)"
                    result_text += f"{col.capitalize()}: {time_string}<br>" 

            return None,result_text
        elif process_type == "Check Time":
            excel_path="checked.xlsx"
            highlight_time_gaps(
                excel_file_p,
                interval=time_diff,
                output=excel_path,
                time_data_type=time_data_type
            )

            return excel_path,result_text

        # Tạo DataFrame trống
        df_new = pd.DataFrame()
        # Ghi ra file Excel trống
        df_new.to_excel(excel_path, index=False)

        if isinstance(excel_file_p, list):
            if len(excel_file_p) == 0:
                raise gr.Error("Chưa chọn file")
            excel_file_single2 = excel_file_p[0]
        else:
            excel_file_single2 = excel_file_p

        df = pd.read_excel(excel_file_single2.name)

        if process_type == "Time over":
            gr.Info("Đang xử lý dữ liệu Time over")
    
            overtemp_df = calc_daily_overtemp_hours_like_old(
            df_raw=df,
            temp_col="Nhiệt độ kho đông(temperature_chn1)",
            threshold=-18,
            name_col="OverTemp_hours"
        )
            # with pd.ExcelWriter(excel_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            #     overtemp_df.to_excel(writer, sheet_name="over_temp", index=False)

            daily_avg_temp_df = calc_daily_avg_temperature(
            df_raw=df,
            temp_col="Nhiệt độ kho đông(temperature_chn1)",
        )
            final_temp_df = overtemp_df.merge(daily_avg_temp_df, on="Time", how="outer")
            with pd.ExcelWriter(excel_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                final_temp_df.to_excel(writer, sheet_name="cal_temp", index=False)
            gr.Success("Đã xử lý dữ liệu Temp")

        elif process_type == "Door":
            gr.Info("Đang xử lý dữ liệu Door")
            door_col="Cửa kho đông(magnet_chn2)"
            df[door_col] = (
                df[door_col]
                .astype(str)
                .str.lower()
                .map({
                    "opened": 1,
                    "closed": 0
                })
                .ffill()
                .fillna(0)
                .astype(int)
            )

            overdoor_df = calc_daily_opendoor_hours(
                df_raw=df,
                temp_col="Cửa kho đông(magnet_chn2)",  # Nhiệt độ kho đông(temperature_chn1)
                threshold=0,
            )

            countdoor_df = count_daily_door_open_events(
                df_raw=df,
                door_col="Cửa kho đông(magnet_chn2)",  # Nhiệt độ kho đông(temperature_chn1)
            )
            final_door_df = overdoor_df.merge(countdoor_df, on="Time", how="outer")
            with pd.ExcelWriter(excel_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                final_door_df.to_excel(writer, sheet_name="cal_door", index=False)
            gr.Success("Đã xử lý dữ liệu Door")

        else:
            gr.Error("Lỗi chế độ. Vui lòng chọn đúng chế độ xử lý dữ liệu")

    except Exception as e:
        traceback.print_exc()
        raise gr.Error(f"Lỗi xử lý CSV: {type(e).__name__}: {e}")
    return excel_path,result_text


def build_stats_tab():
    
    gr.Markdown("### 📈 Data Statistics")
    excel_file_p = gr.File(
              label="Upload data files (.xlsx, .xls, .csv)",
              file_types=[".xlsx", ".xls", ".csv"],
              file_count="multiple"
            )
    

    process_type = gr.Radio(
            ["Time over", "Door", "Merge Data", "Join Data", "Cut Data", "Split By Mode", "Phase Transition Time", "Check Time", "Delete 0", "SPEC Join"],
            value="Phase Transition Time",
            label="Chế độ xử lý dữ liệu"
        )
    with gr.Row("OFF Time Setting"):
        low_temp = gr.Number(
                        label="Low Trans. Temp.",
                        value=-1 )
        high_temp = gr.Number(
                      label="High Trans. Temp.",
                      value=1 )
        time_char1 = gr.Number(
                      label="Char. Trans. Time 1",
                      value=121 )
        time_dischar1 = gr.Number(
                      label="Dischar. Trans. Time 1",
                      value=96 )
        time_char2 = gr.Number(
                      label="Char. Trans. Time 2",
                      value=133 )
        time_dischar2 = gr.Number(
                      label="Dischar. Trans. Time 2",
                      value=72 )
    with gr.Row():    
        time_diff = gr.Number(
                      label="Time diff (min) for \"Check Time\"",
                      minimum=1,
                      value=10 )
        time_data_type = gr.Radio(
            ["A-Z", "Z-A"],
            value="A-Z",
            label="File data sorting method"
        )

    merge_second_time = gr.Number(
                      label="Merge time (Seconds)",
                      minimum=1,
                      value=300 )

    with gr.Row():
        cut_start_time = gr.DateTime(
            label="[Cut Data] Thời gian bắt đầu",
            include_time=True,
            type="string",
        )
        cut_end_time = gr.DateTime(
            label="[Cut Data] Thời gian kết thúc",
            include_time=True,
            type="string",
        )
    is_fill_checked = gr.Checkbox(label="[Phase Transition Time] Fill in the data if any rows are missing", value=True)
    with gr.Accordion("ℹ️ Help", open=False):
        with gr.Row():
              gr.Markdown(
                 """
                        **⏱ Time over**  
                        Tính tổng thời gian vượt ngưỡng nhiệt độ cho phép. 
                        Tính nhiệt độ trung bình mỗi ngày 
                        
                        **🚪 Door**  
                        Tính số lần đóng/mở cửa và thời gian mở cửa trong ngày.  

                        **⛘ Merge**  
                        Gộp các file cùng 1 thời gian lại 1 file.  
                        Lưu ý: File đầu tiên sẽ được dùng làm file chuẩn để ghép các file khác vào
                        Chỉnh khoảng thời gian Merge ở [Merge time (Seconds)]

                        **⛘ Join**  
                        Nối các file lại thành 1 file theo thứ tự thời gian từ cũ đến mới.  

                        **✂️ Cut Data**  
                        Cắt dữ liệu của file đầu tiên theo thời gian bắt đầu và kết thúc.  
                        Hai mốc thời gian đều được giữ lại nếu tồn tại trong dữ liệu.  

                        **🧩 Split By Mode**  
                        Chia file đầu tiên thành nhiều sheet theo từng đoạn Mode liên tiếp.  
                        Tên sheet: DDMM_Mode hoặc DDMM-DDMM_Mode nếu đoạn dữ liệu qua ngày.  

                        **📈 Phase Transition Time**  
                        Tính thời gian chuyển pha: từ Low Temp. đến High Temp.  
                        Tham chiếu bằng [Char. Trans. Time 1],[Char. Trans. Time 2],[Dishar. Trans. Time 1],[Dishar. Trans. Time 2]
                        
                        **⏱️ Check Time**  
                        Kiểm tra dữ liệu thời gian có bị lỗi đoạn nào không. 
                        🔴 Đỏ   Missing > 1 ngày
                        🟠 Cam	Missing timestamp (bị mất dữ liệu)
                        🟡 Vàng	Duplicate timestamp
                        🟣 Tím	Logger reset time (thời gian bị quay ngược)

                        **🗵 Delete**  
                        Kiểm tra temp1-4 nếu đều bằng 0 thì xóa đi và bôi vàng. 


                        """,
              )

    stat_btn = gr.Button("🚀 Start ")

    result_text = gr.Markdown("### Result of Phase Transition Time will appear here")

    output_processed_file = gr.File(label="Download Excel")
    
    stat_btn.click(
        run_process_data,
        inputs=[excel_file_p,
               process_type, low_temp,high_temp,time_char1,time_char2,time_dischar1,time_dischar2
               ,is_fill_checked,time_diff,time_data_type,merge_second_time,cut_start_time,cut_end_time],
        outputs=[output_processed_file,result_text]
    )
    
    return output_processed_file