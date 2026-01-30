# ui/stats_tab.py
import gradio as gr
from IPython import get_ipython
from IPython.display import display
import pandas as pd
import matplotlib.pyplot as plt
import os
import matplotlib.dates as mdates
from matplotlib.ticker import MaxNLocator # Moved this import here
import math
import datetime
import traceback
#########
def calc_daily_overtemp_hours_like_old(
    df_raw: pd.DataFrame,
    temp_col: str,
    threshold: float = -18, 
    name_col: str = "OverTemp_hours" ,
):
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

def run_process_data(excel_file_p, process_type):
    try:
                    # Chuẩn hóa excel_file
        temp_dir = "/tmp/temp_csv"
        os.makedirs(temp_dir, exist_ok=True)
        excel_path = os.path.join(temp_dir, "processed.xlsx")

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
    return excel_path

def build_stats_tab():
    
    gr.Markdown("### 📈 Data Statistics")
    excel_file_p = gr.File(
              label="Upload data files (.xlsx, .xls, .csv)",
              file_types=[".xlsx", ".xls", ".csv"],
              file_count="multiple"
            )
    

    process_type = gr.Radio(
            ["Time over", "Door", "Avg Temp"],
            value="Time over",
            label="Chế độ xử lý dữ liệu"
        )
    stat_btn = gr.Button("🚀 Start ")
    output_processed_file = gr.File(label="Download Excel")
    stat_btn.click(
        run_process_data,
        inputs=[excel_file_p,
               process_type],
        outputs=output_processed_file
    )

    return output_processed_file
