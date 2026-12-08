# ui/stats_tab.py
import gradio as gr
import pandas as pd

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.styles import Alignment, Font
from openpyxl.styles import PatternFill, Border, Side, Font, Alignment

import re
from datetime import datetime
import io
import os, json
import tempfile
from pathlib import Path

from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload
from googleapiclient.http import MediaIoBaseUpload
from google.oauth2 import service_account

########################## FUNCTION #########################
def calculate_consumption_rel(df):
    df = df.copy()
    df['Time'] = pd.to_datetime(df['Time'])
    df = df.sort_values('Time').set_index('Time')

    def get_value(t):
        if t in df.index:
            return df.loc[t]["Điện Năng Tiêu Thụ(EPI)"]
        return None

    results = []

    for day in sorted(set(df.index.date)):
        day_ts = pd.to_datetime(day)
        next_day_ts = day_ts + pd.Timedelta(days=1)

        try:
            v_0000 = get_value(day_ts + pd.Timedelta(hours=0))
            v_0400 = get_value(day_ts + pd.Timedelta(hours=4))
            v_0930 = get_value(day_ts + pd.Timedelta(hours=9, minutes=30))
            v_1130 = get_value(day_ts + pd.Timedelta(hours=11, minutes=30))
            v_1700 = get_value(day_ts + pd.Timedelta(hours=17))
            v_2000 = get_value(day_ts + pd.Timedelta(hours=20))
            v_2200 = get_value(day_ts + pd.Timedelta(hours=22))

            v_0000_next = get_value(next_day_ts + pd.Timedelta(hours=0))

            result = {
                "Date": day,
                "9h30-11h30": v_1130 - v_0930 if v_1130 and v_0930 else None,
                "11h30-17h": v_1700 - v_1130 if v_1700 and v_1130 else None,
                "17h-20h": v_2000 - v_1700 if v_2000 and v_1700 else None,
                "20h-22h": v_2200 - v_2000 if v_2200 and v_2000 else None,

                # 🔥 CHUẨN THEO YÊU CẦU CỦA BẠN
                "22h-4h": (
                    (v_0400 - v_0000) if v_0400 and v_0000 else 0
                ) + (
                    (v_0000_next - v_2200) if v_0000_next and v_2200 else 0
                ),

                "4h-9h30": v_0930 - v_0400 if v_0930 and v_0400 else None
            }

            results.append(result)

        except Exception as e:
            print(f"Lỗi ngày {day}: {e}")

    return pd.DataFrame(results)

def calculate_consumption_abs(df):
    df = df.copy()
    df['Time'] = pd.to_datetime(df['Time'])
    df = df.sort_values('Time').set_index('Time')

    def get_value(t):
        if t in df.index:
            return df.loc[t]["Điện Năng Tiêu Thụ(EPI)"]
        return None

    results = []

    for day in sorted(set(df.index.date)):
        day_ts = pd.to_datetime(day)
        next_day_ts = day_ts + pd.Timedelta(days=1)

        # lấy tất cả mốc
        v_0000 = get_value(day_ts + pd.Timedelta(hours=0))
        v_0400 = get_value(day_ts + pd.Timedelta(hours=4))
        v_0930 = get_value(day_ts + pd.Timedelta(hours=9, minutes=30))
        v_1130 = get_value(day_ts + pd.Timedelta(hours=11, minutes=30))
        v_1700 = get_value(day_ts + pd.Timedelta(hours=17))
        v_2000 = get_value(day_ts + pd.Timedelta(hours=20))
        v_2200 = get_value(day_ts + pd.Timedelta(hours=22))
        v_0000_next = get_value(next_day_ts + pd.Timedelta(hours=0))

        # 🔥 kiểm tra đủ dữ liệu
        required = [
            v_0000, v_0400, v_0930, v_1130,
            v_1700, v_2000, v_2200, v_0000_next
        ]

        if any(v is None for v in required):
            # bỏ ngày này
            print(f"Bỏ ngày {day} do thiếu dữ liệu")
            continue

        result = {
            "Date": day,
            "9h30-11h30": v_1130 - v_0930,
            "11h30-17h": v_1700 - v_1130,
            "17h-20h": v_2000 - v_1700,
            "20h-22h": v_2200 - v_2000,

            "22h-4h": (v_0400 - v_0000) + (v_0000_next - v_2200),

            "4h-9h30": v_0930 - v_0400
        }

        results.append(result)

    return pd.DataFrame(results)

def format_block(ws, col):
    col_letter = get_column_letter(col)
    next_col_letter = get_column_letter(col + 1)

    # 🎨 Màu
    orange_fill = PatternFill(start_color="FFC499", end_color="FFC499", fill_type="solid")
    green_dark  = PatternFill(start_color="D1F1DA", end_color="D1F1DA", fill_type="solid")
    green_light  = PatternFill(start_color="B7E1CD", end_color="B7E1CD", fill_type="solid")

    # 🧱 Viền
    thin = Side(style="thin")
    thick = Side(style="thin")

    # 🔲 Fill + border toàn block
    for r in range(36, 47):  # 36 → 46
        for c in range(col, col + 2):
            cell = ws.cell(row=r, column=c)

            # 🎯 Logic màu
            if r == 46:
                        if c == col:
                            cell.fill = green_dark   # GL46
                        else:
                            cell.fill = green_light  # GM46
            else:
                        cell.fill = orange_fill

            # 📏 Căn giữa
            cell.alignment = Alignment(horizontal="center", vertical="center")

    # 🔢 Format %
    ws[f"{col_letter}46"].number_format = "0.00%"
    ws[f"{next_col_letter}46"].number_format = "0.00%"

    # 💰 Format tiền
    for r in range(39, 46):
        ws[f"{next_col_letter}{r}"].number_format = '#,##0'

    # 🔲 Viền ngoài đậm (36–46)
    for r in range(36, 47):
        for c in range(col, col + 2):
            cell = ws.cell(row=r, column=c)

            left = thick if c == col else thin
            right = thick if c == col + 1 else thin
            top = thick if r == 36 else thin
            bottom = thick if r == 46 else thin

            cell.border = Border(left=left, right=right, top=top, bottom=bottom)

    font_tnr = Font(name="Times New Roman", size=13)
    for r in range(36, 47):
        for c in range(col, col + 2):
          ws.cell(row=r, column=c).font = font_tnr

    # In đậm tổng
    ws[f"{col_letter}45"].font = Font(name="Times New Roman", size=13, bold=True)
    ws[f"{next_col_letter}45"].font = Font(name="Times New Roman", size=13, bold=True)
    # In đậm %
    ws[f"{col_letter}46"].font = Font(name="Times New Roman", size=13, bold=True)
    ws[f"{next_col_letter}46"].font = Font(name="Times New Roman", size=13, bold=True)
    # In đậm Tiêu đề
    ws[f"{col_letter}36"].font = Font(name="Times New Roman", size=13, bold=True)
    # Chữ đỏ cho nền xanh đậm
    ws[f"{next_col_letter}46"].font = Font(bold=True, color="FF0000")

def find_first_empty_col(ws, row=36, start_col=1):
    col = start_col
    while True:
        cell = ws.cell(row=row, column=col)
        # nếu ô không có value và không thuộc merged → dùng được
        if cell.value is None and not any(
            cell.coordinate in merged for merged in ws.merged_cells.ranges):
            return col-1
        col += 2


def get_last_date_in_sheet(ws, row=36):
    last_date = None

    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=row, column=col)

        if cell.value:
            text = str(cell.value)

            match = re.search(r'\d{2}/\d{2}/\d{4}', text)
            if match:
                date_str = match.group()
                d = datetime.strptime(date_str, "%d/%m/%Y")

                if last_date is None or d > last_date:
                    last_date = d

    return last_date

def write_to_excel_ws(ws, df_consumption):
    ### -1 Lỗi không có ngày
    ###  1 thành công
    last_date = get_last_date_in_sheet(ws)

    if last_date is not None:
        next_day = last_date + pd.Timedelta(days=1)

        # chuyển về datetime cho chắc
        #df_consumption["Date"] = pd.to_datetime(df_consumption["Date"])
        df_consumption["Date"] = pd.to_datetime(df_consumption["Date"]).dt.normalize()
        next_day = pd.to_datetime(next_day).normalize()

        # kiểm tra có tồn tại ngày tiếp theo không
        if next_day not in df_consumption["Date"].values:
            print("❌ Lỗi: Không có ngày tiếp theo trong dữ liệu mới!")
            print(f"Cần ngày: {next_day.strftime('%d/%m/%Y')}")
            gr.Warning(f"Cần ngày: {next_day.strftime('%d/%m/%Y')} trong dữ liệu")
            return -1

        # 🔥 chỉ lấy từ ngày tiếp theo trở đi
        df_consumption = df_consumption[
            df_consumption["Date"] >= next_day
        ].reset_index(drop=True)
    print(f"✅ Bắt đầu ghi từ ngày: {next_day.strftime('%d/%m/%Y')}")
    gr.Info(f"✅ Bắt đầu ghi từ ngày: {next_day.strftime('%d/%m/%Y')}")


    #start_col = column_index_from_string("GL")
    start_col = find_first_empty_col(ws, row=36, start_col=1)
    #print(start_col)

    for i, row in df_consumption.iterrows():
        col = start_col + i * 2  # cách 2 cột
        col_letter = get_column_letter(col)

        # # Ghi ngày (ô 36)
        # Merge 2x2: GL36:GM37
        ws.merge_cells(f"{col_letter}36:{get_column_letter(col+1)}37")
        # Tạo tiêu đề
        date_str = row["Date"].strftime("%d/%m/%Y")

        title = f"Có pin lạnh VOX ngày {date_str}" + chr(10) + "(Chạy bộ điều khiển VEEVOX- full day)"

        # set alignment cho toàn vùng merge
        for r in [36, 37]:
            for c in [col, col+1]:
                ws.cell(row=r, column=c).alignment = Alignment(
                    wrap_text=True,
                    horizontal="center",
                    vertical="center"
                )

        # set value # Ghi vào ô đầu (GL36)
        ws[f"{col_letter}36"].value = title


##############################################################################
        # # merge từng dòng (KHÔNG merge 2 hàng)
        # ws.merge_cells(f"{col_letter}36:{get_column_letter(col+1)}36")
        # ws.merge_cells(f"{col_letter}37:{get_column_letter(col+1)}37")

        # date_str = row["Date"].strftime("%d/%m/%Y")

        # # dòng 1
        # cell1 = ws[f"{col_letter}36"]
        # cell1.value = f"Có pin lạnh VOX ngày {date_str}"

        # # dòng 2
        # cell2 = ws[f"{col_letter}37"]
        # cell2.value = "(Chạy bộ điều khiển VEEVOX- full day)"

        # # format chung
        # for cell in [cell1, cell2]:
        #     cell.alignment = Alignment(
        #         horizontal="center",
        #         vertical="center"
        #     )
        #     cell.font = Font(name="Times New Roman", size=13, bold=True)
##############################################################################

        # # set height
        ws.row_dimensions[36].height = 40
        ws.row_dimensions[37].height = 20
        #Bạn có thể fix cứng luôn (ổn định hơn AutoFit):
        ws.column_dimensions[get_column_letter(col)].width = 26
        ws.column_dimensions[get_column_letter(col+1)].width = 17

        # Xác định vị trí cột
        formula_col = col + 1
        formula_col_letter = get_column_letter(formula_col)

        # Ghi nhãn giá trị
        ws[f"{col_letter}38"] = "Điện năng tiêu thụ (KWh)"
        ws[f"{formula_col_letter}38"] = "Số tiền (VND)"
        # Ghi 6 giá trị (39 → 44)
        values = [
            row["9h30-11h30"],
            row["11h30-17h"],
            row["17h-20h"],
            row["20h-22h"],
            row["22h-4h"],
            row["4h-9h30"]
        ]

        for j, val in enumerate(values):
            ws[f"{col_letter}{39 + j}"] = val

            # cột bên phải (GM, GO, GQ...)
            row_excel = 39 + j

            ws[f"{formula_col_letter}{39 + j}"] = (
                f"={col_letter}{row_excel}*$C${row_excel}"
            )

            # --- TÍNH TỔNG ---
            ws[f"{col_letter}45"] = f"=SUM({col_letter}39:{col_letter}44)"

            formula_col_letter = get_column_letter(col + 1)
            ws[f"{formula_col_letter}45"] = f"=SUM({formula_col_letter}39:{formula_col_letter}44)"

            # --- TÍNH % ---
            ws[f"{col_letter}46"] = f"=({col_letter}45-$D$20)/$D$20"
            ws[f"{formula_col_letter}46"] = f"=({formula_col_letter}45-$E$20)/$E$20"

        # formar block
        format_block(ws, col)
    return 1


########################################################################################################
def download_excel(file_id, creds):

    service = build('drive', 'v3', credentials=creds)

    request = service.files().get_media(fileId=file_id)

    fh = io.BytesIO()
    downloader = MediaIoBaseDownload(fh, request)

    done = False
    while not done:
        _, done = downloader.next_chunk()

    fh.seek(0)
    return fh


def edit_excel(file_bytes, df_consumption):
    wb = load_workbook(file_bytes)
    ws = wb["MCD Freezer - Tiêu thụ điện năn"]  # đổi tên sheet nếu cần

    # 👉 gọi hàm bạn đã viết
    status_writing = write_to_excel_ws(ws, df_consumption)
    if status_writing == -1:
      return None
    # lưu lại vào memory

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return output

def upload_excel(file_id, file_bytes, creds):


    service = build('drive', 'v3', credentials=creds)

    media = MediaIoBaseUpload(
        file_bytes,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    service.files().update(
        fileId=file_id,
        media_body=media
    ).execute()

def update_excel_on_drive(file_id, df_consumption, creds):
    # 1. tải file
    file_bytes = download_excel(file_id, creds)

    # 2. chỉnh sửa
    updated_file = edit_excel(file_bytes, df_consumption)
    if updated_file is None:
      print("Lỗi không cập nhật file")
      gr.Warning("Không cập nhật file")
      return

    # 3. upload lại
    upload_excel(file_id, updated_file, creds)

    print("✅ Đã cập nhật file thành công!")
    gr.Success("✅ Đã cập nhật file thành công!")


def get_creds():
    SCOPES = ['https://www.googleapis.com/auth/drive']

    # 🔐 đọc từ ENV (Hugging Face Secret)
    ## COLAB
    # from google.colab import userdata
    # creds_dict = json.loads(userdata.get('GOOGLE_CREDENTIALS'))  

    ## HUGING FACE
    creds_dict = json.loads(os.environ["GOOGLE_CREDENTIALS"])
    
    creds = service_account.Credentials.from_service_account_info(
        creds_dict, scopes=SCOPES
    )

    return creds

######################################################################3



###############################################################################
def run_comsumption_data(excel_file_consumption,customer_option):
    #file_id = "1b7RATG5yuSDHNNsKbLzOmPKox-cHnzaU"  # đúng format
    if customer_option != "Mc Donald's":
        raise gr.Error(f"Vui lòng chọn Khách hàng")
    
    file_id = "1cbcKg1o0VAkK3GkmmZmDdxo-xCkv22Cc"
    
    file_consumption_path = excel_file_consumption[0].name
    df = pd.read_excel(file_consumption_path)

    with pd.ExcelWriter("output.xlsx", engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Raw Data")

        consumption_df = calculate_consumption_abs(df)
        consumption_df.to_excel(writer, sheet_name="Consumption", index=False)

    creds = get_creds()
    update_excel_on_drive(file_id, consumption_df, creds)
    
    return "output.xlsx"

# Daily Energy settings (independent of Customer Report)
EPI_CHECK_WINDOW_MIN = 10
EPI_RECOVERY_SAMPLES = 3
EPI_DROP_TOLERANCE = 0.1
RESET_MIN_SAMPLES = 5
MIDNIGHT_TOLERANCE_MIN = 5
AUTO_CORRECT_TEMP_ERROR = True
ALLOW_RESET_ESTIMATION = False


def resolve_energy_columns(df, source="Auto", time_col="Time", epi_col="Điện Năng Tiêu Thụ(EPI)"):
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    if df.columns.duplicated().any():
        raise ValueError("Tên cột bị trùng sau khi loại khoảng trắng")
    presets = {"ERA": (("Datetime",), ("energy_kwh",)),
               "VEEVOX": (("Time",), ("Điện Năng Tiêu Thụ(EPI)",)),
               "VOX Cool": (("Datetime", "Time"), ("Total Import CT",))}
    if source == "Auto":
        matches = [k for k, (time_names, energy_names) in presets.items()
                   if any(c in df for c in time_names) and any(c in df for c in energy_names)]
        if len(matches) != 1:
            raise ValueError("Không nhận diện duy nhất nguồn dữ liệu; hãy chọn ERA, VEEVOX, VOX Cool hoặc Custom")
        source = matches[0]
    if source in presets:
        time_names, energy_names = presets[source]
        time_candidates = [c for c in time_names if c in df]
        if len(time_candidates) != 1:
            raise ValueError(f"Cần đúng một cột thời gian trong {time_names}; tìm thấy {time_candidates}. Hãy chọn Custom.")
        time_col = time_candidates[0]
        candidates = [c for c in energy_names if c in df]
        if len(candidates) != 1:
            raise ValueError(f"Cần đúng một cột EPI trong {energy_names}; tìm thấy {candidates}. Hãy chọn Custom để chỉ định cột.")
        epi_col = candidates[0]
    else:
        time_col, epi_col = time_col.strip(), epi_col.strip()
    if time_col not in df or epi_col not in df:
        raise ValueError(f"Thiếu cột {time_col!r} hoặc {epi_col!r}. Các cột: {list(df.columns)}")
    return df, source, time_col, epi_col


def parse_energy_times(column):
    """Đọc định dạng thời gian độc lập với nguồn; ngày/tháng theo thứ tự Việt Nam."""
    if pd.api.types.is_datetime64_any_dtype(column):
        times = pd.to_datetime(column, errors="coerce")
        if times.dt.tz is not None:
            times = times.dt.tz_convert("Asia/Ho_Chi_Minh").dt.tz_localize(None)
        return times
    text = column.astype("string").str.strip()
    times = pd.Series(pd.NaT, index=column.index, dtype="datetime64[ns]")
    formats = ("%H:%M:%S %d-%m-%Y", "%Y/%m/%d %H:%M:%S",
               "%Y-%m-%d %H:%M:%S", "%d/%m/%Y %H:%M:%S",
               "%d-%m-%Y %H:%M:%S", "%d/%m/%Y %I:%M %p",
               "%Y-%m-%d %H:%M:%S.%f", "%Y/%m/%d %H:%M:%S.%f")
    for fmt in formats:
        mask = times.isna() & text.notna()
        if not mask.any():
            break
        times.loc[mask] = pd.to_datetime(text.loc[mask], format=fmt, errors="coerce")
    # Fallback cho ISO có timezone và các định dạng khác; không coi số là timestamp.
    mask = times.isna() & text.notna() & ~text.str.fullmatch(r"[+-]?\d+(?:\.\d+)?", na=False)
    if mask.any():
        def parse_one(value):
            try:
                stamp = pd.to_datetime(value, errors="coerce", dayfirst=not bool(re.match(r"^\d{4}[-/]", value)))
                if pd.notna(stamp) and stamp.tzinfo is not None:
                    stamp = stamp.tz_convert("Asia/Ho_Chi_Minh").tz_localize(None)
                return stamp
            except (ValueError, TypeError, OverflowError):
                return pd.NaT
        times.loc[mask] = text.loc[mask].map(parse_one)
    return times


def calc_daily_energy_from_epi(df, time_col="Time", epi_col="Điện Năng Tiêu Thụ(EPI)",
                               tolerance_minutes=MIDNIGHT_TOLERANCE_MIN, source="Custom", return_quality=False):
    df, source, time_col, epi_col = resolve_energy_columns(df, source, time_col, epi_col)
    tol = float(tolerance_minutes)
    if not 0 <= tol <= 60:
        raise ValueError("Sai lệch cho phép phải từ 0 đến 60 phút")
    times = parse_energy_times(df[time_col])
    if not times.notna().any():
        raise ValueError(f"Không đọc được thời gian trong cột {time_col!r}")
    values = pd.to_numeric(df[epi_col].astype(str).str.strip().str.replace(",", ".", regex=False), errors="coerce")
    energy_valid = values.ge(0) & values.lt(float("inf"))
    if not energy_valid.any():
        raise ValueError(f"Không có giá trị EPI hợp lệ trong cột {epi_col!r}")
    valid_mask = times.notna() & energy_valid
    events = []
    def event(start, end, kind, before, after, count, action):
        events.append({"Start Time": start, "End Time": end, "Type": kind,
                       "EPI Before": before, "EPI After": after, "Samples": count, "Action": action})
    for idx in range(len(df)):
        if not valid_mask.iloc[idx]:
            event(times.iloc[idx], times.iloc[idx], "Invalid sample", None, str(df[epi_col].iloc[idx]), 1, "Excluded")
    valid = pd.DataFrame({"time": times[valid_mask], "epi": values[valid_mask]}).sort_values("time", kind="stable")
    if valid.empty:
        raise ValueError("Không có dòng nào đồng thời có thời gian và EPI hợp lệ")
    if valid.groupby("time")["epi"].nunique().gt(1).any():
        raise ValueError("Có timestamp trùng với EPI khác nhau; cần kiểm tra dữ liệu gốc")
    raw = valid.drop_duplicates("time").set_index("time")["epi"]
    clean = raw.copy()
    ts, vals = raw.index, raw.to_numpy()
    i = 1
    anchor = 0
    eps = 1e-9
    while i < len(raw):
        base = vals[anchor]
        if vals[i] >= base - eps:
            anchor = i
            i += 1
            continue
        if base - vals[i] <= EPI_DROP_TOLERANCE + eps:
            clean.iloc[i] = float("nan")
            event(ts[i], ts[i], "Small decrease", float(base), float(vals[i]), 1, "Excluded")
            i += 1
            continue
        limit = ts[i] + pd.Timedelta(minutes=EPI_CHECK_WINDOW_MIN)
        stop = int(ts.searchsorted(limit, side="right"))
        recovery = None
        for j in range(i + 1, stop - EPI_RECOVERY_SAMPLES + 1):
            seq = vals[j:j + EPI_RECOVERY_SAMPLES]
            if all(v >= base - eps for v in seq) and all(seq[k] >= seq[k-1] - eps for k in range(1, len(seq))):
                recovery = j
                break
        if recovery is not None and AUTO_CORRECT_TEMP_ERROR:
            clean.iloc[i:recovery] = float("nan")
            event(ts[i], ts[recovery-1], "Temporary error", float(base), float(vals[i]), recovery-i, "Excluded; recovery confirmed")
            i = recovery
            continue
        seq = vals[i:stop]
        probable = (len(seq) >= RESET_MIN_SAMPLES and ts[-1] >= limit and
                    all(v < base - EPI_DROP_TOLERANCE - eps for v in seq) and
                    all(seq[k] >= seq[k-1] - eps for k in range(1, len(seq))) and
                    seq[-1] > seq[0] + eps)
        kind = "Probable reset" if probable else "Unconfirmed anomaly"
        event(ts[i], ts[i], kind, float(base), float(vals[i]), 1, "Flagged; not corrected")
        anchor = i
        i += 1
    series = clean.dropna()
    days = pd.date_range(times.min().normalize(), times.max().normalize(), freq="D")
    boundaries = days.append(pd.DatetimeIndex([days[-1] + pd.Timedelta(days=1)]))
    indices = series.index.get_indexer(boundaries, method="nearest", tolerance=pd.Timedelta(minutes=tol))
    rows = []
    for i, day in enumerate(days):
        a, b = indices[i:i+2]
        start = series.index[a] if a >= 0 else None
        end = series.index[b] if b >= 0 else None
        e0 = float(series.iloc[a]) if a >= 0 else None
        e1 = float(series.iloc[b]) if b >= 0 else None
        lo = min(day, start) if start is not None else day
        hi = max(boundaries[i+1], end) if end is not None else boundaries[i+1]
        relevant = [ev for ev in events if pd.notna(ev["Start Time"]) and (ev["Start Time"] < hi or (end is not None and ev["Start Time"] == end)) and ev["End Time"] >= lo]
        resets = [ev for ev in relevant if ev["Type"] == "Probable reset"]
        unknown = [ev for ev in relevant if ev["Type"] == "Unconfirmed anomaly"]
        errors = sum(ev["Samples"] for ev in relevant if ev["Type"] in ("Temporary error", "Small decrease", "Invalid sample"))
        energy = None
        if a < 0 or b < 0:
            status = "Missing data"
        elif unknown:
            status = "Unconfirmed anomaly"
        elif resets:
            if ALLOW_RESET_ESTIMATION and all(start < ev["Start Time"] <= end for ev in resets):
                energy = e1 - e0 + sum(ev["EPI Before"] - ev["EPI After"] for ev in resets)
                status = "Reset detected - Estimated"
            else:
                status = "Probable reset"
        elif e1 < e0:
            status = "EPI decrease"
        else:
            energy = e1 - e0
            status = "OK" if start == day and end == boundaries[i+1] else "Approximate"
            if errors:
                status += " / Temporary or invalid sample"
        rows.append({"Date": day.date(), "Start Time": start, "End Time": end,
                     "EPI Start": e0, "EPI End": e1, "Energy (kWh)": energy,
                     "Error samples": errors, "Reset count": len(resets), "Status": status})
    result = pd.DataFrame(rows)
    quality = pd.DataFrame(events, columns=["Start Time", "End Time", "Type", "EPI Before", "EPI After", "Samples", "Action"])
    return (result, quality) if return_quality else result


def read_daily_energy_file(path, source, sheet_name, time_col, epi_col):
    ext = path.suffix.lower()
    if ext == ".csv":
        return pd.read_csv(path)
    if ext not in (".xls", ".xlsx"):
        raise ValueError("Chỉ hỗ trợ XLS, XLSX và CSV")
    engine = "xlrd" if ext == ".xls" else "openpyxl"
    try:
        with pd.ExcelFile(path, engine=engine) as book:
            if sheet_name.strip():
                return book.parse(sheet_name.strip())
            if source == "Custom":
                return book.parse(0)
            matches = []
            for name in book.sheet_names:
                head = book.parse(name, nrows=0)
                try:
                    resolve_energy_columns(head, source, time_col, epi_col)
                    matches.append(name)
                except ValueError:
                    pass
            if len(matches) != 1:
                raise ValueError(f"Không tìm được duy nhất sheet dữ liệu; hãy nhập tên sheet. Các sheet: {book.sheet_names}")
            return book.parse(matches[0])
    except ImportError as e:
        if ext == ".xls":
            raise ValueError("Cần cài xlrd==2.0.2 để đọc XLS tự động") from e
        raise


def run_daily_energy(files, time_col, epi_col, sheet_name, tolerance_minutes, source="Auto"):
    if not files or len(files) != 1:
        raise gr.Error("Vui lòng chọn đúng một file dữ liệu")
    path = Path(getattr(files[0], "name", files[0]))
    try:
        df = read_daily_energy_file(path, source, sheet_name, time_col, epi_col)
        result, quality = calc_daily_energy_from_epi(df, time_col, epi_col, tolerance_minutes, source, True)
        output = Path(tempfile.mkdtemp(prefix="daily_energy_")) / f"{path.stem}_daily_energy.xlsx"
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="Raw Data", index=False)
            result.to_excel(writer, sheet_name="DailyEnergy", index=False)
            quality.to_excel(writer, sheet_name="DataQuality", index=False)
        return str(output)
    except Exception as e:
        raise gr.Error(f"Lỗi tính điện năng hàng ngày: {e}") from e


def build_consumption_tab():
    
    gr.Markdown("### 📈 Energy Statistics")
    excel_file_consumption = gr.File(
              label="Upload data files (.xlsx, .xls, .csv)", 
              file_types=[".xlsx", ".xls", ".csv"],
              file_count="multiple"
            )
    

    mode = gr.Radio(["Daily Energy Consumption", "Customer Report"],
                    value="Daily Energy Consumption", label="Chế độ xử lý")
    with gr.Group(visible=True) as daily_settings:
        source = gr.Radio(["Auto", "VEEVOX", "ERA", "VOX Cool", "Custom"], value="Auto", label="Data Source")
        with gr.Group(visible=False) as custom_settings:
            time_col = gr.Textbox(value="Time", label="Tên cột thời gian")
            epi_col = gr.Textbox(value="Điện Năng Tiêu Thụ(EPI)", label="Tên cột EPI")
        source.change(lambda value: gr.update(visible=value == "Custom"), inputs=source, outputs=custom_settings)
        sheet_name = gr.Textbox(value="", label="Tên sheet Excel (trống = tự nhận diện; Custom = sheet đầu tiên)")
        tolerance = gr.Number(value=MIDNIGHT_TOLERANCE_MIN, minimum=0, maximum=60, label="Sai lệch mốc 00:00 (phút)")

    customer_option = gr.Radio(
            ["Mc Donald's", "Customer2", "Customer3"],
            label="Chọn khách hàng", visible=False
        )
    with gr.Accordion("ℹ️ Help", open=False):
        with gr.Row():
              gr.Markdown(
                """
                **Daily Energy Consumption:** Tính kWh từ hai mốc 00:00 liên tiếp;
                dùng mẫu thực gần nhất trong sai lệch cho phép. Ngày thiếu mốc
                được đánh dấu. Mẫu lỗi tạm thời được loại khỏi phép tính khi xác nhận phục hồi;
                reset hoặc bất thường chưa rõ được cảnh báo. Xuất Raw Data, DailyEnergy, DataQuality.
                Auto nhận diện ERA, VEEVOX và VOX Cool (Total Import CT với Time hoặc Datetime).
                XLS được đọc tự động bằng xlrd. Không cập nhật Google Drive.

                **Customer Report:** Giữ nguyên báo cáo 6 khung giờ và cập nhật Google Drive.
                """,
              )

    stat_btn = gr.Button("🚀 Start ")

    output_processed_file = gr.File(label="Download Excel")
    
    def toggle_mode(selected):
        daily = selected == "Daily Energy Consumption"
        return gr.update(visible=daily), gr.update(visible=not daily)

    mode.change(toggle_mode, inputs=mode, outputs=[daily_settings, customer_option])

    def run_selected(files, selected, customer, time_name, epi_name, sheet, tol, data_source):
        if selected == "Daily Energy Consumption":
            return run_daily_energy(files, time_name, epi_name, sheet, tol, data_source)
        if not files:
            raise gr.Error("Vui lòng chọn file dữ liệu")
        return run_comsumption_data(files, customer)

    stat_btn.click(
        run_selected,
        inputs=[excel_file_consumption, mode, customer_option, time_col, epi_col, sheet_name, tolerance, source],
        outputs=[output_processed_file]
    )
    
    return output_processed_file