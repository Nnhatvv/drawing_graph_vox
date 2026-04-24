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

def build_consumption_tab():
    
    gr.Markdown("### 📈 Energy Statistics")
    excel_file_consumption = gr.File(
              label="Upload data files (.xlsx, .csv)", 
              file_types=[".xlsx", ".csv"], # [".xlsx", ".xls", ".csv"]
              file_count="multiple"
            )
    

    customer_option = gr.Radio(
            ["Mc Donald's", "Customer2", "Customer3"],
            label="Chọn khách hàng"
        )
    with gr.Accordion("ℹ️ Help", open=False):
        with gr.Row():
              gr.Markdown(
                """


                """,
              )

    stat_btn = gr.Button("🚀 Start ")

    output_processed_file = gr.File(label="Download Excel")
    
    stat_btn.click(
        run_comsumption_data,
        inputs=[excel_file_consumption,
               customer_option],
        outputs=[output_processed_file]
    )
    
    return output_processed_file