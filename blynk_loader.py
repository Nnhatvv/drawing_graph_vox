# blynk_loader.py
import os
import io
import zipfile
import requests
import pandas as pd


# =========================
# CẤU HÌNH CACHE
# =========================

# =========================
# PATH TƯƠNG THÍCH COLAB + HUGGING
# =========================
BASE_DIR = os.getcwd()
#DEFAULT_CACHE_DIR = "blynk_cache"
DEFAULT_CACHE_DIR = os.path.join(BASE_DIR, "blynk_cache")

# =========================
# HÀM TẢI CSV CÓ CACHE
# =========================
def get_blynk_csv_cached(
    api_url: str,
    suffix: str,
    cache_dir: str = DEFAULT_CACHE_DIR,
    timeout: int = 15,
) -> pd.DataFrame:
    """
    Tải dữ liệu CSV từ Blynk API (qua link zip) với cơ chế cache.

    Parameters
    ----------
    api_url : str
        URL API Blynk (JSON trả về link zip)
    suffix : str
        Tên định danh (def, comp, fan, power, energy...)
    cache_dir : str
        Thư mục cache
    timeout : int
        Timeout request (giây)

    Returns
    -------
    pandas.DataFrame
    """

    os.makedirs(cache_dir, exist_ok=True)
    cache_file = os.path.join(cache_dir, f"blynk_{suffix}.csv")

    # ===== DÙNG CACHE =====
    if os.path.exists(cache_file):
        print(f"[CACHE] {cache_file}")
        return pd.read_csv(cache_file)

    # ===== GỌI API =====
    print(f"[API] Download {suffix}")
    r = requests.get(api_url, timeout=timeout)
    r.raise_for_status()

    link_zip = r.json()["link"]

    zreq = requests.get(link_zip, timeout=timeout)
    zreq.raise_for_status()

    with zipfile.ZipFile(io.BytesIO(zreq.content)) as z:
        csv_name = next(f for f in z.namelist() if f.endswith(".csv"))
        with z.open(csv_name) as f:
            df = pd.read_csv(f)

    df.to_csv(cache_file, index=False)
    print(f"[SAVE] {cache_file}")

    return df


# =========================
# HÀM GỘP NHIỀU PIN
# =========================
def merge_blynk_pins(
    urls: dict,
    cache_dir: str = DEFAULT_CACHE_DIR,
    time_col: str = "Time",
) -> pd.DataFrame:
    """
    Gộp nhiều pin Blynk theo phút (floor minute)
    GIỮ NGUYÊN TIÊU ĐỀ GỐC, TỰ XỬ LÝ TRÙNG CỘT
    """

    df_out = None
    used_columns = set()

    for key, url in urls.items():
        # ✅ suffix cố định = key
        df = get_blynk_csv_cached(url, key, cache_dir)

        if time_col not in df.columns:
            raise ValueError(f"Không tìm thấy cột '{time_col}'")

        df[time_col] = pd.to_datetime(df[time_col], errors="coerce")
        df = df.dropna(subset=[time_col])

        df["match_key"] = df[time_col].dt.floor("min")

        value_cols = [c for c in df.columns if c not in [time_col, "match_key"]]

        rename_map = {}
        for c in value_cols:
            new_c = c
            counter = 2
            while new_c in used_columns:
                new_c = f"{c}__{counter}"
                counter += 1
            rename_map[c] = new_c
            used_columns.add(new_c)

        df_pin = df[["match_key"] + value_cols].rename(columns=rename_map)

        if df_out is None:
            df_out = df_pin
        else:
            df_out = df_out.merge(df_pin, on="match_key", how="outer")

    return (
        df_out
        .sort_values("match_key")
        .reset_index(drop=True)
    )


# =========================
# HÀM GHI VÀ MERGE VÀO EXCEL
# =========================
def merge_into_excel(
    excel_path: str,
    sheet2_df: pd.DataFrame,
    datetime_col: str = "datetime",
    sheet2_name: str = "Sheet2",
):
    """
    Ghi Sheet2 và merge vào Sheet1
    GIỮ NGUYÊN TÊN CỘT GỐC – KHÔNG sheet2_
    Logic giống VBA: chỉ thêm cột mới
    """

    xls = pd.ExcelFile(excel_path)
    sheets = xls.sheet_names

    df1 = pd.read_excel(xls, sheet_name=sheets[0])
    df2 = sheet2_df.copy()

    # Chuẩn hóa thời gian
    df1[datetime_col] = pd.to_datetime(df1[datetime_col], errors="coerce")
    df2["match_key"] = pd.to_datetime(df2["match_key"], errors="coerce")

    df1["match_key"] = df1[datetime_col].dt.floor("min")

    # === CHỈ LẤY CỘT CHƯA CÓ TRONG SHEET1 ===
    new_cols = [
        c for c in df2.columns
        if c not in df1.columns or c == "match_key"
    ]

    df2_merge = df2[new_cols]

    df_out = df1.merge(
        df2_merge,
        on="match_key",
        how="left",
    )

    with pd.ExcelWriter(
        excel_path,
        engine="openpyxl",
        mode="a",
        if_sheet_exists="replace",
    ) as writer:
        df_out.to_excel(writer, sheet_name=sheets[0], index=False)
        df2.to_excel(writer, sheet_name=sheet2_name, index=False)

    print("[OK] Merge xong – giữ nguyên tiêu đề cột")
    
    return excel_path
