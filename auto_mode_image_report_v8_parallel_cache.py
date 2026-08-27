from datetime import datetime
import pandas as pd

# =========================================================
# CẤU HÌNH PHỤ TRỢ CHO HÀM TÁCH MODE
# =========================================================
MODE_COLUMN = "Mode"

MODE_TITLES = {
    1: "HÌNH ẢNH PIN LẠNH TRONG KHO CHẠY -22 ~ 26°C SẠC 13H",
    3: "HÌNH ẢNH PIN LẠNH TRONG KHO XẢ -18 ~ 19°C",
}

BASE_CYCLE_1_DATETIME = datetime(2026, 8, 13, 17, 25, 00)


# =========================================================
# CÁC HÀM PHỤ TRỢ BẮT BUỘC
# =========================================================
def normalize_mode(value):
    if pd.isna(value):
        return None
    try:
        number = float(value)
        if number.is_integer():
            return int(number)
    except (TypeError, ValueError):
        pass
    return str(value).strip()


def format_segment_date_range(start_dt, end_dt):
    """Tạo chuỗi ngày để thêm vào tiêu đề slide."""
    if start_dt.date() == end_dt.date():
        return start_dt.strftime("%d/%m/%Y")

    if start_dt.year == end_dt.year and start_dt.month == end_dt.month:
        return f"{start_dt:%d}-{end_dt:%d/%m/%Y}"

    if start_dt.year == end_dt.year:
        return f"{start_dt:%d/%m}-{end_dt:%d/%m/%Y}"

    return f"{start_dt:%d/%m/%Y}-{end_dt:%d/%m/%Y}"


# =========================================================
# HÀM CHÍNH ĐƯỢC IMPORT VÀO APP.PY
# =========================================================
def split_data_by_mode_segments(df, time_col, mode_col=MODE_COLUMN):
    if mode_col not in df.columns:
        matches = [c for c in df.columns if str(c).strip().lower() == mode_col.lower()]
        if not matches:
            raise ValueError(f"Không tìm thấy cột '{mode_col}'. Các cột: {list(df.columns)}")
        mode_col = matches[0]

    work = df.copy()
    work[time_col] = pd.to_datetime(work[time_col], errors="coerce")
    work = work.dropna(subset=[time_col]).sort_values(time_col, kind="stable").reset_index(drop=True)

    if work.empty:
        raise ValueError("Không có dòng thời gian hợp lệ trong file dữ liệu")

    mode_for_group = work[mode_col].astype("object").where(work[mode_col].notna(), "__MODE_NA__")
    segment_id = mode_for_group.ne(mode_for_group.shift()).cumsum()

    segments = []
    for _, segment in work.groupby(segment_id, sort=False):
        mode = normalize_mode(segment[mode_col].iloc[0])
        if mode not in MODE_TITLES:
            continue

        start_time = segment[time_col].iloc[0].to_pydatetime()
        end_time = segment[time_col].iloc[-1].to_pydatetime()
        date_range = format_segment_date_range(start_time, end_time)

        segments.append({
            "mode": mode,
            "title": f"{MODE_TITLES[mode]}\n({date_range})",
            "start_time": start_time,
            "end_time": end_time,
            "rows": len(segment),
        })

    # Đánh số thứ tự chu kỳ sạc xả từ mốc BASE_CYCLE_1_DATETIME
    charge_count = 0
    for idx, seg in enumerate(segments):
        if seg["mode"] == 1:
            if BASE_CYCLE_1_DATETIME is None or seg["start_time"] >= BASE_CYCLE_1_DATETIME:
                charge_count += 1
                seg["cycle_num"] = charge_count
            else:
                seg["cycle_num"] = None

            if idx + 1 < len(segments) and segments[idx + 1]["mode"] == 3:
                seg["cycle_end_time"] = segments[idx + 1]["end_time"]
            else:
                seg["cycle_end_time"] = seg["end_time"]

            seg["cycle_date_range"] = format_segment_date_range(seg["start_time"], seg["cycle_end_time"])

    return segments