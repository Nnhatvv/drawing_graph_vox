import os
import re
import math
import bisect
import hashlib
import tempfile
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from datetime import datetime, timedelta
from urllib.parse import parse_qs, urlparse

import cv2
import pandas as pd
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

# =========================================================
# CẤU HÌNH - CHỈ CẦN SỬA PHẦN NÀY
# =========================================================
# Nguồn Excel:
#   "google_drive": tải/đọc Excel hoặc Google Sheets từ Drive.
#   "local"       : dùng EXCEL_FILE trên máy như bản cũ.
EXCEL_SOURCE = "google_drive"
EXCEL_FILE = ""
EXCEL_FILE = ""
# Chỉ dùng khi EXCEL_SOURCE = "google_drive".
# Có thể dán URL file Excel, URL Google Sheets hoặc chỉ nhập File ID.
GOOGLE_DRIVE_EXCEL_FILE = ""
GOOGLE_DRIVE_EXCEL_CACHE_DIR = str(
    Path(__file__).resolve().with_name("google_drive_excel_cache")
)

# Nguồn ảnh:
#   "google_drive": đọc ảnh trực tiếp từ thư mục Google Drive online.
#   "local"       : quét thư mục trên máy giống bản v6.
IMAGE_SOURCE = "google_drive"

# Chỉ dùng khi IMAGE_SOURCE = "local".
# Ảnh có tên ví dụ: 2026-08-18_14-30-03.jpg
IMAGE_ROOT = ""
SEARCH_IMAGES_RECURSIVELY = True

# Chỉ dùng khi IMAGE_SOURCE = "google_drive".
# Có thể dán URL folder hoặc chỉ nhập Folder ID.
GOOGLE_DRIVE_FOLDER = ""

GOOGLE_DRIVE_SEARCH_RECURSIVELY = True

# Tạo Desktop OAuth credential trên Google Cloud, tải JSON về và đặt cạnh file code.
# Lần chạy đầu trình duyệt sẽ mở để đăng nhập Google; token được lưu để lần sau tự chạy.
GOOGLE_CREDENTIALS_FILE = str(Path(__file__).resolve().with_name("credentials.json"))
GOOGLE_TOKEN_FILE = str(Path(__file__).resolve().with_name("token.json"))

# Cache ảnh Drive nằm cạnh file code. Ảnh không đổi sẽ không phải tải lại.
GOOGLE_DRIVE_CACHE_DIR = str(
    Path(__file__).resolve().with_name("google_drive_image_cache")
)

# Số ảnh tải/crop đồng thời. Khuyến nghị 4; mạng mạnh có thể thử 6-8.
# Đặt = 1 nếu muốn chạy tuần tự như bản cũ.
GOOGLE_DRIVE_DOWNLOAD_WORKERS = 4

# Lọc theo NGÀY BẮT ĐẦU của chu kỳ:
#   None         : hỏi trên màn hình mỗi lần chạy.
#   "0"          : lấy toàn bộ chu kỳ, không hỏi.
#   "2026-08-18" : lấy từ chu kỳ đầu tiên bắt đầu ngày 18 trở đi, không hỏi.
CYCLE_START_DATE = None

# Tên cột trong Excel. Nếu TIME_COLUMN = None, chương trình tự tìm.
TIME_COLUMN = None
MODE_COLUMN = "Mode"

# Chỉ tạo slide cho 2 Mode này.
MODE_TITLES = {
    1: "HÌNH ẢNH PIN LẠNH TRONG KHO CHẠY -22 ~ 26°C SẠC 13H",
    3: "HÌNH ẢNH PIN LẠNH TRONG KHO XẢ -18 ~ 19°C",
}

# Làm tròn lên mốc thời gian kế tiếp theo khoảng này.
# Ví dụ = 10:
#   10:08:00 -> 10:10:00
#   10:10:00 -> 10:10:00
#   10:10:35 -> 10:20:00
IMAGE_INTERVAL_MINUTES = 10

# Giới hạn độ lệch tối đa khi tìm ảnh biên gần nhất theo PHÚT.
# Nếu None thì luôn lấy ảnh gần nhất.
MAX_NEAREST_MINUTES = IMAGE_INTERVAL_MINUTES - 2

# Nếu True: khi so thời gian ảnh sẽ bỏ qua giây.
# Ví dụ 18:50:35 được xem như 18:50.
IGNORE_SECONDS_WHEN_MATCHING = True

# Crop vùng pin giống file slide cũ.
ENABLE_CROP_PIN_AREA = True
CROP_X1 = 0.12
CROP_Y1 = 0.13
CROP_X2 = 0.72
CROP_Y2 = 0.86

# Bố cục PowerPoint.
LOGO_PATH = "logo_vox_cool.png"
COLS = 5
ROWS = 3
IMAGES_PER_SLIDE = COLS * ROWS

# Màu thương hiệu xanh dương
PRIMARY_COLOR = RGBColor(0x05, 0x5E, 0xDE)

OUTPUT_PPTX = f"pin_lanh_auto_{datetime.now():%Y-%m-%d_%H-%M-%S}.pptx"

IMAGE_EXTENSIONS = (".jpg", ".jpeg", ".png", ".bmp")
GOOGLE_DRIVE_FOLDER_MIME = "application/vnd.google-apps.folder"
GOOGLE_SHEETS_MIME = "application/vnd.google-apps.spreadsheet"
EXCEL_XLSX_MIME = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
GOOGLE_DRIVE_SCOPES = ["https://www.googleapis.com/auth/drive.readonly"]
_DRIVE_THREAD_LOCAL = threading.local()
RENAMED_FILENAME_PATTERN = re.compile(
    r"(\d{4})-(\d{2})-(\d{2})_(\d{2})-(\d{2})-(\d{2})"
)


# =========================================================
# ĐỌC FILE DỮ LIỆU
# =========================================================
def load_logger_file(file_path):
    ext = os.path.splitext(file_path)[1].lower()

    if ext == ".xls":
        df = pd.read_csv(
            file_path,
            encoding="gbk",
            sep="\t",
            skiprows=1,
            na_values=["N/A"],
            engine="python",
        )
        if len(df.columns) > 1:
            df = df.iloc[:, 1:]

        if "日期" in df.columns and "时间" in df.columns:
            df["datetime"] = pd.to_datetime(
                df["日期"].astype(str) + " " + df["时间"].astype(str),
                errors="coerce",
            )
            df = df.drop(columns=["日期", "时间"])
            df.insert(0, "datetime", df.pop("datetime"))
        return df

    if ext in (".xlsx", ".xlsm"):
        return pd.read_excel(file_path)

    if ext == ".csv":
        return pd.read_csv(file_path)

    raise ValueError(f"Định dạng file không hỗ trợ: {ext}")


def detect_time_column(df):
    if TIME_COLUMN:
        if TIME_COLUMN not in df.columns:
            raise ValueError(
                f"Không tìm thấy TIME_COLUMN='{TIME_COLUMN}'. "
                f"Các cột: {list(df.columns)}"
            )
        return TIME_COLUMN

    priority_cols = ["datetime", "Datetime", "TIME", "Time", "time", "Log Time"]
    for col in priority_cols:
        if col in df.columns:
            return col

    for col in df.columns:
        parsed = pd.to_datetime(df[col], errors="coerce")
        if parsed.notna().mean() > 0.8:
            return col

    raise ValueError("Không tìm thấy cột datetime trong Excel")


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
    """Tạo chuỗi ngày để thêm vào tiêu đề slide.

    Ví dụ:
        2026-08-17 -> 2026-08-18  => 17-18/08/2026
        2026-08-17 -> 2026-08-17  => 17/08/2026
        2026-08-31 -> 2026-09-01  => 31/08-01/09/2026
        2026-12-31 -> 2027-01-01  => 31/12/2026-01/01/2027
    """
    if start_dt.date() == end_dt.date():
        return start_dt.strftime("%d/%m/%Y")

    if start_dt.year == end_dt.year and start_dt.month == end_dt.month:
        return f"{start_dt:%d}-{end_dt:%d/%m/%Y}"

    if start_dt.year == end_dt.year:
        return f"{start_dt:%d/%m}-{end_dt:%d/%m/%Y}"

    return f"{start_dt:%d/%m/%Y}-{end_dt:%d/%m/%Y}"


def split_data_by_mode_segments(df, time_col, mode_col=MODE_COLUMN):
    if mode_col not in df.columns:
        matches = [
            c for c in df.columns
            if str(c).strip().lower() == mode_col.lower()
        ]
        if not matches:
            raise ValueError(
                f"Không tìm thấy cột '{mode_col}'. Các cột: {list(df.columns)}"
            )
        mode_col = matches[0]

    work = df.copy()
    work[time_col] = pd.to_datetime(work[time_col], errors="coerce")
    work = work.dropna(subset=[time_col]).sort_values(time_col, kind="stable")
    work = work.reset_index(drop=True)

    if work.empty:
        raise ValueError("Không có dòng thời gian hợp lệ trong file dữ liệu")

    mode_for_group = work[mode_col].astype("object").where(
        work[mode_col].notna(), "__MODE_NA__"
    )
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
            "title": f"{MODE_TITLES[mode]} ({date_range})",
            "start_time": start_time,
            "end_time": end_time,
            "rows": len(segment),
        })

    return segments


split_mode_segments = split_data_by_mode_segments


def parse_cycle_start_date(value):
    """Trả về date để lọc; '0' nghĩa là không lọc."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()

    text = str(value).strip()
    if text == "0":
        return None

    try:
        return datetime.strptime(text, "%Y-%m-%d").date()
    except ValueError as exc:
        raise ValueError(
            "Ngày bắt đầu chu kỳ phải có dạng YYYY-MM-DD, ví dụ "
            "2026-08-18; hoặc nhập 0 để lấy toàn bộ."
        ) from exc


def ask_cycle_start_date(configured_value=CYCLE_START_DATE):
    """Đọc ngày từ cấu hình hoặc hỏi người dùng cho đến khi hợp lệ."""
    if configured_value is not None:
        return parse_cycle_start_date(configured_value)

    while True:
        try:
            value = input(
                "\nNhập ngày bắt đầu chu kỳ (YYYY-MM-DD), "
                "hoặc nhập 0 để lấy toàn bộ: "
            )
        except EOFError as exc:
            raise RuntimeError(
                "Không thể nhập từ bàn phím. Hãy đặt CYCLE_START_DATE="
                "'0' hoặc một ngày YYYY-MM-DD trong phần cấu hình."
            ) from exc

        try:
            return parse_cycle_start_date(value)
        except ValueError as exc:
            print(f"   [WARN] {exc}")


def filter_segments_by_start_date(segments, start_date):
    """Bỏ chu kỳ bắt đầu trước ngày chọn; giữ chu kỳ ngày đó và về sau."""
    if start_date is None:
        return list(segments)

    filtered = [
        segment
        for segment in segments
        if segment["start_time"].date() >= start_date
    ]
    if not filtered:
        latest_start = max(segment["start_time"] for segment in segments)
        raise ValueError(
            f"Không có chu kỳ nào bắt đầu từ {start_date:%Y-%m-%d} trở đi. "
            f"Chu kỳ cuối bắt đầu lúc {latest_start:%Y-%m-%d %H:%M:%S}."
        )
    return filtered


def cut_dataframe_from_timestamp(df, time_col, start_time):
    """Cắt dữ liệu từ đúng thời điểm bắt đầu chu kỳ đến dòng cuối file."""
    work = df.copy()
    work[time_col] = pd.to_datetime(work[time_col], errors="coerce")
    work = work.dropna(subset=[time_col])
    before_count = len(work)
    work = work.loc[work[time_col] >= pd.Timestamp(start_time)].copy()
    work = work.sort_values(time_col, kind="stable").reset_index(drop=True)

    if work.empty:
        raise ValueError(
            f"Không còn dữ liệu từ {start_time:%Y-%m-%d %H:%M:%S} trở đi"
        )
    return work, before_count


# =========================================================
# ĐỌC ẢNH THEO TIMESTAMP TRONG TÊN FILE
# =========================================================
def parse_datetime_from_filename(filename):
    match = RENAMED_FILENAME_PATTERN.search(Path(filename).stem)
    if not match:
        return None

    year, month, day, hour, minute, second = map(int, match.groups())
    try:
        return datetime(year, month, day, hour, minute, second)
    except ValueError:
        return None


def floor_to_minute(dt):
    return dt.replace(second=0, microsecond=0)


def compare_time_key(dt):
    if IGNORE_SECONDS_WHEN_MATCHING:
        return floor_to_minute(dt)
    return dt.replace(microsecond=0)


def scan_images(root_folder):
    root = Path(root_folder)
    if not root.exists():
        raise FileNotFoundError(f"Không tìm thấy thư mục ảnh: {root_folder}")

    iterator = root.rglob("*") if SEARCH_IMAGES_RECURSIVELY else root.glob("*")
    items = []

    for path in iterator:
        if not path.is_file() or path.suffix.lower() not in IMAGE_EXTENSIONS:
            continue

        image_dt = parse_datetime_from_filename(path.name)
        if image_dt is None:
            continue

        items.append({
            "image_time": image_dt,
            "compare_time": compare_time_key(image_dt),
            "path": str(path),
        })

    items.sort(key=lambda x: (x["compare_time"], x["image_time"], x["path"]))

    if not items:
        raise ValueError(
            "Không tìm thấy ảnh có tên dạng YYYY-MM-DD_HH-MM-SS.jpg "
            f"trong: {root_folder}"
        )

    return items


def extract_google_drive_folder_id(folder_or_url):
    """Nhận Folder ID hoặc URL Google Drive và trả về Folder ID."""
    value = str(folder_or_url).strip()
    if not value or value == "DAN_URL_HOAC_FOLDER_ID_VAO_DAY":
        raise ValueError(
            "Chưa cấu hình GOOGLE_DRIVE_FOLDER. "
            "Hãy dán URL thư mục Google Drive hoặc Folder ID."
        )

    if "/" not in value and "?" not in value:
        return value

    parsed = urlparse(value)
    path_match = re.search(r"/folders/([A-Za-z0-9_-]+)", parsed.path)
    if path_match:
        return path_match.group(1)

    query_id = parse_qs(parsed.query).get("id")
    if query_id and query_id[0]:
        return query_id[0]

    raise ValueError(f"Không đọc được Folder ID từ URL: {folder_or_url}")


def extract_google_drive_file_id(file_or_url):
    """Nhận File ID, URL Drive hoặc URL Google Sheets và trả về File ID."""
    value = str(file_or_url).strip()
    if not value or value == "DAN_URL_HOAC_FILE_ID_EXCEL_VAO_DAY":
        raise ValueError(
            "Chưa cấu hình GOOGLE_DRIVE_EXCEL_FILE. Hãy dán URL file Excel, "
            "URL Google Sheets hoặc File ID."
        )

    if "/" not in value and "?" not in value:
        return value

    parsed = urlparse(value)
    path_patterns = [
        r"/file/d/([A-Za-z0-9_-]+)",
        r"/spreadsheets/d/([A-Za-z0-9_-]+)",
        r"/document/d/([A-Za-z0-9_-]+)",
    ]
    for pattern in path_patterns:
        match = re.search(pattern, parsed.path)
        if match:
            return match.group(1)

    query_id = parse_qs(parsed.query).get("id")
    if query_id and query_id[0]:
        return query_id[0]

    raise ValueError(f"Không đọc được File ID từ URL: {file_or_url}")


def build_google_drive_service():
    """Đăng nhập OAuth và tạo Google Drive API service chỉ có quyền đọc."""
    try:
        from google.auth.transport.requests import Request
        from google.oauth2.credentials import Credentials
        from google_auth_oauthlib.flow import InstalledAppFlow
        from googleapiclient.discovery import build
    except ImportError as exc:
        raise RuntimeError(
            "Thiếu thư viện Google Drive. Hãy chạy:\n"
            "python -m pip install --upgrade google-api-python-client "
            "google-auth-httplib2 google-auth-oauthlib"
        ) from exc

    credentials_path = Path(GOOGLE_CREDENTIALS_FILE).expanduser()
    token_path = Path(GOOGLE_TOKEN_FILE).expanduser()
    creds = None

    if token_path.exists():
        try:
            creds = Credentials.from_authorized_user_file(
                str(token_path), GOOGLE_DRIVE_SCOPES
            )
        except (ValueError, OSError) as exc:
            print(f"  [WARN] Không đọc được token cũ, sẽ đăng nhập lại: {exc}")

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not credentials_path.exists():
                raise FileNotFoundError(
                    f"Không tìm thấy OAuth credential: {credentials_path}\n"
                    "Hãy tải Desktop OAuth JSON từ Google Cloud, đổi tên thành "
                    "credentials.json và đặt cạnh file code."
                )
            flow = InstalledAppFlow.from_client_secrets_file(
                str(credentials_path), GOOGLE_DRIVE_SCOPES
            )
            creds = flow.run_local_server(port=0)

        token_path.parent.mkdir(parents=True, exist_ok=True)
        token_path.write_text(creds.to_json(), encoding="utf-8")

    return build("drive", "v3", credentials=creds, cache_discovery=False)


def download_google_drive_excel(service, file_or_url):
    """Tải/cache Excel blob hoặc xuất Google Sheets thành .xlsx."""
    try:
        from googleapiclient.http import MediaIoBaseDownload
    except ImportError as exc:
        raise RuntimeError("Thiếu google-api-python-client") from exc

    file_id = extract_google_drive_file_id(file_or_url)
    metadata = service.files().get(
        fileId=file_id,
        fields=(
            "id, name, mimeType, size, modifiedTime, md5Checksum, "
            "capabilities(canDownload)"
        ),
        supportsAllDrives=True,
    ).execute()

    if not metadata.get("capabilities", {}).get("canDownload", True):
        raise PermissionError(
            f"Tài khoản không có quyền tải file: {metadata.get('name', file_id)}"
        )

    mime_type = metadata.get("mimeType", "")
    original_name = metadata.get("name", "data.xlsx")
    if mime_type == GOOGLE_SHEETS_MIME:
        suffix = ".xlsx"
        expected_size = 0
        request = service.files().export_media(
            fileId=file_id,
            mimeType=EXCEL_XLSX_MIME,
        )
    else:
        suffix = Path(original_name).suffix.lower()
        if suffix not in (".xls", ".xlsx", ".xlsm", ".csv"):
            raise ValueError(
                f"File Drive không phải Excel/CSV được hỗ trợ: {original_name}"
            )
        expected_size = int(metadata.get("size", 0) or 0)
        request = service.files().get_media(
            fileId=file_id,
            supportsAllDrives=True,
        )

    version_text = "|".join([
        file_id,
        str(metadata.get("md5Checksum", "")),
        str(metadata.get("modifiedTime", "")),
        str(metadata.get("size", 0)),
        mime_type,
    ])
    version_hash = hashlib.sha1(version_text.encode("utf-8")).hexdigest()[:16]
    safe_file_id = re.sub(r"[^A-Za-z0-9_-]", "_", file_id)
    cache_dir = Path(GOOGLE_DRIVE_EXCEL_CACHE_DIR)
    cache_path = cache_dir / f"{safe_file_id}_{version_hash}{suffix}"

    if cache_path.is_file() and cache_path.stat().st_size > 0:
        if not expected_size or cache_path.stat().st_size == expected_size:
            return str(cache_path), metadata, True

    cache_dir.mkdir(parents=True, exist_ok=True)
    part_path = cache_path.with_suffix(cache_path.suffix + ".part")
    try:
        with part_path.open("wb") as output_file:
            downloader = MediaIoBaseDownload(output_file, request)
            done = False
            last_percent = -1
            while not done:
                status, done = downloader.next_chunk(num_retries=3)
                if status is not None:
                    percent = int(status.progress() * 100)
                    if percent != last_percent:
                        print(
                            f"\r   Đang tải Excel: {percent:3d}%",
                            end="",
                            flush=True,
                        )
                        last_percent = percent
        if last_percent >= 0:
            print()

        actual_size = part_path.stat().st_size
        if actual_size <= 0:
            raise IOError("File Excel tải về rỗng")
        if expected_size and actual_size != expected_size:
            raise IOError(
                f"Sai kích thước Excel: {actual_size} != {expected_size} bytes"
            )
        os.replace(part_path, cache_path)
        return str(cache_path), metadata, False
    finally:
        if part_path.exists():
            try:
                part_path.unlink()
            except OSError:
                pass


def list_google_drive_children(service, folder_id):
    """Liệt kê đầy đủ file/thư mục con trực tiếp, có phân trang."""
    files = []
    page_token = None
    safe_folder_id = folder_id.replace("\\", "\\\\").replace("'", "\\'")

    while True:
        response = service.files().list(
            q=f"'{safe_folder_id}' in parents and trashed = false",
            spaces="drive",
            fields=(
                "nextPageToken, "
                "files(id, name, mimeType, size, modifiedTime, md5Checksum)"
            ),
            pageSize=1000,
            pageToken=page_token,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        files.extend(response.get("files", []))
        page_token = response.get("nextPageToken")
        if not page_token:
            break

    return files


def scan_google_drive_images(service, root_folder):
    """Quét metadata ảnh trên Drive; chưa tải bytes ảnh ở bước này."""
    root_folder_id = extract_google_drive_folder_id(root_folder)
    pending_folders = [root_folder_id]
    visited_folders = set()
    items = []

    while pending_folders:
        folder_id = pending_folders.pop(0)
        if folder_id in visited_folders:
            continue
        visited_folders.add(folder_id)

        for drive_file in list_google_drive_children(service, folder_id):
            mime_type = drive_file.get("mimeType", "")
            if mime_type == GOOGLE_DRIVE_FOLDER_MIME:
                if GOOGLE_DRIVE_SEARCH_RECURSIVELY:
                    pending_folders.append(drive_file["id"])
                continue

            name = drive_file.get("name", "")
            suffix = Path(name).suffix.lower()
            if suffix not in IMAGE_EXTENSIONS and not mime_type.startswith("image/"):
                continue

            image_dt = parse_datetime_from_filename(name)
            if image_dt is None:
                continue

            items.append({
                "image_time": image_dt,
                "compare_time": compare_time_key(image_dt),
                "path": f"gdrive://{drive_file['id']}",
                "name": name,
                "drive_file_id": drive_file["id"],
                "drive_size": int(drive_file.get("size", 0) or 0),
                "drive_modified_time": drive_file.get("modifiedTime", ""),
                "drive_md5": drive_file.get("md5Checksum", ""),
                "source": "google_drive",
            })

    items.sort(key=lambda x: (x["compare_time"], x["image_time"], x["name"]))
    if not items:
        raise ValueError(
            "Không tìm thấy ảnh có tên dạng YYYY-MM-DD_HH-MM-SS.jpg "
            "trong thư mục Google Drive đã cấu hình."
        )
    return items


def get_thread_google_drive_service():
    """Mỗi worker dùng một Drive service/HTTP riêng để chạy đa luồng an toàn."""
    service = getattr(_DRIVE_THREAD_LOCAL, "service", None)
    if service is not None:
        return service

    try:
        from google.oauth2.credentials import Credentials
        from googleapiclient.discovery import build
    except ImportError as exc:
        raise RuntimeError("Thiếu thư viện Google Drive API") from exc

    token_path = Path(GOOGLE_TOKEN_FILE).expanduser()
    credentials = Credentials.from_authorized_user_file(
        str(token_path), GOOGLE_DRIVE_SCOPES
    )
    service = build(
        "drive",
        "v3",
        credentials=credentials,
        cache_discovery=False,
    )
    _DRIVE_THREAD_LOCAL.service = service
    return service


def google_drive_cache_path(item):
    """Tạo tên cache thay đổi khi nội dung/phiên bản file trên Drive thay đổi."""
    file_id = item["drive_file_id"]
    version_text = "|".join([
        file_id,
        str(item.get("drive_md5", "")),
        str(item.get("drive_modified_time", "")),
        str(item.get("drive_size", 0)),
    ])
    version_hash = hashlib.sha1(version_text.encode("utf-8")).hexdigest()[:16]
    safe_file_id = re.sub(r"[^A-Za-z0-9_-]", "_", file_id)
    suffix = Path(item.get("name", "")).suffix.lower()
    if suffix not in IMAGE_EXTENSIONS:
        suffix = ".jpg"
    return Path(GOOGLE_DRIVE_CACHE_DIR) / (
        f"{safe_file_id}_{version_hash}{suffix}"
    )


def valid_cached_drive_image(cache_path, expected_size=0):
    if not cache_path.is_file():
        return False
    actual_size = cache_path.stat().st_size
    if actual_size <= 0:
        return False
    return not expected_size or actual_size == expected_size


def download_google_drive_image(item):
    """Trả về (đường dẫn, cache_hit, số byte vừa tải)."""
    cache_path = google_drive_cache_path(item)
    expected_size = int(item.get("drive_size", 0) or 0)
    if valid_cached_drive_image(cache_path, expected_size):
        return str(cache_path), True, 0

    cache_path.parent.mkdir(parents=True, exist_ok=True)
    part_path = cache_path.with_name(
        f"{cache_path.name}.part-{threading.get_ident()}"
    )
    service = get_thread_google_drive_service()

    try:
        from googleapiclient.http import MediaIoBaseDownload
    except ImportError as exc:
        raise RuntimeError("Thiếu google-api-python-client") from exc

    try:
        request = service.files().get_media(
            fileId=item["drive_file_id"],
            supportsAllDrives=True,
        )
        with part_path.open("wb") as output_file:
            downloader = MediaIoBaseDownload(output_file, request)
            done = False
            while not done:
                _, done = downloader.next_chunk(num_retries=3)

        downloaded_bytes = part_path.stat().st_size
        if downloaded_bytes <= 0:
            raise IOError(f"Ảnh tải về rỗng: {item.get('name', '')}")
        if expected_size and downloaded_bytes != expected_size:
            raise IOError(
                f"Sai kích thước {item.get('name', '')}: "
                f"{downloaded_bytes} != {expected_size} bytes"
            )
        os.replace(part_path, cache_path)
        return str(cache_path), False, downloaded_bytes
    finally:
        if part_path.exists():
            try:
                part_path.unlink()
            except OSError:
                pass


def nearest_image(image_items, target_dt, prefer="earliest"):
    """
    Tìm ảnh gần nhất theo compare_time.
    Nếu nhiều ảnh cùng phút gần nhất:
      - prefer='earliest': lấy ảnh sớm nhất trong phút đó
      - prefer='latest'  : lấy ảnh muộn nhất trong phút đó
    """
    target_key = compare_time_key(target_dt)
    times = [item["compare_time"] for item in image_items]
    pos = bisect.bisect_left(times, target_key)

    candidate_positions = set()
    if pos < len(image_items):
        candidate_positions.add(pos)
    if pos > 0:
        candidate_positions.add(pos - 1)

    if not candidate_positions:
        return None

    best_delta = None
    best_items = []

    for idx in candidate_positions:
        delta = abs((image_items[idx]["compare_time"] - target_key).total_seconds())
        if best_delta is None or delta < best_delta:
            best_delta = delta
            best_items = [image_items[idx]]
        elif delta == best_delta:
            best_items.append(image_items[idx])

    if not best_items:
        return None

    minute_key = min(
        best_items,
        key=lambda item: abs((item["compare_time"] - target_key).total_seconds())
    )["compare_time"]

    same_minute_best = [
        item for item in image_items
        if item["compare_time"] == minute_key
    ]

    if prefer == "latest":
        chosen = max(same_minute_best, key=lambda item: item["image_time"])
    else:
        chosen = min(same_minute_best, key=lambda item: item["image_time"])

    delta_minutes = abs((chosen["compare_time"] - target_key).total_seconds()) / 60.0
    if MAX_NEAREST_MINUTES is not None and delta_minutes > MAX_NEAREST_MINUTES:
        return None

    result = {
        "target_time": target_dt,
        "target_compare_time": target_key,
        "image_time": chosen["image_time"],
        "image_compare_time": chosen["compare_time"],
        "path": chosen["path"],
        "delta_minutes": delta_minutes,
    }
    # Giữ metadata nguồn để bước sau biết ảnh local hay cần tải từ Google Drive.
    for key in (
        "source",
        "name",
        "drive_file_id",
        "drive_size",
        "drive_modified_time",
        "drive_md5",
    ):
        if key in chosen:
            result[key] = chosen[key]
    return result


def ceil_datetime_to_interval(dt, interval_minutes=IMAGE_INTERVAL_MINUTES):
    """
    Làm tròn LÊN theo mốc interval_minutes, nhưng KHÔNG tính giây.

    Nghĩa là sẽ bỏ giây trước, rồi mới làm tròn theo phút.
    Ví dụ interval = 10:
        18:50:35 -> xem như 18:50:00 -> 18:50:00
        07:48:34 -> xem như 07:48:00 -> 07:50:00
        10:10:59 -> xem như 10:10:00 -> 10:10:00
    """
    if interval_minutes <= 0:
        raise ValueError("IMAGE_INTERVAL_MINUTES phải > 0")

    base = floor_to_minute(dt)
    minute_mod = base.minute % interval_minutes

    if minute_mod == 0:
        return base

    add_minutes = interval_minutes - minute_mod
    return base + timedelta(minutes=add_minutes)


def image_items_between(image_items, start_compare_time, end_compare_time):
    """Lấy tất cả ảnh có compare_time nằm giữa 2 biên, bao gồm hai đầu."""
    if end_compare_time < start_compare_time:
        start_compare_time, end_compare_time = end_compare_time, start_compare_time

    selected = [
        item for item in image_items
        if start_compare_time <= item["compare_time"] <= end_compare_time
    ]
    return selected


def select_images_for_segment(image_items, segment):
    """
    Quy trình chọn ảnh:
    1. split_data_by_mode chỉ lấy start_time/end_time.
    2. Làm tròn LÊN start/end theo IMAGE_INTERVAL_MINUTES.
    3. Tạo các mốc cách nhau đúng IMAGE_INTERVAL_MINUTES.
       Ví dụ interval=10: 18:50, 19:00, 19:10, 19:20, ...
    4. Với mỗi mốc, chọn ảnh gần nhất theo PHÚT.
       Vì ảnh camera có thể chụp mỗi 5 phút, các ảnh ở 18:55, 19:05... sẽ không
       được đưa vào slide nếu đã có ảnh đúng/gần mốc 10 phút hơn.
    """
    rounded_start = ceil_datetime_to_interval(segment["start_time"])
    rounded_end = ceil_datetime_to_interval(segment["end_time"])

    if rounded_end < rounded_start:
        return []

    selected = []
    used_paths = set()
    target_time = rounded_start

    while target_time <= rounded_end:
        found = nearest_image(image_items, target_time, prefer="earliest")

        if found is not None and found["path"] not in used_paths:
            elapsed_minutes = int(round(
                (target_time - rounded_start).total_seconds() / 60
            ))

            selected.append({
                "target_time": target_time,
                "image_time": found["image_time"],
                "compare_time": found["image_compare_time"],
                "path": found["path"],
                "source": found.get("source", "local"),
                "name": found.get("name", Path(found["path"]).name),
                "drive_file_id": found.get("drive_file_id"),
                "drive_size": found.get("drive_size", 0),
                "drive_modified_time": found.get("drive_modified_time", ""),
                "drive_md5": found.get("drive_md5", ""),
                "delta_minutes": found["delta_minutes"],
                "elapsed_minutes": elapsed_minutes,
            })
            used_paths.add(found["path"])

        target_time += timedelta(minutes=IMAGE_INTERVAL_MINUTES)

    if not selected:
        return []

    segment["rounded_start_time"] = rounded_start
    segment["rounded_end_time"] = rounded_end
    segment["start_image_time"] = selected[0]["image_time"]
    segment["end_image_time"] = selected[-1]["image_time"]
    segment["start_image_compare_time"] = selected[0]["compare_time"]
    segment["end_image_compare_time"] = selected[-1]["compare_time"]
    segment["start_image_path"] = selected[0]["path"]
    segment["end_image_path"] = selected[-1]["path"]

    return selected


# =========================================================
# CROP
# =========================================================
def crop_fixed_pin_area(img):
    h, w = img.shape[:2]
    x1 = int(w * CROP_X1)
    y1 = int(h * CROP_Y1)
    x2 = int(w * CROP_X2)
    y2 = int(h * CROP_Y2)
    return img[y1:y2, x1:x2]


def crop_image(src_path, dst_path):
    img = cv2.imread(src_path)
    if img is None:
        print(f"  [WARN] Không đọc được ảnh: {src_path}")
        return False

    if ENABLE_CROP_PIN_AREA:
        img = crop_fixed_pin_area(img)

    if img is None or img.size == 0:
        print(f"  [WARN] Crop không hợp lệ: {src_path}")
        return False

    return cv2.imwrite(dst_path, img)


# =========================================================
# POWERPOINT
# =========================================================
def format_elapsed_label(total_minutes):
    hours = total_minutes // 60
    minutes = total_minutes % 60
    if minutes == 0:
        return f"{hours}h"
    return f"{hours}h{minutes:02d}"


def add_image_fit(slide, img_path, x, y, box_w, box_h):
    with Image.open(img_path) as image:
        img_w, img_h = image.size

    ratio = min(box_w / img_w, box_h / img_h)
    new_w = int(img_w * ratio)
    new_h = int(img_h * ratio)
    new_x = int(x + (box_w - new_w) / 2)
    new_y = int(y + (box_h - new_h) / 2)

    slide.shapes.add_picture(img_path, new_x, new_y, new_w, new_h)


def add_time_label(slide, text, x, y, w, h):
    box = slide.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = PP_ALIGN.CENTER
    run = p.runs[0]
    run.font.name =  "Agrandir" #"Times New Roman"
    run.font.size = Pt(24)
    run.font.color.rgb = PRIMARY_COLOR  # Đổi màu chữ thành #055ede


def add_title(slide, title_text):
    title_box = slide.shapes.add_textbox(
        Inches(3.3), Inches(0.10), Inches(11.5), Inches(0.55)
    )
    tf = title_box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = title_text
    p.alignment = PP_ALIGN.CENTER
    run = p.runs[0]
    run.font.name = "Agrandir" #"Times New Roman"
    run.font.size = Pt(26)
    run.font.bold = True
    run.font.italic = True
    run.font.color.rgb = PRIMARY_COLOR  # Đổi màu chữ thành #055ede


def add_logo(slide):
    if LOGO_PATH and os.path.exists(LOGO_PATH):
        slide.shapes.add_picture(
            LOGO_PATH, Inches(0.25), Inches(0.12), width=Inches(2.3)
        )


def format_running_time(seconds):
    total_seconds = max(0, int(seconds))
    hours, remainder = divmod(total_seconds, 3600)
    minutes, secs = divmod(remainder, 60)
    if hours:
        return f"{hours:02d}:{minutes:02d}:{secs:02d}"
    return f"{minutes:02d}:{secs:02d}"


def process_one_selected_image(item, index, segment, temp_dir):
    """Worker: lấy ảnh từ cache/Drive rồi crop; không đụng vào PowerPoint."""
    source_path = item["path"]
    cache_hit = False
    downloaded_bytes = 0

    if item.get("source") == "google_drive":
        source_path, cache_hit, downloaded_bytes = download_google_drive_image(
            item
        )

    suffix = Path(source_path).suffix.lower() or ".jpg"
    segment_key = segment["start_time"].strftime("%Y%m%d_%H%M%S")
    dst = os.path.join(
        temp_dir,
        f"crop_{segment_key}_{segment['mode']}_{index:04d}{suffix}",
    )
    crop_ok = crop_image(source_path, dst)
    copied = None
    if crop_ok:
        copied = dict(item)
        copied["cropped_path"] = dst

    return {
        "index": index,
        "item": copied,
        "cache_hit": cache_hit,
        "downloaded_bytes": downloaded_bytes,
    }


def print_image_progress(
    completed,
    total,
    started_at,
    cache_hits,
    new_downloads,
    downloaded_bytes,
):
    elapsed = max(time.perf_counter() - started_at, 0.001)
    images_per_second = completed / elapsed
    megabytes_per_second = downloaded_bytes / (1024 * 1024) / elapsed
    message = (
        f"\r      Đang tải/crop ảnh {completed}/{total} | "
        f"tải mới {new_downloads}, cache {cache_hits} | "
        f"{images_per_second:.2f} ảnh/s, {megabytes_per_second:.2f} MB/s | "
        f"đã chạy {format_running_time(elapsed)}"
    )
    print(message, end="", flush=True)


def add_segment_slides(
    presentation,
    blank_layout,
    segment,
    selected_images,
    temp_dir,
    drive_service=None,
):
    if not selected_images:
        print(
            f"[WARN] Bỏ qua Mode {segment['mode']} "
            f"{segment['start_time']} -> {segment['end_time']}: không có ảnh"
        )
        return 0

    if any(item.get("source") == "google_drive" for item in selected_images):
        if drive_service is None:
            raise RuntimeError("Google Drive service chưa được khởi tạo")
        workers = max(
            1,
            min(int(GOOGLE_DRIVE_DOWNLOAD_WORKERS), 16, len(selected_images)),
        )
    else:
        workers = 1

    total = len(selected_images)
    started_at = time.perf_counter()
    completed = 0
    cache_hits = 0
    new_downloads = 0
    downloaded_bytes = 0
    cropped_by_index = [None] * total

    with ThreadPoolExecutor(max_workers=workers) as executor:
        future_to_item = {
            executor.submit(
                process_one_selected_image,
                item,
                index,
                segment,
                temp_dir,
            ): item
            for index, item in enumerate(selected_images)
        }

        for future in as_completed(future_to_item):
            completed += 1
            try:
                result = future.result()
                cropped_by_index[result["index"]] = result["item"]
                downloaded_bytes += result["downloaded_bytes"]
                if result["cache_hit"]:
                    cache_hits += 1
                elif future_to_item[future].get("source") == "google_drive":
                    new_downloads += 1
            except Exception as exc:
                print()
                failed_name = future_to_item[future].get("name", "không rõ tên")
                print(f"      [WARN] Lỗi tải/crop {failed_name}: {exc}")

            print_image_progress(
                completed,
                total,
                started_at,
                cache_hits,
                new_downloads,
                downloaded_bytes,
            )

    print()
    elapsed = time.perf_counter() - started_at
    cropped_items = [item for item in cropped_by_index if item is not None]
    print(
        f"      Xử lý xong {len(cropped_items)}/{total} ảnh trong "
        f"{format_running_time(elapsed)} | tải mới {new_downloads}, "
        f"dùng cache {cache_hits}"
    )

    if not cropped_items:
        return 0

    margin_x = Inches(0.35)
    image_top = Inches(1.15)
    gap_x = Inches(0.25)
    gap_y = Inches(0.32)
    label_h = Inches(0.35)
    bottom_margin = Inches(0.20)

    img_box_w = (
        presentation.slide_width - 2 * margin_x - (COLS - 1) * gap_x
    ) // COLS
    img_box_h = (
        presentation.slide_height
        - image_top
        - bottom_margin
        - ROWS * label_h
        - (ROWS - 1) * gap_y
    ) // ROWS

    total_slides = math.ceil(len(cropped_items) / IMAGES_PER_SLIDE)

    for slide_index in range(total_slides):
        slide = presentation.slides.add_slide(blank_layout)
        add_logo(slide)
        add_title(slide, segment["title"])

        start_idx = slide_index * IMAGES_PER_SLIDE
        page_items = cropped_items[start_idx:start_idx + IMAGES_PER_SLIDE]

        for item_index, item in enumerate(page_items):
            row = item_index // COLS
            col = item_index % COLS
            x = margin_x + col * (img_box_w + gap_x)
            y = image_top + row * (img_box_h + label_h + gap_y)

            add_image_fit(
                slide, item["cropped_path"], x, y, img_box_w, img_box_h
            )
            add_time_label(
                slide,
                format_elapsed_label(item["elapsed_minutes"]),
                x,
                y + img_box_h,
                img_box_w,
                label_h,
            )

    return total_slides

#Hàm tạo slide giới thiệu chu kỳ sạc
def add_mode_1_intro_slide(presentation, blank_layout, segment):
    """
    Tạo slide mở đầu cho chu kỳ sạc (Mode 1) hiển thị thông số và khoảng thời gian thực tế (căn trái).
    """
    slide = presentation.slides.add_slide(blank_layout)
    add_logo(slide)

    # Tiêu đề slide
    add_title(slide, segment.get("title", "THÔNG TIN CHU KỲ SẠC PIN LẠNH"))

    # Tính toán thời lượng sạc thực tế (giờ + phút)
    start_dt = segment["start_time"]
    end_dt = segment["end_time"]
    duration_minutes = int(round((end_dt - start_dt).total_seconds() / 60))
    hours, minutes = divmod(duration_minutes, 60)
    duration_str = f"{hours}h{minutes:02d}" if minutes > 0 else f"{hours}h"

    # Định dạng chuỗi thời gian: Bắt đầu HHhMM dd/mm - HHhMM dd/mm/YYYY
    if start_dt.year == end_dt.year:
        time_str = f"Bắt đầu {start_dt:%H}h{start_dt:%M} {start_dt:%d/%m} - {end_dt:%H}h{end_dt:%M} {end_dt:%d/%m/%Y}"
    else:
        time_str = f"Bắt đầu {start_dt:%H}h{start_dt:%M} {start_dt:%d/%m/%Y} - {end_dt:%H}h{end_dt:%M} {end_dt:%d/%m/%Y}"

    # Nội dung thông tin
    content_lines = [
        time_str,
        "Nhiệt độ cài đặt setpoint: -22 đến -26°C",
        f"Sạc: {duration_str}",
        "Lấy hình ảnh từ camera trong kho",
    ]

    # Căn khung văn bản từ lề trái vào Inches(2.5) để khối chữ nằm gọn gàng
    left = Inches(4.5)
    top = Inches(2.5)
    width = Inches(11.5)
    height = Inches(4.5)

    tx_box = slide.shapes.add_textbox(left, top, width, height)
    tf = tx_box.text_frame
    tf.word_wrap = True
    tf.clear()

    for idx, line in enumerate(content_lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = line
        p.alignment = PP_ALIGN.LEFT  # Căn lề trái
        p.space_after = Pt(20)
        
        run = p.runs[0]
        run.font.name = "Agrandir" #"Times New Roman"
        run.font.size = Pt(28)
        run.font.bold = True if idx == 0 else False
        run.font.color.rgb = PRIMARY_COLOR  # Đổi màu chữ thành #055ede

    return 1
def add_mode_1_intro_slide_dis(presentation, blank_layout, segment):
    """
    Tạo slide mở đầu cho chu kỳ xả (Mode 3) hiển thị thông số và khoảng thời gian thực tế (căn trái).
    """
    slide = presentation.slides.add_slide(blank_layout)
    add_logo(slide)

    # Tiêu đề slide
    add_title(slide, segment.get("title", "THÔNG TIN CHU KỲ XẢ PIN LẠNH"))

    # Tính toán thời lượng sạc thực tế (giờ + phút)
    start_dt = segment["start_time"]
    end_dt = segment["end_time"]
    duration_minutes = int(round((end_dt - start_dt).total_seconds() / 60))
    hours, minutes = divmod(duration_minutes, 60)
    duration_str = f"{hours}h{minutes:02d}" if minutes > 0 else f"{hours}h"

    # Định dạng chuỗi thời gian: Bắt đầu HHhMM dd/mm - HHhMM dd/mm/YYYY
    if start_dt.year == end_dt.year:
        time_str = f"Bắt đầu {start_dt:%H}h{start_dt:%M} {start_dt:%d/%m} - {end_dt:%H}h{end_dt:%M} {end_dt:%d/%m/%Y}"
    else:
        time_str = f"Bắt đầu {start_dt:%H}h{start_dt:%M} {start_dt:%d/%m/%Y} - {end_dt:%H}h{end_dt:%M} {end_dt:%d/%m/%Y}"

    # Nội dung thông tin
    content_lines = [
        time_str,
        "Nhiệt độ cài đặt setpoint: OFF kho",
        f"Thời gian xả: {duration_str}",
        f"Thuật toán:", 
        f"  - Off kho đến lúc > -18 thì chạy quạt," ,
        f"  - khi nhiệt độ đạt -19 thì tắt quạt," ,
        f"  - nếu >-18 quá 15 phút thì chạy sạc",
        "Lấy hình ảnh từ camera trong kho",
    ]

    # Căn khung văn bản từ lề trái vào Inches(2.5) để khối chữ nằm gọn gàng
    left = Inches(4.5)
    top = Inches(1.5)
    width = Inches(11.5)
    height = Inches(6.5)

    tx_box = slide.shapes.add_textbox(left, top, width, height)
    tf = tx_box.text_frame
    tf.word_wrap = True
    tf.clear()

    for idx, line in enumerate(content_lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = line
        p.alignment = PP_ALIGN.LEFT  # Căn lề trái
        p.space_after = Pt(20)
        
        run = p.runs[0]
        run.font.name = "Agrandir" #"Times New Roman"
        run.font.size = Pt(28)
        run.font.bold = True if idx == 0 else False
        run.font.color.rgb = PRIMARY_COLOR  # Đổi màu chữ thành #055ede

    return 1

def create_report(
    excel_file=EXCEL_FILE,
    image_root=IMAGE_ROOT,
    output_pptx=OUTPUT_PPTX,
    cycle_start_date=CYCLE_START_DATE,
):
    report_started_at = time.perf_counter()
    print("=" * 90)
    print("AUTO COLD-BATTERY IMAGE REPORT")
    print("=" * 90)

    excel_source = str(EXCEL_SOURCE).strip().lower()
    image_source = str(IMAGE_SOURCE).strip().lower()
    if excel_source not in ("google_drive", "local"):
        raise ValueError(
            "EXCEL_SOURCE chỉ nhận 'google_drive' hoặc 'local', "
            f"hiện tại là: {EXCEL_SOURCE!r}"
        )
    if image_source not in ("google_drive", "local"):
        raise ValueError(
            "IMAGE_SOURCE chỉ nhận 'google_drive' hoặc 'local', "
            f"hiện tại là: {IMAGE_SOURCE!r}"
        )

    drive_service = None
    if excel_source == "google_drive" or image_source == "google_drive":
        drive_service = build_google_drive_service()

    if excel_source == "google_drive":
        print(f"1) Tải/đọc dữ liệu Excel từ Google Drive")
        excel_file, excel_metadata, excel_cache_hit = download_google_drive_excel(
            drive_service, GOOGLE_DRIVE_EXCEL_FILE
        )
        print(f"   File Drive: {excel_metadata.get('name', '')}")
        print(f"   File local: {excel_file}")
        print(
            "   Trạng thái: "
            + ("dùng cache, không tải lại" if excel_cache_hit else "đã tải mới")
        )
    else:
        print(f"1) Đọc dữ liệu Excel local: {excel_file}")

    df = load_logger_file(excel_file)
    time_col = detect_time_column(df)
    all_segments = split_data_by_mode_segments(df, time_col)

    if not all_segments:
        raise ValueError("Không tìm thấy đoạn Mode 1 hoặc Mode 3 trong dữ liệu")

    print(f"   Cột thời gian: {time_col}")
    print(f"   Tổng số chu kỳ Mode 1/3: {len(all_segments)}")
    print(
        f"   Ngày bắt đầu chu kỳ hiện có: "
        f"{all_segments[0]['start_time']:%Y-%m-%d} -> "
        f"{all_segments[-1]['start_time']:%Y-%m-%d}"
    )

    selected_start_date = ask_cycle_start_date(cycle_start_date)
    candidate_segments = filter_segments_by_start_date(
        all_segments, selected_start_date
    )
    if selected_start_date is None:
        print("   Bộ lọc chu kỳ: lấy toàn bộ")
        segments = all_segments
    else:
        actual_cycle_start = candidate_segments[0]["start_time"]
        df, valid_rows_before_cut = cut_dataframe_from_timestamp(
            df, time_col, actual_cycle_start
        )
        segments = split_data_by_mode_segments(df, time_col)
        print(
            f"   Bộ lọc chu kỳ: bắt đầu từ {selected_start_date:%Y-%m-%d}"
        )
        print(
            f"   Chu kỳ đầu tiên được lấy: Mode {segments[0]['mode']} | "
            f"{segments[0]['start_time']:%Y-%m-%d %H:%M:%S}"
        )
        print(
            f"   Đã cắt dữ liệu Excel từ "
            f"{actual_cycle_start:%Y-%m-%d %H:%M:%S} đến hết | "
            f"{valid_rows_before_cut} -> {len(df)} dòng"
        )

    print(f"   Số chu kỳ được chọn: {len(segments)}")
    for i, seg in enumerate(segments, 1):
        print(
            f"   {i:02d}. Mode {seg['mode']} | "
            f"{seg['start_time']:%Y-%m-%d %H:%M:%S} -> "
            f"{seg['end_time']:%Y-%m-%d %H:%M:%S}"
        )

    if image_source == "google_drive":
        print(f"\n2) Quét metadata ảnh Google Drive: {GOOGLE_DRIVE_FOLDER}")
        image_items = scan_google_drive_images(
            drive_service, GOOGLE_DRIVE_FOLDER
        )
    elif image_source == "local":
        print(f"\n2) Quét ảnh local: {image_root}")
        image_items = scan_images(image_root)
    print(f"   Tìm thấy {len(image_items)} ảnh hợp lệ")
    print(
        f"   Khoảng thời gian ảnh: {image_items[0]['image_time']:%Y-%m-%d %H:%M:%S} -> "
        f"{image_items[-1]['image_time']:%Y-%m-%d %H:%M:%S}"
    )
    if image_source == "google_drive":
        print(f"   Cache ảnh: {GOOGLE_DRIVE_CACHE_DIR}")
        print(f"   Tải/crop song song: {GOOGLE_DRIVE_DOWNLOAD_WORKERS} luồng")

    presentation = Presentation()
    presentation.slide_width = Inches(16)
    presentation.slide_height = Inches(9)
    blank_layout = presentation.slide_layouts[6]

    slide_count = 0
    with tempfile.TemporaryDirectory(prefix="coldbattery_crop_") as temp_dir:
        print("\n3) Làm tròn thời gian + chọn 1 ảnh mỗi IMAGE_INTERVAL_MINUTES + crop + tạo slide")
        for i, segment in enumerate(segments, 1):
            selected = select_images_for_segment(image_items, segment)
            print(
                f"   Đoạn {i:02d} | Mode {segment['mode']} | "
                f"{segment['start_time']:%Y-%m-%d %H:%M:%S} -> "
                f"{segment['end_time']:%Y-%m-%d %H:%M:%S}"
            )
            if selected:
                print(
                    f"      Làm tròn: "
                    f"{segment['rounded_start_time']:%Y-%m-%d %H:%M:%S} -> "
                    f"{segment['rounded_end_time']:%Y-%m-%d %H:%M:%S}"
                )
                print(
                    f"      Ảnh biên: "
                    f"{segment['start_image_compare_time']:%Y-%m-%d %H:%M:%S} -> "
                    f"{segment['end_image_compare_time']:%Y-%m-%d %H:%M:%S}"
                )
            print(f"      Chọn {len(selected)} ảnh")

            # --- THÊM PHẦN NÀY ĐỂ TẠO SLIDE MỞ ĐẦU CHO MODE 1 ---
            if segment["mode"] == 1:
                slide_count += add_mode_1_intro_slide(
                    presentation, blank_layout, segment
                )
            elif segment["mode"] == 3:
                slide_count += add_mode_1_intro_slide_dis(
                    presentation, blank_layout, segment
                )
                
            # ----------------------------------------------------

            slide_count += add_segment_slides(
                presentation,
                blank_layout,
                segment,
                selected,
                temp_dir,
                drive_service=drive_service,
            )

        if slide_count == 0:
            raise ValueError("Không tạo được slide nào. Kiểm tra thời gian dữ liệu và thời gian ảnh.")

        output_dir = os.path.dirname(os.path.abspath(output_pptx))
        os.makedirs(output_dir, exist_ok=True)
        presentation.save(output_pptx)

    print("\n" + "=" * 90)
    print(f"HOÀN TẤT: {output_pptx}")
    print(f"Tổng số slide: {slide_count}")
    print(
        f"Tổng thời gian chạy: "
        f"{format_running_time(time.perf_counter() - report_started_at)}"
    )
    print("=" * 90)
    return output_pptx


if __name__ == "__main__":
    create_report()
