"""Hằng số cấu hình toàn cục cho Excel Data Toolkit."""

from pathlib import Path

APP_NAME = "Excel Data Toolkit"
APP_VERSION = "1.0.0"

# Giới hạn kỹ thuật của Microsoft Excel (.xlsx / .xlsm)
EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_DATA_ROWS = EXCEL_MAX_ROWS - 1  # Trừ 1 dòng tiêu đề
EXCEL_MAX_COLS = 16_384
EXCEL_MAX_SHEET_NAME_LEN = 31

# Định dạng file được hỗ trợ
SUPPORTED_EXTENSIONS = (".xlsx", ".xlsm")

# Ngưỡng kích thước file lớn để kích hoạt đọc tối ưu bằng Polars (MB)
LARGE_FILE_THRESHOLD_MB = 20.0
LARGE_ROW_THRESHOLD = 100_000

# Cấu hình xem trước dữ liệu
DEFAULT_PREVIEW_ROWS = 50
MAX_PREVIEW_ROWS = 500

# Thư mục mặc định (tương đối theo thư mục dự án / thực thi)
BASE_DIR = Path(__file__).resolve().parent.parent
DEFAULT_OUTPUT_DIR = BASE_DIR / "output"
DEFAULT_LOG_DIR = BASE_DIR / "logs"
DEFAULT_SAMPLE_DIR = BASE_DIR / "sample_data"

# Ký tự không hợp lệ trong tên file Windows và tên sheet Excel
INVALID_FILENAME_CHARS = r'<>:"/\|?*'
INVALID_SHEET_CHARS = r"\/?*:[]."  # dấu chấm chỉ cấm ở đầu/cuối nhưng ta xử lý riêng

WINDOWS_RESERVED_NAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    "COM1",
    "COM2",
    "COM3",
    "COM4",
    "COM5",
    "COM6",
    "COM7",
    "COM8",
    "COM9",
    "LPT1",
    "LPT2",
    "LPT3",
    "LPT4",
    "LPT5",
    "LPT6",
    "LPT7",
    "LPT8",
    "LPT9",
}
