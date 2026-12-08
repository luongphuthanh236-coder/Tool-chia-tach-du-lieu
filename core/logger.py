"""Hệ thống ghi nhật ký hoạt động cho Excel Data Toolkit (tương thích cả Windows Local và Linux Cloud)."""

from __future__ import annotations

import logging
import os
import tempfile
from logging.handlers import RotatingFileHandler
from pathlib import Path

from core.constants import DEFAULT_LOG_DIR

LOG_FILENAME = "excel_data_toolkit.log"
_LOGGER_CONFIGURED = False


def get_log_file_path(log_dir: Path | None = None) -> Path:
    """Trả về đường dẫn file nhật ký chính (tự động chuyển sang thư mục tạm nếu thư mục app chỉ đọc)."""
    if log_dir is not None:
        target_dir = log_dir
    elif os.environ.get("EXCEL_TOOLKIT_MODE", "").strip().lower() == "local":
        target_dir = DEFAULT_LOG_DIR
    else:
        target_dir = Path(tempfile.gettempdir()) / "excel_data_toolkit_logs"

    try:
        target_dir.mkdir(parents=True, exist_ok=True)
        return target_dir / LOG_FILENAME
    except OSError:
        fallback_dir = Path(tempfile.gettempdir()) / "excel_data_toolkit_logs"
        fallback_dir.mkdir(parents=True, exist_ok=True)
        return fallback_dir / LOG_FILENAME


def configure_logging(log_dir: Path | None = None, level: int = logging.INFO) -> Path:
    """Cấu hình logger xoay vòng UTF-8 một lần duy nhất (không bao giờ gây lỗi trên môi trường Cloud)."""
    global _LOGGER_CONFIGURED
    log_path = get_log_file_path(log_dir)

    root_logger = logging.getLogger("excel_data_toolkit")
    root_logger.setLevel(level)

    if not _LOGGER_CONFIGURED:
        formatter = logging.Formatter(
            fmt="%(asctime)s | %(levelname)-8s | %(name)s | %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S",
        )
        try:
            file_handler = RotatingFileHandler(
                filename=str(log_path),
                maxBytes=5 * 1024 * 1024,  # 5 MB
                backupCount=5,
                encoding="utf-8",
            )
            file_handler.setFormatter(formatter)
            root_logger.addHandler(file_handler)
        except OSError:
            stream_handler = logging.StreamHandler()
            stream_handler.setFormatter(formatter)
            root_logger.addHandler(stream_handler)
        _LOGGER_CONFIGURED = True

    return log_path


def get_logger(name: str) -> logging.Logger:
    """Lấy logger theo tên module."""
    configure_logging()
    return logging.getLogger(f"excel_data_toolkit.{name}")


def read_recent_logs(max_lines: int = 100, log_dir: Path | None = None) -> str:
    """Đọc các dòng nhật ký gần nhất để hiển thị trên giao diện."""
    log_path = get_log_file_path(log_dir)
    if not log_path.exists():
        return "Chưa có nhật ký hoạt động."
    try:
        with log_path.open("r", encoding="utf-8", errors="replace") as f:
            lines = f.readlines()
        return "".join(lines[-max_lines:]).strip() or "Nhật ký đang trống."
    except OSError as exc:
        return f"Không thể đọc file nhật ký: {exc}"
