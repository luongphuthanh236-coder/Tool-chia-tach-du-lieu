"""Quản lý chế độ vận hành (Web công khai vs Máy cục bộ) và cô lập thư mục theo phiên người dùng."""

from __future__ import annotations

import os
import shutil
import tempfile
import time
import uuid
import zipfile
from pathlib import Path
from typing import Literal

from core.constants import SUPPORTED_EXTENSIONS
from core.logger import get_logger

logger = get_logger("runtime")

AppMode = Literal["web", "local"]

SESSION_ROOT_DIR = Path(tempfile.gettempdir()) / "excel_data_toolkit_sessions"
DEFAULT_SESSION_TTL_SECONDS = 2 * 60 * 60  # Tự động dọn dẹp dữ liệu phiên cũ sau 2 giờ


def get_app_mode() -> AppMode:
    """Xác định chế độ chạy ứng dụng.

    - Đặt biến môi trường EXCEL_TOOLKIT_MODE=local để bật chế độ máy tính cá nhân
      (cho phép duyệt ổ đĩa trực tiếp trên máy chủ).
    - Mặc định trả về 'web' để an toàn khi triển khai cho người dùng ngoài mạng nội bộ.
    """
    raw = os.environ.get("EXCEL_TOOLKIT_MODE", "").strip().lower()
    if raw == "local":
        return "local"
    if raw == "web":
        return "web"

    # Nếu đang chạy trên môi trường cloud/container/Linux server -> luôn dùng web
    if os.environ.get("STREAMLIT_SHARING_MODE") or os.environ.get("RENDER") or os.environ.get("RAILWAY_ENVIRONMENT"):
        return "web"

    return "web"


def is_web_mode() -> bool:
    """Trả về True nếu ứng dụng đang chạy ở chế độ Web công khai / từ xa."""
    return get_app_mode() == "web"


def get_configured_access_code() -> str:
    """Lấy mã truy cập tùy chọn từ biến môi trường TOOLKIT_ACCESS_CODE hoặc Streamlit secrets."""
    env_code = os.environ.get("TOOLKIT_ACCESS_CODE", "").strip()
    if env_code:
        return env_code

    try:
        import streamlit as st

        if "TOOLKIT_ACCESS_CODE" in st.secrets:
            return str(st.secrets["TOOLKIT_ACCESS_CODE"]).strip()
    except Exception:
        pass

    return ""


def get_session_workspace(session_id: str) -> Path:
    """Trả về thư mục làm việc cô lập hoàn toàn cho một phiên người dùng."""
    safe_id = "".join(ch for ch in session_id if ch.isalnum() or ch in ("-", "_"))[:48]
    if not safe_id:
        safe_id = uuid.uuid4().hex
    ws = SESSION_ROOT_DIR / safe_id
    ws.mkdir(parents=True, exist_ok=True)
    return ws


def get_session_upload_dir(session_id: str) -> Path:
    """Thư mục lưu file tải lên của phiên hiện tại."""
    d = get_session_workspace(session_id) / "uploads"
    d.mkdir(parents=True, exist_ok=True)
    return d


def get_session_output_dir(session_id: str) -> Path:
    """Thư mục lưu kết quả đầu ra tạm thời của phiên hiện tại."""
    d = get_session_workspace(session_id) / "outputs"
    d.mkdir(parents=True, exist_ok=True)
    return d


def cleanup_session_workspace(session_id: str) -> bool:
    """Xóa sạch toàn bộ dữ liệu tải lên và kết quả tạm của phiên hiện tại."""
    ws = SESSION_ROOT_DIR / "".join(
        ch for ch in session_id if ch.isalnum() or ch in ("-", "_")
    )[:48]
    if ws.exists() and ws.is_dir():
        try:
            shutil.rmtree(ws, ignore_errors=True)
            logger.info("Đã dọn dẹp dữ liệu phiên làm việc: %s", ws.name)
            return True
        except OSError as exc:
            logger.warning("Không thể xóa thư mục phiên %s: %s", ws, exc)
    return False


def cleanup_expired_sessions(max_age_seconds: int = DEFAULT_SESSION_TTL_SECONDS) -> int:
    """Tự động xóa các thư mục phiên làm việc cũ quá hạn để giải phóng ổ đĩa máy chủ."""
    if not SESSION_ROOT_DIR.exists():
        return 0
    now = time.time()
    removed = 0
    for child in SESSION_ROOT_DIR.iterdir():
        if not child.is_dir():
            continue
        try:
            mtime = child.stat().st_mtime
            if (now - mtime) > max_age_seconds:
                shutil.rmtree(child, ignore_errors=True)
                removed += 1
        except OSError:
            continue
    return removed


def extract_excel_files_from_zip(
    zip_bytes: bytes,
    extract_dir: Path,
    max_files: int = 300,
    max_total_uncompressed_bytes: int = 400 * 1024 * 1024,
) -> list[Path]:
    """Giải nén an toàn các file Excel (.xlsx/.xlsm) từ file .zip tải lên (chống Zip Slip & Zip Bomb)."""
    import io

    extract_dir.mkdir(parents=True, exist_ok=True)
    extracted_paths: list[Path] = []
    total_size = 0

    with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue

            # Lấy tên file sạch, chống Zip Slip (../)
            raw_name = Path(info.filename).name
            if not raw_name or raw_name.startswith("~$") or raw_name.startswith("._"):
                continue

            ext = Path(raw_name).suffix.lower()
            if ext not in SUPPORTED_EXTENSIONS:
                continue

            if len(extracted_paths) >= max_files:
                raise ValueError(
                    f"File ZIP chứa quá nhiều file Excel (giới hạn tối đa {max_files} file/lần)."
                )

            total_size += info.file_size
            if total_size > max_total_uncompressed_bytes:
                raise ValueError(
                    "Tổng dung lượng sau giải nén vượt quá giới hạn an toàn (400 MB)."
                )

            # Đảm bảo không ghi đè file trùng tên từ các thư mục con khác nhau trong ZIP
            target = extract_dir / raw_name
            counter = 1
            while target.exists():
                target = extract_dir / f"{Path(raw_name).stem}_{counter}{ext}"
                counter += 1

            with zf.open(info, "r") as src, target.open("wb") as dst:
                shutil.copyfileobj(src, dst)
            extracted_paths.append(target)

    extracted_paths.sort(key=lambda p: p.name.lower())
    return extracted_paths


def build_zip_bytes(file_paths: list[Path]) -> bytes:
    """Đóng gói danh sách file kết quả thành 1 gói .zip trong bộ nhớ để người dùng tải xuống."""
    import io

    buffer = io.BytesIO()
    used_names: set[str] = set()
    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for path in file_paths:
            if not path.exists() or not path.is_file():
                continue
            arcname = path.name
            counter = 1
            while arcname.lower() in used_names:
                arcname = f"{path.stem}_{counter}{path.suffix}"
                counter += 1
            used_names.add(arcname.lower())
            zf.write(path, arcname=arcname)
    return buffer.getvalue()
