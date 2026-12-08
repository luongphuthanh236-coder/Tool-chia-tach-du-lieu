"""Tiện ích xử lý tên file, tên sheet, thư mục đầu ra an toàn và hộp thoại Windows."""

from __future__ import annotations

import os
import re
import subprocess
import sys
from datetime import datetime
from pathlib import Path
from typing import Iterable

from core.constants import (
    DEFAULT_OUTPUT_DIR,
    EXCEL_MAX_SHEET_NAME_LEN,
    SUPPORTED_EXTENSIONS,
    WINDOWS_RESERVED_NAMES,
)
from core.logger import get_logger

logger = get_logger("file_utils")


def sanitize_filename(name: str, default: str = "ket_qua", max_len: int = 120) -> str:
    """Làm sạch tên file hợp lệ trên Windows, giữ nguyên tiếng Việt có dấu."""
    if name is None:
        cleaned = ""
    else:
        cleaned = str(name).strip()

    # Thay thế ký tự cấm trên Windows và ký tự điều khiển
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", cleaned)
    # Rút gọn khoảng trắng và dấu gạch dưới liên tiếp
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")

    if not cleaned:
        cleaned = default

    if cleaned.upper() in WINDOWS_RESERVED_NAMES:
        cleaned = f"_{cleaned}"

    if len(cleaned) > max_len:
        cleaned = cleaned[:max_len].rstrip(" .")

    return cleaned or default


def sanitize_sheet_name(
    name: str,
    existing_names: set[str] | None = None,
    default: str = "Sheet",
) -> str:
    """Làm sạch tên sheet hợp lệ của Excel (<= 31 ký tự, không trùng lặp không phân biệt hoa thường)."""
    raw = "" if name is None else str(name).strip()
    cleaned = re.sub(r"[\\/*?:\[\]]", "_", raw)
    cleaned = cleaned.strip("'")
    cleaned = re.sub(r"\s+", " ", cleaned).strip()

    if not cleaned:
        cleaned = default

    base = cleaned[:EXCEL_MAX_SHEET_NAME_LEN]
    if existing_names is None:
        return base

    existing_lower = {item.lower() for item in existing_names}
    candidate = base
    counter = 1
    while candidate.lower() in existing_lower:
        suffix = f"_{counter}"
        max_base_len = EXCEL_MAX_SHEET_NAME_LEN - len(suffix)
        candidate = f"{base[:max_base_len]}{suffix}"
        counter += 1

    existing_names.add(candidate)
    return candidate


def ensure_safe_output_dir(
    base_dir: str | Path | None = None,
    prefix: str = "KetQua",
    create_subfolder: bool = True,
) -> Path:
    """Tạo thư mục đầu ra an toàn (tự động tạo thư mục con kèm mốc thời gian để không ghi đè)."""
    root = Path(base_dir) if base_dir else DEFAULT_OUTPUT_DIR
    root.mkdir(parents=True, exist_ok=True)

    if not create_subfolder:
        return root

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_prefix = sanitize_filename(prefix, default="KetQua", max_len=40)
    candidate = root / f"{safe_prefix}_{timestamp}"
    counter = 1
    while candidate.exists():
        candidate = root / f"{safe_prefix}_{timestamp}_{counter}"
        counter += 1
    candidate.mkdir(parents=True, exist_ok=True)
    return candidate


def ensure_unique_filepath(
    directory: str | Path,
    filename: str,
    extension: str = ".xlsx",
    source_paths: Iterable[str | Path] | None = None,
) -> Path:
    """Trả về đường dẫn file đầu ra duy nhất, đảm bảo KHÔNG trùng file nguồn hoặc file đã tồn tại."""
    dir_path = Path(directory)
    dir_path.mkdir(parents=True, exist_ok=True)

    ext = extension if extension.startswith(".") else f".{extension}"
    stem = Path(filename).stem if filename.lower().endswith(ext.lower()) else filename
    safe_stem = sanitize_filename(stem, default="ket_qua")

    resolved_sources = set()
    if source_paths:
        for src in source_paths:
            try:
                resolved_sources.add(Path(src).resolve())
            except OSError:
                continue

    candidate = dir_path / f"{safe_stem}{ext}"
    counter = 1
    while candidate.exists() or candidate.resolve() in resolved_sources:
        candidate = dir_path / f"{safe_stem}_{counter}{ext}"
        counter += 1

    return candidate


def list_excel_files_in_folder(
    folder_path: str | Path,
    recursive: bool = False,
) -> list[Path]:
    """Liệt kê tất cả file Excel hợp lệ trong thư mục (bỏ qua file tạm ~$ của Excel)."""
    folder = Path(folder_path)
    if not folder.exists() or not folder.is_dir():
        return []

    iterator = folder.rglob("*") if recursive else folder.iterdir()
    files: list[Path] = []
    for item in iterator:
        if (
            item.is_file()
            and not item.name.startswith("~$")
            and item.suffix.lower() in SUPPORTED_EXTENSIONS
        ):
            files.append(item)

    files.sort(key=lambda p: str(p).lower())
    return files


def open_folder_in_explorer(folder_path: str | Path) -> tuple[bool, str]:
    """Mở thư mục kết quả bằng Windows File Explorer."""
    target = Path(folder_path)
    if target.is_file():
        target = target.parent

    if not target.exists():
        return False, f"Thư mục không tồn tại: {target}"

    try:
        if sys.platform.startswith("win"):
            os.startfile(str(target))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(target)])
        else:
            subprocess.Popen(["xdg-open", str(target)])
        logger.info("Đã mở thư mục kết quả: %s", target)
        return True, f"Đã mở thư mục: {target}"
    except Exception as exc:
        logger.exception("Lỗi khi mở thư mục %s", target)
        return False, f"Không thể mở thư mục: {exc}"


def _run_tk_dialog(script: str) -> str:
    """Chạy hộp thoại Tkinter trong tiến trình con riêng để tương thích tuyệt đối với luồng Streamlit."""
    try:
        creationflags = 0
        if sys.platform.startswith("win"):
            creationflags = subprocess.CREATE_NO_WINDOW
        completed = subprocess.run(
            [sys.executable, "-c", script],
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=180,
            creationflags=creationflags,
        )
        if completed.returncode == 0:
            return completed.stdout.strip()
        logger.warning("Hộp thoại Tkinter kết thúc với mã %s: %s", completed.returncode, completed.stderr)
        return ""
    except Exception as exc:
        logger.warning("Không thể mở hộp thoại chọn tệp/thư mục Windows: %s", exc)
        return ""


def pick_excel_file_dialog(title: str = "Chọn file Excel") -> str:
    """Mở hộp thoại Windows chọn một file Excel (.xlsx, .xlsm)."""
    script = (
        "import tkinter as tk\n"
        "from tkinter import filedialog\n"
        "root = tk.Tk()\n"
        "root.withdraw()\n"
        "root.attributes('-topmost', True)\n"
        f"path = filedialog.askopenfilename(title={title!r}, "
        "filetypes=[('Excel Files', '*.xlsx *.xlsm'), ('All Files', '*.*')])\n"
        "print(path or '')\n"
        "root.destroy()\n"
    )
    return _run_tk_dialog(script)


def pick_multiple_excel_files_dialog(title: str = "Chọn nhiều file Excel") -> list[str]:
    """Mở hộp thoại Windows chọn nhiều file Excel cùng lúc."""
    script = (
        "import json, tkinter as tk\n"
        "from tkinter import filedialog\n"
        "root = tk.Tk()\n"
        "root.withdraw()\n"
        "root.attributes('-topmost', True)\n"
        f"paths = filedialog.askopenfilenames(title={title!r}, "
        "filetypes=[('Excel Files', '*.xlsx *.xlsm'), ('All Files', '*.*')])\n"
        "print(json.dumps(list(paths), ensure_ascii=False))\n"
        "root.destroy()\n"
    )
    raw = _run_tk_dialog(script)
    if not raw:
        return []
    import json

    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        return []


def pick_folder_dialog(title: str = "Chọn thư mục") -> str:
    """Mở hộp thoại Windows chọn một thư mục."""
    script = (
        "import tkinter as tk\n"
        "from tkinter import filedialog\n"
        "root = tk.Tk()\n"
        "root.withdraw()\n"
        "root.attributes('-topmost', True)\n"
        f"path = filedialog.askdirectory(title={title!r})\n"
        "print(path or '')\n"
        "root.destroy()\n"
    )
    return _run_tk_dialog(script)
