"""Kiểm tra tính hợp lệ, dung lượng, cấu trúc file Excel và bảo vệ an toàn file nguồn."""

from __future__ import annotations

import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

import openpyxl

from core.constants import (
    EXCEL_MAX_COLS,
    EXCEL_MAX_ROWS,
    LARGE_FILE_THRESHOLD_MB,
    SUPPORTED_EXTENSIONS,
)
from core.logger import get_logger

logger = get_logger("validators")


@dataclass
class FileValidationResult:
    """Kết quả kiểm tra sơ bộ file Excel trước khi xử lý."""

    is_valid: bool
    file_path: Path
    file_size_mb: float = 0.0
    is_large_file: bool = False
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


@dataclass
class SheetMetadata:
    """Thông tin tóm tắt của một sheet đọc theo chế độ streaming (nhẹ RAM)."""

    name: str
    estimated_rows: int
    estimated_cols: int
    headers: list[str] = field(default_factory=list)
    is_empty: bool = False


@dataclass
class WorkbookInspectionResult:
    """Kết quả kiểm tra toàn bộ cấu trúc một workbook Excel."""

    validation: FileValidationResult
    sheets: list[SheetMetadata] = field(default_factory=list)

    @property
    def sheet_names(self) -> list[str]:
        return [s.name for s in self.sheets]


def validate_excel_file(file_path: str | Path) -> FileValidationResult:
    """Kiểm tra tồn tại, phần mở rộng, dung lượng và tính toàn vẹn của file Excel."""
    path = Path(file_path)
    result = FileValidationResult(is_valid=True, file_path=path)

    if not path.exists():
        result.is_valid = False
        result.errors.append(f"Không tìm thấy file: {path}")
        return result

    if not path.is_file():
        result.is_valid = False
        result.errors.append(f"Đường dẫn không phải là tập tin hợp lệ: {path}")
        return result

    ext = path.suffix.lower()
    if ext not in SUPPORTED_EXTENSIONS:
        result.is_valid = False
        result.errors.append(
            f"Định dạng '{ext}' chưa được hỗ trợ. Vui lòng sử dụng file Excel (.xlsx hoặc .xlsm)."
        )
        return result

    size_bytes = path.stat().st_size
    result.file_size_mb = round(size_bytes / (1024 * 1024), 2)

    if size_bytes == 0:
        result.is_valid = False
        result.errors.append("File Excel có dung lượng 0 byte (file trống hoặc bị lỗi).")
        return result

    if result.file_size_mb >= LARGE_FILE_THRESHOLD_MB:
        result.is_large_file = True
        result.warnings.append(
            f"File có dung lượng lớn ({result.file_size_mb:.2f} MB). "
            "Hệ thống sẽ ưu tiên chế độ tối ưu bộ nhớ (Polars / streaming) khi xử lý."
        )

    # Kiểm tra cấu trúc nén ZIP của chuẩn OOXML (.xlsx/.xlsm)
    if not zipfile.is_zipfile(path):
        result.is_valid = False
        result.errors.append(
            "File không đúng chuẩn Excel OOXML, có thể bị hỏng hoặc đang được đặt mật khẩu bảo vệ."
        )
        return result

    try:
        with zipfile.ZipFile(path, "r") as zf:
            names = set(zf.namelist())
            if "[Content_Types].xml" not in names or not any(
                n.startswith("xl/") for n in names
            ):
                result.is_valid = False
                result.errors.append("Cấu trúc nội bộ file Excel bị thiếu thành phần chuẩn (xl/).")
                return result
    except zipfile.BadZipFile:
        result.is_valid = False
        result.errors.append("File Excel bị hỏng cấu trúc nén ZIP, không thể đọc.")
        return result
    except PermissionError:
        result.is_valid = False
        result.errors.append(
            "Không có quyền đọc file. Vui lòng đóng file nếu đang mở trong Excel."
        )
        return result
    except OSError as exc:
        result.is_valid = False
        result.errors.append(f"Lỗi hệ thống khi truy cập file: {exc}")
        return result

    return result


def inspect_workbook(
    file_path: str | Path,
    header_row: int = 1,
) -> WorkbookInspectionResult:
    """Đọc cấu trúc các sheet bằng chế độ read_only=True (không nạp toàn bộ dữ liệu vào RAM)."""
    validation = validate_excel_file(file_path)
    inspection = WorkbookInspectionResult(validation=validation)
    if not validation.is_valid:
        return inspection

    wb = None
    try:
        wb = openpyxl.load_workbook(
            filename=str(validation.file_path),
            read_only=True,
            data_only=True,
        )
        for name in wb.sheetnames:
            ws = wb[name]
            max_row = ws.max_row or 0
            max_col = ws.max_column or 0

            headers: list[str] = []
            has_any_data = False
            try:
                for row_idx, row_values in enumerate(
                    ws.iter_rows(
                        min_row=1,
                        max_row=max(header_row + 1, 2),
                        values_only=True,
                    ),
                    start=1,
                ):
                    if any(v is not None and str(v).strip() != "" for v in row_values):
                        has_any_data = True
                    if row_idx == header_row:
                        headers = [
                            str(v).strip() if v is not None and str(v).strip() != "" else f"Cot_{idx}"
                            for idx, v in enumerate(row_values, start=1)
                        ]
            except Exception as exc:
                logger.warning("Không thể đọc dòng đầu của sheet '%s': %s", name, exc)

            # Cắt bỏ các cột rỗng thừa ở cuối danh sách headers
            while headers and headers[-1].startswith("Cot_") and max_col < len(headers):
                headers.pop()

            is_empty = (max_row == 0) or (not has_any_data and max_row <= 2)
            inspection.sheets.append(
                SheetMetadata(
                    name=name,
                    estimated_rows=max_row,
                    estimated_cols=max(max_col, len(headers)),
                    headers=headers,
                    is_empty=is_empty,
                )
            )
    except Exception as exc:
        logger.exception("Lỗi kiểm tra cấu trúc workbook: %s", validation.file_path)
        validation.is_valid = False
        validation.errors.append(f"Không thể đọc cấu trúc file Excel: {exc}")
    finally:
        if wb is not None:
            wb.close()

    return inspection


def check_excel_row_limit(
    data_row_count: int,
    include_header: bool = True,
) -> tuple[bool, str]:
    """Kiểm tra tổng số dòng có vượt giới hạn 1.048.576 dòng/sheet của Excel hay không."""
    total_rows = data_row_count + (1 if include_header else 0)
    if total_rows > EXCEL_MAX_ROWS:
        return (
            False,
            f"Tổng số dòng ({total_rows:,}) vượt quá giới hạn tối đa của Excel "
            f"({EXCEL_MAX_ROWS:,} dòng/sheet). Vui lòng tách dữ liệu thành nhiều phần nhỏ hơn.",
        )
    return True, ""


def check_excel_col_limit(col_count: int) -> tuple[bool, str]:
    """Kiểm tra tổng số cột có vượt giới hạn 16.384 cột của Excel hay không."""
    if col_count > EXCEL_MAX_COLS:
        return (
            False,
            f"Số lượng cột ({col_count:,}) vượt quá giới hạn tối đa của Excel ({EXCEL_MAX_COLS:,} cột/sheet).",
        )
    return True, ""


def assert_not_overwriting_source(
    output_path: str | Path,
    source_paths: Iterable[str | Path] | None,
) -> None:
    """Ngăn chặn tuyệt đối việc ghi đè lên bất kỳ file nguồn nào."""
    if not source_paths:
        return
    resolved_out = Path(output_path).resolve()
    for src in source_paths:
        if not src:
            continue
        if resolved_out == Path(src).resolve():
            raise ValueError(
                f"Thao tác bị chặn để bảo vệ file nguồn: không được phép ghi đè lên '{resolved_out}'."
            )
