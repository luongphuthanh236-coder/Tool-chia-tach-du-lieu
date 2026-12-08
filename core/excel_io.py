"""Lớp đọc/ghi Excel tối ưu bộ nhớ, hỗ trợ Polars cho dữ liệu lớn và bảo toàn định dạng."""

from __future__ import annotations

import datetime as dt
import itertools
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterable

import openpyxl
import pandas as pd
import xlsxwriter

from core.constants import (
    DEFAULT_PREVIEW_ROWS,
    LARGE_FILE_THRESHOLD_MB,
)
from core.file_utils import sanitize_sheet_name
from core.logger import get_logger
from core.validators import (
    assert_not_overwriting_source,
    check_excel_col_limit,
    check_excel_row_limit,
    validate_excel_file,
)

logger = get_logger("excel_io")


@dataclass
class SheetFormatProfile:
    """Thông tin định dạng trích xuất từ sheet nguồn để tái tạo khi xuất file."""

    column_widths: dict[str, float] = field(default_factory=dict)
    column_number_formats: dict[str, str] = field(default_factory=dict)
    header_font_name: str = "Calibri"
    header_font_size: int = 11
    header_bold: bool = True
    header_font_color: str = "#FFFFFF"
    header_bg_color: str = "#1D6F42"
    freeze_header: bool = True


def _normalize_column_names(raw_headers: list[Any]) -> list[str]:
    """Chuẩn hóa danh sách tên cột: xử lý ô trống và cột trùng tên mà không mất cột."""
    result: list[str] = []
    seen: dict[str, int] = {}
    for idx, val in enumerate(raw_headers, start=1):
        base = str(val).strip() if val is not None and str(val).strip() != "" else f"Cot_{idx}"
        if base in seen:
            seen[base] += 1
            col_name = f"{base}_{seen[base]}"
        else:
            seen[base] = 1
            col_name = base
        result.append(col_name)
    return result


def preview_sheet(
    file_path: str | Path,
    sheet_name: str,
    n_rows: int = DEFAULT_PREVIEW_ROWS,
    header_row: int = 1,
) -> pd.DataFrame:
    """Xem trước tối đa n_rows dòng đầu tiên bằng streaming read_only (không nạp toàn bộ file vào RAM)."""
    path = Path(file_path)
    wb = openpyxl.load_workbook(filename=str(path), read_only=True, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Không tìm thấy sheet '{sheet_name}' trong file '{path.name}'.")
        ws = wb[sheet_name]
        row_iter = ws.iter_rows(min_row=header_row, values_only=True)
        try:
            raw_headers = list(next(row_iter))
        except StopIteration:
            return pd.DataFrame()

        # Cắt bỏ các cột rỗng hoàn toàn ở cuối header nếu cần
        while raw_headers and raw_headers[-1] is None:
            raw_headers.pop()

        if not raw_headers:
            return pd.DataFrame()

        headers = _normalize_column_names(raw_headers)
        col_count = len(headers)

        data_rows: list[list[Any]] = []
        for row in itertools.islice(row_iter, n_rows):
            vals = list(row[:col_count])
            if len(vals) < col_count:
                vals.extend([None] * (col_count - len(vals)))
            data_rows.append(vals)

        return pd.DataFrame(data_rows, columns=headers)
    finally:
        wb.close()


def read_sheet_headers(
    file_path: str | Path,
    sheet_name: str,
    header_row: int = 1,
) -> list[str]:
    """Đọc nhanh danh sách cột của một sheet mà không nạp dữ liệu vào RAM."""
    path = Path(file_path)
    wb = openpyxl.load_workbook(filename=str(path), read_only=True, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Không tìm thấy sheet '{sheet_name}' trong file '{path.name}'.")
        ws = wb[sheet_name]
        row_iter = ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True)
        try:
            raw_headers = list(next(row_iter))
        except StopIteration:
            return []
        while raw_headers and raw_headers[-1] is None:
            raw_headers.pop()
        return _normalize_column_names(raw_headers) if raw_headers else []
    finally:
        wb.close()


def count_sheet_data_rows(
    file_path: str | Path,
    sheet_name: str,
    header_row: int = 1,
    skip_empty_rows: bool = False,
) -> int:
    """Đếm số dòng dữ liệu chính xác theo chế độ streaming (không tốn RAM)."""
    path = Path(file_path)
    wb = openpyxl.load_workbook(filename=str(path), read_only=True, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Không tìm thấy sheet '{sheet_name}' trong file '{path.name}'.")
        ws = wb[sheet_name]
        count = 0
        for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
            if skip_empty_rows:
                if any(v is not None and str(v).strip() != "" for v in row):
                    count += 1
            else:
                count += 1
        return count
    finally:
        wb.close()


def _normalize_rgb_hex(color_obj: Any, default: str) -> str:
    """Chuyển màu OpenPyXL (ARGB/RGB) sang chuỗi hex #RRGGBB cho XlsxWriter."""
    if color_obj is None:
        return default
    rgb = getattr(color_obj, "rgb", None)
    if not isinstance(rgb, str):
        return default
    rgb = rgb.strip()
    if len(rgb) == 8:
        hex_part = rgb[2:]
        if hex_part == "000000" and rgb.startswith("00"):
            return default
        return f"#{hex_part}"
    if len(rgb) == 6:
        return f"#{rgb}"
    return default


def extract_sheet_format_profile(
    file_path: str | Path,
    sheet_name: str,
    header_row: int = 1,
    sample_rows: int = 15,
) -> SheetFormatProfile:
    """Trích xuất thông tin độ rộng cột và number_format từ sheet gốc.

    Với file quá lớn, dùng read_only để tránh tốn RAM.
    """
    profile = SheetFormatProfile()
    path = Path(file_path)
    validation = validate_excel_file(path)
    if not validation.is_valid:
        return profile

    use_read_only = validation.file_size_mb >= LARGE_FILE_THRESHOLD_MB
    wb = openpyxl.load_workbook(
        filename=str(path),
        read_only=use_read_only,
        data_only=True,
    )
    try:
        if sheet_name not in wb.sheetnames:
            return profile
        ws = wb[sheet_name]

        header_cells = list(
            next(
                ws.iter_rows(min_row=header_row, max_row=header_row, values_only=False),
                [],
            )
        )
        while header_cells and header_cells[-1].value is None:
            header_cells.pop()

        if not header_cells:
            return profile

        headers = _normalize_column_names([c.value for c in header_cells])

        # Trích xuất style header từ ô đầu tiên có fill rõ ràng
        first_cell = header_cells[0]
        if first_cell.font:
            if first_cell.font.name:
                profile.header_font_name = first_cell.font.name
            if first_cell.font.size:
                profile.header_font_size = int(first_cell.font.size)
            profile.header_bold = bool(first_cell.font.bold)
            profile.header_font_color = _normalize_rgb_hex(first_cell.font.color, "#FFFFFF")

        if first_cell.fill and getattr(first_cell.fill, "fill_type", None) == "solid":
            bg = _normalize_rgb_hex(first_cell.fill.fgColor, "#1D6F42")
            if bg.upper() != "#000000":
                profile.header_bg_color = bg

        # Trích xuất độ rộng cột nếu không ở chế độ read_only
        if not use_read_only:
            for idx, col_name in enumerate(headers, start=1):
                col_letter = openpyxl.utils.get_column_letter(idx)
                dim = ws.column_dimensions.get(col_letter)
                if dim and dim.width:
                    profile.column_widths[col_name] = float(dim.width)

        # Trích xuất number_format của các cột từ một vài dòng dữ liệu đầu tiên
        for row_cells in itertools.islice(
            ws.iter_rows(min_row=header_row + 1, values_only=False),
            sample_rows,
        ):
            for idx, col_name in enumerate(headers):
                if col_name in profile.column_number_formats:
                    continue
                if idx < len(row_cells):
                    cell = row_cells[idx]
                    if cell.value is not None and cell.number_format and cell.number_format != "General":
                        profile.column_number_formats[col_name] = cell.number_format
    except Exception as exc:
        logger.warning("Không thể trích xuất định dạng sheet '%s': %s", sheet_name, exc)
    finally:
        wb.close()

    return profile


def read_sheet_dataframe(
    file_path: str | Path,
    sheet_name: str,
    header_row: int = 1,
    prefer_polars: bool | None = None,
) -> tuple[pd.DataFrame, str]:
    """Đọc toàn bộ dữ liệu một sheet thành pandas DataFrame.

    Trả về (DataFrame, engine_used). Tự động dùng Polars (calamine) khi file lớn
    và header ở dòng 1 để tối ưu tốc độ & bộ nhớ.
    """
    path = Path(file_path)
    validation = validate_excel_file(path)
    if not validation.is_valid:
        raise ValueError(" ".join(validation.errors))

    use_polars = prefer_polars if prefer_polars is not None else validation.is_large_file

    # Sử dụng Polars + calamine cho file lớn khi tiêu đề ở dòng 1
    if use_polars and header_row == 1:
        try:
            import polars as pl

            pl_df = pl.read_excel(
                source=str(path),
                sheet_name=sheet_name,
                engine="calamine",
                has_header=True,
                drop_empty_rows=False,
            )
            df = pl_df.to_pandas()
            df.columns = _normalize_column_names(list(df.columns))
            logger.info(
                "Đã đọc '%s' [%s] bằng Polars (%d dòng, %d cột).",
                path.name,
                sheet_name,
                len(df),
                len(df.columns),
            )
            return df, "polars"
        except Exception as exc:
            logger.warning(
                "Không thể đọc bằng Polars (%s), tự động chuyển sang OpenPyXL.", exc
            )

    # Đọc bằng OpenPyXL read_only streaming (an toàn, giữ chính xác kiểu dữ liệu gốc)
    wb = openpyxl.load_workbook(filename=str(path), read_only=True, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Không tìm thấy sheet '{sheet_name}' trong file '{path.name}'.")
        ws = wb[sheet_name]
        row_iter = ws.iter_rows(min_row=header_row, values_only=True)
        try:
            raw_headers = list(next(row_iter))
        except StopIteration:
            return pd.DataFrame(), "openpyxl"

        while raw_headers and raw_headers[-1] is None:
            raw_headers.pop()

        if not raw_headers:
            return pd.DataFrame(), "openpyxl"

        headers = _normalize_column_names(raw_headers)
        col_count = len(headers)

        rows: list[list[Any]] = []
        for row in row_iter:
            vals = list(row[:col_count])
            if len(vals) < col_count:
                vals.extend([None] * (col_count - len(vals)))
            rows.append(vals)

        df = pd.DataFrame(rows, columns=headers)
        logger.info(
            "Đã đọc '%s' [%s] bằng OpenPyXL (%d dòng, %d cột).",
            path.name,
            sheet_name,
            len(df),
            len(df.columns),
        )
        return df, "openpyxl"
    finally:
        wb.close()


def _clean_cell_value(val: Any) -> Any:
    """Chuẩn hóa giá trị ô trước khi ghi ra XlsxWriter (xử lý NaN/NaT/Timestamp)."""
    if val is None:
        return None
    if isinstance(val, float) and pd.isna(val):
        return None
    if val is pd.NaT:
        return None
    if isinstance(val, pd.Timestamp):
        if pd.isna(val):
            return None
        py_dt = val.to_pydatetime()
        if py_dt.tzinfo is not None:
            py_dt = py_dt.replace(tzinfo=None)
        return py_dt
    if isinstance(val, dt.datetime) and val.tzinfo is not None:
        return val.replace(tzinfo=None)
    try:
        if pd.isna(val):
            return None
    except (TypeError, ValueError):
        pass
    return val


def _write_df_to_xlsxwriter_sheet(
    workbook: xlsxwriter.Workbook,
    sheet_name: str,
    df: pd.DataFrame,
    format_profile: SheetFormatProfile | None = None,
) -> None:
    """Ghi một DataFrame vào một worksheet XlsxWriter với tiêu đề và định dạng dữ liệu."""
    ok_rows, row_err = check_excel_row_limit(len(df), include_header=True)
    if not ok_rows:
        raise ValueError(f"Sheet '{sheet_name}': {row_err}")

    ok_cols, col_err = check_excel_col_limit(len(df.columns))
    if not ok_cols:
        raise ValueError(f"Sheet '{sheet_name}': {col_err}")

    profile = format_profile or SheetFormatProfile()
    ws = workbook.add_worksheet(sheet_name)

    header_fmt = workbook.add_format(
        {
            "bold": profile.header_bold,
            "font_name": profile.header_font_name,
            "font_size": profile.header_font_size,
            "font_color": profile.header_font_color,
            "bg_color": profile.header_bg_color,
            "border": 1,
            "align": "center",
            "valign": "vcenter",
            "text_wrap": True,
        }
    )

    default_date_fmt = workbook.add_format({"num_format": "dd/mm/yyyy", "border": 1})
    default_datetime_fmt = workbook.add_format(
        {"num_format": "dd/mm/yyyy hh:mm:ss", "border": 1}
    )
    default_cell_fmt = workbook.add_format({"border": 1})

    col_custom_formats: dict[int, Any] = {}
    columns = list(df.columns)

    # Ghi dòng tiêu đề
    ws.set_row(0, 24)
    for col_idx, col_name in enumerate(columns):
        ws.write(0, col_idx, str(col_name), header_fmt)
        num_fmt = profile.column_number_formats.get(str(col_name))
        if num_fmt:
            col_custom_formats[col_idx] = workbook.add_format(
                {"num_format": num_fmt, "border": 1}
            )

    # Theo dõi độ dài tối đa của mỗi cột để tự căn chỉnh độ rộng
    max_widths = [len(str(col)) + 4 for col in columns]

    # Ghi dữ liệu từng dòng (nhanh, ít bộ nhớ hơn openpyxl)
    records = df.itertuples(index=False, name=None)
    for row_idx, row_tuple in enumerate(records, start=1):
        for col_idx, raw_val in enumerate(row_tuple):
            val = _clean_cell_value(raw_val)
            custom_fmt = col_custom_formats.get(col_idx)

            if val is None:
                ws.write_blank(row_idx, col_idx, None, custom_fmt or default_cell_fmt)
            elif isinstance(val, dt.datetime):
                fmt = custom_fmt or (
                    default_date_fmt
                    if val.hour == 0 and val.minute == 0 and val.second == 0
                    else default_datetime_fmt
                )
                ws.write_datetime(row_idx, col_idx, val, fmt)
                max_widths[col_idx] = max(max_widths[col_idx], 14)
            elif isinstance(val, dt.date):
                ws.write_datetime(
                    row_idx,
                    col_idx,
                    dt.datetime(val.year, val.month, val.day),
                    custom_fmt or default_date_fmt,
                )
                max_widths[col_idx] = max(max_widths[col_idx], 13)
            else:
                ws.write(row_idx, col_idx, val, custom_fmt or default_cell_fmt)
                if row_idx <= 200:  # Chỉ đo mẫu 200 dòng đầu để tối ưu tốc độ file lớn
                    val_len = len(str(val))
                    if val_len + 3 > max_widths[col_idx]:
                        max_widths[col_idx] = val_len + 3

    # Áp dụng độ rộng cột (ưu tiên độ rộng từ file gốc nếu có)
    for col_idx, col_name in enumerate(columns):
        source_width = profile.column_widths.get(str(col_name))
        width = source_width if source_width else min(max(max_widths[col_idx], 10), 50)
        ws.set_column(col_idx, col_idx, width)

    if profile.freeze_header and len(columns) > 0:
        ws.freeze_panes(1, 0)
        if len(df) > 0:
            ws.autofilter(0, 0, len(df), len(columns) - 1)


def write_dataframe_to_excel(
    df: pd.DataFrame,
    output_path: str | Path,
    sheet_name: str = "DuLieu",
    format_profile: SheetFormatProfile | None = None,
    source_paths: Iterable[str | Path] | None = None,
) -> Path:
    """Xuất một DataFrame ra file Excel (.xlsx) an toàn, giữ tiêu đề và định dạng."""
    out_path = Path(output_path)
    assert_not_overwriting_source(out_path, source_paths)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    safe_sheet = sanitize_sheet_name(sheet_name, default="DuLieu")
    workbook = xlsxwriter.Workbook(
        str(out_path),
        {"nan_inf_to_errors": True, "strings_to_urls": False},
    )
    try:
        _write_df_to_xlsxwriter_sheet(workbook, safe_sheet, df, format_profile)
    finally:
        workbook.close()

    return out_path


def write_multi_sheet_excel(
    sheets_map: dict[str, pd.DataFrame],
    output_path: str | Path,
    format_profile: SheetFormatProfile | None = None,
    sheet_profiles: dict[str, SheetFormatProfile] | None = None,
    source_paths: Iterable[str | Path] | None = None,
) -> tuple[Path, dict[str, str]]:
    """Xuất nhiều DataFrame thành nhiều sheet trong 1 file Excel.

    Trả về (đường dẫn file, mapping tên_nhóm -> tên_sheet_thực_tế).
    """
    out_path = Path(output_path)
    assert_not_overwriting_source(out_path, source_paths)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    used_names: set[str] = set()
    name_mapping: dict[str, str] = {}

    workbook = xlsxwriter.Workbook(
        str(out_path),
        {"nan_inf_to_errors": True, "strings_to_urls": False},
    )
    try:
        for raw_name, df in sheets_map.items():
            safe_name = sanitize_sheet_name(raw_name, existing_names=used_names, default="Sheet")
            name_mapping[raw_name] = safe_name
            prof = (sheet_profiles or {}).get(raw_name) or format_profile
            _write_df_to_xlsxwriter_sheet(workbook, safe_name, df, prof)
    finally:
        workbook.close()

    return out_path, name_mapping
