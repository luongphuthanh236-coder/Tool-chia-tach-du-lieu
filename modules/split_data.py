"""MODULE 01: TÁCH DỮ LIỆU EXCEL.

Hỗ trợ 4 chế độ tách độc lập:
1. Tách theo giá trị của một cột.
2. Tách theo số lượng dòng.
3. Tách theo danh sách giá trị được chọn.
4. Tách theo nhiều điều kiện lọc (AND / OR).

Hỗ trợ xuất thành nhiều file Excel hoặc nhiều sheet trong 1 file,
bảo toàn tiêu đề, tên cột và định dạng dữ liệu.
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Literal

import openpyxl
import pandas as pd

from core.constants import EXCEL_MAX_DATA_ROWS
from core.excel_io import (
    SheetFormatProfile,
    extract_sheet_format_profile,
    read_sheet_dataframe,
    read_sheet_headers,
    write_dataframe_to_excel,
    write_multi_sheet_excel,
)
from core.excel_style_copy import (
    should_use_full_style_copy,
    write_styled_multi_sheet_workbook,
)
from core.file_utils import (
    ensure_safe_output_dir,
    ensure_unique_filepath,
    sanitize_filename,
)
from core.logger import get_logger
from core.validators import check_excel_row_limit, validate_excel_file

logger = get_logger("split_data")

ProgressCallback = Callable[[float, str], None]

FILTER_OPERATORS: dict[str, str] = {
    "equals": "Bằng (=)",
    "not_equals": "Khác (!=)",
    "contains": "Chứa từ khóa",
    "not_contains": "Không chứa từ khóa",
    "starts_with": "Bắt đầu bằng",
    "ends_with": "Kết thúc bằng",
    "gt": "Lớn hơn (>)",
    "gte": "Lớn hơn hoặc bằng (>=)",
    "lt": "Nhỏ hơn (<)",
    "lte": "Nhỏ hơn hoặc bằng (<=)",
    "is_empty": "Ô trống / Rỗng",
    "not_empty": "Không trống",
}


@dataclass
class FilterCondition:
    """Một điều kiện lọc trên một cột dữ liệu."""

    column: str
    operator: str
    value: str = ""
    case_sensitive: bool = False


@dataclass
class SplitGroupSummary:
    """Thông tin thống kê từng nhóm sau khi tách."""

    group_name: str
    row_count: int
    output_target: str


@dataclass
class SplitDataResult:
    """Kết quả tổng hợp của Module 01: Tách dữ liệu."""

    success: bool
    input_rows: int = 0
    total_output_rows: int = 0
    output_dir: Path | None = None
    output_files: list[Path] = field(default_factory=list)
    groups: list[SplitGroupSummary] = field(default_factory=list)
    engine_used: str = "openpyxl"
    warnings: list[str] = field(default_factory=list)
    error_message: str = ""


def _notify(cb: ProgressCallback | None, progress: float, message: str) -> None:
    if cb:
        cb(min(max(progress, 0.0), 1.0), message)


def _format_group_key(val: object, empty_label: str = "Trong") -> str:
    """Chuyển giá trị nhóm thành chuỗi an toàn, hiển thị đẹp."""
    if val is None:
        return empty_label
    try:
        if pd.isna(val):
            return empty_label
    except (TypeError, ValueError):
        pass
    text = str(val).strip()
    if not text:
        return empty_label
    # Tránh hiển thị số nguyên dưới dạng 100.0
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return text


def get_unique_column_values(
    file_path: str | Path,
    sheet_name: str,
    column_name: str,
    header_row: int = 1,
    max_unique: int = 5000,
) -> tuple[list[str], int]:
    """Lấy danh sách các giá trị duy nhất của một cột để phục vụ chọn lọc trên UI."""
    df, _ = read_sheet_dataframe(file_path, sheet_name, header_row=header_row)
    if column_name not in df.columns:
        raise ValueError(f"Không tìm thấy cột '{column_name}' trong sheet '{sheet_name}'.")

    labels = df[column_name].map(lambda v: _format_group_key(v, empty_label="(Trống)"))
    unique_vals = list(dict.fromkeys(labels.tolist()))
    total_unique = len(unique_vals)
    return unique_vals[:max_unique], total_unique


def _build_condition_mask(df: pd.DataFrame, cond: FilterCondition) -> pd.Series:
    """Tạo mặt nạ boolean cho một điều kiện lọc, hỗ trợ cả kiểu số, ngày và chuỗi."""
    if cond.column not in df.columns:
        raise ValueError(f"Cột điều kiện '{cond.column}' không tồn tại trong dữ liệu.")

    series = df[cond.column]
    is_null = series.isna() | (series.astype(str).str.strip() == "")

    if cond.operator == "is_empty":
        return is_null
    if cond.operator == "not_empty":
        return ~is_null

    raw_target = str(cond.value).strip()

    # Toán tử so sánh số học / ngày tháng
    if cond.operator in {"gt", "gte", "lt", "lte"}:
        num_series = pd.to_numeric(series, errors="coerce")
        try:
            num_target = float(raw_target.replace(",", ""))
            if cond.operator == "gt":
                return (num_series > num_target).fillna(False)
            if cond.operator == "gte":
                return (num_series >= num_target).fillna(False)
            if cond.operator == "lt":
                return (num_series < num_target).fillna(False)
            return (num_series <= num_target).fillna(False)
        except ValueError:
            # Thử chuyển sang so sánh ngày tháng
            dt_series = pd.to_datetime(series, errors="coerce", dayfirst=True)
            dt_target = pd.to_datetime(raw_target, errors="coerce", dayfirst=True)
            if pd.isna(dt_target):
                raise ValueError(
                    f"Giá trị '{raw_target}' không phải là số hoặc ngày hợp lệ cho phép so sánh '{FILTER_OPERATORS[cond.operator]}'."
                )
            if cond.operator == "gt":
                return (dt_series > dt_target).fillna(False)
            if cond.operator == "gte":
                return (dt_series >= dt_target).fillna(False)
            if cond.operator == "lt":
                return (dt_series < dt_target).fillna(False)
            return (dt_series <= dt_target).fillna(False)

    # So sánh bằng / khác hỗ trợ cả số lẫn chuỗi
    str_series = series.map(lambda v: "" if pd.isna(v) else _format_group_key(v, empty_label=""))
    if not cond.case_sensitive:
        s_cmp = str_series.str.lower()
        t_cmp = raw_target.lower()
    else:
        s_cmp = str_series
        t_cmp = raw_target

    if cond.operator == "equals":
        # Kiểm tra thêm khớp số (ví dụ "100" khớp 100.0)
        mask_str = (~is_null) & (s_cmp == t_cmp)
        try:
            num_target = float(raw_target.replace(",", ""))
            num_series = pd.to_numeric(series, errors="coerce")
            mask_num = (num_series == num_target).fillna(False)
            return mask_str | mask_num
        except ValueError:
            return mask_str

    if cond.operator == "not_equals":
        eq_cond = FilterCondition(
            column=cond.column,
            operator="equals",
            value=cond.value,
            case_sensitive=cond.case_sensitive,
        )
        return ~_build_condition_mask(df, eq_cond)

    if cond.operator == "contains":
        return (~is_null) & s_cmp.str.contains(t_cmp, regex=False, na=False)
    if cond.operator == "not_contains":
        return is_null | (~s_cmp.str.contains(t_cmp, regex=False, na=False))
    if cond.operator == "starts_with":
        return (~is_null) & s_cmp.str.startswith(t_cmp, na=False)
    if cond.operator == "ends_with":
        return (~is_null) & s_cmp.str.endswith(t_cmp, na=False)

    raise ValueError(f"Toán tử lọc không được hỗ trợ: {cond.operator}")


def _export_groups(
    groups_map: dict[str, pd.DataFrame],
    source_path: Path,
    sheet_name: str,
    header_row: int,
    output_dir: Path,
    output_mode: Literal["multiple_files", "multiple_sheets"],
    file_prefix: str,
    preserve_format: bool,
    warnings_out: list[str] | None = None,
    progress_callback: ProgressCallback | None = None,
) -> tuple[list[Path], list[SplitGroupSummary]]:
    """Xuất các nhóm dữ liệu đã tách thành nhiều file hoặc nhiều sheet.

    Khi preserve_format=True và file ở ngưỡng chuẩn, sao chép nguyên vẹn toàn bộ định dạng
    gốc (màu sắc, font, viền, căn lề, độ rộng cột, chiều cao hàng, tiêu đề gộp ô, theme)
    từ file nguồn bằng OpenPyXL. Với file quá lớn sẽ tự động dùng XlsxWriter nhanh nhẹ RAM.
    """
    total_rows = sum(len(sub_df) for sub_df in groups_map.values())
    use_full_style, style_warn = should_use_full_style_copy(
        source_path=source_path,
        total_data_rows=total_rows,
        preserve_format=preserve_format,
    )
    if style_warn and warnings_out is not None:
        warnings_out.append(style_warn)

    output_files: list[Path] = []
    summaries: list[SplitGroupSummary] = []

    if use_full_style:
        _notify(progress_callback, 0.35, "Đang nạp nguyên bản định dạng từ file nguồn...")
        wb_src = openpyxl.load_workbook(
            filename=str(source_path),
            data_only=True,
            read_only=False,
        )
        try:
            if output_mode == "multiple_sheets":
                _notify(
                    progress_callback,
                    0.65,
                    "Đang ghi các nhóm vào nhiều sheet giữ nguyên định dạng gốc...",
                )
                base_name = file_prefix.strip() or f"{source_path.stem}_TachSheet"
                out_file = ensure_unique_filepath(
                    directory=output_dir,
                    filename=base_name,
                    extension=".xlsx",
                    source_paths=[source_path],
                )
                sheet_specs = [
                    (
                        sheet_name,
                        group_name,
                        [int(idx) + header_row + 1 for idx in sub_df.index],
                        header_row,
                    )
                    for group_name, sub_df in groups_map.items()
                ]
                written_path, sheet_name_map = write_styled_multi_sheet_workbook(
                    wb_src=wb_src,
                    sheet_specs=sheet_specs,
                    output_path=out_file,
                    source_paths=[source_path],
                )
                output_files.append(written_path)
                for group_name, sub_df in groups_map.items():
                    actual_sheet = sheet_name_map[group_name]
                    summaries.append(
                        SplitGroupSummary(
                            group_name=group_name,
                            row_count=len(sub_df),
                            output_target=f"{written_path.name} → Sheet [{actual_sheet}]",
                        )
                    )
                _notify(progress_callback, 1.0, "Hoàn tất xuất file nhiều sheet giữ nguyên định dạng.")
                return output_files, summaries

            total = max(len(groups_map), 1)
            prefix_clean = (
                sanitize_filename(file_prefix, default="", max_len=40)
                if file_prefix.strip()
                else ""
            )
            for idx, (group_name, sub_df) in enumerate(groups_map.items(), start=1):
                pct = 0.40 + 0.58 * (idx / total)
                _notify(
                    progress_callback,
                    pct,
                    f"Đang xuất nhóm {idx}/{total} (giữ nguyên định dạng): {group_name} ({len(sub_df):,} dòng)...",
                )
                raw_filename = f"{prefix_clean}_{group_name}" if prefix_clean else group_name
                out_file = ensure_unique_filepath(
                    directory=output_dir,
                    filename=raw_filename,
                    extension=".xlsx",
                    source_paths=[source_path],
                )
                row_indices = [int(i) + header_row + 1 for i in sub_df.index]
                written_path, _ = write_styled_multi_sheet_workbook(
                    wb_src=wb_src,
                    sheet_specs=[(sheet_name, sheet_name, row_indices, header_row)],
                    output_path=out_file,
                    source_paths=[source_path],
                )
                output_files.append(written_path)
                summaries.append(
                    SplitGroupSummary(
                        group_name=group_name,
                        row_count=len(sub_df),
                        output_target=written_path.name,
                    )
                )
            _notify(progress_callback, 1.0, "Hoàn tất tách và xuất các file Excel giữ nguyên định dạng.")
            return output_files, summaries
        finally:
            wb_src.close()

    # Chế độ nhanh (XlsxWriter) cho file quá lớn hoặc khi người dùng tắt giữ định dạng
    format_profile = (
        extract_sheet_format_profile(source_path, sheet_name, header_row=header_row)
        if preserve_format
        else None
    )

    if output_mode == "multiple_sheets":
        _notify(progress_callback, 0.70, "Đang ghi các nhóm vào nhiều sheet trong 1 file Excel...")
        base_name = file_prefix.strip() or f"{source_path.stem}_TachSheet"
        out_file = ensure_unique_filepath(
            directory=output_dir,
            filename=base_name,
            extension=".xlsx",
            source_paths=[source_path],
        )
        written_path, sheet_name_map = write_multi_sheet_excel(
            sheets_map=groups_map,
            output_path=out_file,
            format_profile=format_profile,
            source_paths=[source_path],
        )
        output_files.append(written_path)
        for group_name, sub_df in groups_map.items():
            actual_sheet = sheet_name_map[group_name]
            summaries.append(
                SplitGroupSummary(
                    group_name=group_name,
                    row_count=len(sub_df),
                    output_target=f"{written_path.name} → Sheet [{actual_sheet}]",
                )
            )
        _notify(progress_callback, 1.0, "Hoàn tất xuất file nhiều sheet.")
        return output_files, summaries

    # Xuất thành nhiều file Excel riêng biệt (XlsxWriter)
    total = max(len(groups_map), 1)
    prefix_clean = sanitize_filename(file_prefix, default="", max_len=40) if file_prefix.strip() else ""

    for idx, (group_name, sub_df) in enumerate(groups_map.items(), start=1):
        pct = 0.40 + 0.58 * (idx / total)
        _notify(
            progress_callback,
            pct,
            f"Đang xuất nhóm {idx}/{total}: {group_name} ({len(sub_df):,} dòng)...",
        )
        raw_filename = f"{prefix_clean}_{group_name}" if prefix_clean else group_name
        out_file = ensure_unique_filepath(
            directory=output_dir,
            filename=raw_filename,
            extension=".xlsx",
            source_paths=[source_path],
        )
        written_path = write_dataframe_to_excel(
            df=sub_df,
            output_path=out_file,
            sheet_name=sheet_name,
            format_profile=format_profile,
            source_paths=[source_path],
        )
        output_files.append(written_path)
        summaries.append(
            SplitGroupSummary(
                group_name=group_name,
                row_count=len(sub_df),
                output_target=written_path.name,
            )
        )

    _notify(progress_callback, 1.0, "Hoàn tất tách và xuất các file Excel.")
    return output_files, summaries


def split_data(
    file_path: str | Path,
    sheet_name: str,
    mode: Literal["by_column", "by_row_count", "by_selected_values", "by_conditions"],
    output_dir: str | Path,
    output_mode: Literal["multiple_files", "multiple_sheets"] = "multiple_files",
    header_row: int = 1,
    column_name: str | None = None,
    rows_per_chunk: int = 1000,
    selected_values: list[str] | None = None,
    combine_selected_values: bool = False,
    conditions: list[FilterCondition] | None = None,
    condition_logic: Literal["AND", "OR"] = "AND",
    include_remaining: bool = False,
    file_prefix: str = "",
    preserve_format: bool = True,
    create_timestamp_folder: bool = True,
    progress_callback: ProgressCallback | None = None,
) -> SplitDataResult:
    """Thực thi Module 01: Tách dữ liệu Excel theo cấu hình người dùng chọn."""
    src_path = Path(file_path)
    result = SplitDataResult(success=False)

    try:
        _notify(progress_callback, 0.05, "Đang kiểm tra tính hợp lệ của file nguồn...")
        validation = validate_excel_file(src_path)
        if not validation.is_valid:
            result.error_message = " ".join(validation.errors)
            return result
        result.warnings.extend(validation.warnings)

        _notify(progress_callback, 0.15, f"Đang đọc dữ liệu sheet '{sheet_name}'...")
        df, engine_used = read_sheet_dataframe(src_path, sheet_name, header_row=header_row)
        result.engine_used = engine_used
        result.input_rows = len(df)

        if df.empty:
            result.error_message = f"Sheet '{sheet_name}' không có dòng dữ liệu nào để tách."
            return result

        _notify(progress_callback, 0.30, "Đang phân nhóm dữ liệu theo quy tắc đã chọn...")
        groups_map: dict[str, pd.DataFrame] = {}

        if mode == "by_column":
            if not column_name or column_name not in df.columns:
                result.error_message = "Vui lòng chọn một cột hợp lệ để tách dữ liệu."
                return result

            keys = df[column_name].map(lambda v: _format_group_key(v, empty_label="Trong"))
            for key_val in dict.fromkeys(keys.tolist()):
                groups_map[key_val] = df.loc[keys == key_val].copy()

        elif mode == "by_row_count":
            if rows_per_chunk < 1:
                result.error_message = "Số lượng dòng mỗi phần phải lớn hơn hoặc bằng 1."
                return result
            if rows_per_chunk > EXCEL_MAX_DATA_ROWS:
                result.error_message = (
                    f"Số lượng dòng mỗi phần ({rows_per_chunk:,}) vượt quá giới hạn dữ liệu của Excel "
                    f"({EXCEL_MAX_DATA_ROWS:,} dòng/sheet)."
                )
                return result

            total_chunks = math.ceil(len(df) / rows_per_chunk)
            pad = max(2, len(str(total_chunks)))
            for idx in range(total_chunks):
                start = idx * rows_per_chunk
                end = min(start + rows_per_chunk, len(df))
                group_label = f"Phan_{idx + 1:0{pad}d}"
                groups_map[group_label] = df.iloc[start:end].copy()

        elif mode == "by_selected_values":
            if not column_name or column_name not in df.columns:
                result.error_message = "Vui lòng chọn cột dữ liệu để lọc giá trị."
                return result
            if not selected_values:
                result.error_message = "Vui lòng chọn ít nhất 1 giá trị để tách."
                return result

            keys = df[column_name].map(lambda v: _format_group_key(v, empty_label="(Trống)"))
            selected_set = set(selected_values)

            if combine_selected_values:
                matched = df.loc[keys.isin(selected_set)].copy()
                if not matched.empty:
                    groups_map["GiaTri_DaChon"] = matched
            else:
                for val in selected_values:
                    sub_df = df.loc[keys == val].copy()
                    if not sub_df.empty:
                        clean_label = "Trong" if val == "(Trống)" else val
                        groups_map[clean_label] = sub_df

            if include_remaining:
                remaining_df = df.loc[~keys.isin(selected_set)].copy()
                if not remaining_df.empty:
                    groups_map["ConLai"] = remaining_df

        elif mode == "by_conditions":
            if not conditions:
                result.error_message = "Vui lòng thêm ít nhất 1 điều kiện lọc."
                return result

            masks = [_build_condition_mask(df, cond) for cond in conditions]
            combined_mask = masks[0]
            for m in masks[1:]:
                if condition_logic == "AND":
                    combined_mask = combined_mask & m
                else:
                    combined_mask = combined_mask | m

            matched_df = df.loc[combined_mask].copy()
            if not matched_df.empty:
                groups_map["Thoa_Dieu_Kien"] = matched_df
            else:
                result.warnings.append("Không có dòng dữ liệu nào thỏa mãn điều kiện lọc đã đặt.")

            if include_remaining:
                unmatched_df = df.loc[~combined_mask].copy()
                if not unmatched_df.empty:
                    groups_map["Khong_Thoa_Dieu_Kien"] = unmatched_df
        else:
            result.error_message = f"Chế độ tách không hợp lệ: {mode}"
            return result

        if not groups_map:
            result.error_message = "Không tạo được nhóm dữ liệu nào từ điều kiện đã chọn."
            return result

        # Kiểm tra giới hạn dòng Excel cho từng nhóm trước khi xuất
        for g_name, g_df in groups_map.items():
            ok_rows, err_msg = check_excel_row_limit(len(g_df), include_header=True)
            if not ok_rows:
                result.error_message = f"Nhóm '{g_name}': {err_msg}"
                return result

        target_dir = ensure_safe_output_dir(
            base_dir=output_dir,
            prefix=f"TachDuLieu_{src_path.stem}",
            create_subfolder=create_timestamp_folder,
        )

        output_files, summaries = _export_groups(
            groups_map=groups_map,
            source_path=src_path,
            sheet_name=sheet_name,
            header_row=header_row,
            output_dir=target_dir,
            output_mode=output_mode,
            file_prefix=file_prefix,
            preserve_format=preserve_format,
            warnings_out=result.warnings,
            progress_callback=progress_callback,
        )

        result.success = True
        result.output_dir = target_dir
        result.output_files = output_files
        result.groups = summaries
        result.total_output_rows = sum(item.row_count for item in summaries)

        logger.info(
            "Tách dữ liệu thành công: %s [%s] | mode=%s | vào=%d dòng | ra=%d dòng | %d nhóm",
            src_path.name,
            sheet_name,
            mode,
            result.input_rows,
            result.total_output_rows,
            len(summaries),
        )
        return result

    except Exception as exc:
        logger.exception("Lỗi trong Module 01 (Tách dữ liệu): %s", src_path)
        result.error_message = f"Đã xảy ra lỗi khi tách dữ liệu: {exc}"
        return result


# ==============================================================================
# TÁCH ĐỒNG BỘ NHIỀU SHEET (2+ SHEET CÙNG TRƯỜNG KHÓA -> NHIỀU FILE EXCEL RIÊNG)
# ==============================================================================


@dataclass
class MultiSheetFileSummary:
    """Thống kê một file Excel nhỏ sau khi tách đồng bộ nhiều sheet."""

    group_key: str
    output_file: Path
    sheet_row_counts: dict[str, int] = field(default_factory=dict)

    @property
    def total_rows(self) -> int:
        return sum(self.sheet_row_counts.values())


@dataclass
class MultiSheetSplitResult:
    """Kết quả tổng hợp cho tính năng tách đồng bộ nhiều sheet theo trường chung."""

    success: bool
    input_sheet_rows: dict[str, int] = field(default_factory=dict)
    output_sheet_rows: dict[str, int] = field(default_factory=dict)
    output_dir: Path | None = None
    output_files: list[Path] = field(default_factory=list)
    file_summaries: list[MultiSheetFileSummary] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    error_message: str = ""


def find_common_columns_across_sheets(
    file_path: str | Path,
    sheet_names: list[str],
    header_rows: dict[str, int] | None = None,
    default_header_row: int = 1,
) -> tuple[list[str], dict[str, list[str]]]:
    """Tìm các trường thông tin (tên cột) giống nhau xuất hiện ở tất cả các sheet được chọn.

    Chỉ đọc dòng tiêu đề ở chế độ read_only (không nạp dữ liệu vào RAM).
    Trả về (danh sách cột chung theo thứ tự sheet đầu tiên, map sheet -> danh sách cột).
    """
    sheet_headers: dict[str, list[str]] = {}
    for s_name in sheet_names:
        h_row = (header_rows or {}).get(s_name, default_header_row)
        sheet_headers[s_name] = read_sheet_headers(file_path, s_name, header_row=h_row)

    if not sheet_names:
        return [], sheet_headers

    first_cols = sheet_headers[sheet_names[0]]
    other_sets = [set(sheet_headers[s]) for s in sheet_names[1:]]
    common = [c for c in first_cols if all(c in s_set for s_set in other_sets)]
    return common, sheet_headers


def _build_composite_key_series(
    df: pd.DataFrame,
    split_columns: list[str],
    empty_label: str = "Trong",
    separator: str = " - ",
) -> pd.Series:
    """Tạo chuỗi khóa nhóm đồng nhất từ 1 hoặc nhiều cột dùng chung."""
    if len(split_columns) == 1:
        col = split_columns[0]
        return df[col].map(lambda v: _format_group_key(v, empty_label=empty_label))

    parts = [
        df[col].map(lambda v: _format_group_key(v, empty_label=empty_label))
        for col in split_columns
    ]
    combined = parts[0]
    for p in parts[1:]:
        combined = combined + separator + p
    return combined


def get_multi_sheet_unique_keys(
    file_path: str | Path,
    sheet_names: list[str],
    split_columns: list[str],
    header_rows: dict[str, int] | None = None,
    default_header_row: int = 1,
    max_unique: int = 5000,
) -> tuple[list[str], int]:
    """Lấy toàn bộ tập hợp giá trị khóa duy nhất xuất hiện trên các sheet đã chọn."""
    if not sheet_names or not split_columns:
        return [], 0

    ordered_keys: list[str] = []
    seen: set[str] = set()

    for s_name in sheet_names:
        h_row = (header_rows or {}).get(s_name, default_header_row)
        df, _ = read_sheet_dataframe(file_path, s_name, header_row=h_row)
        missing = [c for c in split_columns if c not in df.columns]
        if missing:
            raise ValueError(
                f"Sheet '{s_name}' không có cột chung: {', '.join(missing)}."
            )
        if df.empty:
            continue
        series = _build_composite_key_series(df, split_columns, empty_label="Trong")
        for val in dict.fromkeys(series.tolist()):
            if val not in seen:
                seen.add(val)
                ordered_keys.append(val)

    return ordered_keys[:max_unique], len(ordered_keys)


def _format_multi_sheet_filename(
    pattern: str,
    workbook_stem: str,
    group_key: str,
    prefix: str,
    index: int,
    total: int,
) -> str:
    """Sinh tên file đầu ra (chưa gồm .xlsx) cho từng nhóm khóa tách nhiều sheet."""
    from datetime import datetime

    pad = max(2, len(str(max(total, 1))))
    idx_str = f"{index:0{pad}d}"
    date_str = datetime.now().strftime("%Y%m%d")
    clean_prefix = prefix.strip()

    template = (pattern or "").strip()
    if not template:
        template = "{prefix}_{key}" if clean_prefix else "{key}"

    rendered = (
        template.replace("{workbook}", workbook_stem)
        .replace("{key}", group_key)
        .replace("{prefix}", clean_prefix)
        .replace("{index}", idx_str)
        .replace("{date}", date_str)
    )
    # Loại bỏ dấu gạch dưới thừa đầu/cuối nếu {prefix} trống
    rendered = rendered.strip(" _-")
    return sanitize_filename(rendered, default=f"Nhom_{idx_str}")


def split_multi_sheet_by_common_columns(
    file_path: str | Path,
    sheet_names: list[str],
    split_columns: list[str],
    output_dir: str | Path,
    header_rows: dict[str, int] | None = None,
    default_header_row: int = 1,
    selected_keys: list[str] | None = None,
    include_remaining: bool = False,
    keep_empty_sheets: bool = True,
    case_insensitive: bool = False,
    naming_pattern: str = "{key}",
    file_prefix: str = "",
    preserve_format: bool = True,
    create_timestamp_folder: bool = True,
    progress_callback: ProgressCallback | None = None,
) -> MultiSheetSplitResult:
    """Tách đồng bộ nhiều sheet (2+ sheet) trong 1 file Excel theo các trường thông tin giống nhau.

    Mỗi giá trị (hoặc tổ hợp giá trị) của các trường khóa chung sẽ được xuất thành
    1 file Excel riêng biệt chứa đầy đủ các sheet đã chọn tương ứng với khóa đó,
    bảo toàn tên sheet, tiêu đề, độ rộng cột và định dạng riêng của từng sheet.
    """
    src_path = Path(file_path)
    result = MultiSheetSplitResult(success=False)

    try:
        _notify(progress_callback, 0.05, "Đang kiểm tra file nguồn và danh sách sheet...")
        if len(sheet_names) < 2:
            result.error_message = "Vui lòng chọn ít nhất 2 sheet để tách đồng bộ."
            return result
        if not split_columns:
            result.error_message = "Vui lòng chọn ít nhất 1 cột chung giữa các sheet để tách."
            return result

        validation = validate_excel_file(src_path)
        if not validation.is_valid:
            result.error_message = " ".join(validation.errors)
            return result
        result.warnings.extend(validation.warnings)

        # 1. Đọc toàn bộ dữ liệu và profile định dạng cho từng sheet được chọn
        sheet_dfs: dict[str, pd.DataFrame] = {}
        sheet_key_series: dict[str, pd.Series] = {}
        sheet_profiles: dict[str, SheetFormatProfile] = {}

        # Ánh xạ từ khóa chuẩn hóa (có thể bỏ qua hoa/thường) -> nhãn hiển thị đẹp đầu tiên
        canonical_to_display: dict[str, str] = {}

        total_sheets = len(sheet_names)
        for s_idx, s_name in enumerate(sheet_names, start=1):
            _notify(
                progress_callback,
                0.08 + 0.27 * (s_idx / total_sheets),
                f"Đang đọc sheet {s_idx}/{total_sheets}: '{s_name}'...",
            )
            h_row = (header_rows or {}).get(s_name, default_header_row)
            df, _ = read_sheet_dataframe(src_path, s_name, header_row=h_row)

            missing_cols = [c for c in split_columns if c not in df.columns]
            if missing_cols:
                result.error_message = (
                    f"Sheet '{s_name}' thiếu cột khóa chung: {', '.join(missing_cols)}."
                )
                return result

            sheet_dfs[s_name] = df
            result.input_sheet_rows[s_name] = len(df)
            result.output_sheet_rows[s_name] = 0

            raw_keys = _build_composite_key_series(df, split_columns, empty_label="Trong")
            norm_keys = raw_keys.str.lower() if case_insensitive else raw_keys
            sheet_key_series[s_name] = norm_keys

            for disp_val, norm_val in zip(raw_keys.tolist(), norm_keys.tolist()):
                if norm_val not in canonical_to_display:
                    canonical_to_display[norm_val] = disp_val

        if not canonical_to_display:
            result.error_message = "Các sheet được chọn không có dòng dữ liệu nào để tách."
            return result

        # 2. Xác định danh sách khóa mục tiêu cần xuất
        if selected_keys:
            selected_norm_set: set[str] = set()
            target_keys: list[tuple[str, str]] = []  # (norm_key, display_label)
            for k in selected_keys:
                norm_k = k.lower() if case_insensitive else k
                if norm_k in canonical_to_display and norm_k not in selected_norm_set:
                    selected_norm_set.add(norm_k)
                    target_keys.append((norm_k, canonical_to_display[norm_k]))
            if not target_keys:
                result.error_message = "Không tìm thấy dòng dữ liệu nào khớp với danh sách giá trị đã chọn."
                return result
        else:
            selected_norm_set = set(canonical_to_display.keys())
            target_keys = list(canonical_to_display.items())

        # 3. Chuẩn bị các gói dữ liệu (mỗi gói -> 1 file Excel chứa đủ các sheet)
        export_bundles: list[tuple[str, dict[str, pd.DataFrame]]] = []

        for norm_k, display_k in target_keys:
            bundle_sheets: dict[str, pd.DataFrame] = {}
            has_any_row = False
            for s_name in sheet_names:
                df = sheet_dfs[s_name]
                mask = sheet_key_series[s_name] == norm_k
                sub_df = df.loc[mask].copy()
                if not sub_df.empty:
                    has_any_row = True
                if keep_empty_sheets or not sub_df.empty:
                    bundle_sheets[s_name] = sub_df
            if has_any_row and bundle_sheets:
                export_bundles.append((display_k, bundle_sheets))

        if selected_keys and include_remaining:
            rem_sheets: dict[str, pd.DataFrame] = {}
            has_rem_row = False
            for s_name in sheet_names:
                df = sheet_dfs[s_name]
                mask = ~sheet_key_series[s_name].isin(selected_norm_set)
                sub_df = df.loc[mask].copy()
                if not sub_df.empty:
                    has_rem_row = True
                if keep_empty_sheets or not sub_df.empty:
                    rem_sheets[s_name] = sub_df
            if has_rem_row and rem_sheets:
                export_bundles.append(("ConLai", rem_sheets))

        if not export_bundles:
            result.error_message = "Không tạo được file kết quả nào từ cấu hình đã chọn."
            return result

        # Kiểm tra giới hạn dòng Excel cho tất cả các sheet trước khi ghi file
        for group_label, bundle_sheets in export_bundles:
            for s_name, sub_df in bundle_sheets.items():
                ok_rows, err_msg = check_excel_row_limit(len(sub_df), include_header=True)
                if not ok_rows:
                    result.error_message = f"Nhóm '{group_label}' - Sheet '{s_name}': {err_msg}"
                    return result

        target_dir = ensure_safe_output_dir(
            base_dir=output_dir,
            prefix=f"TachNhieuSheet_{src_path.stem}",
            create_subfolder=create_timestamp_folder,
        )

        # 4. Xuất từng nhóm thành 1 file Excel riêng chứa đầy đủ các sheet tương ứng
        total_data_rows = sum(result.input_sheet_rows.values())
        use_full_style, style_warn = should_use_full_style_copy(
            source_path=src_path,
            total_data_rows=total_data_rows,
            preserve_format=preserve_format,
        )
        if style_warn:
            result.warnings.append(style_warn)

        total_bundles = len(export_bundles)
        wb_src = None
        try:
            if use_full_style:
                _notify(progress_callback, 0.38, "Đang nạp nguyên bản định dạng các sheet từ file nguồn...")
                wb_src = openpyxl.load_workbook(
                    filename=str(src_path),
                    data_only=True,
                    read_only=False,
                )

            for idx, (group_label, bundle_sheets) in enumerate(export_bundles, start=1):
                _notify(
                    progress_callback,
                    0.40 + 0.58 * (idx / total_bundles),
                    f"Đang xuất file {idx}/{total_bundles}"
                    f"{' (giữ nguyên định dạng)' if use_full_style else ''}: {group_label}...",
                )
                raw_fname = _format_multi_sheet_filename(
                    pattern=naming_pattern,
                    workbook_stem=src_path.stem,
                    group_key=group_label,
                    prefix=file_prefix,
                    index=idx,
                    total=total_bundles,
                )
                out_file = ensure_unique_filepath(
                    directory=target_dir,
                    filename=raw_fname,
                    extension=".xlsx",
                    source_paths=[src_path],
                )

                if use_full_style and wb_src is not None:
                    sheet_specs = [
                        (
                            s_name,
                            s_name,
                            [
                                int(i) + (header_rows or {}).get(s_name, default_header_row) + 1
                                for i in sub_df.index
                            ],
                            (header_rows or {}).get(s_name, default_header_row),
                        )
                        for s_name, sub_df in bundle_sheets.items()
                    ]
                    written_path, _ = write_styled_multi_sheet_workbook(
                        wb_src=wb_src,
                        sheet_specs=sheet_specs,
                        output_path=out_file,
                        source_paths=[src_path],
                    )
                else:
                    if preserve_format and not sheet_profiles:
                        for s_name in sheet_names:
                            h_row = (header_rows or {}).get(s_name, default_header_row)
                            sheet_profiles[s_name] = extract_sheet_format_profile(
                                src_path, s_name, header_row=h_row
                            )
                    written_path, _ = write_multi_sheet_excel(
                        sheets_map=bundle_sheets,
                        output_path=out_file,
                        sheet_profiles=sheet_profiles if preserve_format else None,
                        source_paths=[src_path],
                    )

                row_counts = {s_name: len(sub_df) for s_name, sub_df in bundle_sheets.items()}
                for s_name, cnt in row_counts.items():
                    result.output_sheet_rows[s_name] = result.output_sheet_rows.get(s_name, 0) + cnt

                result.output_files.append(written_path)
                result.file_summaries.append(
                    MultiSheetFileSummary(
                        group_key=group_label,
                        output_file=written_path,
                        sheet_row_counts=row_counts,
                    )
                )
        finally:
            if wb_src is not None:
                wb_src.close()

        result.success = True
        result.output_dir = target_dir
        _notify(progress_callback, 1.0, "Hoàn tất tách đồng bộ nhiều sheet.")
        logger.info(
            "Tách đồng bộ nhiều sheet thành công: %s | sheets=%s | cols=%s | tạo %d file",
            src_path.name,
            sheet_names,
            split_columns,
            len(result.output_files),
        )
        return result

    except Exception as exc:
        logger.exception("Lỗi trong Module 01 (Tách đồng bộ nhiều sheet): %s", src_path)
        result.error_message = f"Đã xảy ra lỗi khi tách đồng bộ nhiều sheet: {exc}"
        return result
