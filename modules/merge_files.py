"""MODULE 03: GỘP FILE EXCEL.

Hỗ trợ:
- Gộp nhiều file Excel hoặc toàn bộ file trong thư mục.
- Gộp các sheet cùng tên (mỗi tên sheet được gộp thành 1 sheet trong file tổng hợp).
- Gộp các file có cùng cấu trúc cột (vào 1 sheet tổng hợp duy nhất).
- Tùy chọn thêm cột nguồn dữ liệu (Nguon_File, Nguon_Sheet).
- Kiểm tra cấu trúc cột, phát hiện file lỗi hoặc thiếu cột trước khi gộp.
- Kiểm tra giới hạn 1.048.576 dòng/sheet của Excel.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Literal

import pandas as pd

from core.excel_io import (
    extract_sheet_format_profile,
    read_sheet_dataframe,
    write_multi_sheet_excel,
)
from core.file_utils import ensure_safe_output_dir, ensure_unique_filepath
from core.logger import get_logger
from core.validators import check_excel_row_limit, inspect_workbook

logger = get_logger("merge_files")

ProgressCallback = Callable[[float, str], None]


@dataclass
class FileMergeCheck:
    """Kết quả kiểm tra từng file/sheet trước khi gộp."""

    file_path: Path
    file_name: str
    status: Literal["Hợp lệ", "Thiếu cột", "Khác cấu trúc", "Thiếu sheet", "File lỗi"]
    sheet_name: str = ""
    estimated_rows: int = 0
    columns: list[str] = field(default_factory=list)
    missing_columns: list[str] = field(default_factory=list)
    extra_columns: list[str] = field(default_factory=list)
    error_detail: str = ""


@dataclass
class MergeInspectionSummary:
    """Tổng hợp kết quả kiểm tra cấu trúc cột của tất cả file trước khi gộp."""

    reference_columns: list[str] = field(default_factory=list)
    available_sheets: list[str] = field(default_factory=list)
    common_sheets: list[str] = field(default_factory=list)
    file_checks: list[FileMergeCheck] = field(default_factory=list)
    total_estimated_rows: int = 0
    valid_count: int = 0
    error_count: int = 0
    schema_mismatch_count: int = 0
    warnings: list[str] = field(default_factory=list)


@dataclass
class MergedFileLog:
    """Thống kê từng file đã được xử lý trong lần gộp."""

    file_name: str
    sheet_name: str
    rows_added: int
    status: str
    note: str = ""


@dataclass
class MergeFilesResult:
    """Kết quả tổng hợp của Module 03: Gộp file Excel."""

    success: bool
    output_file: Path | None = None
    output_dir: Path | None = None
    total_input_files: int = 0
    merged_files_count: int = 0
    skipped_files_count: int = 0
    total_rows_merged: int = 0
    sheet_row_counts: dict[str, int] = field(default_factory=dict)
    file_logs: list[MergedFileLog] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    error_message: str = ""


def scan_files_sheets(
    file_paths: list[str | Path],
    header_row: int = 1,
) -> tuple[list[str], list[str], dict[Path, list[str]], list[FileMergeCheck]]:
    """Quét nhanh danh sách sheet của tất cả các file (read_only=True, không nạp dữ liệu)."""
    all_sheets_ordered: list[str] = []
    seen_sheets: set[str] = set()
    common_sheets: set[str] | None = None
    file_sheet_map: dict[Path, list[str]] = {}
    bad_files: list[FileMergeCheck] = []

    for raw_p in file_paths:
        p = Path(raw_p)
        insp = inspect_workbook(p, header_row=header_row)
        if not insp.validation.is_valid:
            bad_files.append(
                FileMergeCheck(
                    file_path=p,
                    file_name=p.name,
                    status="File lỗi",
                    error_detail=" ".join(insp.validation.errors),
                )
            )
            continue

        names = insp.sheet_names
        file_sheet_map[p] = names
        for s in names:
            if s not in seen_sheets:
                seen_sheets.add(s)
                all_sheets_ordered.append(s)

        if common_sheets is None:
            common_sheets = set(names)
        else:
            common_sheets &= set(names)

    common_ordered = [s for s in all_sheets_ordered if common_sheets and s in common_sheets]
    return all_sheets_ordered, common_ordered, file_sheet_map, bad_files


def inspect_files_for_merge(
    file_paths: list[str | Path],
    target_sheet_name: str | None = None,
    header_row: int = 1,
    reference_columns: list[str] | None = None,
) -> MergeInspectionSummary:
    """Kiểm tra trước cấu trúc cột, file lỗi, file thiếu cột cho toàn bộ danh sách file."""
    summary = MergeInspectionSummary()
    all_sheets, common_sheets, _, _ = scan_files_sheets(file_paths, header_row=header_row)
    summary.available_sheets = all_sheets
    summary.common_sheets = common_sheets

    ref_cols: list[str] | None = list(reference_columns) if reference_columns else None

    for raw_p in file_paths:
        p = Path(raw_p)
        insp = inspect_workbook(p, header_row=header_row)
        if not insp.validation.is_valid:
            summary.file_checks.append(
                FileMergeCheck(
                    file_path=p,
                    file_name=p.name,
                    status="File lỗi",
                    error_detail=" ".join(insp.validation.errors),
                )
            )
            summary.error_count += 1
            continue

        if not insp.sheets:
            summary.file_checks.append(
                FileMergeCheck(
                    file_path=p,
                    file_name=p.name,
                    status="File lỗi",
                    error_detail="File Excel không có sheet nào.",
                )
            )
            summary.error_count += 1
            continue

        # Xác định sheet mục tiêu cho file này
        if target_sheet_name:
            matched = next((s for s in insp.sheets if s.name == target_sheet_name), None)
            if matched is None:
                summary.file_checks.append(
                    FileMergeCheck(
                        file_path=p,
                        file_name=p.name,
                        status="Thiếu sheet",
                        sheet_name=target_sheet_name,
                        error_detail=f"Không tìm thấy sheet '{target_sheet_name}'. Các sheet hiện có: {', '.join(insp.sheet_names)}",
                    )
                )
                summary.error_count += 1
                continue
            sheet_meta = matched
        else:
            sheet_meta = insp.sheets[0]

        cols = list(sheet_meta.headers)
        est_data_rows = max(sheet_meta.estimated_rows - header_row, 0)

        if ref_cols is None and cols:
            ref_cols = list(cols)
            summary.reference_columns = list(ref_cols)

        missing = [c for c in (ref_cols or []) if c not in cols]
        extra = [c for c in cols if c not in (ref_cols or [])]

        if not cols:
            status: Literal["Hợp lệ", "Thiếu cột", "Khác cấu trúc", "Thiếu sheet", "File lỗi"] = "File lỗi"
            err = "Sheet không có dòng tiêu đề cột hợp lệ."
            summary.error_count += 1
        elif missing:
            status = "Thiếu cột"
            err = f"Thiếu {len(missing)} cột: {', '.join(missing)}"
            summary.schema_mismatch_count += 1
        elif extra:
            status = "Khác cấu trúc"
            err = f"Có thêm {len(extra)} cột khác chuẩn: {', '.join(extra)}"
            summary.schema_mismatch_count += 1
        else:
            status = "Hợp lệ"
            err = ""
            summary.valid_count += 1

        summary.total_estimated_rows += est_data_rows
        summary.file_checks.append(
            FileMergeCheck(
                file_path=p,
                file_name=p.name,
                status=status,
                sheet_name=sheet_meta.name,
                estimated_rows=est_data_rows,
                columns=cols,
                missing_columns=missing,
                extra_columns=extra,
                error_detail=err,
            )
        )

    if summary.reference_columns == [] and ref_cols:
        summary.reference_columns = ref_cols

    ok_limit, limit_msg = check_excel_row_limit(summary.total_estimated_rows, include_header=True)
    if not ok_limit:
        summary.warnings.append(limit_msg)

    return summary


def _align_dataframe_columns(
    df: pd.DataFrame,
    ref_columns: list[str],
    schema_policy: Literal["strict", "union", "reference_only"],
) -> tuple[pd.DataFrame | None, str]:
    """Căn chỉnh cột của DataFrame theo chính sách schema đã chọn."""
    current_cols = list(df.columns)
    missing = [c for c in ref_columns if c not in current_cols]
    extra = [c for c in current_cols if c not in ref_columns]

    if schema_policy == "strict":
        if missing or extra:
            details = []
            if missing:
                details.append(f"thiếu cột [{', '.join(missing)}]")
            if extra:
                details.append(f"thừa cột [{', '.join(extra)}]")
            return None, "Bỏ qua do khác cấu trúc cột: " + "; ".join(details)
        return df[ref_columns].copy(), ""

    if schema_policy == "reference_only":
        aligned = df.reindex(columns=ref_columns)
        note = f"Thiếu cột [{', '.join(missing)}] đã điền trống." if missing else ""
        return aligned, note

    # policy == "union": giữ toàn bộ cột (ưu tiên thứ tự cột chuẩn trước)
    note_parts = []
    if missing:
        note_parts.append(f"thiếu cột [{', '.join(missing)}]")
    if extra:
        note_parts.append(f"bổ sung cột [{', '.join(extra)}]")
    return df.copy(), ("; ".join(note_parts) if note_parts else "")


def merge_excel_files(
    file_paths: list[str | Path],
    output_dir: str | Path,
    merge_mode: Literal["same_sheet_name", "same_column_structure"] = "same_column_structure",
    selected_sheets: list[str] | None = None,
    output_filename: str = "TongHop_DuLieu",
    header_row: int = 1,
    add_source_column: bool = True,
    source_file_col_name: str = "Nguon_File",
    add_source_sheet_column: bool = False,
    source_sheet_col_name: str = "Nguon_Sheet",
    schema_policy: Literal["strict", "union", "reference_only"] = "union",
    skip_error_files: bool = True,
    create_timestamp_folder: bool = True,
    progress_callback: ProgressCallback | None = None,
) -> MergeFilesResult:
    """Thực thi Module 03: Gộp nhiều file Excel thành 1 file tổng hợp."""
    paths = [Path(p) for p in file_paths]
    result = MergeFilesResult(success=False, total_input_files=len(paths))

    def notify(pct: float, msg: str) -> None:
        if progress_callback:
            progress_callback(min(max(pct, 0.0), 1.0), msg)

    if not paths:
        result.error_message = "Vui lòng chọn ít nhất 1 file Excel để gộp."
        return result

    try:
        notify(0.05, "Đang kiểm tra cấu trúc các file đầu vào...")

        # Xác định danh sách nhóm sheet cần gộp
        sheets_to_merge: list[str | None]
        if merge_mode == "same_sheet_name":
            if not selected_sheets:
                _, common_sheets, _, _ = scan_files_sheets(paths, header_row=header_row)
                if not common_sheets:
                    result.error_message = (
                        "Không tìm thấy sheet cùng tên chung giữa các file. "
                        "Vui lòng chọn cụ thể tên sheet cần gộp hoặc chuyển sang chế độ gộp theo cấu trúc cột."
                    )
                    return result
                sheets_to_merge = list(common_sheets)
            else:
                sheets_to_merge = list(selected_sheets)
        else:
            # Gộp các file có cùng cấu trúc cột (mỗi file chọn 1 sheet cụ thể hoặc sheet đầu tiên)
            target_sheet = selected_sheets[0] if selected_sheets else None
            sheets_to_merge = [target_sheet]

        final_sheets_map: dict[str, pd.DataFrame] = {}
        final_profiles = {}
        merged_file_set: set[Path] = set()
        skipped_file_set: set[Path] = set()

        total_tasks = max(len(sheets_to_merge) * len(paths), 1)
        done_tasks = 0

        for sheet_target in sheets_to_merge:
            group_label = sheet_target or "DuLieu_TongHop"
            dfs_for_sheet: list[pd.DataFrame] = []
            ref_columns: list[str] | None = None
            union_columns: list[str] = []
            sample_profile = None

            for src_path in paths:
                done_tasks += 1
                notify(
                    0.10 + 0.70 * (done_tasks / total_tasks),
                    f"Đang xử lý '{src_path.name}' ({group_label})...",
                )

                insp = inspect_workbook(src_path, header_row=header_row)
                if not insp.validation.is_valid:
                    err_msg = " ".join(insp.validation.errors)
                    result.file_logs.append(
                        MergedFileLog(
                            file_name=src_path.name,
                            sheet_name=sheet_target or "-",
                            rows_added=0,
                            status="Lỗi file",
                            note=err_msg,
                        )
                    )
                    skipped_file_set.add(src_path)
                    if not skip_error_files:
                        result.error_message = f"Dừng do file lỗi '{src_path.name}': {err_msg}"
                        return result
                    continue

                if not insp.sheets:
                    msg = "File không có sheet nào."
                    result.file_logs.append(
                        MergedFileLog(src_path.name, "-", 0, "Bỏ qua", msg)
                    )
                    skipped_file_set.add(src_path)
                    continue

                actual_sheet = sheet_target or insp.sheets[0].name
                if actual_sheet not in insp.sheet_names:
                    msg = f"Không có sheet '{actual_sheet}'"
                    result.file_logs.append(
                        MergedFileLog(src_path.name, actual_sheet, 0, "Thiếu sheet", msg)
                    )
                    skipped_file_set.add(src_path)
                    continue

                try:
                    df, _ = read_sheet_dataframe(src_path, actual_sheet, header_row=header_row)
                except Exception as exc:
                    result.file_logs.append(
                        MergedFileLog(src_path.name, actual_sheet, 0, "Lỗi đọc", str(exc))
                    )
                    skipped_file_set.add(src_path)
                    if not skip_error_files:
                        result.error_message = f"Lỗi đọc '{src_path.name}' [{actual_sheet}]: {exc}"
                        return result
                    continue

                if df.empty and len(df.columns) == 0:
                    result.file_logs.append(
                        MergedFileLog(src_path.name, actual_sheet, 0, "Bỏ qua", "Sheet trống")
                    )
                    continue

                if ref_columns is None:
                    ref_columns = list(df.columns)
                    union_columns = list(df.columns)
                    sample_profile = extract_sheet_format_profile(
                        src_path, actual_sheet, header_row=header_row
                    )
                else:
                    for col in df.columns:
                        if col not in union_columns:
                            union_columns.append(col)

                aligned_df, note = _align_dataframe_columns(df, ref_columns, schema_policy)
                if aligned_df is None:
                    result.file_logs.append(
                        MergedFileLog(src_path.name, actual_sheet, 0, "Bỏ qua (sai cột)", note)
                    )
                    skipped_file_set.add(src_path)
                    if not skip_error_files:
                        result.error_message = f"File '{src_path.name}': {note}"
                        return result
                    continue

                if add_source_column:
                    aligned_df[source_file_col_name] = src_path.name
                if add_source_sheet_column:
                    aligned_df[source_sheet_col_name] = actual_sheet

                dfs_for_sheet.append(aligned_df)
                merged_file_set.add(src_path)
                result.file_logs.append(
                    MergedFileLog(
                        file_name=src_path.name,
                        sheet_name=actual_sheet,
                        rows_added=len(aligned_df),
                        status="Đã gộp",
                        note=note,
                    )
                )

            if not dfs_for_sheet:
                result.warnings.append(f"Không có dữ liệu hợp lệ nào cho sheet '{group_label}'.")
                continue

            combined_df = pd.concat(dfs_for_sheet, ignore_index=True, sort=False)

            # Giữ thứ tự cột gọn gàng: cột dữ liệu trước, cột nguồn ở cuối
            if schema_policy == "union":
                ordered_cols = [c for c in union_columns if c in combined_df.columns]
            else:
                ordered_cols = [c for c in (ref_columns or []) if c in combined_df.columns]

            if add_source_column and source_file_col_name in combined_df.columns:
                if source_file_col_name not in ordered_cols:
                    ordered_cols.append(source_file_col_name)
            if add_source_sheet_column and source_sheet_col_name in combined_df.columns:
                if source_sheet_col_name not in ordered_cols:
                    ordered_cols.append(source_sheet_col_name)
            combined_df = combined_df[ordered_cols]

            ok_rows, limit_err = check_excel_row_limit(len(combined_df), include_header=True)
            if not ok_rows:
                result.error_message = f"Sheet gộp '{group_label}': {limit_err}"
                return result

            final_sheets_map[group_label] = combined_df
            if sample_profile is not None:
                final_profiles[group_label] = sample_profile
            result.sheet_row_counts[group_label] = len(combined_df)

        if not final_sheets_map:
            result.error_message = "Không có dữ liệu hợp lệ nào để tạo file Excel tổng hợp."
            return result

        notify(0.85, "Đang xuất file Excel tổng hợp...")
        target_dir = ensure_safe_output_dir(
            base_dir=output_dir,
            prefix="GopFile",
            create_subfolder=create_timestamp_folder,
        )
        out_path = ensure_unique_filepath(
            directory=target_dir,
            filename=output_filename.strip() or "TongHop_DuLieu",
            extension=".xlsx",
            source_paths=paths,
        )

        written_path, _ = write_multi_sheet_excel(
            sheets_map=final_sheets_map,
            output_path=out_path,
            sheet_profiles=final_profiles,
            source_paths=paths,
        )

        result.success = True
        result.output_file = written_path
        result.output_dir = target_dir
        result.merged_files_count = len(merged_file_set)
        result.skipped_files_count = len(skipped_file_set - merged_file_set)
        result.total_rows_merged = sum(result.sheet_row_counts.values())

        notify(1.0, "Hoàn tất gộp file Excel.")
        logger.info(
            "Gộp file thành công: %d/%d file | %d dòng -> %s",
            result.merged_files_count,
            result.total_input_files,
            result.total_rows_merged,
            written_path,
        )
        return result

    except Exception as exc:
        logger.exception("Lỗi trong Module 03 (Gộp file Excel)")
        result.error_message = f"Đã xảy ra lỗi khi gộp file: {exc}"
        return result
