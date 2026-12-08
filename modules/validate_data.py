"""MODULE 04: KIỂM TRA DỮ LIỆU EXCEL.

Hỗ trợ:
- Đếm số dòng dữ liệu, số cột.
- Kiểm tra trùng lặp (toàn bộ dòng hoặc theo các cột khóa chọn lọc).
- Kiểm tra dòng trống hoàn toàn và thống kê ô trống theo từng cột.
- Kiểm tra thiếu cột so với danh sách cột chuẩn hoặc file/sheet mẫu.
- Đối chiếu số lượng dữ liệu đầu vào và đầu ra (1 hoặc nhiều file/sheet).
- Xuất báo cáo kiểm tra chi tiết ra file Excel nhiều sheet.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

import pandas as pd

from core.excel_io import (
    count_sheet_data_rows,
    read_sheet_dataframe,
    read_sheet_headers,
    write_multi_sheet_excel,
)
from core.file_utils import ensure_safe_output_dir, ensure_unique_filepath
from core.logger import get_logger
from core.validators import inspect_workbook, validate_excel_file

logger = get_logger("validate_data")

ProgressCallback = Callable[[float, str], None]


@dataclass
class ColumnQualityStat:
    """Thống kê chất lượng dữ liệu của một cột."""

    column_name: str
    non_empty_count: int
    empty_count: int
    empty_rate_pct: float
    unique_count: int


@dataclass
class ReconciliationItem:
    """Một dòng chi tiết trong bảng đối chiếu đầu vào / đầu ra."""

    role: str  # "Đầu vào" hoặc "Đầu ra"
    file_name: str
    sheet_name: str
    row_count: int
    col_count: int
    missing_cols_vs_input: list[str] = field(default_factory=list)
    status: str = "Hợp lệ"


@dataclass
class ReconciliationResult:
    """Kết quả đối chiếu số lượng dữ liệu đầu vào và đầu ra."""

    input_total_rows: int = 0
    output_total_rows: int = 0
    difference: int = 0
    is_matched: bool = False
    items: list[ReconciliationItem] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)


@dataclass
class DataValidationReport:
    """Báo cáo kiểm tra dữ liệu toàn diện của Module 04."""

    success: bool
    file_path: Path | None = None
    sheet_name: str = ""
    header_row: int = 1
    total_rows: int = 0
    non_empty_rows: int = 0
    empty_row_count: int = 0
    empty_row_excel_indices: list[int] = field(default_factory=list)
    total_cols: int = 0
    columns: list[str] = field(default_factory=list)

    # Kiểm tra trùng lặp
    duplicate_key_columns: list[str] = field(default_factory=list)
    duplicate_row_count: int = 0
    duplicate_group_count: int = 0
    duplicate_rows_df: pd.DataFrame = field(default_factory=pd.DataFrame)

    # Kiểm tra thiếu cột
    expected_columns: list[str] = field(default_factory=list)
    missing_columns: list[str] = field(default_factory=list)
    extra_columns: list[str] = field(default_factory=list)

    # Thống kê từng cột
    column_stats: list[ColumnQualityStat] = field(default_factory=list)

    # Đối chiếu đầu vào - đầu ra (nếu có)
    reconciliation: ReconciliationResult | None = None

    warnings: list[str] = field(default_factory=list)
    error_message: str = ""


def _is_cell_empty(val: object) -> bool:
    if val is None:
        return True
    try:
        if pd.isna(val):
            return True
    except (TypeError, ValueError):
        pass
    return str(val).strip() == ""


def analyze_sheet_data(
    file_path: str | Path,
    sheet_name: str,
    header_row: int = 1,
    duplicate_key_columns: list[str] | None = None,
    expected_columns: list[str] | None = None,
    progress_callback: ProgressCallback | None = None,
) -> DataValidationReport:
    """Thực hiện kiểm tra dữ liệu toàn diện trên một sheet Excel."""
    src_path = Path(file_path)
    report = DataValidationReport(
        success=False,
        file_path=src_path,
        sheet_name=sheet_name,
        header_row=header_row,
    )

    def notify(pct: float, msg: str) -> None:
        if progress_callback:
            progress_callback(min(max(pct, 0.0), 1.0), msg)

    try:
        notify(0.10, "Đang kiểm tra file nguồn...")
        validation = validate_excel_file(src_path)
        if not validation.is_valid:
            report.error_message = " ".join(validation.errors)
            return report
        report.warnings.extend(validation.warnings)

        notify(0.25, f"Đang đọc dữ liệu sheet '{sheet_name}'...")
        df, _ = read_sheet_dataframe(src_path, sheet_name, header_row=header_row)

        report.total_rows = len(df)
        report.total_cols = len(df.columns)
        report.columns = list(df.columns)

        # 1. Kiểm tra thiếu cột
        notify(0.40, "Đang kiểm tra thiếu cột theo danh sách chuẩn...")
        if expected_columns:
            cleaned_expected = [c.strip() for c in expected_columns if c and c.strip()]
            report.expected_columns = cleaned_expected
            report.missing_columns = [c for c in cleaned_expected if c not in report.columns]
            report.extra_columns = [c for c in report.columns if c not in cleaned_expected]

        if df.empty:
            report.success = True
            report.warnings.append("Sheet không có dòng dữ liệu nào để phân tích chi tiết.")
            notify(1.0, "Hoàn tất kiểm tra.")
            return report

        # 2. Kiểm tra dòng trống hoàn toàn
        notify(0.55, "Đang kiểm tra dòng trống và thống kê ô trống...")
        empty_matrix = pd.DataFrame(index=df.index)
        for col in df.columns:
            s = df[col]
            is_na = s.isna()
            is_blank_str = s.astype(str).str.strip() == ""
            empty_matrix[col] = is_na | is_blank_str

        is_row_empty = empty_matrix.all(axis=1)
        empty_indices = [
            int(idx) + header_row + 1 for idx in df.index[is_row_empty].tolist()
        ]
        report.empty_row_excel_indices = empty_indices
        report.empty_row_count = len(empty_indices)
        report.non_empty_rows = report.total_rows - report.empty_row_count

        # Thống kê chất lượng từng cột
        for col in df.columns:
            empty_cnt = int(empty_matrix[col].sum())
            non_empty_cnt = report.total_rows - empty_cnt
            rate = round((empty_cnt / report.total_rows) * 100, 2) if report.total_rows else 0.0
            unique_cnt = int(df.loc[~empty_matrix[col], col].nunique(dropna=True))
            report.column_stats.append(
                ColumnQualityStat(
                    column_name=str(col),
                    non_empty_count=non_empty_cnt,
                    empty_count=empty_cnt,
                    empty_rate_pct=rate,
                    unique_count=unique_cnt,
                )
            )

        # 3. Kiểm tra trùng lặp (bỏ qua dòng trống hoàn toàn để không báo nhầm dòng trống là trùng lặp)
        notify(0.75, "Đang kiểm tra dữ liệu trùng lặp...")
        valid_keys = [c for c in (duplicate_key_columns or []) if c in df.columns]
        check_cols = valid_keys if valid_keys else list(df.columns)
        report.duplicate_key_columns = check_cols

        non_empty_df = df.loc[~is_row_empty].copy()
        if not non_empty_df.empty and check_cols:
            # Chuẩn hóa nhẹ chuỗi để so sánh ổn định trên mọi kiểu dữ liệu
            cmp_df = pd.DataFrame(index=non_empty_df.index)
            for col in check_cols:
                cmp_df[col] = non_empty_df[col].map(
                    lambda v: "" if _is_cell_empty(v) else str(v).strip()
                )

            dup_mask_all = cmp_df.duplicated(keep=False)
            dup_mask_extra = cmp_df.duplicated(keep="first")

            if dup_mask_all.any():
                dup_rows = non_empty_df.loc[dup_mask_all].copy()
                dup_rows.insert(0, "Dong_Excel", [int(i) + header_row + 1 for i in dup_rows.index])
                report.duplicate_rows_df = dup_rows.reset_index(drop=True)
                report.duplicate_row_count = int(dup_mask_all.sum())
                # Số nhóm giá trị bị lặp lại = số dòng xuất hiện > 1 lần - số dòng dư
                report.duplicate_group_count = int(dup_mask_all.sum() - dup_mask_extra.sum())

        report.success = True
        notify(1.0, "Hoàn tất kiểm tra chất lượng dữ liệu.")
        logger.info(
            "Kiểm tra dữ liệu thành công: %s [%s] | tổng=%d | trống=%d | trùng=%d | thiếu_cột=%d",
            src_path.name,
            sheet_name,
            report.total_rows,
            report.empty_row_count,
            report.duplicate_row_count,
            len(report.missing_columns),
        )
        return report

    except Exception as exc:
        logger.exception("Lỗi trong Module 04 (Kiểm tra dữ liệu): %s", src_path)
        report.error_message = f"Đã xảy ra lỗi khi kiểm tra dữ liệu: {exc}"
        return report


def reconcile_input_output(
    input_files: list[str | Path],
    output_files: list[str | Path],
    input_sheet_name: str | None = None,
    output_sheet_name: str | None = None,
    header_row: int = 1,
    skip_empty_rows: bool = False,
) -> ReconciliationResult:
    """Đối chiếu tổng số dòng và cấu trúc cột giữa dữ liệu đầu vào và đầu ra."""
    rec = ReconciliationResult()
    reference_headers: list[str] = []

    # Đếm toàn bộ đầu vào (chế độ streaming nhẹ RAM)
    for raw_p in input_files:
        p = Path(raw_p)
        insp = inspect_workbook(p, header_row=header_row)
        if not insp.validation.is_valid:
            rec.items.append(
                ReconciliationItem(
                    role="Đầu vào",
                    file_name=p.name,
                    sheet_name="-",
                    row_count=0,
                    col_count=0,
                    status=f"Lỗi: {' '.join(insp.validation.errors)}",
                )
            )
            continue

        sheets = (
            [input_sheet_name]
            if input_sheet_name and input_sheet_name in insp.sheet_names
            else insp.sheet_names
        )
        for s_name in sheets:
            rows = count_sheet_data_rows(
                p, s_name, header_row=header_row, skip_empty_rows=skip_empty_rows
            )
            headers = read_sheet_headers(p, s_name, header_row=header_row)
            if not reference_headers and headers:
                reference_headers = headers
            rec.input_total_rows += rows
            rec.items.append(
                ReconciliationItem(
                    role="Đầu vào",
                    file_name=p.name,
                    sheet_name=s_name,
                    row_count=rows,
                    col_count=len(headers),
                    status="Hợp lệ",
                )
            )

    # Đếm toàn bộ đầu ra
    for raw_p in output_files:
        p = Path(raw_p)
        insp = inspect_workbook(p, header_row=header_row)
        if not insp.validation.is_valid:
            rec.items.append(
                ReconciliationItem(
                    role="Đầu ra",
                    file_name=p.name,
                    sheet_name="-",
                    row_count=0,
                    col_count=0,
                    status=f"Lỗi: {' '.join(insp.validation.errors)}",
                )
            )
            continue

        sheets = (
            [output_sheet_name]
            if output_sheet_name and output_sheet_name in insp.sheet_names
            else insp.sheet_names
        )
        for s_name in sheets:
            rows = count_sheet_data_rows(
                p, s_name, header_row=header_row, skip_empty_rows=skip_empty_rows
            )
            headers = read_sheet_headers(p, s_name, header_row=header_row)
            missing_vs_in = [c for c in reference_headers if c not in headers]
            status_text = (
                "Hợp lệ"
                if not missing_vs_in
                else f"Thiếu {len(missing_vs_in)} cột so với đầu vào"
            )
            rec.output_total_rows += rows
            rec.items.append(
                ReconciliationItem(
                    role="Đầu ra",
                    file_name=p.name,
                    sheet_name=s_name,
                    row_count=rows,
                    col_count=len(headers),
                    missing_cols_vs_input=missing_vs_in,
                    status=status_text,
                )
            )

    rec.difference = rec.output_total_rows - rec.input_total_rows
    rec.is_matched = rec.difference == 0
    if rec.is_matched:
        rec.notes.append(
            f"KHỚP 100%: Tổng số dòng đầu vào ({rec.input_total_rows:,}) bằng tổng số dòng đầu ra ({rec.output_total_rows:,})."
        )
    else:
        rec.notes.append(
            f"CHÊNH LỆCH {rec.difference:+,} dòng: Đầu vào có {rec.input_total_rows:,} dòng, Đầu ra có {rec.output_total_rows:,} dòng."
        )
    return rec


def export_validation_report(
    report: DataValidationReport,
    output_dir: str | Path,
    filename_prefix: str = "BaoCao_KiemTra_DuLieu",
    create_timestamp_folder: bool = True,
) -> Path:
    """Xuất báo cáo kiểm tra dữ liệu chi tiết ra file Excel nhiều sheet."""
    target_dir = ensure_safe_output_dir(
        base_dir=output_dir,
        prefix="BaoCaoKiemTra",
        create_subfolder=create_timestamp_folder,
    )
    source_paths = [report.file_path] if report.file_path else []
    out_path = ensure_unique_filepath(
        directory=target_dir,
        filename=filename_prefix,
        extension=".xlsx",
        source_paths=source_paths,
    )

    summary_rows = [
        {"Hạng mục kiểm tra": "File được kiểm tra", "Giá trị": str(report.file_path.name) if report.file_path else "-"},
        {"Hạng mục kiểm tra": "Sheet được kiểm tra", "Giá trị": report.sheet_name or "-"},
        {"Hạng mục kiểm tra": "Tổng số dòng dữ liệu", "Giá trị": report.total_rows},
        {"Hạng mục kiểm tra": "Số dòng có dữ liệu", "Giá trị": report.non_empty_rows},
        {"Hạng mục kiểm tra": "Số dòng trống hoàn toàn", "Giá trị": report.empty_row_count},
        {"Hạng mục kiểm tra": "Tổng số cột", "Giá trị": report.total_cols},
        {"Hạng mục kiểm tra": "Cột kiểm tra trùng lặp", "Giá trị": ", ".join(report.duplicate_key_columns) or "-"},
        {"Hạng mục kiểm tra": "Số dòng bị trùng lặp", "Giá trị": report.duplicate_row_count},
        {"Hạng mục kiểm tra": "Số nhóm giá trị trùng", "Giá trị": report.duplicate_group_count},
        {"Hạng mục kiểm tra": "Số cột bị thiếu so với chuẩn", "Giá trị": len(report.missing_columns)},
        {"Hạng mục kiểm tra": "Danh sách cột bị thiếu", "Giá trị": ", ".join(report.missing_columns) or "Không có"},
        {"Hạng mục kiểm tra": "Danh sách cột ngoài chuẩn", "Giá trị": ", ".join(report.extra_columns) or "Không có"},
    ]

    if report.reconciliation is not None:
        rec = report.reconciliation
        summary_rows.extend(
            [
                {"Hạng mục kiểm tra": "Đối chiếu - Tổng dòng đầu vào", "Giá trị": rec.input_total_rows},
                {"Hạng mục kiểm tra": "Đối chiếu - Tổng dòng đầu ra", "Giá trị": rec.output_total_rows},
                {"Hạng mục kiểm tra": "Đối chiếu - Chênh lệch dòng", "Giá trị": rec.difference},
                {
                    "Hạng mục kiểm tra": "Đối chiếu - Kết luận",
                    "Giá trị": "KHỚP" if rec.is_matched else "CHÊNH LỆCH",
                },
            ]
        )

    sheets_map: dict[str, pd.DataFrame] = {
        "Tong_Quan": pd.DataFrame(summary_rows),
    }

    if report.column_stats:
        sheets_map["Thong_Ke_Cot"] = pd.DataFrame(
            [
                {
                    "Tên cột": s.column_name,
                    "Số ô có dữ liệu": s.non_empty_count,
                    "Số ô trống": s.empty_count,
                    "Tỷ lệ trống (%)": s.empty_rate_pct,
                    "Số giá trị duy nhất": s.unique_count,
                }
                for s in report.column_stats
            ]
        )

    if not report.duplicate_rows_df.empty:
        sheets_map["Dong_Trung_Lap"] = report.duplicate_rows_df
    else:
        sheets_map["Dong_Trung_Lap"] = pd.DataFrame(
            [{"Thông báo": "Không phát hiện dòng dữ liệu trùng lặp."}]
        )

    if report.empty_row_excel_indices:
        sheets_map["Dong_Trong"] = pd.DataFrame(
            [{"Vị trí dòng trống trong Excel": idx} for idx in report.empty_row_excel_indices]
        )
    else:
        sheets_map["Dong_Trong"] = pd.DataFrame(
            [{"Thông báo": "Không phát hiện dòng trống hoàn toàn."}]
        )

    if report.expected_columns:
        col_check_rows = []
        for col in report.expected_columns:
            col_check_rows.append(
                {
                    "Tên cột chuẩn": col,
                    "Trạng thái": "Có mặt" if col in report.columns else "THIẾU CỘT",
                }
            )
        for extra in report.extra_columns:
            col_check_rows.append(
                {"Tên cột chuẩn": extra, "Trạng thái": "Cột phát sinh ngoài chuẩn"}
            )
        sheets_map["Kiem_Tra_Thieu_Cot"] = pd.DataFrame(col_check_rows)

    if report.reconciliation is not None and report.reconciliation.items:
        sheets_map["Doi_Chieu_Vao_Ra"] = pd.DataFrame(
            [
                {
                    "Vai trò": item.role,
                    "Tên file": item.file_name,
                    "Tên sheet": item.sheet_name,
                    "Số dòng dữ liệu": item.row_count,
                    "Số cột": item.col_count,
                    "Cột thiếu so với đầu vào": ", ".join(item.missing_cols_vs_input) or "-",
                    "Trạng thái": item.status,
                }
                for item in report.reconciliation.items
            ]
        )

    written_path, _ = write_multi_sheet_excel(
        sheets_map=sheets_map,
        output_path=out_path,
        source_paths=source_paths,
    )
    logger.info("Đã xuất báo cáo kiểm tra dữ liệu: %s", written_path)
    return written_path
