"""MODULE 02: TÁCH WORKBOOK EXCEL.

Đọc toàn bộ danh sách sheet, cho phép chọn sheet cần tách,
tách mỗi sheet thành một file Excel riêng biệt.
Giữ nguyên tên sheet, tiêu đề, độ rộng cột, chiều cao dòng, ô gộp và định dạng cơ bản.
Hỗ trợ đặt quy tắc tên file đầu ra với biến {workbook}, {sheet}, {index}, {date}.
"""

from __future__ import annotations

from copy import copy
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable

import openpyxl
from openpyxl.utils import get_column_letter

from core.file_utils import (
    ensure_safe_output_dir,
    ensure_unique_filepath,
    sanitize_filename,
)
from core.logger import get_logger
from core.validators import (
    assert_not_overwriting_source,
    check_excel_row_limit,
    validate_excel_file,
)

logger = get_logger("split_workbook")

ProgressCallback = Callable[[float, str], None]

DEFAULT_NAMING_PATTERN = "{workbook}_{sheet}"


@dataclass
class SplitSheetEntry:
    """Thông tin chi tiết từng sheet đã được tách thành file riêng."""

    sheet_name: str
    row_count: int
    col_count: int
    output_file: Path


@dataclass
class SplitWorkbookResult:
    """Kết quả tổng hợp của Module 02: Tách Workbook."""

    success: bool
    output_dir: Path | None = None
    entries: list[SplitSheetEntry] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    error_message: str = ""


def format_output_filename(
    pattern: str,
    workbook_stem: str,
    sheet_name: str,
    index: int,
    total: int,
    date_str: str | None = None,
) -> str:
    """Tạo tên file đầu ra (chưa gồm đuôi .xlsx) từ quy tắc đặt tên."""
    date_val = date_str or datetime.now().strftime("%Y%m%d")
    pad = max(2, len(str(max(total, 1))))
    idx_str = f"{index:0{pad}d}"

    template = (pattern or DEFAULT_NAMING_PATTERN).strip()
    if not template:
        template = DEFAULT_NAMING_PATTERN

    # Thay thế biến mẫu an toàn (tránh crash nếu người dùng gõ dấu {} thừa)
    rendered = (
        template.replace("{workbook}", workbook_stem)
        .replace("{sheet}", sheet_name)
        .replace("{index}", idx_str)
        .replace("{date}", date_val)
    )
    return sanitize_filename(rendered, default=f"{workbook_stem}_{idx_str}")


def preview_split_workbook_names(
    workbook_path: str | Path,
    selected_sheets: list[str],
    naming_pattern: str = DEFAULT_NAMING_PATTERN,
) -> list[dict[str, str]]:
    """Xem trước danh sách tên file đầu ra trước khi thực hiện tách."""
    stem = Path(workbook_path).stem
    date_str = datetime.now().strftime("%Y%m%d")
    total = len(selected_sheets)
    previews: list[dict[str, str]] = []
    for idx, sheet in enumerate(selected_sheets, start=1):
        fname = format_output_filename(
            pattern=naming_pattern,
            workbook_stem=stem,
            sheet_name=sheet,
            index=idx,
            total=total,
            date_str=date_str,
        )
        previews.append({"Sheet gốc": sheet, "Tên file dự kiến": f"{fname}.xlsx"})
    return previews


def _copy_worksheet_with_formatting(
    ws_src: openpyxl.worksheet.worksheet.Worksheet,
    ws_dst: openpyxl.worksheet.worksheet.Worksheet,
) -> tuple[int, int]:
    """Sao chép dữ liệu, độ rộng cột, chiều cao dòng, ô gộp và định dạng cơ bản giữa 2 worksheet."""
    ws_dst.title = ws_src.title

    max_row = ws_src.max_row or 0
    max_col = ws_src.max_column or 0

    for row in ws_src.iter_rows():
        for cell in row:
            dst_cell = ws_dst.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                dst_cell.font = copy(cell.font)
                dst_cell.fill = copy(cell.fill)
                dst_cell.border = copy(cell.border)
                dst_cell.alignment = copy(cell.alignment)
                dst_cell.number_format = cell.number_format
                dst_cell.protection = copy(cell.protection)

    # Sao chép độ rộng cột
    for col_key, dim in ws_src.column_dimensions.items():
        if dim.width is not None:
            ws_dst.column_dimensions[col_key].width = dim.width
        ws_dst.column_dimensions[col_key].hidden = dim.hidden

    # Đảm bảo cột có dữ liệu nhưng chưa đặt độ rộng vẫn đủ dễ đọc
    for col_idx in range(1, max_col + 1):
        col_letter = get_column_letter(col_idx)
        if ws_dst.column_dimensions[col_letter].width is None:
            ws_dst.column_dimensions[col_letter].width = 14

    # Sao chép chiều cao dòng
    for row_idx, dim in ws_src.row_dimensions.items():
        if dim.height is not None:
            ws_dst.row_dimensions[row_idx].height = dim.height
        ws_dst.row_dimensions[row_idx].hidden = dim.hidden

    # Sao chép vùng gộp ô (merged cells)
    for merged_range in ws_src.merged_cells.ranges:
        ws_dst.merge_cells(str(merged_range))

    # Sao chép freeze panes, auto filter và hiển thị lưới
    if ws_src.freeze_panes:
        ws_dst.freeze_panes = ws_src.freeze_panes
    if ws_src.auto_filter and ws_src.auto_filter.ref:
        ws_dst.auto_filter.ref = ws_src.auto_filter.ref

    try:
        ws_dst.views.sheetView[0].showGridLines = ws_src.views.sheetView[0].showGridLines
    except Exception:
        pass

    return max_row, max_col


def split_workbook(
    file_path: str | Path,
    selected_sheets: list[str],
    output_dir: str | Path,
    naming_pattern: str = DEFAULT_NAMING_PATTERN,
    values_only: bool = True,
    create_timestamp_folder: bool = True,
    progress_callback: ProgressCallback | None = None,
) -> SplitWorkbookResult:
    """Tách các sheet đã chọn trong workbook thành từng file Excel độc lập."""
    src_path = Path(file_path)
    result = SplitWorkbookResult(success=False)

    def notify(pct: float, msg: str) -> None:
        if progress_callback:
            progress_callback(min(max(pct, 0.0), 1.0), msg)

    if not selected_sheets:
        result.error_message = "Vui lòng chọn ít nhất 1 sheet để tách."
        return result

    validation = validate_excel_file(src_path)
    if not validation.is_valid:
        result.error_message = " ".join(validation.errors)
        return result
    result.warnings.extend(validation.warnings)

    wb_src = None
    try:
        notify(0.10, f"Đang mở workbook '{src_path.name}' để đọc định dạng...")
        wb_src = openpyxl.load_workbook(
            filename=str(src_path),
            data_only=values_only,
            read_only=False,
        )

        missing = [s for s in selected_sheets if s not in wb_src.sheetnames]
        if missing:
            result.error_message = f"Không tìm thấy các sheet sau trong file: {', '.join(missing)}"
            return result

        target_dir = ensure_safe_output_dir(
            base_dir=output_dir,
            prefix=f"TachWorkbook_{src_path.stem}",
            create_subfolder=create_timestamp_folder,
        )
        result.output_dir = target_dir

        date_str = datetime.now().strftime("%Y%m%d")
        total = len(selected_sheets)

        for idx, sheet_name in enumerate(selected_sheets, start=1):
            notify(
                0.15 + 0.80 * (idx / total),
                f"Đang tách sheet {idx}/{total}: '{sheet_name}'...",
            )
            ws_src = wb_src[sheet_name]

            ok_rows, row_err = check_excel_row_limit(ws_src.max_row or 0, include_header=False)
            if not ok_rows:
                result.error_message = f"Sheet '{sheet_name}': {row_err}"
                return result

            new_wb = openpyxl.Workbook()
            ws_dst = new_wb.active
            max_row, max_col = _copy_worksheet_with_formatting(ws_src, ws_dst)

            base_filename = format_output_filename(
                pattern=naming_pattern,
                workbook_stem=src_path.stem,
                sheet_name=sheet_name,
                index=idx,
                total=total,
                date_str=date_str,
            )
            out_path = ensure_unique_filepath(
                directory=target_dir,
                filename=base_filename,
                extension=".xlsx",
                source_paths=[src_path],
            )
            assert_not_overwriting_source(out_path, [src_path])
            new_wb.save(str(out_path))
            new_wb.close()

            result.entries.append(
                SplitSheetEntry(
                    sheet_name=sheet_name,
                    row_count=max_row,
                    col_count=max_col,
                    output_file=out_path,
                )
            )

        notify(1.0, "Hoàn tất tách toàn bộ các sheet đã chọn.")
        result.success = True
        logger.info(
            "Tách Workbook thành công: %s | %d sheet -> %s",
            src_path.name,
            len(result.entries),
            target_dir,
        )
        return result

    except Exception as exc:
        logger.exception("Lỗi trong Module 02 (Tách Workbook): %s", src_path)
        result.error_message = f"Đã xảy ra lỗi khi tách Workbook: {exc}"
        return result
    finally:
        if wb_src is not None:
            wb_src.close()
