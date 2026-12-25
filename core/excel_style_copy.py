"""Engine sao chép nguyên vẹn định dạng Excel (màu sắc, font, viền, căn lề, độ rộng cột, chiều cao hàng, gộp ô, theme).

Dùng cho Module 01 (tách 1 sheet & tách đồng bộ nhiều sheet) và Module 02 (tách Workbook)
để các file Excel đầu ra giữ nguyên diện mạo như file nguồn ban đầu.
"""

from __future__ import annotations

from copy import copy
from pathlib import Path
from typing import Iterable

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from core.constants import LARGE_FILE_THRESHOLD_MB
from core.file_utils import sanitize_sheet_name
from core.logger import get_logger
from core.validators import (
    assert_not_overwriting_source,
    check_excel_row_limit,
    validate_excel_file,
)

logger = get_logger("excel_style_copy")

# Ngưỡng tối đa số dòng dữ liệu để sao chép định dạng từng ô bằng OpenPyXL (tránh tốn RAM quá mức)
FULL_STYLE_MAX_ROWS = 50_000


def should_use_full_style_copy(
    source_path: str | Path,
    total_data_rows: int,
    preserve_format: bool = True,
) -> tuple[bool, str]:
    """Quyết định có dùng chế độ sao chép toàn bộ định dạng từng ô (OpenPyXL) hay không."""
    if not preserve_format:
        return False, ""

    validation = validate_excel_file(source_path)
    if validation.file_size_mb >= LARGE_FILE_THRESHOLD_MB:
        return (
            False,
            f"File nguồn dung lượng lớn ({validation.file_size_mb:.1f} MB) nên hệ thống tự chuyển sang "
            "chế độ xuất nhanh XlsxWriter (giữ tiêu đề, độ rộng cột, định dạng số/ngày) để tránh tràn RAM.",
        )
    if total_data_rows > FULL_STYLE_MAX_ROWS:
        return (
            False,
            f"Dữ liệu có {total_data_rows:,} dòng (> {FULL_STYLE_MAX_ROWS:,} dòng) nên hệ thống tự chuyển sang "
            "chế độ xuất nhanh XlsxWriter để tối ưu tốc độ và bộ nhớ.",
        )
    return True, ""


def copy_workbook_theme(wb_src: openpyxl.Workbook, wb_dst: openpyxl.Workbook) -> None:
    """Sao chép bảng màu chủ đề (xl/theme/theme1.xml) để màu Theme trong Excel giống 100% file gốc."""
    theme = getattr(wb_src, "loaded_theme", None)
    if theme:
        wb_dst.loaded_theme = theme


def _copy_cell_style(src_cell, dst_cell) -> None:
    """Sao chép đầy đủ thuộc tính định dạng của 1 ô (font, màu nền, viền, căn lề, định dạng số, bảo vệ)."""
    if src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format
        dst_cell.protection = copy(src_cell.protection)


def _copy_row_dimension(ws_src: Worksheet, ws_dst: Worksheet, src_row: int, dst_row: int) -> None:
    """Sao chép chiều cao hàng, trạng thái ẩn/hiện và nhóm hàng từ src_row sang dst_row."""
    if src_row in ws_src.row_dimensions:
        src_dim = ws_src.row_dimensions[src_row]
        dst_dim = ws_dst.row_dimensions[dst_row]
        if src_dim.height is not None:
            dst_dim.height = src_dim.height
        dst_dim.hidden = src_dim.hidden
        dst_dim.outlineLevel = src_dim.outlineLevel


def _copy_column_dimensions(ws_src: Worksheet, ws_dst: Worksheet) -> None:
    """Sao chép độ rộng cột và trạng thái ẩn/hiện cho từng cột (hỗ trợ cả cột đơn và dải cột min..max)."""
    for col_key, src_dim in ws_src.column_dimensions.items():
        if src_dim.min is not None and src_dim.max is not None and src_dim.max >= src_dim.min:
            # Giới hạn an toàn tránh lặp vô ích tới tận cột 16384 nếu Excel lưu dải định dạng mặc định cuối bảng
            effective_max = min(src_dim.max, max(ws_src.max_column or 1, src_dim.min) + 5)
            for col_idx in range(src_dim.min, effective_max + 1):
                letter = get_column_letter(col_idx)
                dst_dim = ws_dst.column_dimensions[letter]
                if src_dim.width is not None:
                    dst_dim.width = src_dim.width
                dst_dim.hidden = src_dim.hidden
                dst_dim.bestFit = src_dim.bestFit
                dst_dim.outlineLevel = src_dim.outlineLevel
        else:
            dst_dim = ws_dst.column_dimensions[col_key]
            if src_dim.width is not None:
                dst_dim.width = src_dim.width
            dst_dim.hidden = src_dim.hidden
            dst_dim.bestFit = src_dim.bestFit
            dst_dim.outlineLevel = src_dim.outlineLevel


def _copy_sheet_properties(
    ws_src: Worksheet,
    ws_dst: Worksheet,
    last_dst_row: int,
    header_row: int = 1,
) -> None:
    """Sao chép thuộc tính cấp sheet: màu tab, chiều cao/rộng mặc định, đường lưới, đóng băng, trang in."""
    # Màu thẻ sheet (tabColor)
    if ws_src.sheet_properties and ws_src.sheet_properties.tabColor:
        ws_dst.sheet_properties.tabColor = copy(ws_src.sheet_properties.tabColor)

    # Định dạng mặc định của sheet (defaultRowHeight, defaultColWidth)
    if ws_src.sheet_format:
        ws_dst.sheet_format.defaultRowHeight = ws_src.sheet_format.defaultRowHeight
        ws_dst.sheet_format.defaultColWidth = ws_src.sheet_format.defaultColWidth
        ws_dst.sheet_format.baseColWidth = ws_src.sheet_format.baseColWidth
        ws_dst.sheet_format.customHeight = ws_src.sheet_format.customHeight

    # Đường lưới và mức thu phóng
    try:
        src_view = ws_src.views.sheetView[0]
        dst_view = ws_dst.views.sheetView[0]
        dst_view.showGridLines = src_view.showGridLines
        if src_view.zoomScale:
            dst_view.zoomScale = src_view.zoomScale
    except Exception:
        pass

    # Đóng băng dòng/cột (freeze panes)
    if ws_src.freeze_panes:
        ws_dst.freeze_panes = ws_src.freeze_panes

    # Thiết lập trang in và căn lề in
    try:
        ws_dst.page_setup.orientation = ws_src.page_setup.orientation
        ws_dst.page_setup.paperSize = ws_src.page_setup.paperSize
        ws_dst.page_setup.fitToWidth = ws_src.page_setup.fitToWidth
        ws_dst.page_setup.fitToHeight = ws_src.page_setup.fitToHeight
        ws_dst.page_margins = copy(ws_src.page_margins)
    except Exception:
        pass

    # AutoFilter (cập nhật lại dòng cuối tương ứng với số dòng mới sau khi tách)
    if ws_src.auto_filter and ws_src.auto_filter.ref:
        try:
            min_col, min_row, max_col, _ = openpyxl.utils.range_boundaries(ws_src.auto_filter.ref)
            end_row = max(last_dst_row, min_row, header_row)
            ws_dst.auto_filter.ref = (
                f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{end_row}"
            )
        except Exception:
            pass


def copy_entire_worksheet_with_styles(ws_src: Worksheet, ws_dst: Worksheet) -> tuple[int, int]:
    """Sao chép nguyên vẹn toàn bộ một worksheet (dùng cho Module 02: Tách Workbook)."""
    ws_dst.title = ws_src.title
    max_row = ws_src.max_row or 0
    max_col = ws_src.max_column or 0

    for row in ws_src.iter_rows():
        for src_cell in row:
            dst_cell = ws_dst.cell(row=src_cell.row, column=src_cell.column, value=src_cell.value)
            _copy_cell_style(src_cell, dst_cell)

    _copy_column_dimensions(ws_src, ws_dst)

    for r_idx in ws_src.row_dimensions:
        _copy_row_dimension(ws_src, ws_dst, r_idx, r_idx)

    for merged_range in ws_src.merged_cells.ranges:
        ws_dst.merge_cells(str(merged_range))

    _copy_sheet_properties(ws_src, ws_dst, last_dst_row=max_row, header_row=1)
    return max_row, max_col


def copy_filtered_rows_with_styles(
    ws_src: Worksheet,
    ws_dst: Worksheet,
    excel_row_indices: list[int],
    header_row: int = 1,
    target_sheet_name: str | None = None,
) -> int:
    """Sao chép phần tiêu đề (dòng 1..header_row) và các dòng dữ liệu được chọn từ ws_src sang ws_dst.

    Bảo toàn nguyên vẹn:
    - Toàn bộ dòng tiêu đề báo cáo phía trên (1..header_row) kể cả các ô gộp & chiều cao hàng.
    - Màu sắc (kể cả theme color), font chữ, cỡ chữ, đường viền, căn lề, wrap text, định dạng số/ngày của từng ô.
    - Độ rộng từng cột, chiều cao từng hàng, trạng thái ẩn cột/hàng, đóng băng tiêu đề, màu tab sheet, cấu hình trang in.
    - Các vùng gộp ô theo chiều ngang nằm trên từng dòng dữ liệu.
    """
    ok_rows, err_msg = check_excel_row_limit(header_row + len(excel_row_indices), include_header=False)
    if not ok_rows:
        raise ValueError(err_msg)

    if target_sheet_name:
        ws_dst.title = target_sheet_name

    max_col = ws_src.max_column or 0
    if max_col == 0:
        return 0

    # Lập chỉ mục các vùng gộp ô theo dòng để tái tạo chính xác
    header_merges: list[str] = []
    single_row_merges: dict[int, list[tuple[int, int]]] = {}
    for m_range in ws_src.merged_cells.ranges:
        if m_range.max_row <= header_row:
            header_merges.append(str(m_range))
        elif m_range.min_row == m_range.max_row and m_range.min_row > header_row:
            single_row_merges.setdefault(m_range.min_row, []).append(
                (m_range.min_col, m_range.max_col)
            )

    # 1. Sao chép toàn bộ vùng đầu bảng (từ dòng 1 đến hết header_row)
    for r_idx in range(1, min(header_row, ws_src.max_row or 0) + 1):
        _copy_row_dimension(ws_src, ws_dst, r_idx, r_idx)
        for c_idx in range(1, max_col + 1):
            src_cell = ws_src.cell(row=r_idx, column=c_idx)
            if src_cell.value is None and not src_cell.has_style:
                continue
            dst_cell = ws_dst.cell(row=r_idx, column=c_idx, value=src_cell.value)
            _copy_cell_style(src_cell, dst_cell)

    for m_ref in header_merges:
        ws_dst.merge_cells(m_ref)

    # 2. Sao chép các dòng dữ liệu đã lọc sang các dòng liên tiếp bắt đầu từ header_row + 1
    dst_row = header_row
    for src_row in excel_row_indices:
        dst_row += 1
        _copy_row_dimension(ws_src, ws_dst, src_row, dst_row)
        for c_idx in range(1, max_col + 1):
            src_cell = ws_src.cell(row=src_row, column=c_idx)
            if src_cell.value is None and not src_cell.has_style:
                continue
            dst_cell = ws_dst.cell(row=dst_row, column=c_idx, value=src_cell.value)
            _copy_cell_style(src_cell, dst_cell)

        if src_row in single_row_merges:
            for min_c, max_c in single_row_merges[src_row]:
                ws_dst.merge_cells(
                    start_row=dst_row,
                    start_column=min_c,
                    end_row=dst_row,
                    end_column=max_c,
                )

    # 3. Sao chép độ rộng cột & thuộc tính cấp sheet
    _copy_column_dimensions(ws_src, ws_dst)
    _copy_sheet_properties(ws_src, ws_dst, last_dst_row=dst_row, header_row=header_row)
    return len(excel_row_indices)


def write_styled_multi_sheet_workbook(
    wb_src: openpyxl.Workbook,
    sheet_specs: list[tuple[str, str, list[int], int]],
    output_path: str | Path,
    source_paths: Iterable[str | Path] | None = None,
) -> tuple[Path, dict[str, str]]:
    """Tạo file Excel mới giữ nguyên toàn bộ định dạng từ wb_src.

    sheet_specs: danh sách tuple (source_sheet_name, desired_output_sheet_name, excel_row_indices, header_row).
    Trả về (đường dẫn file đã ghi, map desired_output_sheet_name -> tên sheet thực tế).
    """
    out_path = Path(output_path)
    assert_not_overwriting_source(out_path, source_paths)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    wb_dst = openpyxl.Workbook()
    copy_workbook_theme(wb_src, wb_dst)

    used_names: set[str] = set()
    name_mapping: dict[str, str] = {}

    for idx, (src_sheet_name, desired_name, row_indices, h_row) in enumerate(sheet_specs):
        ws_src = wb_src[src_sheet_name]
        safe_name = sanitize_sheet_name(desired_name, existing_names=used_names, default="Sheet")
        name_mapping[desired_name] = safe_name

        ws_dst = wb_dst.active if idx == 0 else wb_dst.create_sheet(title=safe_name)
        ws_dst.title = safe_name

        copy_filtered_rows_with_styles(
            ws_src=ws_src,
            ws_dst=ws_dst,
            excel_row_indices=row_indices,
            header_row=h_row,
            target_sheet_name=safe_name,
        )

    try:
        wb_dst.save(str(out_path))
    finally:
        wb_dst.close()

    return out_path, name_mapping
