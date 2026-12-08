"""Giao diện người dùng cho MODULE 02: TÁCH WORKBOOK."""

from __future__ import annotations

import pandas as pd
import streamlit as st

from core.runtime import is_web_mode
from modules.split_workbook import (
    DEFAULT_NAMING_PATTERN,
    preview_split_workbook_names,
    split_workbook,
)
from ui.components import (
    inspect_and_show_file_status,
    render_output_folder_picker,
    render_page_header,
    render_sheet_preview,
    render_single_excel_picker,
)
from ui.save_picker import render_output_delivery


def render_split_workbook_page() -> None:
    """Hiển thị giao diện Module 02: Tách Workbook."""
    render_page_header(
        "📑 MODULE 02: TÁCH WORKBOOK EXCEL",
        "Đọc toàn bộ danh sách sheet trong một file Excel và tách mỗi sheet đã chọn thành một file Excel độc lập, bảo toàn định dạng cơ bản.",
    )

    st.subheader("1. Chọn file Excel Workbook nguồn")
    source_file = render_single_excel_picker("mod2", "Chọn file Workbook cần tách các sheet")
    if not source_file:
        st.info("Vui lòng chọn một file Excel (.xlsx hoặc .xlsm) chứa nhiều sheet để tách.")
        return

    inspection = inspect_and_show_file_status(source_file)
    if not inspection.validation.is_valid or not inspection.sheets:
        if inspection.validation.is_valid:
            st.warning("File Excel không chứa sheet nào.")
        return

    # Hiển thị bảng tổng quan toàn bộ sheet trong file
    sheet_table = pd.DataFrame(
        [
            {
                "Tên sheet": s.name,
                "Số dòng (ước tính)": s.estimated_rows,
                "Số cột": s.estimated_cols,
                "Trạng thái": "Trống" if s.is_empty else "Có dữ liệu",
            }
            for s in inspection.sheets
        ]
    )
    st.dataframe(sheet_table, use_container_width=True, hide_index=True)

    # Cho phép xem trước 1 sheet bất kỳ
    preview_choice = st.selectbox(
        "Chọn 1 sheet để xem nhanh dữ liệu",
        options=inspection.sheet_names,
        key="mod2_preview_sheet_select",
    )
    render_sheet_preview(source_file, preview_choice, key_prefix="mod2")

    st.divider()

    # Vùng 2: Chọn danh sách sheet cần tách & quy tắc tên file
    st.subheader("2. Chọn các sheet cần tách & quy tắc đặt tên file")
    select_all = st.checkbox("Chọn tất cả các sheet", value=True, key="mod2_select_all")
    default_selection = inspection.sheet_names if select_all else []

    selected_sheets = st.multiselect(
        "Danh sách sheet sẽ được tách thành từng file riêng",
        options=inspection.sheet_names,
        default=default_selection,
        key="mod2_selected_sheets",
    )

    col_p1, col_p2 = st.columns([3, 2])
    with col_p1:
        naming_pattern = st.text_input(
            "Quy tắc đặt tên file đầu ra (không cần nhập .xlsx)",
            value=DEFAULT_NAMING_PATTERN,
            key="mod2_naming_pattern",
            help="Biến hỗ trợ: {workbook} = tên file gốc, {sheet} = tên sheet, {index} = số thứ tự (01, 02...), {date} = ngày YYYYMMDD.",
        )
        st.caption(
            "Biến mẫu hỗ trợ: `{workbook}`, `{sheet}`, `{index}`, `{date}` — Ví dụ: `{index}_{sheet}_{date}`"
        )
    with col_p2:
        values_only = st.checkbox(
            "Xuất theo giá trị hiển thị (khuyên dùng)",
            value=True,
            key="mod2_values_only",
            help="Tránh lỗi #REF! nếu các sheet có công thức tham chiếu chéo sang nhau. Bỏ chọn nếu muốn giữ nguyên công thức.",
        )

    if selected_sheets:
        with st.expander("📋 Xem trước tên các file sẽ được tạo", expanded=True):
            preview_names = preview_split_workbook_names(
                source_file, selected_sheets, naming_pattern
            )
            st.dataframe(pd.DataFrame(preview_names), use_container_width=True, hide_index=True)

    st.divider()

    st.subheader("3. Thư mục lưu kết quả")
    output_dir = render_output_folder_picker("mod2", "Thư mục lưu các file sheet đã tách")

    st.markdown("")
    run_btn = st.button("🚀 Thực hiện tách Workbook", type="primary", use_container_width=True)

    if run_btn:
        progress_bar = st.progress(0.0, text="Đang bắt đầu tách Workbook...")
        status_text = st.empty()

        def on_progress(pct: float, msg: str) -> None:
            progress_bar.progress(pct, text=msg)
            status_text.caption(msg)

        res = split_workbook(
            file_path=source_file,
            selected_sheets=selected_sheets,
            output_dir=output_dir,
            naming_pattern=naming_pattern,
            values_only=values_only,
            progress_callback=on_progress,
        )
        st.session_state["mod2_last_result"] = res

    last_res = st.session_state.get("mod2_last_result")
    if last_res is not None:
        st.divider()
        if not last_res.success:
            st.error(f"❌ Tách Workbook thất bại: {last_res.error_message}")
        else:
            if is_web_mode():
                st.success(
                    f"✅ Đã tách thành công **{len(last_res.entries)}** sheet thành các file Excel riêng. "
                    "Hãy chọn thư mục lưu về máy bên dưới."
                )
            else:
                st.success(
                    f"✅ Đã tách thành công **{len(last_res.entries)}** sheet thành các file Excel riêng tại: `{last_res.output_dir}`"
                )
            for warn in last_res.warnings:
                st.warning(f"⚠️ {warn}")

            out_df = pd.DataFrame(
                [
                    {
                        "Tên sheet": e.sheet_name,
                        "Số dòng": e.row_count,
                        "Số cột": e.col_count,
                        "File đầu ra": e.output_file.name,
                    }
                    for e in last_res.entries
                ]
            )
            st.dataframe(out_df, use_container_width=True, hide_index=True)

            render_output_delivery(
                output_files=[e.output_file for e in last_res.entries],
                key_prefix="mod2_delivery",
                zip_basename=f"TachWorkbook_{source_file.stem}",
                output_dir=last_res.output_dir,
            )
