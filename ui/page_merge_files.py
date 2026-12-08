"""Giao diện người dùng cho MODULE 03: GỘP FILE EXCEL."""

from __future__ import annotations

import pandas as pd
import streamlit as st

from core.runtime import is_web_mode
from modules.merge_files import (
    inspect_files_for_merge,
    merge_excel_files,
    scan_files_sheets,
)
from ui.components import (
    render_multi_excel_picker,
    render_output_folder_picker,
    render_page_header,
    render_sheet_preview,
)
from ui.save_picker import render_output_delivery

MERGE_MODES = {
    "same_column_structure": "Gộp các file có cùng cấu trúc cột (vào 1 sheet tổng hợp)",
    "same_sheet_name": "Gộp các sheet cùng tên (mỗi tên sheet ra 1 sheet tổng hợp)",
}

SCHEMA_POLICIES = {
    "union": "Hợp tất cả cột (giữ đủ cột chuẩn và cột phát sinh, an toàn nhất)",
    "strict": "Nghiêm ngặt (chỉ gộp các file khớp 100% cột chuẩn, bỏ qua file lệch cột)",
    "reference_only": "Chỉ giữ đúng danh sách cột chuẩn (cột thiếu để trống, bỏ cột thừa)",
}


def render_merge_files_page() -> None:
    """Hiển thị giao diện Module 03: Gộp file Excel."""
    render_page_header(
        "🔗 MODULE 03: GỘP FILE EXCEL",
        "Gộp nhiều file Excel hoặc toàn bộ file trong thư mục theo sheet cùng tên hoặc cùng cấu trúc cột, tự động kiểm tra lỗi và thiếu cột trước khi gộp.",
    )

    st.subheader("1. Chọn nhiều file hoặc thư mục chứa file Excel")
    file_paths = render_multi_excel_picker("mod3")
    if not file_paths:
        st.info("Vui lòng chọn thư mục hoặc nhiều file Excel (.xlsx, .xlsm) để bắt đầu.")
        return

    st.success(f"Đã tìm thấy **{len(file_paths)}** file Excel trong danh sách xử lý.")

    col_cfg1, col_cfg2 = st.columns([2, 1])
    with col_cfg1:
        merge_mode = st.selectbox(
            "Chế độ gộp dữ liệu",
            options=list(MERGE_MODES.keys()),
            format_func=lambda k: MERGE_MODES[k],
            key="mod3_merge_mode",
        )
    with col_cfg2:
        header_row = int(
            st.number_input(
                "Dòng tiêu đề cột (Header Row)",
                min_value=1,
                max_value=50,
                value=1,
                step=1,
                key="mod3_header_row",
            )
        )

    # Quét nhanh danh sách sheet
    all_sheets, common_sheets, file_sheet_map, bad_files = scan_files_sheets(
        file_paths, header_row=header_row
    )
    if bad_files:
        st.warning(
            f"⚠️ Phát hiện **{len(bad_files)}** file bị lỗi cấu trúc/không thể đọc. "
            "Xem chi tiết ở bảng kiểm tra bên dưới."
        )

    selected_sheets: list[str] = []
    target_for_check: str | None = None

    if merge_mode == "same_sheet_name":
        default_sheets = common_sheets if common_sheets else (all_sheets[:1] if all_sheets else [])
        selected_sheets = st.multiselect(
            "Chọn các sheet cùng tên cần gộp",
            options=all_sheets,
            default=default_sheets,
            key="mod3_selected_sheets_multi",
            help="Mỗi tên sheet được chọn sẽ gộp dữ liệu từ tất cả các file có sheet đó.",
        )
        target_for_check = selected_sheets[0] if selected_sheets else None
    else:
        sheet_choice_options = ["(Tự động lấy sheet đầu tiên của mỗi file)"] + all_sheets
        chosen_sheet = st.selectbox(
            "Chọn sheet cần gộp trong các file",
            options=sheet_choice_options,
            key="mod3_selected_sheet_single",
        )
        if chosen_sheet != sheet_choice_options[0]:
            selected_sheets = [chosen_sheet]
            target_for_check = chosen_sheet

    # Kiểm tra cấu trúc cột trước khi gộp
    st.divider()
    st.subheader("2. Kiểm tra cấu trúc cột và phát hiện file lỗi trước khi gộp")
    inspection = inspect_files_for_merge(
        file_paths=file_paths,
        target_sheet_name=target_for_check,
        header_row=header_row,
    )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Tổng số file", len(file_paths))
    m2.metric("File hợp lệ chuẩn", inspection.valid_count)
    m3.metric("File thiếu/lệch cột", inspection.schema_mismatch_count)
    m4.metric("File lỗi / thiếu sheet", inspection.error_count)

    for warn in inspection.warnings:
        st.error(f"⚠️ {warn}")

    if inspection.reference_columns:
        st.caption(
            f"**Cấu trúc cột chuẩn tham chiếu ({len(inspection.reference_columns)} cột):** "
            + ", ".join(f"`{c}`" for c in inspection.reference_columns)
        )

    check_df = pd.DataFrame(
        [
            {
                "Tên file": c.file_name,
                "Sheet": c.sheet_name or "-",
                "Trạng thái": c.status,
                "Số dòng (ước tính)": c.estimated_rows,
                "Số cột": len(c.columns),
                "Chi tiết kiểm tra": c.error_detail or "Khớp cấu trúc chuẩn",
            }
            for c in inspection.file_checks
        ]
    )
    st.dataframe(check_df, use_container_width=True, hide_index=True)

    # Cho phép xem trước 1 file hợp lệ
    valid_paths = [c for c in inspection.file_checks if c.status != "File lỗi" and c.sheet_name]
    if valid_paths:
        preview_item = st.selectbox(
            "Xem trước nhanh dữ liệu của 1 file",
            options=valid_paths,
            format_func=lambda c: f"{c.file_name} [{c.sheet_name}]",
            key="mod3_preview_file",
        )
        render_sheet_preview(
            preview_item.file_path,
            preview_item.sheet_name,
            header_row=header_row,
            key_prefix="mod3",
        )

    st.divider()

    # Vùng 3: Cấu hình gộp & xuất file tổng hợp
    st.subheader("3. Cấu hình gộp và đầu ra")
    col_opt1, col_opt2 = st.columns(2)
    with col_opt1:
        schema_policy = st.selectbox(
            "Cách xử lý khi có file lệch cột",
            options=list(SCHEMA_POLICIES.keys()),
            format_func=lambda k: SCHEMA_POLICIES[k],
            key="mod3_schema_policy",
        )
        skip_error_files = st.checkbox(
            "Tự động bỏ qua file lỗi / thiếu sheet và tiếp tục gộp các file hợp lệ",
            value=True,
            key="mod3_skip_errors",
        )
    with col_opt2:
        add_source_col = st.checkbox(
            "Thêm cột nguồn tên file (Nguon_File)",
            value=True,
            key="mod3_add_src_file",
        )
        source_col_name = st.text_input(
            "Tên cột nguồn dữ liệu",
            value="Nguon_File",
            disabled=not add_source_col,
            key="mod3_src_col_name",
        )
        add_sheet_col = st.checkbox(
            "Thêm cột tên sheet nguồn (Nguon_Sheet)",
            value=False,
            key="mod3_add_src_sheet",
        )

    output_filename = st.text_input(
        "Tên file Excel tổng hợp đầu ra (không cần nhập .xlsx)",
        value="TongHop_DuLieu",
        key="mod3_out_filename",
    )
    output_dir = render_output_folder_picker("mod3", "Thư mục lưu file tổng hợp")

    st.markdown("")
    run_btn = st.button("🚀 Thực hiện gộp file Excel", type="primary", use_container_width=True)

    if run_btn:
        progress_bar = st.progress(0.0, text="Đang bắt đầu gộp file...")
        status_text = st.empty()

        def on_progress(pct: float, msg: str) -> None:
            progress_bar.progress(pct, text=msg)
            status_text.caption(msg)

        res = merge_excel_files(
            file_paths=file_paths,
            output_dir=output_dir,
            merge_mode=merge_mode,
            selected_sheets=selected_sheets if selected_sheets else None,
            output_filename=output_filename,
            header_row=header_row,
            add_source_column=add_source_col,
            source_file_col_name=source_col_name.strip() or "Nguon_File",
            add_source_sheet_column=add_sheet_col,
            schema_policy=schema_policy,
            skip_error_files=skip_error_files,
            progress_callback=on_progress,
        )
        st.session_state["mod3_last_result"] = res

    last_res = st.session_state.get("mod3_last_result")
    if last_res is not None:
        st.divider()
        if not last_res.success:
            st.error(f"❌ Gộp file thất bại: {last_res.error_message}")
        else:
            if is_web_mode():
                st.success(
                    f"✅ Gộp file thành công! File tổng hợp `{last_res.output_file.name}` đã sẵn sàng để lưu về máy."
                )
            else:
                st.success(
                    f"✅ Gộp file thành công! File tổng hợp đã lưu tại: `{last_res.output_file}`"
                )
            for warn in last_res.warnings:
                st.warning(f"⚠️ {warn}")

            r1, r2, r3, r4 = st.columns(4)
            r1.metric("File đã gộp", f"{last_res.merged_files_count}/{last_res.total_input_files}")
            r2.metric("File bị bỏ qua/lỗi", last_res.skipped_files_count)
            r3.metric("Tổng dòng sau gộp", f"{last_res.total_rows_merged:,}")
            r4.metric("Số sheet kết quả", len(last_res.sheet_row_counts))

            log_df = pd.DataFrame(
                [
                    {
                        "File": log.file_name,
                        "Sheet": log.sheet_name,
                        "Số dòng đã gộp": log.rows_added,
                        "Trạng thái": log.status,
                        "Ghi chú": log.note,
                    }
                    for log in last_res.file_logs
                ]
            )
            st.dataframe(log_df, use_container_width=True, hide_index=True)

            if last_res.output_file:
                render_output_delivery(
                    output_files=[last_res.output_file],
                    key_prefix="mod3_delivery",
                    zip_basename=last_res.output_file.stem,
                    output_dir=last_res.output_dir,
                )
