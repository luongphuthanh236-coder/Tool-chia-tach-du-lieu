"""Giao diện người dùng cho MODULE 01: TÁCH DỮ LIỆU."""

from __future__ import annotations

import pandas as pd
import streamlit as st

from core.constants import EXCEL_MAX_DATA_ROWS
from core.runtime import is_web_mode
from modules.split_data import (
    FILTER_OPERATORS,
    FilterCondition,
    get_unique_column_values,
    split_data,
)
from ui.components import (
    inspect_and_show_file_status,
    render_output_folder_picker,
    render_page_header,
    render_sheet_preview,
    render_single_excel_picker,
)
from ui.save_picker import render_output_delivery

SPLIT_MODES = {
    "by_column": "1. Tách theo giá trị của một cột",
    "by_row_count": "2. Tách theo số lượng dòng",
    "by_selected_values": "3. Tách theo danh sách giá trị được chọn",
    "by_conditions": "4. Tách theo nhiều điều kiện lọc",
}


def render_split_data_page() -> None:
    """Hiển thị toàn bộ giao diện Module 01: Tách dữ liệu."""
    render_page_header(
        "✂️ MODULE 01: TÁCH DỮ LIỆU EXCEL",
        "Tách dữ liệu từ một sheet Excel theo giá trị cột, số lượng dòng, danh sách giá trị chọn lọc hoặc nhiều điều kiện lọc nâng cao.",
    )

    # Vùng 1: Chọn file nguồn & cấu hình sheet
    st.subheader("1. Chọn file nguồn và sheet dữ liệu")
    source_file = render_single_excel_picker("mod1", "Chọn file Excel cần tách dữ liệu")
    if not source_file:
        st.info("Vui lòng chọn một file Excel (.xlsx hoặc .xlsm) để bắt đầu.")
        return

    header_row = st.number_input(
        "Dòng chứa tiêu đề cột (Header Row)",
        min_value=1,
        max_value=50,
        value=1,
        step=1,
        key="mod1_header_row",
        help="Mặc định là dòng 1. Nếu file có dòng tiêu đề báo cáo phía trên, hãy nhập đúng số thứ tự dòng chứa tên cột.",
    )

    inspection = inspect_and_show_file_status(source_file, header_row=int(header_row))
    if not inspection.validation.is_valid or not inspection.sheets:
        if inspection.validation.is_valid:
            st.warning("File Excel không chứa sheet nào.")
        return

    sheet_options = {
        s.name: f"{s.name} (~{s.estimated_rows:,} dòng, {s.estimated_cols} cột)"
        for s in inspection.sheets
    }
    selected_sheet = st.selectbox(
        "Chọn sheet cần tách",
        options=list(sheet_options.keys()),
        format_func=lambda name: sheet_options[name],
        key="mod1_selected_sheet",
    )

    sheet_meta = next(s for s in inspection.sheets if s.name == selected_sheet)
    df_preview = render_sheet_preview(
        file_path=source_file,
        sheet_name=selected_sheet,
        header_row=int(header_row),
        key_prefix="mod1",
    )

    columns = (
        list(df_preview.columns)
        if df_preview is not None and not df_preview.empty
        else sheet_meta.headers
    )
    if not columns:
        st.warning("Sheet được chọn không có cột tiêu đề hợp lệ.")
        return

    st.divider()

    # Vùng 2: Cấu hình tham số tách
    st.subheader("2. Cấu hình quy tắc tách dữ liệu")
    mode = st.selectbox(
        "Chọn phương thức tách",
        options=list(SPLIT_MODES.keys()),
        format_func=lambda k: SPLIT_MODES[k],
        key="mod1_split_mode",
    )

    column_name: str | None = None
    rows_per_chunk: int = 1000
    selected_values: list[str] = []
    combine_selected: bool = False
    conditions: list[FilterCondition] = []
    condition_logic = "AND"
    include_remaining: bool = False

    if mode == "by_column":
        column_name = st.selectbox(
            "Chọn cột dùng để phân nhóm tách",
            options=columns,
            key="mod1_by_col_name",
        )
        st.caption(
            "Mỗi giá trị khác nhau trong cột này sẽ được tách thành một file hoặc một sheet riêng biệt."
        )

    elif mode == "by_row_count":
        rows_per_chunk = int(
            st.number_input(
                "Số lượng dòng tối đa cho mỗi phần",
                min_value=1,
                max_value=EXCEL_MAX_DATA_ROWS,
                value=1000,
                step=100,
                key="mod1_rows_per_chunk",
            )
        )
        st.caption(
            f"Giới hạn an toàn tối đa của Excel: {EXCEL_MAX_DATA_ROWS:,} dòng dữ liệu/sheet (cộng 1 dòng tiêu đề)."
        )

    elif mode == "by_selected_values":
        column_name = st.selectbox(
            "Chọn cột chứa giá trị cần lọc",
            options=columns,
            key="mod1_sel_val_col",
        )
        cache_key = f"mod1_unique_{source_file}_{selected_sheet}_{header_row}_{column_name}"
        if st.button("🔄 Tải danh sách giá trị của cột", key="mod1_load_vals") or (
            cache_key in st.session_state
        ):
            if cache_key not in st.session_state:
                with st.spinner("Đang đọc danh sách giá trị duy nhất của cột..."):
                    try:
                        vals, total_u = get_unique_column_values(
                            source_file, selected_sheet, column_name, header_row=int(header_row)
                        )
                        st.session_state[cache_key] = (vals, total_u)
                    except Exception as exc:
                        st.error(f"Không thể đọc giá trị cột: {exc}")
                        st.session_state[cache_key] = ([], 0)

            vals, total_u = st.session_state[cache_key]
            if total_u > len(vals):
                st.warning(
                    f"Cột có {total_u:,} giá trị duy nhất; đang hiển thị {len(vals):,} giá trị đầu tiên."
                )
            selected_values = st.multiselect(
                "Chọn các giá trị muốn tách",
                options=vals,
                key="mod1_multiselect_vals",
            )
            c_opt1, c_opt2 = st.columns(2)
            with c_opt1:
                combine_selected = st.checkbox(
                    "Gộp tất cả giá trị đã chọn vào 1 nhóm chung",
                    value=False,
                    key="mod1_combine_sel",
                )
            with c_opt2:
                include_remaining = st.checkbox(
                    "Xuất thêm nhóm 'ConLai' cho các dòng không được chọn",
                    value=True,
                    key="mod1_include_rem_sel",
                )
        else:
            st.info("Bấm nút **Tải danh sách giá trị của cột** để xem và chọn các giá trị muốn tách.")

    elif mode == "by_conditions":
        c_logic, c_count = st.columns([2, 1])
        with c_logic:
            condition_logic = st.radio(
                "Kết hợp nhiều điều kiện theo",
                options=["AND", "OR"],
                format_func=lambda x: "VÀ (AND - Thỏa mãn tất cả điều kiện)"
                if x == "AND"
                else "HOẶC (OR - Thỏa mãn ít nhất 1 điều kiện)",
                horizontal=True,
                key="mod1_cond_logic",
            )
        with c_count:
            num_conds = int(
                st.number_input(
                    "Số lượng điều kiện lọc",
                    min_value=1,
                    max_value=8,
                    value=2,
                    step=1,
                    key="mod1_num_conds",
                )
            )

        for idx in range(num_conds):
            col1, col2, col3 = st.columns([2, 2, 2])
            with col1:
                c_col = st.selectbox(
                    f"Cột điều kiện #{idx + 1}",
                    options=columns,
                    key=f"mod1_cond_col_{idx}",
                )
            with col2:
                c_op = st.selectbox(
                    f"Phép so sánh #{idx + 1}",
                    options=list(FILTER_OPERATORS.keys()),
                    format_func=lambda k: FILTER_OPERATORS[k],
                    key=f"mod1_cond_op_{idx}",
                )
            with col3:
                needs_val = c_op not in {"is_empty", "not_empty"}
                c_val = st.text_input(
                    f"Giá trị so sánh #{idx + 1}",
                    disabled=not needs_val,
                    placeholder="Nhập giá trị cần lọc..." if needs_val else "(Không cần nhập)",
                    key=f"mod1_cond_val_{idx}",
                )
            conditions.append(
                FilterCondition(column=c_col, operator=c_op, value=c_val if needs_val else "")
            )

        include_remaining = st.checkbox(
            "Xuất thêm nhóm 'Khong_Thoa_Dieu_Kien' (giúp đối chiếu đủ 100% số dòng gốc)",
            value=True,
            key="mod1_include_rem_cond",
        )

    st.divider()

    # Vùng 3: Tùy chọn xuất kết quả
    st.subheader("3. Tùy chọn đầu ra")
    col_out1, col_out2 = st.columns(2)
    with col_out1:
        output_mode = st.radio(
            "Hình thức xuất kết quả",
            options=["multiple_files", "multiple_sheets"],
            format_func=lambda m: "Xuất thành nhiều file Excel riêng (.xlsx)"
            if m == "multiple_files"
            else "Xuất thành nhiều sheet trong 1 file Excel",
            key="mod1_output_mode",
        )
    with col_out2:
        file_prefix = st.text_input(
            "Tiền tố tên file đầu ra (tùy chọn)",
            value="",
            placeholder="Ví dụ: BaoCao_T11 (để trống dùng tên nhóm)",
            key="mod1_file_prefix",
        )
        preserve_format = st.checkbox(
            "Giữ tiêu đề, độ rộng cột và định dạng số/ngày từ file gốc",
            value=True,
            key="mod1_preserve_fmt",
        )

    output_dir = render_output_folder_picker("mod1", "Thư mục lưu kết quả tách dữ liệu")

    st.markdown("")
    run_btn = st.button("🚀 Thực hiện tách dữ liệu", type="primary", use_container_width=True)

    if run_btn:
        progress_bar = st.progress(0.0, text="Đang chuẩn bị xử lý...")
        status_text = st.empty()

        def on_progress(pct: float, msg: str) -> None:
            progress_bar.progress(pct, text=msg)
            status_text.caption(msg)

        res = split_data(
            file_path=source_file,
            sheet_name=selected_sheet,
            mode=mode,
            output_dir=output_dir,
            output_mode=output_mode,
            header_row=int(header_row),
            column_name=column_name,
            rows_per_chunk=rows_per_chunk,
            selected_values=selected_values,
            combine_selected_values=combine_selected,
            conditions=conditions,
            condition_logic=condition_logic,
            include_remaining=include_remaining,
            file_prefix=file_prefix,
            preserve_format=preserve_format,
            progress_callback=on_progress,
        )
        st.session_state["mod1_last_result"] = res

    # Hiển thị kết quả gần nhất (giữ nguyên sau khi bấm nút Mở thư mục)
    last_res = st.session_state.get("mod1_last_result")
    if last_res is not None:
        st.divider()
        if not last_res.success:
            st.error(f"❌ Tách dữ liệu thất bại: {last_res.error_message}")
        else:
            if is_web_mode():
                st.success(
                    f"✅ Tách dữ liệu thành công! Đã tạo **{len(last_res.groups)}** nhóm "
                    f"({len(last_res.output_files)} file Excel). Hãy chọn đường dẫn lưu về máy bên dưới."
                )
            else:
                st.success(
                    f"✅ Tách dữ liệu thành công! Đã tạo **{len(last_res.groups)}** nhóm "
                    f"({len(last_res.output_files)} file Excel) tại: `{last_res.output_dir}`"
                )
            for warn in last_res.warnings:
                st.warning(f"⚠️ {warn}")

            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Số dòng đầu vào", f"{last_res.input_rows:,}")
            m2.metric("Tổng dòng đầu ra", f"{last_res.total_output_rows:,}")
            diff = last_res.total_output_rows - last_res.input_rows
            m3.metric("Chênh lệch dòng", f"{diff:+,}")
            m4.metric("Engine đọc", last_res.engine_used.upper())

            summary_df = pd.DataFrame(
                [
                    {
                        "Tên nhóm": g.group_name,
                        "Số dòng": g.row_count,
                        "Đầu ra": g.output_target,
                    }
                    for g in last_res.groups
                ]
            )
            st.dataframe(summary_df, use_container_width=True, hide_index=True)

            render_output_delivery(
                output_files=last_res.output_files,
                key_prefix="mod1_delivery",
                zip_basename=f"TachDuLieu_{source_file.stem}",
                output_dir=last_res.output_dir,
            )
