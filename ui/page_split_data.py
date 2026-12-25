"""Giao diện người dùng cho MODULE 01: TÁCH DỮ LIỆU (1 sheet & đồng bộ nhiều sheet)."""

from __future__ import annotations

import pandas as pd
import streamlit as st

from core.constants import EXCEL_MAX_DATA_ROWS
from core.runtime import is_web_mode
from modules.split_data import (
    FILTER_OPERATORS,
    FilterCondition,
    find_common_columns_across_sheets,
    get_multi_sheet_unique_keys,
    get_unique_column_values,
    split_data,
    split_multi_sheet_by_common_columns,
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


def _render_single_sheet_split_tab() -> None:
    """Giao diện tách dữ liệu trên 1 sheet (4 phương thức tách)."""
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
            "Giữ nguyên định dạng gốc (màu sắc, font, viền, căn lề, độ rộng cột, chiều cao hàng, tiêu đề gộp ô)",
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

    # Hiển thị kết quả gần nhất (giữ nguyên sau khi bấm nút Mở thư mục / Tải)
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


def _render_multi_sheet_split_tab() -> None:
    """Giao diện tách đồng bộ 2 hoặc nhiều sheet cùng trường khóa thành nhiều file Excel nhỏ riêng."""
    st.info(
        "📌 **Cách hoạt động:** Chọn 1 file Excel chứa **2 sheet (hoặc nhiều hơn)** có chung 1 hoặc nhiều cột thông tin "
        "(ví dụ: `ChiNhanh`, `MaDonVi`, `PhongBan`...). Mỗi giá trị của cột chung sẽ được tách thành **1 file Excel nhỏ riêng**, "
        "bên trong file nhỏ đó chứa đầy đủ các sheet đã chọn tương ứng với giá trị đó."
    )

    st.subheader("1. Chọn file Excel gồm nhiều sheet")
    source_file = render_single_excel_picker(
        "mod1_multi", "Chọn file Excel gồm 2 hoặc nhiều sheet cần tách đồng bộ"
    )
    if not source_file:
        st.info("Vui lòng chọn file Excel (.xlsx hoặc .xlsm) chứa từ 2 sheet trở lên.")
        return

    default_header_row = int(
        st.number_input(
            "Dòng chứa tiêu đề cột mặc định (Header Row)",
            min_value=1,
            max_value=50,
            value=1,
            step=1,
            key="mod1_multi_default_header_row",
        )
    )

    inspection = inspect_and_show_file_status(source_file, header_row=default_header_row)
    if not inspection.validation.is_valid or not inspection.sheets:
        return

    if len(inspection.sheets) < 2:
        st.warning(
            "File này hiện chỉ có 1 sheet. Để tách dữ liệu trên 1 sheet, vui lòng chuyển sang tab **Tách dữ liệu trên 1 sheet**."
        )
        return

    sheet_labels = {
        s.name: f"{s.name} (~{s.estimated_rows:,} dòng, {s.estimated_cols} cột)"
        for s in inspection.sheets
    }
    selected_sheets = st.multiselect(
        "Chọn các sheet cần tách đồng bộ (mặc định chọn 2 sheet đầu tiên)",
        options=inspection.sheet_names,
        default=inspection.sheet_names[:2],
        format_func=lambda name: sheet_labels[name],
        key="mod1_multi_selected_sheets",
    )

    if len(selected_sheets) < 2:
        st.warning("Vui lòng chọn ít nhất **2 sheet** để thực hiện tách đồng bộ.")
        return

    # Tùy chọn dòng tiêu đề riêng cho từng sheet (phòng trường hợp 2 sheet có số dòng tiêu đề báo cáo khác nhau)
    header_rows_map: dict[str, int] = {s: default_header_row for s in selected_sheets}
    with st.expander("⚙️ Tùy chỉnh dòng tiêu đề riêng cho từng sheet (nếu khác nhau)", expanded=False):
        cols_h = st.columns(min(len(selected_sheets), 3))
        for idx, s_name in enumerate(selected_sheets):
            with cols_h[idx % len(cols_h)]:
                header_rows_map[s_name] = int(
                    st.number_input(
                        f"Dòng tiêu đề của '{s_name}'",
                        min_value=1,
                        max_value=50,
                        value=default_header_row,
                        step=1,
                        key=f"mod1_multi_hrow_{s_name}",
                    )
                )

    # Cho phép xem trước nhanh từng sheet đã chọn
    preview_sheet_choice = st.selectbox(
        "Chọn 1 sheet để xem nhanh dữ liệu",
        options=selected_sheets,
        key="mod1_multi_preview_choice",
    )
    render_sheet_preview(
        file_path=source_file,
        sheet_name=preview_sheet_choice,
        header_row=header_rows_map[preview_sheet_choice],
        key_prefix="mod1_multi",
    )

    st.divider()

    # Vùng 2: Tự động tìm các trường thông tin giống nhau giữa các sheet
    st.subheader("2. Chọn trường thông tin giống nhau giữa các sheet để tách")
    common_columns, sheet_headers_map = find_common_columns_across_sheets(
        file_path=source_file,
        sheet_names=selected_sheets,
        header_rows=header_rows_map,
        default_header_row=default_header_row,
    )

    if not common_columns:
        st.error(
            "❌ Không tìm thấy cột nào có tên giống nhau giữa các sheet đã chọn! "
            "Hãy kiểm tra lại số dòng tiêu đề hoặc tên cột giữa các sheet bên dưới:"
        )
        col_compare_df = pd.DataFrame(
            [
                {"Sheet": s_name, "Các cột tìm thấy": ", ".join(cols) or "(Không có cột)"}
                for s_name, cols in sheet_headers_map.items()
            ]
        )
        st.dataframe(col_compare_df, use_container_width=True, hide_index=True)
        return

    st.success(
        f"Đã tìm thấy **{len(common_columns)}** trường thông tin giống nhau trên cả {len(selected_sheets)} sheet: "
        + ", ".join(f"`{c}`" for c in common_columns)
    )

    split_columns = st.multiselect(
        "Chọn 1 hoặc nhiều trường thông tin chung dùng làm khóa tách",
        options=common_columns,
        default=common_columns[:1],
        key="mod1_multi_split_cols",
        help="Nếu chọn 1 cột (ví dụ: ChiNhanh), mỗi chi nhánh sẽ ra 1 file Excel gồm đủ các sheet. Nếu chọn nhiều cột, mỗi tổ hợp giá trị sẽ ra 1 file riêng.",
    )
    if not split_columns:
        st.warning("Vui lòng chọn ít nhất 1 trường thông tin chung để tách.")
        return

    c_opt1, c_opt2 = st.columns(2)
    with c_opt1:
        keep_empty_sheets = st.checkbox(
            "Giữ đủ tất cả các sheet trong mỗi file nhỏ (kể cả khi 1 sheet không có dòng phát sinh)",
            value=True,
            key="mod1_multi_keep_empty",
            help="Nếu một giá trị có ở Sheet 1 nhưng không có ở Sheet 2, Sheet 2 vẫn được giữ lại với đầy đủ dòng tiêu đề.",
        )
    with c_opt2:
        case_insensitive = st.checkbox(
            "Không phân biệt chữ HOA / thường khi khớp giá trị giữa các sheet",
            value=False,
            key="mod1_multi_case_insensitive",
            help="Ví dụ 'Hà Nội' ở Sheet 1 sẽ tự khớp với 'HÀ NỘI' ở Sheet 2.",
        )

    # Tùy chọn tách tất cả hay chỉ chọn lọc 1 số giá trị
    filter_mode = st.radio(
        "Phạm vi giá trị cần xuất",
        options=["Tách toàn bộ các giá trị xuất hiện trong các sheet", "Chỉ tách một số giá trị được chọn"],
        horizontal=True,
        key="mod1_multi_filter_mode",
    )

    selected_keys: list[str] | None = None
    include_remaining = False
    if filter_mode.startswith("Chỉ tách"):
        cache_key = (
            f"mod1_multi_keys_{source_file}_{'_'.join(selected_sheets)}_"
            f"{'_'.join(split_columns)}_{tuple(header_rows_map.items())}"
        )
        if st.button("🔄 Tải danh sách giá trị chung từ các sheet", key="mod1_multi_load_keys") or (
            cache_key in st.session_state
        ):
            if cache_key not in st.session_state:
                with st.spinner("Đang tổng hợp danh sách giá trị khóa chung..."):
                    try:
                        keys_list, total_k = get_multi_sheet_unique_keys(
                            file_path=source_file,
                            sheet_names=selected_sheets,
                            split_columns=split_columns,
                            header_rows=header_rows_map,
                            default_header_row=default_header_row,
                        )
                        st.session_state[cache_key] = (keys_list, total_k)
                    except Exception as exc:
                        st.error(f"Không thể đọc danh sách giá trị khóa: {exc}")
                        st.session_state[cache_key] = ([], 0)

            keys_list, total_k = st.session_state[cache_key]
            if total_k > len(keys_list):
                st.warning(
                    f"Tìm thấy {total_k:,} giá trị duy nhất; đang hiển thị {len(keys_list):,} giá trị đầu tiên."
                )
            selected_keys = st.multiselect(
                "Chọn các giá trị muốn tách ra file riêng",
                options=keys_list,
                key="mod1_multi_selected_keys",
            )
            include_remaining = st.checkbox(
                "Xuất thêm file 'ConLai.xlsx' chứa các dòng chưa chọn (giúp đối chiếu đủ 100% số dòng)",
                value=True,
                key="mod1_multi_include_rem",
            )
        else:
            st.info("Bấm nút **Tải danh sách giá trị chung từ các sheet** để chọn lọc các nhóm cần xuất.")

    st.divider()

    # Vùng 3: Quy tắc đặt tên file & lưu đầu ra
    st.subheader("3. Quy tắc tên file nhỏ đầu ra")
    col_n1, col_n2 = st.columns(2)
    with col_n1:
        naming_pattern = st.text_input(
            "Quy tắc tên file đầu ra (không cần nhập .xlsx)",
            value="{key}",
            key="mod1_multi_naming",
            help="Biến hỗ trợ: {key} = giá trị trường tách, {prefix} = tiền tố, {workbook} = tên file gốc, {index} = số thứ tự (01, 02...), {date} = YYYYMMDD.",
        )
        st.caption(
            "Biến mẫu: `{key}`, `{prefix}`, `{workbook}`, `{index}`, `{date}` — Ví dụ: `{prefix}_{key}` hoặc `{index}_{key}`"
        )
    with col_n2:
        file_prefix = st.text_input(
            "Tiền tố tên file (tùy chọn, dùng với {prefix})",
            value="",
            placeholder="Ví dụ: BaoCao_T12",
            key="mod1_multi_prefix",
        )
        preserve_format = st.checkbox(
            "Giữ nguyên định dạng gốc từng sheet (màu sắc, font, viền, căn lề, độ rộng cột, chiều cao hàng, gộp ô)",
            value=True,
            key="mod1_multi_preserve_fmt",
        )

    output_dir = render_output_folder_picker("mod1_multi", "Thư mục lưu các file Excel nhỏ sau tách")

    st.markdown("")
    run_multi_btn = st.button(
        f"🚀 Tách đồng bộ {len(selected_sheets)} sheet thành từng file Excel riêng",
        type="primary",
        use_container_width=True,
        key="mod1_multi_run_btn",
    )

    if run_multi_btn:
        progress_bar = st.progress(0.0, text="Đang bắt đầu tách đồng bộ nhiều sheet...")
        status_text = st.empty()

        def on_progress(pct: float, msg: str) -> None:
            progress_bar.progress(pct, text=msg)
            status_text.caption(msg)

        effective_pattern = naming_pattern.strip()
        if file_prefix.strip() and "{prefix}" not in effective_pattern:
            effective_pattern = f"{{prefix}}_{effective_pattern or '{key}'}"

        res = split_multi_sheet_by_common_columns(
            file_path=source_file,
            sheet_names=selected_sheets,
            split_columns=split_columns,
            output_dir=output_dir,
            header_rows=header_rows_map,
            default_header_row=default_header_row,
            selected_keys=selected_keys if filter_mode.startswith("Chỉ tách") else None,
            include_remaining=include_remaining,
            keep_empty_sheets=keep_empty_sheets,
            case_insensitive=case_insensitive,
            naming_pattern=effective_pattern,
            file_prefix=file_prefix,
            preserve_format=preserve_format,
            progress_callback=on_progress,
        )
        st.session_state["mod1_multi_last_result"] = res

    # Hiển thị kết quả & bảng đối chiếu từng sheet
    last_res = st.session_state.get("mod1_multi_last_result")
    if last_res is not None:
        st.divider()
        if not last_res.success:
            st.error(f"❌ Tách đồng bộ nhiều sheet thất bại: {last_res.error_message}")
        else:
            if is_web_mode():
                st.success(
                    f"✅ Tách đồng bộ thành công! Đã tạo **{len(last_res.output_files)}** file Excel nhỏ "
                    f"(mỗi file gồm các sheet tương ứng). Hãy chọn thư mục lưu về máy bên dưới."
                )
            else:
                st.success(
                    f"✅ Tách đồng bộ thành công! Đã tạo **{len(last_res.output_files)}** file Excel nhỏ tại: `{last_res.output_dir}`"
                )

            for warn in last_res.warnings:
                st.warning(f"⚠️ {warn}")

            # Bảng đối chiếu tổng số dòng đầu vào vs đầu ra cho từng sheet
            reconcile_rows = []
            for s_name, in_cnt in last_res.input_sheet_rows.items():
                out_cnt = last_res.output_sheet_rows.get(s_name, 0)
                diff = out_cnt - in_cnt
                reconcile_rows.append(
                    {
                        "Tên sheet": s_name,
                        "Số dòng đầu vào": in_cnt,
                        "Tổng dòng đầu ra": out_cnt,
                        "Chênh lệch": diff,
                        "Đối chiếu": "✅ Khớp 100%" if diff == 0 else f"Chênh {diff:+,} dòng",
                    }
                )
            st.markdown("#### ⚖️ Đối chiếu số dòng từng sheet (Đầu vào vs Đầu ra)")
            st.dataframe(pd.DataFrame(reconcile_rows), use_container_width=True, hide_index=True)

            # Bảng chi tiết từng file Excel nhỏ đã tạo
            detail_rows = []
            all_sheet_cols = list(last_res.input_sheet_rows.keys())
            for item in last_res.file_summaries:
                row_entry: dict[str, object] = {
                    "Giá trị khóa tách": item.group_key,
                    "File Excel đầu ra": item.output_file.name,
                }
                for s_name in all_sheet_cols:
                    row_entry[f"Sheet [{s_name}]"] = item.sheet_row_counts.get(s_name, 0)
                row_entry["Tổng dòng"] = item.total_rows
                detail_rows.append(row_entry)

            st.markdown("#### 📋 Chi tiết từng file Excel nhỏ đã tạo")
            st.dataframe(pd.DataFrame(detail_rows), use_container_width=True, hide_index=True)

            render_output_delivery(
                output_files=last_res.output_files,
                key_prefix="mod1_multi_delivery",
                zip_basename=f"TachNhieuSheet_{source_file.stem}",
                output_dir=last_res.output_dir,
            )


def render_split_data_page() -> None:
    """Hiển thị toàn bộ giao diện Module 01: Tách dữ liệu."""
    render_page_header(
        "✂️ MODULE 01: TÁCH DỮ LIỆU EXCEL",
        "Tách dữ liệu trên 1 sheet hoặc tách đồng bộ nhiều sheet (2+ sheet có chung trường thông tin) thành từng file Excel nhỏ riêng biệt.",
    )

    tab_single, tab_multi = st.tabs(
        [
            "📄 Tách dữ liệu trên 1 sheet",
            "📚 Tách đồng bộ nhiều sheet (2+ sheet → nhiều file)",
        ]
    )

    with tab_single:
        _render_single_sheet_split_tab()

    with tab_multi:
        _render_multi_sheet_split_tab()
