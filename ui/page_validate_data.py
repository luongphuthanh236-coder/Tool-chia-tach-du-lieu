"""Giao diện người dùng cho MODULE 04: KIỂM TRA DỮ LIỆU."""

from __future__ import annotations

import pandas as pd
import streamlit as st

from core.excel_io import read_sheet_headers
from core.runtime import is_web_mode
from modules.validate_data import (
    analyze_sheet_data,
    export_validation_report,
    reconcile_input_output,
)
from ui.components import (
    inspect_and_show_file_status,
    render_multi_excel_picker,
    render_output_folder_picker,
    render_page_header,
    render_sheet_preview,
    render_single_excel_picker,
)
from ui.save_picker import render_output_delivery


def render_validate_data_page() -> None:
    """Hiển thị giao diện Module 04: Kiểm tra và đối chiếu dữ liệu."""
    render_page_header(
        "✅ MODULE 04: KIỂM TRA & ĐỐI CHIẾU DỮ LIỆU",
        "Đếm dòng, phát hiện dòng trùng lặp, dòng trống, thiếu cột, đối chiếu số lượng đầu vào - đầu ra và xuất báo cáo kiểm tra ra Excel.",
    )

    tab_quality, tab_reconcile = st.tabs(
        [
            "🔍 Kiểm tra chất lượng dữ liệu (Trùng lặp • Trống • Thiếu cột)",
            "⚖️ Đối chiếu số lượng Đầu vào & Đầu ra",
        ]
    )

    # ==================== TAB 1: KIỂM TRA CHẤT LƯỢNG ====================
    with tab_quality:
        st.subheader("1. Chọn file và sheet cần kiểm tra")
        source_file = render_single_excel_picker("mod4", "Chọn file Excel cần kiểm tra")

        if source_file:
            header_row = int(
                st.number_input(
                    "Dòng chứa tiêu đề cột (Header Row)",
                    min_value=1,
                    max_value=50,
                    value=1,
                    step=1,
                    key="mod4_header_row",
                )
            )
            inspection = inspect_and_show_file_status(source_file, header_row=header_row)
            if inspection.validation.is_valid and inspection.sheets:
                selected_sheet = st.selectbox(
                    "Chọn sheet cần kiểm tra",
                    options=inspection.sheet_names,
                    key="mod4_selected_sheet",
                )
                df_prev = render_sheet_preview(
                    source_file, selected_sheet, header_row=header_row, key_prefix="mod4"
                )
                sheet_meta = next(s for s in inspection.sheets if s.name == selected_sheet)
                columns = (
                    list(df_prev.columns)
                    if df_prev is not None and not df_prev.empty
                    else sheet_meta.headers
                )

                st.divider()
                st.subheader("2. Cấu hình tiêu chí kiểm tra")

                dup_cols = st.multiselect(
                    "Chọn cột khóa kiểm tra trùng lặp (để trống = kiểm tra trùng toàn bộ dòng)",
                    options=columns,
                    key="mod4_dup_cols",
                )

                col_exp_mode = st.radio(
                    "Kiểm tra thiếu cột so với",
                    options=[
                        "Không kiểm tra thiếu cột",
                        "Nhập tay danh sách cột bắt buộc",
                        "Lấy danh sách cột chuẩn từ một file mẫu",
                    ],
                    horizontal=True,
                    key="mod4_exp_mode",
                )

                expected_cols: list[str] = []
                if col_exp_mode == "Nhập tay danh sách cột bắt buộc":
                    raw_expected = st.text_area(
                        "Nhập tên các cột chuẩn (ngăn cách bằng dấu phẩy hoặc xuống dòng)",
                        placeholder="Ví dụ: MaKH, HoTen, ChiNhanh, DoanhThu",
                        key="mod4_expected_text",
                    )
                    expected_cols = [
                        item.strip()
                        for part in raw_expected.splitlines()
                        for item in part.split(",")
                        if item.strip()
                    ]
                elif col_exp_mode == "Lấy danh sách cột chuẩn từ một file mẫu":
                    template_file = render_single_excel_picker(
                        "mod4_tpl", "Chọn file Excel mẫu chứa cấu trúc cột chuẩn"
                    )
                    if template_file:
                        tpl_insp = inspect_and_show_file_status(template_file, header_row=header_row)
                        if tpl_insp.validation.is_valid and tpl_insp.sheets:
                            tpl_sheet = st.selectbox(
                                "Chọn sheet chuẩn trong file mẫu",
                                options=tpl_insp.sheet_names,
                                key="mod4_tpl_sheet",
                            )
                            expected_cols = read_sheet_headers(
                                template_file, tpl_sheet, header_row=header_row
                            )
                            st.caption(
                                f"Đã tải **{len(expected_cols)}** cột chuẩn: "
                                + ", ".join(f"`{c}`" for c in expected_cols)
                            )

                st.markdown("")
                if st.button("🔎 Chạy kiểm tra dữ liệu", type="primary", use_container_width=True):
                    progress_bar = st.progress(0.0, text="Đang phân tích dữ liệu...")
                    status_text = st.empty()

                    def on_progress(pct: float, msg: str) -> None:
                        progress_bar.progress(pct, text=msg)
                        status_text.caption(msg)

                    report = analyze_sheet_data(
                        file_path=source_file,
                        sheet_name=selected_sheet,
                        header_row=header_row,
                        duplicate_key_columns=dup_cols or None,
                        expected_columns=expected_cols or None,
                        progress_callback=on_progress,
                    )
                    # Gắn thêm kết quả đối chiếu gần nhất nếu có
                    if "mod4_last_reconciliation" in st.session_state:
                        report.reconciliation = st.session_state["mod4_last_reconciliation"]
                    st.session_state["mod4_last_report"] = report

        # Hiển thị kết quả kiểm tra
        last_report = st.session_state.get("mod4_last_report")
        if last_report is not None:
            st.divider()
            if not last_report.success:
                st.error(f"❌ Kiểm tra thất bại: {last_report.error_message}")
            else:
                st.success("✅ Đã hoàn tất kiểm tra chất lượng dữ liệu.")
                k1, k2, k3, k4, k5 = st.columns(5)
                k1.metric("Tổng dòng", f"{last_report.total_rows:,}")
                k2.metric("Dòng có dữ liệu", f"{last_report.non_empty_rows:,}")
                k3.metric("Dòng trống", f"{last_report.empty_row_count:,}")
                k4.metric("Dòng trùng lặp", f"{last_report.duplicate_row_count:,}")
                k5.metric("Cột bị thiếu", f"{len(last_report.missing_columns):,}")

                if last_report.missing_columns:
                    st.error(
                        "❌ **Phát hiện thiếu cột so với chuẩn:** "
                        + ", ".join(f"`{c}`" for c in last_report.missing_columns)
                    )
                elif last_report.expected_columns:
                    st.success("✅ Đủ 100% các cột bắt buộc theo danh sách chuẩn.")

                if last_report.extra_columns:
                    st.info(
                        "ℹ️ **Cột phát sinh ngoài danh sách chuẩn:** "
                        + ", ".join(f"`{c}`" for c in last_report.extra_columns)
                    )

                with st.expander("📊 Thống kê ô trống và giá trị duy nhất theo từng cột", expanded=True):
                    stat_df = pd.DataFrame(
                        [
                            {
                                "Tên cột": s.column_name,
                                "Ô có dữ liệu": s.non_empty_count,
                                "Ô trống": s.empty_count,
                                "Tỷ lệ trống (%)": s.empty_rate_pct,
                                "Giá trị duy nhất": s.unique_count,
                            }
                            for s in last_report.column_stats
                        ]
                    )
                    st.dataframe(stat_df, use_container_width=True, hide_index=True)

                with st.expander(
                    f"🔁 Chi tiết dòng trùng lặp ({last_report.duplicate_row_count:,} dòng)",
                    expanded=last_report.duplicate_row_count > 0,
                ):
                    if last_report.duplicate_rows_df.empty:
                        st.info("Không phát hiện dòng dữ liệu trùng lặp.")
                    else:
                        st.dataframe(
                            last_report.duplicate_rows_df.head(500),
                            use_container_width=True,
                            hide_index=True,
                        )
                        if len(last_report.duplicate_rows_df) > 500:
                            st.caption("Đang hiển thị 500 dòng trùng đầu tiên. Xuất báo cáo Excel để xem đầy đủ.")

                with st.expander(
                    f"⬜ Danh sách dòng trống hoàn toàn ({last_report.empty_row_count:,} dòng)",
                    expanded=False,
                ):
                    if not last_report.empty_row_excel_indices:
                        st.info("Không có dòng trống hoàn toàn.")
                    else:
                        st.write(
                            "Các dòng trống tại vị trí dòng Excel: "
                            + ", ".join(str(i) for i in last_report.empty_row_excel_indices[:200])
                        )

                st.divider()
                st.subheader("3. Xuất báo cáo kiểm tra ra Excel")
                report_name = st.text_input(
                    "Tên file báo cáo kiểm tra (không cần nhập .xlsx)",
                    value="BaoCao_KiemTra_DuLieu",
                    key="mod4_report_name",
                )
                out_dir = render_output_folder_picker("mod4_export", "Thư mục lưu báo cáo kiểm tra")
                if st.button("📥 Xuất báo cáo kiểm tra (.xlsx)", key="mod4_export_btn"):
                    try:
                        # Cập nhật đối chiếu mới nhất trước khi xuất
                        if "mod4_last_reconciliation" in st.session_state:
                            last_report.reconciliation = st.session_state["mod4_last_reconciliation"]
                        report_path = export_validation_report(
                            last_report,
                            output_dir=out_dir,
                            filename_prefix=report_name.strip() or "BaoCao_KiemTra_DuLieu",
                        )
                        st.session_state["mod4_exported_path"] = report_path
                    except Exception as exc:
                        st.error(f"Không thể xuất báo cáo: {exc}")

                exported_path = st.session_state.get("mod4_exported_path")
                if exported_path and exported_path.exists():
                    if is_web_mode():
                        st.success(f"✅ Báo cáo kiểm tra `{exported_path.name}` đã sẵn sàng để lưu về máy.")
                    else:
                        st.success(f"✅ Đã xuất báo cáo kiểm tra tại: `{exported_path}`")
                    render_output_delivery(
                        output_files=[exported_path],
                        key_prefix="mod4_quality_delivery",
                        zip_basename=exported_path.stem,
                        output_dir=exported_path.parent,
                    )

    # ==================== TAB 2: ĐỐI CHIẾU ĐẦU VÀO & ĐẦU RA ====================
    with tab_reconcile:
        st.subheader("1. Chọn dữ liệu ĐẦU VÀO (trước xử lý)")
        input_files = render_multi_excel_picker("mod4_rec_in")

        st.divider()
        st.subheader("2. Chọn dữ liệu ĐẦU RA (sau khi tách / gộp)")
        output_files = render_multi_excel_picker("mod4_rec_out")

        c_rec1, c_rec2 = st.columns(2)
        with c_rec1:
            rec_header_row = int(
                st.number_input(
                    "Dòng tiêu đề cột",
                    min_value=1,
                    max_value=50,
                    value=1,
                    step=1,
                    key="mod4_rec_header_row",
                )
            )
        with c_rec2:
            skip_empty = st.checkbox(
                "Không tính dòng trống hoàn toàn khi đếm",
                value=False,
                key="mod4_rec_skip_empty",
            )

        if st.button("⚖️ Thực hiện đối chiếu Đầu vào - Đầu ra", type="primary", use_container_width=True):
            if not input_files or not output_files:
                st.warning("Vui lòng chọn đầy đủ cả file ĐẦU VÀO và file ĐẦU RA để đối chiếu.")
            else:
                with st.spinner("Đang đếm dòng và đối chiếu cấu trúc cột (chế độ tiết kiệm RAM)..."):
                    rec = reconcile_input_output(
                        input_files=input_files,
                        output_files=output_files,
                        header_row=rec_header_row,
                        skip_empty_rows=skip_empty,
                    )
                    st.session_state["mod4_last_reconciliation"] = rec

        last_rec = st.session_state.get("mod4_last_reconciliation")
        if last_rec is not None:
            st.divider()
            if last_rec.is_matched:
                st.success(f"✅ {last_rec.notes[0]}")
            else:
                st.error(f"⚠️ {last_rec.notes[0]}")

            c1, c2, c3 = st.columns(3)
            c1.metric("Tổng dòng ĐẦU VÀO", f"{last_rec.input_total_rows:,}")
            c2.metric("Tổng dòng ĐẦU RA", f"{last_rec.output_total_rows:,}")
            c3.metric("Chênh lệch (Ra - Vào)", f"{last_rec.difference:+,}")

            rec_df = pd.DataFrame(
                [
                    {
                        "Vai trò": item.role,
                        "File": item.file_name,
                        "Sheet": item.sheet_name,
                        "Số dòng dữ liệu": item.row_count,
                        "Số cột": item.col_count,
                        "Cột thiếu so với đầu vào": ", ".join(item.missing_cols_vs_input) or "-",
                        "Trạng thái": item.status,
                    }
                    for item in last_rec.items
                ]
            )
            st.dataframe(rec_df, use_container_width=True, hide_index=True)

            out_dir_rec = render_output_folder_picker("mod4_rec_export", "Thư mục lưu báo cáo đối chiếu")
            if st.button("📥 Xuất báo cáo đối chiếu (.xlsx)", key="mod4_rec_export_btn"):
                from modules.validate_data import DataValidationReport

                rec_report = DataValidationReport(
                    success=True,
                    sheet_name="DoiChieu_VaoRa",
                    reconciliation=last_rec,
                )
                saved = export_validation_report(
                    rec_report,
                    output_dir=out_dir_rec,
                    filename_prefix="BaoCao_DoiChieu_VaoRa",
                )
                st.session_state["mod4_rec_exported_path"] = saved

            rec_saved = st.session_state.get("mod4_rec_exported_path")
            if rec_saved and rec_saved.exists():
                if is_web_mode():
                    st.success(f"✅ Báo cáo đối chiếu `{rec_saved.name}` đã sẵn sàng để lưu về máy.")
                else:
                    st.success(f"✅ Đã xuất báo cáo đối chiếu tại: `{rec_saved}`")
                render_output_delivery(
                    output_files=[rec_saved],
                    key_prefix="mod4_rec_delivery",
                    zip_basename=rec_saved.stem,
                    output_dir=rec_saved.parent,
                )
