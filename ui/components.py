"""Các thành phần giao diện dùng chung hỗ trợ cả chế độ Web (ngoài mạng) và Local (cục bộ)."""

from __future__ import annotations

import hashlib
import uuid
from pathlib import Path

import pandas as pd
import streamlit as st

from core.constants import DEFAULT_OUTPUT_DIR, DEFAULT_PREVIEW_ROWS, SUPPORTED_EXTENSIONS
from core.excel_io import preview_sheet
from core.file_utils import (
    list_excel_files_in_folder,
    open_folder_in_explorer,
    pick_excel_file_dialog,
    pick_folder_dialog,
    pick_multiple_excel_files_dialog,
)
from core.runtime import (
    cleanup_expired_sessions,
    extract_excel_files_from_zip,
    get_session_output_dir,
    get_session_upload_dir,
    is_web_mode,
)
from core.validators import WorkbookInspectionResult, inspect_workbook


def get_or_create_session_id() -> str:
    """Lấy hoặc khởi tạo mã phiên duy nhất cho người dùng hiện tại (cô lập dữ liệu giữa các user)."""
    if "session_id" not in st.session_state:
        cleanup_expired_sessions()
        st.session_state["session_id"] = uuid.uuid4().hex
    return st.session_state["session_id"]


def render_page_header(title: str, subtitle: str) -> None:
    """Hiển thị banner tiêu đề cho từng module."""
    st.markdown(
        f"""
        <div class="toolkit-header">
            <h1>{title}</h1>
            <p>{subtitle}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def _save_uploaded_to_session(uploaded_file) -> Path:
    """Lưu file tải lên vào thư mục tạm cô lập riêng của phiên người dùng hiện tại."""
    session_id = get_or_create_session_id()
    upload_root = get_session_upload_dir(session_id)

    content = uploaded_file.getvalue()
    digest = hashlib.md5(content[:65536] + str(len(content)).encode()).hexdigest()[:10]
    target_dir = upload_root / digest
    target_dir.mkdir(parents=True, exist_ok=True)
    target = target_dir / Path(uploaded_file.name).name
    if not target.exists() or target.stat().st_size != len(content):
        target.write_bytes(content)
    return target


def render_single_excel_picker(
    key_prefix: str,
    label: str = "Chọn file Excel nguồn (.xlsx, .xlsm)",
) -> Path | None:
    """Bộ chọn 1 file Excel tự thích ứng:
    - Chế độ Web (ngoài mạng): tải file trực tiếp từ máy người dùng qua trình duyệt.
    - Chế độ Local: hỗ trợ cả chọn đường dẫn ổ đĩa Windows và kéo thả file.
    """
    if is_web_mode():
        uploaded = st.file_uploader(
            label,
            type=[ext.lstrip(".") for ext in SUPPORTED_EXTENSIONS],
            key=f"{key_prefix}_web_uploader",
            help="File được xử lý trong phiên riêng biệt và tự động xóa sau khi kết thúc.",
        )
        if uploaded is not None:
            return _save_uploaded_to_session(uploaded)
        return None

    state_key = f"{key_prefix}_selected_file"
    if state_key not in st.session_state:
        st.session_state[state_key] = ""

    mode = st.radio(
        "Cách chọn file nguồn",
        options=[
            "Chọn trực tiếp trên máy tính (khuyên dùng cho file lớn)",
            "Kéo thả / tải file từ trình duyệt",
        ],
        horizontal=True,
        key=f"{key_prefix}_pick_mode",
        label_visibility="collapsed",
    )

    if mode.startswith("Chọn trực tiếp"):
        col_input, col_btn = st.columns([4, 1], vertical_alignment="bottom")
        with col_btn:
            if st.button("📂 Duyệt file...", key=f"{key_prefix}_browse_btn", use_container_width=True):
                chosen = pick_excel_file_dialog(label)
                if chosen:
                    st.session_state[state_key] = chosen
        with col_input:
            path_str = st.text_input(
                label,
                key=state_key,
                placeholder="Ví dụ: D:\\DuLieu\\BaoCao.xlsx",
            )
        cleaned = path_str.strip().strip('"')
        return Path(cleaned) if cleaned else None

    uploaded = st.file_uploader(
        label,
        type=[ext.lstrip(".") for ext in SUPPORTED_EXTENSIONS],
        key=f"{key_prefix}_uploader",
    )
    if uploaded is not None:
        return _save_uploaded_to_session(uploaded)
    return None


def render_multi_excel_picker(key_prefix: str) -> list[Path]:
    """Bộ chọn nhiều file Excel (tự thích ứng Web & Local).

    - Chế độ Web: cho phép tải nhiều file `.xlsx`/`.xlsm` cùng lúc HOẶC tải 1 file `.zip` chứa cả thư mục Excel!
    - Chế độ Local: cho phép chọn cả thư mục trên Windows, chọn nhiều file, hoặc kéo thả.
    """
    if is_web_mode():
        web_mode = st.radio(
            "Cách tải danh sách file Excel",
            options=[
                "Tải nhiều file Excel cùng lúc (.xlsx, .xlsm)",
                "Tải 1 file nén .ZIP chứa cả thư mục Excel",
            ],
            horizontal=True,
            key=f"{key_prefix}_web_multi_mode",
        )

        if web_mode.startswith("Tải nhiều file"):
            uploaded_list = st.file_uploader(
                "Chọn hoặc kéo thả nhiều file Excel (.xlsx, .xlsm)",
                type=[ext.lstrip(".") for ext in SUPPORTED_EXTENSIONS],
                accept_multiple_files=True,
                key=f"{key_prefix}_web_multi_uploader",
            )
            if not uploaded_list:
                return []
            return [_save_uploaded_to_session(f) for f in uploaded_list]

        zip_uploaded = st.file_uploader(
            "Tải lên file .ZIP chứa các file Excel cần xử lý",
            type=["zip"],
            key=f"{key_prefix}_web_zip_uploader",
            help="Nén thư mục chứa các file Excel thành 1 file .zip rồi tải lên tại đây.",
        )
        if zip_uploaded is None:
            return []

        session_id = get_or_create_session_id()
        zip_bytes = zip_uploaded.getvalue()
        digest = hashlib.md5(zip_bytes[:65536] + str(len(zip_bytes)).encode()).hexdigest()[:10]
        extract_dir = get_session_upload_dir(session_id) / f"zip_{digest}"
        try:
            extracted = extract_excel_files_from_zip(zip_bytes, extract_dir)
            if not extracted:
                st.warning("Không tìm thấy file Excel (.xlsx/.xlsm) nào bên trong file ZIP.")
            return extracted
        except Exception as exc:
            st.error(f"❌ Không thể giải nén file ZIP: {exc}")
            return []

    # Chế độ Local (máy tính Windows trực tiếp)
    files_key = f"{key_prefix}_multi_files"
    folder_key = f"{key_prefix}_folder_path"
    if files_key not in st.session_state:
        st.session_state[files_key] = []
    if folder_key not in st.session_state:
        st.session_state[folder_key] = ""

    mode = st.radio(
        "Nguồn dữ liệu cần gộp",
        options=[
            "Chọn toàn bộ file trong thư mục",
            "Chọn nhiều file trên máy tính",
            "Kéo thả nhiều file từ trình duyệt",
        ],
        horizontal=True,
        key=f"{key_prefix}_multi_mode",
    )

    if mode == "Chọn toàn bộ file trong thư mục":
        col_path, col_btn = st.columns([4, 1], vertical_alignment="bottom")
        with col_btn:
            if st.button("📁 Chọn thư mục...", key=f"{key_prefix}_browse_folder", use_container_width=True):
                chosen = pick_folder_dialog("Chọn thư mục chứa các file Excel")
                if chosen:
                    st.session_state[folder_key] = chosen
        with col_path:
            folder_str = st.text_input(
                "Đường dẫn thư mục chứa file Excel",
                key=folder_key,
                placeholder="Ví dụ: D:\\DuLieu\\Thang_11",
            )
        recursive = st.checkbox(
            "Quét cả các thư mục con bên trong",
            value=False,
            key=f"{key_prefix}_recursive",
        )
        folder_cleaned = folder_str.strip().strip('"')
        if not folder_cleaned:
            return []

        found = list_excel_files_in_folder(folder_cleaned, recursive=recursive)
        if not found:
            st.warning("Không tìm thấy file Excel (.xlsx/.xlsm) nào trong thư mục đã chọn.")
        return found

    if mode == "Chọn nhiều file trên máy tính":
        c1, c2 = st.columns([1, 1])
        with c1:
            if st.button("📂 Chọn nhiều file Excel...", key=f"{key_prefix}_browse_multi", use_container_width=True):
                chosen_list = pick_multiple_excel_files_dialog("Chọn các file Excel cần xử lý")
                if chosen_list:
                    st.session_state[files_key] = chosen_list
        with c2:
            if st.button("🗑️ Xóa danh sách đã chọn", key=f"{key_prefix}_clear_multi", use_container_width=True):
                st.session_state[files_key] = []

        selected = [Path(p) for p in st.session_state[files_key] if p]
        if selected:
            st.caption(f"Đã chọn **{len(selected)}** file Excel.")
        return selected

    uploaded_list = st.file_uploader(
        "Kéo thả hoặc chọn nhiều file Excel (.xlsx, .xlsm)",
        type=[ext.lstrip(".") for ext in SUPPORTED_EXTENSIONS],
        accept_multiple_files=True,
        key=f"{key_prefix}_multi_uploader",
    )
    if not uploaded_list:
        return []
    return [_save_uploaded_to_session(f) for f in uploaded_list]


def render_output_folder_picker(
    key_prefix: str,
    label: str = "Thư mục lưu kết quả đầu ra",
    default_dir: Path | None = None,
) -> Path:
    """Bộ chọn thư mục lưu kết quả:
    - Chế độ Local: cho phép chọn trực tiếp bất kỳ đường dẫn ổ đĩa nào trên máy Windows.
    - Chế độ Web: tự dùng thư mục tạm cô lập theo phiên; sau khi xử lý xong người dùng sẽ chọn
      đường dẫn/thư mục lưu trực tiếp về máy tính cá nhân của mình!
    """
    if is_web_mode():
        session_id = get_or_create_session_id()
        st.info(
            "💾 **Chọn đường dẫn lưu đầu ra:** Sau khi bấm xử lý xong, bạn sẽ chọn trực tiếp "
            "thư mục / đường dẫn lưu file ngay trên máy tính của mình (hoặc tải file `.xlsx` / `.zip`)."
        )
        return get_session_output_dir(session_id)

    state_key = f"{key_prefix}_output_dir"
    if state_key not in st.session_state:
        st.session_state[state_key] = str((default_dir or DEFAULT_OUTPUT_DIR).resolve())

    col_path, col_btn = st.columns([4, 1], vertical_alignment="bottom")
    with col_btn:
        if st.button("📁 Chọn thư mục...", key=f"{key_prefix}_out_browse", use_container_width=True):
            chosen = pick_folder_dialog("Chọn thư mục lưu kết quả")
            if chosen:
                st.session_state[state_key] = chosen
    with col_path:
        path_str = st.text_input(label, key=state_key)

    cleaned = path_str.strip().strip('"')
    return Path(cleaned) if cleaned else (default_dir or DEFAULT_OUTPUT_DIR).resolve()


def render_open_output_folder_button(
    folder_path: str | Path,
    key: str,
    label: str = "📂 Mở thư mục kết quả",
) -> None:
    """Hiển thị nút mở thư mục kết quả bằng Windows Explorer (chỉ dùng ở chế độ Local)."""
    if is_web_mode():
        return
    if st.button(label, key=key, type="secondary"):
        ok, msg = open_folder_in_explorer(folder_path)
        if ok:
            st.toast(msg, icon="📂")
        else:
            st.error(msg)


def inspect_and_show_file_status(
    file_path: Path,
    header_row: int = 1,
) -> WorkbookInspectionResult:
    """Kiểm tra file Excel ở chế độ nhẹ RAM và hiển thị thông báo trạng thái rõ ràng."""
    inspection = inspect_workbook(file_path, header_row=header_row)
    val = inspection.validation

    if not val.is_valid:
        for err in val.errors:
            st.error(f"❌ {err}")
        return inspection

    c1, c2, c3 = st.columns(3)
    c1.metric("Tên file nguồn", file_path.name)
    c2.metric("Dung lượng", f"{val.file_size_mb:.2f} MB")
    c3.metric("Số lượng sheet", f"{len(inspection.sheets)}")

    for warn in val.warnings:
        st.warning(f"⚠️ {warn}")

    return inspection


def render_sheet_preview(
    file_path: Path,
    sheet_name: str,
    header_row: int = 1,
    default_rows: int = DEFAULT_PREVIEW_ROWS,
    key_prefix: str = "preview",
) -> pd.DataFrame | None:
    """Hiển thị vùng xem trước dữ liệu (chỉ đọc N dòng đầu tiên, không nạp toàn bộ vào RAM)."""
    with st.expander("👀 Xem trước dữ liệu (chỉ đọc phần đầu, tiết kiệm RAM)", expanded=True):
        n_rows = st.slider(
            "Số dòng xem trước",
            min_value=10,
            max_value=200,
            value=default_rows,
            step=10,
            key=f"{key_prefix}_preview_slider",
        )
        try:
            df_preview = preview_sheet(
                file_path=file_path,
                sheet_name=sheet_name,
                n_rows=n_rows,
                header_row=header_row,
            )
            if df_preview.empty:
                st.info("Sheet hiện không có dữ liệu để xem trước.")
                return df_preview

            st.caption(
                f"Đang hiển thị **{len(df_preview):,}** dòng đầu tiên | **{len(df_preview.columns)}** cột."
            )
            st.dataframe(df_preview, use_container_width=True, height=280)
            return df_preview
        except Exception as exc:
            st.error(f"Không thể xem trước dữ liệu sheet '{sheet_name}': {exc}")
            return None
