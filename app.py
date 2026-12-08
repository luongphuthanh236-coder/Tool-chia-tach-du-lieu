"""Điểm khởi chạy chính của ứng dụng Excel Data Toolkit (Streamlit - Hỗ trợ Web công khai & Local)."""

from __future__ import annotations

import streamlit as st

from core.constants import APP_NAME, APP_VERSION, DEFAULT_OUTPUT_DIR
from core.file_utils import open_folder_in_explorer
from core.logger import configure_logging, read_recent_logs
from core.runtime import (
    cleanup_session_workspace,
    get_configured_access_code,
    is_web_mode,
)
from ui.auth import require_access_code_if_configured
from ui.components import get_or_create_session_id
from ui.styles import inject_custom_css

configure_logging()

st.set_page_config(
    page_title=APP_NAME,
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

inject_custom_css()

MENU_ITEMS = {
    "split_data": "✂️ 1. Tách dữ liệu",
    "split_workbook": "📑 2. Tách Workbook",
    "merge_files": "🔗 3. Gộp file Excel",
    "validate_data": "✅ 4. Kiểm tra dữ liệu",
}


def render_sidebar() -> str:
    """Hiển thị thanh điều hướng 4 menu chức năng và thông tin an toàn dữ liệu."""
    web_mode = is_web_mode()
    session_id = get_or_create_session_id()

    with st.sidebar:
        mode_caption = (
            f"Phiên bản {APP_VERSION} • 🌐 Truy cập từ xa (Web)"
            if web_mode
            else f"Phiên bản {APP_VERSION} • 💻 Chạy cục bộ"
        )
        st.markdown(
            f"""
            <div class="sidebar-brand">
                <h2>📊 {APP_NAME}</h2>
                <p>{mode_caption}</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

        selected_key = st.radio(
            "CHỨC NĂNG CHÍNH",
            options=list(MENU_ITEMS.keys()),
            format_func=lambda k: MENU_ITEMS[k],
            key="main_navigation",
        )

        st.divider()
        if web_mode:
            st.markdown(
                """
                <span class="badge-safe">🌐 Chế độ Web bảo mật</span>
                <div style="font-size:0.82rem; color:#475569; margin-top:0.5rem; line-height:1.5;">
                    • Phiên làm việc cô lập riêng biệt<br/>
                    • Chọn đường dẫn lưu ngay trên máy bạn<br/>
                    • Tự kiểm tra giới hạn 1.048.576 dòng<br/>
                    • Dữ liệu tạm tự xóa sau 2 giờ
                </div>
                """,
                unsafe_allow_html=True,
            )

            st.divider()
            if st.button("🧹 Xóa ngay dữ liệu phiên này", use_container_width=True):
                cleanup_session_workspace(session_id)
                for k in list(st.session_state.keys()):
                    if k.startswith(("mod1_", "mod2_", "mod3_", "mod4_")):
                        del st.session_state[k]
                st.toast("Đã xóa toàn bộ file tạm của phiên làm việc!", icon="🧹")
                st.rerun()

            if get_configured_access_code():
                if st.button("🔒 Đăng xuất", use_container_width=True):
                    cleanup_session_workspace(session_id)
                    st.session_state["authenticated_access"] = False
                    st.rerun()
        else:
            st.markdown(
                """
                <span class="badge-safe">🔒 An toàn dữ liệu cục bộ</span>
                <div style="font-size:0.82rem; color:#475569; margin-top:0.5rem; line-height:1.5;">
                    • Không tải dữ liệu lên Internet<br/>
                    • Không ghi đè hoặc sửa file nguồn<br/>
                    • Tự kiểm tra giới hạn 1.048.576 dòng
                </div>
                """,
                unsafe_allow_html=True,
            )

            st.divider()
            if st.button("📂 Mở thư mục kết quả mặc định", use_container_width=True):
                DEFAULT_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
                ok, msg = open_folder_in_explorer(DEFAULT_OUTPUT_DIR)
                if ok:
                    st.toast(msg, icon="📂")
                else:
                    st.error(msg)

            with st.expander("📝 Nhật ký hệ thống gần nhất", expanded=False):
                st.code(read_recent_logs(max_lines=40), language="text")

    return selected_key


def main() -> None:
    """Điều hướng giữa 4 module chức năng chính."""
    if not require_access_code_if_configured():
        return

    selected = render_sidebar()

    if selected == "split_data":
        from ui.page_split_data import render_split_data_page

        render_split_data_page()
    elif selected == "split_workbook":
        from ui.page_split_workbook import render_split_workbook_page

        render_split_workbook_page()
    elif selected == "merge_files":
        from ui.page_merge_files import render_merge_files_page

        render_merge_files_page()
    elif selected == "validate_data":
        from ui.page_validate_data import render_validate_data_page

        render_validate_data_page()


if __name__ == "__main__":
    main()
