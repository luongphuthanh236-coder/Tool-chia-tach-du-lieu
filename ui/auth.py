"""Màn hình xác thực mã truy cập tùy chọn khi mở công cụ ra ngoài mạng nội bộ."""

from __future__ import annotations

import hmac

import streamlit as st

from core.constants import APP_NAME
from core.runtime import get_configured_access_code


def require_access_code_if_configured() -> bool:
    """Kiểm tra mã truy cập nếu quản trị viên đã cấu hình TOOLKIT_ACCESS_CODE.

    Trả về True nếu được phép truy cập, False nếu chưa đăng nhập (và hiển thị form đăng nhập).
    """
    expected_code = get_configured_access_code()
    if not expected_code:
        return True

    if st.session_state.get("authenticated_access") is True:
        return True

    st.markdown(
        f"""
        <div class="toolkit-header" style="max-width:540px; margin: 2rem auto 1.2rem auto;">
            <h1>🔐 {APP_NAME}</h1>
            <p>Phiên bản truy cập từ xa — Vui lòng nhập mã truy cập để sử dụng công cụ.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    _, col_center, _ = st.columns([1, 2, 1])
    with col_center:
        with st.form("access_code_form", clear_on_submit=False):
            entered = st.text_input(
                "Mã truy cập (Access Code)",
                type="password",
                placeholder="Nhập mã truy cập do quản trị viên cung cấp...",
            )
            submitted = st.form_submit_button("🔓 Đăng nhập", type="primary", use_container_width=True)
            if submitted:
                if hmac.compare_digest(entered.strip(), expected_code):
                    st.session_state["authenticated_access"] = True
                    st.rerun()
                else:
                    st.error("❌ Mã truy cập không chính xác. Vui lòng thử lại.")

    return False
