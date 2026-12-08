"""CSS tùy chỉnh mang lại giao diện sáng, hiện đại và dễ đọc cho Excel Data Toolkit."""

import streamlit as st


def inject_custom_css() -> None:
    """Tiêm CSS tùy chỉnh vào ứng dụng Streamlit."""
    st.markdown(
        """
        <style>
        /* Nền và bố cục tổng thể */
        .block-container {
            padding-top: 1.5rem;
            padding-bottom: 2.5rem;
            max-width: 1240px;
        }

        /* Thanh tiêu đề module */
        .toolkit-header {
            background: linear-gradient(135deg, #1D6F42 0%, #14532D 100%);
            color: #FFFFFF;
            padding: 1.2rem 1.5rem;
            border-radius: 12px;
            margin-bottom: 1.25rem;
            box-shadow: 0 4px 12px rgba(29, 111, 66, 0.14);
        }
        .toolkit-header h1 {
            margin: 0;
            font-size: 1.55rem;
            font-weight: 700;
            color: #FFFFFF;
        }
        .toolkit-header p {
            margin: 0.35rem 0 0 0;
            font-size: 0.95rem;
            color: #DCFCE7;
        }

        /* Thẻ thông tin nhỏ gọn */
        .info-card {
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 10px;
            padding: 0.9rem 1.1rem;
            margin-bottom: 0.75rem;
            box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
        }
        .info-card-title {
            font-size: 0.82rem;
            font-weight: 600;
            color: #64748B;
            text-transform: uppercase;
            letter-spacing: 0.03em;
            margin-bottom: 0.25rem;
        }
        .info-card-value {
            font-size: 1.25rem;
            font-weight: 700;
            color: #0F172A;
        }

        /* Nhãn badge trạng thái */
        .badge-safe {
            display: inline-block;
            background-color: #DCFCE7;
            color: #166534;
            padding: 0.2rem 0.65rem;
            border-radius: 999px;
            font-size: 0.78rem;
            font-weight: 600;
        }
        .badge-warn {
            display: inline-block;
            background-color: #FEF3C7;
            color: #92400E;
            padding: 0.2rem 0.65rem;
            border-radius: 999px;
            font-size: 0.78rem;
            font-weight: 600;
        }

        /* Sidebar chuyên nghiệp */
        section[data-testid="stSidebar"] {
            background-color: #FFFFFF;
            border-right: 1px solid #E2E8F0;
        }
        .sidebar-brand {
            padding: 0.5rem 0 1rem 0;
            border-bottom: 1px solid #E2E8F0;
            margin-bottom: 1rem;
        }
        .sidebar-brand h2 {
            margin: 0;
            font-size: 1.25rem;
            color: #1D6F42;
            font-weight: 800;
        }
        .sidebar-brand p {
            margin: 0.25rem 0 0 0;
            font-size: 0.82rem;
            color: #64748B;
        }

        /* Nút chính nổi bật */
        .stButton > button[kind="primary"] {
            font-weight: 600;
            border-radius: 8px;
            padding-top: 0.5rem;
            padding-bottom: 0.5rem;
        }
        .stButton > button {
            border-radius: 8px;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
