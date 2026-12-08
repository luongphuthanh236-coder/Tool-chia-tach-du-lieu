"""Thành phần giao diện cho phép người dùng chọn đường dẫn/thư mục lưu file đầu ra trên máy cá nhân.

Hỗ trợ đồng thời:
1. Chế độ Web (người dùng ngoài mạng nội bộ):
   - File System Access API (showSaveFilePicker / showDirectoryPicker trên Chrome & Edge HTTPS/localhost)
     để mở hộp thoại chọn đúng thư mục/đường dẫn lưu trên máy tính người dùng.
   - Nút tải file chuẩn (.xlsx / .zip) tương thích 100% trình duyệt và file dung lượng lớn.
2. Chế độ Local (máy tính cá nhân):
   - Lưu thẳng vào đường dẫn đã chọn trên máy + nút mở Windows Explorer + nút tải về.
"""

from __future__ import annotations

import base64
import json
from pathlib import Path

import streamlit as st
import streamlit.components.v1 as components

from core.file_utils import open_folder_in_explorer, sanitize_filename
from core.runtime import build_zip_bytes, is_web_mode

# Giới hạn tổng dung lượng (MB) để bật nút chọn thư mục trực tiếp bằng JS (tránh tốn RAM trình duyệt)
MAX_DIRECT_SAVE_MB = 25.0


def _render_js_save_single_file_button(
    file_bytes: bytes,
    suggested_name: str,
    button_id: str,
) -> None:
    """Hiển thị nút JS mở hộp thoại Save As (showSaveFilePicker) ngay trên máy người dùng."""
    b64_data = base64.b64encode(file_bytes).decode("ascii")
    safe_name_json = json.dumps(suggested_name, ensure_ascii=False)
    btn_id_json = json.dumps(button_id)

    html = f"""
    <div style="font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;">
      <button id={btn_id_json}
        style="
          width: 100%;
          background: linear-gradient(135deg, #1D6F42 0%, #15803D 100%);
          color: #FFFFFF;
          border: none;
          border-radius: 8px;
          padding: 0.58rem 1rem;
          font-size: 0.92rem;
          font-weight: 600;
          cursor: pointer;
          box-shadow: 0 2px 6px rgba(29, 111, 66, 0.22);
        ">
        💾 Chọn đường dẫn &amp; lưu file về máy...
      </button>
      <div id="{button_id}_status" style="margin-top: 6px; font-size: 0.82rem; color: #334155;"></div>
    </div>
    <script>
      (function() {{
        const btn = document.getElementById({btn_id_json});
        const statusEl = document.getElementById("{button_id}_status");
        const b64 = "{b64_data}";
        const suggestedName = {safe_name_json};

        function b64ToBytes(base64) {{
          const binary = atob(base64);
          const bytes = new Uint8Array(binary.length);
          for (let i = 0; i < binary.length; i++) {{
            bytes[i] = binary.charCodeAt(i);
          }}
          return bytes;
        }}

        function getPickerFn() {{
          try {{
            if (window.parent && typeof window.parent.showSaveFilePicker === "function") {{
              return window.parent.showSaveFilePicker.bind(window.parent);
            }}
          }} catch (e) {{}}
          if (typeof window.showSaveFilePicker === "function") {{
            return window.showSaveFilePicker.bind(window);
          }}
          return null;
        }}

        btn.addEventListener("click", async () => {{
          const picker = getPickerFn();
          if (!picker) {{
            statusEl.style.color = "#B45309";
            statusEl.textContent = "Trình duyệt hoặc kết nối hiện tại chưa hỗ trợ hộp thoại chọn thư mục trực tiếp (cần Chrome/Edge chạy qua HTTPS). Vui lòng dùng nút Tải file bên cạnh.";
            return;
          }}
          try {{
            const handle = await picker({{
              suggestedName: suggestedName,
              types: [{{
                description: "Excel Workbook (*.xlsx)",
                accept: {{ "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"] }}
              }}]
            }});
            const writable = await handle.createWritable();
            await writable.write(b64ToBytes(b64));
            await writable.close();
            statusEl.style.color = "#15803D";
            statusEl.textContent = "✅ Đã lưu thành công file: " + handle.name;
          }} catch (err) {{
            if (err && err.name === "AbortError") {{
              statusEl.style.color = "#64748B";
              statusEl.textContent = "Đã hủy chọn vị trí lưu.";
            }} else {{
              statusEl.style.color = "#B45309";
              statusEl.textContent = "Trình duyệt chặn mở hộp thoại từ khung nhúng (" + (err.message || err) + "). Vui lòng dùng nút Tải file bên cạnh.";
            }}
          }}
        }});
      }})();
    </script>
    """
    components.html(html, height=82)


def _render_js_save_multiple_files_button(
    files: list[Path],
    button_id: str,
) -> None:
    """Hiển thị nút JS mở hộp thoại chọn thư mục (showDirectoryPicker) và lưu thẳng tất cả file .xlsx."""
    payload = [
        {
            "name": p.name,
            "data": base64.b64encode(p.read_bytes()).decode("ascii"),
        }
        for p in files
        if p.exists() and p.is_file()
    ]
    payload_json = json.dumps(payload, ensure_ascii=False)
    btn_id_json = json.dumps(button_id)
    count = len(payload)

    html = f"""
    <div style="font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;">
      <button id={btn_id_json}
        style="
          width: 100%;
          background: linear-gradient(135deg, #1D6F42 0%, #15803D 100%);
          color: #FFFFFF;
          border: none;
          border-radius: 8px;
          padding: 0.58rem 1rem;
          font-size: 0.92rem;
          font-weight: 600;
          cursor: pointer;
          box-shadow: 0 2px 6px rgba(29, 111, 66, 0.22);
        ">
        📂 Chọn thư mục lưu trực tiếp {count} file Excel vào máy...
      </button>
      <div id="{button_id}_status" style="margin-top: 6px; font-size: 0.82rem; color: #334155;"></div>
    </div>
    <script>
      (function() {{
        const btn = document.getElementById({btn_id_json});
        const statusEl = document.getElementById("{button_id}_status");
        const files = {payload_json};

        function b64ToBytes(base64) {{
          const binary = atob(base64);
          const bytes = new Uint8Array(binary.length);
          for (let i = 0; i < binary.length; i++) {{
            bytes[i] = binary.charCodeAt(i);
          }}
          return bytes;
        }}

        function getDirPickerFn() {{
          try {{
            if (window.parent && typeof window.parent.showDirectoryPicker === "function") {{
              return window.parent.showDirectoryPicker.bind(window.parent);
            }}
          }} catch (e) {{}}
          if (typeof window.showDirectoryPicker === "function") {{
            return window.showDirectoryPicker.bind(window);
          }}
          return null;
        }}

        btn.addEventListener("click", async () => {{
          const picker = getDirPickerFn();
          if (!picker) {{
            statusEl.style.color = "#B45309";
            statusEl.textContent = "Trình duyệt hoặc kết nối hiện tại chưa hỗ trợ chọn thư mục trực tiếp (cần Chrome/Edge chạy qua HTTPS). Vui lòng bấm Tải gói ZIP bên cạnh.";
            return;
          }}
          try {{
            const dirHandle = await picker({{ mode: "readwrite" }});
            let saved = 0;
            for (const item of files) {{
              statusEl.style.color = "#0F172A";
              statusEl.textContent = "Đang lưu " + (saved + 1) + "/" + files.length + ": " + item.name + "...";
              const fileHandle = await dirHandle.getFileHandle(item.name, {{ create: true }});
              const writable = await fileHandle.createWritable();
              await writable.write(b64ToBytes(item.data));
              await writable.close();
              saved++;
            }}
            statusEl.style.color = "#15803D";
            statusEl.textContent = "✅ Đã lưu thành công " + saved + " file vào thư mục '" + dirHandle.name + "'!";
          }} catch (err) {{
            if (err && err.name === "AbortError") {{
              statusEl.style.color = "#64748B";
              statusEl.textContent = "Đã hủy chọn thư mục lưu.";
            }} else {{
              statusEl.style.color = "#B45309";
              statusEl.textContent = "Trình duyệt chặn mở hộp thoại thư mục (" + (err.message || err) + "). Vui lòng dùng nút Tải gói ZIP bên cạnh.";
            }}
          }}
        }});
      }})();
    </script>
    """
    components.html(html, height=84)


def render_output_delivery(
    output_files: list[Path],
    key_prefix: str,
    zip_basename: str = "KetQua_Excel",
    output_dir: Path | None = None,
) -> None:
    """Hiển thị khu vực lưu/tải kết quả đầu ra cho cả chế độ Web (ngoài mạng) và Local."""
    existing_files = [p for p in output_files if p and p.exists() and p.is_file()]
    if not existing_files:
        return

    total_bytes = sum(p.stat().st_size for p in existing_files)
    total_mb = total_bytes / (1024 * 1024)

    st.markdown("### 💾 Lưu kết quả về máy của bạn")

    if len(existing_files) == 1:
        single_file = existing_files[0]
        file_bytes = single_file.read_bytes()

        col_save, col_dl = st.columns(2)
        with col_save:
            if total_mb <= MAX_DIRECT_SAVE_MB:
                _render_js_save_single_file_button(
                    file_bytes=file_bytes,
                    suggested_name=single_file.name,
                    button_id=f"save_btn_{key_prefix}",
                )
            else:
                st.info(
                    f"File có dung lượng lớn ({total_mb:.1f} MB). "
                    "Vui lòng dùng nút **Tải file Excel** bên cạnh để tải nhanh và ổn định."
                )
        with col_dl:
            st.download_button(
                label=f"⬇️ Tải file Excel ({single_file.name})",
                data=file_bytes,
                file_name=single_file.name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"{key_prefix}_dl_single",
                use_container_width=True,
                type="secondary",
            )
    else:
        safe_zip_name = f"{sanitize_filename(zip_basename, default='KetQua_Excel')}.zip"
        zip_bytes = build_zip_bytes(existing_files)

        col_dir, col_zip = st.columns(2)
        with col_dir:
            if total_mb <= MAX_DIRECT_SAVE_MB:
                _render_js_save_multiple_files_button(
                    files=existing_files,
                    button_id=f"savedir_btn_{key_prefix}",
                )
            else:
                st.info(
                    f"Tổng dung lượng {len(existing_files)} file là {total_mb:.1f} MB. "
                    "Vui lòng tải gói ZIP bên cạnh để tốc độ tải nhanh nhất."
                )
        with col_zip:
            st.download_button(
                label=f"📦 Tải tất cả {len(existing_files)} file (.zip)",
                data=zip_bytes,
                file_name=safe_zip_name,
                mime="application/zip",
                key=f"{key_prefix}_dl_zip",
                use_container_width=True,
                type="secondary",
            )

        with st.expander(f"📄 Hoặc tải lẻ từng file Excel ({len(existing_files)} file)", expanded=False):
            for idx, fpath in enumerate(existing_files[:50]):
                c_name, c_btn = st.columns([3, 1], vertical_alignment="center")
                c_name.write(f"`{fpath.name}` ({fpath.stat().st_size / 1024:.1f} KB)")
                c_btn.download_button(
                    label="⬇️ Tải",
                    data=fpath.read_bytes(),
                    file_name=fpath.name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"{key_prefix}_dl_item_{idx}",
                    use_container_width=True,
                )
            if len(existing_files) > 50:
                st.caption(
                    f"Đang hiển thị 50/{len(existing_files)} file đầu tiên. "
                    "Hãy dùng nút chọn thư mục lưu hoặc tải gói ZIP ở trên để lấy đủ tất cả file."
                )

    st.caption(
        "💡 *Mẹo chọn thư mục lưu trên mọi trình duyệt:* Trong Chrome/Edge, bật "
        "**Cài đặt → Tệp đã tải xuống → Hỏi vị trí lưu từng tệp trước khi tải xuống** "
        "để cả nút Tải xuống chuẩn cũng mở hộp thoại chọn thư mục lưu."
    )

    # Trong chế độ chạy trực tiếp trên máy cục bộ, giữ thêm nút mở thư mục Explorer
    if not is_web_mode() and output_dir is not None and output_dir.exists():
        if st.button("📂 Mở thư mục kết quả trên Windows Explorer", key=f"{key_prefix}_open_local_dir"):
            ok, msg = open_folder_in_explorer(output_dir)
            if ok:
                st.toast(msg, icon="📂")
            else:
                st.error(msg)
