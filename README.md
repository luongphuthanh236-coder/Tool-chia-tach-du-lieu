# 📊 Excel Data Toolkit

Ứng dụng **Desktop / Web App** chuyên xử lý dữ liệu Excel với giao diện **100% tiếng Việt**, dễ sử dụng, không yêu cầu người dùng biết lập trình. Hỗ trợ song song:
- **Chế độ Web công khai (`EXCEL_TOOLKIT_MODE=web`)**: Cho phép người dùng **ngoài mạng nội bộ** truy cập qua trình duyệt, cô lập dữ liệu từng phiên, tùy chọn mã truy cập và **chọn đường dẫn/thư mục lưu file đầu ra trực tiếp trên máy tính của họ**.
- **Chế độ máy cục bộ (`EXCEL_TOOLKIT_MODE=local`)**: Chạy trực tiếp trên Windows 10, duyệt file/thư mục trực tiếp trên ổ đĩa, 100% offline.

---

## 1. Tính năng chính (4 Module độc lập)

### ✂️ Module 01: Tách dữ liệu
- **Tách dữ liệu trên 1 sheet**: Chọn 1 file Excel (`.xlsx`, `.xlsm`), chọn 1 sheet và dòng tiêu đề; hỗ trợ 4 phương thức (**Theo giá trị một cột**, **Theo số lượng dòng**, **Theo danh sách giá trị được chọn**, **Theo nhiều điều kiện lọc `AND`/`OR`**); xuất thành nhiều file hoặc nhiều sheet.
- **Tách đồng bộ nhiều sheet (2+ sheet cùng trường chung)**: Chọn 1 file Excel gồm 2 hoặc nhiều sheet có chung 1 hoặc nhiều trường thông tin (ví dụ: `ChiNhanh`, `MaDonVi`, `Thang`...); tự động tìm cột chung, tách mỗi giá trị/tổ hợp thành **1 file Excel nhỏ riêng** chứa đầy đủ các sheet tương ứng, giữ nguyên tên sheet, tiêu đề, độ rộng cột và định dạng số/ngày riêng từng sheet.

### 📑 Module 02: Tách Workbook
- Đọc toàn bộ danh sách sheet nhẹ RAM (`read_only=True`), chọn sheet cần tách.
- Tách mỗi sheet thành 1 file Excel riêng, giữ nguyên tên sheet, tiêu đề, độ rộng cột, chiều cao dòng, vùng gộp ô, đóng băng tiêu đề và định dạng cơ bản.
- Đặt quy tắc tên file đầu ra với `{workbook}`, `{sheet}`, `{index}`, `{date}` kèm xem trước.

### 🔗 Module 03: Gộp file Excel
- Chế độ Local: chọn nhiều file hoặc cả thư mục trên Windows.
- Chế độ Web: tải nhiều file Excel cùng lúc **hoặc tải 1 file `.zip` chứa cả thư mục Excel**.
- Gộp các sheet cùng tên hoặc gộp các file cùng cấu trúc cột, thêm cột nguồn (`Nguon_File`, `Nguon_Sheet`), tự động kiểm tra cấu trúc cột và phát hiện file lỗi / thiếu cột trước khi gộp.

### ✅ Module 04: Kiểm tra dữ liệu
- Đếm dòng, kiểm tra trùng lặp (theo toàn bộ dòng hoặc cột khóa), phát hiện dòng trống, thống kê tỷ lệ trống từng cột, kiểm tra thiếu cột theo chuẩn.
- Đối chiếu số lượng dữ liệu đầu vào và đầu ra (1 hoặc nhiều file/sheet).
- Xuất báo cáo kiểm tra chi tiết ra file Excel nhiều sheet.

---

## 2. Chọn đường dẫn lưu file đầu ra (Cho người dùng ngoài mạng nội bộ)

Khi người dùng ngoài mạng nội bộ truy cập qua trình duyệt (HTTPS):
- **Nếu kết quả là 1 file Excel (`.xlsx`)**:
  - Bấm **💾 Chọn đường dẫn & lưu file về máy...** để mở hộp thoại **Save As** gốc của Windows/macOS, chọn đúng thư mục và tên file muốn lưu (hỗ trợ tốt nhất trên Chrome / Edge qua HTTPS).
  - Hoặc bấm **⬇️ Tải file Excel (.xlsx)** hoạt động trên 100% trình duyệt và file dung lượng lớn.
- **Nếu kết quả là nhiều file Excel** (tách theo cột, tách theo dòng, tách Workbook):
  - Bấm **📂 Chọn thư mục lưu trực tiếp tất cả file vào máy...** để mở hộp thoại chọn thư mục gốc của Windows/macOS và lưu thẳng từng file `.xlsx` vào thư mục đó (không cần giải nén).
  - Hoặc bấm **📦 Tải tất cả dưới dạng file nén (.zip)** / tải lẻ từng file.
- **Mẹo chung trên mọi trình duyệt**: Bật *Cài đặt → Tệp đã tải xuống → Hỏi vị trí lưu từng tệp trước khi tải xuống* trên Chrome/Edge để cả nút Tải xuống chuẩn cũng mở hộp thoại chọn thư mục lưu.

---

## 3. Hướng dẫn mở cho người dùng ngoài mạng nội bộ

### Cách 1: Triển khai miễn phí 24/7 lên Streamlit Community Cloud (Khuyên dùng)
1. Đẩy thư mục dự án lên một kho **GitHub** (file `.gitignore` đã cấu hình sẵn để không đẩy `.venv`, `output`, `logs`).
2. Truy cập [share.streamlit.io](https://share.streamlit.io) → **New app** → chọn repo và file chính `app.py` → bấm **Deploy**.
3. Bạn sẽ nhận được đường link **HTTPS công khai** dùng 24/7 ngay cả khi máy tính của bạn tắt.
4. *(Tùy chọn bảo mật)* Trong phần **App Settings → Secrets** trên Streamlit Cloud, thêm dòng sau để đặt mật khẩu truy cập:
   ```toml
   TOOLKIT_ACCESS_CODE = "MatKhauNoiBo2026"
   ```

### Cách 2: Mở trực tiếp từ máy Windows hiện tại bằng `run_public.bat` + Cloudflare Tunnel (Miễn phí, không cần mở port modem)
1. Tải `cloudflared-windows-amd64.exe` từ [Cloudflare Downloads](https://developers.cloudflare.com/cloudflare-one/connections/connect-networks/downloads/), đổi tên thành `cloudflared.exe` và đặt cùng thư mục với `run_public.bat`.
2. Nhấp đúp **`run_public.bat`**.
3. Nhập mã truy cập bảo vệ (hoặc bấm Enter nếu muốn mở tự do).
4. Cửa sổ Cloudflare sẽ hiện link công khai dạng `https://xxxx.trycloudflare.com` — gửi link này cho người dùng ngoài mạng nội bộ để sử dụng ngay!

### Cách 3: Triển khai bằng Docker trên VPS / Cloud Run / Render / Railway
```bash
docker compose up -d --build
```
*(Bỏ dấu `#` ở biến `TOOLKIT_ACCESS_CODE` trong `docker-compose.yml` nếu muốn bật màn hình đăng nhập).*

---

## 4. Chạy cục bộ trên máy cá nhân & Đóng gói EXE

- **Chạy cục bộ (100% offline, chọn đường dẫn ổ đĩa Windows trực tiếp)**: Nhấp đúp **`run.bat`**.
- **Đóng gói file EXE Windows**: Nhấp đúp **`build_exe.bat`** (kết quả tại `dist\ExcelDataToolkit\ExcelDataToolkit.exe`).
- **Tạo lại dữ liệu mẫu**:
  ```powershell
  .\.venv\Scripts\python.exe scripts\generate_sample_data.py
  ```
- **Chạy bộ kiểm thử tự động**:
  ```powershell
  .\.venv\Scripts\python.exe -m pytest -v
  ```
