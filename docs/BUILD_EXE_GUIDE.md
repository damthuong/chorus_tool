# Hướng Dẫn Build `ToolSlide.exe` & Phát Hành Bản Mới (Nội Bộ)

Tài liệu nội bộ dùng để đóng gói lại `dist/ToolSlide.exe` và phát hành bản cập nhật mới lên GitHub Releases. *(File này đã được đưa vào `.gitignore`, không đẩy lên repo.)*

---

## 1. Chuẩn bị môi trường (chỉ cần làm 1 lần đầu)
Đảm bảo `.venv` đã cài đủ thư viện và `pyinstaller`:

```powershell
.\.venv\Scripts\pip.exe install -r requirements.txt
.\.venv\Scripts\pip.exe install pyinstaller
```

---

## 2. Quy trình đầy đủ mỗi khi ra bản mới

### Bước 1: Chạy kiểm thử toàn bộ (bắt buộc)
Đảm bảo toàn bộ tính năng chạy ổn và không có lỗi hồi quy:
```powershell
.\.venv\Scripts\pytest.exe -v
```

### Bước 2: Tăng phiên bản trong `app_config.json`
Mở `app_config.json` và tăng `"app_version"` theo chuẩn SemVer (ví dụ `1.0.1` → `1.0.2` hoặc `1.1.0`):
```json
{
  "app_name": "Tool Slide & Lời Nhạc",
  "app_version": "1.0.2",
  "git_remote": "origin",
  "git_branch": "main",
  "repo_url": "https://github.com/damthuong/chorus_tool.git",
  "exe_download_url": "https://github.com/damthuong/chorus_tool/releases/latest/download/ToolSlide.exe",
  "auto_check_update": true
}
```
> **Lưu ý:** App kiểm tra bản mới bằng cách so sánh `app_version` nhúng bên trong `.exe` với `app_version` trên nhánh `main` của GitHub. Do đó cần commit & push `app_config.json` lên `main`.

### Bước 3: Đóng gói `dist\ToolSlide.exe`
Chạy script `build_exe.py` (đã tích hợp sẵn cấu hình `--onefile --windowed --collect-all customtkinter --add-data "app_config.json;."` và bản vá CPython 3.10.0 `bpo-45392`):
```powershell
.\.venv\Scripts\python.exe build_exe.py
```

Kết quả sau ~30–45 giây:
- File thành phẩm: `dist\ToolSlide.exe` (~22–24 MB, 1 file độc lập).
- Chạy thử nhanh `dist\ToolSlide.exe` để xác nhận:
  - Tiêu đề cửa sổ & badge hiển thị đúng số phiên bản mới.
  - Tab 1 (Ghép PowerPoint + Preview) và Tab 2 (Xóa hợp âm + Xuất Word) hoạt động bình thường.
  - Nút `Cài đặt` mở được và lưu được đường dẫn vào `%APPDATA%\ToolSlide\user_settings.json`.

### Bước 4: Đẩy code lên GitHub & Tạo Release kèm `ToolSlide.exe`
1. Commit và push mã nguồn + `app_config.json` lên nhánh `main`:
   ```powershell
   git add .
   git commit -m "Release v1.0.2"
   git push origin main
   ```
2. Vào GitHub repo: `https://github.com/damthuong/chorus_tool/releases/new`
3. Tạo Release mới:
   - **Tag version:** `v1.0.2` (khớp với `app_version` trong `app_config.json`).
   - **Release title:** `Tool Slide & Lời Nhạc v1.0.2`.
   - **Attach binaries:** Kéo thả file `dist\ToolSlide.exe` (**bắt buộc giữ đúng tên file là `ToolSlide.exe`**, không đổi tên thành `ToolSlide_v1.0.2.exe`).
4. Bấm **Publish release**.

> Sau khi publish, đường dẫn cố định `https://github.com/damthuong/chorus_tool/releases/latest/download/ToolSlide.exe` sẽ tự động trỏ tới bản vừa đăng — người dùng đang mở bản `.exe` cũ sẽ nhận thông báo cập nhật và tự tải/thay thế ngay trong app mà không mất cài đặt thư mục lưu.

---

## 3. Khắc phục nhanh sự cố thường gặp khi build
- **Lỗi `PermissionError` khi ghi `dist\ToolSlide.exe`:** Đóng ứng dụng `ToolSlide.exe` đang chạy rồi chạy lại `build_exe.py`.
- **Lỗi `IndexError: tuple index out of range` ở `dis.py`:** Không chạy trực tiếp `pyinstaller main.py` trên Python 3.10.0; luôn chạy qua `.\.venv\Scripts\python.exe build_exe.py`.
- **Windows Defender báo cảnh báo với `.exe` mới build:** Do `.exe` chưa ký chứng thư số (code signing); chọn *More info → Run anyway* hoặc thêm ngoại lệ cho thư mục `dist\`.
- **Dọn file build cũ nếu cần:**
  ```powershell
  Remove-Item -Recurse -Force build, dist, ToolSlide.spec -ErrorAction SilentlyContinue
  .\.venv\Scripts\python.exe build_exe.py
  ```
