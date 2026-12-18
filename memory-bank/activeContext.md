# Active Context — Trạng Thái Hiện Tại

**Cập nhật lần cuối:** 2026-12-18  
**Phiên bản hiện hành:** `v1.2.4` (nhánh `feat/online-library` đã hoàn thiện đầy đủ tính năng Xuất Word từng bài / Nhập nhiều `.docx` & Thư viện Online 2 chiều trên cả 3 Tab)

## Trạng thái hiện tại
- Ứng dụng Desktop **Tool Slide & Lời Nhạc** hoạt động ổn định với đầy đủ **3 Tab** theo quy trình:
  1. **Tab 1 — `Lời Nhạc (Word)`** (`ui/chord_tab.py`, `core/chord_cleaner.py`, `core/word_exporter.py`).
  2. **Tab 2 — `Tạo Slide`** (`ui/slide_tab.py`, `core/slide_builder.py`).
  3. **Tab 3 — `Ghép Slide`** (`ui/ppt_tab.py`, `core/ppt_merger.py`, `core/ppt_preview.py`).
- Hỗ trợ **3 Theme** (`Daylight`, `Stage Dark`, `Midnight Studio`), cài đặt 4 thư mục lưu riêng biệt + cấu hình Kho Online (Google Apps Script Web App URL & PIN) tại `%APPDATA%\ToolSlide\user_settings.json`, bộ icon riêng (`assets/app_icon.ico` & `assets/app_icon.png`), và tự kiểm tra / tự cập nhật `ToolSlide.exe` từ GitHub Releases (có chứng chỉ SSL `certifi` + fallback Windows `ROOT`).
- Bộ kiểm thử tính năng mới (6 file test): **29/29 pass** (bao gồm Word xuất/nhập `.docx`, `UserSettings` & Apps Script, `DriveLibraryClient` + smart disk cache, `OnlineLibraryDialog` + xác nhận ghi đè, E2E thật trên cả 3 Tab & kiểm toán 3 theme).

## Thay đổi gần nhất (`feat/online-library`)
- **Xuất Word từng bài & Nhập nhiều `.docx`:** Thêm `export_songs_individually()` & `import_songs_from_docx()` trong `core/word_exporter.py` (giữ Title Case tiếng Việt, tách 1/2 cột, khôi phục tiêu đề + lời).
- **Kho Online 2 chiều (Google Drive via Apps Script):** Tạo `scripts/google_apps_script_drive_library.gs`, `core/drive_library.py` (`DriveLibraryClient`, chuẩn hóa tìm kiếm tiếng Việt không dấu, cache đĩa thông minh theo `modifiedTime`, tải song song, kiểm tra PIN & chống ghi đè ngầm), và `ui/online_library_dialog.py` (`OnlineLibraryDialog`, `OverwriteConfirmDialog`, `upload_files_with_confirmation`).
- **Cài đặt Kho Online:** Mở rộng `UserSettings` (`online_library_url`, `online_library_pin`) và `SettingsDialog` (mục 5 kèm nút Hiện/Ẩn PIN & Kiểm tra kết nối nền không đơ UI).
- **Tab 1 (`Lời Nhạc (Word)`):** Thêm nút `Mở .docx` & `Kho Online`, chọn kiểu xuất (`Gộp 1 file` / `Từng bài riêng`) và nơi lưu (`Local` / `Online` / `Cả hai`, mặc định `Local`; chế độ `Online` xuất qua thư mục tạm và dọn sạch sau khi tải lên).
- **Tab 2 (`Tạo Slide`) & Tab 3 (`Ghép Slide`):** Thêm chọn nơi lưu `Local` / `Online` / `Cả hai` (mặc định `Local`, kiểm tra URL trước khi chạy, xác nhận ghi đè rõ ràng khi trùng tên trên Drive, dọn thư mục tạm khi lưu `Online`-only); Tab 3 có thêm nút `Kho Online` trên thanh `52px` để chọn & xem trước `.pptx` từ Drive tái sử dụng cache; nâng cấp `_safe_after` dùng `queue.SimpleQueue` + main-thread poller an toàn luồng; kiểm toán màu 3 theme pass 100%.

## Lệnh chạy nhanh
- Chạy từ mã nguồn: `.\.venv\Scripts\python.exe main.py`
- Chạy toàn bộ test: `.\.venv\Scripts\pytest.exe -v`
- Đóng gói `.exe`: `.\.venv\Scripts\python.exe build_exe.py`

## Việc tiếp theo
- Chờ phản hồi sử dụng thực tế trên bản `v1.2.4` từ người dùng để tiếp tục tinh chỉnh hoặc bổ sung tính năng mới nếu cần.
