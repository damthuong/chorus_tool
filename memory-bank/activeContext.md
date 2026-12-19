# Active Context — Trạng Thái Hiện Tại

**Cập nhật lần cuối:** 2026-12-19  
**Phiên bản hiện hành:** `v1.2.4` (nhánh `feat/online-library` đã hoàn thiện đầy đủ tính năng Xuất Word từng bài / Nhập nhiều `.docx`, Thư viện Online 2 chiều tách thư mục `Songs`/`List` trên cả 3 Tab, và link kho chung mặc định trong `app_config.json`)

## Trạng thái hiện tại
- Ứng dụng Desktop **Tool Slide & Lời Nhạc** hoạt động ổn định với đầy đủ **3 Tab** theo quy trình:
  1. **Tab 1 — `Lời Nhạc (Word)`** (`ui/chord_tab.py`, `core/chord_cleaner.py`, `core/word_exporter.py`).
  2. **Tab 2 — `Tạo Slide`** (`ui/slide_tab.py`, `core/slide_builder.py`).
  3. **Tab 3 — `Ghép Slide`** (`ui/ppt_tab.py`, `core/ppt_merger.py`, `core/ppt_preview.py`).
- Hỗ trợ **3 Theme** (`Daylight`, `Stage Dark`, `Midnight Studio`), cấu trúc thư mục Local thống nhất **1 thư mục gốc `Worship`** (`worship_root_dir`, mặc định `D:\Hội thánh\nhạc thánh\Worship`, tự định tuyến `Word/{Songs,List}` & `Powerpoint/{Songs,List}` trùng khớp 1-1 với Google Drive và tự tạo thư mục con khi xuất Local) + thư mục mẫu nền Slide (`slide_template_dir`, mặc định `Powerpoint/Songs`) + cấu hình Kho Online (Google Apps Script Web App URL & PIN) tại `%APPDATA%\ToolSlide\user_settings.json` (có fallback sang `online_library_url` dùng chung trong `app_config.json`), bộ icon riêng (`assets/app_icon.ico` & `assets/app_icon.png`), và tự kiểm tra / tự cập nhật `ToolSlide.exe` từ GitHub Releases (có chứng chỉ SSL `certifi` + fallback Windows `ROOT`).
- Bộ kiểm thử tính năng mới (7 file test): **43/43 pass** (có `tests/conftest.py` cô lập hoàn toàn AppData/Drive cache sang `tmp_path`, bao gồm `UserSettings` & `resolve_local_bucket_dir`, Word xuất/nhập `.docx`, Apps Script, `DriveLibraryClient` + cache tách theo `(kind, bucket)`, `OnlineLibraryDialog` + bộ chọn `Bài lẻ (Songs)`/`File ghép (List)` + xác nhận ghi đè + `build_drive_client`/`format_online_upload_status`, E2E thật trên cả 3 Tab & kiểm toán 3 theme).

## Thay đổi gần nhất (`feat/online-library`)
- **Đồng nhất cấu trúc thư mục Local & Online (`Worship/{Word,Powerpoint}/{Songs,List}`) & tối ưu DRY helper dùng chung:**
  - Dùng chung hằng số `DEFAULT_WORSHIP_ROOT`, `KIND_FOLDER_NAMES`, `BUCKET_FOLDER_NAMES` và helper `resolve_worship_root()`, `resolve_local_bucket_dir()` (so khớp tên thư mục con không phân biệt hoa/thường như Apps Script) trong `core/user_settings.py` & `core/drive_library.py`; giữ tương thích ngược 100% với các field cũ trong `UserSettings`.
  - Gọn hóa `SettingsDialog` thành **3 mục rõ ràng** không cần cuộn (`~470px`): (1) Thư mục gốc `Worship`, (2) Thư mục mẫu nền Slide (mặc định `Powerpoint/Songs`), (3) Kho Online (URL + PIN lưu cục bộ AppData + Hiện/Ẩn + Kiểm tra kết nối).
  - Rút gọn mã lặp ở cả 3 Tab (`ui/chord_tab.py`, `ui/slide_tab.py`, `ui/ppt_tab.py`) qua `build_drive_client()` và `format_online_upload_status()` trong `ui/online_library_dialog.py`; tự động tạo thư mục con `<Worship>/<Word|Powerpoint>/<Songs|List>` nếu chưa tồn tại khi xuất Local.
- **Tách bucket `Songs` / `List` trên Google Drive & URL kho chung trong `app_config.json`:**
  - Google Drive và Local cùng dùng cấu trúc `Word/Songs` (bài lẻ `.docx`), `Word/List` (file ghép `.docx`), `Powerpoint/Songs` (slide bài lẻ `.pptx`), `Powerpoint/List` (slide ghép `.pptx`).
  - `app_config.json` & `AppConfig` thêm `online_library_url` làm link kho chung mặc định; `ToolSlideApp` tự động dùng URL từ `app_config.json` nếu người dùng để trống trong Cài đặt, và `SettingsDialog` cho phép kiểm tra kết nối ngay hoặc ghi đè bằng URL riêng.
  - `OnlineLibraryDialog` thêm nút chọn `Bài lẻ (Songs)` / `File ghép (List)` trên thanh trên cùng; cache đĩa trong `DriveLibraryClient` tách riêng theo `(kind, bucket)` tránh trùng/xóa nhầm khi trùng tên file giữa 2 bucket.
  - Định tuyến tự động: Tab 1 (`Từng bài riêng` → `Word/Songs`, `Ghép 1 file` → `Word/List`), Tab 2 (slide bài lẻ → `Powerpoint/Songs`), Tab 3 (slide ghép → `Powerpoint/List`, mở `Kho Online` mặc định ở `Bài lẻ (Songs)`).
- **Xuất Word từng bài & Nhập nhiều `.docx`:** Thêm `export_songs_individually()` & `import_songs_from_docx()` trong `core/word_exporter.py` (giữ Title Case tiếng Việt, tách 1/2 cột, khôi phục tiêu đề + lời).
- **Kho Online 2 chiều (Google Drive via Apps Script):** Tạo `scripts/google_apps_script_library.gs`, `core/drive_library.py` (`DriveLibraryClient`, chuẩn hóa tìm kiếm tiếng Việt không dấu, cache đĩa thông minh theo `modifiedTime`, tải song song, kiểm tra PIN & chống ghi đè ngầm), và `ui/online_library_dialog.py` (`OnlineLibraryDialog`, `OverwriteConfirmDialog`, `upload_files_with_confirmation`).
- **Cài đặt Kho Online:** Mở rộng `UserSettings` (`online_library_url`, `online_library_pin`) và `SettingsDialog` (mục 5 kèm nút Hiện/Ẩn PIN & Kiểm tra kết nối nền không đơ UI).
- **Tab 1 (`Lời Nhạc (Word)`):** Thêm nút `Mở .docx` & `Kho Online`, chọn kiểu xuất (`Ghép 1 file` / `Từng bài riêng`) và nơi lưu (`Local` / `Online` / `Cả hai`, mặc định `Local`; chế độ `Online` xuất qua thư mục tạm và dọn sạch sau khi tải lên).
- **Tab 2 (`Tạo Slide`) & Tab 3 (`Ghép Slide`):** Thêm chọn nơi lưu `Local` / `Online` / `Cả hai` (mặc định `Local`, kiểm tra URL trước khi chạy, xác nhận ghi đè rõ ràng khi trùng tên trên Drive, dọn thư mục tạm khi lưu `Online`-only); Tab 3 có thêm nút `Kho Online` trên thanh `52px` để chọn & xem trước `.pptx` từ Drive tái sử dụng cache; nâng cấp `_safe_after` dùng `queue.SimpleQueue` + main-thread poller an toàn luồng; kiểm toán màu 3 theme pass 100%.

## Lệnh chạy nhanh
- Chạy từ mã nguồn: `.\.venv\Scripts\python.exe main.py`
- Chạy toàn bộ test: `.\.venv\Scripts\pytest.exe -v`
- Đóng gói `.exe`: `.\.venv\Scripts\python.exe build_exe.py`

## Việc tiếp theo
- Chờ phản hồi sử dụng thực tế trên bản `v1.2.4` từ người dùng để tiếp tục tinh chỉnh hoặc bổ sung tính năng mới nếu cần.
