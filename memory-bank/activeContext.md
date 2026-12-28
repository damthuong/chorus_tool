# Active Context — Trạng Thái Hiện Tại

**Cập nhật lần cuối:** 2026-12-26  
**Phiên bản hiện hành:** `v1.3.2` (bổ sung kiểm tra mã PIN thực tế `verify_pin` trong `SettingsDialog`, tách lỗi `pin_not_configured`, nâng giới hạn sai PIN lên 20 lần; giữ nguyên các cải tiến `v1.3.1`)

## Trạng thái hiện tại
- Ứng dụng Desktop **Tool Slide & Lời Nhạc** hoạt động ổn định với đầy đủ **3 Tab** theo quy trình:
  1. **Tab 1 — `Lời Nhạc (Word)`** (`ui/chord_tab.py`, `core/chord_cleaner.py`, `core/word_exporter.py`).
  2. **Tab 2 — `Tạo Slide`** (`ui/slide_tab.py`, `core/slide_builder.py`).
  3. **Tab 3 — `Ghép Slide`** (`ui/ppt_tab.py`, `core/ppt_merger.py`, `core/ppt_preview.py`).
- Hỗ trợ **3 Theme** (`Daylight`, `Stage Dark`, `Midnight Studio`), cấu trúc thư mục Local thống nhất **1 thư mục gốc `Worship`** (`worship_root_dir`, mặc định `D:\Hội thánh\nhạc thánh\Worship`, tự định tuyến `Word/{Songs,List}` & `Powerpoint/{Songs,List}` trùng khớp 1-1 với Google Drive và tự tạo thư mục con khi xuất Local) + thư mục mẫu nền Slide (`slide_template_dir`, mặc định `Powerpoint/Songs`) + cấu hình Kho Online (Google Apps Script Web App URL & PIN) tại `%APPDATA%\ToolSlide\user_settings.json` (có fallback sang `online_library_url` dùng chung trong `app_config.json`), bộ icon riêng (`assets/app_icon.ico` & `assets/app_icon.png`), và tự kiểm tra / tự cập nhật `ToolSlide.exe` từ GitHub Releases (có chứng chỉ SSL `certifi` + fallback Windows `ROOT`).
- Bộ kiểm thử tự động toàn dự án (`pytest.ini` với `testpaths = tests`, `pythonpath = .`, marker `com` tự skip khi máy không có Office): **128 test** (bao gồm Microsoft Word COM thật đã sửa sạch `0x800706be`, PowerPoint COM thật, `tests/conftest.py` cô lập AppData/Drive cache/Worship root sang `tmp_path`, helper dùng chung `make_test_app` & `pump_until`, toàn bộ E2E Kho Online 2 chiều trên cả 3 Tab, cảnh báo 1 bài lưu List, kiểm toán 3 theme, bảo mật Apps Script, timeout COM/upload và hardening Updater).

## Thay đổi gần nhất (`v1.3.1` — Review Fixes & Release)
- **Bước 0 & Đợt 1A — Core & Security:** Xóa PIN khỏi lịch sử Git, chuyển Apps Script sang đọc `WRITE_PIN` từ `Script Properties` + rate-limit sai PIN 5 lần/15 phút + khóa `download`/`thumbnail` trong 4 thư mục Kho Online; ghép PPT luôn ghi file tạm rồi `os.replace` + kiểm tra khóa file đích sớm; tách `upload_timeout=150s` cho `DriveLibraryClient`; bổ sung timeout COM + cô lập queue + thu hẹp `_is_rpc_disconnect` ở `PowerPointWorker`; hardening `core/updater.py` (`$appPid`/`$bootPid`, dọn `.exe.new`, chặn Zip Slip).
- **Đợt 1B — UI & UX:** Đổi theme không reset thư mục tự chọn và không rescan template; nâng cấp update check ở `ToolSlideApp` qua `queue.SimpleQueue` an toàn luồng; tách `plan_individual_docx_stems`, hỏi xác nhận ghi đè file trùng trong `Word/Songs` (C4) và đồng bộ chế độ/tên file ở cảnh báo 1 bài Tab 1; tiền kiểm trùng tên trước khi upload & debounce tìm kiếm 200ms ở `OnlineLibraryDialog`; sửa `total=` ở Tab 2, thêm guard `_is_busy` & tôn trọng thư mục tự chọn ở Tab 3, tách `try/except` upload khỏi xuất Local; hiển thị rõ `Lưu tại: Kho Online (Songs/List)` và thống nhất thuật ngữ `Kho Online`.
- **Đợt 2 — Tests & Repo:** Bỏ sạch nhánh `PYTEST_CURRENT_TEST` trong `ui/app.py` và `ui/slide_tab.py` (thay bằng tham số constructor keyword-only rõ ràng + helper `make_test_app` trong `tests/conftest.py`); cô lập Worship root qua `TOOL_SLIDE_WORSHIP_ROOT`; gom `pump_until` dùng chung; thêm `pytest.ini` + marker `com` tự skip khi thiếu Office; sửa `0x800706be` ở `tests/test_word_exporter.py`; tạo `requirements-dev.txt`, mở theo dõi `docs/` sau khi quét sạch secret, đồng bộ quy tắc commit trong `.agents/rules/project-conventions.md` với `GEMINI.md`.
- **Kiểm tra kết nối Kho Online thực tế (Đọc + PIN) & nâng giới hạn sai PIN (`scripts/google_apps_script_library.gs`, `core/drive_library.py`, `ui/app.py`, `ui/online_library_dialog.py`):**
  - Tách `_verifyWritePin(payload)` trong Apps Script, thêm endpoint `action === "verify_pin"`, tách mã lỗi `pin_not_configured` khỏi `invalid_pin`, nâng `PIN_FAIL_MAX_ATTEMPTS` từ `5` lên `20` (chưa thêm `resetPinLock()`, để sau).
  - Thêm `OnlinePinCheckResult` và `DriveLibraryClient.verify_pin()`; mở rộng `OnlinePingResult.pin_status`; `upload_file()` và `upload_files_with_confirmation()` xử lý dừng sớm với `pin_not_configured`.
  - Nút **`Kiểm tra kết nối`** trong `SettingsDialog` kiểm tra tuần tự `ping()` rồi `verify_pin()` (nếu có nhập PIN) và phân biệt rõ các trạng thái: hợp lệ (xanh), chưa nhập PIN / Apps Script cũ thiếu `verify_pin` (vàng), sai PIN / chưa cấu hình `WRITE_PIN` / đang khóa 15 phút (đỏ).
  - Bổ sung test thực tế HTTP server cục bộ + thao tác nút bấm thật trên `SettingsDialog` (`tests/test_drive_library.py`, `tests/test_online_settings.py`, `tests/fake_apps_script_server.py`: 20/20 pass, không mock cốt lõi).
- **Sửa lỗi tự cập nhật `.exe`, nâng cấp GitHub Actions Release & loại bỏ mock cốt lõi trong bộ test:**
  - Sửa `core/updater.py` (`CREATE_NO_WINDOW | CREATE_NEW_PROCESS_GROUP` thay `DETACHED_PROCESS`).
  - Nâng cấp `.github/workflows/release.yml`: tự kích hoạt khi `push` vào `main` có thay đổi `app_config.json` (và `workflow_dispatch`), tự đọc `app_version`, bỏ qua nếu tag `v<app_version>` đã tồn tại, ngược lại tự build `dist/ToolSlide.exe`, tự tạo tag và phát hành GitHub Release (người dùng chỉ cần đổi `app_version` và `git push origin main`).
  - Chuyển toàn bộ các test đang mock phần cốt lõi sang chạy thực tế: `tests/test_updater.py` (12/12 pass với HTTP server cục bộ thật, repo Git cục bộ thật, ZIP thật, PowerShell thật trên thư mục Unicode & PE `.exe` thật, nút cập nhật UI thật), `tests/test_first_slide_preview.py` (4/4 pass với PowerPoint COM thật & CTk widget thật), `tests/test_tabs23_online_e2e.py` (11/11 pass với PowerPoint COM thật), và `tests/test_ui_smoke.py` (15/15 pass với luồng nền thật & PowerPoint COM thật); siết chặt quy tắc cấm mock cốt lõi trong `GEMINI.md`.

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
- Chờ người dùng xác nhận commit & `git push origin main` cho đợt cập nhật workflow Release tự động + bộ test thực tế (và lần tới muốn ra bản mới chỉ cần tăng `app_version` trong `app_config.json` rồi `git push origin main`).
