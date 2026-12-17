# Active Context — Trạng Thái Hiện Tại

**Cập nhật lần cuối:** 2026-12-17  
**Phiên bản hiện hành:** `v1.2.4` (đã đóng gói `dist/ToolSlide.exe` và phát hành GitHub Release `v1.2.4`)

## Trạng thái hiện tại
- Ứng dụng Desktop **Tool Slide & Lời Nhạc** hoạt động ổn định với đầy đủ **3 Tab** theo quy trình:
  1. **Tab 1 — `Lời Nhạc (Word)`** (`ui/chord_tab.py`, `core/chord_cleaner.py`, `core/word_exporter.py`).
  2. **Tab 2 — `Tạo Slide`** (`ui/slide_tab.py`, `core/slide_builder.py`).
  3. **Tab 3 — `Ghép Slide`** (`ui/ppt_tab.py`, `core/ppt_merger.py`, `core/ppt_preview.py`).
- Hỗ trợ **3 Theme** (`Daylight`, `Stage Dark`, `Midnight Studio`), cài đặt 4 thư mục lưu riêng biệt tại `%APPDATA%\ToolSlide\user_settings.json`, bộ icon riêng (`assets/app_icon.ico` & `assets/app_icon.png`), và tự kiểm tra / tự cập nhật `ToolSlide.exe` từ GitHub Releases (có chứng chỉ SSL `certifi` + fallback Windows `ROOT`).
- Bộ kiểm thử tự động `.\.venv\Scripts\pytest.exe -v`: **55/55 pass** (bao gồm kiểm thử Microsoft Word COM thật, PowerPoint COM thật và kiểm toán màu toàn cây widget ở cả 3 theme).

## Thay đổi gần nhất (v1.2.4)
- **Tab 1 (`Lời Nhạc (Word)`):** Bỏ checkbox `Bỏ ngoặc [ ]`; mặc định xóa sạch mọi cặp `[...]` (cả hợp âm lẫn `[x2]`...), riêng nhãn cấu trúc (`[Chorus]`, `[Điệp khúc]`, `[Verse]`...) thì bỏ `[]` giữ chữ in đậm nghiêng; sửa lỗi cắt chữ `Xem trước (Word)` và rút gọn badge tràn trang.
- **Tab 2 (`Tạo Slide`):** Bỏ hẳn ô `Lời gốc`, chỉ giữ 1 ô `Chỉnh Slide` duy nhất có hint căn giữa cân đối với khung xem trước 16:9; bảo toàn 100% phần đã tinh chỉnh khi bật/tắt `Ẩn [Verse]/[Chorus]`; thêm `<Font mẫu> (Mẫu)` & `<Cỡ chữ mẫu> (Mẫu)` lên đầu dropdown; tự mở lại dải preview mẫu khi không chọn mẫu.
- **Tab 3 (`Ghép Slide`):** Bỏ 6 dấu chấm thừa `⋮⋮` đầu mỗi dòng danh sách file (giữ nguyên kéo thả trên cả dòng); đồng bộ thanh tiêu đề đầu tiên của cả 3 tab về đúng `52px`; tự mở lại dải preview nền khi không chọn nền.
- **Hiệu năng & Icon:** Khởi động dựng nhanh Tab 1 trước rồi dựng ngầm Tab 2 & 3 sau `250ms`, trì hoãn quét PowerPoint mẫu sang lần đầu mở Tab 2; đổi theme lười cho tab ẩn (`_dirty_theme_tabs`) kết hợp `retheme_frame_fast()` (giảm thời gian retheme các card chính ~4.5 lần); tạo bộ icon riêng `assets/app_icon.ico` & `.png` đồng bộ từ file `.exe` đến thanh Taskbar.
- **Dọn tài liệu `.md`:** Dời `BUILD_EXE_GUIDE.md` vào `docs/` (đã ignore trong `.gitignore`), xóa `CODE_REVIEW.md` cũ, rút gọn và đồng bộ toàn bộ `memory-bank/` theo `v1.2.4`.

## Lệnh chạy nhanh
- Chạy từ mã nguồn: `.\.venv\Scripts\python.exe main.py`
- Chạy toàn bộ test: `.\.venv\Scripts\pytest.exe -v`
- Đóng gói `.exe`: `.\.venv\Scripts\python.exe build_exe.py`

## Việc tiếp theo
- Chờ phản hồi sử dụng thực tế trên bản `v1.2.4` từ người dùng để tiếp tục tinh chỉnh hoặc bổ sung tính năng mới nếu cần.
