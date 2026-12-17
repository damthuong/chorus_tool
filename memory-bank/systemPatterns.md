# System Patterns & Quyết Định Kiến Trúc

## 1. Kiến trúc Module
Tách biệt hoàn toàn nghiệp vụ (`core/`), giao diện (`ui/`) và tài nguyên (`assets/`) để dễ kiểm thử bằng `pytest` và đóng gói `.exe`:
- `main.py`: Điểm khởi chạy ứng dụng GUI.
- `app_config.json` & `core/updater.py`: Cấu hình phiên bản (`app_version`), kiểm tra bản mới từ GitHub (`certifi` + fallback Windows `ROOT`), tự cập nhật qua Git/ZIP hoặc tự tải & thay thế `ToolSlide.exe` từ GitHub Releases bằng PowerShell `-EncodedCommand`.
- `core/user_settings.py`: Lưu cài đặt cá nhân (4 đường dẫn thư mục + `theme_id`) tại `%APPDATA%\ToolSlide\user_settings.json`.
- `core/chord_cleaner.py` & `core/word_exporter.py`: Lọc hợp âm, phân loại dòng (`title`, `structure`, `lyric`, `empty`), `trim_edge_markers`, chia 2 cột cân bằng, đo tràn trang A4 khớp Microsoft Word (TrueType `OS/2 + hhea` + `draw.textlength()`), và xuất `.docx` chuẩn tiếng Việt (`w:rFonts`, `WD_SECTION.NEW_PAGE`, `WD_BREAK.COLUMN`).
- `core/ppt_worker.py`: Background worker dùng chung quản lý duy nhất 1 tiến trình `POWERPNT.EXE` (COM STA thread) cho cả ghép slide, tạo slide và xuất preview; đóng sạch khi thoát app.
- `core/slide_builder.py`: Chia slide 2–3 dòng không trộn đoạn, `parse_script_to_slides()` hỗ trợ `Enter×1`/`Enter×2` + lọc hợp âm + `hide_structure_labels`, đọc style/hình học thật từ XML `.pptx` (`theme1.xml`, `slideMaster1.xml`, `p:sldSz`, `a:xfrm`, `a:bodyPr`), render ảnh preview 16:9 bằng Pillow khớp 1:1 với PowerPoint, và xuất `.pptx` kế thừa trực tiếp Slide 1/Slide 2 mẫu qua `run_in_ppt_worker`.
- `core/ppt_merger.py` & `core/ppt_preview.py`: Ghép PowerPoint giữ 100% theme/background gốc hoặc áp ảnh nền chung (xóa shape nền textless + chèn ảnh dưới nội dung trên Master); xuất thumbnail slide 1 và ảnh nền xóa chữ (đệ quy cả `Group`/`Table`) có cache đĩa phiên bản hóa (`slide1-v2`).
- `ui/theme.py`, `ui/app.py`, `ui/chord_tab.py`, `ui/slide_tab.py`, `ui/ppt_tab.py`: Giao diện `customtkinter` 3 tab, 3 theme, autohide scrollbar, `retheme_frame_fast()`.
- `assets/app_icon.ico`, `assets/app_icon.png`: Bộ icon riêng cho `ToolSlide`.

## 2. Quyết Định Kỹ Thuật Trọng Tâm
- **PowerPoint COM qua Worker đơn (`core/ppt_worker.py`):** Mọi thao tác PowerPoint chạy tuần tự trên 1 STA thread duy nhất có `CoInitialize()`/`CoUninitialize()`, tránh xung đột nhiều tiến trình `POWERPNT.EXE` và dọn sạch file tạm trong `try...finally`.
- **Hiệu năng UI CustomTkinter:**
  - Khởi động chỉ dựng trước Header + Tab 1, dựng ngầm Tab 2 & 3 sau `250ms`; trì hoãn quét PowerPoint mẫu Tab 2 (`ensure_templates_scanned`) sang lần đầu mở Tab 2.
  - Đổi theme tại chỗ chỉ cập nhật ngay Header + Tab đang hiển thị (`_dirty_theme_tabs` cho 2 tab ẩn), dùng `retheme_frame_fast()` tránh `CTkFrame.configure(fg_color=...)` đệ quy vẽ lại con cháu 2–4 lần.
  - Không dùng `self.withdraw()` trước `mainloop()` (tránh cờ `_withdraw_called_before_window_exists` của CustomTkinter) và không dùng Win32 `WM_SETREDRAW` (gây kẹt repaint trên `tk.Canvas`).
- **Đồng bộ Icon Windows:** Đặt `SetCurrentProcessExplicitAppUserModelID("ToolSlide.DesktopApp")` + `iconbitmap(default=...)` + `iconphoto(True, ...)` ngay lúc khởi tạo `ToolSlideApp` để vô hiệu hóa icon CTk trễ 200ms và khớp 100% với `--icon` trong `build_exe.py`.
