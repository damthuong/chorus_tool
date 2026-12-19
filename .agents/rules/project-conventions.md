---
description: Quy chuẩn kỹ thuật và định dạng cho 3 tính năng Lời Nhạc (Word), Tạo Slide và Ghép Slide
---

# Quy Chuẩn Kỹ Thuật Dự Án

## 1. Kiến Trúc Chung
- **Loại ứng dụng:** Desktop App cho Windows, viết bằng Python 3.10+, giao diện `customtkinter` gồm **3 Tab** theo đúng thứ tự quy trình:
  1. **Tab 1:** `Lời Nhạc (Word)` (`core/chord_cleaner.py`, `core/word_exporter.py`, `ui/chord_tab.py`)
  2. **Tab 2:** `Tạo Slide` (`core/slide_builder.py`, `ui/slide_tab.py`)
  3. **Tab 3:** `Ghép Slide` (`core/ppt_merger.py`, `core/ppt_preview.py`, `ui/ppt_tab.py`)
- **Dùng chung:** `main.py`, `app_config.json`, `build_exe.py`, `assets/app_icon.ico`, `assets/app_icon.png`, `core/ppt_worker.py`, `core/user_settings.py`, `core/updater.py`, `ui/app.py`, `ui/theme.py`.
- **Nguyên tắc thẩm mỹ giao diện:**
  - Hỗ trợ 3 Theme (`Daylight`, `Stage Dark`, `Midnight Studio`) đổi mượt tại chỗ bằng `retheme_frame_fast()` + lazy theme cho tab ẩn.
  - Căn thẳng mép trái–phải đồng đều (Equal Edges), thanh đầu tiên của cả 3 tab đồng nhất chiều cao `52px`, tự ẩn scrollbar khi chưa tràn, bộ icon riêng đồng bộ từ file `.exe` đến thanh Taskbar.
  - Ngôn ngữ UI tiếng Việt ngắn gọn, rõ nghĩa; thông báo lỗi lưu file (file đang mở trong Word/PowerPoint) bằng tiếng Việt dễ hiểu.

## 2. Tab 1 — Lời Nhạc (Word) (`.docx`)
- Quản lý danh sách từng bài hát (`Bài 1`, `Bài 2`, ...) kèm `+ Thêm bài`, `Lên`, `Xuống`, `Xóa bài`, nút `Gọn lời`, `Mở .txt`, hỗ trợ Undo/Redo (`Ctrl+Z`/`Ctrl+Y`).
- **Xóa hợp âm & ngoặc vuông:** Mặc định xóa sạch mọi cặp `[...]` (cả hợp âm `[Am]`, `[G7/B]` lẫn ghi chú `[x2]`...); riêng nhãn cấu trúc (`Bright`, `Bridge`, `Chorus`, `Điệp khúc`, `ĐK`, `Verse`, `Phiên khúc`, `Pre-Chorus`, `Intro`, `Outro`, `Tag`, `Ending`, `Coda`...) thì **bỏ `[]`, giữ chữ in đậm + nghiêng**.
- **Định dạng & Phân trang Word:**
  - Gộp nhiều bài vào 1 file `.docx`, **mỗi bài hát nằm trên 1 trang Word riêng** (`WD_SECTION.NEW_PAGE`).
  - Tiêu đề bài mặc định cỡ **24 pt**, in đậm, căn giữa; Cấu trúc in đậm + nghiêng; Lời mặc định **20 pt** (tùy chỉnh nhanh hoặc nhập tay `8–48 pt` và tên font).
  - Hỗ trợ chia **1 cột / 2 cột** cân bằng (Continuous Section Break + `WD_BREAK.COLUMN` đầu paragraph đầu cột 2, có nút `◀ Tự động ▶` dịch từng dòng), ước lượng tràn trang khớp Microsoft Word A4 thật.
  - Thiết lập đầy đủ XML `w:rFonts` cho chữ tiếng Việt có dấu.

## 3. Tab 2 — Tạo Slide (`.pptx`)
- Nhập trực tiếp vào 1 ô `Chỉnh Slide` duy nhất (`Enter × 1`: xuống dòng trong slide, `Enter × 2`: sang slide mới) hoặc kéo từ Tab Word (`Lấy từ Tab Word`), tự chia 2–3 dòng cân bằng không trộn khổ.
- Bật/tắt `Ẩn [Verse]/[Chorus]` luôn bảo toàn phần đã tinh chỉnh tay; dropdown `Font` & `Cỡ chữ lời` luôn ghim `<Font mẫu> (Mẫu)` & `<Cỡ chữ mẫu> (Mẫu)` ở đầu danh sách khi chọn mẫu.
- Live Preview sân khấu `16:9` khớp 1:1 tỷ lệ và xuống dòng với PowerPoint thật; xuất file `.pptx` riêng từng bài (Title Case đủ dấu `Ngợi Khen Cha.pptx`), kế thừa Slide 1 Tiêu đề & Slide 2 Lời từ mẫu `.pptx` hoặc ảnh nền qua `run_in_ppt_worker`.

## 4. Tab 3 — Ghép Slide (`.pptx`)
- Chọn hàng loạt file PowerPoint, đổi thứ tự trực tiếp bằng kéo thả nổi hoặc nút `▲`/`▼`, xóa từng dòng hoặc `Xóa hết`.
- Dùng `pywin32` PowerPoint COM Automation qua `core/ppt_worker.py` (1 tiến trình `POWERPNT.EXE` duy nhất, dọn sạch trong `try...finally`), luôn giữ nguyên 100% theme & background gốc từng file hoặc áp nền chung từ slide đầu / file PowerPoint hay ảnh ngoài.
- Tự thu gọn dải preview sau khi chọn nền và tự mở lại khi không còn nền nào được chọn (cả Tab 2 & Tab 3).

## 5. Nguyên Tắc Bảo Toàn Tính Năng & Kiểm Thử (Bắt Buộc)
- **Cô lập theo module & tab:** Không tạo phụ thuộc chéo làm thay đổi ở tab này ảnh hưởng tab khác; chỉ chỉnh sửa đúng phạm vi yêu cầu, không phá vỡ tính năng sẵn có.
- **Phạm vi kiểm thử theo ngữ cảnh:**
  - Khi **thêm, xóa hoặc sửa một tính năng**: chỉ chạy kiểm thử các function / test case **liên quan trực tiếp đến tính năng đó**.
  - Khi **build app `.exe`**: bắt buộc chạy kiểm thử **toàn bộ** bộ test (`.\.venv\Scripts\pytest.exe -v`).
- **Tiêu chuẩn viết test case:** Test case tạo mới **phải khởi chạy app thực tế và thao tác trực tiếp trên app** (tương tác UI/widget thật, kiểm tra hành vi và kết quả thực tế), tuyệt đối không mock sơ sài hay mặc định cho đúng.

## 6. Đóng Gói `.exe` & Phát Hành Bản Mới
- Chỉ đóng gói `.exe` bằng `PyInstaller` khi người dùng xác nhận ổn hoặc ra lệnh rõ ràng.
- **Quy trình bắt buộc mỗi khi phát hành bản `.exe` mới:**
  1. Tăng `"app_version"` trong `app_config.json`.
  2. Chạy toàn bộ `.\.venv\Scripts\pytest.exe -v` xác nhận pass 100%.
  3. Chạy `.\.venv\Scripts\python.exe build_exe.py` đóng gói lại `dist/ToolSlide.exe` (tích hợp icon `assets/app_icon.ico` & `certifi`).
  4. **Chỉ khi người dùng yêu cầu rõ ràng** (tuân thủ `GEMINI.md`): commit, gắn tag `vX.Y.Z`, push lên nhánh `main` và **tạo GitHub Release đính kèm file `ToolSlide.exe`** (giữ đúng tên `ToolSlide.exe`) để đường dẫn cố định `releases/latest/download/ToolSlide.exe` luôn tự trỏ tới bản mới nhất.
