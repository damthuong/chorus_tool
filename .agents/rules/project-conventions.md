---
description: Quy chuẩn kỹ thuật và định dạng cho 2 tính năng ghép PowerPoint và tách hợp âm xuất Word
---

# Quy Chuẩn Kỹ Thuật Dự Án

## 1. Kiến Trúc Chung
- **Loại ứng dụng:** Desktop App cho Windows, viết bằng Python 3.10+, giao diện `customtkinter` gồm 2 Tab:
  - Tab 1: Ghép PowerPoint
  - Tab 2: Xóa Hợp Âm & Xuất Word
- **Nguyên tắc thẩm mỹ giao diện (áp dụng tư duy `taste-skill` vào `customtkinter`):**
  - Giao diện sáng sạch, độ tương phản cao, viền hairline mảnh, 1 màu nhấn duy nhất cho nút hành động chính (không dùng gradient hay màu mặc định thô).
  - Căn thẳng mép trái–phải đồng đều (Equal Edges) giữa header, nội dung chính và thanh đáy trên cùng một hệ lưới padding.
  - Ngôn ngữ UI tối giản, rõ nghĩa; phản hồi hover/active tinh tế, không nhồi nhét card hay tùy chọn thừa.
- **Cấu trúc thư mục dự kiến:** `main.py`, `core/` (`ppt_merger.py`, `chord_cleaner.py`, `word_exporter.py`), `ui/` (`app.py`, `ppt_tab.py`, `chord_tab.py`), `tests/`.

## 2. Tính Năng 1 — Ghép PowerPoint
- **Luồng UI tối giản theo yêu cầu người dùng:**
  1. Hiển thị phần chọn file cho phép chọn **1 loạt toàn bộ các file `.pptx`/`.ppt`** muốn ghép.
  2. Hiển thị danh sách đúng theo **thứ tự đã chọn**.
  3. Cho phép **thay đổi thứ tự** (lên/xuống), **thêm file**, hoặc **xóa file** sau khi đã chọn.
  4. Chỉ cần **đặt tiêu đề / tên file đích** (mặc định thư mục lưu có thể gợi ý sẵn hoặc cho chọn nhanh), không nhồi thêm các tùy chọn theme gây rối.
- **Yêu cầu kỹ thuật:**
  - Dùng `pywin32` (PowerPoint COM Automation với Microsoft PowerPoint đã cài trên máy).
  - **Luôn giữ nguyên 100% theme và background nguồn** (dùng cơ chế Copy + Paste Source Formatting, không dùng `InsertFromFile` làm mất theme gốc).
  - Đảm bảo dọn dẹp COM (`CoInitialize`/`CoUninitialize`) và đóng tiến trình `POWERPNT.EXE` trong `try...finally`.

## 3. Tính Năng 2 — Xóa Hợp Âm & Xuất Word (`.docx`)
- **Luồng UI chính (Quản lý danh sách từng bài hát):**
  - Sử dụng danh sách bài (`Bài 1`, `Bài 2`, ...) với nút **`+ Thêm bài`**, đổi thứ tự lên/xuống, xóa bài.
  - Mỗi bài có ô **Tiêu đề bài**, ô dán text hợp âm, Live Preview riêng và cấu hình riêng (**1 cột / 2 cột**, **Cỡ chữ lời** mặc định `20 pt`).
- **Xóa hợp âm:**
  - Xóa các hợp âm trong ngoặc vuông `[...]` (ví dụ `Hãy[Am] tôn vinh Ngài` -> `Hãy tôn vinh Ngài`), gom khoảng trắng thừa nhưng giữ nguyên ngắt dòng và khoảng trắng phân đoạn giữa các khổ.
  - Phân biệt chính xác hợp âm âm nhạc (`[Am]`, `[G7/B]`, `[Fmaj7]`...) với nhãn cấu trúc (`[Chorus]`, `[Điệp khúc]`, `[Bright]`, `[Bridge]`...).
- **Quy chuẩn định dạng & Phân trang Word (Bắt Buộc):**
  - **Gộp nhiều bài vào 1 file & Mỗi bài 1 trang:** Cho phép gộp nhiều bài hát vào 1 file `.docx`, tự động ngắt trang để **mỗi bài hát nằm trên 1 trang Word riêng**.
  - **Tiêu đề từng bài:** Mặc định cỡ **24 pt** (có thể tùy chỉnh), **in đậm**, **căn giữa** ngang toàn trang.
  - **Các cấu trúc** (`Bright`, `Bridge`, `Chorus`, `Điệp khúc`, `ĐK`, `Verse`, `Phiên khúc`, `Pre-Chorus`, `Intro`, `Outro`, `Tag`, `Ending`, `Coda`...): **Viết nghiêng + in đậm** (*Bold + Italic*), cỡ mặc định **20 pt** (theo cỡ chữ lời), **lề trái**.
  - **Nội dung text bài hát:** Mặc định cỡ **20 pt** (có thể tùy chỉnh giảm/tăng nếu bài bị dài quá 1 trang), chữ thường, **căn lề trái**.
  - **Chia 2 cột khi bài dài:** Hỗ trợ tùy chọn chia **1 cột / 2 cột** (chung hoặc riêng từng bài); dùng Continuous Section Break (`w:cols w:num="2"`) để phần lời chia 2 cột mà tiêu đề vẫn căn giữa toàn trang.
  - Thiết lập đầy đủ XML `w:rFonts` trong `python-docx` để hiển thị chuẩn tiếng Việt có dấu.

## 4. Nguyên Tắc Bảo Toàn Tính Năng Khi Nâng Cấp / Bảo Trì (Bắt Buộc)
- **Cô lập theo module & tab:** Mỗi tính năng phải tách biệt rõ ràng giữa `core/` và `ui/` (`ppt_merger.py` + `ppt_tab.py` độc lập hoàn toàn với `chord_cleaner.py` + `word_exporter.py` + `chord_tab.py`). Không tạo phụ thuộc chéo làm tính năng này ảnh hưởng tính năng kia.
- **Không phá vỡ tính năng sẵn có:** Khi người dùng yêu cầu **thêm, sửa hoặc xóa** một tính năng, chỉ chỉnh sửa đúng phạm vi của tính năng đó; tuyệt đối không tự ý thay đổi logic, luồng thao tác, định dạng đầu ra hay giao diện của các tính năng đang chạy ổn trước đó.
- **Kiểm thử hồi quy bắt buộc:** Trước khi báo hoàn thành bất kỳ thay đổi nào, phải chạy lại toàn bộ bộ test (`pytest`) của **tất cả các tính năng hiện có** (kể cả những phần không sửa trực tiếp) để xác nhận không có lỗi phát sinh.

## 5. Đóng Gói `.exe` & Phát Hành Bản Mới
- **Không** tự động đóng gói `.exe` trong quá trình code ban đầu; chỉ thực hiện đóng gói bằng `PyInstaller` sau khi người dùng kiểm thử và xác nhận ổn định (hoặc khi có lệnh rõ ràng).
- **Quy trình bắt buộc mỗi khi cập nhật / phát hành lại file `.exe`:**
  1. Tăng trường `"app_version"` trong `app_config.json`, commit và push lên nhánh `main`.
  2. Chạy `.\.venv\Scripts\python.exe build_exe.py` để đóng gói lại `dist/ToolSlide.exe`.
  3. **Tạo Release mới trên GitHub và đính kèm file `ToolSlide.exe`** (giữ đúng tên file `ToolSlide.exe`) để đường dẫn cố định `https://github.com/damthuong/chorus_tool/releases/latest/download/ToolSlide.exe` luôn tự trỏ tới bản mới nhất cho tính năng tự cập nhật.
