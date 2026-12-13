# System Patterns & Quyết Định Kiến Trúc

## 1. Kiến trúc Module
Tách biệt hoàn toàn phần xử lý nghiệp vụ (`core/`) và phần giao diện (`ui/`) để dễ kiểm thử bằng `pytest` và thuận tiện đóng gói `.exe`:
- `main.py`: Khởi chạy ứng dụng GUI.
- `core/ppt_merger.py`: Ghép PowerPoint qua COM Automation.
- `core/chord_cleaner.py`: Tách hợp âm, chuẩn hóa khoảng trắng, phân loại dòng (`title`, `structure`, `lyric`, `empty`).
- `core/word_exporter.py`: Tạo file `.docx` với `python-docx`.
- `ui/app.py`, `ui/ppt_tab.py`, `ui/chord_tab.py`: Giao diện `customtkinter`.

## 2. Quyết Định Kỹ Thuật Trọng Tâm

### A. Ghép PowerPoint giữ 100% theme & background nguồn
- **Không dùng `python-pptx`** để ghép slide vì không hỗ trợ sao chép trọn vẹn Slide Master, background, media và hiệu ứng giữa các file khác theme.
- **Không dùng `Slides.InsertFromFile` mặc định** trong COM vì PowerPoint sẽ tự động ép theme của file đích lên các slide được chèn vào.
- **Giải pháp chọn dùng (`pywin32` COM Automation):**
  - Mở PowerPoint ẩn bằng `DispatchEx("PowerPoint.Application")`.
  - Sao chép slide từ từng file nguồn và dán vào file đích bằng lệnh giữ nguyên định dạng nguồn (`CommandBars.ExecuteMso("PasteSourceFormatting")` hoặc thiết lập giữ Slide Master/Design gốc của slide nguồn).
  - Chạy trên background thread có gọi `pythoncom.CoInitialize()` / `pythoncom.CoUninitialize()`.
  - Đóng mọi Presentation và `Quit()` tiến trình PowerPoint trong khối `try...finally` để không treo tiến trình `POWERPNT.EXE`.

### B. Nhận diện hợp âm vs cấu trúc bài hát (`chord_cleaner.py`)
- Hợp âm trong `[...]` được nhận diện bằng Regex chặt chẽ trên nốt gốc `[A-G]` (cùng `#`, `b`, `m`, `maj`, `min`, `dim`, `aug`, `sus`, `add`, số bậc, `/Bass`, `N.C.`), tránh nhận nhầm các từ tiếng Anh/Việt như `[Chorus]`, `[Coda]`, `[Bridge]`, `[Bright]`, `[Ending]`, `[ĐK]`, `[Điệp khúc]`.
- Hỗ trợ cả trường hợp nhiều hợp âm trong 1 ngoặc (`[Am G]`, `[C - G/B]`) và chuẩn hóa khoảng trắng sau khi xóa (`Hãy[Am] tôn vinh Ngài` → `Hãy tôn vinh Ngài`, `Hãy [Am] tôn` → `Hãy tôn`).
- Nhận diện cấu trúc không phân biệt hoa/thường (gồm cả `bright` theo cách viết người dùng và `bridge`, `chorus`, `điệp khúc`, `đk`, `verse`, `phiên khúc`...), hỗ trợ cả đứng riêng 1 dòng lẫn đứng đầu dòng lời.

### C. Xuất Word tiếng Việt chuẩn, mỗi bài 1 trang & chia 2 cột (`word_exporter.py`)
- Thiết lập đồng bộ `w:rFonts` (`ascii`, `hAnsi`, `cs`) trên cả Style `Normal` và từng `run` để tránh lỗi font trên chữ tiếng Việt có dấu.
- Hỗ trợ gộp danh sách nhiều bài hát (`SongBlock` gồm nội dung đã parse + cấu hình riêng `lyric_font_size`, `title_font_size`, `columns`: `1` hoặc `2`).
- **Mỗi bài 1 trang:** Sử dụng `doc.add_section(WD_SECTION.NEW_PAGE)` giữa các bài hát (từ bài thứ 2 trở đi) để mỗi bài luôn bắt đầu ở đầu trang mới.
- **Chia 2 cột mà Tiêu đề vẫn căn giữa toàn trang:**
  - Đầu trang bài hát là Section 1 cột để render **Tiêu đề** (`Pt(24)` mặc định, Bold, Center).
  - Nếu bài đó chọn `columns == 2`, chèn ngay `doc.add_section(WD_SECTION.CONTINUOUS)` và set XML `<w:cols w:num="2" w:space="420"/>` (khoảng ~0.3 inch) để phần `structure` (`Bold + Italic`, Left) và `lyric` (`Regular`, Left) tự động chia thành 2 cột trên cùng trang đó.
  - Khi chuyển sang bài tiếp theo bằng `WD_SECTION.NEW_PAGE`, đặt lại `<w:cols w:num="1"/>` cho tiêu đề của bài mới.
