# System Patterns & Quyết Định Kiến Trúc

## 1. Kiến trúc Module
Tách biệt hoàn toàn phần xử lý nghiệp vụ (`core/`) và phần giao diện (`ui/`) để dễ kiểm thử bằng `pytest` và thuận tiện đóng gói `.exe`:
- `main.py`: Khởi chạy ứng dụng GUI.
- `core/ppt_merger.py`: Ghép PowerPoint qua COM Automation.
- `core/chord_cleaner.py`: Tách hợp âm, chuẩn hóa khoảng trắng, phân loại dòng (`title`, `structure`, `lyric`, `empty`).
- `core/word_exporter.py`: Tạo file `.docx` với `python-docx`.
- `app_config.json` & `core/updater.py`: Cấu hình `app_version`, kiểm tra bản mới nhất từ remote Git (`git fetch` + `git show <remote>/<branch>:app_config.json`, fallback raw GitHub) và cập nhật an toàn qua `git pull --ff-only`.
- `core/user_settings.py`: Lưu cài đặt cá nhân người dùng (`ppt_output_dir`, `word_output_dir`) tại `%APPDATA%\ToolSlide\user_settings.json` (tách biệt với `app_config.json` để giữ nguyên cài đặt khi cập nhật app hoặc chạy `.exe`).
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
- **Chia 2 cột cân bằng theo khổ & Tiêu đề căn giữa toàn trang:**
  - Đầu trang bài hát là Section 1 cột để render **Tiêu đề** (`Pt(24)` mặc định, Bold, Center).
  - Nếu bài đó chọn `columns == 2`, chèn ngay `doc.add_section(WD_SECTION.CONTINUOUS)` và set XML `<w:cols w:num="2" w:space="420"/>` (khoảng ~0.3 inch).
  - Dùng hàm `split_lines_for_two_columns` trong `core/chord_cleaner.py` (tính trọng số dòng thực tế có tính wrap theo cỡ chữ, ưu tiên chia giữa các đoạn nếu đủ cân và tự chuyển sang chia theo dòng khi có đoạn quá dài; hỗ trợ `column_split_line: int | None` để người dùng dịch điểm chia **từng dòng một** bằng nút `◀ / ▶`, đồng thời cắt bỏ dòng trống đầu/cuối mỗi cột).
  - Trong `core/word_exporter.py`, render Cột 1 → đặt **Column Break (`<w:br w:type="column"/>`) ở đầu paragraph đầu tiên của Cột 2** (trước run text đầu tiên) để tránh sinh dòng trống vô hình ở đỉnh Cột 2, đảm bảo dòng đầu Cột 1 và Cột 2 ngang hàng tuyệt đối.
  - Trên `ui/chord_tab.py`, khi `columns == 2`, Live Preview hiển thị Tiêu đề căn giữa phía trên và 2 khung lời trái–phải song song dùng đúng kết quả chia cột từ `core/chord_cleaner.py`; `Cỡ chữ lời` và `Font` dùng `CTkComboBox` cho phép chọn nhanh hoặc nhập tay trực tiếp.
  - Khi chuyển sang bài tiếp theo bằng `WD_SECTION.NEW_PAGE`, đặt lại `<w:cols w:num="1"/>` cho tiêu đề của bài mới.
