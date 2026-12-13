# Active Context — Trạng Thái Hiện Tại

**Cập nhật lần cuối:** 2026-12-13

## Trạng thái hiện tại
- **Các tính năng cốt lõi (Giai đoạn 1–5) đã hoàn thiện và đạt 13/13 testcase `pytest`.**
- **Đang ở bước Lập Kế Hoạch Mở Rộng (Planning Only — CHƯA viết code mới):**
  - Người dùng yêu cầu lên kế hoạch thêm chức năng **hiển thị Preview các Slide Master để chọn** trên Tab PowerPoint:
    - Mặc định vẫn giữ **"Giữ nguyên nền gốc từng file"** (bảo toàn 100% tính năng sẵn có).
    - Nếu chọn 1 Slide Master trong Preview (từ các file đã chọn hoặc nạp từ file `.pptx`/`.potx` mẫu bên ngoài): **mọi slide sau khi ghép đều dùng background của Slide Master đã chọn**, trong khi **giữ nguyên toàn bộ định dạng khác** (font, cỡ chữ, màu chữ, vị trí shape, hiệu ứng...).
    - Kỹ thuật dự kiến: render thumbnail + background độ phân giải cao qua PowerPoint COM, áp background bằng `FollowMasterBackground = 0` + Fill/`UserPicture` thay vì đổi `slide.Design` để không làm nhảy màu/font chữ nội dung.
- Người dùng có thể chạy thử bản hiện tại ngay bằng lệnh:
  ```powershell
  .\.venv\Scripts\python.exe main.py
  ```
- **Chưa đóng gói `.exe`** (chờ nghiệm thu sau cùng).

## Kiến trúc đã triển khai
- [main.py](file:///d:/CODE/python/tool_slide/main.py) — Điểm khởi chạy ứng dụng.
- **Tính năng 1 (Ghép PowerPoint — độc lập):**
  - `core/ppt_merger.py`: Dùng `pywin32` COM (`Designs.Clone` + `Slides.InsertFromFile` + `CustomLayout` matching + khôi phục `FollowMasterBackground == 0`) để giữ nguyên 100% theme, Slide Master và background gốc của từng file nguồn, không đụng clipboard Windows.
  - `ui/ppt_tab.py`: Giao diện tối giản (chọn hàng loạt file, đổi thứ tự lên/xuống, thêm/xóa file, đặt tiêu đề file đích, chọn thư mục lưu, thanh tiến trình, mở file/thư mục).
- **Tính năng 2 (Xóa Hợp Âm & Xuất Word — độc lập):**
  - `core/chord_cleaner.py`: Xóa hợp âm `[Am]`, `[G7/B]`, `[Fmaj7]`..., phân biệt nhãn cấu trúc (`Bright`, `Bridge`, `Chorus`, `Điệp khúc`, `ĐK`, `Verse`...), chuẩn hóa khoảng trắng, ước lượng tràn trang (`estimate_page_fit`).
  - `core/word_exporter.py`: Gộp nhiều bài hát vào 1 file `.docx`, mỗi bài bắt đầu ở trang mới (`WD_SECTION.NEW_PAGE`), tiêu đề mặc định `24 pt` in đậm căn giữa, cấu trúc in đậm + nghiêng lề trái, lời mặc định `20 pt` lề trái, hỗ trợ chia 2 cột (`WD_SECTION.CONTINUOUS` + `w:cols w:num="2"`) mà vẫn giữ tiêu đề căn giữa toàn trang.
  - `ui/chord_tab.py`: Luồng Cách 1 (quản lý danh sách từng bài qua `+ Thêm bài`, chỉnh cỡ chữ & 1/2 cột riêng từng bài, Live Preview mô phỏng trực quan + cảnh báo tràn trang).
- **Giao diện chung:** `ui/theme.py`, `ui/app.py` (thiết kế sáng sạch, căn mép đồng đều).
- **Bộ kiểm thử (`tests/`):** `test_chord_cleaner.py`, `test_word_exporter.py`, `test_ppt_merger.py` (COM thật trên 3 deck khác theme/background), `test_ui_smoke.py`.

## Việc tiếp theo
- Chờ người dùng chạy thử giao diện và kiểm tra file PowerPoint / Word xuất ra.
- Khi người dùng xác nhận ổn → thực hiện Giai đoạn 6 (đóng gói `.exe` bằng `PyInstaller`).
