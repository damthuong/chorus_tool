# Active Context — Trạng Thái Hiện Tại

**Cập nhật lần cuối:** 2026-12-15

## Trạng thái hiện tại
- **Đã hoàn thành triển khai cả 2 tính năng chính + Preview Slide Master + Preview Slide đích (15/15 testcase `pytest` đạt).**
- **Đã hoàn thiện tối ưu Preview (2026-12-15):**
  - `core/ppt_preview.py`: cache preview đích yêu cầu đúng số ảnh theo metadata và kiểm tra PNG còn đọc được; cache có phiên bản để loại cache cũ.
  - `ui/ppt_tab.py`: độ rộng preview giao diện thống nhất ở 720px.
  - `core/ppt_worker.py` + `ui/app.py`: đóng COM worker khi ứng dụng thoát; đồng bộ thao tác gửi việc với sentinel shutdown để không treo tác vụ đến sau sentinel.
  - Preview Slide Master ZIP/XML + Pillow, batch `pres.Export()` và worker dùng chung đã có từ trước.
  - Lần kiểm tra trước thay đổi hiện tại: 11/15 test pass; các lỗi COM/Tk do môi trường. Lượt ngoài sandbox gặp COM RPC fatal `0x80010108`, chưa đo được thời gian render thực tế.
- **Hoàn tác thử nghiệm fallback thumbnail Master theo yêu cầu (2026-12-15):** Đã trở về cách dựng preview trước thử nghiệm; các phần tối ưu tốc độ trước đó vẫn được giữ. Ảnh thực tế trong PowerPoint cần được kiểm tra lại ở môi trường tương tác vì COM/Tk không chạy được trong môi trường test hiện tại.
- **Cập nhật danh sách không dựng lại toàn bộ (2026-12-15):** Danh sách file PowerPoint và danh sách bài hát giữ nguyên widget; thêm/xóa chỉ tạo hoặc hủy dòng tương ứng, đổi thứ tự/chọn chỉ cập nhật các dòng bị ảnh hưởng. Chưa chạy test.
- **Đổi preview Master sang preview slide đầu tiên (2026-12-15):** UI bỏ lựa chọn/apply Master và file mẫu ngoài; mỗi file được render nguyên slide 1 bằng PowerPoint, gồm background và định dạng chữ, cache theo đường dẫn/mtime/kích thước/độ rộng. Test mới kiểm tra export trang 1, cache và lỗi từng file. Toàn bộ: 13/17 pass; 4 test COM/Tk không khởi tạo được do môi trường (`logon session`, thiếu `init.tcl`).
- **Sửa lỗi Tk `image "pyimage1" doesn't exist` (2026-12-15):** CTkLabel không xóa ảnh Tk bên dưới khi truyền `image=None`; nay đặt `image=""` để xóa handle Tcl trước khi cập nhật text/ảnh mới, đồng thời giữ CTkImage cũ đến hết thao tác. Test riêng 3/3 pass; toàn bộ 14/18 pass, 4 test tích hợp COM/Tk còn bị chặn bởi môi trường.
- **Chọn nền từ thumbnail slide đầu (2026-12-15):** Có thể bấm thumbnail để chọn ảnh nền, bấm lại để bỏ chọn. Preview worker xuất thêm ảnh slide 1 đã xóa text trên bản sao tạm, cache độc lập; khi ghép, ảnh này được gán làm nền cho mọi slide trong khi shape/text còn nguyên. Không chọn nền vẫn giữ luồng ghép nguyên gốc. Đã thêm test COM end-to-end và Tk UI; kết quả mới nhất 22/22 pass khi chạy ngoài sandbox có quyền dùng PowerPoint/Tk.
- **Điều tra phản hồi nền không được áp (2026-12-15):** Nguyên nhân: chỉ đặt `Background.Fill` không che được artwork phủ slide trên Master/slide. Khi chọn nền, giờ xóa shape textless phủ gần toàn bộ canvas, thêm ảnh làm slide-level shape ở phía sau nội dung nhưng trên Master. Test COM end-to-end tạo deck có cả master artwork và shape nền slide, trích nền thumbnail, ghép rồi xác minh pixel và text; test Tk click/chuyển tham số cũng đạt. Có status ghép báo tên nền. Full suite: **22/22 pass trong 11.03 giây**.
- Người dùng có thể chạy thử ứng dụng ngay bằng lệnh:
  ```powershell
  .\.venv\Scripts\python.exe main.py
  ```
- **Chưa đóng gói `.exe`** (chờ người dùng chạy thử trực tiếp và xác nhận ổn định mới đóng gói bằng `PyInstaller`).

## Kiến trúc đã triển khai
- [main.py](file:///d:/CODE/python/tool_slide/main.py), [ui/app.py](file:///d:/CODE/python/tool_slide/ui/app.py), [ui/theme.py](file:///d:/CODE/python/tool_slide/ui/theme.py)
- **Tính năng 1 — Ghép PowerPoint (độc lập):**
  - `core/ppt_merger.py`:
    - Chế độ mặc định (`master_override=None`): ghép đúng thứ tự, giữ 100% theme và background gốc từng file qua `Designs.Clone` + `Slides.InsertFromFile` + `CustomLayout` + khôi phục `FollowMasterBackground == 0`.
    - Chế độ chọn Slide Master (`MasterOverrideSpec`): trích xuất Title/Body style từ `src_design.SlideMaster.TextStyles` **trước khi** `Designs.Clone` (tránh lỗi COM reset `TextStyles(1)` trên bản clone), áp dụng `Design`, khớp `CustomLayout`, đặt `FollowMasterBackground = -1` và đồng bộ font/cỡ chữ/màu chữ sang các hộp chữ nội dung.
  - `core/ppt_preview.py`:
    - `extract_slide_masters`: Quét Slide Master từ các file đã chọn hoặc file mẫu bên ngoài, xuất ảnh thumbnail PNG có cache đĩa.
    - `render_presentation_previews`: Xuất toàn bộ các slide của file PowerPoint đích thành PNG để xem trước.
  - `ui/ppt_tab.py`: Chọn hàng loạt file, đổi thứ tự lên/xuống/thêm/xóa; mỗi file có thumbnail nguyên slide đầu; nút **"Xem trước slide"** mở cửa sổ `SlidePreviewDialog` xem từng trang file đích.
- **Tính năng 2 — Xóa Hợp Âm & Xuất Word (độc lập, giữ nguyên toàn vẹn):**
  - `core/chord_cleaner.py`, `core/word_exporter.py`, `ui/chord_tab.py`.
- **Bộ kiểm thử (`tests/` — 15/15 pass):**
  - `test_chord_cleaner.py` (7), `test_word_exporter.py` (3), `test_ppt_merger.py` (2), `test_ppt_master_and_preview.py` (1), `test_ui_smoke.py` (2).

## Việc tiếp theo
- Khắc phục môi trường chạy PowerPoint COM/Tcl-Tk rồi chạy lại test tích hợp và đo thời gian preview; sau đó chờ người dùng chạy thử giao diện và xác nhận ổn định.
- Khi người dùng yêu cầu → thực hiện Giai đoạn 6 (đóng gói `.exe` bằng `PyInstaller`).
