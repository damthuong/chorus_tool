# Progress — Tiến Độ Dự Án

| Giai đoạn | Nội dung | Trạng thái | Ghi chú |
|---|---|---|---|
| 0 | Lập kế hoạch, tạo Memory Bank & Rules | **Hoàn thành** | Đã chốt quy chuẩn & luồng UX |
| 1 | Khởi tạo môi trường `.venv` & `requirements.txt` | **Hoàn thành** | `customtkinter`, `pywin32`, `python-docx`, `Pillow`, `pytest>=8.0.0,<9.0.0` |
| 2 | Core xóa hợp âm & xuất Word (`chord_cleaner.py`, `word_exporter.py`) | **Hoàn thành** | Đã kiểm thử chuẩn 24/20, nghiêng đậm cấu trúc, mỗi bài 1 trang, 2 cột |
| 3 | Core ghép PowerPoint (`ppt_merger.py`) | **Hoàn thành** | Đã kiểm thử thực tế với PowerPoint Office 16 |
| 4 | Giao diện Desktop App (`customtkinter` 2 tabs) | **Hoàn thành** | Tab 1 tối giản; Tab 2 Cách 1 kèm Live Preview |
| 5 | Kiểm thử tổng thể bản cơ bản | **Hoàn thành (13/13 pass)** | Tính năng gốc hoạt động ổn định |
| 5B | Mở rộng Preview Slide Master, áp Master & Preview Slide đích | **Hoàn thành (15/15 pass)** | `ppt_preview.py`, `MasterOverrideSpec`, `SlidePreviewDialog`, test hồi quy pass toàn bộ |
| 5C | Hoàn thiện tối ưu tốc độ load Preview | **Đã triển khai; kiểm thử chưa hoàn tất** | Hoàn tác thử nghiệm fallback Master gây thumbnail trắng theo yêu cầu; giữ worker dùng chung, cache preview slide và fast path Master trước đó. Cần xác minh ảnh thật trong app |
| 5D | Giảm nháy khi sửa danh sách | **Đã triển khai; chưa chạy test** | Giữ widget dòng file PowerPoint và nút bài hát; chỉ thêm/xóa/cập nhật những vị trí thay đổi |
| 5E | Thay preview Master bằng thumbnail slide đầu | **Đã triển khai; kiểm thử COM/Tk bị giới hạn môi trường** | Render nguyên slide 1 của từng file qua COM; cache theo phiên bản file; xóa handle Tcl cũ trước khi cập nhật ảnh. 14/18 test pass, 4 lỗi do PowerPoint COM/Tcl-Tk không khởi tạo được |
| 5F | Chọn nền từ thumbnail slide đầu | **Đã triển khai; kiểm thử end-to-end đạt** | Đổi từ Fill thuần sang shape nền ở dưới nội dung, trên artwork Master; xóa shape textless phủ canvas để nền không bị che. Test Tk truyền ảnh nền; test COM với artwork ở Master và slide xác nhận pixel/text trên kết quả. Full pytest: 22/22 pass ngoài sandbox |
| 6 | Đóng gói `.exe` bằng `PyInstaller` | Chưa bắt đầu | Chỉ thực hiện sau khi người dùng dùng thử và xác nhận ổn |
