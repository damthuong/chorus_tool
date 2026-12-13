# Progress — Tiến Độ Dự Án

| Giai đoạn | Nội dung | Trạng thái | Ghi chú |
|---|---|---|---|
| 0 | Lập kế hoạch, tạo Memory Bank & Rules | **Hoàn thành** | Đã chốt toàn bộ quy chuẩn & luồng UX |
| 1 | Khởi tạo môi trường `.venv` & `requirements.txt` | **Hoàn thành** | `customtkinter`, `pywin32`, `python-docx`, `pytest>=8.0.0,<9.0.0` |
| 2 | Core xóa hợp âm & xuất Word (`chord_cleaner.py`, `word_exporter.py`) | **Hoàn thành** | Đã kiểm thử chuẩn 24/20, nghiêng đậm cấu trúc, mỗi bài 1 trang, 2 cột |
| 3 | Core ghép PowerPoint (`ppt_merger.py`) | **Hoàn thành** | Đã kiểm thử thực tế với PowerPoint Office 16 (3 deck khác theme/background) |
| 4 | Giao diện Desktop App (`customtkinter` 2 tabs) | **Hoàn thành** | Đã kiểm thử UI smoke test cho cả 2 tab & Live Preview |
| 5 | Kiểm thử tổng thể & nghiệm thu | **Đã test tự động (13/13 pass)** | Tính năng gốc chạy ổn; chưa bị ảnh hưởng |
| 5B | Lập kế hoạch mở rộng: Preview & chọn Slide Master background chung | **Đang chờ duyệt kế hoạch** | Chưa viết code; chờ xác nhận từ người dùng |
| 6 | Đóng gói `.exe` bằng `PyInstaller` | Chưa bắt đầu | Chỉ thực hiện sau khi người dùng xác nhận ổn |
