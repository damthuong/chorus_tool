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
| 5G | Cải tiến chia 2 cột cân bằng & Live Preview 2 cột (Tab 2) | **Hoàn thành (25/25 pass)** | Chia cân theo đoạn/khổ (~50/50) + nút `◀ Tự động ▶` chỉnh điểm chia + Column Break (`WD_BREAK.COLUMN`) khi xuất Word + Live Preview 2 cột song song |
| 5H | Ổn định PowerPoint COM, xóa text Group/Table & bảo vệ UI (Nhóm 1 Review) | **Hoàn thành (27/27 pass)** | `merge_presentations` dùng `run_in_ppt_worker` + dọn file tạm, xóa đệ quy text Group/Table, `_safe_after`, sửa `SlidePreviewDialog`, chặn ký tự cấm tên file, thêm `pytest.ini` |
| 5I | Sửa lệch đỉnh Cột 2 Word, chỉnh chia cột từng dòng & nhập tay cỡ chữ/font (Tab 2) | **Hoàn thành (27/27 pass)** | Đặt `WD_BREAK.COLUMN` ở đầu paragraph đầu Cột 2; dịch điểm chia từng dòng (`◀ / ▶`); đổi `Cỡ chữ` & `Font` sang `CTkComboBox` nhập tay |
| 5J | Cải tiến UX danh sách file PowerPoint: kéo thả & nút `▲ ▼ ✕` từng dòng (Tab 1) | **Hoàn thành (28/28 pass)** | Giữ nút `Xóa hết`; bỏ 3 nút toolbar rời; thêm tay cầm `⋮⋮` kéo thả đổi thứ tự + nút icon `▲`, `▼`, `✕` ngay trên từng dòng file |
| 5K | Hiệu ứng hover tinh tế & thẻ nổi kéo thả hoán đổi 2 dòng (Tab 1) | **Hoàn thành (28/28 pass)** | Con trỏ `hand2` + hover nền nhẹ; kéo hiện thẻ nổi bay theo chuột, tô nổi dòng đích, thả chuột hoán đổi trực tiếp 2 dòng kèm nháy highlight xác nhận |
| 5L | Tối ưu hiệu năng UI, hạn chế vẽ lại thừa (Tab 1 & Tab 2) | **Hoàn thành (28/28 pass)** | Cập nhật visual cục bộ từng dòng khi hover/kéo, lọc `<Leave>` giả, cache tọa độ kéo thả, cache state nút & card CTk, debounce preview 90ms khi gõ ở Tab 2 |
| 5M | Cuộn khi đang kéo thả & mở rộng chiều cao danh sách file (Tab 1) | **Hoàn thành (28/28 pass)** | Vừa giữ kéo vừa lăn chuột + auto-scroll sát mép trên/dưới + gọn padding dòng & nút `Thu gọn ▾`/`Mở rộng ▴` dải Preview để list dài thêm ~140px |
| 5N | Config version (`app_config.json`) & kiểm tra / cập nhật bản mới (Git + ZIP) | **Hoàn thành (33/33 pass)** | `app_config.json` + `core/updater.py` (Git pull + fallback tải ZIP từ GitHub cho máy chưa cài Git) + badge & thông báo update trên header `ui/app.py` |
| 6 | Đóng gói `.exe` bằng `PyInstaller` | **Hoàn thành** | Đã tạo `build_exe.py` (kèm patch CPython 3.10.0 `dis`) và đóng gói thành công `dist/ToolSlide.exe` |
| 5O | Khắc phục 7 điểm review & tự tải/thay thế `ToolSlide.exe` | **Hoàn thành (34/34 pass)** | Tự tải `ToolSlide.exe` từ Releases + thay thế bằng PowerShell `-EncodedCommand`; sửa `<MouseWheel>` ghost, hủy nền khi xóa file, nhập tay cỡ chữ/font, `estimate_page_fit` 2 cột, cuộn đồng bộ 2 cột; đã build lại `dist/ToolSlide.exe` |
| 5P | Undo/Redo như Word (`Ctrl+Z`/`Ctrl+Y`) & Cài đặt thư mục lưu mặc định | **Hoàn thành (37/37 pass)** | Bật Undo/Redo + `Ctrl+A` + `Ctrl+V` đè vùng chọn cho ô lời Tab 2; tạo `core/user_settings.py` lưu tại `%APPDATA%\ToolSlide\user_settings.json` + `SettingsDialog` trên Header |
