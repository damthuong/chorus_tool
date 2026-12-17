# Project Brief: `tool_slide`

## Mục tiêu
Xây dựng ứng dụng Desktop trên Windows bằng Python (`Tool Slide & Lời Nhạc`) giúp tự động hóa trọn vẹn quy trình chuẩn bị lời bài hát và slide trình chiếu qua **3 bước liên hoàn**:

1. **Tab 1 — Lời Nhạc (Word):**
   - Quản lý danh sách nhiều bài hát, tự động xóa hợp âm và mọi cặp `[...]` thừa; giữ lại chữ cấu trúc (`Chorus`, `Điệp khúc`, `Verse`, `Bridge`, `Bright`...) in đậm nghiêng (tự bỏ `[]`).
   - Hỗ trợ Live Preview trực quan, ước lượng tràn trang khớp Microsoft Word A4 thật, tùy chỉnh cỡ chữ / font / chia 2 cột cân bằng kèm dịch điểm chia từng dòng.
   - Xuất gộp thành 1 file `.docx` duy nhất với **mỗi bài hát nằm gọn trên 1 trang Word riêng**.

2. **Tab 2 — Tạo Slide:**
   - Nhập trực tiếp hoặc lấy 1 hay nhiều bài từ Tab 1 Word; tự động chia slide cân bằng 2–3 dòng/slide không trộn khổ, chỉnh sửa tự do theo quy tắc `Enter × 1` (xuống dòng trong slide) / `Enter × 2` (sang slide mới).
   - Live Preview sân khấu `16:9` khớp 1:1 hình học & xuống dòng với PowerPoint thật, kế thừa nền & định dạng từ file mẫu `.pptx` hoặc ảnh nền `.png`/`.jpg`, cho phép tùy chỉnh đè Font / Cỡ chữ / Màu chữ và quay về định dạng `(Mẫu)` bất cứ lúc nào.
   - Xuất file `.pptx` riêng cho từng bài với tên file Title Case giữ đủ dấu tiếng Việt (`Ngợi Khen Cha.pptx`).

3. **Tab 3 — Ghép Slide:**
   - Chọn hàng loạt file PowerPoint cần ghép, sắp xếp thứ tự bằng kéo thả trực tiếp hoặc nút `▲`/`▼`, xóa từng dòng hoặc xóa hết.
   - Xem trước slide đầu tiên của từng file, hỗ trợ chọn 1 nền chung (từ file trong danh sách hoặc file PowerPoint/ảnh ngoài) hoặc giữ nguyên 100% theme & background gốc của từng file.
   - Xem trước toàn bộ trang của file đích qua `SlidePreviewDialog`.

## Đóng gói & Cập nhật
- Đóng gói thành file `ToolSlide.exe` độc lập cho Windows bằng `PyInstaller` (kèm icon riêng & chứng chỉ SSL `certifi`).
- Tự kiểm tra phiên bản mới từ GitHub và hỗ trợ tự tải / thay thế `ToolSlide.exe` từ GitHub Releases.
