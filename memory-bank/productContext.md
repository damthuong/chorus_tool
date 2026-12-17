# Product Context & Trải Nghiệm Người Dùng (UX)

## 1. Hình thức & Thẩm mỹ Ứng dụng (`customtkinter`)
- **Desktop App (Windows GUI)** gồm **3 Tab** theo đúng thứ tự công việc: **`Lời Nhạc (Word)` · `Tạo Slide` · `Ghép Slide`**.
- **Hệ thống 3 Theme đổi mượt tại chỗ** (lưu bền vững trong `%APPDATA%\ToolSlide\user_settings.json`):
  1. **Daylight** (mặc định — nền `#F8FAFC`, thẻ `#FFFFFF`, nhấn `#1D4ED8`).
  2. **Stage Dark** (nền `#0F172A`, thẻ `#1E293B`, nhấn `#3B82F6`).
  3. **Midnight Studio** (nền `#111116`, thẻ `#1B1B24`, nhấn `#6366F1`).
- **Căn mép & đồng bộ kích thước (Equal Edges):** Header 1 dòng gọn, thanh đầu tiên của cả 3 tab có cùng kiểu thẻ và chiều cao chính xác `52px`; thanh cuộn tự ẩn khi chưa tràn; hộp thoại căn giữa cửa sổ cha và hỗ trợ phím tắt `Esc` / `Enter`; bộ icon riêng `assets/app_icon.ico` đồng bộ từ file `.exe` đến thanh Taskbar.
- **Cài đặt 4 đường dẫn thư mục độc lập (`SettingsDialog`):** Thư mục lưu Word (Tab 1), Thư mục chứa mẫu nền Slide (Tab 2), Thư mục lưu Slide bài hát mới (Tab 2), và Thư mục lưu PowerPoint ghép (Tab 3).

## 2. Luồng sử dụng Tab 1 — `Lời Nhạc (Word)`
- Thanh danh sách bài (`Bài 1`, `Bài 2`, ...) kèm `+ Thêm bài`, `Lên`, `Xuống`, `Xóa bài`.
- Thanh cài đặt bài: `Tiêu đề bài`, `1 cột / 2 cột`, `Cỡ chữ` & `Font` (`CTkComboBox` chọn nhanh hoặc nhập tay).
- Khung 2 cột 50/50: Trái là ô nhập lời (có nút `Gọn lời`, `Mở .txt`, hỗ trợ `Ctrl+Z`/`Ctrl+Y`/`Ctrl+A`/`Ctrl+V` chuẩn Word); Phải là Live Preview (1 cột hoặc 2 cột song song có nút `◀ Tự động ▶` dịch từng dòng) và badge ước lượng tràn trang khớp Microsoft Word thật (`~X/Y dòng · Vừa 1 trang` / `Dễ tràn 1 trang`).
- Quy tắc làm sạch mặc định: xóa sạch hợp âm và mọi cặp `[...]` thừa; các nhãn cấu trúc (`Chorus`, `Điệp khúc`, `Verse`, `Bridge`, `Bright`...) bỏ `[]` giữ chữ in đậm nghiêng.
- Xuất gộp nhiều bài vào 1 file `.docx`, **mỗi bài 1 trang riêng**.

## 3. Luồng sử dụng Tab 2 — `Tạo Slide`
- Thanh danh sách bài + nút **`Lấy từ Tab Word`** (1 bài kéo thẳng; ≥ 2 bài mở hộp thoại `WordSongPickerDialog` tick chọn).
- Thanh cài đặt: `Tiêu đề bài`, `Dòng/slide` (`2–3 dòng`, `2 dòng`, `3 dòng`), `Slide tiêu đề`, `Ẩn [Verse]/[Chorus]`, và bộ chỉnh `Font` / `Cỡ chữ lời` / `Màu chữ` (tự ghim `<Font mẫu> (Mẫu)` & `<Cỡ chữ mẫu> (Mẫu)` lên đầu dropdown khi chọn mẫu).
- Khung 2 cột thẳng hàng tuyệt đối trên/dưới:
  - Trái: 1 ô **`Chỉnh Slide`** duy nhất (hint căn giữa bên trong ô, nút `Gọn lời`, `Mở .txt`); bật/tắt `Ẩn [Verse]/[Chorus]` luôn bảo toàn phần đã tinh chỉnh tay.
  - Phải: Sân khấu **Xem trước Slide (16:9)** trực quan ghép nền mẫu + chữ đúng tỷ lệ thật với PowerPoint, điều hướng `◀ Slide X/Y ▶`, dải nút nhảy slide ẩn gọn bên trong mép dưới khi `< 2` slide.
- Dải **Mẫu nền Slide** tự quét tối đa 4 file mẫu gần nhất trong thư mục mẫu + nút `+ Chọn mẫu khác` / `Bỏ mẫu ngoài`; tự thu gọn sau khi chọn mẫu và tự mở lại khi bỏ chọn mẫu.

## 4. Luồng sử dụng Tab 3 — `Ghép Slide`
- Thanh tiêu đề trên cùng có nút **`Chọn các file PowerPoint`** và **`+ Thêm file`**.
- Danh sách file gọn gàng (số thứ tự + tên file + đường dẫn + cụm nút `▲` `▼` `✕`), hỗ trợ nhấn giữ kéo thả nổi trực tiếp trên dòng (có auto-scroll và cuộn chuột khi kéo) để hoán đổi vị trí.
- Dải **Preview slide đầu tiên** cho phép bấm chọn nền chung từ file trong danh sách hoặc `+ Nền từ file khác` (PowerPoint/ảnh); tự thu gọn khi đã chọn nền và tự mở lại khi không còn nền nào được chọn.
- Thanh đáy nhập tên file đích, chọn thư mục lưu, nút **`Ghép PowerPoint`**, **`Xem trước slide`**, **`Mở file`**, **`Mở thư mục`**.
