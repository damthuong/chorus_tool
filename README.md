# Tool Slide & Lời Nhạc

Ứng dụng desktop cho Windows hỗ trợ hai tác vụ độc lập: **ghép file PowerPoint giữ nguyên định dạng gốc** và **xóa hợp âm trong lời bài hát để xuất file Word (`.docx`) chuẩn in/chiếu**.

---

## Tính năng chính

### 1. Tab Ghép PowerPoint
- Chọn hàng loạt nhiều file `.pptx` / `.ppt` / `.pptm` trong một lần, thêm hoặc xóa file linh hoạt.
- Sắp xếp thứ tự trực tiếp trên danh sách bằng **kéo thả nổi (hoán đổi trực tiếp 2 dòng)**, vừa giữ kéo vừa lăn chuột / tự động cuộn khi kéo sát mép, hoặc bấm nhanh nút **`▲` `▼` `✕`** ngay trên từng dòng.
- **Xem trước slide đầu tiên** của từng file (có thể thu gọn/mở rộng dải preview để mở rộng danh sách file).
- **Chọn nền chung từ slide đầu tiên:** bấm vào thumbnail để áp nền đó cho toàn bộ các slide sau khi ghép (tự động xóa chữ kể cả trong Group/Table, giữ nguyên nội dung từng slide); bấm lại để bỏ chọn và giữ 100% theme/background gốc của từng file.
- **Xem trước slide đích** ngay trong ứng dụng sau khi ghép xong.

### 2. Tab Xóa Hợp Âm & Xuất Word (`.docx`)
- Quản lý danh sách nhiều bài hát (`Bài 1`, `Bài 2`, ...), hỗ trợ thêm/xóa/đổi thứ tự bài và tách nhanh theo dấu `---`.
- Tự động xóa hợp âm trong ngoặc vuông (`[Am]`, `[G7/B]`, `[Fmaj7]`, `[N.C.]`...) nhưng **giữ nguyên nhãn cấu trúc** (`[Chorus]`, `[Verse]`, `[Bridge]`, `Bright:`, `Điệp khúc:`, `ĐK:`...) và định dạng **in đậm + nghiêng**.
- Tùy chọn **Bỏ ngoặc `[ ]` cấu trúc** nếu muốn hiển thị gọn (`Chorus` thay vì `[Chorus]`).
- **Mỗi bài hát tự động nằm trên 1 trang A4 riêng**, Tiêu đề cỡ `24 pt` in đậm căn giữa toàn trang.
- **Chia 2 cột cân bằng & Live Preview 2 cột song song:** tự cân theo khổ/dòng thực tế, 2 cột ngang hàng tuyệt đối từ dòng đầu tiên trong Word, kèm nút **`◀ Tự động ▶`** dịch điểm chia **từng dòng một**.
- **Cỡ chữ lời & Font** hỗ trợ vừa chọn nhanh trong danh sách vừa **nhập tay trực tiếp** (`8–48 pt`, mọi font đã cài trên máy).
- Hỗ trợ thao tác soạn thảo như Microsoft Word trong ô nhập lời: **`Ctrl+Z`** (Hoàn tác — kể cả khi lỡ bấm **Xóa** / **Dán**), **`Ctrl+Y` / `Ctrl+Shift+Z`** (Làm lại), **`Ctrl+A`** (Chọn tất cả), **`Ctrl+V`** ghi đè vùng bôi đen.

### 3. Cài đặt thư mục lưu & Quản lý phiên bản
- Nút **`Cài đặt`** trên thanh tiêu đề cho phép thiết lập đường dẫn lưu mặc định riêng cho **PowerPoint** và **Word**; cấu hình được lưu tại `%APPDATA%\ToolSlide\user_settings.json` nên **không bị mất khi cập nhật app hay dùng bản `.exe`**.
- Phiên bản hiện tại được quản lý trong [app_config.json](app_config.json) (`app_version`).
- Khi mở ứng dụng, app tự kiểm tra ngầm xem đã là bản mới nhất chưa và hiển thị trạng thái trên góc tiêu đề (`v1.0.0 · Mới nhất` hoặc `Có bản vX.Y.Z · Cập nhật`).
- Khi có bản mới:
  - Máy có Git: tự động cập nhật bằng `git pull --ff-only`.
  - Máy chưa cài Git (chạy từ thư mục source): tự động tải gói `.zip` mới nhất từ GitHub và cập nhật code (giữ nguyên `.venv/`).
  - Bản đóng gói `.exe`: tự tải `ToolSlide.exe` mới từ GitHub Releases, xác minh file hợp lệ, tự thay thế và khởi động lại ứng dụng (fallback mở trang GitHub Releases nếu chưa đăng Release hoặc thiếu quyền ghi).

---

## Yêu cầu hệ thống
- **Hệ điều hành:** Windows 10/11.
- **Microsoft PowerPoint** (đã cài trên máy) — cần cho tính năng Ghép PowerPoint & Preview slide.
- **Python 3.10+** — chỉ cần nếu chạy từ mã nguồn (chạy bản `ToolSlide.exe` không cần cài Python).

---

## Cách sử dụng

### Cách 1: Chạy trực tiếp file `.exe` (khuyên dùng cho người dùng cuối)
Mở trực tiếp file:
```text
dist\ToolSlide.exe
```

### Cách 2: Chạy từ mã nguồn Python
```powershell
# 1. Tạo môi trường ảo và cài thư viện
python -m venv .venv
.\.venv\Scripts\pip.exe install -r requirements.txt

# 2. Chạy ứng dụng
.\.venv\Scripts\python.exe main.py
```

---

## Kiểm thử & Đóng gói `.exe`

### Chạy bộ kiểm thử tự động (`pytest`)
```powershell
.\.venv\Scripts\pytest.exe -v
```

### Phát hành phiên bản mới & Đóng gói `.exe`
1. Tăng giá trị `"app_version"` trong `app_config.json` (ví dụ `"1.0.1"`) và đẩy lên nhánh `main`:
   ```powershell
   git add app_config.json
   git commit -m "Release v1.0.1"
   git push origin main
   ```
2. Đóng gói lại file `dist\ToolSlide.exe`:
   ```powershell
   .\.venv\Scripts\python.exe build_exe.py
   ```
3. Tạo **Release mới trên GitHub** và đính kèm file `ToolSlide.exe` (giữ nguyên tên file `ToolSlide.exe`) để đường dẫn cố định `releases/latest/download/ToolSlide.exe` tự động trỏ tới bản mới nhất.

---

## Cấu trúc thư mục
```text
tool_slide/
├── main.py                  # Điểm khởi chạy ứng dụng
├── app_config.json          # Cấu hình tên app, app_version & repo cập nhật
├── build_exe.py             # Script đóng gói ToolSlide.exe bằng PyInstaller
├── requirements.txt         # Danh sách thư viện Python
├── pytest.ini               # Cấu hình pytest
├── core/
│   ├── ppt_worker.py        # PowerPoint COM STA worker dùng chung
│   ├── ppt_merger.py        # Ghép PowerPoint & áp nền
│   ├── ppt_preview.py       # Render thumbnail slide đầu & preview slide đích
│   ├── chord_cleaner.py     # Xóa hợp âm, nhận diện cấu trúc & chia 2 cột
│   ├── word_exporter.py     # Xuất file Word (.docx) chuẩn tiếng Việt
│   ├── updater.py           # Kiểm tra phiên bản & cập nhật qua Git / ZIP / Releases
│   └── user_settings.py     # Lưu thư mục lưu mặc định trong AppData
├── ui/
│   ├── app.py               # Cửa sổ chính, chuyển tab & badge cập nhật
│   ├── ppt_tab.py           # Giao diện Tab 1 (Ghép PowerPoint)
│   ├── chord_tab.py         # Giao diện Tab 2 (Xóa Hợp Âm & Xuất Word)
│   └── theme.py             # Hệ màu và thông số giao diện
└── tests/                   # Bộ kiểm thử đơn vị, COM & UI smoke tests
```
