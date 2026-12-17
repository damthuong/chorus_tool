# Active Context — Trạng Thái Hiện Tại

**Cập nhật lần cuối:** 2026-12-17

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
- **Review code toàn dự án (2026-12-15):** Đã ghi báo cáo chi tiết vào [CODE_REVIEW.md](file:///d:/CODE/python/tool_slide/CODE_REVIEW.md) (`22/22` test pass qua `python -m pytest`).
- **Hoàn thành cải tiến chia 2 cột cân bằng & Live Preview 2 cột cho Tab 2 (2026-12-15):**
  - `core/chord_cleaner.py`: Đã thêm `split_body_into_stanzas` và `split_lines_for_two_columns` tự tách đoạn/khổ và chia cân bằng ~50/50 (không cắt đôi khổ nhạc), hỗ trợ `column_split_index` để dịch điểm chia theo đoạn.
  - `core/word_exporter.py`: Khi `columns == 2`, chèn `WD_BREAK.COLUMN` (`<w:br w:type="column"/>`) đúng giữa Cột 1 và Cột 2, tránh Word dồn 8/10 bài sang cột 1.
  - `ui/chord_tab.py`: Khi chọn `2 cột`, Live Preview hiển thị Tiêu đề căn giữa phía trên và 2 khung lời trái–phải song song khớp 100% với Word; có cụm nút gọn `◀ Tự động ▶` để dịch điểm chia cột theo từng đoạn.
  - Kiểm thử hồi quy toàn bộ: **25/25 pass trong 15.12 giây** (cô lập hoàn toàn trong Tab 2, không ảnh hưởng Tab 1).
- **Hoàn thành khắc phục Nhóm 1 (ổn định PowerPoint COM & UI) theo `CODE_REVIEW.md` (2026-12-15):**
  - `core/ppt_merger.py`: Chuyển `merge_presentations` sang `run_in_ppt_worker` (hết xung đột 2 tiến trình COM, tăng tốc ghép) và tự xóa file tạm `.__tmp_merge_*` khi lỗi.
  - `core/ppt_preview.py`: `_clear_slide_text_shapes` xóa đệ quy chữ trong `Group` và `Table`, nâng cache version lên `slide1-v2`.
  - `ui/ppt_tab.py`, `ui/chord_tab.py`, `ui/app.py`: Bảo vệ `self.after()` qua `_safe_after` + `winfo_exists()`, sửa thứ tự giữ tham chiếu ảnh trong `SlidePreviewDialog._show_slide`, ẩn cửa sổ ngay khi đóng app trước lúc tắt COM worker, và chặn ký tự cấm Windows trong tên file đầu ra.
  - Thêm `pytest.ini` (`pythonpath = .`) và 2 unit test mới. Full suite: **27/27 pass trong 11.73 giây** khi chạy trực tiếp `.\.venv\Scripts\pytest.exe`.
- **Hoàn thành Giai đoạn 5I — Sửa lệch đỉnh Cột 2, chia cột từng dòng & nhập tay cỡ chữ/font (2026-12-15):**
  - `core/word_exporter.py`: Đưa `WD_BREAK.COLUMN` lên run đầu tiên của paragraph đầu Cột 2 (`leading_column_break=True`) để dòng đầu Cột 1 và Cột 2 ngang hàng tuyệt đối trong Word (không còn dòng trống vô hình ở đỉnh Cột 2).
  - `core/chord_cleaner.py`: `split_lines_for_two_columns` hỗ trợ `column_split_line` chỉnh từng dòng, tự cân bằng theo trọng số dòng thực tế (có tính wrap), tự động chuyển sang cân theo dòng nếu có đoạn giữa quá dài, và cắt dòng trống đầu/cuối mỗi cột.
  - `ui/chord_tab.py`: Nút `◀ / ▶` dịch chính xác từng dòng (`Dòng X/Y` / `Tự động`); đổi `Cỡ chữ lời` và `Font` sang `CTkComboBox` hỗ trợ vừa chọn nhanh vừa nhập tay trực tiếp.
  - Kiểm thử hồi quy toàn bộ: **27/27 pass trong 12.35 giây**.
- **Hoàn thành Giai đoạn 5J — Cải tiến UX danh sách file PowerPoint (Tab 1, 2026-12-15):**
  - `ui/ppt_tab.py`: Bỏ 3 nút rời (`Lên`, `Xuống`, `Xóa file`) trên toolbar, giữ lại đếm số file + gợi ý ngắn + nút **`Xóa hết`**.
  - Mỗi dòng file có sẵn tay cầm kéo thả **`⋮⋮`** (hỗ trợ Drag & Drop lên/xuống đổi thứ tự trực tiếp, đồng bộ dải thumbnail preview khi thả) và cụm nút icon 1 chạm **`▲` `▼` `✕`** ngay bên phải dòng.
  - Kiểm thử hồi quy toàn bộ: **28/28 pass trong 14.01 giây** (đã thêm test UI cho nút từng dòng, kéo thả và `Xóa hết`).
- **Hoàn thành Giai đoạn 5K — Nâng cấp hiệu ứng hover & kéo thả nổi (floating drag) hoán đổi trực tiếp 2 dòng (Tab 1, 2026-12-15):**
  - `ui/ppt_tab.py`: Đổi con trỏ sang `hand2` gọn gàng với hiệu ứng hover nền nhẹ (`#F1F5F9`); nhấn giữ và kéo dòng hiện thẻ nổi (`tk.Toplevel` `overrideredirect`, viền xanh, độ mờ nhẹ) bay mượt theo chuột, vị trí gốc mờ đi; rê vào dòng đích tô nổi viền xanh + nền nhấn; thả chuột hoán đổi trực tiếp 2 dòng và nháy highlight xanh lá nhẹ (`260ms`) xác nhận, đồng bộ dải preview.
  - Kiểm thử hồi quy toàn bộ: **28/28 pass**.
- **Hoàn thành Giai đoạn 5L — Tối ưu hiệu năng UI, hạn chế vẽ lại thừa (2026-12-15):**
  - `ui/ppt_tab.py`: Hover và kéo thả chỉ cập nhật visual đúng 1–2 dòng thay đổi qua `_update_row_visual(idx)` (bỏ gọi `_refresh_list()` + `_update_controls_state()` toàn danh sách); lọc `<Leave>` giả khi di chuột giữa nhãn con cùng dòng; cache tọa độ dòng/ghost 1 lần khi bắt đầu kéo; cache state các nút và `card["selected"]` để không gọi `CTkWidget.configure()` vẽ lại canvas khi giá trị không đổi.
  - `ui/chord_tab.py`: Debounce `_update_preview()` 90ms khi gõ phím; gõ lời không gọi `_refresh_song_pills()`; cache state các nút và nhãn `lbl_fit`.
  - Kiểm thử hồi quy toàn bộ: **28/28 pass**.
- **Hoàn thành Giai đoạn 5M — Cuộn danh sách khi đang kéo & mở rộng không gian danh sách file PowerPoint (2026-12-15):**
  - `ui/ppt_tab.py`: Hỗ trợ vừa giữ kéo vừa lăn chuột (`<MouseWheel>`) và tự động cuộn (auto-scroll) khi kéo sát mép trên/dưới danh sách (`28px`), tự cập nhật tọa độ dòng và dòng đích ngay sau khi cuộn; thu gọn nhẹ padding mỗi dòng và thêm nút **`Thu gọn ▾` / `Mở rộng ▴`** ở dải Preview slide đầu để danh sách file tự giãn dài thêm ~140px khi cần sắp xếp nhiều bài.
  - Kiểm thử hồi quy toàn bộ: **28/28 pass**.
- **Hoàn thành Giai đoạn 5N — Cấu hình phiên bản (`app_config.json`) & Tự động kiểm tra / Cập nhật (Git + fallback tải ZIP) (2026-12-16):**
  - [app_config.json](file:///d:/CODE/python/tool_slide/app_config.json): Lưu `app_name`, `app_version` (`1.0.0`), `git_remote` (`origin`), `git_branch` (`main`), `repo_url` (`https://github.com/damthuong/chorus_tool.git`), `auto_check_update` (`true`).
  - [core/updater.py](file:///d:/CODE/python/tool_slide/core/updater.py): Đọc config (tương thích cả chạy source lẫn PyInstaller `sys._MEIPASS`), so sánh SemVer, kiểm tra phiên bản từ GitHub Raw (`raw.githubusercontent.com`, fallback `git fetch`), và cập nhật qua `git pull --ff-only` hoặc fallback tải ZIP nhánh `main` cho máy chưa cài Git (khi chạy `.exe` sẽ mở trang GitHub tải bản mới).
  - [ui/app.py](file:///d:/CODE/python/tool_slide/ui/app.py): Thêm badge phiên bản trên header (`v1.0.0 · Mới nhất` / `Có bản vX.Y.Z · Cập nhật`), tự kiểm tra ngầm lúc mở app (bỏ qua khi chạy `pytest`), hỗ trợ kiểm tra thủ công và xác nhận cập nhật.
  - Kiểm thử: **33/33 pass** (đã thêm 5 unit test trong `tests/test_updater.py`).
- **Hoàn thành Giai đoạn 6 — Đóng gói `.exe` bằng `PyInstaller` (2026-12-16):**
  - Đã tạo script [build_exe.py](file:///d:/CODE/python/tool_slide/build_exe.py) (tích hợp bản vá CPython 3.10.0 `bpo-45392` cho `dis._unpack_opargs`) và build thành công [dist/ToolSlide.exe](file:///d:/CODE/python/tool_slide/dist/ToolSlide.exe) (`--onefile --windowed --collect-all customtkinter --add-data "app_config.json;."`).
- **Hoàn thành Giai đoạn 5O — Khắc phục 7 điểm review & tự tải/thay thế `ToolSlide.exe` (2026-12-16):**
  - `app_config.json`, `core/updater.py`, `ui/app.py`: Đã thêm `exe_download_url` (`releases/latest/download/ToolSlide.exe`), ưu tiên `sys._MEIPASS/app_config.json` khi chạy `.exe`, kiểm tra chữ ký PE (`MZ`) + dung lượng hợp lệ, dùng PowerShell `-EncodedCommand` (UTF-16LE, an toàn với dấu tiếng Việt/khoảng trắng) đợi PID cũ tắt, thay thế `.exe` và tự mở lại app (fallback 1 hộp thoại mở GitHub Releases nếu lỗi quyền ghi/404).
  - `ui/ppt_tab.py`: Đã bind `<MouseWheel>` cho thẻ nổi `ghost`; reset `_selected_background_source` ngay lập tức khi xóa/thay danh sách file.
  - `core/chord_cleaner.py`, `ui/chord_tab.py`: `estimate_page_fit` hỗ trợ `column_split_line` kiểm tra tràn từng cột ở chế độ 2 cột; không ép `8pt` khi đang gõ dở cỡ chữ 2 chữ số; debounce 250ms khi nhập tay tên Font; đồng bộ `<MouseWheel>` 2 cột Live Preview; hủy timer debounce khi chuyển bài.
  - Kiểm thử hồi quy: **34/34 pass** (`.\.venv\Scripts\pytest.exe -v`) và đã đóng gói lại [dist/ToolSlide.exe](file:///d:/CODE/python/tool_slide/dist/ToolSlide.exe).
- **Hoàn thành Giai đoạn 5P — Undo/Redo như Word (`Ctrl+Z`/`Ctrl+Y`) & Cài đặt đường dẫn lưu mặc định (2026-12-16):**
  - `ui/chord_tab.py`: Đã bật `undo=True, autoseparators=True, maxundo=-1` trên ô nhập lời `txt_input`, hỗ trợ `Ctrl+Z` (Undo), `Ctrl+Y` / `Ctrl+Shift+Z` (Redo), `Ctrl+A` (Chọn tất cả), `Ctrl+V` ghi đè vùng bôi đen; chèn `edit_separator()` quanh nút Dán / Mở .txt / Xóa để `Ctrl+Z` khôi phục lại ngay khi lỡ bấm nhầm; gọi `edit_reset()` khi đổi bài để tách lịch sử Undo từng bài.
  - `core/user_settings.py`, `ui/app.py`, `ui/ppt_tab.py`, `ui/chord_tab.py`: Lưu đường dẫn mặc định PowerPoint & Word tại `%APPDATA%\ToolSlide\user_settings.json` (không mất khi update app hoặc chạy `.exe`); thêm nút **`Cài đặt`** gọn trên Header mở `SettingsDialog` cập nhật tức thì cho cả 2 tab.
  - Kiểm thử hồi quy: **37/37 pass trong 12.99 giây** (đã thêm `tests/test_user_settings.py`, test UI Undo/Redo & Settings, và sửa `test_load_app_config_reads_project_json` đọc động theo `app_config.json`).
  - Đã tạo hướng dẫn build nội bộ `BUILD_EXE_GUIDE.md` (đưa vào `.gitignore`) và đóng gói lại [dist/ToolSlide.exe](file:///d:/CODE/python/tool_slide/dist/ToolSlide.exe) cho phiên bản `v1.1.1`.
- **Hoàn thành Giai đoạn 5Q — Nâng cấp giao diện toàn app (theo `frontend-design`), hoàn thiện Popup & Chọn nền từ file ngoài (2026-12-16):**
  - `ui/theme.py`, `ui/app.py`: Giữ bảng màu sáng sạch + xanh dương (`#F8FAFC`, `#FFFFFF`, `#F1F5F9`, `#0F172A`, `#1D4ED8`, `#DBEAFE`) theo góp ý người dùng và thêm `center_toplevel_on_parent`; Header 1 dòng gọn; các nút phụ chuyển phẳng không viền; tự kiểm tra update lúc mở app chỉ làm nổi bật badge `Có bản vX.Y.Z · Cập nhật` (không tự bật popup chặn màn hình).
  - `ui/ppt_tab.py`: Làm phẳng Top bar & Thanh đáy; thêm nút **`+ Nền từ file khác`** hỗ trợ cả PowerPoint (render slide 1 xóa chữ) và file ảnh (`.png`/`.jpg`/`.jpeg`) làm nền chung mà không thêm vào danh sách ghép; `Xóa hết` hỏi xác nhận khi `>= 3` file; `SlidePreviewDialog` căn giữa, phím `Esc` đóng, tự focus, co giãn ảnh khi resize và không mở trùng cửa sổ.
  - `ui/chord_tab.py`, `core/chord_cleaner.py`: Rút gọn nhãn thanh cài đặt bài; ô nhập lời cho phép sửa có nền trắng `#FFFFFF` viền rõ, còn khung Live Preview chỉ đọc có nền nhạt `#F8FAFC` và scale cỡ chữ trực quan theo `lyric_font_size`; bỏ lặp tiêu đề khi `# Tiêu đề` trùng với ô Tiêu đề bài.
  - Toàn bộ `SettingsDialog` (`620×324`, `Esc`/`Enter`) và `messagebox` đã căn giữa cửa sổ cha (`parent=self`).
  - Kiểm thử hồi quy toàn bộ: **38/38 pass** (`.\.venv\Scripts\pytest.exe -v`).
- **Hoàn thành Giai đoạn 5R — Hỗ trợ cả 3 Theme (`Daylight` / `Stage Dark` / `Midnight Studio`) & hoàn thiện nút phụ có viền rõ (2026-12-16):**
  - `ui/theme.py` & `core/user_settings.py`: Định nghĩa 3 bộ màu đầy đủ (`light_blue` = `Daylight`, `dark_blue` = `Stage Dark`, `dark_indigo` = `Midnight Studio`), lưu lựa chọn `theme_id` bền vững trong `%APPDATA%\ToolSlide\user_settings.json` (mặc định `light_blue`, tự fallback nếu giá trị không hợp lệ).
  - `ui/app.py`, `ui/ppt_tab.py`, `ui/chord_tab.py`: Dropdown `CTkOptionMenu` trên Header chọn thẳng bất kỳ theme nào trong 3 theme (không lặp trong `SettingsDialog`); chuyển cơ chế đổi theme sang **cập nhật màu trực tiếp (in-place)** và bỏ gọi `ctk.set_appearance_mode()` lúc đổi theme (thay bằng cấp màu trực tiếp scrollbar/placeholder + `DwmSetWindowAttribute` cho thanh tiêu đề Windows) để chuyển **Sáng ↔ Tối** nhanh tức thì ngang **Tối xanh ↔ Tối tím**, không vẽ lại toàn bộ cây widget.
  - Khôi phục viền `1px` rõ ràng cho toàn bộ nút phụ; đồng bộ `+ Nền từ file khác` về cùng kiểu nút phụ với `+ Thêm file`; đồng bộ thanh đáy Tab 1 dạng khung thẻ `BG_SURFACE` giống Tab 2; để trống dòng trạng thái đáy Tab 1 khi chưa bấm ghép; phân biệt rõ nền ô nhập liệu (`BG_EDITOR`) với khung preview chỉ đọc (`BG_PREVIEW`) trên cả 3 theme.
  - Đã xóa thư mục `.agents/skills/frontend-design` (giữ `taste-skill` ở Global).
  - Kiểm thử hồi quy toàn bộ: **40/40 pass** (`.\.venv\Scripts\pytest.exe -v`, bao gồm test lưu `theme_id` và test chuyển vòng cả 3 theme giữ nguyên trạng thái 2 tab).
- **Hoàn thành Giai đoạn 5S — Tự ẩn thanh cuộn toàn app, hoàn thiện đồng bộ theme & dọn UI/UX (2026-12-16):**
  - `ui/theme.py`: Thêm helper dùng chung tự ẩn/hiện scrollbar (`install_autohide_scrollable_frame_scrollbar`, `install_autohide_text_scrollbar`), đồng bộ màu `_parent_canvas`/`_parent_frame` (`sync_scrollable_frame_theme`), đồng bộ `bg_color` góc nút con của `CTkSegmentedButton` (`sync_segmented_button_theme`), và `status_color()`.
  - `ui/ppt_tab.py`: Tự ẩn scrollbar ở `scroll_list`, `first_slide_scroll`, `SlidePreviewDialog`; thêm nút `Bỏ nền ngoài` xóa hẳn card nền ngoài; bỏ dấu `· ` thừa; giữ màu ngữ nghĩa trạng thái và cập nhật theme cho `SlidePreviewDialog` đang mở; truyền `parent=self` cho mọi `filedialog`; dọn `export_ui_state`/`restore_ui_state`.
  - `ui/chord_tab.py`: Tự ẩn scrollbar ở `song_pills_scroll`, `preview_scroll`, `preview_two_col_scroll`; để trống `lbl_word_status` lúc đầu; đổi `opt_font_size`/`opt_font_name` sang `BG_EDITOR`; cập nhật màu con trỏ gõ `insertbackground`; giữ màu trạng thái khi đổi theme; truyền `parent=self` cho `filedialog`; dọn `export_ui_state`/`restore_ui_state`.
  - `tests/test_ui_smoke.py`: Thêm bài test kiểm toán đệ quy toàn bộ cây widget (từ gốc tới mọi `CTkBaseClass`, `tk.Canvas`, `tk.Text`, `tk.Entry`, kể cả `SlidePreviewDialog`) khi chuyển vòng `Stage Dark` → `Daylight` → `Midnight Studio` → `Stage Dark` → `Daylight`. Full suite: **41/41 pass**.
- **Gỡ tính năng "Tách theo ---" (2026-12-16):** Đã xóa hoàn toàn nút `Tách theo ---`, `_split_current_by_separator` trong `ui/chord_tab.py`, `_SONG_SEPARATOR_RE` & `split_songs_from_text` trong `core/chord_cleaner.py`, và `test_split_songs_from_text_utility` trong `tests/test_chord_cleaner.py` theo yêu cầu người dùng.
- **Hoàn thành Giai đoạn 5T — 3 Tab theo quy trình mới (`Lời Nhạc (Word)` · `Tạo Slide` · `Ghép Slide`) & Tính năng tạo PowerPoint bài hát từ lời đã lọc hợp âm (2026-12-16):**
  - **Thứ tự 3 tab trên Header (`ui/app.py`):**
    1. **Tab 1:** `Lời Nhạc (Word)` (mở mặc định đầu tiên).
    2. **Tab 2:** `Tạo Slide` (`ui/slide_tab.py`) — tạo file `.pptx` riêng cho từng bài hát.
    3. **Tab 3:** `Ghép Slide` (`ui/ppt_tab.py`) — ghép các file `.pptx` thành chương trình chiếu.
  - **Core mới (`core/slide_builder.py`):**
    - `format_song_filename()`: lọc ký tự cấm Windows, viết hoa chữ cái đầu mỗi từ, giữ đủ dấu tiếng Việt (`Ngợi Khen Cha.pptx`).
    - `build_song_slides()`: xóa hợp âm, ẩn nhãn `[Verse]`/`[Chorus]` (vẫn dùng làm ranh giới đoạn), chia 2–3 dòng/slide cân bằng không bao giờ trộn 2 đoạn (4→`2+2`, 5→`3+2`, 7→`3+2+2`), có tùy chọn `2 dòng` / `3 dòng`.
    - `create_song_presentation()`: chạy trong `run_in_ppt_worker` — nhân bản trực tiếp **Slide 1 mẫu** làm Tiêu đề và **Slide 2 mẫu** làm Lời (kế thừa nền, vị trí, font, cỡ chữ, màu chữ, đổ bóng, xóa chữ thừa bài mẫu cũ), hỗ trợ tùy chỉnh đè sau (Font / Cỡ lời / Màu chữ) và hỗ trợ mẫu ảnh `.png`/`.jpg`.
    - `discover_templates_in_dir()`: tự động lấy tối đa 12 file PowerPoint mới nhất trong thư mục lưu PowerPoint của Tab 2 (không lưu thừa vào `user_settings.json`).
  - **Giao diện Tab 2 (`ui/slide_tab.py`):**
    - Nút **`Lấy từ Tab Word`** (1 bài kéo thẳng; ≥ 2 bài mở `WordSongPickerDialog` có checkbox chọn 1 hoặc nhiều bài).
    - Ô `Tên file (.pptx)` riêng cho từng bài (gợi ý Title Case đủ dấu, sửa tay thoải mái), Live Preview phân slide từng thẻ, dải thumbnail chọn mẫu nền giống Tab 3 + nút `+ Chọn mẫu khác` & `Bỏ mẫu ngoài`, nút `Xem trước slide` (`SlidePreviewDialog`), `Mở file`, `Mở thư mục`.
    - Đồng bộ 100% 3 theme (`Daylight` / `Stage Dark` / `Midnight Studio`) và tự ẩn toàn bộ scrollbar khi chưa tràn.
  - **Kiểm thử hồi quy toàn bộ:** **46/46 pass** (`.\.venv\Scripts\pytest.exe -v`, gồm 5 test mới trong `tests/test_slide_builder.py` và mở rộng test kiểm toán 3 theme toàn cây widget cho cả 3 tab trong `tests/test_ui_smoke.py`).
- **Hoàn thành Giai đoạn 5U — Tinh chỉnh Tab `Tạo Slide` (đọc rõ tiêu đề ≥ 2 bài & trình soạn kịch bản Slide `Enter×1` / `Enter×2`, 2026-12-16):**
  - `core/slide_builder.py`: Đã thêm `format_slides_to_script()`, `parse_script_to_slides()` (xuống 1 dòng `\n` = xuống dòng trong cùng slide, xuống 2 dòng `\n\n` = sang slide khác), và `extract_song_display_title()`.
  - `ui/slide_tab.py` & `ui/chord_tab.py`:
    - Mở rộng hiển thị tiêu đề trên thanh pill bài hát (tối đa 34 ký tự, tự giãn theo chữ) và `WordSongPickerDialog` (`580×430` có thể co giãn, tự nhận tiêu đề từ `#` / dòng đầu nếu trống, hiện kèm dòng lời mở đầu) để đọc rõ tiêu đề khi chọn từ 2 bài trở lên.
    - Thêm 2 sub-tab ở khung trái Tab `Tạo Slide`: **`Chỉnh Slide`** (tự mở sau khi lấy từ Tab Word hoặc bấm `Chia lại`, áp dụng quy tắc xuống 1 dòng trong slide & xuống 2 dòng sang slide mới, cập nhật Live Preview bên phải tức thì và xuất PowerPoint khớp 100%) và **`Lời gốc`** (dán lời có hợp âm).
  - Kiểm thử hồi quy toàn bộ: **47/47 pass** (`.\.venv\Scripts\pytest.exe -v`, bao gồm kiểm toán 3 theme toàn cây widget cho cả 3 tab và `seg_left_mode`/`txt_script`).
- **Hoàn thành Giai đoạn 5V — Tối ưu 4 mẫu nền, tự thu gọn sau khi chọn mẫu, bỏ nút thừa & thêm nút `Gọn lời` (2026-12-16):**
  - `core/slide_builder.py` & `ui/slide_tab.py`: Giới hạn tự quét **4 file mẫu** mới nhất trong thư mục lưu để tải preview nhanh.
  - `ui/slide_tab.py` & `ui/ppt_tab.py`: Tự động thu gọn dải preview mẫu/nền ngay sau khi chọn xong mẫu (cả Tab `Tạo Slide` và Tab `Ghép Slide`).
  - `core/chord_cleaner.py`: Đã thêm `trim_edge_markers()` xóa số đánh thứ tự (`1.`, `2)`, `3 `,...) và dấu câu thừa (`. , ; : ? ! - ...`) ở 2 đầu dòng mà không phá hợp âm `[Am]`, nhãn `[Verse]/[Chorus]` hay dòng trống ngăn slide.
  - `ui/chord_tab.py` & `ui/slide_tab.py`: Bỏ các nút thừa (`Dán`, `Xóa` ở Tab Word; `Chia lại`, `Dán`, `Xóa` ở Tab Tạo Slide; giữ nguyên `Xóa hết` ở Tab Ghép Slide); thêm nút **`Gọn lời`** (hỗ trợ `Ctrl+Z` 1 chạm hoàn tác) ở cả 2 tab lời nhạc.
  - Kiểm thử hồi quy toàn bộ: **48/48 pass** (`.\.venv\Scripts\pytest.exe -v`).
- **Hoàn thành Giai đoạn 5W — Nâng cấp khung phải Tab `Tạo Slide` thành Live Slide Stage 16:9 trực quan (2026-12-17):**
  - `core/slide_builder.py`: Đã thêm `read_pptx_template_preview_styles()` (đọc nhanh font/cỡ chữ/màu chữ của Slide 1 & Slide 2 từ XML `.pptx` không cần COM) và `render_slide_preview_image()` (Pillow render ảnh 16:9 sắc nét `720×405` ghép ảnh nền mẫu + chữ tiếng Việt căn giữa + tự xuống dòng + đổ bóng).
  - `ui/slide_tab.py`: Thay danh sách thẻ text dọc lặp lại bằng **Sân khấu xem trước 16:9 trực quan** co giãn giữ chuẩn tỷ lệ 16:9, kèm điều hướng `◀ Slide X/Y ▶`, dải nút nhảy slide (`1 · Tiêu đề`, `2`, `3`...), và **tự động nhảy đúng slide đang đặt con trỏ** khi chỉnh trong `Chỉnh Slide`; đổi Font/Cỡ/Màu hoặc chọn mẫu nền cập nhật ngay tức thì; đồng bộ 100% 3 theme & autohide scrollbar.
  - Kiểm thử hồi quy toàn bộ: **48/48 pass** (`.\.venv\Scripts\pytest.exe -v`).
- **Hoàn thành Giai đoạn 5X — Sửa nhận diện màu/font thực từ mẫu `.pptx` (hỗ trợ `schemeClr`/Theme), bỏ chữ `'Theo mẫu'` & sửa tràn chữ thanh mẫu (2026-12-17):**
  - `core/slide_builder.py`: Nâng cấp `read_pptx_template_preview_styles()` đọc đầy đủ `srgbClr` + `schemeClr` (`tx1`/`dk1`/`lt1`/`accent*`) qua `theme1.xml` (`clrScheme`, `fontScheme`) + `slideMaster1.xml` (`p:clrMap`, `txStyles`), tự động **bỏ qua các slide đầu không có chữ** (kể cả slide chỉ có số trang/footer/date placeholder) ở cả Live Preview XML lẫn PowerPoint COM export; giữ nguyên 100% định dạng gốc của mẫu khi không chỉnh đè; xóa placeholder trống thừa (`Click to add title`).
  - `ui/slide_tab.py`: Bỏ hoàn toàn nhãn `'Theo mẫu'`, hiển thị trực tiếp giá trị thật (Font, Cỡ chữ lời, Màu chữ) của mẫu đang chọn; rút gọn nhãn thanh mẫu thành `Mẫu nền Slide` + cắt gọn tên file dài; **không bao giờ tự reset `_selected_template_source`** khi đổi thư mục lưu hoặc sau khi xuất file mới đẩy mẫu ra khỏi top 4 (luôn ghim mẫu đang chọn trong `_template_sources()`).
  - Kiểm thử hồi quy toàn bộ: **51/51 pass** (`.\.venv\Scripts\pytest.exe -v`, bao gồm test End-to-End thật UI + PowerPoint COM không mock cho kịch bản chọn mẫu → đổi thư mục lưu → xuất lần 1 & lần 2).
- **Hoàn thành Giai đoạn 5Y — Tách biệt hoàn toàn 4 đường dẫn thư mục trong `Cài đặt` (`SettingsDialog` & `UserSettings`, 2026-12-17):**
  - `core/user_settings.py`: Mở rộng `UserSettings` (lưu tại `%APPDATA%\ToolSlide\user_settings.json`) với đầy đủ 4 đường dẫn tách biệt:
    1. `word_output_dir` — Thư mục lưu Word mặc định (Tab 1 `Lời Nhạc (Word)`).
    2. `slide_template_dir` — Thư mục chứa mẫu nền slide (Tab 2 `Tạo Slide`, tự quét tối đa 4 file mẫu mới nhất).
    3. `song_slide_output_dir` — Thư mục lưu slide bài hát mới (Tab 2 `Tạo Slide`, mặc định rơi về `ppt_output_dir` hoặc `Documents` nếu để trống).
    4. `ppt_output_dir` — Thư mục lưu PowerPoint ghép (Tab 3 `Ghép Slide`).
  - `ui/app.py`: Cập nhật `SettingsDialog` (`640×466`) hiển thị rõ 4 mục đường dẫn riêng biệt theo đúng thứ tự quy trình 3 tab; dùng `dataclasses.replace` khi đổi theme để bảo toàn đủ cả 4 đường dẫn.
  - `ui/slide_tab.py`: Tách hoàn toàn `self.template_dir` khỏi `self.output_dir` (`set_template_dir`, `_scan_template_dir`); đổi thư mục lưu đầu ra hoặc xuất file mới không còn quét lại hay làm thay đổi dải chọn mẫu preview.
  - Kiểm thử hồi quy toàn bộ: **51/51 pass trong 55.16 giây** (`.\.venv\Scripts\pytest.exe -v`).
- **Hoàn thành Giai đoạn 5Z — Hiệu chỉnh Live Preview Tab `Tạo Slide` khớp 1:1 kích cỡ chữ & vị trí xuống dòng với PowerPoint thật (2026-12-17):**
  - `core/slide_builder.py`:
    - Bỏ hệ số phóng đại thừa `* 1.12` và trần kích thước giả trong `render_slide_preview_image()`; tính `px_size = round(effective_pt * (height / slide_height_pt))` đúng tỷ lệ thật với PowerPoint.
    - Đọc chính xác kích thước trang slide (`p:sldSz cx, cy` từ `ppt/presentation.xml`), tọa độ & độ rộng thực của hộp chữ (`a:xfrm` với kế thừa từ `slideLayout`/`slideMaster` cho placeholder), lề trong `a:bodyPr` (`lIns`/`rIns`/`tIns`/`bIns`), căn lề (`algn`, `anchor`), giãn dòng (`lnSpc`), và `normAutofit` (`fontScale`) qua `SlideTextBoxLayout`.
    - Quét thêm Windows Registry Fonts để nhận mọi font đã cài trên máy; khi mẫu dùng font không có trên Windows (như `BlinkMacSystemFont`), tự rơi về font Theme của mẫu (`Calibri`) giống hệt cơ chế thay thế của PowerPoint Windows thay vì `Segoe UI` (vốn rộng hơn ~9%).
    - Dùng `draw.textlength()` đo độ rộng advance thực khi xuống dòng và giãn dòng `1.22 × px_size` (đã hiệu chuẩn trực tiếp với PowerPoint COM: sai lệch < 1–2px trên 720px).
  - `ui/slide_tab.py`: Khung sân khấu xem trước tự bám đúng tỷ lệ thực `slide_width_pt / slide_height_pt` của file mẫu.
  - Kiểm thử hồi quy toàn bộ: **52/52 pass trong 49.25 giây** (`.\.venv\Scripts\pytest.exe -v`, có test so sánh trực tiếp PNG xuất từ PowerPoint COM thật với Pillow preview lệch `<= 8px`).
- **Hoàn thành Giai đoạn 5AA — Hiệu chỉnh công thức đo tràn trang Word (`estimate_page_fit`) khớp 40/40 trường hợp với Microsoft Word thật (2026-12-17):**
  - `core/chord_cleaner.py`: Bỏ ước lượng thô (`chars_per_line = 21`, `capacity = 24 - 3`) vốn đếm dư dòng wrap và thiếu chiều cao A4; thay bằng đo trực tiếp theo đúng hình học trang A4 của `word_exporter.py` (`494.48 × 748.29 pt`, cột 2 rộng `236.74 pt`), đọc chiều cao dòng chuẩn Word từ bảng TrueType `OS/2 + hhea` (`max(usWinAscent + usWinDescent, hhea) / upm`) và đo độ rộng thực từng câu bằng `draw.textlength()` theo đúng `font_name` đang chọn.
  - `core/word_exporter.py` & `ui/chord_tab.py`: Truyền `font_name` vào cả `split_lines_for_two_columns()` và `estimate_page_fit()`; sửa câu gợi ý khi đã bật 2 cột thành `gợi ý giảm cỡ chữ` (hoặc `chỉnh chia cột / giảm cỡ chữ` nếu chỉ bị lệch 1 cột).
  - Kiểm thử trực tiếp bằng Microsoft Word COM: khớp **40/40** tổ hợp (`Times New Roman`, `Arial`, `Calibri`, `Tahoma` × 1–2 cột × 16–24pt); thêm `test_estimate_page_fit_matches_real_microsoft_word_pagination` trong `tests/test_word_exporter.py`. Full suite: **53/53 pass trong 61.64 giây**.
- **Hoàn thành tinh chỉnh nhãn gọn & thông báo lỗi lưu file tiếng Việt (2026-12-17):**
  - `ui/chord_tab.py`: Đổi tiêu đề khung xem trước thành `Xem trước (Word)` (căn trái, không bị đẩy mất chữ khi bật 2 cột) và rút gọn checkbox `Bỏ ngoặc [ ] cấu trúc` → `Bỏ ngoặc [ ]`.
  - `ui/theme.py`, `ui/chord_tab.py`, `ui/slide_tab.py`, `ui/ppt_tab.py`: Thêm `format_file_save_error()` dịch lỗi `PermissionError` / file đang mở trong Word hoặc PowerPoint sang tiếng Việt rõ ràng kèm hướng dẫn đóng file hoặc đổi tên trên cả 3 tab.
  - Kiểm thử hồi quy: toàn bộ **53/53 test** (`tests/test_ui_smoke.py` 12/12 pass + toàn bộ test core/Word/PowerPoint pass).
- **Hoàn thành sửa lỗi SSL tự cập nhật trên Windows & phát hành GitHub Release `v1.2.1` (2026-12-17):**
  - `core/updater.py`: Thêm `_create_ssl_context()` & `_urlopen()` dùng chung cho cả kiểm tra phiên bản, tải ZIP và tải `.exe` — ưu tiên gói chứng chỉ chuẩn `certifi` và có fallback chỉ nạp kho `ROOT` của Windows (`VERIFY_X509_TRUSTED_FIRST`), khắc phục dứt điểm lỗi ngẫu nhiên `SSL: CERTIFICATE_VERIFY_FAILED (unable to get issuer certificate)` do OpenSSL 1.1.1 trên Windows nạp trùng bản ký chéo ở kho `CA`.
  - `requirements.txt`, `build_exe.py`: Thêm `certifi>=2024.0.0` và `--collect-data certifi` để nhúng `certifi/cacert.pem` vào `ToolSlide.exe`.
  - Kiểm thử: **54/54 pass** (`.\.venv\Scripts\pytest.exe -v`) + kiểm chứng 10/10 lần kết nối HTTPS thành công ở cả 2 nhánh (`certifi` và Windows `ROOT` fallback). Đã đóng gói `ToolSlide.exe` (`v1.2.1`) và đăng lên GitHub Release `v1.2.1`.
- **Hoàn thành Giai đoạn 5AD — Tinh chỉnh giao diện & trải nghiệm cả 3 Tab (2026-12-17):**
  - **Tab 1 (`ui/chord_tab.py`):** Bỏ hẳn checkbox `Bỏ ngoặc [ ]`; mặc định xóa sạch mọi cặp `[...]` (cả hợp âm lẫn `[x2]`...) trừ cấu trúc `[Chorus]`/`[Điệp khúc]`/`[Verse]`... thì bỏ `[]` giữ chữ in đậm nghiêng (`smart_chord_only=False, strip_structure_brackets=True`). Cố định cột tiêu đề `Xem trước (Word)` (`weight=0`), thu gọn nút chia cột và rút gọn badge tràn trang còn `~X/Y dòng · Dễ tràn 1 trang` / `~X/Y dòng · Vừa 1 trang` (hết mất chữ `Xem t`).
  - **Tab 2 (`core/slide_builder.py`, `ui/slide_tab.py`):** Bỏ hẳn ô `Lời gốc` & thanh chuyển sub-tab, chỉ giữ 1 ô `Chỉnh Slide` duy nhất (`parse_script_to_slides` tự lọc hợp âm & hỗ trợ `hide_structure_labels` trực tiếp); đưa hint vào trong ô `Chỉnh Slide` căn giữa cân đối 1:1 với hint khung xem trước bên phải, đưa thanh chip nhảy slide vào bên trong mép dưới `_stage_frame` (ẩn khi < 2 slide) để mép trên/dưới 2 khung Trái–Phải luôn thẳng hàng tuyệt đối; tick/bỏ tick `Ẩn [Verse]/[Chorus]` hoặc đổi `Dòng/slide` sau khi đã chỉnh tay không còn revert làm mất tinh chỉnh; thêm `<Font mẫu> (Mẫu)` & `<Cỡ chữ mẫu> (Mẫu)` vào đầu dropdown để quay lại định dạng mẫu sau khi đổi font/cỡ; tự mở rộng lại dải preview mẫu khi không còn mẫu nào được chọn.
  - **Tab 3 (`ui/ppt_tab.py`):** Bỏ 6 dấu chấm thừa `⋮⋮` ở đầu mỗi dòng danh sách file (và thẻ kéo nổi), vẫn giữ nguyên kéo thả trên cả dòng; tự mở rộng lại dải preview nền khi bỏ chọn nền / bỏ nền ngoài / xóa file nền.
  - **Kiểm thử hồi quy toàn bộ:** **54/54 pass trong 55.73 giây** (`.\.venv\Scripts\pytest.exe -v`).
- **Hoàn thành Giai đoạn 5AE — Tối ưu khởi động nhanh & tăng tốc đổi theme không đệ quy thừa (2026-12-17):**
  - `ui/app.py`:
    - Khởi động chỉ dựng trước Header + Tab 1 `Lời Nhạc (Word)`, dựng ngầm Tab 2 & Tab 3 sau `250ms` qua `_ensure_secondary_tabs_built()`.
    - Cắt đứt đệ quy đổi màu từ cửa sổ gốc & `self.container` (`fg_color=theme.BG_APP`) lan xuống 2 tab đang ẩn; chỉ đổi màu ngay Header + Tab đang mở (`_dirty_theme_tabs`), 2 tab ẩn đồng bộ màu khi bấm sang (đã gỡ bỏ `WM_SETREDRAW` vì không tương thích với `tk.Canvas` gây kẹt frame).
  - `ui/theme.py`, `ui/chord_tab.py`, `ui/slide_tab.py`, `ui/ppt_tab.py`: Thêm `retheme_frame_fast()` cập nhật màu các `CTkFrame` cha mà không kích hoạt vẽ lại đệ quy 2–4 lần trên toàn bộ widget con (giảm thời gian retheme các card khung chính từ `135.3ms` xuống `29.6ms`, nhanh hơn ~4.5 lần).
  - `ui/slide_tab.py`: Trì hoãn quét thư mục mẫu PowerPoint (`ensure_templates_scanned`) sang lần đầu mở Tab 2 để không khởi động PowerPoint COM ngay lúc mở app.
  - **Kiểm thử:** `tests/test_ui_smoke.py` **13/13 pass trong 40.42 giây** (đạt toàn bộ kiểm toán 3 theme toàn cây widget + `test_lazy_theme_defers_hidden_tabs_and_rethemes_on_tab_switch`).
- **Hoàn thành Giai đoạn 5AF — Đồng bộ thanh tiêu đề 3 tab (`52px`) & Bộ icon riêng của `ToolSlide` (2026-12-17):**
  - `ui/chord_tab.py`, `ui/slide_tab.py`, `ui/ppt_tab.py`: Đồng bộ thanh đầu tiên của cả 3 tab về cùng khung thẻ `BG_SURFACE` + viền `BORDER_LIGHT` và cố định `height=52` (`52px = 52px = 52px`), bổ sung assertion đo `winfo_height()` trong `tests/test_ui_smoke.py`.
  - `assets/app_icon.ico`, `assets/app_icon.png`, `ui/app.py`, `build_exe.py`: Tạo bộ icon riêng cho `ToolSlide` (multi-size `16–256px`), gắn đồng bộ qua `SetCurrentProcessExplicitAppUserModelID` + `iconbitmap(default=...)` + `iconphoto(True, ...)` ngay lúc khởi tạo (vô hiệu hóa icon chữ `C` trễ 200ms của CustomTkinter), và cấu hình `--icon` + `--add-data` sẵn trong `build_exe.py` để khi đóng gói `.exe` icon file và icon taskbar đồng nhất 100%.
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
