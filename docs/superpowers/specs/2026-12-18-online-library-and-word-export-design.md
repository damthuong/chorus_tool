# Thiết Kế: Kho Online/Local (Word & PowerPoint) và Xuất/Nạp Word Từng Bài

**Ngày:** 2026-12-18  
**Phạm vi:** Dự án `ToolSlide` (Windows Desktop App — `customtkinter`, Python 3.10+, đóng gói `.exe` bằng `PyInstaller`).  
**Trạng thái:** Đang chờ duyệt thiết kế.

---

## 1. Mục Tiêu & Lý Do (Intent & Why)

Người dùng hiện có kho khoảng ~100 MB gồm hàng trăm file PowerPoint bài hát (~320 KB/file, đặt tên theo tiêu đề tiếng Việt có dấu như `Aba Cha Yêu Ơi.pptx`, `Bài Ca Ngợi Khen.pptx`) và nhu cầu quản lý kho lời nhạc Word tương ứng.

Hiện tại mọi file đều nằm rời rạc trên ổ cứng từng máy, và Tab 1 (`Lời Nhạc (Word)`) chỉ cho xuất ghép tất cả bài vào 1 file `.docx` mà chưa hỗ trợ nạp nhiều file `.docx` hay lưu từng bài riêng theo tiêu đề.

Tính năng mới giúp:
1. **Tab 1 (`Lời Nhạc (Word)`):** Nạp nhiều file `.docx` (mỗi file thành 1 bài hát trong Tab 1) và xuất linh hoạt cả **ghép nhiều bài thành 1 file** lẫn **lưu riêng từng bài** (tên file = tiêu đề bài, giống Tab 2).
2. **Kho Online + Local thống nhất cho cả Word & PowerPoint:** Cho phép **chọn/tìm/xem trước** bài từ cả Local và Google Drive, đồng thời **lưu (xuất)** ra Local, đẩy lên Google Drive, hoặc cả hai — giữ nguyên trải nghiệm mượt như làm việc trên ổ cứng nhờ cache cục bộ thông minh.

---

## 2. Mục Tiêu, Ngoài Phạm Vi & Điều Cấm (Goals, Non-Goals, Anti-Goals)

### Goals
- **Tab 1 — Nạp nhiều file `.docx`:** Chọn nhiều file `.docx` (Local hoặc Online); mỗi file `.docx` được đọc thành 1 bài riêng (`SongDraft`) trong Tab 1 (tiêu đề, lời nhạc, nhận diện bố cục 1/2 cột nếu có).
- **Tab 1 — Xuất Word linh hoạt:** Giữ nguyên **Xuất ghép 1 file** như hiện tại; bổ sung **Xuất từng bài riêng** (và/hoặc bài hiện tại) với tên file đặt theo tiêu đề bài (Title Case đủ dấu tiếng Việt, tương tự Tab 2 `Tạo Slide`).
- **Kho Online 2 chiều (Google Drive + Google Apps Script):**
  - Quản lý tách biệt 2 thư mục trên Google Drive: `Word` (chỉ đọc/ghi `.docx`) và `PowerPoint` (chỉ đọc/ghi `.pptx`), tự lọc bỏ các file khác loại (như `.pdf`, ảnh rác).
  - Tìm kiếm tức thì hỗ trợ **gõ tiếng Việt không dấu** (ví dụ gõ `aba cha` ra `Aba Cha Yêu Ơi.pptx`).
  - **Xem trước (Preview)** ngay trong hộp thoại Kho Online trước khi chọn (PowerPoint: ảnh thumbnail slide đầu từ Drive + nút `Xem chi tiết` mở `SlidePreviewDialog`; Word: xem nhanh nội dung văn bản).
  - **Cache cục bộ theo `modifiedTime`:** Bài đã tải về máy sẽ không tải lại ở các lần sau nếu bản trên Drive chưa đổi.
  - **Lưu 2 chiều (Local / Online / Cả hai):** Áp dụng cho Tab 1 (Word ghép & từng bài), Tab 2 (Slide từng bài), Tab 3 (PowerPoint ghép).
  - **Bảo vệ ghi đè:** Khi lưu lên Online bị trùng tên file đã tồn tại trên Drive, **luôn hỏi xác nhận trước khi ghi đè** (hỗ trợ xử lý gọn cả khi lưu nhiều bài cùng lúc).
- **Bảo toàn 100% tính năng hiện có:** Không làm thay đổi hành vi sẵn có của 3 Tab khi người dùng không dùng Kho Online; giữ nguyên 3 Theme (`Daylight`, `Stage Dark`, `Midnight Studio`), Equal Edges, chiều cao thanh đầu `52px`, và đóng gói `.exe` nhẹ.

### Non-Goals
- Không xây dựng hệ thống tài khoản đăng nhập OAuth2/user riêng cho từng người trong app.
- Không hỗ trợ xóa hoặc đổi tên file trực tiếp trên Google Drive từ trong app (chỉ đọc/tải và tạo mới/ghi đè khi lưu; việc dọn/xóa thực hiện trực tiếp trên Google Drive web).
- Không đồng bộ tự động hai chiều dạng Google Drive Desktop (sync ngầm toàn bộ 100 MB lúc khởi động); chỉ tải theo nhu cầu khi người dùng chọn hoặc xem chi tiết.

### Anti-Goals (Những lỗi tuyệt đối tránh)
- Không làm chậm thời gian khởi động app hoặc chặn UI (`mainloop`) khi gọi mạng — mọi thao tác mạng phải chạy trong background thread.
- Không tự ý ghi đè âm thầm file trên Google Drive khi trùng tên.
- Không thêm thư viện Google SDK nặng gây phình file `.exe` hay lỗi SSL trên Windows (dùng `urllib` + `_create_ssl_context()` với `certifi` và Windows `ROOT` sẵn có).

---

## 3. Các Phương Án Đã Cân Nhắc (Approaches)

| Phương án | Tóm tắt | Ưu điểm | Đánh đổi |
|---|---|---|---|
| **1. Google Drive + Google Apps Script** *(Đã chọn)* | 2 thư mục `Word` / `PowerPoint` trên Drive + 1 Web App Apps Script miễn phí (`GET` danh sách/tải/thumbnail, `POST` upload có mã PIN). | Free 15 GB, không cần thẻ tín dụng, không cần OAuth trong `.exe`, vừa kéo-thả trên Drive vừa upload từ app, có sẵn thumbnail `.pptx`, không thêm thư viện nặng. | Giới hạn upload mỗi file qua Apps Script ~25–30 MB (rất dư với file thực tế ~320 KB). |
| **2. Google Drive API v3 (OAuth2)** | Đăng nhập tài khoản Google trong app qua OAuth2. | Upload file rất lớn (> 100 MB), phân quyền theo từng user Google. | Cấu hình Google Cloud phức tạp, token chế độ Test hết hạn mỗi 7 ngày, SDK nặng cho `.exe`. |
| **3. GitHub Repo + API** | Lưu `word/` và `powerpoint/` trong repo GitHub. | Tải nhanh, hỗ trợ file tới 100 MB. | Không có thumbnail `.pptx` sẵn, quản lý file không tiện bằng Drive, lịch sử Git phình khi ghi đè `.pptx`. |

**Quyết định:** Chọn **Phương án 1 (Google Drive + Google Apps Script)** theo xác nhận của người dùng (kích thước file thực tế ~320 KB/file, tổng ~100 MB).

---

## 4. Kiến Trúc & Thiết Kế Chi Tiết

### 4.1. Backend: Google Apps Script (`docs/google_apps_script_library.gs`)
Cung cấp sẵn file mã nguồn Google Apps Script hoàn chỉnh kèm hướng dẫn deploy 5 bước ngắn gọn để người dùng dán vào `script.google.com`.

- **Cấu trúc thư mục Google Drive (phẳng 1 cấp trong mỗi kho):**
  - 1 thư mục gốc trên Google Drive, bên trong có đúng 2 thư mục con: `word` (chứa phẳng toàn bộ file `.docx`) và `powerpoint` (chứa phẳng toàn bộ file `.pptx`).
- **Cấu hình trong script:**
  - `ROOT_FOLDER_ID`: ID của thư mục gốc duy nhất trên Google Drive (script tự tìm thư mục con `word` và `powerpoint` không phân biệt hoa/thường, tự tạo nếu chưa có).
  - `WRITE_PIN`: Chuỗi mã bảo mật dùng để xác thực khi app upload (ghi/ghi đè file).
- **Giao thức HTTP JSON (1 URL Web App duy nhất):**
  - `GET ?action=ping`: Trả `{"ok": true, "word_count": N, "ppt_count": M}` để nút `Kiểm tra kết nối` trong `Cài đặt` xác minh ngay.
  - `GET ?action=list&kind=word|ppt`: Liệt kê tất cả file đúng đuôi (`.docx` cho `word`, `.pptx` cho `ppt`; bỏ qua `.pdf` và các loại khác, bỏ qua file trong thùng rác). Trả mảng object:
    ```json
    {
      "ok": true,
      "files": [
        {
          "id": "1AbC...",
          "name": "Aba Cha Yêu Ơi.pptx",
          "size": 325632,
          "modified_time": "2026-08-09T06:48:00.000Z",
          "download_url": "https://drive.google.com/uc?export=download&id=1AbC...",
          "thumbnail_url": "https://drive.google.com/thumbnail?id=1AbC...&sz=w640"
        }
      ]
    }
    ```
  - `GET ?action=download&id=<FILE_ID>`: Fallback trả nội dung file dạng base64 JSON nếu tải trực tiếp `download_url` bị chặn/chuyển hướng xác nhận hoặc thư mục Drive để chế độ Private (không bật "Ai có liên kết cũng xem được"). *(Quyết định kỹ thuật: ưu tiên tải trực tiếp nhanh, tự fallback qua `action=download` để hoạt động ổn định cả khi chủ kho để thư mục Drive ở chế độ riêng tư!)*
  - `GET ?action=thumbnail&id=<FILE_ID>`: Fallback trả ảnh thumbnail slide đầu dạng base64 JSON (qua `DriveApp.getFileById(id).getThumbnail()`) khi `thumbnail_url` trả về lỗi 403/redirect do thư mục Drive ở chế độ Private.
  - `POST` JSON:
    ```json
    {
      "action": "upload",
      "pin": "123456",
      "kind": "word" | "ppt",
      "filename": "Aba Cha Yêu Ơi.pptx",
      "overwrite": false,
      "content_base64": "..."
    }
    ```
    - Kiểm tra `pin` (sai trả `{"ok": false, "error": "invalid_pin"}`).
    - Kiểm tra trong thư mục đích đã có file trùng `filename` (không phân biệt hoa/thường theo chuẩn Windows, chuẩn hóa NFC Unicode tiếng Việt) chưa:
      - Nếu đã tồn tại và `overwrite == false`: trả `{"ok": false, "code": "exists", "existing": {"id": "...", "name": "...", "modified_time": "...", "size": ...}}` (không ghi đè).
      - Nếu chưa tồn tại hoặc `overwrite == true`: dùng thuần `DriveApp` (không cần bật Advanced Drive Service để người dùng deploy đơn giản 5 bước) — chuyển file cũ vào Thùng rác (`setTrashed(true)`) rồi tạo file mới từ blob (`folder.createFile(blob)`), trả `{"ok": true, "file": {...}}`. Phía client `core/drive_library.py` sẽ tự dọn cache cũ theo `(kind, normalized_name)` nếu `file_id` thay đổi.

### 4.2. Core Client & Cache (`core/drive_library.py`)
Module nghiệp vụ thuần Python (không phụ thuộc `tkinter`/`customtkinter`), dễ kiểm thử độc lập:
- **Dataclass:**
  - `OnlineFileEntry(id, name, kind, size, modified_time, download_url, thumbnail_url)`
  - `OnlineUploadResult(ok, status, message, file_entry, existing_entry)` với `status` ∈ `{"uploaded", "exists", "invalid_pin", "error"}`
- **Mạng & SSL:** Tái sử dụng helper `_create_ssl_context()` (hoặc tách helper SSL dùng chung từ `core/updater.py`) để bảo đảm tương thích 100% khi chạy `.exe` trên Windows. Xử lý redirect của Google Apps Script (`script.google.com` → `script.googleusercontent.com`).
- **Tìm kiếm tiếng Việt không dấu (`normalize_search_text`):** Chuẩn hóa chữ thường + bỏ dấu tiếng Việt (kể cả `đ` → `d`), khớp mọi từ khóa người dùng gõ.
- **Cache cục bộ:**
  - Lưu tại `%APPDATA%\ToolSlide\drive_cache\` (cho phép override bằng biến môi trường hoặc tham số khi test):
    - `word/<file_id>__<safe_name>.docx`
    - `ppt/<file_id>__<safe_name>.pptx`
    - `thumbs/<file_id>.jpg`
    - `cache_index.json` lưu ánh xạ `file_id → {local_path, modified_time, size, name}`.
  - Khi cần lấy file về máy (`download_file` / `download_files_parallel` dùng `ThreadPoolExecutor(max_workers=4)`): nếu `file_id` đã có trong `cache_index.json`, file cục bộ còn tồn tại và `modified_time` khớp → trả thẳng đường dẫn cục bộ (0 giây). Nếu khác hoặc chưa có → tải mới và cập nhật `cache_index.json`.
- **Giới hạn an toàn upload:** Kiểm tra dung lượng file trước khi upload; nếu > 25 MB thì báo lỗi tiếng Việt rõ ràng gợi ý lưu Local hoặc upload trực tiếp lên Google Drive.

### 4.3. Core Đọc & Xuất Word Nâng Cao (`core/word_exporter.py`)
- **Đọc file `.docx` thành danh sách `SongInput` (`import_songs_from_docx(docx_path: Path) -> list[SongInput]`):**
  - Đọc các paragraph và section từ `.docx` bằng `python-docx`.
  - **Tự tách bài theo ngắt trang section (`WD_SECTION.NEW_PAGE`):** File `.docx` 1 bài trả về danh sách gồm đúng `1` bài; nếu người dùng mở lại file `.docx` ghép nhiều bài từng xuất từ `ToolSlide` (có `NEW_PAGE` giữa các bài, giữ nguyên `CONTINUOUS` của bố cục 2 cột trong cùng 1 bài) thì tự tách thành từng bài tương ứng thay vì dồn hết vào 1 bài.
  - Xác định **tiêu đề bài**: ưu tiên paragraph không rỗng đầu tiên của từng bài nếu được căn giữa hoặc in đậm/cỡ lớn hơn thân bài (đúng chuẩn file do `ToolSlide` xuất ra); nếu không rõ ràng thì lấy tên file (bỏ `.docx`) làm tiêu đề và giữ toàn bộ đoạn văn làm nội dung.
  - Nhận diện **số cột (`1` hoặc `2`)** từ `w:cols` trong section của từng bài (nếu có section 2 cột thì đặt `columns = 2`, ngược lại `1`).
  - Bảo toàn nhãn cấu trúc (`Chorus`, `Verse`, `Điệp khúc`...) và dòng trống phân khổ.
- **Xuất từng bài riêng (`export_songs_individually(...)`):**
  - Chuẩn hóa tên file theo tiêu đề bài (tái sử dụng hoặc đồng bộ quy tắc Title Case đủ dấu tiếng Việt + lọc ký tự cấm Windows `\/:*?"<>|`, fallback `Bai_1.docx` nếu chưa nhập tiêu đề).
  - Nếu trong 1 lượt xuất có 2 bài trùng tiêu đề thì tự thêm hậu tố `(2)` để không ghi đè lẫn nhau.
  - Tái sử dụng trực tiếp hàm xuất chuẩn hiện có (`export_songs_to_docx([song], path, ...)`) để bảo đảm định dạng Word 100% giống hệt nhau.

### 4.4. Cấu Hình Người Dùng (`core/user_settings.py` & `ui/app.py`)
- Mở rộng `UserSettings` (tương thích ngược 100% với file `user_settings.json` cũ):
  - `online_library_url: str = ""` (URL Google Apps Script Web App)
  - `online_library_pin: str = ""` (Mã bảo mật ghi file khi lưu lên Drive)
- Trong `SettingsDialog` (`ui/app.py`):
  - Giữ nguyên 4 mục thư mục Local hiện có.
  - Thêm mục **5. Kho Online (Google Drive)**:
    - Ô nhập `Link Apps Script` + ô nhập `Mã ghi file (PIN)` (ẩn ký tự `•`, có nút hiện/ẩn nhẹ) + nút `Kiểm tra kết nối` chạy nền hiển thị kết quả xanh/đỏ ngay trong hộp thoại.
  - Cập nhật `apply_settings()` ở `ToolSlideApp` để truyền cấu hình kho Online mới xuống các tab đang mở (không cần khởi động lại app).

### 4.5. Hộp Thoại Kho Online Dùng Chung (`ui/online_library_dialog.py`)
Hộp thoại `OnlineLibraryDialog(master, kind="word"|"ppt", ...)` hỗ trợ đầy đủ 3 Theme, căn giữa cửa sổ cha, phím `Esc` đóng:
- **Thanh trên:** Ô tìm kiếm (gõ lọc tức thì, không dấu) + nút `Làm mới` + nhãn trạng thái (`Đang tải danh sách...` / `Hiển thị X / Y bài`).
- **Khung chia 2 cột:**
  - **Bên trái (~55%):** Danh sách bài hát có **checkbox chọn nhiều bài** + hiển thị tên bài, dung lượng (`322 KB`), ngày cập nhật. Bấm vào dòng để xem preview bên phải; tích checkbox (hoặc double-click) để chọn bài.
  - **Bên phải (~45%) — Khung Xem trước:**
    - Với **`ppt`**: Tự tải nhanh ảnh **thumbnail slide đầu tiên** của Google Drive (~0.3s, có cache đĩa) hiển thị ở tỷ lệ 16:9 + nút **`Xem tất cả slide`** (tải riêng `.pptx` đó về cache và mở `SlidePreviewDialog` sẵn có).
    - Với **`word`**: Nút / tự động tải nhanh file `.docx` đang chọn về cache (file Word rất nhẹ ~15–30 KB nên gần như tức thì) và hiển thị nội dung lời bài hát ngay trong khung xem trước.
- **Thanh đáy:** Hiện số bài đã chọn (`Đã chọn N bài`) + nút `Hủy` + nút chính `Thêm N bài đã chọn` (khi bấm sẽ tải song song các file chưa có trong cache, hiện tiến độ rồi trả `list[Path]` về cho Tab gọi).

### 4.6. Tích Hợp Vào 3 Tab (Cô Lập Tối Đa, Không Phá Vỡ UI Cũ)

1. **Tab 1 — `Lời Nhạc (Word)` (`ui/chord_tab.py`):**
   - **Chọn / nạp nhiều file Word:** Trên thanh danh sách bài (hoặc nhóm nút nạp bài), thêm 2 nút gọn:
     - `Mở .docx` (Local — chọn 1 hoặc nhiều file `.docx`, mỗi file thành 1 bài mới trong `self.songs`; nếu Tab 1 đang chỉ có 1 bài trống mặc định thì thay thế bài trống đó để không dư bài rỗng).
     - `Kho Online` (mở `OnlineLibraryDialog(kind="word")`, tải các `.docx` đã chọn rồi nạp mỗi file thành 1 bài giống hệt `Mở .docx`).
   - **Chế độ xuất & Đích lưu ở thanh đáy:**
     - Chế độ xuất (`CTkSegmentedButton` gọn): **`Ghép 1 file`** (mặc định — giữ nguyên hành vi cũ) | **`Từng bài riêng`** (khi chọn `Từng bài riêng`, ô `Tên file Word` tự hiển thị tên gợi ý theo tiêu đề bài đang mở hoặc ghi chú `(Theo tiêu đề từng bài)` khi có ≥ 2 bài).
     - Đích lưu (`CTkSegmentedButton` gọn): **`Local`** (mặc định) | **`Online`** | **`Cả hai`**.
     - Khi đích là `Online` hoặc `Cả hai`:
       - Nếu lưu `Online` thuần: xuất ra thư mục tạm rồi upload lên Drive (không tạo file rác ở thư mục Local).
       - Nếu lưu `Cả hai`: xuất ra thư mục Local trước rồi upload bản đó lên Drive.
       - Kiểm tra trùng tên trước khi ghi đè; nếu trùng thì bật hộp thoại xác nhận:
         - Với 1 file: `File "<tên>" đã có trên Kho Online. Bạn có muốn ghi đè không?` (`Ghi đè` / `Bỏ qua`).
         - Với nhiều file cùng lúc (xuất từng bài): thêm lựa chọn `Ghi đè tất cả` / `Bỏ qua tất cả` để người dùng không phải bấm lặp lại nhiều lần.

2. **Tab 2 — `Tạo Slide` (`ui/slide_tab.py`):**
   - Giữ nguyên toàn bộ luồng tạo slide, preview 16:9 và mẫu nền.
   - Thanh đáy bổ sung chọn đích lưu gọn: **`Local`** (mặc định) | **`Online`** | **`Cả hai`** (upload vào thư mục `PowerPoint` trên Drive với đúng tên file `.pptx` tiêu đề bài, hỏi xác nhận trước khi ghi đè).

3. **Tab 3 — `Ghép Slide` (`ui/ppt_tab.py`):**
   - Thanh đầu (`52px`): giữ nguyên `Chọn các file PowerPoint` và `+ Thêm file`, bổ sung nút **`Kho Online`** (mở `OnlineLibraryDialog(kind="ppt")`). Các file chọn từ Online được tải về cache cục bộ và thêm thẳng vào `self.file_paths` — hưởng trọn 100% tính năng hiện có (kéo thả thứ tự, trộn với file Local, preview slide đầu, chọn nền chung, xem trước sau ghép).
   - Thanh đáy: bổ sung chọn đích lưu gọn **`Local`** (mặc định) | **`Online`** | **`Cả hai`** cho file PowerPoint sau khi ghép (hỏi xác nhận trước khi ghi đè trên Drive).

---

## 5. Điểm Đề Xuất (Designer Calls) Để Bạn Kiểm Tra

Những điểm nhỏ bạn chưa nêu chi tiết, mình đang chốt theo hướng hợp lý nhất (bạn có thể chỉnh nếu muốn khác):
1. **Hành vi khi nạp `.docx` vào Tab 1 đang có bài trống mặc định:** Nếu Tab 1 chỉ đang có 1 bài rỗng chưa gõ gì, nạp `.docx` sẽ thay thế bài rỗng đó; nếu đã có nội dung thì nối thêm vào cuối danh sách bài.
2. **Đặt tên file Word từng bài:** Dùng cùng quy tắc Title Case đủ dấu tiếng Việt như Tab 2 (`Ngợi Khen Cha.docx`).
3. **Upload khi trùng nhiều bài cùng lúc:** Hộp thoại xác nhận ghi đè hỗ trợ `Ghi đè`, `Ghi đè tất cả`, `Bỏ qua`, `Bỏ qua tất cả` (riêng 1 bài chỉ hiện `Ghi đè` / `Hủy`).
4. **Thư mục Drive riêng tư vs công khai:** Apps Script hỗ trợ cả 2 chế độ (ưu tiên tải trực tiếp + thumbnail URL nhanh nếu công khai; tự fallback qua `action=download` và `action=thumbnail` của Apps Script nếu thư mục Drive để riêng tư).
5. **Ghi đè trên Drive bằng `DriveApp` thuần:** Khi người dùng xác nhận ghi đè, Apps Script chuyển file cũ vào Thùng rác Drive (dễ khôi phục nếu bấm nhầm) rồi tạo file mới — giúp bạn deploy Apps Script chỉ 5 bước mà không cần bật thêm Advanced Drive Service.
6. **Mở lại file Word ghép nhiều bài:** Khi chọn 1 file `.docx` bình thường sẽ nạp thành 1 bài; nếu lỡ chọn file `.docx` ghép nhiều bài từng xuất từ `ToolSlide`, app tự tách theo ngắt trang section (`NEW_PAGE`) thành từng bài riêng trong Tab 1.

---

## 6. Chiến Lược Kiểm Thử

Tuân thủ quy tắc dự án:
- **Chỉ chạy bộ test liên quan trực tiếp đến các tính năng mới** (không chạy toàn bộ test PowerPoint/Word cũ cho đến lúc build `.exe`).
- **Test chạy app thực tế và thao tác trực tiếp trên giao diện app:**
  - Khởi chạy 1 local HTTP test server (Python `http.server` trên `127.0.0.1` port ngẫu nhiên) triển khai đúng 100% hợp đồng JSON/thumbnail/upload/overwrite của Google Apps Script.
  - Khởi chạy `ToolSlideApp` thật, cấu hình URL test server + PIN thật qua `SettingsDialog` / `UserSettings`, thao tác trực tiếp trên UI:
    - Tab 1: bấm nạp nhiều `.docx` (Local & Online), kiểm tra `self.songs` và hiển thị UI, chuyển chế độ `Từng bài riêng` / `Ghép 1 file`, chọn `Local` / `Online` / `Cả hai`, xác nhận hộp thoại ghi đè khi trùng tên, kiểm tra file `.docx` thật sinh ra trên đĩa và trên server.
    - Tab 2: chọn đích `Online` / `Cả hai` khi xuất slide, xác nhận upload & hỏi ghi đè.
    - Tab 3: mở `OnlineLibraryDialog`, gõ tìm kiếm không dấu, chọn bài, kiểm tra preview thumbnail, thêm vào danh sách ghép, xác nhận cache không tải lại lần 2 khi `modified_time` không đổi, và kiểm tra lưu file ghép lên Online.
  - Kiểm toán đổi 3 Theme trên tất cả widget/dialog mới (`OnlineLibraryDialog`, các nút/segmented button mới).

---

## 7. Phần Để Lại Cho Bước Lập Kế Hoạch (Left to Builder)

- Phân chia chi tiết từng task triển khai theo thứ tự ưu tiên (Core → UI → Test thực tế).
- Định nghĩa chính xác vị trí pixel/grid của nút và segmented button trên thanh đáy 3 tab để giữ nguyên Equal Edges và chiều cao thanh đầu `52px`.
- Chi tiết xử lý thread-safe `_safe_after` và hủy yêu cầu mạng cũ khi đóng dialog hoặc chuyển dòng preview nhanh.
