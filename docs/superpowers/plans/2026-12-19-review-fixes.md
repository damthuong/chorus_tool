# Kế Hoạch Sửa Lỗi Review Toàn Dự Án `tool_slide` (v1.3.0 → v1.3.1)

**Ngày lập:** 2026-12-19  
**Nguồn yêu cầu:** Báo cáo review dự án (`project_review.md`) & kế hoạch khung đã chốt với người dùng.  
**Nhánh làm việc:** `main` (hiện ở `v1.3.0`, chưa đăng GitHub Release).  
**Nguyên tắc bắt buộc:** Bảo toàn tính năng sẵn có (không hồi quy); chỉ chạy test liên quan ở từng đợt và đặt `NotificationTimeoutSeconds=60` cho pytest có GUI; test mới phải thao tác app/file/HTTP thật; KHÔNG build `.exe` hay đăng GitHub Release khi chưa có lệnh từ coordinator; không lưu bất kỳ chuỗi PIN thật nào trong tài liệu/repo.

---

## 1. Phạm Vi & Các Mục Hoãn

- **Làm trong đợt này:** Bước 0 (xóa PIN lịch sử Git) → Đợt 1A (Core & Security) + Đợt 1B (UI & UX) song song → Đợt 2 (Tests & Repo) → Đợt 3 (Tổng review, Full pytest, chuẩn bị `1.3.1`).
- **HOÃN (không làm đợt này):**
  - Mã hóa PIN bằng Windows DPAPI.
  - Kiểm tra SHA256 / GitHub Releases API cho updater.
  - Đổi cách đặt tên file cache trong `DriveLibraryClient`.
  - Refactor `UiQueueMixin` / gom code lặp giữa các tab.

---

## 2. Phân Chia Sở Hữu File & Chữ Ký Đóng Băng

### 2.1. Ma trận sở hữu file (tránh xung đột khi 1A & 1B chạy song song)

| Đợt / Agent | Thời điểm | File sở hữu độc quyền | File KHÔNG được chạm |
|---|---|---|---|
| **Bước 0** (`planner`) | Trước 1A/1B | Rewrite lịch sử Git (`git-filter-repo`), xóa `.worktrees/feat-online-library` | Không sửa logic code |
| **Đợt 1A** (`dev-core`) | Song song với 1B | `scripts/google_apps_script_library.gs`, `core/ppt_merger.py`, `core/drive_library.py`, `core/ppt_worker.py`, `core/updater.py`, `tests/fake_apps_script_server.py`, `tests/test_updater.py`, `tests/test_drive_library.py`, `tests/test_ppt_merger.py`, `tests/test_ppt_worker.py` (mới), `tests/test_online_settings.py` | Toàn bộ `ui/*`, `core/word_exporter.py`, `tests/conftest.py`, các file test UI |
| **Đợt 1B** (`dev-ui`) | Song song với 1A | `ui/app.py`, `ui/chord_tab.py`, `ui/slide_tab.py`, `ui/ppt_tab.py`, `ui/online_library_dialog.py`, `core/word_exporter.py`, `tests/test_online_library_ui.py`, `tests/test_tab1_word_online_e2e.py`, `tests/test_tabs23_online_e2e.py`, `tests/test_ui_smoke.py`, `tests/test_word_import_export_single.py` | Các file `core/*` khác, `scripts/*`, `tests/fake_apps_script_server.py` (chỉ đọc), `tests/conftest.py`, KHÔNG bỏ `PYTEST_CURRENT_TEST` (để Đợt 2 làm) |
| **Đợt 2** (`dev-infra`) | Sau khi 1A & 1B đã APPROVED & commit | `ui/app.py`, `ui/slide_tab.py`, `core/user_settings.py`, `tests/conftest.py`, các file `tests/test_*.py`, `pytest.ini`, `.gitignore`, `requirements-dev.txt`, `.agents/rules/project-conventions.md`, `GEMINI.md`, `memory-bank/*.md` | Không đổi lại logic nghiệp vụ của 1A/1B |
| **Đợt 3** (`planner` + `reviewer`) | Sau Đợt 2 | `app_config.json` (chỉ bump khi sẵn sàng Release, xem Mục 7), `memory-bank/activeContext.md`, `memory-bank/progress.md` | Không build `.exe`, không tạo Release |

### 2.2. Chữ ký hàm public ĐÓNG BĂNG giữa 1A và 1B

Đợt 1A **không được phá vỡ** các chữ ký sau (chỉ thêm tham số keyword-only có giá trị mặc định tương thích ngược):
- `core/ppt_merger.py`: `merge_presentations(source_paths, output_path, *, progress_callback=None, master_override=None, background_image_path=None) -> Path`
- `core/drive_library.py`:
  - `DriveLibraryClient.__init__(self, base_url: str, pin: str = "", cache_root: Path | None = None, timeout: float = 20.0, upload_timeout: float = 150.0)`
  - `DriveLibraryClient.upload_file(self, kind, local_path, *, filename=None, overwrite=False, bucket="songs") -> OnlineUploadResult`
  - `DriveLibraryClient.list_files(self, kind, *, bucket="songs") -> list[OnlineFileEntry]`
- `core/ppt_worker.py`:
  - `PowerPointWorker.run(self, fn: Callable[[Any], T], *, timeout: float | None = None) -> T`
  - `run_in_ppt_worker(fn: Callable[[Any], T], *, timeout: float | None = None) -> T`
  - `shutdown_ppt_worker() -> None`
- `core/updater.py`:
  - `load_app_config(config_path=None) -> AppConfig`
  - `check_for_updates(project_dir=None, *, timeout=8.0) -> UpdateCheckResult`
  - `update_to_latest(project_dir=None, *, timeout=30.0) -> UpdateApplyResult`
  - `_build_exe_replace_ps_command(pid: int, staged_exe: Path, target_exe: Path, *, parent_pid: int | None = None) -> str`

---

## 3. Bước 0 — Xóa PIN Khỏi Lịch Sử Git (Planner Tự Thực Hiện Đầu Tiên)

1. **Kiểm tra tiền điều kiện & sao lưu an toàn:**
   - Working tree sạch (`git status --porcelain` rỗng).
   - Xác nhận bản backup repo tồn tại: `C:\Users\Thuong\.gemini\antigravity\brain\7194a180-9d40-4e61-9666-8365df0be8e6\scratch\tool_slide_backup_before_pin_removal.bundle`.
   - Sao chép dự phòng file kế hoạch `docs/superpowers/plans/2026-12-19-review-fixes.md` ra thư mục scratch ngoài repo trước khi chạy `git-filter-repo` (phòng mất file ignored).
   - Kiểm tra `git remote -v` đang trỏ `origin = https://github.com/damthuong/chorus_tool.git`.
2. **Xóa thư mục mồ côi chứa PIN trước khi rewrite:**
   - Xóa sạch `.worktrees\feat-online-library` (`Remove-Item -Recurse -Force .worktrees\feat-online-library`), kiểm tra `Test-Path .worktrees\feat-online-library` là `False`.
3. **Rewrite lịch sử bằng `git-filter-repo`:**
   - Tạo file tạm trong thư mục scratch (ngoài repo) chứa đúng 1 dòng dạng:
     `<PIN_CŨ>==>PASTE_WRITE_PIN_HERE` (chỉ ghi chuỗi thật vào file tạm lúc thực thi, không ghi vào tài liệu/repo).
   - Chạy: `.\.venv\Scripts\git-filter-repo.exe --replace-text <replace_file> --force`
   - Xóa file tạm ngay sau khi chạy xong.
   - Kiểm tra file kế hoạch `docs/superpowers/plans/2026-12-19-review-fixes.md` vẫn còn (nếu bị xóa thì khôi phục từ bản sao dự phòng).
4. **Khôi phục remote & tag:**
   - `git remote add origin https://github.com/damthuong/chorus_tool.git`
   - Kiểm tra `git show-ref --tags`: đảm bảo `v1.3.0` trỏ tới commit `main` mới đã làm sạch PIN (nếu cần gắn lại `git tag -f v1.3.0 HEAD`), còn `v1.2.1` và `v1.2.4` giữ nguyên.
5. **Verify sạch PIN trên toàn bộ lịch sử trước khi push:**
   - `git log --all -S <PIN_CŨ> --oneline` → bắt buộc rỗng.
   - `git grep <PIN_CŨ> $(git rev-list --all)` → bắt buộc rỗng (exit code 1, không có kết quả khớp).
   - `Select-String -Path scripts\google_apps_script_library.gs -Pattern <PIN_CŨ>` → bắt buộc rỗng.
6. **Force push & đối chiếu remote:**
   - `git push --force origin main`
   - `git push --force origin refs/tags/v1.3.0`
   - Đối chiếu `git ls-remote origin` khớp SHA mới của `main` và `v1.3.0`.
7. **Thông báo bắt buộc đổi PIN:**
   - Post `@coordinator` xác nhận Bước 0 hoàn tất. Lưu ý rõ: GitHub vẫn có thể còn lưu cache commit cũ theo SHA, nên **người dùng BẮT BUỘC đổi PIN mới ngay trên `script.google.com`**.

---

## 4. Đợt 1A — Core & Security (`dev-core`, model `gemini-4-neon-medium`)

### 4.1. C1 & C2 — `scripts/google_apps_script_library.gs`
- **C1 (Đọc PIN từ Script Properties & Rate-limit sai PIN):**
  - Dòng 5–17: bỏ PIN thật, để placeholder / đọc hoàn toàn từ `PropertiesService.getScriptProperties().getProperty("WRITE_PIN")` (giữ khóa `"WRITE_PIN"` để rõ ràng và tương thích `test_apps_script_file_contains_required_endpoints`).
  - Cập nhật comment hướng dẫn đầu file theo đúng thứ tự người dùng phải làm trên `script.google.com` (tránh bị khóa ghi tạm thời do sai thứ tự):
    1. Vào **Project Settings → Script Properties**, thêm khóa `WRITE_PIN` với mã PIN mới.
    2. Dán mã script mới này vào trình soạn thảo và bấm Lưu.
    3. Chọn **Deploy → Manage deployments → Edit → New version → Deploy**.
  - Thêm helper `_getConfiguredWritePin()` đọc `PropertiesService.getScriptProperties().getProperty("WRITE_PIN")`. Nếu rỗng hoặc bằng `"PASTE_WRITE_PIN_HERE"` thì từ chối với `code: "invalid_pin"`.
  - Thêm rate-limit bằng `CacheService.getScriptCache()` trong `doPost` (dòng 226–233):
    - Key `"pin_fail_count"` (TTL 900s = 15 phút), ngưỡng tối đa `5` lần sai liên tiếp.
    - Nếu số lần sai ≥ 5 → trả ngay `{ ok: false, code: "rate_limited", error: "Nhập sai mã PIN quá nhiều lần. Vui lòng thử lại sau 15 phút." }`.
    - Nếu PIN sai → tăng bộ đếm trong cache (TTL 900s) và trả `code: "invalid_pin"`.
    - Nếu PIN đúng → `cache.remove("pin_fail_count")`.
    - *Ghi chú thiết kế (nêu trong comment):* `CacheService.getScriptCache()` dùng bộ đếm chung cho toàn Web App, nên nếu bị spam sai PIN liên tiếp 5 lần sẽ tạm khóa ghi 15 phút cho mọi người (chấp nhận được ở quy mô hiện tại vì Apps Script Web App không lấy được IP client).
- **C2 (Giới hạn `download` & `thumbnail` chỉ trong 4 thư mục Kho Online):**
  - Thêm helper `_getAllowedBucketFolderIds()` trả về object map chứa ID của 4 thư mục `Word/Songs`, `Word/List`, `Powerpoint/Songs`, `Powerpoint/List`, **có cache trong `CacheService.getScriptCache()`** (key `"allowed_bucket_folder_ids"`, TTL 300s) để tránh gọi `_getBucketFolder` ×4 ở mỗi request thumbnail.
  - Thêm helper `_isFileInAllowedFolders(file)` duyệt `file.getParents()`, trả `true` khi có ít nhất 1 parent nằm trong 4 ID hợp lệ.
  - Dòng 169–185 (`download`): sau kiểm tra `!file.isTrashed()`, bắt buộc kiểm tra `_isFileInAllowedFolders(file)`. Nếu `false` → trả `{ ok: false, code: "forbidden", error: "Không có quyền truy cập file ngoài Kho Online." }`.
  - Dòng 187–205 (`thumbnail`): kiểm tra tương tự, nếu `false` → trả `{ ok: false, code: "forbidden", error: "no_thumbnail" }`.

### 4.2. Ghép PPT ghi file tạm rồi `os.replace` — `core/ppt_merger.py`
- Dòng 325–341 & 412–423:
  - **Kiểm tra sớm file đích đang mở:** nếu `out.exists()` (và không phải `same_as_source` hoặc kể cả khi là file đích cũ), thử mở `with out.open("r+b"): pass` ngay trước khi ghép để giữ trải nghiệm báo lỗi tức thì khi file đang mở trong PowerPoint.
  - **Luôn dùng file tạm duy nhất** cùng thư mục đích (không chỉ khi `same_as_source`):
    `out.parent.mkdir(parents=True, exist_ok=True)`
    `working_out = out.with_name(f".__tmp_merge_{out.stem}_{uuid.uuid4().hex[:8]}.pptx")`.
  - Truyền timeout động theo số file khi gọi COM: `com_timeout = max(120.0, 60.0 + 45.0 * len(files))`, gọi `run_in_ppt_worker(_merge_job, timeout=com_timeout)`.
  - Khi ghép xong thành công, thực hiện `os.replace(str(working_out), str(out))`.
  - Trong `except Exception:` (khi dọn `working_out`): bọc `working_out.unlink(missing_ok=True)` trong `try...except OSError:` để nếu PowerPoint còn giữ khóa file tạm (vd sau timeout), `PermissionError` lúc dọn sẽ không che mất lỗi gốc.

### 4.3. Timeout upload riêng 120–180s — `core/drive_library.py`
- Dòng 163–231 & 602–656:
  - Thêm hằng `DEFAULT_UPLOAD_TIMEOUT = 150.0`.
  - `DriveLibraryClient.__init__` thêm tham số `upload_timeout: float = DEFAULT_UPLOAD_TIMEOUT` (lưu `self.upload_timeout = float(upload_timeout)`).
  - `_open_url(self, req, *, timeout: float | None = None)` và `_post_json(self, url, payload, *, timeout: float | None = None)` dùng `timeout` truyền vào (mặc định `self.timeout`).
  - `upload_file` (dòng 603) gọi `self._post_json(self.base_url, payload, timeout=self.upload_timeout)`.
  - Xử lý thêm `code == "rate_limited"` từ Apps Script → trả `OnlineUploadResult(ok=False, status="rate_limited", message=...)`.

### 4.4. Timeout COM & thu hẹp điều kiện retry RPC — `core/ppt_worker.py`
- Dòng 25–87 & 135–138:
  - `PowerPointWorker.run(self, fn, *, timeout: float | None = None)` và `run_in_ppt_worker(fn, *, timeout: float | None = None)`: **mặc định `None`** để giữ nguyên hành vi cho các caller không truyền timeout (tránh hồi quy ở `slide_builder`/`ppt_preview` hay ghép danh sách dài).
  - Truyền `task_queue` riêng làm đối số cho từng worker thread (`_run_loop(self, task_queue: queue.Queue[...])`) thay vì đọc `self._queue` mỗi vòng — đảm bảo nếu một thread cũ bị treo và được thay thế bằng thread + queue mới, thread cũ khi thoát treo sẽ không quay lại tranh job của queue mới.
  - Gọi `fut.result(timeout=timeout)` khi `timeout is not None` (hoặc `fut.result()` khi `None`).
  - Khi bắt `concurrent.futures.TimeoutError`: gọi `fut.cancel()`, trong `with self._lock:` tách bỏ thread & queue cũ (`self._thread = None; self._queue = queue.Queue()`), rồi ném `TimeoutError(f"PowerPoint không phản hồi sau {int(timeout)} giây. Vui lòng kiểm tra và đóng hộp thoại đang chờ (hoặc đóng tiến trình PowerPoint) rồi thử lại.")`.
- Dòng 116–119 (`_is_rpc_disconnect`):
  - Thu hẹp điều kiện: chỉ trả `True` khi `exc` mang mã HRESULT COM disconnect/server unavailable chuẩn (`0x80010108` / `-2147417848`, `0x800706BA` / `-2147023174`, `0x800706BE` / `-2147023170` trong `exc.args` hoặc chuỗi hex tương ứng) hoặc thông báo cụ thể `"the rpc server is unavailable"` / `"object invoked has disconnected"`. Không match `"rpc"` hay `"disconnected"` chung chung.

### 4.5. Hardening Updater — `core/updater.py`
- Dòng 174–206 & 309 (`_build_exe_replace_ps_command`, `_spawn_exe_replacer`, `_apply_frozen_exe_update`):
  - Thêm tham số keyword-only `parent_pid: int | None = None`.
  - Trong script PowerShell: **KHÔNG dùng tên biến `$pid`** (biến tự động read-only của PowerShell); dùng `$appPid` và `$bootPid`.
  - Thứ tự trong script PowerShell: gán `$src`, `$dst` trước; sau đó `Wait-Process -Id $appPid -ErrorAction SilentlyContinue`; nếu có `parent_pid` hợp lệ (`parent_pid > 0` và `parent_pid != pid`), kiểm tra `$p = Get-Process -Id $bootPid -ErrorAction SilentlyContinue; if ($p -and $p.Path -eq $dst) { Wait-Process -Id $bootPid -ErrorAction SilentlyContinue }`. Tăng retry `Move-Item` lên `40` lần × `300ms`.
  - Ở `_apply_frozen_exe_update`: truyền `parent_pid=os.getppid() if getattr(sys, "frozen", False) else None`.
- Dọn `.exe.new` cũ:
  - Thêm hàm `cleanup_stale_staged_exe(current_exe: Path | None = None) -> bool` xóa `<target_exe>.new` nếu tồn tại (bọc `try...except OSError`).
  - Gọi `cleanup_stale_staged_exe()` ở đầu `_apply_frozen_exe_update()` và ở đầu `check_for_updates()` khi `getattr(sys, "frozen", False)`.
- Chặn Zip Slip (`..`) khi giải nén ZIP (dòng 468–471):
  - Thêm helper `_safe_extract_zip(zf: zipfile.ZipFile, extract_dir: Path) -> None`: với mỗi `member` trong `zf.infolist()`, từ chối nếu là đường dẫn tuyệt đối, có `".."` trong `Path(member.filename).parts`, hoặc `(extract_dir / member.filename).resolve()` không nằm trong `extract_dir.resolve()` (`is_relative_to`), ném `ValueError`. Thay `zf.extractall(extract_dir)` bằng `_safe_extract_zip(zf, extract_dir)`.

### 4.6. Kiểm thử Đợt 1A (chạy thật, không mock cho pass)
- `tests/fake_apps_script_server.py`: bổ sung tùy chọn `upload_delay` / `ping_delay` và giả lập response `rate_limited` / `forbidden` trên HTTP server local thật (không phá vỡ các test hiện có của 1B).
- `tests/test_online_settings.py`: kiểm tra `google_apps_script_library.gs` có `PropertiesService.getScriptProperties()`, `CacheService`, `getParents()`, `rate_limited`, `forbidden`, cache `allowed_bucket_folder_ids`, và KHÔNG chứa PIN hardcode.
- `tests/test_ppt_merger.py`:
  - Test ghép lỗi giữa chừng dùng **file nguồn `.pptx` hỏng thật qua COM thật**: xác nhận file đích đã tồn tại trước đó vẫn còn nguyên nội dung cũ và không để lại file `.__tmp_merge_*`.
  - Test file đích đang bị khóa mở sẵn báo lỗi ngay trước khi chạy ghép.
- `tests/test_drive_library.py`: test với `FakeAppsScriptServer` HTTP local thật có delay để chứng minh `upload_file` dùng `upload_timeout` riêng biệt so với `timeout` của `ping`/`list`, và xử lý `rate_limited`.
- `tests/test_ppt_worker.py` (tạo mới): test `PowerPointWorker` với COM thật: chạy 1 job warm-up trước để PowerPoint sẵn sàng, sau đó chạy job treo vượt `timeout=0.3` xác nhận ném `TimeoutError`, rồi chạy job tiếp theo xác nhận chạy thành công và không bị thread cũ tranh queue; test `_is_rpc_disconnect` nhận đúng HRESULT disconnect và bỏ qua lỗi thường có chữ `"rpc"`.
- `tests/test_updater.py`: test `_build_exe_replace_ps_command` dùng `$appPid`/`$bootPid`, đặt check parent sau `$dst`; test `cleanup_stale_staged_exe` xóa `.exe.new` cũ; test giải nén file `.zip` thật chứa `../evil.txt` bị chặn bởi `ValueError`.
- **Lệnh chạy verify 1A:**
  `.\.venv\Scripts\pytest.exe -v tests/test_online_settings.py tests/test_ppt_merger.py tests/test_drive_library.py tests/test_ppt_worker.py tests/test_updater.py`

---

## 5. Đợt 1B — UI & UX (`dev-ui`, model `gemini-4-neon-medium`)

### 5.1. C3 — Đổi theme không reset thư mục & không rescan template (`ui/app.py:716-724, 821-842`)
- Trong `_apply_user_settings`: lưu `old_settings = self._user_settings`, tính `old_dirs = self._resolve_tab_dirs(old_settings)` và `new_dirs = self._resolve_tab_dirs(new_settings)`.
- Chỉ gọi setter thư mục cho từng tab khi key tương ứng thực sự thay đổi (`word_list`, `word_songs`, `song_slide`, `slide_template`, `ppt_list`).
- Chỉ gọi `_sync_online_config_to_tabs()` khi `online_library_url` hoặc `online_library_pin` thay đổi.
- Nhờ đó, `_on_theme_selected` chỉ đổi màu tại chỗ (`_apply_theme_in_place`), giữ nguyên thư mục đã chọn bằng "Đổi thư mục" ở cả 3 tab và không rescan template Tab 2.

### 5.2. Kiểm tra cập nhật ở `ToolSlideApp` thread-safe (`ui/app.py:474-508, 858-1007`)
- Bổ sung `self._ui_queue: queue.SimpleQueue[Callable[[], None]] = queue.SimpleQueue()`, `self._closed = False`, `self._poll_after_id = self.after(25, self._drain_ui_queue)` trong `ToolSlideApp.__init__` (giống `SettingsDialog`).
- Thay `_safe_after` thành enqueue vào `self._ui_queue` (tuyệt đối không gọi `winfo_exists()` hay Tk API từ worker thread).
- Hủy `_poll_after_id` và đặt `self._closed = True` trong **cả `_close_app` và `destroy`**.
- Trong `_start_update_check._worker()` và `_prompt_and_apply_update._worker()`: bọc `try...except Exception as exc:` để luôn đẩy kết quả lỗi về main thread, đảm bảo `_checking_update` / `_applying_update` luôn reset về `False` và badge không bao giờ kẹt ở `"Đang kiểm tra..."`.

### 5.3. C4 & Cảnh báo 1 bài ở Tab 1 (`core/word_exporter.py` + `ui/chord_tab.py:1558-1676`)
- **Tách hàm thuần dùng chung (`core/word_exporter.py:418-437`):**
  - Thêm hàm public `plan_individual_docx_stems(songs: Iterable[SongInput]) -> list[str]` thực hiện đúng logic sinh tên stem (kể cả xử lý `custom_filename` và chống trùng `(2)`, `(3)`).
  - Cho `export_songs_individually` gọi lại `plan_individual_docx_stems(song_list)` để bảo đảm 1 nguồn chân lý duy nhất.
- **Cảnh báo 1 bài chọn `Yes` (`ui/chord_tab.py:1574-1588`):**
  - Trước khi chuyển sang `EXPORT_MODE_INDIVIDUAL`, đọc tên đang nhập ở `self.entry_word_name.get().strip()`.
  - Kiểm tra hợp lệ bằng `_INVALID_FILENAME_RE` (nếu có ký tự cấm → cảnh báo và `return`).
  - **Không** gán `custom_filename` vào `self.songs[...]` (tránh dính vĩnh viễn vào bài hát); chỉ giữ biến cục bộ `override_single_name` để truyền vào `SongInput(..., custom_filename=...)` cho lần xuất này, và **không ghi đè** nếu bài đã có `s.custom_filename` sẵn.
  - Cập nhật UI: `self.seg_export_mode.set(EXPORT_MODE_INDIVIDUAL)` và gọi `self._on_export_mode_changed(EXPORT_MODE_INDIVIDUAL)` để đồng bộ segment và cập nhật nhãn thư mục sang `Word/Songs`.
- **C4 (Hỏi trước khi ghi đè file trùng trong `Word/Songs` ở chế độ `Từng bài riêng` + Local/Cả hai):**
  - Chạy **sau khi** đã chốt `export_mode`, tên file và tạo `song_inputs`.
  - Khi `export_mode == EXPORT_MODE_INDIVIDUAL` và `save_local` là `True`: gọi `plan_individual_docx_stems(song_inputs)` → kiểm tra các file `f"{stem}.docx"` đã tồn tại trong `target_dir`.
  - Nếu có file trùng → hiển thị 1 hộp thoại `messagebox.askyesno("File đã tồn tại", ...)` liệt kê tối đa 5 tên file (kèm `... và N file khác`). Nếu chọn `No` → `return` ngay, không ghi đè file nào.

### 5.4. `OnlineLibraryDialog` & `upload_files_with_confirmation` (`ui/online_library_dialog.py`)
- **Kiểm tra trùng tên từ danh sách trước khi upload (dòng 343–440):**
  - Trước vòng lặp upload, gọi `client.list_files(kind, bucket=bucket)` (bọc `try...except` để fallback an toàn nếu list lỗi), xây dựng tập tên chuẩn hóa `unicodedata.normalize("NFC", name.strip()).casefold()`.
  - Với mỗi file: nếu tên đã có trên Kho Online:
    - Nếu `skip_all`: bỏ qua ngay (`skipped_count += 1; continue`), không gọi `upload_file`.
    - Nếu chưa `overwrite_all`: gọi `prompt(target_filename, remaining)` trước khi gửi file; nếu `"skip"` / `"skip_all"` / `"cancel"` thì không gửi file nào; nếu `"overwrite"` / `"overwrite_all"` thì gửi 1 lần duy nhất với `overwrite=True`.
  - Vẫn giữ nhánh xử lý `res.status == "exists"` để an toàn khi có race condition.
- **Debounce tìm kiếm 200ms (dòng 468, 869–872, `destroy`):**
  - Thêm `self._search_after_id: str | None = None`.
  - `_on_search_key_release`: hủy timer cũ (nếu có) và đặt `self._search_after_id = self.after(200, self._run_debounced_filter)`.
  - Hủy `_search_after_id` trong `destroy()`.

### 5.5. Tab 2 & Tab 3 — `total=`, guard `_is_busy`, tôn trọng thư mục tự chọn, tách `try/except` upload
- **Tab 2 (`ui/slide_tab.py:2388-2458`):**
  - Dòng 2447: truyền `total=len(saved_paths)` vào `format_online_upload_status(...)`.
  - Dòng 2389–2414: bọc riêng khối `upload_files_with_confirmation(...)` trong `try...except Exception as upload_exc:` → nếu lỗi thì gán `upload_result = (0, 0, [f"Lỗi tải lên Kho Online: {upload_exc}"])` và vẫn gọi `_on_export_success`.
- **Tab 3 (`ui/ppt_tab.py:1328-1361, 1885-2040`):**
  - Đầu `_start_merge`: thêm guard `if self._is_busy: return`.
  - Thêm cờ `self._user_chose_output_dir: bool = False` (đặt `True` trong `_choose_output_dir`, đặt `False` trong `set_default_output_dir`).
  - Dòng 1935: khi `target_bucket == "songs"`: nếu `self._user_chose_output_dir` và `self.output_dir is not None` thì dùng `self.output_dir`; ngược lại mới dùng `self.song_output_dir`.
  - Dòng 2015–2038: bọc riêng khối `upload_files_with_confirmation(...)` trong `try...except Exception as upload_exc:` tương tự Tab 2.

### 5.6. Nhãn `"Lưu tại: Kho Online (Songs/List)"` & thống nhất `"Kho Online"`
- **Nhãn `Lưu tại:` khi chọn `Online` thuần:**
  - `ui/chord_tab.py` (`_on_save_target_changed` + `_update_folder_label`): khi `SAVE_TARGET_ONLINE`, hiện `"Lưu tại: Kho Online (Songs)"` (nếu `EXPORT_MODE_INDIVIDUAL`) hoặc `"Lưu tại: Kho Online (List)"` (nếu `EXPORT_MODE_MERGED`).
  - `ui/slide_tab.py` (`_on_save_target_changed` + `_update_folder_label`): khi `SAVE_TARGET_ONLINE`, hiện `"Lưu tại: Kho Online (Songs)"`.
  - `ui/ppt_tab.py` (`_on_save_target_changed` + `_update_folder_label`): khi `SAVE_TARGET_ONLINE`, hiện `"Lưu tại: Kho Online (List)"`.
- **Thống nhất gọi `"Kho Online"` trong `ui/`:**
  - Thay `"Thư viện Online"` / `"thư viện Online"` / `"trên thư viện"` bằng `"Kho Online"` / `"trên Kho Online"` tại `ui/app.py:400,410` và `ui/online_library_dialog.py:167,193,200,340,478,885,1155`.

### 5.7. Kiểm thử Đợt 1B (thao tác widget/app thật, đặt `NotificationTimeoutSeconds=60`)
- `tests/test_word_import_export_single.py`: thêm test unit cho `plan_individual_docx_stems`.
- `tests/test_ui_smoke.py`: test C3 (truyền `initial_settings=UserSettings(worship_root_dir=str(tmp_path))` vì Worship root chưa được cô lập tới Đợt 2): đổi theme không làm mất thư mục đã chọn bằng "Đổi thư mục" ở cả 3 tab và không rescan template; test `_start_update_check` khi gặp exception không làm kẹt `_checking_update` / badge.
- `tests/test_tab1_word_online_e2e.py`: test C4 (xuất `Từng bài riêng` + Local gặp file trùng trong `Word/Songs` hỏi xác nhận và hủy khi chọn No); test cảnh báo 1 bài chọn `Yes` cập nhật `seg_export_mode`, giữ tên đã gõ mà không ghi đè vĩnh viễn `self.songs[0].custom_filename`, chặn ký tự cấm và vẫn kích hoạt hỏi trùng C4 nếu file trùng tồn tại; test nhãn `Lưu tại: Kho Online (Songs/List)`.
- `tests/test_online_library_ui.py`: test `upload_files_with_confirmation` kiểm tra trước từ danh sách (khi `skip_all`, server thật chỉ nhận 0 request POST upload cho các file trùng còn lại); test debounce tìm kiếm 200ms trong `OnlineLibraryDialog`.
- `tests/test_tabs23_online_e2e.py`: test Tab 2 truyền `total=` hiển thị đúng `2/5` khi hủy giữa chừng; test Tab 3 `_is_busy` chặn double-click và tôn trọng thư mục người dùng tự chọn khi chọn `Yes` lưu Songs; test tách lỗi upload ở Tab 2/3 vẫn giữ kết quả Local; test nhãn `Lưu tại: Kho Online (Songs)` (Tab 2) và `(List)` (Tab 3).
- **Lệnh chạy verify 1B (`NotificationTimeoutSeconds=60`):**
  `.\.venv\Scripts\pytest.exe -v tests/test_word_import_export_single.py tests/test_ui_smoke.py tests/test_online_library_ui.py tests/test_tab1_word_online_e2e.py tests/test_tabs23_online_e2e.py`

---

## 6. Đợt 2 — Tests & Repo (`dev-infra`, model `gemini-4-neon-medium`, chạy SAU 1A & 1B)

1. **Bỏ toàn bộ nhánh `PYTEST_CURRENT_TEST` trong production code:**
   - `ui/app.py`: mở rộng `ToolSlideApp.__init__` với tham số keyword-only mặc định giữ nguyên hành vi production:
     `auto_update: bool = True`, `persist_settings: bool = True`, `lazy_tabs: bool = True`, `apply_os_chrome: bool = True`, `auto_render_templates: bool = True`.
     - Khi `initial_settings is None`: dùng `load_user_settings() if persist_settings else UserSettings()` (thay luôn nhánh `PYTEST_CURRENT_TEST` ở `ui/app.py:462`).
     - Bỏ mọi kiểm tra `os.environ.get("PYTEST_CURRENT_TEST")` ở dòng 462, 467–507, 723, 727.
   - `ui/slide_tab.py`: thêm tham số `auto_render_templates: bool = True` cho `SongSlideTab.__init__`, bỏ `os.environ.get("PYTEST_CURRENT_TEST")` ở dòng 1195, 1205, 2031.
   - Verify: `Select-String -Path ui\*.py,core\*.py -Pattern "PYTEST_CURRENT_TEST"` trả về rỗng.
   - Thêm helper `make_test_app(...)` / fixture trong `tests/conftest.py` với cờ test rõ ràng (`auto_update=False, persist_settings=False, lazy_tabs=False, apply_os_chrome=False, auto_render_templates=False`) và cập nhật toàn bộ ~36 chỗ gọi `ToolSlideApp(...)` trong `tests/test_ui_smoke.py`, `tests/test_online_library_ui.py`, `tests/test_tab1_word_online_e2e.py`, `tests/test_tabs23_online_e2e.py`.
2. **Cô lập Worship root trong `tests/conftest.py`:**
   - `core/user_settings.py`: trong `resolve_worship_root()`, nếu `raw_path` rỗng thì kiểm tra `os.environ.get("TOOL_SLIDE_WORSHIP_ROOT")` trước khi rơi về `DEFAULT_WORSHIP_ROOT`.
   - `tests/conftest.py`: trong `_isolate_user_appdata`, set `monkeypatch.setenv("TOOL_SLIDE_WORSHIP_ROOT", str(tmp_path / "_test_worship"))`.
   - `tests/test_online_settings.py:146`: thêm `monkeypatch.delenv("TOOL_SLIDE_WORSHIP_ROOT", raising=False)` trong test kiểm tra fallback ổ `D:/` không tồn tại.
3. **Gom `_pump` dùng chung vào `tests/conftest.py`:**
   - Tạo helper `pump_until(root, predicate, timeout=5.0)` và xóa 3 bản sao `_pump` ở `test_online_library_ui.py`, `test_tab1_word_online_e2e.py`, `test_tabs23_online_e2e.py`.
4. **Thêm marker `com` & tự skip khi máy không có Office:**
   - Tạo `pytest.ini` ở root dự án với `testpaths = tests` và đăng ký marker `com`.
   - Thêm hook `pytest_runtest_setup(item)` trong `tests/conftest.py` kiểm tra `pywin32` + Registry ProgID `PowerPoint.Application` / `Word.Application`; nếu thiếu thì `pytest.skip(...)`.
   - Gắn `@pytest.mark.com` cho các test dùng Word/PowerPoint COM thật trong `test_word_exporter.py`, `test_ppt_merger.py`, `test_ppt_master_and_preview.py`, `test_slide_builder.py`, `test_ppt_worker.py`, `test_ui_smoke.py`.
5. **Sửa lỗi `Windows fatal exception 0x800706be` ở `tests/test_word_exporter.py:226`:**
   - Bọc bằng `pythoncom.CoInitialize()` / `CoUninitialize()`, giải phóng `doc = None`, `gc.collect()` trước `word.Quit(0)`, `word = None`, `gc.collect()` trong `finally`.
6. **Cập nhật file cấu hình, quét secret `docs/` & tài liệu dự án:**
   - Tạo `requirements-dev.txt` (`-r requirements.txt` + `pyinstaller>=6.0.0`).
   - **Trước khi bỏ `docs/` khỏi `.gitignore`:** quét toàn bộ thư mục `docs/` tìm chuỗi PIN cũ, token, mật khẩu hoặc link `/exec` nhạy cảm; đảm bảo 0 kết quả khớp trước khi gỡ dòng `docs/` (dòng 18) trong `.gitignore`.
   - Sửa mâu thuẫn quy tắc commit giữa `.agents/rules/project-conventions.md` (mục 6 bước 4) và `GEMINI.md`: ghi rõ trong `project-conventions.md` rằng bước commit/tag/push/Release chỉ thực hiện khi người dùng yêu cầu rõ ràng theo `GEMINI.md`.
   - Cập nhật `memory-bank/activeContext.md`, `memory-bank/progress.md`, `memory-bank/techContext.md` phản ánh đúng thực trạng (số lượng test thật, `v1.3.0` + đợt sửa review fixes, `pytest.ini`, `requirements-dev.txt`, bỏ câu "chờ phản hồi v1.2.4").
7. **Lệnh chạy verify Đợt 2 (`NotificationTimeoutSeconds=60`):**
   `.\.venv\Scripts\pytest.exe -v tests/test_word_exporter.py tests/test_online_settings.py tests/test_ui_smoke.py tests/test_online_library_ui.py tests/test_tab1_word_online_e2e.py tests/test_tabs23_online_e2e.py`

---

## 7. Đợt 3 — Tổng Review, Full Pytest & Chuẩn Bị Version `1.3.1`

1. Post `@reviewer` thực hiện tổng review toàn bộ diff từ sau Bước 0 đến hết Đợt 2.
2. Chạy FULL test suite: `.\.venv\Scripts\pytest.exe -v` (đặt `NotificationTimeoutSeconds=60`), xác nhận 100% pass, không có `Windows fatal exception 0x800706be`.
3. **Lưu ý quan trọng về bump `app_version` lên `1.3.1`:**
   - Do updater đọc version từ `main/app_config.json` nhưng tải `.exe` từ `releases/latest`, nếu push `"app_version": "1.3.1"` lên `origin/main` **trước khi đăng GitHub Release `v1.3.1`**, mọi máy đang chạy bản cũ sẽ bị nhắc cập nhật lặp mãi (tải lại bản cũ).
   - Vì vậy: chỉ bump `"app_version": "1.3.1"` trong `app_config.json` (và cập nhật `memory-bank`) ở bước cục bộ hoặc chờ `@coordinator` xác nhận có push cùng lúc với quy trình build `.exe` + đăng Release hay không. **KHÔNG tự push bump `app_version` lên `origin/main` khi chưa có Release**, và **KHÔNG** build `.exe` / đăng Release khi chưa có lệnh từ coordinator.

---

## 8. Quy Trình Điều Phối & Commit (Giai Đoạn 2 — Sau Khi Người Dùng Duyệt)

> **Quy tắc commit/push:** Tuân thủ `GEMINI.md` — mọi thao tác `git commit` và `git push` (kể cả force push Bước 0) chỉ được thực hiện sau khi `@coordinator` xác nhận người dùng đã duyệt kế hoạch và cho phép commit/push.

1. `planner` thực hiện **Bước 0** → xóa `.worktrees/feat-online-library` → rewrite lịch sử → verify sạch PIN (`git log --all -S`, `git grep`) → force push & đối chiếu `git ls-remote origin` → báo `@coordinator` nhắc người dùng **bắt buộc đổi PIN mới trên `script.google.com`**.
2. `planner` spawn song song `dev-core` (1A) và `dev-ui` (1B) với `model: gemini-4-neon-medium`, mỗi agent chỉ sửa đúng file sở hữu.
3. Khi 1A xong → `@reviewer` review diff 1A → APPROVED → `planner` commit & push 1A (1 commit riêng) → kill `dev-core`.
4. Khi 1B xong → `@reviewer` review diff 1B → APPROVED → `planner` commit & push 1B (1 commit riêng) → kill `dev-ui`.
5. Sau khi cả 1A và 1B đã commit → `planner` spawn `dev-infra` (Đợt 2) → xong → `@reviewer` review diff Đợt 2 → APPROVED → `planner` commit & push Đợt 2 → kill `dev-infra`.
6. Thực hiện **Đợt 3** (tổng review + full pytest + báo `@coordinator` về tình trạng sẵn sàng bump `1.3.1` / Release).
