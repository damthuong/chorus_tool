# Online/Local Library (Word & PowerPoint) & Word Single-Song Export Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add multi-`.docx` import and single-song Word export to Tab 1, plus a two-way Local/Online (Google Drive + Google Apps Script) library with search, preview, smart caching, and overwrite confirmation across all 3 tabs of `ToolSlide`.

**Architecture:** A pure-Python `core/drive_library.py` client communicates over HTTPS (`urllib` + `certifi` SSL from `core/updater.py`) with a zero-dependency Google Apps Script Web App (`docs/google_apps_script_library.gs`) backed by one Drive root folder containing flat `word/` and `powerpoint/` subfolders. A shared `ui/online_library_dialog.py` provides diacritic-insensitive search, preview, multi-select download, and overwrite confirmation reused cleanly by `ui/chord_tab.py`, `ui/slide_tab.py`, and `ui/ppt_tab.py`, while `core/word_exporter.py` adds `.docx` multi-song import and individual-song export.

**Tech Stack:** Python 3.10+, `customtkinter`, `python-docx`, `Pillow`, `urllib.request` + `certifi` (`_create_ssl_context`), `concurrent.futures.ThreadPoolExecutor`, `pytest`, `http.server.ThreadingHTTPServer` (for real-app end-to-end tests).

**Spec:** `docs/superpowers/specs/2026-12-18-online-library-and-word-export-design.md`

## Global Constraints

- Preserve 100% of existing features across Tab 1 (`Lời Nhạc (Word)`), Tab 2 (`Tạo Slide`), and Tab 3 (`Ghép Slide`); default behaviors (`Ghép 1 file`, `Local`) remain unchanged when Online is not configured or not selected.
- Do not add heavy external packages (no Google API SDK); keep PyInstaller `.exe` compatibility using `urllib` + `_create_ssl_context()`.
- Keep all 3 themes (`Daylight`, `Stage Dark`, `Midnight Studio`), Equal Edges layout, and `52px` top bar height across all 3 tabs.
- Never silently overwrite an existing file on Google Drive: always prompt for user confirmation before overwriting.
- Never block the Tk `mainloop` with network calls: run network requests in background threads and marshal UI updates safely (`_safe_after` / `winfo_exists()`).
- Testing rule: run only tests directly related to the new features during development (full `pytest` runs only when building `.exe`); all UI tests must launch the real `ToolSlideApp` / real widgets and interact directly with them (no fake mocks that default to pass).

## Review Focus

- **Private Drive folder thumbnail fallback (HTTP 403/HTML redirect):** When `thumbnail_url` returns non-image content or 403, `DriveLibraryClient.get_thumbnail_path()` must fall back to `GET ?action=thumbnail&id=<FILE_ID>` and still render a valid image (tested in Task 3).
- **Unicode NFC/NFD Vietnamese filename duplicate detection & overwrite:** Uploading a filename with NFD accents when Drive holds the NFC equivalent (or different case) must trigger the `"exists"` overwrite confirmation rather than creating a duplicate (tested in Task 3 & Task 4).
- **Empty/malformed `.docx` or multi-song `.docx` round-trip in Tab 1:** Importing a ToolSlide-exported multi-song `.docx` (`WD_SECTION.NEW_PAGE`) must split into separate songs while preserving 2-column `CONTINUOUS` sections inside each song, and importing a plain `.docx` without a styled title must fall back to the filename stem without crashing (tested in Task 1).
- **Online-only save when PIN is wrong or URL is unconfigured:** Selecting `Online` or `Cả hai` without a configured URL or with an invalid PIN must show a clear Vietnamese error message, never crash, and never leave stray files in the user's Local output folder when `Online`-only is chosen (tested in Task 6 & Task 7).
- **Cache invalidation after overwrite (`file_id` changes):** When a file is overwritten on Drive via `DriveApp` (`setTrashed(true)` + `createFile`), its `file_id` changes; `DriveLibraryClient` must evict the stale cached file for the same `(kind, normalized_name)` and download the new version cleanly (tested in Task 3).

---

## File Structure

- **Create:** `docs/google_apps_script_library.gs` — Deployable Google Apps Script backend (`ROOT_FOLDER_ID` → flat `word`/`powerpoint`, `ping`, `list`, `download`, `thumbnail`, `upload` with PIN + overwrite) + 5-step Vietnamese setup guide.
- **Create:** `core/drive_library.py` — Pure-Python Drive library HTTP client, Vietnamese diacritic-insensitive search, local AppData cache with `modified_time` validation, parallel downloader, thumbnail fetcher, and upload helper.
- **Create:** `ui/online_library_dialog.py` — Reusable `OnlineLibraryDialog` (search, multi-select, PPT thumbnail + Word text preview, 3-theme), `OverwriteConfirmDialog` / `confirm_online_overwrite`, and `upload_files_with_confirmation`.
- **Modify:** `core/word_exporter.py` — Add `import_songs_from_docx()` and `export_songs_individually()`.
- **Modify:** `core/user_settings.py` — Add `online_library_url` and `online_library_pin` fields (backward-compatible).
- **Modify:** `ui/app.py` — Extend `SettingsDialog` with Section 5 (Kho Online URL, PIN, Test Connection) and propagate settings to all 3 tabs.
- **Modify:** `ui/chord_tab.py` — Add `Mở .docx` + `Kho Online` import buttons, `Ghép 1 file` / `Từng bài riêng` export mode, and `Local` / `Online` / `Cả hai` save destination.
- **Modify:** `ui/slide_tab.py` — Add `Local` / `Online` / `Cả hai` save destination on export.
- **Modify:** `ui/ppt_tab.py` — Add `Kho Online` button to top bar and `Local` / `Online` / `Cả hai` save destination on merge.
- **Create (Tests):**
  - `tests/fake_apps_script_server.py` — Shared local `ThreadingHTTPServer` test fixture implementing the exact Apps Script HTTP contract for real end-to-end tests.
  - `tests/test_word_import_export_single.py` — Task 1 tests.
  - `tests/test_online_settings.py` — Task 2 tests.
  - `tests/test_drive_library.py` — Task 3 tests.
  - `tests/test_online_library_ui.py` — Task 4 & Task 5 real UI tests.
  - `tests/test_tab1_word_online_e2e.py` — Task 6 real `ToolSlideApp` Tab 1 tests.
  - `tests/test_tabs23_online_e2e.py` — Task 7 real `ToolSlideApp` Tab 2 & Tab 3 tests + 3-theme audit.

---

### Task 1: Word Multi-Song `.docx` Importer & Individual Song Exporter

**Files:**
- Modify: `core/word_exporter.py`
- Test: `tests/test_word_import_export_single.py`

**Interfaces:**
- Consumes: `core.slide_builder.format_song_filename(title: str, fallback: str = "Bai_Hat_Moi") -> str`, `core.word_exporter.SongInput`, `core.word_exporter.export_songs_to_docx`
- Produces:
  - `core.word_exporter.import_songs_from_docx(docx_path: str | Path) -> list[SongInput]`
  - `core.word_exporter.export_songs_individually(songs: Iterable[SongInput], output_dir: str | Path, *, font_name: str = "Times New Roman", line_spacing: float = 1.15) -> list[Path]`

- [ ] **Step 1: Write failing tests in `tests/test_word_import_export_single.py`**

```python
from pathlib import Path
from docx import Document
from core.word_exporter import (
    SongInput,
    export_songs_individually,
    export_songs_to_docx,
    import_songs_from_docx,
)

def test_export_songs_individually_uses_title_case_and_deduplicates(tmp_path: Path):
    songs = [
        SongInput(title="ngợi khen cha", raw_text="Verse 1\nNgợi khen danh Chúa"),
        SongInput(title="NGỢI KHEN CHA", raw_text="Verse 1\nLời khác"),
        SongInput(title="", raw_text="Bài không tiêu đề"),
    ]
    paths = export_songs_individually(songs, tmp_path)
    assert [p.name for p in paths] == [
        "Ngợi Khen Cha.docx",
        "Ngợi Khen Cha (2).docx",
        "Bai_3.docx",
    ]
    assert all(p.is_file() for p in paths)

def test_import_songs_from_docx_roundtrips_single_and_multi_song_with_columns(tmp_path: Path):
    merged = tmp_path / "merged.docx"
    export_songs_to_docx(
        [
            SongInput(title="Aba Cha Yêu Ơi", raw_text="[Chorus]\nAba Cha yêu ơi\nCon dâng lên Ngài", columns=2),
            SongInput(title="Bởi Ân Điển", raw_text="Verse 1\nBởi ân điển Chúa", columns=1),
        ],
        merged,
    )
    imported = import_songs_from_docx(merged)
    assert len(imported) == 2
    assert imported[0].title == "Aba Cha Yêu Ơi"
    assert imported[0].columns == 2
    assert "Aba Cha yêu ơi" in imported[0].raw_text
    assert imported[1].title == "Bởi Ân Điển"
    assert imported[1].columns == 1
    assert "Bởi ân điển Chúa" in imported[1].raw_text

def test_import_plain_docx_without_styled_title_falls_back_to_filename_stem(tmp_path: Path):
    plain = tmp_path / "Bài Ca Ngợi Khen.docx"
    doc = Document()
    doc.add_paragraph("Dòng lời thứ nhất")
    doc.add_paragraph("Dòng lời thứ hai")
    doc.save(str(plain))

    imported = import_songs_from_docx(plain)
    assert len(imported) == 1
    assert imported[0].title == "Bài Ca Ngợi Khen"
    assert "Dòng lời thứ nhất" in imported[0].raw_text
    assert "Dòng lời thứ hai" in imported[0].raw_text
```

- [ ] **Step 2: Run test to verify it fails**

Run: `.\.venv\Scripts\pytest.exe tests/test_word_import_export_single.py -v`
Expected: FAIL with `ImportError: cannot import name 'export_songs_individually'`.

- [ ] **Step 3: Implement `import_songs_from_docx` and `export_songs_individually` in `core/word_exporter.py`**
- `import_songs_from_docx(docx_path: str | Path) -> list[SongInput]`: iterate body children in document order (`doc.element.body`), splitting into song chunks whenever a paragraph's `pPr/sectPr` ends a section whose *following* section has `w:type[@w:val="nextPage"]` (or default next-page break, NOT `"continuous"`). Track `w:cols/@w:num` per chunk (`columns = 2` if any section in chunk has `num >= 2`, else `1`). For each chunk, treat the first non-empty paragraph as `title` if it is centered or bold/larger than body runs; otherwise set `title = Path(docx_path).stem` (for single-chunk docs) and keep all paragraphs in `raw_text`. Skip empty trailing chunks; return at least 1 `SongInput(title=stem, raw_text="")` if document is empty.
- `export_songs_individually(songs: Iterable[SongInput], output_dir: str | Path, *, font_name: str = "Times New Roman", line_spacing: float = 1.15) -> list[Path]`: format each song's filename via `format_song_filename(song.title, fallback=f"Bai_{idx}")`, deduplicate case-insensitively within the batch using ` (2)`, ` (3)`, and call `export_songs_to_docx([song], out_path, font_name=font_name, line_spacing=line_spacing)`.

- [ ] **Step 4: Run test to verify it passes**

Run: `.\.venv\Scripts\pytest.exe tests/test_word_import_export_single.py -v`
Expected: 3 passed.

- [ ] **Step 5: Commit**

```powershell
git add core/word_exporter.py tests/test_word_import_export_single.py
git commit -m "feat(word): add multi-song docx importer and individual song exporter"
```

---

### Task 2: Google Apps Script Backend & `UserSettings` Online Fields

**Files:**
- Create: `docs/google_apps_script_library.gs`
- Modify: `core/user_settings.py:13-90`
- Test: `tests/test_online_settings.py`

**Interfaces:**
- Produces:
  - `UserSettings.online_library_url: str = ""`
  - `UserSettings.online_library_pin: str = ""`
  - `docs/google_apps_script_library.gs` implementing `doGet(e)` (`ping`, `list`, `download`, `thumbnail`) and `doPost(e)` (`upload` with `pin`, `kind`, `filename`, `overwrite`, `content_base64`).

- [ ] **Step 1: Write failing tests in `tests/test_online_settings.py`**

```python
import json
from pathlib import Path
from core.user_settings import UserSettings, load_user_settings, save_user_settings

def test_user_settings_persists_online_library_fields(tmp_path: Path):
    cfg_path = tmp_path / "user_settings.json"
    save_user_settings(
        UserSettings(
            word_output_dir="D:/Word",
            online_library_url="  https://script.google.com/macros/s/abc/exec  ",
            online_library_pin="  123456  ",
        ),
        cfg_path,
    )
    loaded = load_user_settings(cfg_path)
    assert loaded.online_library_url == "https://script.google.com/macros/s/abc/exec"
    assert loaded.online_library_pin == "123456"

def test_user_settings_backward_compatible_without_online_keys(tmp_path: Path):
    cfg_path = tmp_path / "user_settings.json"
    cfg_path.write_text(json.dumps({"word_output_dir": "D:/Word", "theme_id": "dark_blue"}), encoding="utf-8")
    loaded = load_user_settings(cfg_path)
    assert loaded.word_output_dir == "D:/Word"
    assert loaded.theme_id == "dark_blue"
    assert loaded.online_library_url == ""
    assert loaded.online_library_pin == ""
```

- [ ] **Step 2: Run test to verify it fails**

Run: `.\.venv\Scripts\pytest.exe tests/test_online_settings.py -v`
Expected: FAIL with `TypeError: UserSettings.__init__() got an unexpected keyword argument 'online_library_url'`.

- [ ] **Step 3: Update `core/user_settings.py` and create `docs/google_apps_script_library.gs`**
- In `core/user_settings.py`: add `online_library_url: str = ""` and `online_library_pin: str = ""` to `UserSettings`, `load_user_settings()`, and `save_user_settings()` (stripping whitespace).
- In `docs/google_apps_script_library.gs`: write the complete pure-`DriveApp` Google Apps Script with a concise 5-step Vietnamese deployment guide at the top:
  - Constants: `ROOT_FOLDER_ID`, `WRITE_PIN`.
  - Helper `_getKindFolder(kind)`: finds subfolder named `word` or `powerpoint` (case-insensitive) inside `ROOT_FOLDER_ID`, creating it if missing.
  - `doGet(e)`: `ping`, `list` (flat `folder.getFiles()`, strict `.docx`/`.pptx` extension filter, skips trashed files, returns `id`, `name`, `size`, `modified_time`, `download_url`, `thumbnail_url`), `download` (returns base64 + mime + name), `thumbnail` (returns `file.getThumbnail()` base64 + mime).
  - `doPost(e)`: validates `pin`, normalizes filename NFC + case-insensitive to check duplicates in target folder; if exists and `!overwrite` returns `{ok: false, code: "exists", existing: {...}}`; else trashes existing matches (`setTrashed(true)`) and calls `folder.createFile(Utilities.newBlob(bytes, mime, filename))`, returning `{ok: true, file: {...}}`.

- [ ] **Step 4: Run test to verify it passes**

Run: `.\.venv\Scripts\pytest.exe tests/test_online_settings.py -v`
Expected: 2 passed.

- [ ] **Step 5: Commit**

```powershell
git add core/user_settings.py docs/google_apps_script_library.gs tests/test_online_settings.py
git commit -m "feat(online): add online library settings and Google Apps Script backend"
```

---

### Task 3: Online Drive Library Client, Smart Cache & Local Test Server

**Files:**
- Create: `core/drive_library.py`
- Create: `tests/fake_apps_script_server.py`
- Test: `tests/test_drive_library.py`

**Interfaces:**
- Consumes: `core.updater._create_ssl_context`
- Produces:
  - `core.drive_library.OnlineFileEntry(id, name, kind, size, modified_time, download_url, thumbnail_url)`
  - `core.drive_library.OnlinePingResult(ok, word_count, ppt_count, message)`
  - `core.drive_library.OnlineUploadResult(ok, status, message, file_entry=None, existing_entry=None)` (`status` ∈ `{"uploaded", "exists", "invalid_pin", "too_large", "error"}`)
  - `core.drive_library.normalize_search_text(text: str) -> str`
  - `core.drive_library.get_drive_cache_root() -> Path`
  - `core.drive_library.DriveLibraryClient(base_url: str, pin: str = "", cache_root: Path | None = None, timeout: float = 20.0)` with methods:
    - `ping() -> OnlinePingResult`
    - `list_files(kind: str) -> list[OnlineFileEntry]`
    - `search_files(files: list[OnlineFileEntry], query: str) -> list[OnlineFileEntry]`
    - `download_file(entry: OnlineFileEntry) -> Path`
    - `download_files_parallel(entries: list[OnlineFileEntry], max_workers: int = 4) -> list[Path]`
    - `get_thumbnail_path(entry: OnlineFileEntry) -> Path | None`
    - `upload_file(kind: str, local_path: str | Path, *, filename: str | None = None, overwrite: bool = False) -> OnlineUploadResult`

- [ ] **Step 1: Create `tests/fake_apps_script_server.py` and write failing tests in `tests/test_drive_library.py`**
- `tests/fake_apps_script_server.py`: a reusable `FakeAppsScriptServer` context manager running a real `http.server.ThreadingHTTPServer` on `127.0.0.1:0` that implements the exact `docs/google_apps_script_library.gs` HTTP JSON contract, tracks `download_hits` / `thumbnail_fallback_hits` / `upload_requests`, supports `private_mode=True` (returns HTTP 403 on direct `download_url` and `thumbnail_url` so fallback endpoints are exercised), and supports NFC/NFD case-insensitive duplicate checking and `file_id` rotation on overwrite.
- `tests/test_drive_library.py`: test cases covering:
  1. `test_normalize_search_text_vietnamese`: `"Aba Cha Yêu Ơi.pptx"` matches `"aba cha yeu oi"`, `"Bởi Ân Điển"` matches `"boi an dien"`.
  2. `test_ping_and_list_filters_strictly`: ignores `.pdf` files, returns `.pptx`/`.docx`.
  3. `test_download_uses_cache_on_same_modified_time_and_refreshes_on_change`: asserts `server.download_hits == 1` on second call with unchanged `modified_time`, and `== 2` after file updates.
  4. `test_private_mode_falls_back_to_script_download_and_thumbnail`: `private_mode=True` still downloads valid file bytes and valid PNG thumbnail via `action=download` / `action=thumbnail`.
  5. `test_upload_checks_pin_duplicate_nfd_and_evicts_old_cache_on_overwrite`: invalid PIN returns `status == "invalid_pin"`; uploading NFD filename matching NFC existing file with `overwrite=False` returns `status == "exists"`; with `overwrite=True` returns `status == "uploaded"`, rotates `file_id`, and evicts old cached file so next download gets new content.
  6. `test_upload_rejects_file_over_25mb`: returns `status == "too_large"` with Vietnamese message without sending HTTP POST.

- [ ] **Step 2: Run test to verify it fails**

Run: `.\.venv\Scripts\pytest.exe tests/test_drive_library.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'core.drive_library'`.

- [ ] **Step 3: Implement `core/drive_library.py`**
- Use `urllib.request.Request` + `urllib.request.urlopen(..., context=_create_ssl_context())` for HTTPS URLs (and plain `urlopen` for `http://127.0.0.1` in tests).
- Normalize Vietnamese text with `unicodedata.normalize("NFD", ...)` stripping combining marks + replacing `đ`/`Đ` → `d`.
- Persist `cache_index.json` safely with atomic temp-write + replace, protected by a `threading.Lock` for parallel downloads.
- Evict stale cache files matching `(kind, normalized_name)` when a new `file_id` is downloaded or uploaded.
- Validate downloaded image magic bytes (PNG/JPEG/WEBP) for thumbnails before caching; on 403/HTML response, call `GET ?action=thumbnail&id=<FILE_ID>`.
- Enforce `MAX_UPLOAD_BYTES = 25 * 1024 * 1024`.

- [ ] **Step 4: Run test to verify it passes**

Run: `.\.venv\Scripts\pytest.exe tests/test_drive_library.py -v`
Expected: all 6 tests passed.

- [ ] **Step 5: Commit**

```powershell
git add core/drive_library.py tests/fake_apps_script_server.py tests/test_drive_library.py
git commit -m "feat(online): implement DriveLibraryClient with cache, fallback, and tests"
```

---

### Task 4: Shared Online Library Dialog & Overwrite Confirmation Helper

**Files:**
- Create: `ui/online_library_dialog.py`
- Test: `tests/test_online_library_ui.py`

**Interfaces:**
- Consumes: `core.drive_library.*`, `core.word_exporter.import_songs_from_docx`, `ui.theme`
- Produces:
  - `ui.online_library_dialog.OnlineLibraryDialog(master, *, kind: str, client: DriveLibraryClient, on_confirm: Callable[[list[Path]], None], on_preview_ppt: Callable[[Path], None] | None = None)`
  - `ui.online_library_dialog.confirm_online_overwrite(parent, filename: str, *, remaining_count: int = 0) -> str` (returns `"overwrite" | "overwrite_all" | "skip" | "skip_all" | "cancel"`)
  - `ui.online_library_dialog.upload_files_with_confirmation(parent, client: DriveLibraryClient, kind: str, items: list[tuple[Path, str]], *, prompt_fn=None) -> tuple[int, int, list[str]]` (returns `(uploaded_count, skipped_count, errors)`)

- [ ] **Step 1: Write failing real-UI tests in `tests/test_online_library_ui.py`**
- Launch real `ctk.CTk()` root + `FakeAppsScriptServer` seeded with real `.pptx` and `.docx` files.
- `test_online_dialog_search_preview_and_confirm_download_ppt`: opens `OnlineLibraryDialog(kind="ppt")`, waits for list load via Tk event loop, types `"aba cha"` into `entry_search` and fires `<KeyRelease>`, verifies filtered list shows `"Aba Cha Yêu Ơi.pptx"`, clicks row to trigger thumbnail preview (asserts preview image loaded), checks checkbox and clicks confirm button, verifies `on_confirm` receives real downloaded `Path` inside cache dir.
- `test_online_dialog_word_preview_displays_lyrics`: opens `OnlineLibraryDialog(kind="word")`, clicks a `.docx` row, verifies right preview text box displays actual lyric text from the downloaded `.docx`.
- `test_upload_files_with_confirmation_handles_overwrite_and_skip_all`: runs `upload_files_with_confirmation` against `FakeAppsScriptServer` with duplicate files, exercising `overwrite`, `skip`, and `overwrite_all`.

- [ ] **Step 2: Run test to verify it fails**

Run: `.\.venv\Scripts\pytest.exe tests/test_online_library_ui.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'ui.online_library_dialog'`.

- [ ] **Step 3: Implement `ui/online_library_dialog.py`**
- Follow `SlidePreviewDialog` / `SettingsDialog` conventions: `theme.center_toplevel_on_parent`, `Esc` to close, full 3-theme colors (`theme.BG_APP`, `theme.BG_SURFACE`, `theme.BG_EDITOR`, `theme.BORDER`, `theme.ACCENT`), autohide scrollbars.
- Generation counter (`self._preview_gen`) to discard stale background thumbnail/text preview responses when user clicks quickly between rows.
- `confirm_online_overwrite` shows a clean modal `CTkToplevel` with `Ghi đè`, `Bỏ qua` (and `Ghi đè tất cả`, `Bỏ qua tất cả` when `remaining_count > 0`).
- `upload_files_with_confirmation` uploads each `(local_path, target_filename)` with `overwrite=False` first; on `status == "exists"`, invokes `confirm_online_overwrite` (or injected `prompt_fn` if provided) on the UI thread and retries with `overwrite=True` when approved.

- [ ] **Step 4: Run test to verify it passes**

Run: `.\.venv\Scripts\pytest.exe tests/test_online_library_ui.py -v`
Expected: all tests passed.

- [ ] **Step 5: Commit**

```powershell
git add ui/online_library_dialog.py tests/test_online_library_ui.py
git commit -m "feat(ui): add OnlineLibraryDialog and overwrite confirmation helpers"
```

---

### Task 5: `SettingsDialog` Online Library Config & `ToolSlideApp` Wiring

**Files:**
- Modify: `ui/app.py:55-268, 430-560`
- Test: `tests/test_online_library_ui.py` (append real-app SettingsDialog test)

**Interfaces:**
- Consumes: `core.user_settings.UserSettings`, `core.drive_library.DriveLibraryClient`
- Produces:
  - `SettingsDialog.entry_online_url`, `SettingsDialog.entry_online_pin`, `SettingsDialog.btn_test_online`
  - `ToolSlideApp._apply_user_settings()` passing `(online_library_url, online_library_pin)` to `chord_tab`, `slide_tab`, and `ppt_tab` via `set_online_config(url: str, pin: str)`.

- [ ] **Step 1: Append failing real-app test to `tests/test_online_library_ui.py`**
- `test_settings_dialog_saves_online_config_and_tests_connection`: instantiates real `ToolSlideApp`, clicks `btn_settings`, types `server.url` into `entry_online_url` and `"123456"` into `entry_online_pin`, clicks `btn_test_online`, waits for status label to confirm connection (`word` & `powerpoint` count), clicks Save, verifies `app._user_settings.online_library_url == server.url` and `online_library_pin == "123456"`.

- [ ] **Step 2: Run test to verify it fails**

Run: `.\.venv\Scripts\pytest.exe tests/test_online_library_ui.py::test_settings_dialog_saves_online_config_and_tests_connection -v`
Expected: FAIL (`AttributeError: 'SettingsDialog' object has no attribute 'entry_online_url'`).

- [ ] **Step 3: Update `SettingsDialog` and `ToolSlideApp` in `ui/app.py`**
- Expand `SettingsDialog` height cleanly (e.g., `640x580`) and add Section `5. Kho Online (Google Drive)`:
  - `entry_online_url` (placeholder: `Link Google Apps Script Web App (https://script.google.com/...)`)
  - `entry_online_pin` (`show="•"`, with compact `Hiện/Ẩn` toggle button) + `btn_test_online` (`Kiểm tra kết nối`) + inline status label `lbl_online_status`.
- In `SettingsDialog._save()`: include `online_library_url` and `online_library_pin` in the saved `UserSettings`.
- In `ToolSlideApp`: pass `online_url` & `online_pin` when building tabs and call `tab.set_online_config(url, pin)` inside `_on_settings_saved()` whenever a tab exists (safe with lazy-built secondary tabs).

- [ ] **Step 4: Run test to verify it passes**

Run: `.\.venv\Scripts\pytest.exe tests/test_online_library_ui.py -v`
Expected: all tests passed.

- [ ] **Step 5: Commit**

```powershell
git add ui/app.py tests/test_online_library_ui.py
git commit -m "feat(settings): add Google Drive online library config and connection test"
```

---

### Task 6: Tab 1 (`Lời Nhạc (Word)`) — Multi-`.docx` Import, Single/Merged Export & Local/Online Save

**Files:**
- Modify: `ui/chord_tab.py`
- Test: `tests/test_tab1_word_online_e2e.py`

**Interfaces:**
- Consumes: `core.word_exporter.import_songs_from_docx`, `core.word_exporter.export_songs_individually`, `core.drive_library.DriveLibraryClient`, `ui.online_library_dialog.OnlineLibraryDialog`, `ui.online_library_dialog.upload_files_with_confirmation`
- Produces:
  - `ChordWordTab.set_online_config(url: str, pin: str) -> None`
  - `ChordWordTab.btn_import_docx`, `ChordWordTab.btn_import_online`, `ChordWordTab.seg_export_mode` (`"Ghép 1 file"`, `"Từng bài riêng"`), `ChordWordTab.seg_save_target` (`"Local"`, `"Online"`, `"Cả hai"`).

- [ ] **Step 1: Write failing real-app E2E tests in `tests/test_tab1_word_online_e2e.py`**
- Launch real `ToolSlideApp(initial_settings=UserSettings(word_output_dir=..., online_library_url=server.url, online_library_pin="123456"))`.
- `test_tab1_import_multiple_local_docx_replaces_empty_default_and_appends`: calls Tab 1 import flow with 2 real `.docx` files → verifies `len(tab.songs) == 2`, titles & lyrics populated in UI widgets.
- `test_tab1_import_online_docx_via_dialog`: clicks `btn_import_online`, selects 2 `.docx` songs in `OnlineLibraryDialog`, confirms → verifies both songs loaded into `tab.songs`.
- `test_tab1_export_individual_local_online_and_both_with_overwrite`: sets `seg_export_mode` to `"Từng bài riêng"`, exports to `"Local"` (verifies Title Case `.docx` files on disk), then switches `seg_save_target` to `"Online"` (verifies uploaded to server and NO new file written to Local folder), then re-exports to `"Cả hai"` triggering overwrite confirmation (verifies server updated).
- `test_tab1_online_export_without_url_shows_error_cleanly`: clears URL, selects `"Online"`, clicks export → verifies Vietnamese error message and no crash.

- [ ] **Step 2: Run test to verify it fails**

Run: `.\.venv\Scripts\pytest.exe tests/test_tab1_word_online_e2e.py -v`
Expected: FAIL (`AttributeError: 'ChordWordTab' object has no attribute 'btn_import_docx'`).

- [ ] **Step 3: Implement Tab 1 upgrades in `ui/chord_tab.py`**
- Add `set_online_config(url: str, pin: str)` and helper `_get_drive_client() -> DriveLibraryClient | None`.
- Add `Mở .docx` (uses `filedialog.askopenfilenames` for multiple `.docx`) and `Kho Online` buttons to Tab 1 song bar (preserving exact `52px` bar height).
- Implement `_load_docx_paths(paths: list[Path])`: calls `import_songs_from_docx` on each file; if Tab 1 currently has only 1 empty untouched `SongDraft`, replaces it; otherwise appends; refreshes song pills & preview.
- In `_build_bottom_bar()`: add compact `seg_export_mode` (`"Ghép 1 file"` | `"Từng bài riêng"`) and `seg_save_target` (`"Local"` | `"Online"` | `"Cả hai"`). When `"Từng bài riêng"` is active, disable/update `entry_word_name` hint to reflect automatic title-based filenames.
- Update `_export_word()` to support all 6 combinations (`Ghép 1 file` / `Từng bài riêng` × `Local` / `Online` / `Cả hai`), writing to a temporary directory when `Online`-only, uploading via `upload_files_with_confirmation`, and updating `apply_theme()` for all new widgets.

- [ ] **Step 4: Run test to verify it passes**

Run: `.\.venv\Scripts\pytest.exe tests/test_tab1_word_online_e2e.py -v`
Expected: all tests passed.

- [ ] **Step 5: Commit**

```powershell
git add ui/chord_tab.py tests/test_tab1_word_online_e2e.py
git commit -m "feat(tab1): support multi-docx import, individual export, and online save"
```

---

### Task 7: Tab 2 (`Tạo Slide`) & Tab 3 (`Ghép Slide`) — Online Library Pick & Local/Online Save

**Files:**
- Modify: `ui/slide_tab.py`
- Modify: `ui/ppt_tab.py`
- Test: `tests/test_tabs23_online_e2e.py`

**Interfaces:**
- Consumes: `core.drive_library.DriveLibraryClient`, `ui.online_library_dialog.OnlineLibraryDialog`, `ui.online_library_dialog.upload_files_with_confirmation`
- Produces:
  - `SongSlideTab.set_online_config(url: str, pin: str) -> None` and `SongSlideTab.seg_save_target` (`"Local"`, `"Online"`, `"Cả hai"`).
  - `PowerPointMergeTab.set_online_config(url: str, pin: str) -> None`, `PowerPointMergeTab.btn_pick_online`, and `PowerPointMergeTab.seg_save_target` (`"Local"`, `"Online"`, `"Cả hai"`).

- [ ] **Step 1: Write failing real-app E2E tests in `tests/test_tabs23_online_e2e.py`**
- Launch real `ToolSlideApp` connected to `FakeAppsScriptServer` seeded with real minimal `.pptx` files.
- `test_tab3_pick_online_ppt_adds_to_merge_list_and_reuses_cache`: switches to Tab 3, clicks `btn_pick_online`, searches `"aba cha"` in `OnlineLibraryDialog`, selects file, confirms → verifies cached `.pptx` added to `ppt_tab.file_paths` and displayed in file list; opens dialog a second time and confirms cache hit (`server.download_hits` unchanged).
- `test_tab3_merge_save_target_online_and_both_uploads_with_overwrite`: verifies `seg_save_target` in Tab 3 uploads merged `.pptx` to `powerpoint` folder on server with overwrite confirmation and leaves Local output untouched when `Online`-only.
- `test_tab2_save_target_online_validates_config_and_uploads`: switches to Tab 2, verifies `seg_save_target` (`Local` / `Online` / `Cả hai`) exists, validates missing URL cleanly, and uploads exported slide `.pptx` to `powerpoint` folder when configured.
- `test_three_theme_audit_on_new_online_widgets`: cycles `light_blue` → `dark_blue` → `dark_indigo` across all 3 tabs and `OnlineLibraryDialog`, asserting no stale light/dark background or text contrast regressions on new widgets.

- [ ] **Step 2: Run test to verify it fails**

Run: `.\.venv\Scripts\pytest.exe tests/test_tabs23_online_e2e.py -v`
Expected: FAIL (`AttributeError: 'PowerPointMergeTab' object has no attribute 'btn_pick_online'`).

- [ ] **Step 3: Implement Tab 2 & Tab 3 upgrades in `ui/slide_tab.py` and `ui/ppt_tab.py`**
- In `ui/slide_tab.py`: add `set_online_config(url: str, pin: str)`, add compact `seg_save_target` (`Local` | `Online` | `Cả hai`) to bottom bar, wire export completion to upload generated `.pptx` via `upload_files_with_confirmation` (using temp dir for `Online`-only and cleaning up in `finally`), and include `seg_save_target` in `apply_theme()`.
- In `ui/ppt_tab.py`: add `set_online_config(url: str, pin: str)`, add `Kho Online` button to the `52px` top bar (`btn_pick_online`) opening `OnlineLibraryDialog(kind="ppt", on_preview_ppt=self._preview_single_pptx)`, add compact `seg_save_target` (`Local` | `Online` | `Cả hai`) to bottom bar, wire merge completion to upload merged `.pptx` via `upload_files_with_confirmation` (using temp dir for `Online`-only), and include new widgets in `apply_theme()`.

- [ ] **Step 4: Run targeted tests for all new features to verify they pass**

Run: `.\.venv\Scripts\pytest.exe tests/test_word_import_export_single.py tests/test_online_settings.py tests/test_drive_library.py tests/test_online_library_ui.py tests/test_tab1_word_online_e2e.py tests/test_tabs23_online_e2e.py -v`
Expected: all tests passed.

- [ ] **Step 5: Update Memory Bank & Commit**
- Update `memory-bank/activeContext.md` and `memory-bank/progress.md` with the completed feature summary.

```powershell
git add ui/slide_tab.py ui/ppt_tab.py tests/test_tabs23_online_e2e.py memory-bank/activeContext.md memory-bank/progress.md
git commit -m "feat(tabs23): integrate online library pick and save across Tab 2 and Tab 3"
```
