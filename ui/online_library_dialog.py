"""Shared Online Drive Library dialog and overwrite confirmation helpers."""

from __future__ import annotations

import queue
import threading
import tkinter as tk
import unicodedata
from pathlib import Path
from typing import Any, Callable

import customtkinter as ctk
from PIL import Image

from core.drive_library import (
    DriveLibraryClient,
    OnlineFileEntry,
    OnlineUploadResult,
    is_deleted_online_error,
)
from core.word_exporter import import_songs_from_docx
from ui import theme

_PREVIEW_THUMB_W = 380
_PREVIEW_THUMB_H = 214

BUCKET_LABEL_SONGS = "Bài lẻ (Songs)"
BUCKET_LABEL_LIST = "File ghép (List)"
_BUCKET_TO_LABEL = {
    "songs": BUCKET_LABEL_SONGS,
    "list": BUCKET_LABEL_LIST,
}
_LABEL_TO_BUCKET = {
    BUCKET_LABEL_SONGS: "songs",
    BUCKET_LABEL_LIST: "list",
}


def build_drive_client(
    url: str,
    pin: str = "",
    cache_root: Path | None = None,
) -> DriveLibraryClient | None:
    """Construct a DriveLibraryClient when ``url`` is configured, else return None."""
    cleaned_url = str(url or "").strip()
    if not cleaned_url:
        return None
    return DriveLibraryClient(
        cleaned_url,
        pin=str(pin or "").strip(),
        cache_root=cache_root,
    )


def format_existence_badge(
    exists_local: bool,
    exists_online: bool,
) -> tuple[str, str, str]:
    """Return (text, text_color, fg_color) for the Local/Online file existence pill."""
    if exists_local and exists_online:
        return ("Đã có: Cả 2", theme.SUCCESS, theme.SUCCESS_BG)
    if exists_local:
        return ("Đã có: Local", theme.SUCCESS, theme.SUCCESS_BG)
    if exists_online:
        fg = theme.ACCENT if theme.APPEARANCE_MODE == "light" else theme.TEXT_PRIMARY
        return ("Đã có: Online", fg, theme.BG_SELECTED)
    return ("Chưa có", theme.TEXT_MUTED, theme.BG_SUBTLE)


def format_compact_folder_chip(
    folder: Path | None,
    *,
    is_online_only: bool = False,
    is_both: bool = False,
    online_bucket_label: str = "Songs",
) -> str:
    """Format a clean, emoji-free save-destination label for Row 1 of the 2-row bottom bar."""
    if is_online_only:
        return f"Lưu tại: Kho Online ({online_bucket_label})"
    if folder is None:
        base = "(theo file)"
    else:
        base = folder.name or str(folder)
        if len(base) > 16:
            base = base[:15] + "…"
    if is_both:
        return f"Lưu tại: {base} + Online"
    return f"Lưu tại: {base}"


def format_online_upload_status(
    uploaded: int,
    skipped: int,
    errors: list[str],
    *,
    total: int | None = None,
    local_saved_label: str = "",
    item_label: str = "file",
) -> tuple[str, str]:
    """Format a unified Vietnamese status message and semantic kind ('danger'|'neutral'|'success')."""
    effective_total = (
        int(total)
        if (total is not None and int(total) > 0)
        else (max(0, uploaded) + max(0, skipped) + len(errors))
    )
    progress_str = (
        f"{uploaded}/{effective_total} {item_label}"
        if effective_total > 0
        else f"{uploaded} {item_label}"
    )

    if errors:
        if uploaded > 0:
            return (
                f"Đã tải lên {progress_str} · Lỗi tải lên Kho Online ({len(errors)} lỗi).",
                "danger",
            )
        if effective_total > 0:
            return (
                f"Lỗi tải lên Kho Online ({progress_str}, {len(errors)} lỗi).",
                "danger",
            )
        return f"Lỗi tải lên Kho Online ({len(errors)} lỗi).", "danger"

    if uploaded == 0 and skipped > 0:
        if local_saved_label:
            return (
                f"Đã lưu Local ({local_saved_label}); đã bỏ qua tải lên Kho Online (không ghi đè).",
                "neutral",
            )
        return "Đã bỏ qua tải lên Kho Online (không ghi đè).", "neutral"

    if uploaded == 0:
        if local_saved_label:
            return (
                f"Đã lưu Local ({local_saved_label}); đã hủy tải lên Kho Online.",
                "neutral",
            )
        return "Đã hủy tải lên Kho Online.", "neutral"

    skip_note = f" (bỏ qua {skipped})" if skipped else ""
    if local_saved_label:
        return (
            f"Đã lưu Local ({local_saved_label}) & tải lên Online ({progress_str}){skip_note}.",
            "success",
        )
    return f"Đã tải lên Kho Online {progress_str}{skip_note}.", "success"


def _format_file_size(size_bytes: int) -> str:
    """Format byte counts into concise human-readable labels (B, KB, MB)."""
    size = max(0, int(size_bytes or 0))
    if size < 1024:
        return f"{size} B"
    if size < 1024 * 1024:
        kb = max(1, round(size / 1024))
        return f"{kb} KB"
    return f"{size / (1024 * 1024):.1f} MB"


def _format_modified_date(modified_time: str) -> str:
    """Extract a concise YYYY-MM-DD date string from an ISO timestamp."""
    raw = str(modified_time or "").strip()
    if len(raw) >= 10 and raw[4] == "-" and raw[7] == "-":
        return raw[:10]
    return raw


def _load_ctk_image(img_path: Path, max_w: int, max_h: int) -> ctk.CTkImage:
    """Load an image without keeping an OS file handle open, scaled proportionally."""
    with Image.open(img_path) as img:
        copied = img.copy()
    w, h = copied.size
    if w > 0 and h > 0:
        ratio = min(max_w / w, max_h / h)
        target_size = (max(1, round(w * ratio)), max(1, round(h * ratio)))
    else:
        target_size = (max_w, max_h)
    return ctk.CTkImage(light_image=copied, dark_image=copied, size=target_size)


def _format_docx_preview_text(docx_path: Path) -> str:
    """Parse a .docx file via import_songs_from_docx and format readable lyrics text."""
    songs = import_songs_from_docx(docx_path)
    blocks: list[str] = []
    for song in songs:
        parts: list[str] = []
        title = (song.title or "").strip()
        body = (song.raw_text or "").strip()
        if title:
            parts.append(title)
        if body:
            parts.append(body)
        if parts:
            blocks.append("\n\n".join(parts))
    if not blocks:
        return "(File Word trống)"
    return ("\n\n" + ("─" * 32) + "\n\n").join(blocks)


class OverwriteConfirmDialog(ctk.CTkToplevel):
    """Modal dialog asking the user how to handle a duplicate filename on Online Drive."""

    def __init__(self, master, filename: str, *, remaining_count: int = 0) -> None:
        super().__init__(master)
        self.result: str = "cancel"
        self._remaining_count = max(0, int(remaining_count))

        self.title("File đã tồn tại trên Kho Online")
        self.resizable(False, False)
        self.configure(fg_color=theme.BG_APP)
        if master is not None:
            try:
                self.transient(master.winfo_toplevel())
            except Exception:
                pass
        height = 230 if self._remaining_count > 0 else 200
        width = 520 if self._remaining_count > 0 else 440
        theme.center_toplevel_on_parent(self, master, width, height)
        self.grab_set()

        card = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        card.pack(fill="both", expand=True, padx=16, pady=14)
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(1, weight=1)

        ctk.CTkLabel(
            card,
            text="File đã tồn tại trên Kho Online",
            font=(theme.FONT_UI, 14, "bold"),
            text_color=theme.TEXT_PRIMARY,
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 6))

        msg = (
            f"File \"{filename}\" đã có sẵn trên Kho Online.\n"
            f"Bạn muốn ghi đè bản mới lên bản cũ hay bỏ qua file này?"
        )
        if self._remaining_count > 0:
            msg += f"\n(Còn {self._remaining_count} file khác trong lượt tải lên này.)"

        ctk.CTkLabel(
            card,
            text=msg,
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
            anchor="nw",
            justify="left",
            wraplength=width - 68,
        ).grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 12))

        btn_row = ctk.CTkFrame(card, fg_color="transparent")
        btn_row.grid(row=2, column=0, sticky="e", padx=16, pady=(0, 14))

        subtle_cfg = {
            "font": (theme.FONT_UI, 12),
            "fg_color": theme.BG_SUBTLE,
            "hover_color": theme.BG_HOVER,
            "text_color": theme.TEXT_PRIMARY,
            "border_width": 1,
            "border_color": theme.BORDER,
            "height": 34,
            "corner_radius": 6,
        }

        self.btn_skip_all: ctk.CTkButton | None = None
        self.btn_overwrite_all: ctk.CTkButton | None = None

        if self._remaining_count > 0:
            self.btn_skip_all = ctk.CTkButton(
                btn_row,
                text="Bỏ qua tất cả",
                width=112,
                command=lambda: self._choose("skip_all"),
                **subtle_cfg,
            )
            self.btn_skip_all.pack(side="left", padx=(0, 8))

        self.btn_skip = ctk.CTkButton(
            btn_row,
            text="Bỏ qua",
            width=84,
            command=lambda: self._choose("skip"),
            **subtle_cfg,
        )
        self.btn_skip.pack(side="left", padx=(0, 8))

        if self._remaining_count > 0:
            self.btn_overwrite_all = ctk.CTkButton(
                btn_row,
                text="Ghi đè tất cả",
                width=112,
                command=lambda: self._choose("overwrite_all"),
                **subtle_cfg,
            )
            self.btn_overwrite_all.pack(side="left", padx=(0, 8))

        self.btn_overwrite = ctk.CTkButton(
            btn_row,
            text="Ghi đè",
            width=88,
            height=34,
            font=(theme.FONT_UI, 12, "bold"),
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
            corner_radius=6,
            command=lambda: self._choose("overwrite"),
        )
        self.btn_overwrite.pack(side="left")

        self.protocol("WM_DELETE_WINDOW", lambda: self._choose("cancel"))
        self.bind("<Escape>", lambda _e: self._choose("cancel"))
        self.focus_set()

    def _choose(self, choice: str) -> None:
        self.result = choice
        try:
            self.grab_release()
        except Exception:
            pass
        if self.winfo_exists():
            self.destroy()


def confirm_online_overwrite(parent, filename: str, *, remaining_count: int = 0) -> str:
    """Open modal OverwriteConfirmDialog and return the user's choice."""
    dlg = OverwriteConfirmDialog(parent, filename, remaining_count=remaining_count)
    parent.wait_window(dlg)
    return dlg.result


def make_threadsafe_overwrite_prompt(
    parent,
    safe_after: Callable[[Callable[[], None]], None],
    prompt_fn: Callable[[str, int], str] | None = None,
    *,
    is_closed: Callable[[], bool] | None = None,
) -> Callable[[str, int], str]:
    """Wrap an overwrite prompt so background worker threads marshal UI prompts onto the Tk main thread."""

    def _marshaled_prompt(filename: str, remaining: int) -> str:
        if is_closed is not None and is_closed():
            return "cancel"
        done = threading.Event()
        holder: list[str] = ["cancel"]

        def _ask_on_main_thread() -> None:
            try:
                if prompt_fn is not None:
                    holder[0] = prompt_fn(filename, remaining)
                else:
                    holder[0] = confirm_online_overwrite(
                        parent, filename, remaining_count=remaining
                    )
            except Exception:
                holder[0] = "cancel"
            finally:
                done.set()

        safe_after(_ask_on_main_thread)
        while not done.wait(timeout=0.1):
            if is_closed is not None and is_closed():
                return "cancel"
        return holder[0]

    return _marshaled_prompt


def _format_upload_error(target_filename: str, res: OnlineUploadResult) -> str:
    msg = (res.message or "").strip()
    if res.status == "invalid_pin":
        return msg or "Sai mã ghi file (PIN)."
    if res.status == "pin_not_configured":
        return msg or "Chưa cấu hình WRITE_PIN trong Script Properties trên Google Apps Script."
    if res.status == "rate_limited":
        return msg or "Nhập sai mã PIN quá nhiều lần. Vui lòng thử lại sau 15 phút."
    if res.status == "too_large":
        return f"{target_filename}: {msg or 'File vượt quá giới hạn dung lượng tối đa.'}"
    return f"{target_filename}: {msg or 'Không thể tải file lên Kho Online.'}"


def _normalize_filename_key(name: str) -> str:
    return unicodedata.normalize("NFC", str(name or "").strip()).casefold()


def upload_files_with_confirmation(
    parent,
    client: DriveLibraryClient,
    kind: str,
    items: list[tuple[Path, str]],
    *,
    prompt_fn: Callable[[str, int], str] | None = None,
    bucket: str = "songs",
) -> tuple[int, int, list[str]]:
    """Upload multiple local files to Online Drive with explicit overwrite confirmation.

    Returns ``(uploaded_count, skipped_count, errors)``.
    """
    prompt = prompt_fn or (
        lambda name, rem: confirm_online_overwrite(parent, name, remaining_count=rem)
    )

    uploaded_count = 0
    skipped_count = 0
    errors: list[str] = []
    overwrite_all = False
    skip_all = False

    existing_names: set[str] = set()
    try:
        existing_entries = client.list_files(kind, bucket=bucket)
        existing_names = {
            _normalize_filename_key(entry.name)
            for entry in existing_entries
            if getattr(entry, "name", None)
        }
    except Exception:
        existing_names = set()

    total = len(items)
    for idx, (local_path, target_filename) in enumerate(items):
        remaining = total - idx - 1
        norm_target = _normalize_filename_key(target_filename)
        should_overwrite = overwrite_all

        if norm_target in existing_names:
            if skip_all:
                skipped_count += 1
                continue
            if not overwrite_all:
                choice = prompt(target_filename, remaining)
                if choice == "overwrite":
                    should_overwrite = True
                elif choice == "overwrite_all":
                    overwrite_all = True
                    should_overwrite = True
                elif choice == "skip":
                    skipped_count += 1
                    continue
                elif choice == "skip_all":
                    skip_all = True
                    skipped_count += 1
                    continue
                else:
                    # "cancel" or any unrecognized choice stops remaining uploads.
                    break

        res = client.upload_file(
            kind,
            local_path,
            filename=target_filename,
            overwrite=should_overwrite,
            bucket=bucket,
        )

        if res.ok or res.status == "uploaded":
            uploaded_count += 1
            existing_names.add(norm_target)
            if res.file_entry is not None:
                client.upsert_cached_entry(res.file_entry)
            continue

        if res.status == "exists":
            existing_names.add(norm_target)
            if skip_all:
                skipped_count += 1
                continue

            choice = prompt(target_filename, remaining)
            if choice == "overwrite":
                retry_res = client.upload_file(
                    kind,
                    local_path,
                    filename=target_filename,
                    overwrite=True,
                    bucket=bucket,
                )
                if retry_res.ok or retry_res.status == "uploaded":
                    uploaded_count += 1
                    if retry_res.file_entry is not None:
                        client.upsert_cached_entry(retry_res.file_entry)
                elif retry_res.status in ("invalid_pin", "pin_not_configured", "rate_limited"):
                    errors.append(_format_upload_error(target_filename, retry_res))
                    break
                else:
                    errors.append(_format_upload_error(target_filename, retry_res))
                continue

            if choice == "overwrite_all":
                overwrite_all = True
                retry_res = client.upload_file(
                    kind,
                    local_path,
                    filename=target_filename,
                    overwrite=True,
                    bucket=bucket,
                )
                if retry_res.ok or retry_res.status == "uploaded":
                    uploaded_count += 1
                    if retry_res.file_entry is not None:
                        client.upsert_cached_entry(retry_res.file_entry)
                elif retry_res.status in ("invalid_pin", "pin_not_configured", "rate_limited"):
                    errors.append(_format_upload_error(target_filename, retry_res))
                    break
                else:
                    errors.append(_format_upload_error(target_filename, retry_res))
                continue

            if choice == "skip":
                skipped_count += 1
                continue

            if choice == "skip_all":
                skip_all = True
                skipped_count += 1
                continue

            # "cancel" or any unrecognized choice stops remaining uploads.
            break

        if res.status in ("invalid_pin", "pin_not_configured", "rate_limited"):
            errors.append(_format_upload_error(target_filename, res))
            break

        errors.append(_format_upload_error(target_filename, res))

    return uploaded_count, skipped_count, errors


class _LightCheckbox(tk.Label):
    """Single-widget lightweight Tk checkbox avoiding CTkCheckBox canvas overhead."""

    def __init__(
        self,
        master,
        *,
        variable: tk.BooleanVar,
        command: Callable[[], None],
    ) -> None:
        super().__init__(
            master,
            text="",
            width=2,
            font=(theme.FONT_UI, 10, "bold"),
            highlightthickness=1,
            cursor="hand2",
        )
        self._var = variable
        self._command = command
        self.bind("<Button-1>", lambda _e: self.toggle())
        self.sync_visual()

    def sync_visual(self) -> None:
        checked = bool(self._var.get())
        if checked:
            super().configure(
                bg=theme.ACCENT,
                fg=theme.ACCENT_TEXT,
                highlightbackground=theme.ACCENT,
                highlightcolor=theme.ACCENT,
                text="✓",
            )
        else:
            super().configure(
                bg=theme.BG_EDITOR,
                fg=theme.TEXT_PRIMARY,
                highlightbackground=theme.BORDER,
                highlightcolor=theme.BORDER,
                text=" ",
            )

    def toggle(self) -> None:
        self._var.set(not self._var.get())
        self.sync_visual()
        self._command()

    def select(self) -> None:
        if not self._var.get():
            self._var.set(True)
            self.sync_visual()
            self._command()

    def deselect(self) -> None:
        if self._var.get():
            self._var.set(False)
            self.sync_visual()
            self._command()


class OnlineLibraryDialog(ctk.CTkToplevel):
    """Shared modal browser for selecting and previewing PPT or Word files from Online Drive."""

    def __init__(
        self,
        master,
        *,
        kind: str,
        client: DriveLibraryClient,
        on_confirm: Callable[[list[Path]], None],
        on_preview_ppt: Callable[[Path], None] | None = None,
        bucket: str = "songs",
    ) -> None:
        super().__init__(master)
        self._kind = str(kind or "").strip().lower()
        self._bucket = "list" if str(bucket or "").strip().lower() == "list" else "songs"
        self._client = client
        self._on_confirm = on_confirm
        self._on_preview_ppt = on_preview_ppt

        self._all_entries: list[OnlineFileEntry] = []
        self._filtered_entries: list[OnlineFileEntry] = []
        self._selected_ids: set[str] = set()
        self._row_widgets: list[dict[str, Any]] = []

        self._list_gen = 0
        self._preview_gen = 0
        self._active_preview_entry: OnlineFileEntry | None = None
        self._preview_image_ref: ctk.CTkImage | None = None
        self._is_busy = False
        self._ui_queue: queue.SimpleQueue[Callable[[], None]] = queue.SimpleQueue()
        self._closed = False
        self._poll_after_id: str | None = None
        self._search_after_id: str | None = None

        kind_title = "PowerPoint (.pptx)" if self._kind == "ppt" else "Lời Nhạc Word (.docx)"
        self.title(f"Kho Online — {kind_title}")
        self.minsize(820, 540)
        self.configure(fg_color=theme.BG_APP)
        if master is not None:
            try:
                self.transient(master.winfo_toplevel())
            except Exception:
                pass
        theme.center_toplevel_on_parent(self, master, 920, 620)
        self.grab_set()

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self.lbl_preview_image: ctk.CTkLabel | None = None
        self.txt_preview_word: tk.Text | None = None
        self._word_scrollbar: ctk.CTkScrollbar | None = None
        self.btn_preview_all_slides: ctk.CTkButton | None = None

        self._build_top_bar()
        self._build_body()
        self._build_bottom_bar()

        self.bind("<Escape>", lambda _e: self.destroy())
        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.focus_set()

        self._poll_after_id = self.after(20, self._drain_ui_queue)
        self._load_entries()

    def _safe_after(self, callback: Callable[[], None]) -> None:
        """Enqueue a UI update from any thread to be executed on the Tk main thread."""
        if self._closed:
            return
        self._ui_queue.put(callback)

    def _drain_ui_queue(self) -> None:
        """Drain queued UI callbacks on the Tk main thread."""
        self._poll_after_id = None
        if self._closed:
            return
        try:
            if not self.winfo_exists():
                self._closed = True
                return
        except tk.TclError:
            self._closed = True
            return

        while not self._closed:
            try:
                callback = self._ui_queue.get_nowait()
            except queue.Empty:
                break
            try:
                if self.winfo_exists():
                    callback()
            except tk.TclError:
                self._closed = True
                break

        if not self._closed:
            try:
                if self.winfo_exists():
                    self._poll_after_id = self.after(20, self._drain_ui_queue)
            except tk.TclError:
                self._closed = True

    def destroy(self) -> None:
        """Cancel the UI queue poller and close the dialog cleanly."""
        self._closed = True
        if self._poll_after_id is not None:
            after_id = self._poll_after_id
            self._poll_after_id = None
            try:
                self.after_cancel(after_id)
            except Exception:
                pass
        if self._search_after_id is not None:
            search_after_id = self._search_after_id
            self._search_after_id = None
            try:
                self.after_cancel(search_after_id)
            except Exception:
                pass
        self._row_widgets.clear()
        self._preview_image_ref = None
        try:
            self.grab_release()
        except Exception:
            pass
        super().destroy()

    def _build_top_bar(self) -> None:
        self._top_bar = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._top_bar.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 10))
        self._top_bar.grid_columnconfigure(1, weight=1)

        self.seg_bucket = ctk.CTkSegmentedButton(
            self._top_bar,
            values=[BUCKET_LABEL_SONGS, BUCKET_LABEL_LIST],
            font=(theme.FONT_UI, 12, "bold"),
            fg_color=theme.BG_SUBTLE,
            selected_color=theme.BG_SURFACE,
            selected_hover_color=theme.BG_SURFACE,
            unselected_color=theme.BG_SUBTLE,
            unselected_hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=2,
            height=34,
            command=self._on_bucket_changed,
        )
        self.seg_bucket.set(_BUCKET_TO_LABEL[self._bucket])
        self.seg_bucket.grid(row=0, column=0, padx=(12, 8), pady=(10, 6))

        self.entry_search = ctk.CTkEntry(
            self._top_bar,
            placeholder_text="Tìm kiếm bài hát (không phân biệt dấu)...",
            font=(theme.FONT_UI, 12),
            height=34,
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            placeholder_text_color=theme.TEXT_MUTED,
            corner_radius=6,
        )
        self.entry_search.grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=(10, 6))
        # Bind on both inner tk.Entry (via CTkEntry.bind) and outer frame (for event_generate)
        self.entry_search.bind("<KeyRelease>", self._on_search_key_release)
        tk.Frame.bind(self.entry_search, "<KeyRelease>", self._on_search_key_release, add="+")

        self.btn_refresh = ctk.CTkButton(
            self._top_bar,
            text="Làm mới",
            width=92,
            height=34,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            corner_radius=6,
            command=lambda: self._load_entries(force_refresh=True),
        )
        self.btn_refresh.grid(row=0, column=2, padx=(0, 12), pady=(10, 6))

        self.lbl_status = ctk.CTkLabel(
            self._top_bar,
            text="Đang tải danh sách...",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
            anchor="w",
            justify="left",
            wraplength=820,
        )
        self.lbl_status.grid(row=1, column=0, columnspan=3, sticky="ew", padx=12, pady=(0, 8))

    def _build_body(self) -> None:
        self._body = ctk.CTkFrame(self, fg_color="transparent")
        self._body.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 10))
        self._body.grid_columnconfigure(0, weight=55, uniform="online_body")
        self._body.grid_columnconfigure(1, weight=45, uniform="online_body")
        self._body.grid_rowconfigure(0, weight=1)

        # Left column (~55%): scrollable file list
        self._list_card = ctk.CTkFrame(
            self._body,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._list_card.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        self._list_card.grid_columnconfigure(0, weight=1)
        self._list_card.grid_rowconfigure(0, weight=1)

        self._list_scroll = ctk.CTkScrollableFrame(
            self._list_card,
            fg_color=theme.BG_SURFACE,
            scrollbar_button_color=theme.BORDER,
            scrollbar_button_hover_color=theme.TEXT_MUTED,
            corner_radius=theme.RADIUS,
        )
        self._list_scroll.grid(row=0, column=0, sticky="nsew", padx=4, pady=4)
        self._list_scroll.grid_columnconfigure(0, weight=1)
        theme.install_autohide_scrollable_frame_scrollbar(self._list_scroll, orientation="vertical")

        # Right column (~45%): preview pane
        self._preview_card = ctk.CTkFrame(
            self._body,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._preview_card.grid(row=0, column=1, sticky="nsew")
        self._preview_card.grid_columnconfigure(0, weight=1)
        self._preview_card.grid_rowconfigure(1, weight=1)

        self._lbl_preview_title = ctk.CTkLabel(
            self._preview_card,
            text="Xem trước",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
            anchor="w",
        )
        self._lbl_preview_title.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 8))

        if self._kind == "ppt":
            self._preview_stage = ctk.CTkFrame(
                self._preview_card,
                fg_color=theme.BG_SUBTLE,
                border_width=1,
                border_color=theme.BORDER_LIGHT,
                corner_radius=6,
            )
            self._preview_stage.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 10))
            self._preview_stage.grid_columnconfigure(0, weight=1)
            self._preview_stage.grid_rowconfigure(0, weight=1)

            self.lbl_preview_image = ctk.CTkLabel(
                self._preview_stage,
                text="Chọn một bài để xem trước",
                font=(theme.FONT_UI, 12),
                text_color=theme.TEXT_MUTED,
            )
            self.lbl_preview_image.grid(row=0, column=0, padx=10, pady=10)

            self.btn_preview_all_slides = ctk.CTkButton(
                self._preview_card,
                text="Xem tất cả slide",
                height=34,
                font=(theme.FONT_UI, 12),
                fg_color=theme.BG_SUBTLE,
                hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_PRIMARY,
                border_width=1,
                border_color=theme.BORDER,
                corner_radius=6,
                state="disabled",
                command=self._on_preview_all_slides_clicked,
            )
            self.btn_preview_all_slides.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 14))
        else:
            self._word_preview_wrap = ctk.CTkFrame(
                self._preview_card,
                fg_color=theme.BG_EDITOR,
                border_width=1,
                border_color=theme.BORDER_LIGHT,
                corner_radius=6,
            )
            self._word_preview_wrap.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 14))
            self._word_preview_wrap.grid_columnconfigure(0, weight=1)
            self._word_preview_wrap.grid_rowconfigure(0, weight=1)

            self.txt_preview_word = tk.Text(
                self._word_preview_wrap,
                wrap="word",
                font=(theme.FONT_WORD_PREVIEW, 12),
                bg=theme.BG_EDITOR,
                fg=theme.TEXT_PRIMARY,
                insertbackground=theme.TEXT_PRIMARY,
                relief="flat",
                borderwidth=0,
                padx=10,
                pady=10,
                state="normal",
            )
            self.txt_preview_word.insert("1.0", "Chọn một bài để xem trước lời nhạc...")
            self.txt_preview_word.configure(state="disabled")
            self.txt_preview_word.grid(row=0, column=0, sticky="nsew", padx=(4, 0), pady=4)

            self._word_scrollbar = ctk.CTkScrollbar(
                self._word_preview_wrap,
                orientation="vertical",
                command=self.txt_preview_word.yview,
                button_color=theme.BORDER,
                button_hover_color=theme.TEXT_MUTED,
            )
            self._word_scrollbar.grid(row=0, column=1, sticky="ns", padx=(2, 4), pady=4)
            theme.install_autohide_text_scrollbar(self.txt_preview_word, self._word_scrollbar)

    def _build_bottom_bar(self) -> None:
        self._bottom_bar = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._bottom_bar.grid(row=2, column=0, sticky="ew", padx=16, pady=(0, 14))
        self._bottom_bar.grid_columnconfigure(0, weight=1)

        self._lbl_selected_count = ctk.CTkLabel(
            self._bottom_bar,
            text="Đã chọn 0 bài",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_SECONDARY,
            anchor="w",
        )
        self._lbl_selected_count.grid(row=0, column=0, sticky="w", padx=14, pady=10)

        actions = ctk.CTkFrame(self._bottom_bar, fg_color="transparent")
        actions.grid(row=0, column=1, sticky="e", padx=14, pady=8)

        self._btn_cancel = ctk.CTkButton(
            actions,
            text="Hủy",
            width=80,
            height=34,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            corner_radius=6,
            command=self.destroy,
        )
        self._btn_cancel.pack(side="left", padx=(0, 8))

        self.btn_confirm = ctk.CTkButton(
            actions,
            text="Thêm 0 bài đã chọn",
            width=168,
            height=34,
            font=(theme.FONT_UI, 12, "bold"),
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
            corner_radius=6,
            state="disabled",
            command=self._on_confirm_clicked,
        )
        self.btn_confirm.pack(side="left")

    def _on_bucket_changed(self, value: str) -> None:
        new_bucket = _LABEL_TO_BUCKET.get(value, "songs")
        if new_bucket == self._bucket:
            return
        if self._is_busy:
            self.seg_bucket.set(_BUCKET_TO_LABEL[self._bucket])
            return
        self._bucket = new_bucket
        self._selected_ids.clear()
        self._active_preview_entry = None
        self._preview_gen += 1
        self._lbl_preview_title.configure(text="Xem trước")
        if self._kind == "ppt":
            self._set_ppt_preview_image(None, "Chọn một bài để xem trước")
            if self.btn_preview_all_slides is not None:
                self.btn_preview_all_slides.configure(state="disabled")
        else:
            self._set_word_preview_text("Chọn một bài để xem trước lời nhạc...")
        self._update_selection_ui()
        self._load_entries()

    def _load_entries(self, *, force_refresh: bool = False) -> None:
        self._list_gen += 1
        gen = self._list_gen
        bucket = self._bucket

        if not force_refresh:
            cached = self._client.get_cached_list(self._kind, bucket=bucket)
            if cached is not None:
                self._on_entries_loaded(gen, cached)
                return

        self.btn_refresh.configure(state="disabled")
        self.lbl_status.configure(text="Đang tải danh sách...", text_color=theme.TEXT_SECONDARY)

        def _worker() -> None:
            try:
                entries = self._client.list_files(self._kind, bucket=bucket)
            except Exception as exc:
                err_msg = str(exc) or "Không thể tải danh sách file online."
                self._safe_after(lambda: self._on_entries_error(gen, err_msg))
                return
            self._safe_after(lambda: self._on_entries_loaded(gen, entries))

        threading.Thread(target=_worker, daemon=True).start()

    def _silent_refresh_after_deleted(self) -> None:
        """Refresh disk cache and visible list once in background without overwriting error status."""
        bucket = self._bucket
        gen = self._list_gen

        def _worker() -> None:
            try:
                entries = self._client.list_files(self._kind, bucket=bucket)
            except Exception:
                return

            def _apply_silently() -> None:
                if self._closed or not self.winfo_exists() or gen != self._list_gen or bucket != self._bucket:
                    return
                self._all_entries = list(entries)
                valid_ids = {e.id for e in self._all_entries}
                self._selected_ids.intersection_update(valid_ids)
                query = self.entry_search.get().strip()
                self._filtered_entries = self._client.search_files(self._all_entries, query)
                self._render_rows()
                self._update_selection_ui()

            self._safe_after(_apply_silently)

        threading.Thread(target=_worker, daemon=True).start()

    def _on_entries_loaded(self, gen: int, entries: list[OnlineFileEntry]) -> None:
        if gen != self._list_gen:
            return
        self._all_entries = list(entries)
        valid_ids = {e.id for e in self._all_entries}
        self._selected_ids.intersection_update(valid_ids)
        self.btn_refresh.configure(state="normal")
        self._apply_filter()
        self._update_selection_ui()

    def _on_entries_error(self, gen: int, err_msg: str) -> None:
        if gen != self._list_gen:
            return
        self.btn_refresh.configure(state="normal")
        self.lbl_status.configure(text=f"Lỗi: {err_msg}", text_color=theme.DANGER)

    def _on_search_key_release(self, _event=None) -> None:
        if self._search_after_id is not None:
            try:
                self.after_cancel(self._search_after_id)
            except Exception:
                pass
            self._search_after_id = None
        if not self._closed:
            self._search_after_id = self.after(200, self._run_debounced_filter)

    def _run_debounced_filter(self) -> None:
        self._search_after_id = None
        if self._closed or not self.winfo_exists():
            return
        self._apply_filter()

    def _apply_filter(self) -> None:
        query = self.entry_search.get().strip()
        self._filtered_entries = self._client.search_files(self._all_entries, query)
        self._render_rows()
        total = len(self._all_entries)
        shown = len(self._filtered_entries)
        if query:
            self.lbl_status.configure(
                text=f"Hiển thị {shown}/{total} bài",
                text_color=theme.TEXT_SECONDARY,
            )
        else:
            self.lbl_status.configure(
                text=f"Có {total} bài trên Kho Online",
                text_color=theme.TEXT_SECONDARY,
            )

    def _render_rows(self) -> None:
        with theme.suspend_scrollbar_autohide(self):
            self._render_rows_inner()

    def _render_rows_inner(self) -> None:
        for child in self._list_scroll.winfo_children():
            child.destroy()
        self._row_widgets.clear()

        if not self._filtered_entries:
            empty_lbl = ctk.CTkLabel(
                self._list_scroll,
                text="Không tìm thấy bài hát phù hợp.",
                font=(theme.FONT_UI, 12),
                text_color=theme.TEXT_MUTED,
            )
            empty_lbl.grid(row=0, column=0, sticky="ew", padx=12, pady=24)
            return

        active_id = self._active_preview_entry.id if self._active_preview_entry else None
        font_name = (theme.FONT_UI, 10, "bold")
        font_meta = (theme.FONT_UI, 9)

        for idx, entry in enumerate(self._filtered_entries):
            is_active = entry.id == active_id
            row_bg = theme.BG_SELECTED if is_active else theme.BG_SUBTLE
            border_col = theme.ACCENT if is_active else theme.BORDER_LIGHT

            row_frame = tk.Frame(
                self._list_scroll,
                bg=row_bg,
                highlightthickness=1,
                highlightbackground=border_col,
                highlightcolor=border_col,
                cursor="hand2",
            )
            row_frame.grid(row=idx, column=0, sticky="ew", padx=6, pady=(0, 5))
            row_frame.grid_columnconfigure(1, weight=1)

            var = tk.BooleanVar(value=entry.id in self._selected_ids)
            cb = _LightCheckbox(
                row_frame,
                variable=var,
                command=lambda eid=entry.id, v=var: self._on_row_toggle(eid, v),
            )
            cb.grid(row=0, column=0, rowspan=2, padx=(10, 8), pady=8, sticky="w")

            lbl_name = tk.Label(
                row_frame,
                text=entry.name,
                font=font_name,
                bg=row_bg,
                fg=theme.TEXT_PRIMARY,
                anchor="w",
                cursor="hand2",
            )
            lbl_name.grid(row=0, column=1, sticky="ew", padx=(0, 10), pady=(5, 0))

            size_str = _format_file_size(entry.size)
            date_str = _format_modified_date(entry.modified_time)
            meta_text = f"{size_str}  •  {date_str}" if date_str else size_str
            lbl_meta = tk.Label(
                row_frame,
                text=meta_text,
                font=font_meta,
                bg=row_bg,
                fg=theme.TEXT_MUTED,
                anchor="w",
                cursor="hand2",
            )
            lbl_meta.grid(row=1, column=1, sticky="ew", padx=(0, 10), pady=(0, 5))

            def _make_click(target_entry: OnlineFileEntry):
                return lambda _e: self._select_preview_entry(target_entry)

            def _make_double_click(target_cb: _LightCheckbox):
                return lambda _e: target_cb.toggle()

            click_handler = _make_click(entry)
            dbl_handler = _make_double_click(cb)
            for widget in (row_frame, lbl_name, lbl_meta):
                widget.bind("<Button-1>", click_handler)
                widget.bind("<Double-Button-1>", dbl_handler)

            self._row_widgets.append(
                {
                    "entry": entry,
                    "frame": row_frame,
                    "checkbox": cb,
                    "var": var,
                    "lbl_name": lbl_name,
                    "lbl_meta": lbl_meta,
                }
            )

    def _on_row_toggle(self, entry_id: str, var: tk.BooleanVar) -> None:
        if var.get():
            self._selected_ids.add(entry_id)
        else:
            self._selected_ids.discard(entry_id)
        self._update_selection_ui()

    def _update_selection_ui(self) -> None:
        count = len(self._selected_ids)
        self._lbl_selected_count.configure(text=f"Đã chọn {count} bài")
        self.btn_confirm.configure(
            text=f"Thêm {count} bài đã chọn",
            state="normal" if (count > 0 and not self._is_busy) else "disabled",
        )

    def _highlight_active_row(self) -> None:
        active_id = self._active_preview_entry.id if self._active_preview_entry else None
        for row in self._row_widgets:
            is_active = row["entry"].id == active_id
            row_bg = theme.BG_SELECTED if is_active else theme.BG_SUBTLE
            border_col = theme.ACCENT if is_active else theme.BORDER_LIGHT
            row["frame"].configure(bg=row_bg, highlightbackground=border_col, highlightcolor=border_col)
            row["lbl_name"].configure(bg=row_bg)
            row["lbl_meta"].configure(bg=row_bg)

    def _set_ppt_preview_image(self, image: ctk.CTkImage | None, placeholder: str = "") -> None:
        if self.lbl_preview_image is None:
            return
        previous = self._preview_image_ref
        # Clear Tcl image option first before releasing previous CTkImage reference
        self.lbl_preview_image.configure(image="")
        if image is None:
            self.lbl_preview_image.configure(text=placeholder)
        else:
            self.lbl_preview_image.configure(image=image, text="")
        self._preview_image_ref = image
        del previous

    def _set_word_preview_text(self, text: str) -> None:
        if self.txt_preview_word is None:
            return
        self.txt_preview_word.configure(state="normal")
        self.txt_preview_word.delete("1.0", "end")
        self.txt_preview_word.insert("1.0", text)
        self.txt_preview_word.configure(state="disabled")

    def _select_preview_entry(self, entry: OnlineFileEntry) -> None:
        self._active_preview_entry = entry
        self._highlight_active_row()
        self._lbl_preview_title.configure(text=entry.name)

        self._preview_gen += 1
        gen = self._preview_gen

        if self._kind == "ppt":
            self._set_ppt_preview_image(None, "Đang tải ảnh xem trước...")
            if self.btn_preview_all_slides is not None:
                can_preview_all = self._on_preview_ppt is not None and not self._is_busy
                self.btn_preview_all_slides.configure(state="normal" if can_preview_all else "disabled")

            def _thumb_worker() -> None:
                try:
                    thumb_path = self._client.get_thumbnail_path(entry)
                except Exception:
                    thumb_path = None
                self._safe_after(lambda: self._on_ppt_thumb_loaded(gen, thumb_path))

            threading.Thread(target=_thumb_worker, daemon=True).start()
        else:
            self._set_word_preview_text("Đang tải nội dung bài hát...")

            def _word_worker() -> None:
                try:
                    cached_path = self._client.download_file(entry)
                    preview_text = _format_docx_preview_text(cached_path)
                except Exception as exc:
                    preview_text = f"Không thể xem trước file Word: {exc}"
                self._safe_after(lambda: self._on_word_preview_loaded(gen, preview_text))

            threading.Thread(target=_word_worker, daemon=True).start()

    def _on_ppt_thumb_loaded(self, gen: int, thumb_path: Path | None) -> None:
        if gen != self._preview_gen:
            return
        if thumb_path is None or not thumb_path.is_file():
            self._set_ppt_preview_image(None, "Không có ảnh xem trước cho file này.")
            return
        try:
            img = _load_ctk_image(thumb_path, _PREVIEW_THUMB_W, _PREVIEW_THUMB_H)
        except Exception:
            self._set_ppt_preview_image(None, "Không thể hiển thị ảnh xem trước.")
            return
        self._set_ppt_preview_image(img, "")

    def _on_word_preview_loaded(self, gen: int, preview_text: str) -> None:
        if gen != self._preview_gen:
            return
        self._set_word_preview_text(preview_text)

    def _on_preview_all_slides_clicked(self) -> None:
        entry = self._active_preview_entry
        if entry is None or self._on_preview_ppt is None or self._is_busy:
            return
        gen = self._preview_gen
        if self.btn_preview_all_slides is not None:
            self.btn_preview_all_slides.configure(state="disabled")
        self.lbl_status.configure(
            text=f"Đang tải {entry.name} để xem tất cả slide...",
            text_color=theme.TEXT_SECONDARY,
        )

        def _worker() -> None:
            try:
                cached_path = self._client.download_file(entry)
            except Exception as exc:
                err = str(exc) or "Không thể tải file PowerPoint."
                self._safe_after(lambda: self._on_preview_all_error(gen, err))
                return
            self._safe_after(lambda: self._on_preview_all_ready(gen, cached_path))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_preview_all_ready(self, gen: int, cached_path: Path) -> None:
        if (
            self.btn_preview_all_slides is not None
            and not self._is_busy
            and self._active_preview_entry is not None
            and self._on_preview_ppt is not None
        ):
            self.btn_preview_all_slides.configure(state="normal")
        if gen != self._preview_gen:
            return
        self.lbl_status.configure(text=f"Đã tải {cached_path.name}", text_color=theme.TEXT_SECONDARY)
        if self._on_preview_ppt is not None:
            try:
                self.grab_release()
            except Exception:
                pass
            self._on_preview_ppt(cached_path)

    def _on_preview_all_error(self, gen: int, err: str) -> None:
        if (
            self.btn_preview_all_slides is not None
            and not self._is_busy
            and self._active_preview_entry is not None
            and self._on_preview_ppt is not None
        ):
            self.btn_preview_all_slides.configure(state="normal")
        if gen != self._preview_gen:
            return
        self.lbl_status.configure(text=f"Lỗi tải xem trước: {err}", text_color=theme.DANGER)

    def _on_confirm_clicked(self) -> None:
        if self._is_busy or not self._selected_ids:
            return
        selected_entries = [e for e in self._all_entries if e.id in self._selected_ids]
        if not selected_entries:
            return

        self._is_busy = True
        self.btn_confirm.configure(state="disabled")
        self.btn_refresh.configure(state="disabled")
        if self.btn_preview_all_slides is not None:
            self.btn_preview_all_slides.configure(state="disabled")
        self.lbl_status.configure(
            text=f"Đang tải {len(selected_entries)} bài...",
            text_color=theme.ACCENT,
        )

        def _download_worker() -> None:
            try:
                paths = self._client.download_files_parallel(selected_entries)
            except Exception as exc:
                err = str(exc) or "Không thể tải file từ Kho Online."
                self._safe_after(lambda: self._on_confirm_error(err))
                return
            self._safe_after(lambda: self._on_confirm_success(paths))

        threading.Thread(target=_download_worker, daemon=True).start()

    def _on_confirm_success(self, paths: list[Path]) -> None:
        self._is_busy = False
        try:
            self._on_confirm(paths)
        finally:
            try:
                self.grab_release()
            except Exception:
                pass
            if self.winfo_exists():
                self.destroy()

    def _on_confirm_error(self, err: str) -> None:
        self._is_busy = False
        self.btn_refresh.configure(state="normal")
        self._update_selection_ui()
        if (
            self.btn_preview_all_slides is not None
            and self._active_preview_entry is not None
            and self._on_preview_ppt is not None
        ):
            self.btn_preview_all_slides.configure(state="normal")
        self.lbl_status.configure(text=f"Lỗi tải file: {err}", text_color=theme.DANGER)
        if is_deleted_online_error(err):
            self._silent_refresh_after_deleted()

    def apply_theme(self) -> None:
        """Retheme an open OnlineLibraryDialog in-place to match the active theme."""
        if not self.winfo_exists():
            return
        self.configure(fg_color=theme.BG_APP)
        for frame in (self._top_bar, self._list_card, self._preview_card, self._bottom_bar):
            frame.configure(fg_color=theme.BG_SURFACE, border_color=theme.BORDER_LIGHT)

        theme.sync_segmented_button_theme(self.seg_bucket)
        self.entry_search.configure(
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            placeholder_text_color=theme.TEXT_MUTED,
        )
        for btn in (self.btn_refresh, self._btn_cancel):
            btn.configure(
                fg_color=theme.BG_SUBTLE,
                hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_PRIMARY,
                border_color=theme.BORDER,
            )
        self.btn_confirm.configure(
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
        )
        self.lbl_status.configure(text_color=theme.TEXT_SECONDARY)
        self._lbl_selected_count.configure(text_color=theme.TEXT_SECONDARY)
        self._lbl_preview_title.configure(text_color=theme.TEXT_PRIMARY)

        theme.sync_scrollable_frame_theme(
            self._list_scroll, fg_color=theme.BG_SURFACE, border_color=None
        )

        active_id = self._active_preview_entry.id if self._active_preview_entry else None
        for row in self._row_widgets:
            is_active = row["entry"].id == active_id
            row_bg = theme.BG_SELECTED if is_active else theme.BG_SUBTLE
            border_col = theme.ACCENT if is_active else theme.BORDER_LIGHT
            row["frame"].configure(bg=row_bg, highlightbackground=border_col, highlightcolor=border_col)
            row["checkbox"].sync_visual()
            row["lbl_name"].configure(bg=row_bg, fg=theme.TEXT_PRIMARY)
            row["lbl_meta"].configure(bg=row_bg, fg=theme.TEXT_MUTED)

        if self._kind == "ppt":
            self._preview_stage.configure(
                fg_color=theme.BG_SUBTLE, border_color=theme.BORDER_LIGHT
            )
            if self.lbl_preview_image is not None:
                self.lbl_preview_image.configure(text_color=theme.TEXT_MUTED)
            if self.btn_preview_all_slides is not None:
                self.btn_preview_all_slides.configure(
                    fg_color=theme.BG_SUBTLE,
                    hover_color=theme.BG_HOVER,
                    text_color=theme.TEXT_PRIMARY,
                    border_color=theme.BORDER,
                )
        else:
            self._word_preview_wrap.configure(
                fg_color=theme.BG_EDITOR, border_color=theme.BORDER_LIGHT
            )
            if self.txt_preview_word is not None:
                self.txt_preview_word.configure(
                    bg=theme.BG_EDITOR,
                    fg=theme.TEXT_PRIMARY,
                    insertbackground=theme.TEXT_PRIMARY,
                )
            if self._word_scrollbar is not None:
                self._word_scrollbar.configure(
                    button_color=theme.BORDER,
                    button_hover_color=theme.TEXT_MUTED,
                )
