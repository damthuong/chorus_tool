"""Main desktop application window combining PowerPoint Merger & Word Exporter tabs."""

from __future__ import annotations

import ctypes
import os
import queue
import sys
import threading
import webbrowser
import tkinter as tk
from dataclasses import replace
from pathlib import Path
from tkinter import filedialog, messagebox
from typing import Callable

import customtkinter as ctk

from core.drive_library import DriveLibraryClient, OnlinePingResult
from core.song_search import SongSearchIndex
from core.ppt_worker import shutdown_ppt_worker
from core.updater import (
    UpdateApplyResult,
    UpdateCheckResult,
    check_for_updates,
    load_app_config,
    update_to_latest,
)
from core.user_settings import (
    DEFAULT_WORSHIP_ROOT,
    UserSettings,
    load_user_settings,
    resolve_existing_dir,
    resolve_local_bucket_dir,
    resolve_worship_root,
    save_user_settings,
)
from ui import dpi_scaling, theme, transition_overlay
from ui.chord_tab import ChordWordTab
from ui.ppt_tab import PowerPointMergeTab
from ui.slide_tab import SongSlideTab

TAB_WORD = "Lời Nhạc (Word)"
TAB_SLIDE = "Tạo Slide"
TAB_MERGE = "Ghép Slide"


def _resolve_asset_path(filename: str) -> Path | None:
    """Locate bundled asset in PyInstaller _MEIPASS or source project assets/ directory."""
    candidates: list[Path] = []
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(Path(meipass) / "assets" / filename)
    candidates.append(Path(__file__).resolve().parent.parent / "assets" / filename)
    for path in candidates:
        if path.is_file():
            return path
    return None


class SettingsDialog(ctk.CTkToplevel):
    """Compact settings dialog for Worship root folder, Slide templates, and Online Drive library."""

    def __init__(
        self,
        master,
        current: UserSettings,
        on_save: Callable[[UserSettings], None],
        *,
        default_online_url: str = "",
    ) -> None:
        super().__init__(master)
        self.title("Cài đặt thư mục mặc định")
        self.resizable(False, False)
        self.configure(fg_color=theme.BG_APP)
        self.transient(master.winfo_toplevel())
        theme.center_toplevel_on_parent(self, master, 640, 470)
        self.grab_set()

        self._current = current
        self._on_save = on_save
        self._default_online_url = str(default_online_url or "").strip()
        self._closed = False
        self._ui_queue: queue.SimpleQueue[Callable[[], None]] = queue.SimpleQueue()
        self._poll_after_id: str | None = None
        self._ping_gen = 0
        self._pin_visible = False
        self.protocol("WM_DELETE_WINDOW", self.destroy)

        card = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        card.pack(fill="both", expand=True, padx=16, pady=14)
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(8, weight=1)

        self._btn_cfg = {
            "font": (theme.FONT_UI, 12),
            "fg_color": theme.BG_SUBTLE,
            "hover_color": theme.BG_HOVER,
            "text_color": theme.TEXT_PRIMARY,
            "border_width": 1,
            "border_color": theme.BORDER,
            "height": 34,
            "corner_radius": 6,
        }

        self.entry_worship_dir = self._add_dir_row(
            card,
            row_start=0,
            label="1. Thư mục gốc (Worship) — chứa Word/{Songs,List} & Powerpoint/{Songs,List}:",
            placeholder=f"Mặc định ({DEFAULT_WORSHIP_ROOT})",
            initial_value=current.worship_root_dir,
            browse_title="Chọn thư mục gốc Worship",
        )
        self.entry_tpl_dir = self._add_dir_row(
            card,
            row_start=2,
            label="2. Thư mục chứa mẫu nền Slide — Tab Tạo Slide:",
            placeholder="Mặc định (theo Powerpoint/Songs trong thư mục Worship)",
            initial_value=current.slide_template_dir,
            browse_title="Chọn thư mục chứa các file PowerPoint mẫu nền",
        )

        ctk.CTkLabel(
            card,
            text="3. Kho Online (Google Drive — tùy chọn):",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_PRIMARY,
        ).grid(row=4, column=0, sticky="w", padx=16, pady=(4, 4))

        url_row = ctk.CTkFrame(card, fg_color="transparent")
        url_row.grid(row=5, column=0, sticky="ew", padx=16, pady=(0, 6))
        url_row.grid_columnconfigure(0, weight=1)

        url_placeholder = (
            "Mặc định từ app_config.json (để trống để dùng kho chung)"
            if self._default_online_url
            else "Link Google Apps Script Web App (https://script.google.com/...)"
        )
        self.entry_online_url = ctk.CTkEntry(
            url_row,
            placeholder_text=url_placeholder,
            placeholder_text_color=theme.TEXT_MUTED,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            height=34,
            corner_radius=6,
        )
        if current.online_library_url:
            self.entry_online_url.insert(0, current.online_library_url)
        self.entry_online_url.grid(row=0, column=0, sticky="ew")

        pin_row = ctk.CTkFrame(card, fg_color="transparent")
        pin_row.grid(row=6, column=0, sticky="ew", padx=16, pady=(0, 6))
        pin_row.grid_columnconfigure(0, weight=1)

        self.entry_online_pin = ctk.CTkEntry(
            pin_row,
            show="•",
            placeholder_text="Mã ghi file (PIN)",
            placeholder_text_color=theme.TEXT_MUTED,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            height=34,
            corner_radius=6,
        )
        if current.online_library_pin:
            self.entry_online_pin.insert(0, current.online_library_pin)
        self.entry_online_pin.grid(row=0, column=0, sticky="ew", padx=(0, 6))

        self.btn_toggle_pin = ctk.CTkButton(
            pin_row,
            text="Hiện",
            width=64,
            command=self._toggle_pin_visibility,
            **self._btn_cfg,
        )
        self.btn_toggle_pin.grid(row=0, column=1, padx=(0, 6))

        self.btn_test_online = ctk.CTkButton(
            pin_row,
            text="Kiểm tra kết nối",
            width=130,
            command=self._test_online_connection,
            **self._btn_cfg,
        )
        self.btn_test_online.grid(row=0, column=2)

        self.lbl_online_status = ctk.CTkLabel(
            card,
            text="",
            font=(theme.FONT_UI, 11),
            text_color=theme.TEXT_SECONDARY,
            anchor="w",
            justify="left",
            wraplength=568,
        )
        self.lbl_online_status.grid(row=7, column=0, sticky="ew", padx=16, pady=(0, 4))

        ctk.CTkLabel(
            card,
            text="Cài đặt và mã PIN được lưu cục bộ trong AppData (không bị mất khi cập nhật phiên bản mới).",
            font=(theme.FONT_UI, 11),
            text_color=theme.TEXT_MUTED,
            anchor="w",
            justify="left",
            wraplength=568,
        ).grid(row=8, column=0, sticky="sw", padx=16, pady=(2, 6))

        footer = ctk.CTkFrame(card, fg_color="transparent")
        footer.grid(row=9, column=0, sticky="e", padx=16, pady=(4, 14))

        ctk.CTkButton(footer, text="Hủy", width=80, command=self.destroy, **self._btn_cfg).pack(
            side="left", padx=(0, 8)
        )
        ctk.CTkButton(
            footer,
            text="Lưu cài đặt",
            width=116,
            height=34,
            font=(theme.FONT_UI, 12, "bold"),
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
            corner_radius=6,
            command=self._save,
        ).pack(side="left")

        self.bind("<Escape>", lambda _e: self.destroy())
        self.bind("<Return>", lambda _e: self._save())
        self.focus_set()
        self._poll_after_id = self.after(20, self._drain_ui_queue)

    def _add_dir_row(
        self,
        parent: ctk.CTkFrame,
        *,
        row_start: int,
        label: str,
        placeholder: str,
        initial_value: str,
        browse_title: str,
    ) -> ctk.CTkEntry:
        top_pad = 14 if row_start == 0 else 4
        ctk.CTkLabel(
            parent,
            text=label,
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_PRIMARY,
        ).grid(row=row_start, column=0, sticky="w", padx=16, pady=(top_pad, 4))

        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.grid(row=row_start + 1, column=0, sticky="ew", padx=16, pady=(0, 8))
        row.grid_columnconfigure(0, weight=1)

        entry = ctk.CTkEntry(
            row,
            placeholder_text=placeholder,
            placeholder_text_color=theme.TEXT_MUTED,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            height=34,
            corner_radius=6,
        )
        if initial_value:
            entry.insert(0, initial_value)
        entry.grid(row=0, column=0, sticky="ew", padx=(0, 6))

        ctk.CTkButton(
            row,
            text="Chọn...",
            width=72,
            command=lambda e=entry, t=browse_title: self._browse_dir(e, t),
            **self._btn_cfg,
        ).grid(row=0, column=1, padx=(0, 6))
        ctk.CTkButton(
            row,
            text="Mặc định",
            width=78,
            command=lambda e=entry: self._clear_entry(e),
            **self._btn_cfg,
        ).grid(row=0, column=2)
        return entry

    def _clear_entry(self, entry: ctk.CTkEntry) -> None:
        entry.delete(0, "end")

    def _browse_dir(self, entry: ctk.CTkEntry, title: str) -> None:
        current = entry.get().strip()
        initial = current if (current and Path(current).is_dir()) else str(Path.home())
        chosen = filedialog.askdirectory(parent=self, title=title, initialdir=initial)
        if chosen:
            entry.delete(0, "end")
            entry.insert(0, str(Path(chosen)))

    def _validate_dir_input(self, raw: str, label: str) -> str | None:
        cleaned = raw.strip()
        if not cleaned:
            return ""
        candidate = Path(cleaned).expanduser()
        if candidate.is_dir():
            return str(candidate)
        create = messagebox.askyesno(
            "Thư mục chưa tồn tại",
            f"Thư mục {label} chưa tồn tại:\n{candidate}\n\nBạn có muốn tạo mới thư mục này không?",
            parent=self,
        )
        if not create:
            return None
        try:
            candidate.mkdir(parents=True, exist_ok=True)
            return str(candidate)
        except OSError as exc:
            messagebox.showerror("Không thể tạo thư mục", str(exc), parent=self)
            return None

    def _safe_after(self, callback: Callable[[], None]) -> None:
        """Enqueue a UI callback from a worker thread for the Tk main-thread poller."""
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
        """Cancel the UI queue poller and close the settings dialog cleanly."""
        self._closed = True
        if self._poll_after_id is not None:
            after_id = self._poll_after_id
            self._poll_after_id = None
            try:
                self.after_cancel(after_id)
            except Exception:
                pass
        try:
            self.grab_release()
        except Exception:
            pass
        super().destroy()

    def _toggle_pin_visibility(self) -> None:
        self._pin_visible = not self._pin_visible
        self.entry_online_pin.configure(show="" if self._pin_visible else "•")
        self.btn_toggle_pin.configure(text="Ẩn" if self._pin_visible else "Hiện")

    def _test_online_connection(self) -> None:
        url = self.entry_online_url.get().strip() or self._default_online_url
        pin = self.entry_online_pin.get().strip()
        if not url:
            self.lbl_online_status.configure(
                text="Vui lòng nhập đường dẫn Web App (URL).",
                text_color=theme.WARNING,
            )
            return

        self._ping_gen += 1
        gen = self._ping_gen
        self.btn_test_online.configure(state="disabled", text="Đang kiểm tra...")
        self.lbl_online_status.configure(
            text="Đang kết nối tới Kho Online...",
            text_color=theme.TEXT_SECONDARY,
        )

        def _worker() -> None:
            try:
                client = DriveLibraryClient(url, pin)
                ping_res = client.ping()
                if not ping_res.ok:
                    result = ping_res
                elif not pin:
                    result = OnlinePingResult(
                        ok=True,
                        word_count=ping_res.word_count,
                        ppt_count=ping_res.ppt_count,
                        message="Chưa nhập mã PIN nên chưa kiểm tra quyền ghi.",
                        pin_status="empty",
                    )
                else:
                    pin_res = client.verify_pin()
                    result = OnlinePingResult(
                        ok=True,
                        word_count=ping_res.word_count,
                        ppt_count=ping_res.ppt_count,
                        message=pin_res.message,
                        pin_status=pin_res.status,
                    )
            except Exception as exc:
                result = OnlinePingResult(
                    ok=False,
                    message=f"Không thể kết nối tới Kho Online ({exc}).",
                )
            self._safe_after(lambda: self._on_ping_done(gen, result))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_ping_done(self, gen: int, result: OnlinePingResult) -> None:
        if gen != self._ping_gen or self._closed:
            return
        self.btn_test_online.configure(state="normal", text="Kiểm tra kết nối")
        if not result.ok:
            self.lbl_online_status.configure(
                text=result.message or "Kết nối thất bại.",
                text_color=theme.DANGER,
            )
            return

        counts_text = f"{result.word_count} file Word và {result.ppt_count} file PPT"
        if result.pin_status == "ok":
            self.lbl_online_status.configure(
                text=f"Kết nối & mã PIN hợp lệ! Hiện có {counts_text} (sẵn sàng tải lên).",
                text_color=theme.SUCCESS,
            )
        elif result.pin_status == "empty":
            self.lbl_online_status.configure(
                text=f"Kết nối đọc OK ({counts_text}) — chưa nhập mã PIN nên chưa kiểm tra quyền ghi.",
                text_color=theme.WARNING,
            )
        elif result.pin_status == "unsupported":
            self.lbl_online_status.configure(
                text=(
                    f"Kết nối đọc OK ({counts_text}), nhưng Apps Script chưa cập nhật "
                    "hỗ trợ kiểm tra mã PIN (verify_pin)."
                ),
                text_color=theme.WARNING,
            )
        elif result.pin_status in ("invalid_pin", "pin_not_configured", "rate_limited", "error"):
            detail = result.message or "Mã ghi file (PIN) không hợp lệ."
            self.lbl_online_status.configure(
                text=f"Kết nối đọc OK ({counts_text}), nhưng lỗi quyền ghi: {detail}",
                text_color=theme.DANGER,
            )
        else:
            self.lbl_online_status.configure(
                text=f"Kết nối thành công! Hiện có {counts_text}.",
                text_color=theme.SUCCESS,
            )

    def _save(self) -> None:
        worship_dir = self._validate_dir_input(self.entry_worship_dir.get(), "gốc Worship")
        if worship_dir is None:
            return
        tpl_dir = self._validate_dir_input(self.entry_tpl_dir.get(), "chứa mẫu nền Slide")
        if tpl_dir is None:
            return
        self._on_save(
            UserSettings(
                worship_root_dir=worship_dir,
                slide_template_dir=tpl_dir,
                theme_id=self._current.theme_id,
                online_library_url=self.entry_online_url.get().strip(),
                online_library_pin=self.entry_online_pin.get().strip(),
            )
        )
        self.destroy()


class ToolSlideApp(ctk.CTk):
    """Root application window with clean equal-edge layout, 3 themes, and 2-tab switcher."""

    def __init__(
        self,
        initial_settings: UserSettings | None = None,
        *,
        auto_update: bool = True,
        persist_settings: bool = True,
        lazy_tabs: bool = True,
        apply_os_chrome: bool = True,
        auto_render_templates: bool = True,
        smooth_transitions: bool = True,
        preload_search_index: bool = True,
    ) -> None:
        self._app_config = load_app_config()
        self._persist_settings: bool = bool(persist_settings)
        self._apply_os_chrome: bool = bool(apply_os_chrome)
        self._auto_render_templates: bool = bool(auto_render_templates)
        self._smooth_transitions: bool = bool(smooth_transitions)
        self._preload_search_index: bool = bool(preload_search_index)
        self._overlay_holder: dict = {"current": None}
        self._initialized: bool = False
        dpi_scaling.configure_system_dpi_awareness()
        if initial_settings is not None:
            self._user_settings = initial_settings
        else:
            self._user_settings = load_user_settings() if self._persist_settings else UserSettings()
        theme.apply_theme(self._user_settings.theme_id)
        ctk.set_appearance_mode(theme.APPEARANCE_MODE)

        if sys.platform == "win32" and self._apply_os_chrome:
            try:
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("ToolSlide.DesktopApp")
            except Exception:
                pass

        super().__init__()
        self._app_icon_photo: tk.PhotoImage | None = None
        self._apply_app_icon()
        self._settings_dialog: SettingsDialog | None = None
        self._latest_update_result: UpdateCheckResult | None = None
        self._checking_update = False
        self._applying_update = False
        self._closed = False
        self._ui_queue: queue.SimpleQueue[Callable[[], None]] = queue.SimpleQueue()
        self._poll_after_id: str | None = None
        self._current_tab_name = TAB_WORD
        self._dirty_theme_tabs: set[str] = set()
        self._lazy_theme_tabs: bool = bool(lazy_tabs)
        self._secondary_tabs_built = False
        self.slide_tab: SongSlideTab | None = None
        self.ppt_tab: PowerPointMergeTab | None = None
        self.header_frame: ctk.CTkFrame | None = None
        self.song_search_index = SongSearchIndex(
            worship_root=resolve_worship_root(self._user_settings.worship_root_dir),
            online_url=self._effective_online_url(),
            online_pin=self._user_settings.online_library_pin,
        )

        self.title(f"{self._app_config.app_name} v{self._app_config.app_version}")
        self.geometry("1160x760")
        self.minsize(980, 640)
        self.configure(fg_color=theme.BG_APP)
        self.protocol("WM_DELETE_WINDOW", self._close_app)

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._build_header()
        self._build_content_area(defer_secondary_tabs=bool(lazy_tabs))
        self._switch_tab(self._current_tab_name)
        self._apply_windows_titlebar_mode(theme.APPEARANCE_MODE == "dark")
        self._initialized = True
        self._poll_after_id = self.after(25, self._drain_ui_queue)

        if lazy_tabs:
            self.after(250, self._ensure_secondary_tabs_built)

        if self._preload_search_index:
            self.after(500, self._preload_online_song_index)

        if self._app_config.auto_check_update and auto_update:
            self.after(600, lambda: self._start_update_check(silent=True))

    def _preload_online_song_index(self) -> None:
        if self._closed or not self.winfo_exists():
            return

        def _notify_badges() -> None:
            self._safe_after(self._refresh_all_existence_badges)

        for kind in ("word", "ppt"):
            for bucket in ("songs", "list"):
                self.song_search_index.refresh_online_async(
                    kind, bucket=bucket, on_updated=_notify_badges
                )

    def _refresh_all_existence_badges(self) -> None:
        for tab in (getattr(self, "chord_tab", None), self.slide_tab, self.ppt_tab):
            if tab is not None and hasattr(tab, "refresh_existence_badge"):
                tab.refresh_existence_badge()

    def _apply_app_icon(self) -> None:
        """Apply unified ToolSlide icon to main window, taskbar, and all child dialogs."""
        ico_path = _resolve_asset_path("app_icon.ico")
        png_path = _resolve_asset_path("app_icon.png")
        if sys.platform == "win32" and ico_path is not None:
            try:
                self.iconbitmap(default=str(ico_path))
                self._iconbitmap_method_called = True
            except Exception:
                pass
        if png_path is not None:
            try:
                self._app_icon_photo = tk.PhotoImage(file=str(png_path))
                self.iconphoto(True, self._app_icon_photo)
            except Exception:
                pass

    def _build_header(self) -> None:
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=theme.EDGE_PAD, pady=(14, 10))
        header.grid_columnconfigure(0, weight=1)
        self.header_frame = header

        title_row = ctk.CTkFrame(header, fg_color="transparent")
        title_row.grid(row=0, column=0, sticky="w")

        self.lbl_app_title = ctk.CTkLabel(
            title_row,
            text=self._app_config.app_name,
            font=(theme.FONT_UI, 18, "bold"),
            text_color=theme.TEXT_PRIMARY,
        )
        self.lbl_app_title.pack(side="left")

        self.btn_version_badge = ctk.CTkButton(
            title_row,
            text=f"v{self._app_config.app_version}",
            height=26,
            width=66,
            font=(theme.FONT_UI, 11, "bold"),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            corner_radius=13,
            command=self._on_version_badge_click,
        )
        self.btn_version_badge.pack(side="left", padx=(10, 0))

        self.opt_theme = ctk.CTkOptionMenu(
            title_row,
            values=[theme.THEME_LABELS[k] for k in theme.THEME_ORDER],
            height=26,
            width=132,
            font=(theme.FONT_UI, 11),
            fg_color=theme.BG_SUBTLE,
            button_color=theme.BORDER,
            button_hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            dropdown_fg_color=theme.BG_SURFACE,
            dropdown_hover_color=theme.BG_HOVER,
            dropdown_text_color=theme.TEXT_PRIMARY,
            corner_radius=8,
            command=self._on_theme_selected,
        )
        self.opt_theme.set(theme.THEME_LABELS[theme.CURRENT_THEME_ID])
        self.opt_theme.pack(side="left", padx=(6, 0))

        self.btn_settings = ctk.CTkButton(
            title_row,
            text="Cài đặt",
            height=26,
            width=68,
            font=(theme.FONT_UI, 11),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            corner_radius=13,
            command=self._open_settings_dialog,
        )
        self.btn_settings.pack(side="left", padx=(6, 0))

        self.tab_switcher = ctk.CTkSegmentedButton(
            header,
            values=[TAB_WORD, TAB_SLIDE, TAB_MERGE],
            font=(theme.FONT_UI, 13, "bold"),
            fg_color=theme.BG_SUBTLE,
            selected_color=theme.BG_SURFACE,
            selected_hover_color=theme.BG_SURFACE,
            unselected_color=theme.BG_SUBTLE,
            unselected_hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=3,
            height=34,
            corner_radius=theme.RADIUS,
            command=self._switch_tab,
        )
        self.tab_switcher.set(self._current_tab_name)
        self.tab_switcher.grid(row=0, column=1, sticky="e")

    def _resolve_tab_dirs(self, settings: UserSettings) -> dict[str, Path | None]:
        """Resolve all 5 tab directories from worship_root_dir (honoring legacy overrides when worship_root_dir is empty)."""
        has_worship_root = bool(settings.worship_root_dir.strip())
        worship_root = resolve_worship_root(settings.worship_root_dir)

        legacy_word_list = None if has_worship_root else resolve_existing_dir(settings.word_output_dir)
        legacy_word_songs = None if has_worship_root else resolve_existing_dir(settings.word_song_output_dir)
        legacy_song_slide = None if has_worship_root else resolve_existing_dir(settings.song_slide_output_dir)
        legacy_ppt_list = None if has_worship_root else resolve_existing_dir(settings.ppt_output_dir)

        word_list_dir = legacy_word_list or resolve_local_bucket_dir(worship_root, "word", "list")
        if legacy_word_songs is not None:
            word_songs_dir: Path | None = legacy_word_songs
        elif legacy_word_list is not None:
            word_songs_dir = None
        else:
            word_songs_dir = resolve_local_bucket_dir(worship_root, "word", "songs")

        ppt_songs_dir = legacy_song_slide or resolve_local_bucket_dir(worship_root, "ppt", "songs")
        ppt_list_dir = legacy_ppt_list or resolve_local_bucket_dir(worship_root, "ppt", "list")
        tpl_dir = resolve_existing_dir(settings.slide_template_dir) or resolve_local_bucket_dir(
            worship_root, "ppt", "songs"
        )
        return {
            "word_list": word_list_dir,
            "word_songs": word_songs_dir,
            "slide_template": tpl_dir,
            "song_slide": ppt_songs_dir,
            "ppt_list": ppt_list_dir,
        }

    def _build_content_area(self, *, defer_secondary_tabs: bool = False) -> None:
        self.container = ctk.CTkFrame(self, fg_color=theme.BG_APP, corner_radius=0)
        self.container.grid(
            row=1,
            column=0,
            sticky="nsew",
            padx=theme.EDGE_PAD,
            pady=(0, theme.EDGE_PAD),
        )
        self.container.grid_columnconfigure(0, weight=1)
        self.container.grid_rowconfigure(0, weight=1)

        dirs = self._resolve_tab_dirs(self._user_settings)
        self.chord_tab = ChordWordTab(
            self.container,
            default_output_dir=dirs["word_list"],
            default_song_output_dir=dirs["word_songs"],
            song_search_index=self.song_search_index,
        )
        self._sync_online_config_to_tabs()
        if not defer_secondary_tabs:
            self._ensure_secondary_tabs_built()

    def _ensure_secondary_tabs_built(self) -> None:
        if self._secondary_tabs_built or not self.winfo_exists():
            return
        self._secondary_tabs_built = True
        dirs = self._resolve_tab_dirs(self._user_settings)
        self.slide_tab = SongSlideTab(
            self.container,
            default_output_dir=dirs["song_slide"],
            template_dir=dirs["slide_template"],
            get_word_songs=self.chord_tab.get_songs_snapshot,
            auto_render_templates=self._auto_render_templates,
            song_search_index=self.song_search_index,
        )
        self.ppt_tab = PowerPointMergeTab(
            self.container,
            default_output_dir=dirs["ppt_list"],
            default_song_output_dir=dirs["song_slide"],
            song_search_index=self.song_search_index,
        )
        self._sync_online_config_to_tabs()
        self._dirty_theme_tabs.discard(TAB_SLIDE)
        self._dirty_theme_tabs.discard(TAB_MERGE)

    def _switch_tab(self, name: str) -> None:
        # Accept legacy tab aliases gently for backward compatibility
        alias_map = {
            "Xóa Hợp Âm & Xuất Word": TAB_WORD,
            "Ghép PowerPoint": TAB_MERGE,
        }
        target = alias_map.get(name, name)
        prev_tab = self._current_tab_name
        self._dismiss_all_autocompletes()
        self._current_tab_name = target
        if hasattr(self, "tab_switcher") and self.tab_switcher.get() != target:
            self.tab_switcher.set(target)

        def _do_switch() -> None:
            if target != TAB_WORD:
                self._ensure_secondary_tabs_built()

            tab_map = {
                TAB_WORD: self.chord_tab,
                TAB_SLIDE: self.slide_tab,
                TAB_MERGE: self.ppt_tab,
            }
            active_widget = tab_map.get(target) or self.chord_tab
            if target in self._dirty_theme_tabs and active_widget is not None:
                with theme.suspend_scrollbar_autohide(self):
                    active_widget.apply_theme_colors()
                self._dirty_theme_tabs.discard(target)
            if active_widget.winfo_manager() != "grid":
                active_widget.grid(row=0, column=0, sticky="nsew")
            active_widget.tkraise()

            if target == TAB_SLIDE and self.slide_tab is not None:
                self.slide_tab.ensure_templates_scanned()

        tab_map_preview = {
            TAB_WORD: self.chord_tab,
            TAB_SLIDE: self.slide_tab,
            TAB_MERGE: self.ppt_tab,
        }
        target_widget_now = tab_map_preview.get(target)
        needs_heavy_redraw = (
            target_widget_now is None
            or target in self._dirty_theme_tabs
            or target_widget_now.winfo_manager() != "grid"
        )

        if self._smooth_transitions and self._initialized and target != prev_tab and needs_heavy_redraw:
            transition_overlay.run_covered(
                self,
                _do_switch,
                fade_ms=0,
                overlay_holder=self._overlay_holder,
            )
        else:
            _do_switch()

    def _on_theme_selected(self, label: str) -> None:
        chosen_id = theme.LABEL_TO_THEME_ID.get(label, "light_blue")
        if chosen_id == self._user_settings.theme_id:
            return
        updated = replace(self._user_settings, theme_id=chosen_id)
        self._apply_user_settings(
            updated,
            persist=self._persist_settings,
        )

    def _apply_windows_titlebar_mode(self, is_dark: bool) -> None:
        if sys.platform != "win32" or not self._apply_os_chrome:
            return
        try:
            hwnd = ctypes.windll.user32.GetParent(self.winfo_id())
            if not hwnd:
                hwnd = self.winfo_id()
            value = ctypes.c_int(1 if is_dark else 0)
            # DWMWA_USE_IMMERSIVE_DARK_MODE (20 on Win10 2004+/Win11, 19 on older Win10)
            for attr in (20, 19):
                res = ctypes.windll.dwmapi.DwmSetWindowAttribute(
                    hwnd, attr, ctypes.byref(value), ctypes.sizeof(value)
                )
                if res == 0:
                    break
            # Force Windows DWM to repaint non-client titlebar immediately without redrawing widgets
            SWP_NOMOVE = 0x0002
            SWP_NOSIZE = 0x0001
            SWP_NOZORDER = 0x0004
            SWP_FRAMECHANGED = 0x0020
            ctypes.windll.user32.SetWindowPos(
                hwnd, 0, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_FRAMECHANGED
            )
        except Exception:
            pass

    def _dismiss_all_autocompletes(self) -> None:
        for tab in (getattr(self, "chord_tab", None), self.slide_tab, self.ppt_tab):
            if tab is not None and hasattr(tab, "dismiss_autocomplete"):
                tab.dismiss_autocomplete()

    def _apply_theme_in_place(self, theme_id: str) -> None:
        self._dismiss_all_autocompletes()
        theme.apply_theme(theme_id)
        self._apply_windows_titlebar_mode(theme.APPEARANCE_MODE == "dark")

        # Update root & top-level frames without cascading redundant redraws into hidden tabs
        self._fg_color = self._check_color_type(theme.BG_APP)
        tk.Tk.configure(self, bg=theme.BG_APP)
        if self.header_frame is not None:
            theme.retheme_frame_fast(
                self.header_frame, fg_color="transparent", bg_color=theme.BG_APP
            )
        self.container._bg_color = theme.BG_APP
        self.container._fg_color = self.container._check_color_type(theme.BG_APP)
        self.container._draw(no_color_updates=False)

        self.lbl_app_title.configure(text_color=theme.TEXT_PRIMARY)
        self.opt_theme.configure(
            fg_color=theme.BG_SUBTLE,
            button_color=theme.BORDER,
            button_hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            dropdown_fg_color=theme.BG_SURFACE,
            dropdown_hover_color=theme.BG_HOVER,
            dropdown_text_color=theme.TEXT_PRIMARY,
        )
        self.opt_theme.set(theme.THEME_LABELS[theme.CURRENT_THEME_ID])
        theme.recolor_button_fast(
            self.btn_settings,
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_color=theme.BORDER,
        )
        theme.sync_segmented_button_theme(self.tab_switcher)
        if self._latest_update_result is not None:
            self._apply_version_badge_result(self._latest_update_result)
        else:
            theme.recolor_button_fast(
                self.btn_version_badge,
                fg_color=theme.BG_SUBTLE,
                hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_PRIMARY,
                border_color=theme.BORDER,
            )

        tab_map = {
            TAB_WORD: self.chord_tab,
            TAB_SLIDE: self.slide_tab,
            TAB_MERGE: self.ppt_tab,
        }
        for tab_name, tab_widget in tab_map.items():
            if tab_widget is None:
                continue
            if not self._lazy_theme_tabs or tab_name == self._current_tab_name:
                tab_widget.apply_theme_colors()
                self._dirty_theme_tabs.discard(tab_name)
            else:
                self._dirty_theme_tabs.add(tab_name)

    def _open_settings_dialog(self) -> None:
        if self._settings_dialog is not None and self._settings_dialog.winfo_exists():
            self._settings_dialog.lift()
            self._settings_dialog.focus_force()
            return
        self._settings_dialog = SettingsDialog(
            self,
            current=self._user_settings,
            on_save=self._apply_user_settings,
            default_online_url=self._app_config.online_library_url,
        )

    def _apply_user_settings(self, new_settings: UserSettings, *, persist: bool = True) -> None:
        old_settings = self._user_settings
        theme_changed = new_settings.theme_id != theme.CURRENT_THEME_ID
        if persist:
            try:
                save_user_settings(new_settings)
            except OSError as exc:
                messagebox.showerror("Không thể lưu cài đặt", str(exc))
                return
        self._user_settings = new_settings
        if theme_changed:
            def _do_theme() -> None:
                with theme.suspend_scrollbar_autohide(self):
                    self._apply_theme_in_place(new_settings.theme_id)

            if self._smooth_transitions and self._initialized:
                transition_overlay.run_covered(
                    self,
                    _do_theme,
                    fade_ms=100,
                    overlay_holder=self._overlay_holder,
                )
            else:
                _do_theme()
        old_dirs = self._resolve_tab_dirs(old_settings)
        new_dirs = self._resolve_tab_dirs(new_settings)
        if new_dirs["word_list"] != old_dirs["word_list"]:
            self.chord_tab.set_default_output_dir(new_dirs["word_list"])
        if new_dirs["word_songs"] != old_dirs["word_songs"]:
            self.chord_tab.set_default_song_output_dir(new_dirs["word_songs"])
        if self.slide_tab is not None:
            if new_dirs["song_slide"] != old_dirs["song_slide"]:
                self.slide_tab.set_default_output_dir(new_dirs["song_slide"])
            if new_dirs["slide_template"] != old_dirs["slide_template"]:
                self.slide_tab.set_template_dir(new_dirs["slide_template"])
        if self.ppt_tab is not None:
            if new_dirs["ppt_list"] != old_dirs["ppt_list"]:
                self.ppt_tab.set_default_output_dir(new_dirs["ppt_list"])
            if new_dirs["song_slide"] != old_dirs["song_slide"]:
                self.ppt_tab.set_default_song_output_dir(new_dirs["song_slide"])
        url_changed = new_settings.online_library_url != old_settings.online_library_url
        pin_changed = new_settings.online_library_pin != old_settings.online_library_pin
        online_changed = url_changed or pin_changed
        if online_changed:
            self._sync_online_config_to_tabs()
        if new_settings.worship_root_dir != old_settings.worship_root_dir or online_changed:
            self.song_search_index.configure(
                worship_root=resolve_worship_root(new_settings.worship_root_dir),
                online_url=self._effective_online_url(),
                online_pin=new_settings.online_library_pin,
            )
            self._refresh_all_existence_badges()
            if url_changed and self._preload_search_index:
                self._preload_online_song_index()

    def _effective_online_url(self) -> str:
        """Return user-configured Online Library URL, falling back to shared app_config.json URL."""
        return (
            self._user_settings.online_library_url.strip()
            or self._app_config.online_library_url.strip()
        )

    def _sync_online_config_to_tabs(self) -> None:
        """Propagate Online Drive URL and PIN to tabs that implement set_online_config."""
        url = self._effective_online_url()
        pin = self._user_settings.online_library_pin
        for tab in (getattr(self, "chord_tab", None), self.slide_tab, self.ppt_tab):
            if tab is not None and hasattr(tab, "set_online_config"):
                tab.set_online_config(url, pin)

    def _safe_after(self, callback: Callable[[], None]) -> None:
        if self._closed:
            return
        self._ui_queue.put(callback)

    def _drain_ui_queue(self) -> None:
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
                    self._poll_after_id = self.after(25, self._drain_ui_queue)
            except tk.TclError:
                self._closed = True

    def _on_version_badge_click(self) -> None:
        if self._checking_update or self._applying_update:
            return
        if self._latest_update_result is not None and self._latest_update_result.has_update:
            self._prompt_and_apply_update(self._latest_update_result)
        else:
            self._start_update_check(silent=False)

    def _start_update_check(self, *, silent: bool) -> None:
        if self._checking_update or self._applying_update:
            return
        self._checking_update = True
        self.btn_version_badge.configure(
            text=f"v{self._app_config.app_version} · Đang kiểm tra...",
            fg_color=theme.BG_SUBTLE,
            text_color=theme.TEXT_SECONDARY,
            border_color=theme.BORDER,
        )

        def _worker() -> None:
            try:
                result = check_for_updates()
            except Exception as exc:
                result = UpdateCheckResult(
                    current_version=self._app_config.app_version,
                    latest_version=None,
                    has_update=False,
                    status="error",
                    message=f"Không thể kiểm tra cập nhật: {exc}",
                )
            self._safe_after(lambda: self._on_update_check_done(result, silent=silent))

        threading.Thread(target=_worker, daemon=True).start()

    def _apply_version_badge_result(self, result: UpdateCheckResult) -> None:
        if result.has_update and result.latest_version:
            self.btn_version_badge.configure(
                text=f"Có bản v{result.latest_version} · Cập nhật",
                fg_color=theme.WARNING_BG,
                hover_color=theme.WARNING_HOVER,
                text_color=theme.WARNING,
                border_width=1,
                border_color=theme.WARNING_BORDER,
            )
        elif result.status == "up_to_date":
            self.btn_version_badge.configure(
                text=f"v{result.current_version} · Mới nhất",
                fg_color=theme.SUCCESS_BG,
                hover_color=theme.SUCCESS_HOVER,
                text_color=theme.SUCCESS,
                border_width=1,
                border_color=theme.SUCCESS_BORDER,
            )
        else:
            self.btn_version_badge.configure(
                text=f"v{result.current_version}",
                fg_color=theme.BG_SUBTLE,
                hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_PRIMARY,
                border_width=1,
                border_color=theme.BORDER,
            )

    def _on_update_check_done(self, result: UpdateCheckResult, *, silent: bool) -> None:
        if not self.winfo_exists():
            return
        self._checking_update = False
        self._latest_update_result = result
        self._apply_version_badge_result(result)

        if result.has_update and result.latest_version:
            if not silent:
                self._prompt_and_apply_update(result)
        elif result.status == "up_to_date":
            if not silent:
                messagebox.showinfo("Kiểm tra cập nhật", result.message, parent=self)
        else:
            if not silent:
                messagebox.showwarning("Không thể kiểm tra cập nhật", result.message, parent=self)

    def _prompt_and_apply_update(self, result: UpdateCheckResult) -> None:
        confirm = messagebox.askyesno(
            "Có bản cập nhật mới",
            f"{result.message}\n\nBạn có muốn tải bản mới nhất ngay bây giờ không?",
            parent=self,
        )
        if not confirm:
            return
        self._applying_update = True
        self.btn_version_badge.configure(
            text="Đang cập nhật...",
            fg_color=theme.BG_SELECTED,
            text_color=theme.ACCENT,
            border_color=theme.ACCENT,
        )

        def _worker() -> None:
            try:
                apply_res = update_to_latest()
            except Exception as exc:
                apply_res = UpdateApplyResult(
                    ok=False,
                    method="error",
                    message=f"Không thể cập nhật: {exc}",
                )
            self._safe_after(lambda: self._on_update_applied(apply_res))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_update_applied(self, apply_res: UpdateApplyResult) -> None:
        if not self.winfo_exists():
            return
        self._applying_update = False
        if apply_res.ok:
            new_ver = apply_res.new_version or self._app_config.app_version
            self._latest_update_result = None
            self.btn_version_badge.configure(
                text=f"v{new_ver} · Đã cập nhật" if not apply_res.requires_exit else "Đang khởi động lại...",
                fg_color=theme.SUCCESS_BG,
                hover_color=theme.SUCCESS_HOVER,
                text_color=theme.SUCCESS,
                border_width=1,
                border_color=theme.SUCCESS_BORDER,
            )
            messagebox.showinfo("Cập nhật thành công", apply_res.message, parent=self)
            if apply_res.requires_exit:
                self._close_app()
        elif apply_res.method == "frozen_exe" and apply_res.open_url:
            self.btn_version_badge.configure(
                text=f"v{self._app_config.app_version} · Mở GitHub",
                fg_color=theme.WARNING_BG,
                hover_color=theme.WARNING_HOVER,
                text_color=theme.WARNING,
                border_width=1,
                border_color=theme.WARNING_BORDER,
            )
            if messagebox.askyesno("Mở trang tải bản mới", apply_res.message, parent=self):
                webbrowser.open(apply_res.open_url)
        else:
            self.btn_version_badge.configure(
                text=f"v{self._app_config.app_version}",
                fg_color=theme.BG_SUBTLE,
                hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_PRIMARY,
                border_width=1,
                border_color=theme.BORDER,
            )
            messagebox.showerror("Không thể cập nhật", apply_res.message, parent=self)

    def _stop_ui_queue_poller(self) -> None:
        self._closed = True
        if self._poll_after_id is not None:
            after_id = self._poll_after_id
            self._poll_after_id = None
            try:
                self.after_cancel(after_id)
            except Exception:
                pass

    def _close_app(self) -> None:
        self._stop_ui_queue_poller()
        self.withdraw()
        self.update_idletasks()
        shutdown_ppt_worker()
        self.destroy()

    def destroy(self) -> None:
        self._stop_ui_queue_poller()
        existing = getattr(self, "_overlay_holder", {}).get("current")
        if existing is not None:
            existing.release_now()
            self._overlay_holder["current"] = None
        super().destroy()


def run_app() -> None:
    app = ToolSlideApp()
    app.mainloop()
