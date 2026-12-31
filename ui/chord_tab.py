"""Tab 2: Multi-song chord cleaner & Word exporter (Cách 1 song-list workflow)."""

from __future__ import annotations

import os
import queue
import re
import tempfile
import threading
import tkinter as tk
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox
from typing import Callable

import customtkinter as ctk

from core.chord_cleaner import (
    ParsedLine,
    estimate_page_fit,
    parse_song_lyrics,
    split_lines_for_two_columns,
    trim_edge_markers,
)
from core.slide_builder import format_song_filename
from core.song_search import SongSearchIndex, SongSearchItem
from core.word_exporter import (
    SongInput,
    export_songs_individually,
    export_songs_to_word,
    import_songs_from_docx,
    plan_individual_docx_stems,
)
from ui import theme
from ui.online_library_dialog import (
    OnlineLibraryDialog,
    build_drive_client,
    format_existence_badge,
    format_online_upload_status,
    make_threadsafe_overwrite_prompt,
    upload_files_with_confirmation,
)
from ui.pill_drag import HorizontalPillDragController
from ui.song_autocomplete import SongApplyModeDialog, SongAutocompleteController

_INVALID_FILENAME_RE = re.compile(r'[\\/:*?"<>|]')

EXPORT_MODE_MERGED = "Ghép 1 file"
EXPORT_MODE_INDIVIDUAL = "Từng bài riêng"
SAVE_TARGET_LOCAL = "Local"
SAVE_TARGET_ONLINE = "Online"
SAVE_TARGET_BOTH = "Cả hai"


@dataclass
class SongDraft:
    """Editable state for a single song page inside the Word export list."""

    title: str = ""
    raw_text: str = ""
    lyric_font_size: int = 20
    title_font_size: int = 24
    columns: int = 1
    column_split_line: int | None = None
    custom_filename: str = ""


class ChordWordTab(ctk.CTkFrame):
    """Multi-song chord removal and per-page Word layout configurator."""

    def __init__(
        self,
        master,
        default_output_dir: Path | None = None,
        default_song_output_dir: Path | None = None,
        online_url: str = "",
        online_pin: str = "",
        song_search_index: SongSearchIndex | None = None,
    ) -> None:
        super().__init__(master, fg_color="transparent")
        self.songs: list[SongDraft] = [SongDraft()]
        self.active_index: int = 0
        self.output_dir: Path = self._resolve_word_default_dir(default_output_dir)
        self.song_output_dir: Path | None = default_song_output_dir
        self.last_output_path: Path | None = None
        self._online_url: str = str(online_url or "").strip()
        self._online_pin: str = str(online_pin or "").strip()
        self._online_cache_root: Path | None = None
        self._song_search_index: SongSearchIndex | None = song_search_index
        self._online_dialog: OnlineLibraryDialog | None = None
        self._prompt_online_overwrite: Callable[[str, int], str] | None = None
        self._prompt_song_apply_mode: Callable[[str], str] | None = None
        self._title_before_search_edit: str | None = None
        self._autocomplete_load_gen: int = 0
        self._is_busy = False
        self._ui_queue: queue.SimpleQueue[Callable[[], None]] = queue.SimpleQueue()
        self._closed = False
        self._poll_after_id: str | None = None
        self._saved_merged_word_name: str = "Loi_bai_hat_sach"
        self._last_export_mode: str = EXPORT_MODE_INDIVIDUAL
        self._updating_word_name = False
        self._loading_song = False
        self._last_effective_split: int = 1
        self._last_total_lines: int = 0
        self._preview_after_id: str | None = None
        self._font_name_after_id: str | None = None
        self._badge_after_id: str | None = None
        self._last_preview_tag_key: tuple[str, int] | None = None
        self._btn_states: dict[str, str] = {}
        self._last_fit_state: tuple[str, str, str] | None = None
        self._song_pills: list[ctk.CTkButton] = []
        self._song_pill_states: list[tuple[str, bool] | None] = []
        self._word_status_kind: str = "neutral"

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        self._build_song_list_bar()
        self._build_song_settings_bar()
        self._build_editor_preview_split()
        self._build_bottom_bar()

        self._load_song_into_fields(0)
        self._refresh_song_pills()
        self._sync_word_name_entry()
        self._update_preview()
        self._poll_after_id = self.after(20, self._drain_ui_queue)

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
                    self._poll_after_id = self.after(20, self._drain_ui_queue)
            except tk.TclError:
                self._closed = True

    def destroy(self) -> None:
        self._closed = True
        if hasattr(self, "_pill_drag"):
            self._pill_drag.destroy()
        if hasattr(self, "_title_autocomplete"):
            self._title_autocomplete.destroy()
        for attr in ("_poll_after_id", "_preview_after_id", "_font_name_after_id", "_badge_after_id"):
            after_id = getattr(self, attr, None)
            if after_id is not None:
                try:
                    self.after_cancel(after_id)
                except Exception:
                    pass
                setattr(self, attr, None)
        super().destroy()

    def _build_song_list_bar(self) -> None:
        bar = ctk.CTkFrame(
            self,
            height=52,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._song_bar = bar
        bar.grid(row=0, column=0, sticky="ew", pady=(0, theme.GAP))
        bar.grid_propagate(False)
        bar.grid_columnconfigure(0, weight=1)
        bar.grid_rowconfigure(0, weight=1)

        self.song_pills_scroll = ctk.CTkScrollableFrame(
            bar,
            orientation="horizontal",
            height=34,
            fg_color=theme.BG_SURFACE,
            scrollbar_button_color=theme.BORDER,
            scrollbar_button_hover_color=theme.TEXT_MUTED,
        )
        self.song_pills_scroll.grid(row=0, column=0, sticky="ew", padx=(12, 8), pady=6)
        theme.install_autohide_scrollable_frame_scrollbar(self.song_pills_scroll, orientation="horizontal")

        self._pill_drag = HorizontalPillDragController(
            self.song_pills_scroll,
            get_pills=lambda: self._song_pills,
            on_click=self._switch_song,
            on_swap=self._swap_songs,
            on_refresh_visuals=self._force_refresh_song_pills,
        )

        controls = ctk.CTkFrame(bar, fg_color="transparent")
        controls.grid(row=0, column=1, sticky="e", padx=(0, 12), pady=8)

        self.btn_add_song = ctk.CTkButton(
            controls,
            text="+ Thêm bài",
            font=(theme.FONT_UI, 12, "bold"),
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
            height=32,
            width=92,
            corner_radius=6,
            command=self._add_song,
        )
        self.btn_add_song.pack(side="left", padx=(0, 6))

        btn_cfg = {
            "font": (theme.FONT_UI, 12),
            "fg_color": theme.BG_SUBTLE,
            "hover_color": theme.BG_HOVER,
            "text_color": theme.TEXT_PRIMARY,
            "border_width": 1,
            "border_color": theme.BORDER,
            "height": 32,
            "corner_radius": 6,
        }

        self.btn_import_online = ctk.CTkButton(
            controls, text="Kho Online", width=88, command=self._open_online_library_dialog, **btn_cfg
        )
        self.btn_import_online.pack(side="left", padx=(0, 6))

        self.btn_delete_song = ctk.CTkButton(
            controls,
            text="Xóa bài",
            width=68,
            font=(theme.FONT_UI, 12),
            fg_color="transparent",
            hover_color=theme.DANGER_BG,
            text_color=theme.DANGER,
            border_width=1,
            border_color=theme.DANGER_BORDER,
            height=32,
            corner_radius=6,
            command=self._delete_current_song,
        )
        self.btn_delete_song.pack(side="left")

    def _build_song_settings_bar(self) -> None:
        cfg = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._cfg_bar = cfg
        cfg.grid(row=1, column=0, sticky="ew", pady=(0, theme.GAP))
        cfg.grid_columnconfigure(0, weight=1)

        row0 = ctk.CTkFrame(cfg, fg_color="transparent")
        row0.grid(row=0, column=0, sticky="ew", padx=14, pady=10)
        row0.grid_columnconfigure(1, weight=1)

        self._lbl_title = ctk.CTkLabel(
            row0,
            text="Tiêu đề bài:",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_PRIMARY,
        )
        self._lbl_title.grid(row=0, column=0, padx=(0, 8), sticky="w")

        self.entry_title = ctk.CTkEntry(
            row0,
            placeholder_text="Tên bài hát (xuất Word cỡ 24, in đậm, căn giữa)",
            placeholder_text_color=theme.TEXT_MUTED,
            font=(theme.FONT_UI, 13),
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            height=34,
            corner_radius=6,
        )
        self.entry_title.grid(row=0, column=1, padx=(0, 12), sticky="ew")
        self.entry_title.bind("<KeyRelease>", lambda _e: self._on_title_typed())
        self.entry_title._entry.bind("<FocusIn>", lambda _e: self._capture_title_before_search_edit(), add="+")
        self._title_autocomplete = SongAutocompleteController(
            self.entry_title,
            kind="word",
            search_index=self._song_search_index,
            on_select=self._on_autocomplete_song_selected,
            schedule_ui=self._safe_after,
        )

        right_opts = ctk.CTkFrame(row0, fg_color="transparent")
        right_opts.grid(row=0, column=2, sticky="e")

        self.seg_columns = ctk.CTkSegmentedButton(
            right_opts,
            values=["1 cột", "2 cột"],
            font=(theme.FONT_UI, 12, "bold"),
            fg_color=theme.BG_SUBTLE,
            selected_color=theme.BG_SURFACE,
            selected_hover_color=theme.BG_SURFACE,
            unselected_color=theme.BG_SUBTLE,
            unselected_hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=2,
            height=30,
            command=self._on_columns_changed,
        )
        self.seg_columns.set("1 cột")
        self.seg_columns.pack(side="left", padx=(0, 8))

        self._typo_expanded = False
        self.btn_toggle_typo = ctk.CTkButton(
            right_opts,
            text="Kiểu chữ ▾",
            width=88,
            height=30,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            corner_radius=6,
            command=self._toggle_typo_row,
        )
        self.btn_toggle_typo.pack(side="left")

        # Row 1: Collapsible typography controls (collapsed by default to keep bar 54px)
        self._typo_row = ctk.CTkFrame(cfg, fg_color="transparent")
        self._typo_row.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 10))

        self._lbl_font_size = ctk.CTkLabel(
            self._typo_row,
            text="Cỡ chữ:",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
        )
        self._lbl_font_size.pack(side="left", padx=(0, 5))

        self.opt_font_size = ctk.CTkComboBox(
            self._typo_row,
            values=["14", "16", "18", "20", "22"],
            width=74,
            height=28,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            button_color=theme.BORDER,
            button_hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            dropdown_fg_color=theme.BG_SURFACE,
            dropdown_hover_color=theme.BG_HOVER,
            dropdown_text_color=theme.TEXT_PRIMARY,
            command=self._on_font_size_changed,
        )
        self.opt_font_size.set("20")
        self.opt_font_size.pack(side="left", padx=(0, 12))
        self.opt_font_size.bind("<KeyRelease>", lambda _e: self._on_font_size_typed())
        self.opt_font_size.bind("<Return>", lambda _e: self._commit_font_size_input())
        self.opt_font_size.bind("<FocusOut>", lambda _e: self._commit_font_size_input())

        self._lbl_font_name = ctk.CTkLabel(
            self._typo_row,
            text="Font:",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
        )
        self._lbl_font_name.pack(side="left", padx=(0, 5))

        self.opt_font_name = ctk.CTkComboBox(
            self._typo_row,
            values=["Times New Roman", "Arial", "Calibri", "Tahoma", "Cambria"],
            width=156,
            height=28,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            button_color=theme.BORDER,
            button_hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            dropdown_fg_color=theme.BG_SURFACE,
            dropdown_hover_color=theme.BG_HOVER,
            dropdown_text_color=theme.TEXT_PRIMARY,
            command=self._on_font_name_changed,
        )
        self.opt_font_name.set("Times New Roman")
        self.opt_font_name.pack(side="left")
        self.opt_font_name.bind("<KeyRelease>", lambda _e: self._on_font_name_typed())
        self.opt_font_name.bind("<Return>", lambda _e: self._on_font_name_changed(self.opt_font_name.get()))
        self.opt_font_name.bind("<FocusOut>", lambda _e: self._on_font_name_changed(self.opt_font_name.get()))

        self._typo_row.grid_remove()

    def _toggle_typo_row(self) -> None:
        self._typo_expanded = not self._typo_expanded
        if self._typo_expanded:
            self._typo_row.grid()
            self.btn_toggle_typo.configure(text="Kiểu chữ ▴")
        else:
            self._typo_row.grid_remove()
            self.btn_toggle_typo.configure(text="Kiểu chữ ▾")

    def _build_editor_preview_split(self) -> None:
        split = ctk.CTkFrame(self, fg_color="transparent")
        split.grid(row=2, column=0, sticky="nsew", pady=(0, theme.GAP))
        split.grid_columnconfigure(0, weight=1, uniform="split")
        split.grid_columnconfigure(1, weight=1, uniform="split")
        split.grid_rowconfigure(0, weight=1)

        # Left card: Raw input
        left = ctk.CTkFrame(
            split,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._left_card = left
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        left.grid_columnconfigure(0, weight=1)
        left.grid_rowconfigure(1, weight=1)

        left_hdr = ctk.CTkFrame(left, fg_color="transparent")
        left_hdr.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 6))
        left_hdr.grid_columnconfigure(0, weight=1)

        self._lbl_left_hdr = ctk.CTkLabel(
            left_hdr,
            text="Lời bài hát gốc (có hợp âm)",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
        )
        self._lbl_left_hdr.grid(row=0, column=0, sticky="w")

        left_btns = ctk.CTkFrame(left_hdr, fg_color="transparent")
        left_btns.grid(row=0, column=1, sticky="e")

        mini_btn = {
            "font": (theme.FONT_UI, 11),
            "fg_color": theme.BG_SUBTLE,
            "hover_color": theme.BG_HOVER,
            "text_color": theme.TEXT_PRIMARY,
            "border_width": 1,
            "border_color": theme.BORDER,
            "height": 26,
            "corner_radius": 5,
        }

        self._btn_trim_edges = ctk.CTkButton(
            left_btns, text="Gọn lời", width=66, command=self._trim_editor_edges, **mini_btn
        )
        self._btn_trim_edges.pack(side="left", padx=(0, 4))
        self._btn_load_txt = ctk.CTkButton(left_btns, text="Mở .txt", width=66, command=self._load_txt_file, **mini_btn)
        self._btn_load_txt.pack(side="left")

        self.txt_input = ctk.CTkTextbox(
            left,
            font=(theme.FONT_UI, 13),
            fg_color=theme.BG_EDITOR,
            border_width=1,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            scrollbar_button_color=theme.BORDER,
            scrollbar_button_hover_color=theme.TEXT_MUTED,
            corner_radius=6,
            wrap="word",
            undo=True,
            autoseparators=True,
            maxundo=-1,
        )
        self.txt_input.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 14))
        self.txt_input.bind("<KeyRelease>", lambda _e: self._on_lyric_typed())
        tb = self.txt_input._textbox
        tb.configure(undo=True, autoseparators=True, maxundo=-1)
        tb.bind("<Control-z>", self._undo_editor)
        tb.bind("<Control-Z>", self._undo_editor)
        tb.bind("<Control-y>", self._redo_editor)
        tb.bind("<Control-Y>", self._redo_editor)
        tb.bind("<Control-Shift-z>", self._redo_editor)
        tb.bind("<Control-Shift-Z>", self._redo_editor)
        tb.bind("<Control-a>", self._select_all_editor)
        tb.bind("<Control-A>", self._select_all_editor)
        tb.bind("<Control-v>", self._on_ctrl_v_editor)
        tb.bind("<Control-V>", self._on_ctrl_v_editor)

        # Right card: Styled Live Preview
        right = ctk.CTkFrame(
            split,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._right_card = right
        right.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(1, weight=1)

        right_hdr = ctk.CTkFrame(right, fg_color="transparent")
        right_hdr.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 6))
        right_hdr.grid_columnconfigure(0, weight=0)
        right_hdr.grid_columnconfigure(1, weight=1)

        self._lbl_right_hdr = ctk.CTkLabel(
            right_hdr,
            text="Xem trước (Word)",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
            anchor="w",
        )
        self._lbl_right_hdr.grid(row=0, column=0, sticky="w", padx=(0, 8))

        right_hdr_controls = ctk.CTkFrame(right_hdr, fg_color="transparent")
        right_hdr_controls.grid(row=0, column=1, sticky="e")

        self.col_split_controls = ctk.CTkFrame(right_hdr_controls, fg_color="transparent")
        self.btn_split_prev = ctk.CTkButton(
            self.col_split_controls,
            text="◀",
            width=24,
            command=lambda: self._shift_column_split(-1),
            **mini_btn,
        )
        self.btn_split_prev.pack(side="left", padx=(0, 2))

        self.btn_split_auto = ctk.CTkButton(
            self.col_split_controls,
            text="Tự động",
            width=68,
            command=self._reset_column_split,
            **mini_btn,
        )
        self.btn_split_auto.pack(side="left", padx=(0, 2))

        self.btn_split_next = ctk.CTkButton(
            self.col_split_controls,
            text="▶",
            width=24,
            command=lambda: self._shift_column_split(1),
            **mini_btn,
        )
        self.btn_split_next.pack(side="left", padx=(0, 6))

        self.lbl_fit = ctk.CTkLabel(
            right_hdr_controls,
            text="0 dòng",
            font=(theme.FONT_UI, 11, "bold"),
            text_color=theme.SUCCESS,
            fg_color=theme.SUCCESS_BG,
            corner_radius=5,
            padx=8,
            pady=2,
        )
        self.lbl_fit.pack(side="left")

        preview_wrap = ctk.CTkFrame(
            right,
            fg_color=theme.BG_PREVIEW,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=6,
        )
        self._preview_wrap = preview_wrap
        preview_wrap.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 14))
        preview_wrap.grid_columnconfigure(0, weight=1)
        preview_wrap.grid_rowconfigure(0, weight=1)

        self.preview_text = tk.Text(
            preview_wrap,
            wrap="word",
            bg=theme.BG_PREVIEW,
            fg=theme.TEXT_PRIMARY,
            relief="flat",
            highlightthickness=0,
            padx=18,
            pady=14,
            font=(theme.FONT_WORD_PREVIEW, 13),
            state="disabled",
            cursor="arrow",
        )
        self.preview_text.grid(row=0, column=0, sticky="nsew", padx=(4, 2), pady=4)

        self.preview_scroll = ctk.CTkScrollbar(
            preview_wrap,
            command=self.preview_text.yview,
            button_color=theme.BORDER,
            button_hover_color=theme.TEXT_MUTED,
        )
        self.preview_scroll.grid(row=0, column=1, sticky="ns", pady=4, padx=(0, 4))
        self._sync_preview_1col_scroll = theme.install_autohide_text_scrollbar(
            self.preview_text, self.preview_scroll
        )

        # Two-column Live Preview container (read-only subtle background)
        self.preview_two_col_frame = ctk.CTkFrame(
            preview_wrap,
            fg_color=theme.BG_PREVIEW,
            border_width=0,
            corner_radius=4,
        )
        self.preview_two_col_frame.grid_columnconfigure(0, weight=1)
        self.preview_two_col_frame.grid_rowconfigure(1, weight=1)

        self.preview_title_label = tk.Label(
            self.preview_two_col_frame,
            text="",
            bg=theme.BG_PREVIEW,
            fg=theme.TEXT_PRIMARY,
            font=(theme.FONT_WORD_PREVIEW, 15, "bold"),
            justify="center",
            pady=8,
        )

        cols_container = ctk.CTkFrame(self.preview_two_col_frame, fg_color=theme.BG_PREVIEW)
        self._cols_container = cols_container
        cols_container.grid(row=1, column=0, sticky="nsew", padx=4, pady=(0, 4))
        cols_container.grid_columnconfigure(0, weight=1, uniform="preview_cols")
        cols_container.grid_columnconfigure(1, weight=0)
        cols_container.grid_columnconfigure(2, weight=1, uniform="preview_cols")
        cols_container.grid_rowconfigure(0, weight=1)

        self.preview_col_left = tk.Text(
            cols_container,
            wrap="word",
            bg=theme.BG_PREVIEW,
            fg=theme.TEXT_PRIMARY,
            relief="flat",
            padx=12,
            pady=10,
            font=(theme.FONT_WORD_PREVIEW, 12),
            state="disabled",
            cursor="arrow",
        )
        self.preview_col_left.grid(row=0, column=0, sticky="nsew")

        col_divider = ctk.CTkFrame(cols_container, width=1, fg_color=theme.BORDER)
        self._col_divider = col_divider
        col_divider.grid(row=0, column=1, sticky="ns", pady=8)

        self.preview_col_right = tk.Text(
            cols_container,
            wrap="word",
            bg=theme.BG_PREVIEW,
            fg=theme.TEXT_PRIMARY,
            relief="flat",
            padx=12,
            pady=10,
            font=(theme.FONT_WORD_PREVIEW, 12),
            state="disabled",
            cursor="arrow",
        )
        self.preview_col_right.grid(row=0, column=2, sticky="nsew")

        self.preview_two_col_scroll = ctk.CTkScrollbar(
            cols_container,
            command=self._scroll_two_columns,
            button_color=theme.BORDER,
            button_hover_color=theme.TEXT_MUTED,
        )
        self.preview_two_col_scroll.grid(row=0, column=3, sticky="ns", padx=(2, 0))
        self._sync_preview_2col_scroll = theme.install_autohide_text_scrollbar(
            (self.preview_col_left, self.preview_col_right), self.preview_two_col_scroll
        )
        self.preview_col_left.bind("<MouseWheel>", self._on_two_col_mousewheel)
        self.preview_col_right.bind("<MouseWheel>", self._on_two_col_mousewheel)

        self._configure_preview_tags()

    def _scroll_two_columns(self, *args) -> None:
        self.preview_col_left.yview(*args)
        self.preview_col_right.yview(*args)

    def _on_two_col_mousewheel(self, event) -> str:
        delta = getattr(event, "delta", 0)
        if delta != 0:
            units = -int(delta / 120) if abs(delta) >= 120 else (-1 if delta > 0 else 1)
            self.preview_col_left.yview_scroll(units * 2, "units")
            self.preview_col_right.yview_scroll(units * 2, "units")
        return "break"

    def _parse_font_size(self, raw: str, fallback: int = 20) -> int:
        try:
            value = int(float(raw.strip()))
        except (TypeError, ValueError):
            return fallback
        return max(8, min(48, value))

    def _get_font_name(self) -> str:
        if not hasattr(self, "opt_font_name"):
            return theme.FONT_WORD_PREVIEW
        chosen = self.opt_font_name.get().strip()
        return chosen or theme.FONT_WORD_PREVIEW

    def _configure_preview_tags(self, lyric_font_size: int | None = None) -> None:
        font_family = self._get_font_name()
        if lyric_font_size is None:
            lyric_font_size = self.songs[self.active_index].lyric_font_size if self.songs else 20
        tag_key = (font_family, lyric_font_size)
        if self._last_preview_tag_key == tag_key:
            return
        self._last_preview_tag_key = tag_key

        body_1col = max(9, min(22, round(lyric_font_size * 0.65)))
        body_2col = max(8, min(20, round(lyric_font_size * 0.58)))
        title_1col = max(13, min(24, round(body_1col * 1.25)))
        title_2col = max(12, min(22, round(body_2col * 1.28)))

        for widget, body_size in (
            (self.preview_text, body_1col),
            (self.preview_col_left, body_2col),
            (self.preview_col_right, body_2col),
        ):
            widget.tag_configure(
                "title",
                font=(font_family, title_1col, "bold"),
                justify="center",
                spacing1=4,
                spacing3=10,
                foreground=theme.TEXT_PRIMARY,
            )
            widget.tag_configure(
                "structure",
                font=(font_family, body_size, "bold italic"),
                justify="left",
                spacing1=6,
                spacing3=2,
                foreground=theme.TEXT_PRIMARY,
            )
            widget.tag_configure(
                "lyric",
                font=(font_family, body_size),
                justify="left",
                spacing3=2,
                foreground=theme.TEXT_PRIMARY,
            )
            widget.tag_configure(
                "empty",
                font=(font_family, max(6, body_size // 2)),
                spacing3=4,
            )
        self.preview_title_label.configure(font=(font_family, title_2col, "bold"))

    def _build_bottom_bar(self) -> None:
        bottom = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._bottom_bar = bottom
        bottom.grid(row=3, column=0, sticky="ew")
        bottom.grid_columnconfigure(1, weight=1)

        # Row 0: Filename + live Local/Online existence badge + Save target (identical across all 3 tabs)
        self._lbl_word_name = ctk.CTkLabel(
            bottom,
            text="Tên file:",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
        )
        self._lbl_word_name.grid(row=0, column=0, sticky="w", padx=(14, 10), pady=(10, 6))

        self.entry_word_name = ctk.CTkEntry(
            bottom,
            placeholder_text="Ví dụ: Tuyen_tap_bai_hat",
            placeholder_text_color=theme.TEXT_MUTED,
            font=(theme.FONT_UI, 13),
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            height=34,
            corner_radius=6,
        )
        self.entry_word_name.insert(0, "Loi_bai_hat_sach")
        self.entry_word_name.bind("<KeyRelease>", lambda _e: self._on_word_name_typed())
        self.entry_word_name.grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=(10, 6))

        self.lbl_exists_badge = ctk.CTkLabel(
            bottom,
            text="Chưa có",
            font=(theme.FONT_UI, 11, "bold"),
            text_color=theme.TEXT_MUTED,
            fg_color=theme.BG_SUBTLE,
            corner_radius=6,
            height=26,
            padx=8,
        )
        self.lbl_exists_badge.grid(row=0, column=2, sticky="e", padx=(0, 10), pady=(10, 6))

        save_target_box = ctk.CTkFrame(bottom, fg_color="transparent")
        save_target_box.grid(row=0, column=3, sticky="e", padx=(0, 14), pady=(10, 6))

        self._lbl_save_target = ctk.CTkLabel(
            save_target_box,
            text="Nơi lưu:",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_SECONDARY,
        )
        self._lbl_save_target.pack(side="left", padx=(0, 6))

        self.seg_save_target = ctk.CTkSegmentedButton(
            save_target_box,
            values=[SAVE_TARGET_LOCAL, SAVE_TARGET_ONLINE, SAVE_TARGET_BOTH],
            font=(theme.FONT_UI, 12, "bold"),
            fg_color=theme.BG_SUBTLE,
            selected_color=theme.BG_SURFACE,
            selected_hover_color=theme.BG_SURFACE,
            unselected_color=theme.BG_SUBTLE,
            unselected_hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=2,
            height=28,
            command=self._on_save_target_changed,
        )
        self.seg_save_target.set(SAVE_TARGET_LOCAL)
        self.seg_save_target.pack(side="left")

        # Row 1: Status + action buttons (height=36 matching Tab 2 & Tab 3)
        action_row = ctk.CTkFrame(bottom, fg_color="transparent")
        action_row.grid(row=1, column=0, columnspan=4, sticky="ew", padx=14, pady=(2, 10))
        action_row.grid_columnconfigure(0, weight=1)

        self.lbl_word_status = ctk.CTkLabel(
            action_row,
            text="",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
            anchor="w",
        )
        self.lbl_word_status.grid(row=0, column=0, sticky="ew", padx=(0, 10))

        btns = ctk.CTkFrame(action_row, fg_color="transparent")
        btns.grid(row=0, column=1, sticky="e")

        self.btn_open_word = ctk.CTkButton(
            btns,
            text="Mở file",
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            height=36,
            width=72,
            corner_radius=theme.RADIUS,
            state="disabled",
            command=self._open_last_word,
        )
        self.btn_open_word.pack(side="left", padx=(0, 6))

        self.btn_open_word_dir = ctk.CTkButton(
            btns,
            text="Mở thư mục",
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            height=36,
            width=88,
            corner_radius=theme.RADIUS,
            state="disabled",
            command=self._open_last_folder,
        )
        self.btn_open_word_dir.pack(side="left", padx=(0, 8))

        self.btn_export_individual = ctk.CTkButton(
            btns,
            text="Lưu từng bài",
            font=(theme.FONT_UI, 12, "bold"),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            height=36,
            width=106,
            corner_radius=theme.RADIUS,
            command=lambda: self._export_word(export_mode=EXPORT_MODE_INDIVIDUAL),
        )

        self.btn_export_word = ctk.CTkButton(
            btns,
            text="Xuất Word (.docx)",
            font=(theme.FONT_UI, 13, "bold"),
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
            height=36,
            width=156,
            corner_radius=theme.RADIUS,
            command=self._export_word,
        )
        self.btn_export_word.pack(side="left")

        self._sync_export_buttons()

    def _save_current_song_fields(self) -> None:
        if self._loading_song or not self.songs:
            return
        draft = self.songs[self.active_index]
        old_suggested = self._suggested_song_filename(draft, self.active_index)
        draft.title = self.entry_title.get()
        draft.raw_text = self.txt_input.get("1.0", "end-1c")
        draft.columns = 2 if self.seg_columns.get() == "2 cột" else 1
        draft.lyric_font_size = self._parse_font_size(
            self.opt_font_size.get(), fallback=draft.lyric_font_size
        )
        if (
            not self._updating_word_name
            and hasattr(self, "entry_word_name")
            and self._is_single_song_mode()
            and self._last_export_mode == EXPORT_MODE_INDIVIDUAL
        ):
            cleaned = self.entry_word_name.get().strip()
            new_suggested = self._suggested_song_filename(draft, self.active_index)
            if not cleaned or cleaned == old_suggested or cleaned == new_suggested:
                draft.custom_filename = ""
            else:
                draft.custom_filename = cleaned

    def _load_song_into_fields(self, index: int) -> None:
        if self._preview_after_id is not None:
            try:
                self.after_cancel(self._preview_after_id)
            except Exception:
                pass
            self._preview_after_id = None
        self._loading_song = True
        if hasattr(self, "_title_autocomplete"):
            self._title_autocomplete.dismiss()
        try:
            self.active_index = index
            draft = self.songs[index]
            self._title_before_search_edit = draft.title

            with self._title_autocomplete.suppress():
                self.entry_title.delete(0, "end")
                if draft.title:
                    self.entry_title.insert(0, draft.title)

            self.txt_input.delete("1.0", "end")
            if draft.raw_text:
                self.txt_input.insert("1.0", draft.raw_text)
            self.txt_input._textbox.edit_reset()

            self.seg_columns.set("2 cột" if draft.columns == 2 else "1 cột")
            self.opt_font_size.set(str(draft.lyric_font_size))
        finally:
            self._loading_song = False

        self._refresh_song_pills()
        self._sync_word_name_entry()
        self._update_preview()

    def _refresh_song_pills(self) -> None:
        while len(self._song_pills) > len(self.songs):
            self._song_pills.pop().destroy()
            self._song_pill_states.pop()
        while len(self._song_pills) < len(self.songs):
            pill = self._create_song_pill()
            self._song_pills.append(pill)
            self._song_pill_states.append(None)

        for idx, (draft, pill) in enumerate(zip(self.songs, self._song_pills)):
            is_active = idx == self.active_index
            short_title = draft.title.strip()
            if len(short_title) > 34:
                short_title = short_title[:32] + "..."
            label = f"Bài {idx + 1}: {short_title}" if short_title else f"Bài {idx + 1}"
            if draft.columns == 2:
                label += " (2c)"
            target_state = (label, is_active)
            if self._song_pill_states[idx] != target_state:
                pill.configure(
                    text=label,
                    font=(theme.FONT_UI, 12, "bold" if is_active else "normal"),
                    fg_color=theme.BG_SELECTED if is_active else theme.BG_SUBTLE,
                    hover_color=theme.BG_SELECTED if is_active else theme.BG_HOVER,
                    text_color=theme.ACCENT if is_active else theme.TEXT_PRIMARY,
                    border_color=theme.ACCENT if is_active else theme.BORDER,
                )
                self._song_pill_states[idx] = target_state
            if pill.winfo_manager() != "grid" or int(pill.grid_info().get("column", -1)) != idx:
                pill.grid(row=0, column=idx, padx=(0, 6), sticky="w")

        total = len(self.songs)
        self._set_btn_state("song_del", self.btn_delete_song, "normal" if total > 1 else "disabled")

    def _force_refresh_song_pills(self) -> None:
        self._song_pill_states = [None] * len(self._song_pills)
        self._refresh_song_pills()

    def _set_btn_state(self, key: str, btn: ctk.CTkButton, state: str) -> None:
        if self._btn_states.get(key) != state:
            btn.configure(state=state)
            self._btn_states[key] = state

    def _create_song_pill(self) -> ctk.CTkButton:
        pill = ctk.CTkButton(
            self.song_pills_scroll,
            text="",
            width=28,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            height=30,
            corner_radius=6,
        )
        self._pill_drag.bind_pill(pill)
        return pill

    def _swap_songs(self, src: int, dst: int) -> None:
        if src == dst or not (0 <= src < len(self.songs) and 0 <= dst < len(self.songs)):
            return
        self._save_current_song_fields()
        self.songs[src], self.songs[dst] = self.songs[dst], self.songs[src]
        if self.active_index == src:
            self.active_index = dst
        elif self.active_index == dst:
            self.active_index = src
        self._song_pill_states = [None] * len(self._song_pills)
        self._refresh_song_pills()

    def _switch_song(self, index: int) -> None:
        if index == self.active_index:
            return
        self._save_current_song_fields()
        self._load_song_into_fields(index)

    def _add_song(self) -> None:
        self._save_current_song_fields()
        self.songs.append(SongDraft())
        self._load_song_into_fields(len(self.songs) - 1)
        self.entry_title.focus_set()

    def _move_song_up(self) -> None:
        if self.active_index <= 0:
            return
        self._save_current_song_fields()
        i = self.active_index
        self.songs[i - 1], self.songs[i] = self.songs[i], self.songs[i - 1]
        self._load_song_into_fields(i - 1)

    def _move_song_down(self) -> None:
        if self.active_index >= len(self.songs) - 1:
            return
        self._save_current_song_fields()
        i = self.active_index
        self.songs[i + 1], self.songs[i] = self.songs[i], self.songs[i + 1]
        self._load_song_into_fields(i + 1)

    def _delete_current_song(self) -> None:
        if len(self.songs) <= 1:
            return
        self._pill_drag.cancel()
        removed_pill = self._song_pills.pop(self.active_index)
        removed_pill.destroy()
        self._song_pill_states.pop(self.active_index)
        del self.songs[self.active_index]
        next_idx = min(self.active_index, len(self.songs) - 1)
        self._load_song_into_fields(next_idx)

    def _schedule_preview_update(self, delay_ms: int = 90) -> None:
        if self._preview_after_id is not None:
            try:
                self.after_cancel(self._preview_after_id)
            except Exception:
                pass
        self._preview_after_id = self.after(delay_ms, self._run_scheduled_preview)

    def _run_scheduled_preview(self) -> None:
        self._preview_after_id = None
        if self.winfo_exists():
            self._update_preview()

    def _on_title_typed(self) -> None:
        self._save_current_song_fields()
        self._refresh_song_pills()
        if self._is_single_song_mode():
            self._sync_word_name_entry()
        self._schedule_preview_update()

    def _on_lyric_typed(self) -> None:
        self._save_current_song_fields()
        self._schedule_preview_update()

    def _on_field_changed(self) -> None:
        self._save_current_song_fields()
        self._refresh_song_pills()
        self._sync_word_name_entry()
        self._update_preview()

    def _on_columns_changed(self, _value: str) -> None:
        self._save_current_song_fields()
        self._refresh_song_pills()
        self._sync_word_name_entry()
        self._update_preview()

    def _on_font_size_typed(self) -> None:
        """Apply typed font size immediately only once it is a complete in-range value (8..48)."""
        if not self.songs:
            return
        raw = self.opt_font_size.get().strip()
        try:
            value = int(float(raw))
        except (TypeError, ValueError):
            return
        if 8 <= value <= 48:
            draft = self.songs[self.active_index]
            if draft.lyric_font_size != value:
                draft.lyric_font_size = value
                self._schedule_preview_update(60)

    def _on_font_size_changed(self, _value: str) -> None:
        self._save_current_song_fields()
        self._update_preview()

    def _commit_font_size_input(self) -> None:
        if not self.songs:
            return
        draft = self.songs[self.active_index]
        parsed_size = self._parse_font_size(self.opt_font_size.get(), fallback=draft.lyric_font_size)
        draft.lyric_font_size = parsed_size
        self.opt_font_size.set(str(parsed_size))
        self._update_preview()

    def _on_font_name_typed(self) -> None:
        if self._font_name_after_id is not None:
            try:
                self.after_cancel(self._font_name_after_id)
            except Exception:
                pass
        self._font_name_after_id = self.after(250, self._run_scheduled_font_name)

    def _run_scheduled_font_name(self) -> None:
        self._font_name_after_id = None
        if self.winfo_exists():
            self._configure_preview_tags()
            self._update_preview()

    def _on_font_name_changed(self, _value: str) -> None:
        if self._font_name_after_id is not None:
            try:
                self.after_cancel(self._font_name_after_id)
            except Exception:
                pass
            self._font_name_after_id = None
        self._configure_preview_tags()
        self._update_preview()

    def _shift_column_split(self, delta: int) -> None:
        if not self.songs or self._last_total_lines < 2:
            return
        draft = self.songs[self.active_index]
        current = draft.column_split_line if draft.column_split_line is not None else self._last_effective_split
        target = max(1, min(current + delta, self._last_total_lines - 1))
        draft.column_split_line = target
        self._update_preview()

    def _reset_column_split(self) -> None:
        if not self.songs:
            return
        self.songs[self.active_index].column_split_line = None
        self._update_preview()

    def _undo_editor(self, _event=None) -> str:
        tb = self.txt_input._textbox
        try:
            tb.edit_undo()
        except tk.TclError:
            return "break"
        self._save_current_song_fields()
        self._update_preview()
        return "break"

    def _redo_editor(self, _event=None) -> str:
        tb = self.txt_input._textbox
        try:
            tb.edit_redo()
        except tk.TclError:
            return "break"
        self._save_current_song_fields()
        self._update_preview()
        return "break"

    def _select_all_editor(self, _event=None) -> str:
        tb = self.txt_input._textbox
        tb.tag_add("sel", "1.0", "end-1c")
        tb.mark_set("insert", "end-1c")
        tb.see("insert")
        return "break"

    def _on_ctrl_v_editor(self, _event=None) -> str:
        self._paste_from_clipboard()
        return "break"

    def _paste_from_clipboard(self) -> None:
        try:
            clip = self.clipboard_get()
        except tk.TclError:
            return
        tb = self.txt_input._textbox
        tb.edit_separator()
        try:
            sel_first = tb.index("sel.first")
            sel_last = tb.index("sel.last")
            tb.delete(sel_first, sel_last)
        except tk.TclError:
            pass
        tb.insert("insert", clip)
        tb.edit_separator()
        self._on_field_changed()

    def _load_txt_file(self) -> None:
        path = filedialog.askopenfilename(
            parent=self,
            title="Chọn file văn bản bài hát",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")],
        )
        if not path:
            return
        content = Path(path).read_text(encoding="utf-8", errors="replace")
        tb = self.txt_input._textbox
        tb.edit_separator()
        tb.delete("1.0", "end")
        tb.insert("1.0", content)
        tb.edit_separator()
        self._on_field_changed()

    def _trim_editor_edges(self) -> None:
        tb = self.txt_input._textbox
        current = tb.get("1.0", "end-1c")
        if not current:
            return
        cleaned = trim_edge_markers(current)
        if cleaned == current:
            return
        tb.configure(autoseparators=False)
        try:
            tb.edit_separator()
            tb.delete("1.0", "end")
            tb.insert("1.0", cleaned)
            tb.edit_separator()
        finally:
            tb.configure(autoseparators=True)
        self._on_field_changed()

    def _clear_editor(self) -> None:
        tb = self.txt_input._textbox
        if not tb.get("1.0", "end-1c"):
            return
        tb.edit_separator()
        tb.delete("1.0", "end")
        tb.edit_separator()
        self._on_field_changed()

    def _render_lines_to_text_widget(
        self, widget: tk.Text, lines: list[ParsedLine], *, empty_placeholder: str = ""
    ) -> None:
        widget.configure(state="normal")
        widget.delete("1.0", "end")
        if not lines:
            if empty_placeholder:
                widget.insert("end", empty_placeholder, "lyric")
        else:
            for item in lines:
                if item.kind == "empty":
                    widget.insert("end", "\n", "empty")
                    continue
                if item.kind == "title":
                    widget.insert("end", item.plain_text + "\n", "title")
                elif item.kind == "structure":
                    widget.insert("end", item.plain_text + "\n", "structure")
                else:
                    for seg in item.segments:
                        tag = "structure" if (seg.bold and seg.italic) else "lyric"
                        widget.insert("end", seg.text, tag)
                    widget.insert("end", "\n", "lyric")
        widget.configure(state="disabled")

    def _update_preview(self) -> None:
        draft = self.songs[self.active_index]
        self._configure_preview_tags(draft.lyric_font_size)
        parsed = parse_song_lyrics(
            draft.raw_text,
            song_title=draft.title,
            smart_chord_only=False,
            strip_structure_brackets=True,
        )

        if draft.columns >= 2:
            self.preview_text.grid_forget()
            self.preview_scroll.grid_remove()
            self.preview_two_col_frame.grid(row=0, column=0, columnspan=2, sticky="nsew", padx=4, pady=4)
            if self.col_split_controls.winfo_manager() != "pack":
                self.col_split_controls.pack(side="left", before=self.lbl_fit)

            title_lines = [ln for ln in parsed if ln.kind == "title"]
            body_lines = [ln for ln in parsed if ln.kind != "title"]
            if title_lines:
                self.preview_title_label.configure(text="\n".join(ln.plain_text for ln in title_lines))
                self.preview_title_label.grid(row=0, column=0, sticky="ew", padx=12, pady=(4, 0))
            else:
                self.preview_title_label.grid_forget()

            left_lines, right_lines, effective_split, total_lines = split_lines_for_two_columns(
                body_lines,
                column_split_line=draft.column_split_line,
                lyric_font_size=draft.lyric_font_size,
                font_name=self._get_font_name(),
            )
            self._last_effective_split = effective_split
            self._last_total_lines = total_lines

            can_shift = total_lines >= 2
            self._set_btn_state(
                "split_prev", self.btn_split_prev, "normal" if (can_shift and effective_split > 1) else "disabled"
            )
            self._set_btn_state(
                "split_next",
                self.btn_split_next,
                "normal" if (can_shift and effective_split < total_lines - 1) else "disabled",
            )
            split_label = "Tự động" if (draft.column_split_line is None or not can_shift) else f"Dòng {effective_split}/{total_lines}"
            if self._btn_states.get("split_label") != split_label:
                self.btn_split_auto.configure(text=split_label)
                self._btn_states["split_label"] = split_label

            placeholder = "Dán đoạn nhạc có hợp âm ở khung bên trái để xem trước..." if not parsed else ""
            self._render_lines_to_text_widget(self.preview_col_left, left_lines, empty_placeholder=placeholder)
            self._render_lines_to_text_widget(self.preview_col_right, right_lines)
            self._sync_preview_2col_scroll()
        else:
            self.preview_two_col_frame.grid_forget()
            self.col_split_controls.pack_forget()
            self.preview_text.grid(row=0, column=0, sticky="nsew", padx=(4, 2), pady=4)
            self._render_lines_to_text_widget(
                self.preview_text,
                parsed,
                empty_placeholder="Dán đoạn nhạc có hợp âm ở khung bên trái để xem trước...",
            )
            self._sync_preview_1col_scroll()

        est_lines, max_cap, overflows = estimate_page_fit(
            parsed,
            lyric_font_size=draft.lyric_font_size,
            columns=draft.columns,
            column_split_line=draft.column_split_line,
            font_name=self._get_font_name(),
        )
        if est_lines == 0:
            fit_state = ("Chưa có nội dung", theme.TEXT_SECONDARY, theme.BG_SUBTLE)
        elif overflows:
            fit_state = (
                f"~{est_lines}/{max_cap} dòng · Dễ tràn 1 trang",
                theme.WARNING,
                theme.WARNING_BG,
            )
        else:
            fit_state = (
                f"~{est_lines}/{max_cap} dòng · Vừa 1 trang",
                theme.SUCCESS,
                theme.SUCCESS_BG,
            )
        if fit_state != self._last_fit_state:
            self.lbl_fit.configure(text=fit_state[0], text_color=fit_state[1], fg_color=fit_state[2])
            self._last_fit_state = fit_state

    @staticmethod
    def _resolve_word_default_dir(default_output_dir: Path | None) -> Path:
        if default_output_dir is not None:
            return default_output_dir
        docs = Path.home() / "Documents"
        return docs if docs.exists() else Path.cwd()

    def set_default_output_dir(self, folder: Path | None) -> None:
        self.output_dir = self._resolve_word_default_dir(folder)
        self.refresh_existence_badge()

    def set_default_song_output_dir(self, folder: Path | None) -> None:
        self.song_output_dir = folder
        self.refresh_existence_badge()

    def _is_single_song_mode(self) -> bool:
        return len(self.songs) <= 1

    def _active_local_output_dir(self) -> Path:
        if self._is_single_song_mode():
            return self.song_output_dir or self.output_dir
        return self.output_dir

    def _sync_export_buttons(self) -> None:
        if not hasattr(self, "btn_export_word") or not hasattr(self, "btn_export_individual"):
            return
        if self._is_single_song_mode():
            self.btn_export_individual.pack_forget()
            self.btn_export_word.configure(text="Xuất Word (.docx)", width=156)
            if hasattr(self, "_lbl_word_name"):
                self._lbl_word_name.configure(text="Tên file:")
        else:
            if not self.btn_export_individual.winfo_manager():
                self.btn_export_individual.pack(side="left", padx=(0, 6), before=self.btn_export_word)
            self.btn_export_word.configure(text="Ghép 1 file", width=116)
            if hasattr(self, "_lbl_word_name"):
                self._lbl_word_name.configure(text="Tên file ghép:")

    def set_online_config(self, url: str, pin: str) -> None:
        """Update Google Apps Script Web App URL and PIN for Online Drive operations."""
        self._online_url = str(url or "").strip()
        self._online_pin = str(pin or "").strip()
        self.refresh_existence_badge()

    def _suggested_song_filename(self, draft: SongDraft, index: int) -> str:
        return format_song_filename(draft.title, fallback=f"Bai_{index + 1}")

    def _sync_word_name_entry(self) -> None:
        if not hasattr(self, "entry_word_name"):
            return
        new_mode = EXPORT_MODE_INDIVIDUAL if self._is_single_song_mode() else EXPORT_MODE_MERGED
        if self._last_export_mode != new_mode:
            if self._last_export_mode == EXPORT_MODE_MERGED:
                self._saved_merged_word_name = self.entry_word_name.get()
            self._last_export_mode = new_mode

        self._updating_word_name = True
        try:
            self.entry_word_name.configure(state="normal")
            self.entry_word_name.delete(0, "end")
            if self._is_single_song_mode() and self.songs:
                draft = self.songs[self.active_index]
                display_name = draft.custom_filename.strip() or self._suggested_song_filename(
                    draft, self.active_index
                )
                self.entry_word_name.insert(0, display_name)
            else:
                self.entry_word_name.insert(0, self._saved_merged_word_name)
        finally:
            self._updating_word_name = False
        self._sync_export_buttons()
        self.refresh_existence_badge()

    def _on_word_name_typed(self) -> None:
        if self._updating_word_name or self._loading_song:
            return
        current_text = self.entry_word_name.get()
        if self._is_single_song_mode() and self.songs:
            draft = self.songs[self.active_index]
            cleaned = current_text.strip()
            suggested = self._suggested_song_filename(draft, self.active_index)
            draft.custom_filename = "" if (not cleaned or cleaned == suggested) else cleaned
        else:
            self._saved_merged_word_name = current_text
        self._schedule_existence_badge_refresh()

    def _schedule_existence_badge_refresh(self, delay_ms: int = 100) -> None:
        if self._badge_after_id is not None:
            try:
                self.after_cancel(self._badge_after_id)
            except Exception:
                pass
        self._badge_after_id = self.after(delay_ms, self.refresh_existence_badge)

    def refresh_existence_badge(self) -> None:
        self._badge_after_id = None
        if not hasattr(self, "lbl_exists_badge") or not self.winfo_exists():
            return
        name = self.entry_word_name.get().strip() if hasattr(self, "entry_word_name") else ""
        bucket = "songs" if self._is_single_song_mode() else "list"
        local_dir = self._active_local_output_dir()
        if self._song_search_index is not None and name:
            exists_local, exists_online = self._song_search_index.check_file_existence(
                "word", bucket, name, local_dir=local_dir
            )
        else:
            exists_local, exists_online = False, False
        text, txt_col, bg_col = format_existence_badge(exists_local, exists_online)
        self.lbl_exists_badge.configure(text=text, text_color=txt_col, fg_color=bg_col)

    def _on_save_target_changed(self, value: str) -> None:
        self.refresh_existence_badge()

    def _load_docx_paths(self, paths: list[Path]) -> int:
        """Load one or more .docx files into self.songs, replacing a single untouched empty draft."""
        if not paths:
            return 0
        self._save_current_song_fields()

        imported_drafts: list[SongDraft] = []
        for raw_path in paths:
            song_inputs = import_songs_from_docx(Path(raw_path))
            for item in song_inputs:
                imported_drafts.append(
                    SongDraft(
                        title=item.title,
                        raw_text=item.raw_text,
                        lyric_font_size=item.lyric_font_size,
                        title_font_size=item.title_font_size,
                        columns=2 if item.columns >= 2 else 1,
                        column_split_line=item.column_split_line,
                    )
                )

        if not imported_drafts:
            return 0

        is_single_empty = (
            len(self.songs) == 1
            and self.songs[0].title.strip() == ""
            and self.songs[0].raw_text.strip() == ""
        )
        if is_single_empty:
            self.songs = imported_drafts
            first_new_index = 0
        else:
            first_new_index = len(self.songs)
            self.songs.extend(imported_drafts)

        self._load_song_into_fields(first_new_index)
        self._set_word_status(
            f"Đã nhập {len(imported_drafts)} bài từ file Word (.docx).", "success"
        )
        return len(imported_drafts)

    def _import_local_docx_files(self) -> None:
        selected = filedialog.askopenfilenames(
            parent=self,
            title="Chọn một hoặc nhiều file Word (.docx)",
            filetypes=[("Word files", "*.docx"), ("All files", "*.*")],
        )
        if not selected:
            return
        try:
            self._load_docx_paths([Path(p) for p in selected])
        except Exception as exc:
            self._set_word_status("Lỗi: Không thể đọc file Word (.docx).", "danger")
            messagebox.showerror(
                "Không thể mở file Word",
                f"Đã xảy ra lỗi khi đọc file Word:\n{exc}",
                parent=self,
            )

    def _open_online_library_dialog(self) -> None:
        client = build_drive_client(
            self._online_url, self._online_pin, cache_root=self._online_cache_root
        )
        if client is None:
            self._set_word_status("Chưa cấu hình Link Kho Online trong Cài đặt.", "warning")
            messagebox.showwarning(
                "Chưa cấu hình Kho Online",
                "Vui lòng mở Cài đặt và nhập Link Google Apps Script Web App trước khi dùng Kho Online.",
                parent=self,
            )
            return
        if self._online_dialog is not None and self._online_dialog.winfo_exists():
            self._online_dialog.lift()
            self._online_dialog.focus_force()
            return
        self._online_dialog = OnlineLibraryDialog(
            self,
            kind="word",
            bucket="songs",
            client=client,
            on_confirm=self._on_online_docx_confirmed,
        )

    def _on_online_docx_confirmed(self, paths: list[Path]) -> None:
        if not paths:
            return
        try:
            self._load_docx_paths(paths)
        except Exception as exc:
            self._set_word_status("Lỗi: Không thể đọc file Word tải từ Kho Online.", "danger")
            messagebox.showerror(
                "Không thể mở file Word Online",
                f"Đã xảy ra lỗi khi đọc file Word từ Kho Online:\n{exc}",
                parent=self,
            )

    def _set_word_status(self, text: str, kind: str = "neutral") -> None:
        self._word_status_kind = kind
        self.lbl_word_status.configure(text=text, text_color=theme.status_color(kind))

    def _export_word(self, *, export_mode: str | None = None) -> None:
        if self._is_busy:
            return
        self._save_current_song_fields()
        non_empty = [s for s in self.songs if s.title.strip() or s.raw_text.strip()]
        if not non_empty:
            messagebox.showwarning("Chưa có nội dung", "Vui lòng nhập ít nhất 1 bài hát trước khi xuất Word.", parent=self)
            return

        if export_mode is None:
            export_mode = EXPORT_MODE_INDIVIDUAL if self._is_single_song_mode() else EXPORT_MODE_MERGED
        override_single_name = ""

        save_target = self.seg_save_target.get()
        save_local = save_target in (SAVE_TARGET_LOCAL, SAVE_TARGET_BOTH)
        save_online = save_target in (SAVE_TARGET_ONLINE, SAVE_TARGET_BOTH)

        drive_client = (
            build_drive_client(self._online_url, self._online_pin, cache_root=self._online_cache_root)
            if save_online
            else None
        )
        if save_online and drive_client is None:
            self._set_word_status("Chưa cấu hình Link Kho Online trong Cài đặt.", "danger")
            messagebox.showerror(
                "Chưa cấu hình Kho Online",
                "Vui lòng mở Cài đặt và nhập Link Google Apps Script Web App trước khi lưu lên Kho Online.",
                parent=self,
            )
            return

        merged_filename = ""
        if export_mode == EXPORT_MODE_MERGED:
            out_name = self.entry_word_name.get().strip()
            if not out_name:
                messagebox.showwarning("Thiếu tên file", "Vui lòng nhập tên file Word đầu ra.", parent=self)
                return
            if _INVALID_FILENAME_RE.search(out_name):
                messagebox.showwarning(
                    "Tên file không hợp lệ",
                    'Tên file không được chứa các ký tự: \\ / : * ? " < > |',
                    parent=self,
                )
                return
            merged_filename = out_name if out_name.lower().endswith(".docx") else f"{out_name}.docx"

            if save_local:
                local_merged_path = self.output_dir / merged_filename
                if local_merged_path.exists():
                    overwrite = messagebox.askyesno(
                        "File đã tồn tại",
                        f"File '{local_merged_path.name}' đã tồn tại.\nBạn có muốn ghi đè không?",
                        parent=self,
                    )
                    if not overwrite:
                        return

        song_inputs = [
            SongInput(
                title=s.title,
                raw_text=s.raw_text,
                lyric_font_size=s.lyric_font_size,
                title_font_size=s.title_font_size,
                columns=s.columns,
                smart_chord_only=False,
                strip_structure_brackets=True,
                column_split_line=s.column_split_line,
                custom_filename=(
                    s.custom_filename.strip()
                    or (override_single_name if len(non_empty) == 1 else "")
                ),
            )
            for s in non_empty
        ]

        if export_mode == EXPORT_MODE_INDIVIDUAL and save_local:
            local_song_dir = self.song_output_dir or self.output_dir
            planned_stems = plan_individual_docx_stems(song_inputs)
            existing = [
                f"{stem}.docx"
                for stem in planned_stems
                if (local_song_dir / f"{stem}.docx").exists()
            ]
            if existing:
                preview_names = "\n".join(f"• {name}" for name in existing[:5])
                if len(existing) > 5:
                    preview_names += f"\n... và {len(existing) - 5} file khác"
                overwrite = messagebox.askyesno(
                    "File đã tồn tại",
                    f"File sau đã tồn tại trong thư mục đích:\n{preview_names}\n\nBạn có muốn ghi đè không?",
                    parent=self,
                )
                if not overwrite:
                    return

        temp_dir_obj: tempfile.TemporaryDirectory[str] | None = None
        async_upload_started = False
        try:
            if save_local:
                target_dir = (
                    (self.song_output_dir or self.output_dir)
                    if export_mode == EXPORT_MODE_INDIVIDUAL
                    else self.output_dir
                )
                try:
                    target_dir.mkdir(parents=True, exist_ok=True)
                except OSError as exc:
                    friendly = theme.format_file_save_error(exc, target_dir, "Microsoft Word")
                    self._set_word_status(f"Lỗi: {friendly.splitlines()[0]}", "danger")
                    messagebox.showerror("Không thể tạo thư mục lưu", friendly, parent=self)
                    return
            else:
                temp_dir_obj = tempfile.TemporaryDirectory(prefix="tool_slide_word_online_")
                target_dir = Path(temp_dir_obj.name)

            if export_mode == EXPORT_MODE_INDIVIDUAL:
                try:
                    exported_paths = export_songs_individually(
                        song_inputs,
                        target_dir,
                        font_name=self._get_font_name(),
                    )
                except Exception as exc:
                    friendly = theme.format_file_save_error(exc, target_dir, "Microsoft Word")
                    self._set_word_status(f"Lỗi: {friendly.splitlines()[0]}", "danger")
                    messagebox.showerror("Không thể xuất file Word", friendly, parent=self)
                    return
            else:
                out_path = target_dir / merged_filename
                try:
                    saved = export_songs_to_word(
                        song_inputs,
                        out_path,
                        font_name=self._get_font_name(),
                    )
                    exported_paths = [saved]
                except Exception as exc:
                    friendly = theme.format_file_save_error(exc, out_path, "Microsoft Word")
                    self._set_word_status(f"Lỗi: {friendly.splitlines()[0]}", "danger")
                    messagebox.showerror("Không thể xuất file Word", friendly, parent=self)
                    return

            if save_local and exported_paths:
                self.last_output_path = exported_paths[0]
                self.btn_open_word.configure(state="normal")
                self.btn_open_word_dir.configure(state="normal")

            if save_online and drive_client is not None:
                upload_items = [(p, p.name) for p in exported_paths]
                marshaled_prompt = make_threadsafe_overwrite_prompt(
                    self,
                    self._safe_after,
                    self._prompt_online_overwrite,
                    is_closed=lambda: self._closed,
                )
                self._is_busy = True
                self.btn_export_word.configure(state="disabled")
                self.btn_export_individual.configure(state="disabled")
                self._set_word_status("Đang tải lên Kho Online...", "neutral")
                worker_temp_dir = temp_dir_obj
                total_exported = len(exported_paths)

                target_bucket = "songs" if export_mode == EXPORT_MODE_INDIVIDUAL else "list"

                def _upload_worker() -> None:
                    uploaded = 0
                    skipped = 0
                    errors: list[str] = []
                    try:
                        uploaded, skipped, errors = upload_files_with_confirmation(
                            self,
                            drive_client,
                            "word",
                            upload_items,
                            prompt_fn=marshaled_prompt,
                            bucket=target_bucket,
                        )
                    except Exception as exc:
                        errors = [str(exc) or "Không thể tải file lên Kho Online."]
                    finally:
                        if worker_temp_dir is not None:
                            worker_temp_dir.cleanup()
                    self._safe_after(
                        lambda: self._on_online_upload_done(
                            uploaded,
                            skipped,
                            errors,
                            total_exported=total_exported,
                            save_local=save_local,
                        )
                    )

                async_upload_started = True
                threading.Thread(target=_upload_worker, daemon=True).start()
                return

            if export_mode == EXPORT_MODE_INDIVIDUAL:
                self._set_word_status(
                    f"Đã xuất {len(exported_paths)} file Word riêng tại: {target_dir.name}",
                    "success",
                )
            else:
                self._set_word_status(
                    f"Đã xuất {len(song_inputs)} bài (mỗi bài 1 trang): {exported_paths[0].name}",
                    "success",
                )
            self.refresh_existence_badge()
        finally:
            if temp_dir_obj is not None and not async_upload_started:
                temp_dir_obj.cleanup()

    def _on_online_upload_done(
        self,
        uploaded: int,
        skipped: int,
        errors: list[str],
        *,
        total_exported: int,
        save_local: bool,
    ) -> None:
        self._is_busy = False
        if uploaded > 0 and self._song_search_index is not None:
            self._song_search_index.invalidate_online("word")
        if not self.winfo_exists():
            return
        self.btn_export_word.configure(state="normal")
        self.btn_export_individual.configure(state="normal")
        self.refresh_existence_badge()
        status_text, status_kind = format_online_upload_status(
            uploaded,
            skipped,
            errors,
            total=total_exported,
            local_saved_label=f"{total_exported} file" if save_local else "",
            item_label="bài Word",
        )
        self._set_word_status(status_text, status_kind)
        if errors:
            messagebox.showerror(
                "Lỗi tải lên Kho Online",
                "\n".join(errors),
                parent=self,
            )

    def apply_theme_colors(self) -> None:
        """Retheme all existing Tab 1 widgets in-place without cascading redundant child redraws."""
        theme.retheme_frame_fast(self, fg_color="transparent", bg_color=theme.BG_APP)
        for card in (self._song_bar, self._cfg_bar, self._left_card, self._right_card, self._bottom_bar):
            theme.retheme_frame_fast(
                card, fg_color=theme.BG_SURFACE, border_color=theme.BORDER_LIGHT, bg_color=theme.BG_APP
            )

        for primary_btn in (self.btn_add_song, self.btn_export_word):
            theme.recolor_button_fast(
                primary_btn,
                fg_color=theme.ACCENT,
                hover_color=theme.ACCENT_HOVER,
                text_color=theme.ACCENT_TEXT,
            )
        for btn in (
            self.btn_import_online,
            self.btn_toggle_typo,
            self.btn_export_individual,
            self._btn_trim_edges,
            self._btn_load_txt,
            self.btn_split_prev,
            self.btn_split_auto,
            self.btn_split_next,
            self.btn_open_word,
            self.btn_open_word_dir,
        ):
            theme.recolor_button_fast(
                btn,
                fg_color=theme.BG_SUBTLE,
                hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_PRIMARY,
                border_color=theme.BORDER,
            )
        theme.recolor_button_fast(
            self.btn_delete_song,
            hover_color=theme.DANGER_BG,
            text_color=theme.DANGER,
            border_color=theme.DANGER_BORDER,
        )

        for lbl in (self._lbl_title, self._lbl_left_hdr, self._lbl_right_hdr, self._lbl_word_name):
            lbl.configure(text_color=theme.TEXT_PRIMARY)
        for lbl in (
            self._lbl_font_size,
            self._lbl_font_name,
            self._lbl_save_target,
        ):
            lbl.configure(text_color=theme.TEXT_SECONDARY)
        self.lbl_word_status.configure(text_color=theme.status_color(self._word_status_kind))
        self.refresh_existence_badge()

        for entry in (self.entry_title, self.entry_word_name):
            entry.configure(
                fg_color=theme.BG_EDITOR,
                border_color=theme.BORDER,
                text_color=theme.TEXT_PRIMARY,
                placeholder_text_color=theme.TEXT_MUTED,
            )
            if hasattr(entry, "_entry"):
                entry._entry.configure(insertbackground=theme.TEXT_PRIMARY)
        self.txt_input.configure(
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            scrollbar_button_color=theme.BORDER,
            scrollbar_button_hover_color=theme.TEXT_MUTED,
        )
        self.txt_input._textbox.configure(
            bg=theme.BG_EDITOR,
            fg=theme.TEXT_PRIMARY,
            insertbackground=theme.TEXT_PRIMARY,
        )
        theme.sync_scrollable_frame_theme(self.song_pills_scroll, fg_color=theme.BG_SURFACE)
        for sb in (self.preview_scroll, self.preview_two_col_scroll):
            sb.configure(
                button_color=theme.BORDER,
                button_hover_color=theme.TEXT_MUTED,
            )

        for seg in (self.seg_columns, self.seg_save_target):
            theme.sync_segmented_button_theme(seg)
        for combo in (self.opt_font_size, self.opt_font_name):
            combo.configure(
                fg_color=theme.BG_EDITOR,
                border_color=theme.BORDER,
                button_color=theme.BORDER,
                button_hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_PRIMARY,
                dropdown_fg_color=theme.BG_SURFACE,
                dropdown_hover_color=theme.BG_HOVER,
                dropdown_text_color=theme.TEXT_PRIMARY,
            )
            if hasattr(combo, "_entry"):
                combo._entry.configure(insertbackground=theme.TEXT_PRIMARY)

        theme.retheme_frame_fast(
            self._preview_wrap, fg_color=theme.BG_PREVIEW, border_color=theme.BORDER_LIGHT, bg_color=theme.BG_SURFACE
        )
        theme.retheme_frame_fast(
            self.preview_two_col_frame, fg_color=theme.BG_PREVIEW, bg_color=theme.BG_PREVIEW
        )
        theme.retheme_frame_fast(
            self._cols_container, fg_color=theme.BG_PREVIEW, bg_color=theme.BG_PREVIEW
        )
        self._col_divider.configure(fg_color=theme.BORDER)
        self.preview_title_label.configure(bg=theme.BG_PREVIEW, fg=theme.TEXT_PRIMARY)
        for widget in (self.preview_text, self.preview_col_left, self.preview_col_right):
            widget.configure(bg=theme.BG_PREVIEW, fg=theme.TEXT_PRIMARY)

        # Force re-apply song pills, preview tags, and fit badge colors
        if hasattr(self, "_title_autocomplete"):
            self._title_autocomplete.apply_theme_colors()
        self._song_pill_states = [None] * len(self._song_pills)
        self._refresh_song_pills()
        self._last_preview_tag_key = None
        self._last_fit_state = None
        self._update_preview()

    def set_song_search_index(self, index: SongSearchIndex | None) -> None:
        self._song_search_index = index
        if hasattr(self, "_title_autocomplete"):
            self._title_autocomplete.set_search_index(index)

    def dismiss_autocomplete(self) -> None:
        if hasattr(self, "_title_autocomplete"):
            self._title_autocomplete.dismiss()

    def _capture_title_before_search_edit(self) -> None:
        if self._loading_song or not self.songs:
            return
        self._title_before_search_edit = self.songs[self.active_index].title

    def _restore_active_title(self, original_title: str) -> None:
        if not self.songs:
            return
        draft = self.songs[self.active_index]
        draft.title = original_title
        with self._title_autocomplete.suppress():
            self.entry_title.delete(0, "end")
            if original_title:
                self.entry_title.insert(0, original_title)
        self._refresh_song_pills()
        self._sync_word_name_entry()
        self._update_preview()

    def _ask_song_apply_mode(self, song_title: str) -> str:
        if self._prompt_song_apply_mode is not None:
            return str(self._prompt_song_apply_mode(song_title) or "cancel")
        dlg = SongApplyModeDialog(self, song_title)
        self.wait_window(dlg)
        return dlg.result

    def _on_autocomplete_song_selected(self, item: SongSearchItem) -> None:
        if not self.songs or self._song_search_index is None:
            return
        if self._is_busy:
            self._set_word_status("Đang xử lý tác vụ khác, vui lòng đợi xong rồi chọn bài.", "neutral")
            return
        self._save_current_song_fields()
        active_draft = self.songs[self.active_index]
        original_title = (
            self._title_before_search_edit
            if self._title_before_search_edit is not None
            else active_draft.title
        )
        self._title_before_search_edit = None

        has_content = bool(active_draft.raw_text.strip())
        mode = "replace"
        if has_content:
            mode = self._ask_song_apply_mode(item.display_name)
            if not self.winfo_exists():
                return
            if mode == "cancel":
                self._restore_active_title(original_title)
                return
            if mode == "append":
                self._restore_active_title(original_title)

        self._autocomplete_load_gen += 1
        req_gen = self._autocomplete_load_gen

        if item.local_path is not None and item.local_path.is_file():
            self._apply_autocomplete_file(item.local_path, item.display_name, mode, active_draft, req_gen)
            return

        self._set_word_status(f"Đang tải bài '{item.display_name}' từ Kho Online...", "neutral")
        search_index = self._song_search_index

        def _download_worker() -> None:
            try:
                path = search_index.resolve_song_file(item)
            except Exception as exc:
                err = str(exc) or "Không thể tải bài từ Kho Online."
                self._safe_after(
                    lambda: (
                        self._set_word_status(f"Lỗi tải bài '{item.display_name}': {err}", "danger")
                        if req_gen == self._autocomplete_load_gen
                        else None
                    )
                )
                return
            self._safe_after(
                lambda: self._apply_autocomplete_file(path, item.display_name, mode, active_draft, req_gen)
            )

        threading.Thread(target=_download_worker, daemon=True).start()

    def _apply_autocomplete_file(
        self,
        path: Path,
        fallback_title: str,
        mode: str,
        target_draft: SongDraft,
        req_gen: int,
    ) -> None:
        if not self.winfo_exists() or req_gen != self._autocomplete_load_gen:
            return
        try:
            imported = import_songs_from_docx(path)
        except Exception as exc:
            self._set_word_status(f"Không thể đọc file '{path.name}': {exc}", "danger")
            return
        if not imported:
            self._set_word_status(f"File '{path.name}' không có nội dung bài hát.", "danger")
            return

        first = imported[0]
        raw_title = (first.title or "").strip()
        new_title = fallback_title if (not raw_title or raw_title == path.stem) else raw_title
        new_raw = first.raw_text or ""
        new_cols = 2 if first.columns >= 2 else 1

        self._save_current_song_fields()
        if mode == "append":
            self.songs.append(SongDraft(title=new_title, raw_text=new_raw, columns=new_cols))
            self._load_song_into_fields(len(self.songs) - 1)
        else:
            try:
                idx = self.songs.index(target_draft)
            except ValueError:
                self.songs.append(SongDraft(title=new_title, raw_text=new_raw, columns=new_cols))
                idx = len(self.songs) - 1
            else:
                target_draft.title = new_title
                target_draft.raw_text = new_raw
                target_draft.columns = new_cols
                target_draft.column_split_line = None
                target_draft.custom_filename = ""
            self._load_song_into_fields(idx)

        self._set_word_status("", "neutral")

    def get_songs_snapshot(self) -> list[tuple[str, str]]:
        """Save active editor changes and return all (title, raw_text) drafts for Tab 2."""
        self._save_current_song_fields()
        return [(song.title, song.raw_text) for song in self.songs]

    def _open_last_word(self) -> None:
        if self.last_output_path and self.last_output_path.exists():
            os.startfile(str(self.last_output_path))

    def _open_last_folder(self) -> None:
        if self.last_output_path and self.last_output_path.parent.exists():
            os.startfile(str(self.last_output_path.parent))
