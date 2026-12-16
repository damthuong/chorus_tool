"""Tab 2: Multi-song chord cleaner & Word exporter (Cách 1 song-list workflow)."""

from __future__ import annotations

import os
import re
import tkinter as tk
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

from core.chord_cleaner import (
    ParsedLine,
    estimate_page_fit,
    parse_song_lyrics,
    split_lines_for_two_columns,
    split_songs_from_text,
)
from core.word_exporter import SongInput, export_songs_to_word
from ui import theme

_INVALID_FILENAME_RE = re.compile(r'[\\/:*?"<>|]')


@dataclass
class SongDraft:
    """Editable state for a single song page inside the Word export list."""

    title: str = ""
    raw_text: str = ""
    lyric_font_size: int = 20
    title_font_size: int = 24
    columns: int = 1
    column_split_line: int | None = None


class ChordWordTab(ctk.CTkFrame):
    """Multi-song chord removal and per-page Word layout configurator."""

    def __init__(self, master, default_output_dir: Path | None = None) -> None:
        super().__init__(master, fg_color="transparent")
        self.songs: list[SongDraft] = [SongDraft()]
        self.active_index: int = 0
        self.output_dir: Path = self._resolve_word_default_dir(default_output_dir)
        self.last_output_path: Path | None = None
        self._loading_song = False
        self._last_effective_split: int = 1
        self._last_total_lines: int = 0
        self._preview_after_id: str | None = None
        self._font_name_after_id: str | None = None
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
        self._update_preview()

    def _build_song_list_bar(self) -> None:
        bar = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._song_bar = bar
        bar.grid(row=0, column=0, sticky="ew", pady=(0, theme.GAP))
        bar.grid_columnconfigure(0, weight=1)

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
            width=96,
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

        self.btn_song_up = ctk.CTkButton(controls, text="Lên", width=48, command=self._move_song_up, **btn_cfg)
        self.btn_song_up.pack(side="left", padx=(0, 4))

        self.btn_song_down = ctk.CTkButton(controls, text="Xuống", width=54, command=self._move_song_down, **btn_cfg)
        self.btn_song_down.pack(side="left", padx=(0, 4))

        self.btn_split_batch = ctk.CTkButton(
            controls,
            text="Tách theo ---",
            width=90,
            command=self._split_current_by_separator,
            **btn_cfg,
        )
        self.btn_split_batch.pack(side="left", padx=(0, 4))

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
        cfg.grid_columnconfigure(1, weight=1)

        self._lbl_title = ctk.CTkLabel(
            cfg,
            text="Tiêu đề bài:",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_PRIMARY,
        )
        self._lbl_title.grid(row=0, column=0, padx=(14, 8), pady=10, sticky="w")

        self.entry_title = ctk.CTkEntry(
            cfg,
            placeholder_text="Tên bài hát (xuất Word cỡ 24, in đậm, căn giữa)",
            placeholder_text_color=theme.TEXT_MUTED,
            font=(theme.FONT_UI, 13),
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            height=34,
            corner_radius=6,
        )
        self.entry_title.grid(row=0, column=1, padx=(0, 14), pady=10, sticky="ew")
        self.entry_title.bind("<KeyRelease>", lambda _e: self._on_title_typed())

        right_opts = ctk.CTkFrame(cfg, fg_color="transparent")
        right_opts.grid(row=0, column=2, padx=(0, 14), pady=10, sticky="e")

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
        self.seg_columns.pack(side="left", padx=(0, 10))

        self._lbl_font_size = ctk.CTkLabel(
            right_opts,
            text="Cỡ chữ:",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
        )
        self._lbl_font_size.pack(side="left", padx=(0, 5))

        self.opt_font_size = ctk.CTkComboBox(
            right_opts,
            values=["14", "16", "18", "20", "22"],
            width=70,
            height=30,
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
        self.opt_font_size.pack(side="left", padx=(0, 10))
        self.opt_font_size.bind("<KeyRelease>", lambda _e: self._on_font_size_typed())
        self.opt_font_size.bind("<Return>", lambda _e: self._commit_font_size_input())
        self.opt_font_size.bind("<FocusOut>", lambda _e: self._commit_font_size_input())

        self._lbl_font_name = ctk.CTkLabel(
            right_opts,
            text="Font:",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
        )
        self._lbl_font_name.pack(side="left", padx=(0, 5))

        self.opt_font_name = ctk.CTkComboBox(
            right_opts,
            values=["Times New Roman", "Arial", "Calibri", "Tahoma", "Cambria"],
            width=146,
            height=30,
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
        self.opt_font_name.pack(side="left", padx=(0, 10))
        self.opt_font_name.bind("<KeyRelease>", lambda _e: self._on_font_name_typed())
        self.opt_font_name.bind("<Return>", lambda _e: self._on_font_name_changed(self.opt_font_name.get()))
        self.opt_font_name.bind("<FocusOut>", lambda _e: self._on_font_name_changed(self.opt_font_name.get()))

        self.var_strip_brackets = ctk.BooleanVar(value=False)
        self.chk_strip_brackets = ctk.CTkCheckBox(
            right_opts,
            text="Bỏ ngoặc [ ] cấu trúc",
            variable=self.var_strip_brackets,
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_PRIMARY,
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            border_color=theme.BORDER,
            checkbox_width=18,
            checkbox_height=18,
            command=self._update_preview,
        )
        self.chk_strip_brackets.pack(side="left")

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

        self._btn_paste = ctk.CTkButton(left_btns, text="Dán", width=52, command=self._paste_from_clipboard, **mini_btn)
        self._btn_paste.pack(side="left", padx=(0, 4))
        self._btn_load_txt = ctk.CTkButton(left_btns, text="Mở .txt", width=66, command=self._load_txt_file, **mini_btn)
        self._btn_load_txt.pack(side="left", padx=(0, 4))
        self._btn_clear_txt = ctk.CTkButton(left_btns, text="Xóa", width=50, command=self._clear_editor, **mini_btn)
        self._btn_clear_txt.pack(side="left")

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
        right_hdr.grid_columnconfigure(0, weight=1)

        self._lbl_right_hdr = ctk.CTkLabel(
            right_hdr,
            text="Xem trước bản sạch (chuẩn Word)",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
        )
        self._lbl_right_hdr.grid(row=0, column=0, sticky="w")

        right_hdr_controls = ctk.CTkFrame(right_hdr, fg_color="transparent")
        right_hdr_controls.grid(row=0, column=1, sticky="e")

        self.col_split_controls = ctk.CTkFrame(right_hdr_controls, fg_color="transparent")
        self.btn_split_prev = ctk.CTkButton(
            self.col_split_controls,
            text="◀",
            width=26,
            command=lambda: self._shift_column_split(-1),
            **mini_btn,
        )
        self.btn_split_prev.pack(side="left", padx=(0, 3))

        self.btn_split_auto = ctk.CTkButton(
            self.col_split_controls,
            text="Tự động",
            width=74,
            command=self._reset_column_split,
            **mini_btn,
        )
        self.btn_split_auto.pack(side="left", padx=(0, 3))

        self.btn_split_next = ctk.CTkButton(
            self.col_split_controls,
            text="▶",
            width=26,
            command=lambda: self._shift_column_split(1),
            **mini_btn,
        )
        self.btn_split_next.pack(side="left", padx=(0, 8))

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

        self._lbl_word_name = ctk.CTkLabel(
            bottom,
            text="Tên file Word:",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
        )
        self._lbl_word_name.grid(row=0, column=0, sticky="w", padx=(16, 10), pady=(12, 8))

        self.entry_word_name = ctk.CTkEntry(
            bottom,
            placeholder_text="Ví dụ: Tuyen_tap_bai_hat",
            placeholder_text_color=theme.TEXT_MUTED,
            font=(theme.FONT_UI, 13),
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            height=36,
            corner_radius=6,
        )
        self.entry_word_name.insert(0, "Loi_bai_hat_sach")
        self.entry_word_name.grid(row=0, column=1, sticky="ew", padx=(0, 10), pady=(12, 8))

        folder_box = ctk.CTkFrame(bottom, fg_color="transparent")
        folder_box.grid(row=0, column=2, sticky="e", padx=(0, 16), pady=(12, 8))

        self.lbl_word_folder = ctk.CTkLabel(
            folder_box,
            text="",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
        )
        self.lbl_word_folder.pack(side="left", padx=(0, 8))
        self._update_folder_label()

        self._btn_word_folder = ctk.CTkButton(
            folder_box,
            text="Đổi thư mục",
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            height=32,
            width=98,
            corner_radius=6,
            command=self._choose_output_dir,
        )
        self._btn_word_folder.pack(side="left")

        action_row = ctk.CTkFrame(bottom, fg_color="transparent")
        action_row.grid(row=1, column=0, columnspan=3, sticky="ew", padx=16, pady=(2, 12))
        action_row.grid_columnconfigure(0, weight=1)

        self.lbl_word_status = ctk.CTkLabel(
            action_row,
            text="",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
            anchor="w",
        )
        self.lbl_word_status.grid(row=0, column=0, sticky="w", padx=(0, 12))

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
            width=76,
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
            width=92,
            corner_radius=theme.RADIUS,
            state="disabled",
            command=self._open_last_folder,
        )
        self.btn_open_word_dir.pack(side="left", padx=(0, 10))

        self.btn_export_word = ctk.CTkButton(
            btns,
            text="Xuất file Word (.docx)",
            font=(theme.FONT_UI, 13, "bold"),
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
            height=38,
            width=176,
            corner_radius=theme.RADIUS,
            command=self._export_word,
        )
        self.btn_export_word.pack(side="left")

    def _save_current_song_fields(self) -> None:
        if self._loading_song or not self.songs:
            return
        draft = self.songs[self.active_index]
        draft.title = self.entry_title.get()
        draft.raw_text = self.txt_input.get("1.0", "end-1c")
        draft.columns = 2 if self.seg_columns.get() == "2 cột" else 1
        draft.lyric_font_size = self._parse_font_size(
            self.opt_font_size.get(), fallback=draft.lyric_font_size
        )

    def _load_song_into_fields(self, index: int) -> None:
        if self._preview_after_id is not None:
            try:
                self.after_cancel(self._preview_after_id)
            except Exception:
                pass
            self._preview_after_id = None
        self._loading_song = True
        try:
            self.active_index = index
            draft = self.songs[index]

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
            if len(short_title) > 18:
                short_title = short_title[:16] + "..."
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
        self._set_btn_state("song_up", self.btn_song_up, "normal" if self.active_index > 0 else "disabled")
        self._set_btn_state(
            "song_down", self.btn_song_down, "normal" if self.active_index < total - 1 else "disabled"
        )
        self._set_btn_state("song_del", self.btn_delete_song, "normal" if total > 1 else "disabled")

    def _set_btn_state(self, key: str, btn: ctk.CTkButton, state: str) -> None:
        if self._btn_states.get(key) != state:
            btn.configure(state=state)
            self._btn_states[key] = state

    def _create_song_pill(self) -> ctk.CTkButton:
        pill = ctk.CTkButton(
            self.song_pills_scroll,
            text="",
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            height=30,
            corner_radius=6,
        )
        pill.configure(command=lambda item=pill: self._switch_song_pill(item))
        return pill

    def _switch_song_pill(self, pill: ctk.CTkButton) -> None:
        try:
            index = self._song_pills.index(pill)
        except ValueError:
            return
        self._switch_song(index)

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
        removed_pill = self._song_pills.pop(self.active_index)
        removed_pill.destroy()
        self._song_pill_states.pop(self.active_index)
        del self.songs[self.active_index]
        next_idx = min(self.active_index, len(self.songs) - 1)
        self._load_song_into_fields(next_idx)

    def _split_current_by_separator(self) -> None:
        self._save_current_song_fields()
        current = self.songs[self.active_index]
        chunks = split_songs_from_text(current.raw_text)
        if len(chunks) <= 1:
            messagebox.showinfo(
                "Tách bài theo ---",
                "Không tìm thấy dấu phân cách '---' giữa các bài trong ô nội dung hiện tại.",
                parent=self,
            )
            return

        new_drafts = [
            SongDraft(
                title=title or (current.title if idx == 0 else ""),
                raw_text=body,
                lyric_font_size=current.lyric_font_size,
                title_font_size=current.title_font_size,
                columns=current.columns,
            )
            for idx, (title, body) in enumerate(chunks)
        ]
        self.songs[self.active_index : self.active_index + 1] = new_drafts
        self._load_song_into_fields(self.active_index)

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
        self._schedule_preview_update()

    def _on_lyric_typed(self) -> None:
        self._save_current_song_fields()
        self._schedule_preview_update()

    def _on_field_changed(self) -> None:
        self._save_current_song_fields()
        self._refresh_song_pills()
        self._update_preview()

    def _on_columns_changed(self, _value: str) -> None:
        self._save_current_song_fields()
        self._refresh_song_pills()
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
            smart_chord_only=True,
            strip_structure_brackets=self.var_strip_brackets.get(),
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
        )
        if est_lines == 0:
            fit_state = ("Chưa có nội dung", theme.TEXT_SECONDARY, theme.BG_SUBTLE)
        elif overflows:
            fit_state = (
                f"~{est_lines}/{max_cap} dòng · Dễ tràn 1 trang (gợi ý giảm cỡ chữ / 2 cột)",
                theme.WARNING,
                theme.WARNING_BG,
            )
        else:
            col_txt = "2 cột" if draft.columns == 2 else "1 cột"
            fit_state = (
                f"~{est_lines}/{max_cap} dòng ({col_txt}, {draft.lyric_font_size}pt) · Vừa 1 trang",
                theme.SUCCESS,
                theme.SUCCESS_BG,
            )
        if fit_state != self._last_fit_state:
            self.lbl_fit.configure(text=fit_state[0], text_color=fit_state[1], fg_color=fit_state[2])
            self._last_fit_state = fit_state

    @staticmethod
    def _resolve_word_default_dir(default_output_dir: Path | None) -> Path:
        if default_output_dir is not None and default_output_dir.is_dir():
            return default_output_dir
        docs = Path.home() / "Documents"
        return docs if docs.exists() else Path.cwd()

    def set_default_output_dir(self, folder: Path | None) -> None:
        self.output_dir = self._resolve_word_default_dir(folder)
        self._update_folder_label()

    def _choose_output_dir(self) -> None:
        chosen = filedialog.askdirectory(
            parent=self, title="Chọn thư mục lưu file Word", initialdir=str(self.output_dir)
        )
        if chosen:
            self.output_dir = Path(chosen)
            self._update_folder_label()

    def _set_word_status(self, text: str, kind: str = "neutral") -> None:
        self._word_status_kind = kind
        self.lbl_word_status.configure(text=text, text_color=theme.status_color(kind))

    def _update_folder_label(self) -> None:
        text = str(self.output_dir)
        if len(text) > 34:
            text = "..." + text[-31:]
        self.lbl_word_folder.configure(text=f"Lưu tại: {text}")

    def _export_word(self) -> None:
        self._save_current_song_fields()
        non_empty = [s for s in self.songs if s.title.strip() or s.raw_text.strip()]
        if not non_empty:
            messagebox.showwarning("Chưa có nội dung", "Vui lòng nhập ít nhất 1 bài hát trước khi xuất Word.", parent=self)
            return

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

        out_path = self.output_dir / out_name
        if out_path.suffix.lower() != ".docx":
            out_path = out_path.with_suffix(".docx")

        if out_path.exists():
            overwrite = messagebox.askyesno(
                "File đã tồn tại",
                f"File '{out_path.name}' đã tồn tại.\nBạn có muốn ghi đè không?",
                parent=self,
            )
            if not overwrite:
                return

        strip_brackets = self.var_strip_brackets.get()
        song_inputs = [
            SongInput(
                title=s.title,
                raw_text=s.raw_text,
                lyric_font_size=s.lyric_font_size,
                title_font_size=s.title_font_size,
                columns=s.columns,
                smart_chord_only=True,
                strip_structure_brackets=strip_brackets,
                column_split_line=s.column_split_line,
            )
            for s in non_empty
        ]

        try:
            saved = export_songs_to_word(
                song_inputs,
                out_path,
                font_name=self._get_font_name(),
            )
        except Exception as exc:
            self._set_word_status(f"Lỗi: {exc}", "danger")
            messagebox.showerror("Không thể xuất file Word", str(exc), parent=self)
            return

        self.last_output_path = saved
        self._set_word_status(
            f"Đã xuất {len(song_inputs)} bài (mỗi bài 1 trang): {saved.name}", "success"
        )
        self.btn_open_word.configure(state="normal")
        self.btn_open_word_dir.configure(state="normal")

    def apply_theme_colors(self) -> None:
        """Retheme all existing Tab 2 widgets in-place without destroying/rebuilding."""
        for card in (self._song_bar, self._cfg_bar, self._left_card, self._right_card, self._bottom_bar):
            card.configure(fg_color=theme.BG_SURFACE, border_color=theme.BORDER_LIGHT)

        self.btn_add_song.configure(
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
        )
        self.btn_export_word.configure(
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
        )
        for btn in (
            self.btn_song_up,
            self.btn_song_down,
            self.btn_split_batch,
            self._btn_paste,
            self._btn_load_txt,
            self._btn_clear_txt,
            self.btn_split_prev,
            self.btn_split_auto,
            self.btn_split_next,
            self._btn_word_folder,
            self.btn_open_word,
            self.btn_open_word_dir,
        ):
            btn.configure(
                fg_color=theme.BG_SUBTLE,
                hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_PRIMARY,
                border_color=theme.BORDER,
            )
        self.btn_delete_song.configure(
            hover_color=theme.DANGER_BG,
            text_color=theme.DANGER,
            border_color=theme.DANGER_BORDER,
        )

        for lbl in (self._lbl_title, self._lbl_left_hdr, self._lbl_right_hdr, self._lbl_word_name):
            lbl.configure(text_color=theme.TEXT_PRIMARY)
        for lbl in (self._lbl_font_size, self._lbl_font_name, self.lbl_word_folder):
            lbl.configure(text_color=theme.TEXT_SECONDARY)
        self.lbl_word_status.configure(text_color=theme.status_color(self._word_status_kind))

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

        theme.sync_segmented_button_theme(self.seg_columns)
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
        self.chk_strip_brackets.configure(
            text_color=theme.TEXT_PRIMARY,
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            border_color=theme.BORDER,
        )

        self._preview_wrap.configure(fg_color=theme.BG_PREVIEW, border_color=theme.BORDER_LIGHT)
        self.preview_two_col_frame.configure(fg_color=theme.BG_PREVIEW)
        self._cols_container.configure(fg_color=theme.BG_PREVIEW)
        self._col_divider.configure(fg_color=theme.BORDER)
        self.preview_title_label.configure(bg=theme.BG_PREVIEW, fg=theme.TEXT_PRIMARY)
        for widget in (self.preview_text, self.preview_col_left, self.preview_col_right):
            widget.configure(bg=theme.BG_PREVIEW, fg=theme.TEXT_PRIMARY)

        # Force re-apply song pills, preview tags, and fit badge colors
        self._song_pill_states = [None] * len(self._song_pills)
        self._refresh_song_pills()
        self._last_preview_tag_key = None
        self._last_fit_state = None
        self._update_preview()

    def _open_last_word(self) -> None:
        if self.last_output_path and self.last_output_path.exists():
            os.startfile(str(self.last_output_path))

    def _open_last_folder(self) -> None:
        if self.last_output_path and self.last_output_path.parent.exists():
            os.startfile(str(self.last_output_path.parent))
