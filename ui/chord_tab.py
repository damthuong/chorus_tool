"""Tab 2: Multi-song chord cleaner & Word exporter (Cách 1 song-list workflow)."""

from __future__ import annotations

import os
import tkinter as tk
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

from core.chord_cleaner import estimate_page_fit, parse_song_lyrics, split_songs_from_text
from core.word_exporter import SongInput, export_songs_to_word
from ui import theme


@dataclass
class SongDraft:
    """Editable state for a single song page inside the Word export list."""

    title: str = ""
    raw_text: str = ""
    lyric_font_size: int = 20
    title_font_size: int = 24
    columns: int = 1


class ChordWordTab(ctk.CTkFrame):
    """Multi-song chord removal and per-page Word layout configurator."""

    def __init__(self, master) -> None:
        super().__init__(master, fg_color="transparent")
        self.songs: list[SongDraft] = [SongDraft()]
        self.active_index: int = 0
        self.output_dir: Path = Path.home() / "Documents"
        if not self.output_dir.exists():
            self.output_dir = Path.cwd()
        self.last_output_path: Path | None = None
        self._loading_song = False
        self._song_pills: list[ctk.CTkButton] = []
        self._song_pill_states: list[tuple[str, bool] | None] = []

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
        bar.grid(row=0, column=0, sticky="ew", pady=(0, theme.GAP))
        bar.grid_columnconfigure(0, weight=1)

        self.song_pills_scroll = ctk.CTkScrollableFrame(
            bar,
            orientation="horizontal",
            height=40,
            fg_color="transparent",
        )
        self.song_pills_scroll.grid(row=0, column=0, sticky="ew", padx=(12, 8), pady=6)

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

        self.btn_song_up = ctk.CTkButton(controls, text="Lên", width=50, command=self._move_song_up, **btn_cfg)
        self.btn_song_up.pack(side="left", padx=(0, 4))

        self.btn_song_down = ctk.CTkButton(controls, text="Xuống", width=56, command=self._move_song_down, **btn_cfg)
        self.btn_song_down.pack(side="left", padx=(0, 4))

        self.btn_split_batch = ctk.CTkButton(
            controls,
            text="Tách theo ---",
            width=92,
            command=self._split_current_by_separator,
            **btn_cfg,
        )
        self.btn_split_batch.pack(side="left", padx=(0, 4))

        self.btn_delete_song = ctk.CTkButton(
            controls,
            text="Xóa bài",
            width=70,
            font=(theme.FONT_UI, 12),
            fg_color="transparent",
            hover_color="#FEE2E2",
            text_color=theme.DANGER,
            border_width=1,
            border_color="#FCA5A5",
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
        cfg.grid(row=1, column=0, sticky="ew", pady=(0, theme.GAP))
        cfg.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            cfg,
            text="Tiêu đề bài:",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_PRIMARY,
        ).grid(row=0, column=0, padx=(14, 8), pady=10, sticky="w")

        self.entry_title = ctk.CTkEntry(
            cfg,
            placeholder_text="Tên bài hát (xuất Word cỡ 24, in đậm, căn giữa)",
            font=(theme.FONT_UI, 13),
            fg_color=theme.BG_SURFACE,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            height=34,
            corner_radius=6,
        )
        self.entry_title.grid(row=0, column=1, padx=(0, 14), pady=10, sticky="ew")
        self.entry_title.bind("<KeyRelease>", lambda _e: self._on_field_changed())

        right_opts = ctk.CTkFrame(cfg, fg_color="transparent")
        right_opts.grid(row=0, column=2, padx=(0, 14), pady=10, sticky="e")

        ctk.CTkLabel(
            right_opts,
            text="Bố cục:",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
        ).pack(side="left", padx=(0, 6))

        self.seg_columns = ctk.CTkSegmentedButton(
            right_opts,
            values=["1 cột", "2 cột"],
            font=(theme.FONT_UI, 12, "bold"),
            fg_color=theme.BORDER_LIGHT,
            selected_color=theme.BG_SURFACE,
            selected_hover_color=theme.BG_SURFACE,
            unselected_color=theme.BORDER_LIGHT,
            unselected_hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=2,
            height=30,
            command=self._on_columns_changed,
        )
        self.seg_columns.set("1 cột")
        self.seg_columns.pack(side="left", padx=(0, 12))

        ctk.CTkLabel(
            right_opts,
            text="Cỡ chữ lời:",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
        ).pack(side="left", padx=(0, 6))

        self.opt_font_size = ctk.CTkOptionMenu(
            right_opts,
            values=["14", "16", "18", "20", "22"],
            width=68,
            height=30,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            button_color=theme.BORDER,
            button_hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            dropdown_fg_color=theme.BG_SURFACE,
            dropdown_text_color=theme.TEXT_PRIMARY,
            command=self._on_font_size_changed,
        )
        self.opt_font_size.set("20")
        self.opt_font_size.pack(side="left", padx=(0, 12))

        ctk.CTkLabel(
            right_opts,
            text="Font:",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
        ).pack(side="left", padx=(0, 6))

        self.opt_font_name = ctk.CTkOptionMenu(
            right_opts,
            values=["Times New Roman", "Arial", "Calibri"],
            width=146,
            height=30,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            button_color=theme.BORDER,
            button_hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            dropdown_fg_color=theme.BG_SURFACE,
            dropdown_text_color=theme.TEXT_PRIMARY,
            command=lambda _v: self._update_preview(),
        )
        self.opt_font_name.set("Times New Roman")
        self.opt_font_name.pack(side="left", padx=(0, 12))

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
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        left.grid_columnconfigure(0, weight=1)
        left.grid_rowconfigure(1, weight=1)

        left_hdr = ctk.CTkFrame(left, fg_color="transparent")
        left_hdr.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 6))
        left_hdr.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            left_hdr,
            text="Lời bài hát gốc (có hợp âm)",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
        ).grid(row=0, column=0, sticky="w")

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

        ctk.CTkButton(left_btns, text="Dán", width=52, command=self._paste_from_clipboard, **mini_btn).pack(
            side="left", padx=(0, 4)
        )
        ctk.CTkButton(left_btns, text="Mở .txt", width=66, command=self._load_txt_file, **mini_btn).pack(
            side="left", padx=(0, 4)
        )
        ctk.CTkButton(left_btns, text="Xóa", width=50, command=self._clear_editor, **mini_btn).pack(side="left")

        self.txt_input = ctk.CTkTextbox(
            left,
            font=(theme.FONT_UI, 13),
            fg_color=theme.BG_APP,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            text_color=theme.TEXT_PRIMARY,
            corner_radius=6,
            wrap="word",
        )
        self.txt_input.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 14))
        self.txt_input.bind("<KeyRelease>", lambda _e: self._on_field_changed())

        # Right card: Styled Live Preview
        right = ctk.CTkFrame(
            split,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        right.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(1, weight=1)

        right_hdr = ctk.CTkFrame(right, fg_color="transparent")
        right_hdr.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 6))
        right_hdr.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            right_hdr,
            text="Xem trước bản sạch (chuẩn Word)",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
        ).grid(row=0, column=0, sticky="w")

        self.lbl_fit = ctk.CTkLabel(
            right_hdr,
            text="0 dòng",
            font=(theme.FONT_UI, 11, "bold"),
            text_color=theme.SUCCESS,
            fg_color=theme.SUCCESS_BG,
            corner_radius=5,
            padx=8,
            pady=2,
        )
        self.lbl_fit.grid(row=0, column=1, sticky="e")

        preview_wrap = ctk.CTkFrame(
            right,
            fg_color=theme.BG_APP,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=6,
        )
        preview_wrap.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 14))
        preview_wrap.grid_columnconfigure(0, weight=1)
        preview_wrap.grid_rowconfigure(0, weight=1)

        self.preview_text = tk.Text(
            preview_wrap,
            wrap="word",
            bg=theme.BG_SURFACE,
            fg=theme.TEXT_PRIMARY,
            relief="flat",
            padx=18,
            pady=14,
            font=(theme.FONT_WORD_PREVIEW, 13),
            state="disabled",
            cursor="arrow",
        )
        self.preview_text.grid(row=0, column=0, sticky="nsew", padx=4, pady=4)

        scroll = ctk.CTkScrollbar(preview_wrap, command=self.preview_text.yview)
        scroll.grid(row=0, column=1, sticky="ns", pady=4, padx=(0, 4))
        self.preview_text.configure(yscrollcommand=scroll.set)

        self._configure_preview_tags()

    def _configure_preview_tags(self) -> None:
        font_family = self.opt_font_name.get() if hasattr(self, "opt_font_name") else theme.FONT_WORD_PREVIEW
        self.preview_text.tag_configure(
            "title",
            font=(font_family, 16, "bold"),
            justify="center",
            spacing1=4,
            spacing3=10,
            foreground=theme.TEXT_PRIMARY,
        )
        self.preview_text.tag_configure(
            "structure",
            font=(font_family, 13, "bold italic"),
            justify="left",
            spacing1=6,
            spacing3=2,
            foreground=theme.TEXT_PRIMARY,
        )
        self.preview_text.tag_configure(
            "lyric",
            font=(font_family, 13),
            justify="left",
            spacing3=2,
            foreground=theme.TEXT_PRIMARY,
        )
        self.preview_text.tag_configure(
            "empty",
            font=(font_family, 8),
            spacing3=4,
        )

    def _build_bottom_bar(self) -> None:
        bottom = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        bottom.grid(row=3, column=0, sticky="ew")
        bottom.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            bottom,
            text="Tên file Word:",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
        ).grid(row=0, column=0, sticky="w", padx=(16, 10), pady=(12, 8))

        self.entry_word_name = ctk.CTkEntry(
            bottom,
            placeholder_text="Ví dụ: Tuyen_tap_bai_hat",
            font=(theme.FONT_UI, 13),
            fg_color=theme.BG_SURFACE,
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

        ctk.CTkButton(
            folder_box,
            text="Đổi thư mục",
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            height=34,
            width=100,
            corner_radius=6,
            command=self._choose_output_dir,
        ).pack(side="left")

        action_row = ctk.CTkFrame(bottom, fg_color="transparent")
        action_row.grid(row=1, column=0, columnspan=3, sticky="ew", padx=16, pady=(2, 12))
        action_row.grid_columnconfigure(0, weight=1)

        self.lbl_word_status = ctk.CTkLabel(
            action_row,
            text="Mỗi bài hát sẽ tự động nằm trên 1 trang riêng trong file Word.",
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
            height=38,
            width=80,
            corner_radius=theme.RADIUS,
            state="disabled",
            command=self._open_last_word,
        )
        self.btn_open_word.pack(side="left", padx=(0, 8))

        self.btn_open_word_dir = ctk.CTkButton(
            btns,
            text="Mở thư mục",
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            height=38,
            width=96,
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
        draft.lyric_font_size = int(self.opt_font_size.get())

    def _load_song_into_fields(self, index: int) -> None:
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
        self.btn_song_up.configure(state="normal" if self.active_index > 0 else "disabled")
        self.btn_song_down.configure(state="normal" if self.active_index < total - 1 else "disabled")
        self.btn_delete_song.configure(state="normal" if total > 1 else "disabled")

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

    def _on_field_changed(self) -> None:
        self._save_current_song_fields()
        self._refresh_song_pills()
        self._update_preview()

    def _on_columns_changed(self, _value: str) -> None:
        self._save_current_song_fields()
        self._refresh_song_pills()
        self._update_preview()

    def _on_font_size_changed(self, _value: str) -> None:
        self._save_current_song_fields()
        self._update_preview()

    def _paste_from_clipboard(self) -> None:
        try:
            clip = self.clipboard_get()
        except tk.TclError:
            return
        self.txt_input.insert("insert", clip)
        self._on_field_changed()

    def _load_txt_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Chọn file văn bản bài hát",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")],
        )
        if not path:
            return
        content = Path(path).read_text(encoding="utf-8", errors="replace")
        self.txt_input.delete("1.0", "end")
        self.txt_input.insert("1.0", content)
        self._on_field_changed()

    def _clear_editor(self) -> None:
        self.txt_input.delete("1.0", "end")
        self._on_field_changed()

    def _update_preview(self) -> None:
        self._configure_preview_tags()
        draft = self.songs[self.active_index]
        parsed = parse_song_lyrics(
            draft.raw_text,
            song_title=draft.title,
            smart_chord_only=True,
            strip_structure_brackets=self.var_strip_brackets.get(),
        )

        self.preview_text.configure(state="normal")
        self.preview_text.delete("1.0", "end")

        if not parsed:
            self.preview_text.insert("end", "Dán đoạn nhạc có hợp âm ở khung bên trái để xem trước...", "lyric")
        else:
            for item in parsed:
                if item.kind == "empty":
                    self.preview_text.insert("end", "\n", "empty")
                    continue
                if item.kind == "title":
                    self.preview_text.insert("end", item.plain_text + "\n", "title")
                elif item.kind == "structure":
                    self.preview_text.insert("end", item.plain_text + "\n", "structure")
                else:
                    for seg in item.segments:
                        tag = "structure" if (seg.bold and seg.italic) else "lyric"
                        self.preview_text.insert("end", seg.text, tag)
                    self.preview_text.insert("end", "\n", "lyric")

        self.preview_text.configure(state="disabled")

        est_lines, max_cap, overflows = estimate_page_fit(
            parsed,
            lyric_font_size=draft.lyric_font_size,
            columns=draft.columns,
        )
        if est_lines == 0:
            self.lbl_fit.configure(
                text="Chưa có nội dung",
                text_color=theme.TEXT_SECONDARY,
                fg_color=theme.BG_SUBTLE,
            )
        elif overflows:
            self.lbl_fit.configure(
                text=f"~{est_lines}/{max_cap} dòng · Dễ tràn 1 trang (gợi ý giảm cỡ chữ / 2 cột)",
                text_color=theme.WARNING,
                fg_color=theme.WARNING_BG,
            )
        else:
            col_txt = "2 cột" if draft.columns == 2 else "1 cột"
            self.lbl_fit.configure(
                text=f"~{est_lines}/{max_cap} dòng ({col_txt}, {draft.lyric_font_size}pt) · Vừa 1 trang",
                text_color=theme.SUCCESS,
                fg_color=theme.SUCCESS_BG,
            )

    def _choose_output_dir(self) -> None:
        chosen = filedialog.askdirectory(title="Chọn thư mục lưu file Word", initialdir=str(self.output_dir))
        if chosen:
            self.output_dir = Path(chosen)
            self._update_folder_label()

    def _update_folder_label(self) -> None:
        text = str(self.output_dir)
        if len(text) > 34:
            text = "..." + text[-31:]
        self.lbl_word_folder.configure(text=f"Lưu tại: {text}")

    def _export_word(self) -> None:
        self._save_current_song_fields()
        non_empty = [s for s in self.songs if s.title.strip() or s.raw_text.strip()]
        if not non_empty:
            messagebox.showwarning("Chưa có nội dung", "Vui lòng nhập ít nhất 1 bài hát trước khi xuất Word.")
            return

        out_name = self.entry_word_name.get().strip()
        if not out_name:
            messagebox.showwarning("Thiếu tên file", "Vui lòng nhập tên file Word đầu ra.")
            return

        out_path = self.output_dir / out_name
        if out_path.suffix.lower() != ".docx":
            out_path = out_path.with_suffix(".docx")

        if out_path.exists():
            overwrite = messagebox.askyesno(
                "File đã tồn tại",
                f"File '{out_path.name}' đã tồn tại.\nBạn có muốn ghi đè không?",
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
            )
            for s in non_empty
        ]

        try:
            saved = export_songs_to_word(
                song_inputs,
                out_path,
                font_name=self.opt_font_name.get(),
            )
        except Exception as exc:
            self.lbl_word_status.configure(text=f"Lỗi: {exc}", text_color=theme.DANGER)
            messagebox.showerror("Không thể xuất file Word", str(exc))
            return

        self.last_output_path = saved
        self.lbl_word_status.configure(
            text=f"Đã xuất {len(song_inputs)} bài (mỗi bài 1 trang) → {saved.name}",
            text_color=theme.SUCCESS,
        )
        self.btn_open_word.configure(state="normal")
        self.btn_open_word_dir.configure(state="normal")

    def _open_last_word(self) -> None:
        if self.last_output_path and self.last_output_path.exists():
            os.startfile(str(self.last_output_path))

    def _open_last_folder(self) -> None:
        if self.last_output_path and self.last_output_path.parent.exists():
            os.startfile(str(self.last_output_path.parent))
