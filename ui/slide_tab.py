"""Tab 2: Generate individual PowerPoint song decks from chord-cleaned lyrics and templates."""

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
from PIL import Image

from core.chord_cleaner import trim_edge_markers
from core.drive_library import DriveLibraryClient
from core.song_search import SongSearchIndex, SongSearchItem
from core.ppt_preview import (
    FirstSlidePreview,
    render_first_slide_previews,
    render_presentation_previews,
)
from core.slide_builder import (
    IMAGE_TEMPLATE_EXTS,
    SlideSpec,
    SongSlideOptions,
    TemplatePreviewStyle,
    build_song_slides,
    create_song_presentation,
    discover_templates_in_dir,
    extract_song_display_title,
    format_slides_to_script,
    format_song_filename,
    import_slides_from_pptx,
    parse_script_to_slides,
    read_pptx_template_preview_styles,
    render_slide_preview_image,
)
from ui import theme
from ui.online_library_dialog import (
    build_drive_client,
    format_existence_badge,
    format_online_upload_status,
    make_threadsafe_overwrite_prompt,
    upload_files_with_confirmation,
)
from ui.pill_drag import HorizontalPillDragController
from ui.ppt_tab import SlidePreviewDialog, _configure_preview_card_image, _load_ctk_image
from ui.song_autocomplete import SongApplyModeDialog, SongAutocompleteController

_INVALID_FILENAME_RE = re.compile(r'[\\/:*?"<>|]')

SAVE_TARGET_LOCAL = "Local"
SAVE_TARGET_ONLINE = "Online"
SAVE_TARGET_BOTH = "Cả hai"

_LINES_MODE_LABELS = {
    "2–3 dòng": "balanced_2_3",
    "2 dòng": "max_2",
    "3 dòng": "max_3",
}
_LINES_MODE_TO_LABEL = {v: k for k, v in _LINES_MODE_LABELS.items()}

_BASE_FONT_OPTIONS: list[str] = [
    "Segoe UI",
    "Arial",
    "Calibri",
    "Times New Roman",
    "Tahoma",
    "Georgia",
]
_BASE_FONT_SIZE_OPTIONS: list[str] = ["28", "32", "36", "40", "44", "48", "54"]
_TEMPLATE_OPTION_SUFFIX = " (Mẫu)"

_BASE_TEXT_COLOR_OPTIONS: dict[str, str] = {
    "Trắng": "#FFFFFF",
    "Đen": "#000000",
    "Vàng nhạt": "#FEF08A",
    "Xanh đậm": "#1E3A8A",
}


def _strip_template_option_suffix(value: str) -> str:
    text = str(value or "").strip()
    if text.endswith(_TEMPLATE_OPTION_SUFFIX):
        return text[: -len(_TEMPLATE_OPTION_SUFFIX)].strip()
    return text


def _short_filename(name: str, max_len: int = 34) -> str:
    if len(name) <= max_len:
        return name
    stem, dot, ext = name.rpartition(".")
    if dot and len(ext) <= 5:
        keep = max(8, max_len - len(ext) - 4)
        return f"{stem[:keep]}...{dot}{ext}"
    return name[: max_len - 3] + "..."


def _color_hex_to_display_label(hex_color: str) -> str:
    norm = str(hex_color or "#FFFFFF").strip().upper()
    if not norm.startswith("#") or len(norm) != 7:
        return "Trắng"
    if norm in ("#FFFFFF", "#F8FAFC", "#F9FAFB"):
        return "Trắng"
    if norm in ("#000000", "#0F172A", "#111827", "#1F2937"):
        return "Đen"
    if norm in ("#FEF08A", "#FACC15", "#FFFF00", "#FDE047"):
        return "Vàng nhạt"
    if norm in ("#1E3A8A", "#1D4ED8", "#1E40AF"):
        return "Xanh đậm"
    return norm


@dataclass
class SlideSongDraft:
    """Editable state for a single song inside Tab 2 (Tạo Slide)."""

    title: str = ""
    raw_text: str = ""
    slide_script: str = ""
    script_manually_edited: bool = False
    output_filename: str = ""
    custom_filename_edited: bool = False


class WordSongPickerDialog(ctk.CTkToplevel):
    """Modal dialog letting the user pick 1 or more songs from Tab 1 (Word) to import."""

    def __init__(
        self,
        master,
        songs: list[tuple[str, str]],
        on_confirm: Callable[[list[tuple[str, str]]], None],
    ) -> None:
        super().__init__(master)
        self.title("Chọn bài hát từ Tab Lời Nhạc (Word)")
        self.minsize(480, 320)
        self.configure(fg_color=theme.BG_APP)
        self.transient(master.winfo_toplevel())
        theme.center_toplevel_on_parent(self, master, 580, 430)
        self.grab_set()

        self._songs = songs
        self._on_confirm = on_confirm
        self._vars: list[ctk.BooleanVar] = []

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

        hdr = ctk.CTkFrame(card, fg_color="transparent")
        hdr.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 6))
        hdr.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            hdr,
            text=f"Chọn bài muốn chuyển sang Tạo Slide ({len(songs)} bài):",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_PRIMARY,
        ).grid(row=0, column=0, sticky="w")

        mini_cfg = {
            "font": (theme.FONT_UI, 11),
            "fg_color": theme.BG_SUBTLE,
            "hover_color": theme.BG_HOVER,
            "text_color": theme.TEXT_PRIMARY,
            "border_width": 1,
            "border_color": theme.BORDER,
            "height": 26,
            "corner_radius": 5,
        }
        hdr_btns = ctk.CTkFrame(hdr, fg_color="transparent")
        hdr_btns.grid(row=0, column=1, sticky="e")
        ctk.CTkButton(hdr_btns, text="Chọn hết", width=68, command=lambda: self._set_all(True), **mini_cfg).pack(
            side="left", padx=(0, 4)
        )
        ctk.CTkButton(hdr_btns, text="Bỏ chọn", width=64, command=lambda: self._set_all(False), **mini_cfg).pack(
            side="left"
        )

        list_scroll = ctk.CTkScrollableFrame(
            card,
            fg_color=theme.BG_APP,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            scrollbar_button_color=theme.BORDER,
            scrollbar_button_hover_color=theme.TEXT_MUTED,
            corner_radius=6,
        )
        list_scroll.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 10))
        list_scroll.grid_columnconfigure(0, weight=1)
        theme.install_autohide_scrollable_frame_scrollbar(list_scroll, orientation="vertical")

        for idx, (title, raw_text) in enumerate(songs):
            var = ctk.BooleanVar(value=True)
            self._vars.append(var)
            display_title = extract_song_display_title(
                title, raw_text, fallback=f"Bài {idx + 1} (chưa đặt tiêu đề)"
            )
            line_count = sum(1 for ln in raw_text.splitlines() if ln.strip())

            item_row = ctk.CTkFrame(
                list_scroll,
                fg_color=theme.BG_SURFACE,
                border_width=1,
                border_color=theme.BORDER_LIGHT,
                corner_radius=6,
            )
            item_row.grid(row=idx, column=0, sticky="ew", padx=4, pady=(0, 6))
            item_row.grid_columnconfigure(1, weight=1)

            cb = ctk.CTkCheckBox(
                item_row,
                text="",
                variable=var,
                width=22,
                fg_color=theme.ACCENT,
                hover_color=theme.ACCENT_HOVER,
                border_color=theme.BORDER,
                checkbox_width=18,
                checkbox_height=18,
            )
            cb.grid(row=0, column=0, rowspan=2, padx=(10, 6), pady=8, sticky="n")

            lbl_title = ctk.CTkLabel(
                item_row,
                text=f"Bài {idx + 1}: {display_title}",
                font=(theme.FONT_UI, 12, "bold"),
                text_color=theme.TEXT_PRIMARY,
                anchor="w",
                justify="left",
                wraplength=440,
            )
            lbl_title.grid(row=0, column=1, sticky="ew", padx=(0, 10), pady=(6, 0))

            preview_slides = build_song_slides(raw_text, song_title="", include_title_slide=False)
            first_line = preview_slides[0].lines[0] if preview_slides and preview_slides[0].lines else ""
            meta_text = f"{line_count} dòng · {first_line}" if first_line else f"{line_count} dòng"
            if len(meta_text) > 74:
                meta_text = meta_text[:71] + "..."
            lbl_meta = ctk.CTkLabel(
                item_row,
                text=meta_text,
                font=(theme.FONT_UI, 11),
                text_color=theme.TEXT_MUTED,
                anchor="w",
            )
            lbl_meta.grid(row=1, column=1, sticky="ew", padx=(0, 10), pady=(0, 6))

            for clickable in (item_row, lbl_title, lbl_meta):
                clickable.bind("<Button-1>", lambda _e, v=var: v.set(not v.get()))

        footer = ctk.CTkFrame(card, fg_color="transparent")
        footer.grid(row=2, column=0, sticky="e", padx=14, pady=(0, 12))

        ctk.CTkButton(
            footer,
            text="Hủy",
            width=76,
            height=32,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            corner_radius=6,
            command=self.destroy,
        ).pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            footer,
            text="Chuyển sang Tạo Slide",
            width=158,
            height=32,
            font=(theme.FONT_UI, 12, "bold"),
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
            corner_radius=6,
            command=self._confirm,
        ).pack(side="left")

        self.bind("<Escape>", lambda _e: self.destroy())
        self.bind("<Return>", lambda _e: self._confirm())
        self.focus_set()

    def _set_all(self, value: bool) -> None:
        for var in self._vars:
            var.set(value)

    def _confirm(self) -> None:
        chosen = [song for song, var in zip(self._songs, self._vars) if var.get()]
        if not chosen:
            messagebox.showwarning("Chưa chọn bài", "Vui lòng tick ít nhất 1 bài hát.", parent=self)
            return
        self._on_confirm(chosen)
        self.destroy()


class SongSlideTab(ctk.CTkFrame):
    """Tab 2: Convert chord-cleaned songs into individual PowerPoint files using slide templates."""

    def __init__(
        self,
        master,
        *,
        default_output_dir: Path | None = None,
        template_dir: Path | None = None,
        get_word_songs: Callable[[], list[tuple[str, str]]] | None = None,
        auto_render_templates: bool = True,
        song_search_index: SongSearchIndex | None = None,
    ) -> None:
        super().__init__(master, fg_color="transparent")
        self._get_word_songs = get_word_songs
        self._auto_render_templates: bool = bool(auto_render_templates)
        self._song_search_index: SongSearchIndex | None = song_search_index
        self._prompt_song_apply_mode: Callable[[str], str] | None = None
        self._title_before_search_edit: str | None = None
        self._autocomplete_load_gen: int = 0
        self.songs: list[SlideSongDraft] = [SlideSongDraft()]
        self.active_index: int = 0
        self.output_dir: Path = self._resolve_default_dir(default_output_dir)
        self.template_dir: Path | None = template_dir.resolve() if template_dir is not None else None
        self.last_output_path: Path | None = None
        self._is_busy = False
        self._loading_song = False
        self._preview_after_id: str | None = None
        self._badge_after_id: str | None = None
        self._status_kind: str = "neutral"
        self._tpl_status_kind: str = "neutral"
        self._btn_states: dict[str, str] = {}
        self._song_pills: list[ctk.CTkButton] = []
        self._song_pill_states: list[tuple[str, bool] | None] = []
        self._current_slides: list[SlideSpec] = []
        self._preview_slide_idx: int = 0
        self._stage_img_ref: ctk.CTkImage | None = None
        self._stage_size: tuple[int, int] = (460, 259)
        self._stage_resize_after_id: str | None = None
        self._slide_chips: list[ctk.CTkButton] = []
        self._slide_chip_states: list[tuple[str, bool] | None] = []
        self._cached_bg_key: Path | None = None
        self._cached_bg_pil: Image.Image | None = None
        self._cached_tpl_style_key: Path | None = None
        self._cached_tpl_style: TemplatePreviewStyle = TemplatePreviewStyle()
        self._applied_tpl_style: TemplatePreviewStyle = TemplatePreviewStyle()
        self._color_options_map: dict[str, str] = dict(_BASE_TEXT_COLOR_OPTIONS)

        # Template discovery & preview state (deferred until Tab 2 is opened)
        self._dir_templates: list[Path] = []
        self._template_dir_scanned = False
        self._custom_template_source: Path | None = None
        self._selected_template_source: Path | None = None
        self._template_previews: dict[Path, FirstSlidePreview] = {}
        self._template_cards: list[dict[str, object]] = []
        self._empty_tpl_label: ctk.CTkLabel | None = None
        self._tpl_preview_gen = 0
        self._tpl_collapsed = False
        self._dest_preview_dialog: SlidePreviewDialog | None = None
        self._online_url: str = ""
        self._online_pin: str = ""
        self._online_cache_root: Path | None = None
        self._prompt_online_overwrite: Callable[[str, int], str] | None = None
        self._ui_queue: queue.SimpleQueue[Callable[[], None]] = queue.SimpleQueue()
        self._closed = False
        self._poll_after_id: str | None = None

        self._cache_root = Path(tempfile.gettempdir()) / "tool_slide_cache"
        self._first_slide_cache_dir = self._cache_root / "first_slide_preview"
        self._slide_preview_dir = self._cache_root / "dest_preview"

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        self._build_song_list_bar()
        self._build_settings_bar()
        self._build_editor_preview_split()
        self._build_template_panel()
        self._build_bottom_bar()

        self._load_song_into_fields(0)
        self._sync_left_hint_visibility()
        self._refresh_song_pills()
        self._update_slide_preview()
        self.refresh_existence_badge()
        self.refresh_existence_badge()
        self._refresh_template_cards()
        self._poll_after_id = self.after(20, self._drain_ui_queue)

    @staticmethod
    def _resolve_default_dir(default_output_dir: Path | None) -> Path:
        if default_output_dir is not None:
            return default_output_dir
        docs = Path.home() / "Documents"
        return docs if docs.exists() else Path.cwd()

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
            on_click=self._switch_song_by_index,
            on_swap=self._swap_songs,
            on_refresh_visuals=self._force_refresh_song_pills,
        )

        controls = ctk.CTkFrame(bar, fg_color="transparent")
        controls.grid(row=0, column=1, sticky="e", padx=(0, 12), pady=8)

        self.btn_import_word = ctk.CTkButton(
            controls,
            text="Lấy từ Tab Word",
            font=(theme.FONT_UI, 12, "bold"),
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
            height=32,
            width=126,
            corner_radius=6,
            command=self._import_from_word_tab,
        )
        self.btn_import_word.pack(side="left", padx=(0, 6))

        self.btn_add_song = ctk.CTkButton(
            controls,
            text="+ Thêm bài",
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            height=32,
            width=92,
            corner_radius=6,
            command=self._add_song,
        )
        self.btn_add_song.pack(side="left", padx=(0, 6))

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

    def _build_settings_bar(self) -> None:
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

        # Row 0: Title + collapsible typography toggle (54px default matching Tab 1 & Tab 3)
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
            placeholder_text="Tên bài hát (Slide 1 · Tự gợi ý tên file: Ngợi Khen Cha.pptx)",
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
            kind="ppt",
            search_index=self._song_search_index,
            on_select=self._on_autocomplete_song_selected,
            schedule_ui=self._safe_after,
        )

        # Always include title slide & hide [Verse]/[Chorus] labels by default
        self.var_include_title = ctk.BooleanVar(value=True)
        self.var_hide_structure = ctk.BooleanVar(value=True)

        self._typo_expanded = False
        self.btn_toggle_typo = ctk.CTkButton(
            row0,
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
        self.btn_toggle_typo.grid(row=0, column=2, sticky="e")

        # Row 1: Collapsible typography controls (collapsed by default)
        row1 = ctk.CTkFrame(cfg, fg_color="transparent")
        self._typo_row = row1
        row1.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 10))

        self._lbl_typo_hint = ctk.CTkLabel(
            row1,
            text="Kiểu chữ:",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_SECONDARY,
        )
        self._lbl_typo_hint.pack(side="left", padx=(0, 8))

        self._lbl_font = ctk.CTkLabel(row1, text="Font:", font=(theme.FONT_UI, 12), text_color=theme.TEXT_SECONDARY)
        self._lbl_font.pack(side="left", padx=(0, 4))

        self.opt_font_name = ctk.CTkComboBox(
            row1,
            values=list(_BASE_FONT_OPTIONS),
            width=164,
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
            command=lambda _v: self._update_slide_preview(),
        )
        self.opt_font_name.set("Segoe UI")
        self.opt_font_name.pack(side="left", padx=(0, 12))
        self.opt_font_name.bind("<Return>", lambda _e: self._update_slide_preview())
        self.opt_font_name.bind("<FocusOut>", lambda _e: self._update_slide_preview())

        self._lbl_font_size = ctk.CTkLabel(
            row1, text="Cỡ chữ lời:", font=(theme.FONT_UI, 12), text_color=theme.TEXT_SECONDARY
        )
        self._lbl_font_size.pack(side="left", padx=(0, 4))

        self.opt_font_size = ctk.CTkComboBox(
            row1,
            values=list(_BASE_FONT_SIZE_OPTIONS),
            width=96,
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
            command=lambda _v: self._update_slide_preview(),
        )
        self.opt_font_size.set("36")
        self.opt_font_size.pack(side="left", padx=(0, 12))
        self.opt_font_size.bind("<Return>", lambda _e: self._update_slide_preview())
        self.opt_font_size.bind("<FocusOut>", lambda _e: self._update_slide_preview())

        self._lbl_color = ctk.CTkLabel(row1, text="Màu chữ:", font=(theme.FONT_UI, 12), text_color=theme.TEXT_SECONDARY)
        self._lbl_color.pack(side="left", padx=(0, 4))

        self.opt_text_color = ctk.CTkOptionMenu(
            row1,
            values=list(self._color_options_map.keys()),
            width=106,
            height=28,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            button_color=theme.BORDER,
            button_hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            dropdown_fg_color=theme.BG_SURFACE,
            dropdown_hover_color=theme.BG_HOVER,
            dropdown_text_color=theme.TEXT_PRIMARY,
            corner_radius=6,
            command=lambda _v: self._update_slide_preview(),
        )
        self.opt_text_color.set("Trắng")
        self.opt_text_color.pack(side="left")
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
        split.grid_columnconfigure(0, weight=1, uniform="slide_split")
        split.grid_columnconfigure(1, weight=1, uniform="slide_split")
        split.grid_rowconfigure(0, weight=1)

        # Left card: Single slide script editor (Enterx1 = newline in slide, Enterx2 = next slide)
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
        left_hdr.grid(row=0, column=0, sticky="ew", padx=14, pady=(8, 6))
        left_hdr.grid_columnconfigure(0, weight=1)

        self._lbl_left_hdr = ctk.CTkLabel(
            left_hdr,
            text="Chỉnh Slide",
            font=(theme.FONT_UI, 12, "bold"),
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
            "height": 24,
            "corner_radius": 5,
        }
        self._btn_trim_edges = ctk.CTkButton(
            left_btns, text="Gọn lời", width=64, command=self._trim_editor_edges, **mini_btn
        )
        self._btn_trim_edges.pack(side="left", padx=(0, 4))
        self._btn_load_txt = ctk.CTkButton(left_btns, text="Mở .txt", width=58, command=self._load_txt_file, **mini_btn)
        self._btn_load_txt.pack(side="left")

        self.txt_script = ctk.CTkTextbox(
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
        self.txt_script.bind("<KeyRelease>", lambda _e: self._on_script_typed())
        self.txt_script._textbox.bind("<ButtonRelease-1>", lambda _e: self._sync_preview_to_script_cursor())
        self.txt_script._textbox.bind("<FocusIn>", lambda _e: self._sync_left_hint_visibility(focused=True))
        self.txt_script._textbox.bind("<FocusOut>", lambda _e: self._sync_left_hint_visibility(focused=False))
        self._bind_editor_shortcuts(self.txt_script, self._on_script_typed)
        self.txt_script.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 12))

        # Centered hint overlay inside the left editor, matching the right stage hint visually
        self.lbl_left_hint = ctk.CTkLabel(
            self.txt_script,
            text="Enter 1 lần: xuống dòng trong cùng slide\nEnter 2 lần (dòng trống): sang slide khác",
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_EDITOR,
            text_color=theme.TEXT_MUTED,
            justify="center",
            cursor="xterm",
        )
        self.lbl_left_hint.bind("<Button-1>", self._focus_script_from_hint)
        self.lbl_left_hint.place(relx=0.5, rely=0.5, anchor="center")

        # Right card: Visual 16:9 Live Slide Stage (exact top & bottom alignment with left editor)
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
        right_hdr.grid(row=0, column=0, sticky="ew", padx=14, pady=(8, 6))
        right_hdr.grid_columnconfigure(0, weight=1)

        self._lbl_right_hdr = ctk.CTkLabel(
            right_hdr,
            text="Xem trước Slide (16:9)",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_PRIMARY,
        )
        self._lbl_right_hdr.grid(row=0, column=0, sticky="w")

        nav_box = ctk.CTkFrame(right_hdr, fg_color="transparent")
        nav_box.grid(row=0, column=1, sticky="e")

        nav_btn_cfg = {
            "width": 28,
            "height": 24,
            "font": (theme.FONT_UI, 11, "bold"),
            "fg_color": theme.BG_SUBTLE,
            "hover_color": theme.BG_HOVER,
            "text_color": theme.TEXT_PRIMARY,
            "border_width": 1,
            "border_color": theme.BORDER,
            "corner_radius": 5,
        }
        self.btn_prev_slide = ctk.CTkButton(
            nav_box, text="◀", command=self._go_prev_preview_slide, **nav_btn_cfg
        )
        self.btn_prev_slide.pack(side="left", padx=(0, 6))

        self.lbl_slide_count = ctk.CTkLabel(
            nav_box,
            text="0 slide",
            font=(theme.FONT_UI, 11, "bold"),
            text_color=theme.TEXT_SECONDARY,
            fg_color=theme.BG_SUBTLE,
            corner_radius=5,
            padx=8,
            pady=2,
        )
        self.lbl_slide_count.pack(side="left", padx=(0, 6))

        self.btn_next_slide = ctk.CTkButton(
            nav_box, text="▶", command=self._go_next_preview_slide, **nav_btn_cfg
        )
        self.btn_next_slide.pack(side="left")

        self._stage_frame = ctk.CTkFrame(
            right,
            fg_color=theme.BG_PREVIEW,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=6,
        )
        self._stage_frame.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 12))
        self._stage_frame.grid_columnconfigure(0, weight=1)
        self._stage_frame.grid_rowconfigure(0, weight=1)

        self.lbl_slide_stage = ctk.CTkLabel(
            self._stage_frame,
            text="Nhập lời bài hát hoặc bấm 'Lấy từ Tab Word'\nđể xem trước slide 16:9...",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_MUTED,
            justify="center",
        )
        self.lbl_slide_stage.grid(row=0, column=0, padx=10, pady=10)
        self._stage_frame.bind("<Configure>", self._on_stage_configure)

        self.slide_chips_scroll = ctk.CTkScrollableFrame(
            self._stage_frame,
            orientation="horizontal",
            height=30,
            fg_color=theme.BG_PREVIEW,
            scrollbar_button_color=theme.BORDER,
            scrollbar_button_hover_color=theme.TEXT_MUTED,
        )
        theme.install_autohide_scrollable_frame_scrollbar(self.slide_chips_scroll, orientation="horizontal")

    def _build_template_panel(self) -> None:
        panel = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._tpl_panel = panel
        panel.grid(row=3, column=0, sticky="ew", pady=(0, theme.GAP))
        panel.grid_columnconfigure(0, weight=1)

        hdr = ctk.CTkFrame(panel, fg_color="transparent")
        hdr.grid(row=0, column=0, sticky="ew", padx=14, pady=(8, 4))
        hdr.grid_columnconfigure(0, weight=1)

        self._lbl_tpl_title = ctk.CTkLabel(
            hdr,
            text="Mẫu nền Slide",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_PRIMARY,
        )
        self._lbl_tpl_title.grid(row=0, column=0, sticky="w")

        hdr_right = ctk.CTkFrame(hdr, fg_color="transparent")
        hdr_right.grid(row=0, column=1, sticky="e")

        self.lbl_tpl_status = ctk.CTkLabel(
            hdr_right,
            text="Chưa chọn mẫu (nền tối mặc định)",
            font=(theme.FONT_UI, 11),
            text_color=theme.TEXT_SECONDARY,
        )
        self.lbl_tpl_status.pack(side="left", padx=(0, 8))

        self.btn_pick_custom_tpl = ctk.CTkButton(
            hdr_right,
            text="+ Chọn mẫu khác",
            width=114,
            height=26,
            font=(theme.FONT_UI, 11),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            corner_radius=6,
            command=self._pick_custom_template,
        )
        self.btn_pick_custom_tpl.pack(side="left", padx=(0, 6))

        self.btn_clear_custom_tpl = ctk.CTkButton(
            hdr_right,
            text="Bỏ mẫu ngoài",
            width=92,
            height=26,
            font=(theme.FONT_UI, 11),
            fg_color="transparent",
            hover_color=theme.DANGER_BG,
            text_color=theme.DANGER,
            border_width=1,
            border_color=theme.DANGER_BORDER,
            corner_radius=6,
            command=self._clear_custom_template,
        )

        self.btn_toggle_tpl = ctk.CTkButton(
            hdr_right,
            text="Thu gọn ▾",
            width=80,
            height=26,
            font=(theme.FONT_UI, 11),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            corner_radius=6,
            command=self._toggle_template_strip,
        )
        self.btn_toggle_tpl.pack(side="left")

        self.template_scroll = ctk.CTkScrollableFrame(
            panel,
            orientation="horizontal",
            height=124,
            fg_color=theme.BG_APP,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            scrollbar_button_color=theme.BORDER,
            scrollbar_button_hover_color=theme.TEXT_MUTED,
            corner_radius=6,
        )
        self.template_scroll.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 10))
        theme.install_autohide_scrollable_frame_scrollbar(self.template_scroll, orientation="horizontal")

    def _build_bottom_bar(self) -> None:
        bottom = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._bottom_bar = bottom
        bottom.grid(row=4, column=0, sticky="ew")
        bottom.grid_columnconfigure(1, weight=1)

        self._lbl_output_name = ctk.CTkLabel(
            bottom,
            text="Tên file:",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
        )
        self._lbl_output_name.grid(row=0, column=0, sticky="w", padx=(14, 10), pady=(10, 6))

        self.entry_output_name = ctk.CTkEntry(
            bottom,
            placeholder_text="Ví dụ: Ngợi Khen Cha",
            placeholder_text_color=theme.TEXT_MUTED,
            font=(theme.FONT_UI, 13),
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            height=34,
            corner_radius=6,
        )
        self.entry_output_name.grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=(10, 6))
        self.entry_output_name.bind("<KeyRelease>", lambda _e: self._on_filename_typed())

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

        status_row = ctk.CTkFrame(bottom, fg_color="transparent")
        status_row.grid(row=1, column=0, columnspan=4, sticky="ew", padx=14, pady=(2, 10))
        status_row.grid_columnconfigure(0, weight=1)

        left_status = ctk.CTkFrame(status_row, fg_color="transparent")
        left_status.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        left_status.grid_columnconfigure(0, weight=1)

        self.progress = ctk.CTkProgressBar(
            left_status,
            height=5,
            corner_radius=3,
            fg_color=theme.BG_SUBTLE,
            progress_color=theme.ACCENT,
        )
        self.progress.set(0)
        self.progress.grid(row=0, column=0, sticky="ew", pady=(0, 4))

        self.lbl_status = ctk.CTkLabel(
            left_status,
            text="",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
            anchor="w",
        )
        self.lbl_status.grid(row=1, column=0, sticky="w")

        action_right = ctk.CTkFrame(status_row, fg_color="transparent")
        action_right.grid(row=0, column=1, sticky="e")

        btn_secondary = {
            "font": (theme.FONT_UI, 12),
            "fg_color": theme.BG_SUBTLE,
            "hover_color": theme.BG_HOVER,
            "text_color": theme.TEXT_PRIMARY,
            "border_width": 1,
            "border_color": theme.BORDER,
            "height": 36,
            "corner_radius": theme.RADIUS,
            "state": "disabled",
        }

        self.btn_open_file = ctk.CTkButton(
            action_right,
            text="Mở file",
            width=72,
            command=self._open_last_file,
            **btn_secondary,
        )
        self.btn_open_file.pack(side="left", padx=(0, 6))

        self.btn_open_folder = ctk.CTkButton(
            action_right,
            text="Mở thư mục",
            width=90,
            command=self._open_last_folder,
            **btn_secondary,
        )
        self.btn_open_folder.pack(side="left", padx=(0, 10))

        self.btn_create_ppt = ctk.CTkButton(
            action_right,
            text="Tạo PowerPoint",
            font=(theme.FONT_UI, 13, "bold"),
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
            height=36,
            width=158,
            corner_radius=theme.RADIUS,
            command=self._start_export,
        )
        self.btn_create_ppt.pack(side="left")

    # ── Status & helper utilities ─────────────────────────────────────────────

    def _safe_after(self, callback) -> None:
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
        for attr in ("_poll_after_id", "_preview_after_id", "_stage_resize_after_id", "_badge_after_id"):
            after_id = getattr(self, attr, None)
            if after_id is not None:
                try:
                    self.after_cancel(after_id)
                except Exception:
                    pass
                setattr(self, attr, None)
        super().destroy()

    def set_online_config(self, url: str, pin: str) -> None:
        """Update Google Apps Script Web App URL and PIN for Online Drive operations."""
        self._online_url = str(url or "").strip()
        self._online_pin = str(pin or "").strip()
        self.refresh_existence_badge()

    def _get_drive_client(self) -> DriveLibraryClient | None:
        return build_drive_client(
            self._online_url,
            self._online_pin,
            cache_root=self._online_cache_root,
        )

    def _on_save_target_changed(self, _value: str) -> None:
        self._update_controls_state()
        self.refresh_existence_badge()

    def _set_status(self, text: str, kind: str = "neutral") -> None:
        self._status_kind = kind
        self.lbl_status.configure(text=text, text_color=theme.status_color(kind))

    def _set_tpl_status(self, text: str, kind: str = "neutral") -> None:
        self._tpl_status_kind = kind
        self.lbl_tpl_status.configure(text=text, text_color=theme.status_color(kind))

    def _set_btn_state(self, key: str, btn: ctk.CTkButton, state: str) -> None:
        if self._btn_states.get(key) != state:
            btn.configure(state=state)
            self._btn_states[key] = state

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
        name = self.entry_output_name.get().strip() if hasattr(self, "entry_output_name") else ""
        if self._song_search_index is not None and name:
            exists_local, exists_online = self._song_search_index.check_file_existence(
                "ppt", "songs", name, local_dir=self.output_dir
            )
        else:
            exists_local, exists_online = False, False
        text, txt_col, bg_col = format_existence_badge(exists_local, exists_online)
        self.lbl_exists_badge.configure(text=text, text_color=txt_col, fg_color=bg_col)

    def set_default_output_dir(self, folder: Path | None) -> None:
        self.output_dir = self._resolve_default_dir(folder)
        self.refresh_existence_badge()

    def ensure_templates_scanned(self) -> None:
        """Scan template_dir lazily on first visit and auto-refresh if new files were copied in."""
        if self._template_dir_scanned:
            latest = discover_templates_in_dir(self.template_dir, limit=4)
            if latest == self._dir_templates:
                return
        self._template_dir_scanned = True
        self._scan_template_dir(trigger_render=self._auto_render_templates)

    def set_template_dir(self, folder: Path | None) -> None:
        resolved = folder.resolve() if folder is not None else None
        if resolved == self.template_dir:
            latest = discover_templates_in_dir(self.template_dir, limit=4)
            if self._template_dir_scanned and latest == self._dir_templates:
                return
        self.template_dir = resolved
        self._template_dir_scanned = True
        self._scan_template_dir(trigger_render=self._auto_render_templates)

    # ── Song list & import from Tab 1 (Word) ─────────────────────────────────

    def _bind_editor_shortcuts(self, textbox: ctk.CTkTextbox, on_change: Callable[[], None]) -> None:
        tb = textbox._textbox
        tb.configure(undo=True, autoseparators=True, maxundo=-1, insertbackground=theme.TEXT_PRIMARY)
        tb.bind("<Control-z>", lambda _e: self._undo_textbox(textbox, on_change))
        tb.bind("<Control-Z>", lambda _e: self._undo_textbox(textbox, on_change))
        tb.bind("<Control-y>", lambda _e: self._redo_textbox(textbox, on_change))
        tb.bind("<Control-Y>", lambda _e: self._redo_textbox(textbox, on_change))
        tb.bind("<Control-Shift-z>", lambda _e: self._redo_textbox(textbox, on_change))
        tb.bind("<Control-Shift-Z>", lambda _e: self._redo_textbox(textbox, on_change))
        tb.bind("<Control-a>", lambda _e: self._select_all_textbox(textbox))
        tb.bind("<Control-A>", lambda _e: self._select_all_textbox(textbox))
        tb.bind("<Control-v>", lambda _e: self._paste_into_textbox(textbox, on_change))
        tb.bind("<Control-V>", lambda _e: self._paste_into_textbox(textbox, on_change))

    def _focus_script_from_hint(self, _event=None) -> None:
        self.lbl_left_hint.place_forget()
        self.txt_script._textbox.focus_set()

    def _sync_left_hint_visibility(self, *, focused: bool | None = None) -> None:
        if not hasattr(self, "lbl_left_hint"):
            return
        has_text = bool(self.txt_script.get("1.0", "end-1c").strip())
        if focused is None:
            try:
                focused = self.focus_get() is self.txt_script._textbox
            except Exception:
                focused = False
        if has_text or focused:
            self.lbl_left_hint.place_forget()
        else:
            self.lbl_left_hint.place(relx=0.5, rely=0.5, anchor="center")

    def _active_editor(self) -> tuple[ctk.CTkTextbox, Callable[[], None]]:
        return self.txt_script, self._on_script_typed

    @staticmethod
    def _set_textbox_content(textbox: ctk.CTkTextbox, content: str, *, reset_undo: bool = False) -> None:
        tb = textbox._textbox
        tb.delete("1.0", "end")
        if content:
            tb.insert("1.0", content)
        if reset_undo:
            tb.edit_reset()

    def _generate_script_for_draft(self, draft: SlideSongDraft, opts: SongSlideOptions) -> None:
        auto_slides = build_song_slides(
            draft.raw_text,
            song_title=draft.title,
            lines_mode=opts.lines_mode,
            include_title_slide=False,
            hide_structure_labels=opts.hide_structure_labels,
        )
        draft.slide_script = format_slides_to_script(auto_slides)
        draft.script_manually_edited = False

    def _on_hide_structure_changed(self) -> None:
        """Toggle hiding [Verse]/[Chorus] without ever discarding manual slide edits."""
        if not self.songs:
            return
        self._save_current_song_fields()
        draft = self.songs[self.active_index]
        if not draft.script_manually_edited and draft.raw_text.strip():
            self._generate_script_for_draft(draft, self._collect_options())
            self._set_textbox_content(self.txt_script, draft.slide_script, reset_undo=False)
        self._update_slide_preview()

    def _on_lines_mode_changed(self) -> None:
        """Re-split slides when lines/slide mode changes; preserve manual edits by splitting current script."""
        if not self.songs:
            return
        self._save_current_song_fields()
        draft = self.songs[self.active_index]
        opts = self._collect_options()
        if not draft.script_manually_edited and draft.raw_text.strip():
            self._generate_script_for_draft(draft, opts)
            self._set_textbox_content(self.txt_script, draft.slide_script, reset_undo=False)
        elif draft.slide_script.strip():
            resplit_slides = build_song_slides(
                draft.slide_script,
                song_title=draft.title,
                lines_mode=opts.lines_mode,
                include_title_slide=False,
                hide_structure_labels=opts.hide_structure_labels,
            )
            new_script = format_slides_to_script(resplit_slides)
            if new_script != draft.slide_script:
                tb = self.txt_script._textbox
                tb.configure(autoseparators=False)
                try:
                    tb.edit_separator()
                    tb.delete("1.0", "end")
                    tb.insert("1.0", new_script)
                    tb.edit_separator()
                finally:
                    tb.configure(autoseparators=True)
                draft.slide_script = new_script
        self._update_slide_preview()

    def _save_current_song_fields(self) -> None:
        if self._loading_song or not self.songs:
            return
        draft = self.songs[self.active_index]
        draft.title = self.entry_title.get()
        draft.slide_script = self.txt_script.get("1.0", "end-1c")
        draft.output_filename = self.entry_output_name.get()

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

            self._set_textbox_content(self.txt_script, draft.slide_script, reset_undo=True)

            self.entry_output_name.delete(0, "end")
            suggested = draft.output_filename or (
                format_song_filename(draft.title, fallback="") if draft.title.strip() else ""
            )
            if suggested:
                self.entry_output_name.insert(0, suggested)
                draft.output_filename = suggested
        finally:
            self._loading_song = False

        self._sync_left_hint_visibility()
        self._refresh_song_pills()
        self._update_slide_preview()
        self.refresh_existence_badge()
        self.refresh_existence_badge()

    def _refresh_song_pills(self) -> None:
        while len(self._song_pills) > len(self.songs):
            self._song_pills.pop().destroy()
            self._song_pill_states.pop()
        while len(self._song_pills) < len(self.songs):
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
            self._song_pills.append(pill)
            self._song_pill_states.append(None)

        for idx, (draft, pill) in enumerate(zip(self.songs, self._song_pills)):
            is_active = idx == self.active_index
            short_title = extract_song_display_title(draft.title, draft.raw_text or draft.slide_script, fallback="")
            if len(short_title) > 34:
                short_title = short_title[:32] + "..."
            label = f"Bài {idx + 1}: {short_title}" if short_title else f"Bài {idx + 1}"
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

        self._update_controls_state()

    def _force_refresh_song_pills(self) -> None:
        self._song_pill_states = [None] * len(self._song_pills)
        self._refresh_song_pills()

    def _switch_song_by_index(self, idx: int) -> None:
        if idx != self.active_index and 0 <= idx < len(self.songs):
            self._save_current_song_fields()
            self._load_song_into_fields(idx)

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

    def _add_song(self) -> None:
        self._save_current_song_fields()
        self.songs.append(SlideSongDraft())
        self._load_song_into_fields(len(self.songs) - 1)
        self.entry_title.focus_set()

    def _delete_current_song(self) -> None:
        if len(self.songs) <= 1:
            return
        self._pill_drag.cancel()
        removed = self._song_pills.pop(self.active_index)
        removed.destroy()
        self._song_pill_states.pop(self.active_index)
        del self.songs[self.active_index]
        next_idx = min(self.active_index, len(self.songs) - 1)
        self._load_song_into_fields(next_idx)

    def _import_from_word_tab(self) -> None:
        if self._get_word_songs is None:
            return
        available = [
            (title, raw)
            for title, raw in self._get_word_songs()
            if title.strip() or raw.strip()
        ]
        if not available:
            messagebox.showinfo(
                "Chưa có bài hát",
                "Tab Lời Nhạc (Word) hiện chưa có bài hát nào để chuyển sang.",
                parent=self,
            )
            return
        if len(available) == 1:
            self.import_songs(available)
            return
        WordSongPickerDialog(self, available, on_confirm=self.import_songs)

    def import_songs(self, chosen_songs: list[tuple[str, str]]) -> None:
        """Import one or more (title, raw_text) songs, auto-split into 2-3 line scripts, and open Chỉnh Slide."""
        if not chosen_songs:
            return
        self._save_current_song_fields()
        opts = self._collect_options()
        new_drafts: list[SlideSongDraft] = []
        for title, raw_text in chosen_songs:
            effective_title = extract_song_display_title(title, raw_text, fallback="") if not title.strip() else title.strip()
            draft = SlideSongDraft(
                title=effective_title,
                raw_text=raw_text,
                output_filename=format_song_filename(effective_title, fallback="") if effective_title else "",
                custom_filename_edited=False,
            )
            self._generate_script_for_draft(draft, opts)
            new_drafts.append(draft)

        # Replace single empty placeholder song cleanly instead of leaving an unused Bài 1
        if (
            len(self.songs) == 1
            and not self.songs[0].title.strip()
            and not self.songs[0].raw_text.strip()
            and not self.songs[0].slide_script.strip()
        ):
            self.songs = new_drafts
            target_idx = 0
        else:
            target_idx = len(self.songs)
            self.songs.extend(new_drafts)

        self._load_song_into_fields(target_idx)
        self._set_status(f"Đã lấy {len(new_drafts)} bài từ Tab Lời Nhạc (Word).", "success")

    # ── Editing & Undo/Redo ───────────────────────────────────────────────────

    def _on_title_typed(self) -> None:
        if self._loading_song or not self.songs:
            return
        draft = self.songs[self.active_index]
        draft.title = self.entry_title.get()
        if not draft.custom_filename_edited:
            suggested = format_song_filename(draft.title, fallback="") if draft.title.strip() else ""
            draft.output_filename = suggested
            self.entry_output_name.delete(0, "end")
            if suggested:
                self.entry_output_name.insert(0, suggested)
        self._refresh_song_pills()
        self._schedule_preview_update()
        self._schedule_existence_badge_refresh()

    def _on_filename_typed(self) -> None:
        if self._loading_song or not self.songs:
            return
        draft = self.songs[self.active_index]
        current_name = self.entry_output_name.get()
        draft.output_filename = current_name
        auto_name = format_song_filename(draft.title, fallback="") if draft.title.strip() else ""
        draft.custom_filename_edited = bool(current_name.strip()) and current_name != auto_name
        self._schedule_existence_badge_refresh()

    def _on_script_typed(self) -> None:
        if self._loading_song or not self.songs:
            return
        draft = self.songs[self.active_index]
        draft.slide_script = self.txt_script.get("1.0", "end-1c")
        draft.script_manually_edited = True
        self._sync_left_hint_visibility()
        self._sync_preview_to_script_cursor(update_now=False)
        self._schedule_preview_update()

    def _sync_preview_to_script_cursor(self, *, update_now: bool = True) -> None:
        """Jump the 16:9 slide preview to match whichever block the cursor is inside."""
        if not self.songs:
            return
        try:
            before = self.txt_script._textbox.get("1.0", "insert")
        except Exception:
            return
        normalized = before.replace("\r\n", "\n").replace("\r", "\n").lstrip("\n")
        block_idx = len(re.findall(r"\n[ \t]*\n+", normalized))
        draft = self.songs[self.active_index]
        has_title_slide = bool(self.var_include_title.get()) and bool(draft.title.strip())
        target_idx = block_idx + (1 if has_title_slide else 0)
        if target_idx != self._preview_slide_idx:
            self._preview_slide_idx = target_idx
            if update_now and self._current_slides:
                self._render_active_slide_stage()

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
            self._update_slide_preview()

    def _undo_textbox(self, textbox: ctk.CTkTextbox, on_change: Callable[[], None]) -> str:
        tb = textbox._textbox
        try:
            tb.edit_undo()
        except tk.TclError:
            return "break"
        on_change()
        self._update_slide_preview()
        return "break"

    def _redo_textbox(self, textbox: ctk.CTkTextbox, on_change: Callable[[], None]) -> str:
        tb = textbox._textbox
        try:
            tb.edit_redo()
        except tk.TclError:
            return "break"
        on_change()
        self._update_slide_preview()
        return "break"

    @staticmethod
    def _select_all_textbox(textbox: ctk.CTkTextbox) -> str:
        tb = textbox._textbox
        tb.tag_add("sel", "1.0", "end-1c")
        tb.mark_set("insert", "end-1c")
        tb.see("insert")
        return "break"

    def _paste_into_textbox(self, textbox: ctk.CTkTextbox, on_change: Callable[[], None]) -> str:
        try:
            clip = self.clipboard_get()
        except tk.TclError:
            return "break"
        tb = textbox._textbox
        tb.edit_separator()
        try:
            tb.delete(tb.index("sel.first"), tb.index("sel.last"))
        except tk.TclError:
            pass
        tb.insert("insert", clip)
        tb.edit_separator()
        on_change()
        self._update_slide_preview()
        return "break"

    def _trim_editor_edges(self) -> None:
        textbox, on_change = self._active_editor()
        tb = textbox._textbox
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
        on_change()
        self._update_slide_preview()

    def _load_txt_file(self) -> None:
        path = filedialog.askopenfilename(
            parent=self,
            title="Chọn file văn bản bài hát",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")],
        )
        if not path:
            return
        content = Path(path).read_text(encoding="utf-8", errors="replace")
        textbox, on_change = self._active_editor()
        tb = textbox._textbox
        tb.edit_separator()
        tb.delete("1.0", "end")
        tb.insert("1.0", content)
        tb.edit_separator()
        on_change()
        self._update_slide_preview()

    def _clear_editor(self) -> None:
        textbox, on_change = self._active_editor()
        tb = textbox._textbox
        if not tb.get("1.0", "end-1c"):
            return
        tb.edit_separator()
        tb.delete("1.0", "end")
        tb.edit_separator()
        on_change()
        self._update_slide_preview()

    # ── Options & Live Slide Breakdown Preview ────────────────────────────────

    def _sync_typography_controls_from_template(self) -> None:
        """Populate Font, Font Size, and Color controls, pinning the template's own font/size to the dropdowns."""
        tpl_style = self._resolve_preview_template_style()
        self._applied_tpl_style = tpl_style
        has_template = self._selected_template_source is not None

        font_val = (tpl_style.lyric_font or "Segoe UI").strip()
        if has_template:
            tpl_font_entry = f"{font_val}{_TEMPLATE_OPTION_SUFFIX}"
            font_values = [tpl_font_entry, *_BASE_FONT_OPTIONS]
            self.opt_font_name.configure(values=font_values)
            self.opt_font_name.set(tpl_font_entry)
        else:
            self.opt_font_name.configure(values=list(_BASE_FONT_OPTIONS))
            self.opt_font_name.set(font_val)

        size_val = str(max(12, min(96, round(tpl_style.lyric_size))))
        if has_template:
            tpl_size_entry = f"{size_val}{_TEMPLATE_OPTION_SUFFIX}"
            size_values = [tpl_size_entry, *_BASE_FONT_SIZE_OPTIONS]
            self.opt_font_size.configure(values=size_values)
            self.opt_font_size.set(tpl_size_entry)
        else:
            self.opt_font_size.configure(values=list(_BASE_FONT_SIZE_OPTIONS))
            self.opt_font_size.set(size_val)

        color_hex = (tpl_style.lyric_color_hex or "#FFFFFF").upper()
        color_label = _color_hex_to_display_label(color_hex)
        options_map = dict(_BASE_TEXT_COLOR_OPTIONS)
        if color_label not in options_map:
            options_map[color_label] = color_hex
        self._color_options_map = options_map
        self.opt_text_color.configure(values=list(options_map.keys()))
        self.opt_text_color.set(color_label)

    def _collect_options(self) -> SongSlideOptions:
        lines_mode = "balanced_2_3"
        tpl = self._applied_tpl_style

        raw_font = _strip_template_option_suffix(self.opt_font_name.get())
        font_override = (
            raw_font
            if (raw_font and raw_font.lower() != (tpl.lyric_font or "").strip().lower())
            else None
        )

        raw_size = _strip_template_option_suffix(self.opt_font_size.get())
        size_override: int | None = None
        if raw_size:
            try:
                parsed_sz = max(12, min(96, int(float(raw_size))))
                if parsed_sz != round(tpl.lyric_size):
                    size_override = parsed_sz
            except ValueError:
                size_override = None

        selected_color_label = self.opt_text_color.get()
        selected_hex = self._color_options_map.get(selected_color_label)
        tpl_label = _color_hex_to_display_label(tpl.lyric_color_hex)
        color_override = (
            selected_hex
            if (selected_hex and selected_color_label != tpl_label)
            else None
        )
        return SongSlideOptions(
            lines_mode=lines_mode,
            include_title_slide=bool(self.var_include_title.get()),
            hide_structure_labels=bool(self.var_hide_structure.get()),
            font_name_override=font_override,
            font_size_override=size_override,
            text_color_hex_override=color_override,
        )

    def _build_slides_for_draft(self, draft: SlideSongDraft, opts: SongSlideOptions) -> list[SlideSpec]:
        if draft.slide_script.strip():
            return parse_script_to_slides(
                draft.slide_script,
                song_title=draft.title,
                include_title_slide=opts.include_title_slide,
                hide_structure_labels=opts.hide_structure_labels,
            )
        return build_song_slides(
            draft.raw_text,
            song_title=draft.title,
            lines_mode=opts.lines_mode,
            include_title_slide=opts.include_title_slide,
            hide_structure_labels=opts.hide_structure_labels,
        )

    def _compute_stage_display_size(
        self, avail_w: int, avail_h: int, aspect: float
    ) -> tuple[int, int]:
        ratio = aspect if 0.5 <= aspect <= 3.0 else (16.0 / 9.0)
        if avail_w / max(1, avail_h) > ratio:
            target_h = max(135, avail_h)
            target_w = max(220, round(target_h * ratio))
        else:
            target_w = max(220, avail_w)
            target_h = max(135, round(target_w / ratio))
        return target_w, target_h

    def _on_stage_configure(self, event) -> None:
        avail_w = max(240, int(event.width) - 24)
        avail_h = max(135, int(event.height) - 24)
        self._stage_avail_size = (avail_w, avail_h)
        tpl_style = self._resolve_preview_template_style()
        aspect = tpl_style.slide_width_pt / max(1.0, tpl_style.slide_height_pt)
        target_w, target_h = self._compute_stage_display_size(avail_w, avail_h, aspect)
        if abs(target_w - self._stage_size[0]) < 12 and abs(target_h - self._stage_size[1]) < 8:
            return
        self._stage_size = (target_w, target_h)
        if self._stage_resize_after_id is not None:
            try:
                self.after_cancel(self._stage_resize_after_id)
            except Exception:
                pass
        self._stage_resize_after_id = self.after(55, self._on_stage_resize_debounced)

    def _on_stage_resize_debounced(self) -> None:
        self._stage_resize_after_id = None
        if self.winfo_exists() and self._current_slides:
            self._render_active_slide_stage()

    def _resolve_preview_background_pil(self) -> Image.Image | None:
        tpl = self._selected_template_source
        if tpl is None:
            self._cached_bg_key = None
            self._cached_bg_pil = None
            return None
        bg_path: Path | None = None
        if tpl.suffix.lower() in IMAGE_TEMPLATE_EXTS and tpl.is_file():
            bg_path = tpl
        else:
            info = self._template_previews.get(tpl.resolve())
            if info is not None:
                if info.background_path is not None and info.background_path.is_file():
                    bg_path = info.background_path
                elif info.thumbnail_path is not None and info.thumbnail_path.is_file():
                    bg_path = info.thumbnail_path
        if bg_path is None:
            return None
        if self._cached_bg_key == bg_path and self._cached_bg_pil is not None:
            return self._cached_bg_pil
        try:
            with Image.open(bg_path) as img:
                loaded = img.convert("RGB").copy()
            self._cached_bg_key = bg_path
            self._cached_bg_pil = loaded
            return loaded
        except Exception:
            return None

    def _resolve_preview_template_style(self) -> TemplatePreviewStyle:
        tpl = self._selected_template_source
        if tpl is None:
            self._cached_tpl_style_key = None
            self._cached_tpl_style = TemplatePreviewStyle()
            return self._cached_tpl_style
        if self._cached_tpl_style_key == tpl:
            return self._cached_tpl_style
        self._cached_tpl_style = read_pptx_template_preview_styles(tpl)
        self._cached_tpl_style_key = tpl
        return self._cached_tpl_style

    def _go_prev_preview_slide(self) -> None:
        if self._preview_slide_idx > 0:
            self._preview_slide_idx -= 1
            self._render_active_slide_stage()

    def _go_next_preview_slide(self) -> None:
        if self._preview_slide_idx < len(self._current_slides) - 1:
            self._preview_slide_idx += 1
            self._render_active_slide_stage()

    def _select_preview_slide(self, index: int) -> None:
        if 0 <= index < len(self._current_slides):
            self._preview_slide_idx = index
            self._render_active_slide_stage()

    def _update_slide_preview(self) -> None:
        if not self.songs:
            return
        draft = self.songs[self.active_index]
        opts = self._collect_options()
        slides = self._build_slides_for_draft(draft, opts)
        self._current_slides = slides

        if not slides:
            self._preview_slide_idx = 0
            prev_ref = self._stage_img_ref
            self.lbl_slide_stage.configure(image="")
            self.lbl_slide_stage.configure(
                text="Nhập lời bài hát hoặc bấm 'Lấy từ Tab Word'\nđể xem trước slide 16:9...",
                text_color=theme.TEXT_MUTED,
            )
            self._stage_img_ref = None
            del prev_ref
            self.lbl_slide_count.configure(
                text="0 slide",
                text_color=theme.TEXT_SECONDARY,
                fg_color=theme.BG_SUBTLE,
            )
            self._set_btn_state("prev_slide", self.btn_prev_slide, "disabled")
            self._set_btn_state("next_slide", self.btn_next_slide, "disabled")
            self.slide_chips_scroll.grid_forget()
            while self._slide_chips:
                self._slide_chips.pop().destroy()
                self._slide_chip_states.pop()
            return

        self._preview_slide_idx = max(0, min(self._preview_slide_idx, len(slides) - 1))
        self._render_active_slide_stage()

    def _render_active_slide_stage(self) -> None:
        slides = self._current_slides
        if not slides:
            return
        idx = max(0, min(self._preview_slide_idx, len(slides) - 1))
        self._preview_slide_idx = idx
        spec = slides[idx]
        opts = self._collect_options()
        bg_pil = self._resolve_preview_background_pil()
        tpl_style = self._resolve_preview_template_style()
        aspect = tpl_style.slide_width_pt / max(1.0, tpl_style.slide_height_pt)
        render_w = 720
        render_h = max(240, round(render_w / aspect))

        pil_img = render_slide_preview_image(
            spec,
            width=render_w,
            height=render_h,
            background_image=bg_pil,
            template_style=tpl_style,
            options=opts,
        )
        avail_w, avail_h = getattr(self, "_stage_avail_size", (self._stage_size[0], self._stage_size[1]))
        chip_reserve = 40 if len(slides) >= 2 else 0
        disp_w, disp_h = self._compute_stage_display_size(avail_w, max(120, avail_h - chip_reserve), aspect)
        self._stage_size = (disp_w, disp_h)
        new_ctk_img = ctk.CTkImage(light_image=pil_img, dark_image=pil_img, size=(disp_w, disp_h))
        prev_ref = self._stage_img_ref
        self.lbl_slide_stage.configure(image=new_ctk_img, text="")
        self._stage_img_ref = new_ctk_img
        del prev_ref

        kind_tag = " · Tiêu đề" if spec.kind == "title" else ""
        self.lbl_slide_count.configure(
            text=f"Slide {idx + 1}/{len(slides)}{kind_tag}",
            text_color=theme.ACCENT if spec.kind == "title" else theme.SUCCESS,
            fg_color=theme.BG_SELECTED if spec.kind == "title" else theme.SUCCESS_BG,
        )
        self._set_btn_state("prev_slide", self.btn_prev_slide, "normal" if idx > 0 else "disabled")
        self._set_btn_state(
            "next_slide", self.btn_next_slide, "normal" if idx < len(slides) - 1 else "disabled"
        )
        self._refresh_slide_chips()

    def _restyle_slide_stage_chrome(self) -> None:
        """Update stage badge/buttons/chips colors without re-rendering the Pillow slide image."""
        slides = self._current_slides
        if not slides:
            self.lbl_slide_stage.configure(text_color=theme.TEXT_MUTED)
            self.lbl_slide_count.configure(
                text="0 slide",
                text_color=theme.TEXT_SECONDARY,
                fg_color=theme.BG_SUBTLE,
            )
            self._set_btn_state("prev_slide", self.btn_prev_slide, "disabled")
            self._set_btn_state("next_slide", self.btn_next_slide, "disabled")
            return

        idx = max(0, min(self._preview_slide_idx, len(slides) - 1))
        spec = slides[idx]
        kind_tag = " · Tiêu đề" if spec.kind == "title" else ""
        self.lbl_slide_count.configure(
            text=f"Slide {idx + 1}/{len(slides)}{kind_tag}",
            text_color=theme.ACCENT if spec.kind == "title" else theme.SUCCESS,
            fg_color=theme.BG_SELECTED if spec.kind == "title" else theme.SUCCESS_BG,
        )
        self._set_btn_state("prev_slide", self.btn_prev_slide, "normal" if idx > 0 else "disabled")
        self._set_btn_state(
            "next_slide", self.btn_next_slide, "normal" if idx < len(slides) - 1 else "disabled"
        )
        self._refresh_slide_chips()

    def _refresh_slide_chips(self) -> None:
        slides = self._current_slides
        if len(slides) < 2:
            self.slide_chips_scroll.grid_forget()
        elif self.slide_chips_scroll.winfo_manager() != "grid":
            self.slide_chips_scroll.grid(row=1, column=0, sticky="ew", padx=8, pady=(0, 6))
        while len(self._slide_chips) > len(slides):
            self._slide_chips.pop().destroy()
            self._slide_chip_states.pop()
        while len(self._slide_chips) < len(slides):
            chip_idx = len(self._slide_chips)
            chip = ctk.CTkButton(
                self.slide_chips_scroll,
                text="",
                width=26,
                height=24,
                font=(theme.FONT_UI, 11),
                fg_color=theme.BG_SUBTLE,
                hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_PRIMARY,
                border_width=1,
                border_color=theme.BORDER,
                corner_radius=5,
                command=lambda i=chip_idx: self._select_preview_slide(i),
            )
            self._slide_chips.append(chip)
            self._slide_chip_states.append(None)

        for i, (spec, chip) in enumerate(zip(slides, self._slide_chips)):
            is_active = i == self._preview_slide_idx
            label = f"{i + 1} · Tiêu đề" if spec.kind == "title" else f"{i + 1}"
            state_key = (label, is_active)
            if self._slide_chip_states[i] != state_key:
                chip.configure(
                    text=label,
                    font=(theme.FONT_UI, 11, "bold" if is_active else "normal"),
                    fg_color=theme.BG_SELECTED if is_active else theme.BG_SUBTLE,
                    hover_color=theme.BG_SELECTED if is_active else theme.BG_HOVER,
                    text_color=theme.ACCENT if is_active else theme.TEXT_PRIMARY,
                    border_color=theme.ACCENT if is_active else theme.BORDER,
                )
                self._slide_chip_states[i] = state_key
            if chip.winfo_manager() != "grid" or int(chip.grid_info().get("column", -1)) != i:
                chip.grid(row=0, column=i, padx=(0, 4), sticky="w")

    # ── Template Discovery & Preview Strip (from template_dir + optional custom) ─

    def _template_sources(self) -> list[Path]:
        sources: list[Path] = []
        seen: set[Path] = set()
        for pinned in (self._selected_template_source, self._custom_template_source):
            if pinned is not None:
                res = pinned.resolve()
                if res.is_file() and res not in seen:
                    sources.append(res)
                    seen.add(res)
        for p in self._dir_templates:
            res = p.resolve()
            if res not in seen:
                sources.append(res)
                seen.add(res)
        return sources

    def _sync_custom_tpl_button(self) -> None:
        has_custom = self._custom_template_source is not None
        if has_custom:
            if self.btn_clear_custom_tpl.winfo_manager() != "pack":
                self.btn_clear_custom_tpl.pack(side="left", padx=(0, 6), before=self.btn_toggle_tpl)
        else:
            if self.btn_clear_custom_tpl.winfo_manager() == "pack":
                self.btn_clear_custom_tpl.pack_forget()

    def _scan_template_dir(self, *, trigger_render: bool = True) -> None:
        self._dir_templates = discover_templates_in_dir(self.template_dir, limit=4)
        # Never drop the user's currently selected template just because template_dir changed
        if self._selected_template_source is not None and not self._selected_template_source.is_file():
            self._selected_template_source = None
            self._set_tpl_status("Chưa chọn mẫu (nền tối mặc định)", "neutral")
            self._sync_typography_controls_from_template()
            self._update_slide_preview()
            self._set_template_strip_collapsed(False)
        self._refresh_template_cards()
        if trigger_render and self._dir_templates:
            self._trigger_template_previews(list(self._dir_templates))

    def _pick_custom_template(self) -> None:
        if self._is_busy:
            return
        chosen = filedialog.askopenfilename(
            parent=self,
            title="Chọn file PowerPoint mẫu (.pptx) hoặc ảnh làm nền",
            filetypes=[
                ("PowerPoint & Ảnh nền", "*.pptx *.ppt *.pptm *.png *.jpg *.jpeg *.bmp *.webp"),
                ("PowerPoint files", "*.pptx *.ppt *.pptm"),
                ("Image files", "*.png *.jpg *.jpeg *.bmp *.webp"),
                ("All files", "*.*"),
            ],
        )
        if not chosen:
            return
        self.set_custom_template(Path(chosen))

    def set_custom_template(self, source_path: Path) -> None:
        resolved = source_path.resolve()
        self._custom_template_source = resolved
        self._sync_custom_tpl_button()

        if resolved.suffix.lower() in IMAGE_TEMPLATE_EXTS:
            self._template_previews[resolved] = FirstSlidePreview(
                resolved, thumbnail_path=resolved, background_path=resolved
            )
            self._selected_template_source = resolved
            self._set_tpl_status(f"Ảnh nền: {_short_filename(resolved.name)}", "accent")
            self._sync_typography_controls_from_template()
            self._refresh_template_cards()
            self._update_slide_preview()
            if not self._tpl_collapsed:
                self._toggle_template_strip()
            return

        self._selected_template_source = resolved
        self._set_tpl_status(f"Mẫu: {_short_filename(resolved.name)}", "accent")
        self._sync_typography_controls_from_template()
        self._refresh_template_cards()
        self._update_slide_preview()
        if not self._tpl_collapsed:
            self._toggle_template_strip()
        if self._auto_render_templates:
            self._trigger_template_previews([resolved])

    def _clear_custom_template(self) -> None:
        if self._is_busy or self._custom_template_source is None:
            return
        ext = self._custom_template_source.resolve()
        self._custom_template_source = None
        if ext not in {p.resolve() for p in self._dir_templates}:
            self._template_previews.pop(ext, None)
            if self._selected_template_source == ext:
                self._selected_template_source = None
                self._set_tpl_status("Chưa chọn mẫu (nền tối mặc định)", "neutral")
                self._sync_typography_controls_from_template()
        self._sync_custom_tpl_button()
        self._refresh_template_cards()
        self._update_slide_preview()
        if self._selected_template_source is None:
            self._set_template_strip_collapsed(False)

    def _set_template_strip_collapsed(self, collapsed: bool) -> None:
        if self._tpl_collapsed == collapsed:
            return
        self._toggle_template_strip()

    def _toggle_template_strip(self) -> None:
        self._tpl_collapsed = not self._tpl_collapsed
        if self._tpl_collapsed:
            self.template_scroll.grid_forget()
            self.btn_toggle_tpl.configure(text="Mở rộng ▴")
        else:
            self.template_scroll.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 10))
            self.btn_toggle_tpl.configure(text="Thu gọn ▾")

    def _trigger_template_previews(self, ppt_sources: list[Path]) -> None:
        self._tpl_preview_gen += 1
        generation = self._tpl_preview_gen
        if not self._selected_template_source:
            self._set_tpl_status(f"Đang tải preview {len(ppt_sources)} mẫu trong thư mục mẫu...", "neutral")

        def _worker() -> None:
            try:
                previews = render_first_slide_previews(
                    ppt_sources, self._first_slide_cache_dir, width=320
                )
                self._safe_after(lambda: self._on_template_previews_loaded(generation, previews))
            except Exception as exc:
                self._safe_after(lambda err=str(exc): self._on_template_previews_error(generation, err))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_template_previews_loaded(self, generation: int, previews: list[FirstSlidePreview]) -> None:
        if not self.winfo_exists() or generation != self._tpl_preview_gen:
            return
        for item in previews:
            self._template_previews[item.source_path.resolve()] = item
        if self._selected_template_source is None:
            self._set_tpl_status(
                f"{len(self._template_sources())} mẫu trong thư mục mẫu — Chưa chọn mẫu",
                "neutral",
            )
        self._refresh_template_cards()
        if self._selected_template_source is not None:
            self._update_slide_preview()

    def _on_template_previews_error(self, generation: int, err: str) -> None:
        if not self.winfo_exists() or generation != self._tpl_preview_gen:
            return
        if self._selected_template_source is None:
            self._set_tpl_status(f"Không tạo được preview mẫu: {err}", "warning")

    def _refresh_template_cards(self) -> None:
        sources = self._template_sources()
        if not sources:
            while self._template_cards:
                self._template_cards.pop()["frame"].destroy()
            empty_msg = (
                "Thư mục mẫu chưa có file PowerPoint nào. Bấm '+ Chọn mẫu khác' hoặc chọn thư mục mẫu trong 'Cài đặt'."
                if self.template_dir is not None
                else "Chưa đặt thư mục mẫu nền. Mở 'Cài đặt' để chọn thư mục mẫu hoặc bấm '+ Chọn mẫu khác'."
            )
            if self._empty_tpl_label is None or not self._empty_tpl_label.winfo_exists():
                self._empty_tpl_label = ctk.CTkLabel(
                    self.template_scroll,
                    text=empty_msg,
                    font=(theme.FONT_UI, 12),
                    text_color=theme.TEXT_MUTED,
                )
                self._empty_tpl_label.grid(row=0, column=0, padx=12, pady=24)
            else:
                self._empty_tpl_label.configure(text=empty_msg)
            return

        if self._empty_tpl_label is not None and self._empty_tpl_label.winfo_exists():
            self._empty_tpl_label.destroy()
        self._empty_tpl_label = None

        while len(self._template_cards) > len(sources):
            self._template_cards.pop()["frame"].destroy()
        while len(self._template_cards) < len(sources):
            self._template_cards.append(self._create_template_card())

        ext_key = self._custom_template_source.resolve() if self._custom_template_source else None
        dir_set = {p.resolve() for p in self._dir_templates}
        for idx, (source, card) in enumerate(zip(sources, self._template_cards)):
            if card["grid_column"] != idx:
                card["frame"].grid(row=0, column=idx, padx=(4, 8), pady=4, sticky="n")
                card["grid_column"] = idx
            is_external = ext_key is not None and source.resolve() == ext_key and ext_key not in dir_set
            if card["source"] != source or card.get("is_external") != is_external:
                raw_label = f"Mẫu ngoài: {source.name}" if is_external else source.name
                label = raw_label if len(raw_label) <= 24 else raw_label[:21] + "..."
                card["caption"].configure(
                    text=label,
                    text_color=theme.ACCENT if is_external else theme.TEXT_SECONDARY,
                )
                card["source"] = source
                card["is_external"] = is_external
                card["preview_path"] = None
                card["has_result"] = None

            info = self._template_previews.get(source.resolve())
            preview_path = info.thumbnail_path if info else None
            has_result = info is not None
            if card["preview_path"] != preview_path or card["has_result"] != has_result:
                if preview_path is not None and preview_path.exists():
                    img = _load_ctk_image(preview_path, 146, 74)
                    _configure_preview_card_image(card, img)
                else:
                    placeholder = "Đang tải preview..." if info is None else "Không tạo được preview"
                    _configure_preview_card_image(card, None, placeholder)
                card["preview_path"] = preview_path
                card["has_result"] = has_result

            selected = self._selected_template_source == source.resolve()
            if card.get("selected") != selected:
                card["frame"].configure(
                    border_width=2 if selected else 1,
                    border_color=theme.ACCENT if selected else theme.BORDER,
                )
                card["selected"] = selected

    def _create_template_card(self) -> dict[str, object]:
        frame = ctk.CTkFrame(
            self.template_scroll,
            width=164,
            height=110,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER,
            corner_radius=6,
        )
        frame.grid_propagate(False)
        image = ctk.CTkLabel(
            frame,
            text="Đang tải preview...",
            width=146,
            height=74,
            fg_color=theme.BG_APP,
            text_color=theme.TEXT_MUTED,
            font=(theme.FONT_UI, 10),
        )
        image.pack(padx=8, pady=(6, 2))
        caption = ctk.CTkLabel(
            frame,
            text="",
            font=(theme.FONT_UI, 10),
            text_color=theme.TEXT_SECONDARY,
        )
        caption.pack(padx=6, pady=(0, 4))
        for w in (frame, image, caption):
            w.bind("<Button-1>", lambda _e, item=frame: self._toggle_template_selection(item))
        return {
            "frame": frame,
            "image": image,
            "caption": caption,
            "image_ref": None,
            "source": None,
            "preview_path": None,
            "has_result": None,
            "grid_column": None,
            "selected": False,
            "is_external": False,
        }

    def _toggle_template_selection(self, frame) -> None:
        card = next((c for c in self._template_cards if c["frame"] is frame), None)
        if card is None or not isinstance(card.get("source"), Path):
            return
        source = card["source"].resolve()
        if self._selected_template_source == source:
            self._selected_template_source = None
            self._set_tpl_status("Chưa chọn mẫu (nền tối mặc định)", "neutral")
            self._sync_typography_controls_from_template()
            self._refresh_template_cards()
            self._update_slide_preview()
            self._set_template_strip_collapsed(False)
        else:
            self._selected_template_source = source
            kind_lbl = "Ảnh nền" if source.suffix.lower() in IMAGE_TEMPLATE_EXTS else "Mẫu"
            self._set_tpl_status(f"{kind_lbl}: {_short_filename(source.name)}", "accent")
            self._sync_typography_controls_from_template()
            self._refresh_template_cards()
            self._update_slide_preview()
            self._set_template_strip_collapsed(True)

    # ── Export PowerPoint(s) & Destination Preview ────────────────────────────

    def _update_controls_state(self) -> None:
        disabled = self._is_busy
        total = len(self.songs)
        has_output = self.last_output_path is not None and self.last_output_path.exists()

        self._set_btn_state("import", self.btn_import_word, "disabled" if disabled else "normal")
        self._set_btn_state("add", self.btn_add_song, "disabled" if disabled else "normal")
        self._set_btn_state("del", self.btn_delete_song, "normal" if (total > 1 and not disabled) else "disabled")
        self._set_btn_state("tpl", self.btn_pick_custom_tpl, "disabled" if disabled else "normal")
        self._set_btn_state("clear_tpl", self.btn_clear_custom_tpl, "disabled" if disabled else "normal")
        self._set_btn_state("create", self.btn_create_ppt, "disabled" if disabled else "normal")

        dest_state = "normal" if (has_output and not disabled) else "disabled"
        self._set_btn_state("open_file", self.btn_open_file, dest_state)
        self._set_btn_state("open_folder", self.btn_open_folder, dest_state)

        create_label = f"Tạo {total} file PowerPoint" if total >= 2 else "Tạo PowerPoint"
        if self._btn_states.get("create_label") != create_label:
            self.btn_create_ppt.configure(text=create_label)
            self._btn_states["create_label"] = create_label

    def _start_export(self) -> None:
        if self._is_busy:
            return
        self._save_current_song_fields()
        opts = self._collect_options()

        save_target = self.seg_save_target.get()
        save_local = save_target in (SAVE_TARGET_LOCAL, SAVE_TARGET_BOTH)
        save_online = save_target in (SAVE_TARGET_ONLINE, SAVE_TARGET_BOTH)

        if save_online and not self._online_url:
            self._set_status("Chưa cấu hình Link Kho Online trong Cài đặt.", "warning")
            messagebox.showwarning(
                "Chưa cấu hình Kho Online",
                "Vui lòng mở Cài đặt và nhập Link Google Apps Script Web App trước khi lưu lên Kho Online.",
                parent=self,
            )
            return

        temp_dir_obj: tempfile.TemporaryDirectory[str] | None = None
        if save_local:
            target_dir = self.output_dir
            try:
                target_dir.mkdir(parents=True, exist_ok=True)
            except OSError as exc:
                friendly = theme.format_file_save_error(exc, target_dir, "PowerPoint")
                self._set_status(f"Lỗi: {friendly.splitlines()[0]}", "danger")
                messagebox.showerror("Không thể tạo thư mục lưu", friendly, parent=self)
                return
        else:
            temp_dir_obj = tempfile.TemporaryDirectory(prefix="tool_slide_ppt_online_")
            target_dir = Path(temp_dir_obj.name)

        export_jobs: list[tuple[list[SlideSpec], Path]] = []
        used_names: set[str] = set()
        for idx, draft in enumerate(self.songs):
            slides = self._build_slides_for_draft(draft, opts)
            if not slides:
                continue
            raw_name = draft.output_filename.strip() or format_song_filename(
                draft.title, fallback=f"Bài Hát {idx + 1}"
            )
            if _INVALID_FILENAME_RE.search(raw_name):
                if temp_dir_obj is not None:
                    temp_dir_obj.cleanup()
                messagebox.showwarning(
                    "Tên file không hợp lệ",
                    f"Tên file của Bài {idx + 1} ('{raw_name}') chứa ký tự không hợp lệ: \\ / : * ? \" < > |",
                    parent=self,
                )
                return
            out_path = target_dir / raw_name
            if out_path.suffix.lower() != ".pptx":
                out_path = out_path.with_suffix(".pptx")
            # Avoid silently colliding two songs in the same batch onto the same filename
            dedup_path = out_path
            suffix_num = 2
            while str(dedup_path).lower() in used_names:
                dedup_path = out_path.with_name(f"{out_path.stem} ({suffix_num}){out_path.suffix}")
                suffix_num += 1
            used_names.add(str(dedup_path).lower())
            export_jobs.append((slides, dedup_path))

        if not export_jobs:
            if temp_dir_obj is not None:
                temp_dir_obj.cleanup()
            messagebox.showwarning(
                "Chưa có nội dung",
                "Vui lòng nhập lời bài hát (hoặc lấy từ Tab Word) trước khi tạo PowerPoint.",
                parent=self,
            )
            return

        if save_local:
            existing = [path.name for _, path in export_jobs if path.exists()]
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

        tpl_path = self._selected_template_source
        drive_client = self._get_drive_client() if save_online else None
        marshaled_prompt = (
            make_threadsafe_overwrite_prompt(
                self,
                self._safe_after,
                self._prompt_online_overwrite,
                is_closed=lambda: self._closed,
            )
            if save_online
            else None
        )
        self._is_busy = True
        self.progress.set(0)
        self._set_status(f"Đang tạo {len(export_jobs)} file PowerPoint...", "neutral")
        self._update_controls_state()

        def _worker() -> None:
            saved_paths: list[Path] = []
            current_target: Path | None = None
            try:
                total_jobs = len(export_jobs)
                for job_idx, (slides, target_path) in enumerate(export_jobs):
                    current_target = target_path
                    def _on_progress(step: int, total: int, msg: str, j_i: int = job_idx) -> None:
                        sub = (step / total) if total else 0.0
                        overall = (j_i + sub) / total_jobs
                        self._safe_after(lambda r=overall, m=msg: self._on_progress_ui(r, m))

                    saved = create_song_presentation(
                        slides,
                        target_path,
                        template_path=tpl_path,
                        options=opts,
                        progress_callback=_on_progress,
                    )
                    saved_paths.append(saved)

                upload_result: tuple[int, int, list[str]] | None = None
                if save_online and saved_paths and drive_client is not None:
                    self._safe_after(
                        lambda: self._on_progress_ui(1.0, "Đang tải lên Kho Online...")
                    )
                    upload_items = [(p, p.name) for p in saved_paths]
                    try:
                        upload_result = upload_files_with_confirmation(
                            self,
                            drive_client,
                            "ppt",
                            upload_items,
                            prompt_fn=marshaled_prompt,
                            bucket="songs",
                        )
                    except Exception as upload_exc:
                        upload_result = (0, 0, [f"Lỗi tải lên Kho Online: {upload_exc}"])

                self._safe_after(
                    lambda: self._on_export_success(
                        saved_paths,
                        save_local=save_local,
                        save_online=save_online,
                        upload_result=upload_result,
                    )
                )
            except Exception as exc:
                friendly = theme.format_file_save_error(exc, current_target, "PowerPoint")
                self._safe_after(lambda err=friendly: self._on_export_error(err))
            finally:
                if temp_dir_obj is not None:
                    temp_dir_obj.cleanup()

        threading.Thread(target=_worker, daemon=True).start()

    def _on_progress_ui(self, ratio: float, msg: str) -> None:
        if not self.winfo_exists():
            return
        self.progress.set(ratio)
        self._set_status(msg, "neutral")

    def _on_export_success(
        self,
        saved_paths: list[Path],
        *,
        save_local: bool = True,
        save_online: bool = False,
        upload_result: tuple[int, int, list[str]] | None = None,
    ) -> None:
        if not self.winfo_exists():
            return
        self.progress.set(1.0)
        if save_local:
            self.last_output_path = saved_paths[-1] if saved_paths else None
        self._is_busy = False

        if save_online and saved_paths:
            if upload_result is None:
                self._set_status("Chưa cấu hình Link Kho Online trong Cài đặt.", "warning")
                self._update_controls_state()
                return
            uploaded, skipped, errors = upload_result
            if uploaded > 0 and self._song_search_index is not None:
                self._song_search_index.invalidate_online("ppt")
            status_text, status_kind = format_online_upload_status(
                uploaded,
                skipped,
                errors,
                total=len(saved_paths),
                local_saved_label=f"{len(saved_paths)} file" if save_local else "",
                item_label="file PowerPoint",
            )
            self._set_status(status_text, status_kind)
            self._update_controls_state()
            self.refresh_existence_badge()
            if errors:
                messagebox.showerror("Lỗi tải lên Kho Online", "\n".join(errors), parent=self)
            return

        if len(saved_paths) == 1:
            self._set_status(f"Hoàn tất! Đã tạo: {saved_paths[0].name}", "success")
        else:
            self._set_status(
                f"Hoàn tất! Đã tạo {len(saved_paths)} file PowerPoint vào {self.output_dir.name}.",
                "success",
            )
        self._update_controls_state()
        self.refresh_existence_badge()

    def _on_export_error(self, error_msg: str) -> None:
        if not self.winfo_exists():
            return
        self._is_busy = False
        self.progress.set(0)
        short_err = error_msg.splitlines()[0] if error_msg else "Không xác định"
        self._set_status(f"Lỗi: {short_err}", "danger")
        self._update_controls_state()
        messagebox.showerror("Không thể tạo PowerPoint", error_msg, parent=self)

    def _preview_last_ppt(self) -> None:
        if self._is_busy or not self.last_output_path or not self.last_output_path.exists():
            return
        target_pptx = self.last_output_path
        self._is_busy = True
        self.progress.set(0)
        self._set_status("Đang xuất ảnh xem trước các slide...", "neutral")
        self._update_controls_state()

        def _worker() -> None:
            try:
                def _on_progress(done: int, total: int, msg: str) -> None:
                    ratio = (done / total) if total else 0.0
                    self._safe_after(lambda r=ratio, m=msg: self._on_progress_ui(r, m))

                pngs = render_presentation_previews(
                    target_pptx,
                    self._slide_preview_dir,
                    width=720,
                    progress_callback=_on_progress,
                )
                self._safe_after(lambda: self._on_dest_preview_ready(target_pptx, pngs))
            except Exception as exc:
                self._safe_after(lambda err=str(exc): self._on_dest_preview_error(err))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_dest_preview_ready(self, pptx_path: Path, pngs: list[Path]) -> None:
        if not self.winfo_exists():
            return
        self._is_busy = False
        self.progress.set(1.0)
        self._set_status(f"Đã tạo preview {len(pngs)} slide của {pptx_path.name}.", "success")
        self._update_controls_state()
        if not pngs:
            messagebox.showinfo("Trống", "File PowerPoint không có slide nào.", parent=self)
            return
        if self._dest_preview_dialog is not None and self._dest_preview_dialog.winfo_exists():
            self._dest_preview_dialog.destroy()
        self._dest_preview_dialog = SlidePreviewDialog(self, pptx_path, pngs)

    def _on_dest_preview_error(self, error_msg: str) -> None:
        if not self.winfo_exists():
            return
        self._is_busy = False
        self.progress.set(0)
        self._set_status(f"Lỗi tạo preview: {error_msg}", "danger")
        self._update_controls_state()
        messagebox.showerror("Không thể tạo preview", error_msg, parent=self)

    def _open_last_file(self) -> None:
        if self.last_output_path and self.last_output_path.exists():
            os.startfile(str(self.last_output_path))

    def _open_last_folder(self) -> None:
        if self.output_dir and self.output_dir.exists():
            os.startfile(str(self.output_dir))

    # ── In-place Theme Synchronization (all 3 themes) ────────────────────────

    def apply_theme_colors(self) -> None:
        """Retheme every widget in Tab 2 in-place without cascading redundant child redraws."""
        theme.retheme_frame_fast(self, fg_color="transparent", bg_color=theme.BG_APP)
        for card in (
            self._song_bar,
            self._cfg_bar,
            self._left_card,
            self._right_card,
            self._tpl_panel,
            self._bottom_bar,
        ):
            theme.retheme_frame_fast(
                card, fg_color=theme.BG_SURFACE, border_color=theme.BORDER_LIGHT, bg_color=theme.BG_APP
            )

        for primary_btn in (self.btn_import_word, self.btn_create_ppt):
            theme.recolor_button_fast(
                primary_btn,
                fg_color=theme.ACCENT,
                hover_color=theme.ACCENT_HOVER,
                text_color=theme.ACCENT_TEXT,
            )

        for secondary_btn in (
            self.btn_add_song,
            self.btn_toggle_typo,
            self._btn_trim_edges,
            self._btn_load_txt,
            self.btn_prev_slide,
            self.btn_next_slide,
            self.btn_pick_custom_tpl,
            self.btn_toggle_tpl,
            self.btn_open_file,
            self.btn_open_folder,
        ):
            theme.recolor_button_fast(
                secondary_btn,
                fg_color=theme.BG_SUBTLE,
                hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_PRIMARY,
                border_color=theme.BORDER,
            )

        for danger_btn in (self.btn_delete_song, self.btn_clear_custom_tpl):
            theme.recolor_button_fast(
                danger_btn,
                hover_color=theme.DANGER_BG,
                text_color=theme.DANGER,
                border_color=theme.DANGER_BORDER,
            )

        for lbl in (
            self._lbl_title,
            self._lbl_left_hdr,
            self._lbl_right_hdr,
            self._lbl_tpl_title,
            self._lbl_output_name,
        ):
            lbl.configure(text_color=theme.TEXT_PRIMARY)

        self.lbl_left_hint.configure(fg_color=theme.BG_EDITOR, text_color=theme.TEXT_MUTED)

        for lbl in (
            self._lbl_typo_hint,
            self._lbl_font,
            self._lbl_font_size,
            self._lbl_color,
            self._lbl_save_target,
        ):
            lbl.configure(text_color=theme.TEXT_SECONDARY)

        theme.sync_segmented_button_theme(self.seg_save_target)

        self.lbl_tpl_status.configure(text_color=theme.status_color(self._tpl_status_kind))
        self.lbl_status.configure(text_color=theme.status_color(self._status_kind))
        self.refresh_existence_badge()

        for entry in (self.entry_title, self.entry_output_name):
            entry.configure(
                fg_color=theme.BG_EDITOR,
                border_color=theme.BORDER,
                text_color=theme.TEXT_PRIMARY,
                placeholder_text_color=theme.TEXT_MUTED,
            )
            if hasattr(entry, "_entry"):
                entry._entry.configure(insertbackground=theme.TEXT_PRIMARY)

        self.txt_script.configure(
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            scrollbar_button_color=theme.BORDER,
            scrollbar_button_hover_color=theme.TEXT_MUTED,
        )
        self.txt_script._textbox.configure(
            bg=theme.BG_EDITOR,
            fg=theme.TEXT_PRIMARY,
            insertbackground=theme.TEXT_PRIMARY,
        )

        self.opt_text_color.configure(
            fg_color=theme.BG_SUBTLE,
            button_color=theme.BORDER,
            button_hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            dropdown_fg_color=theme.BG_SURFACE,
            dropdown_hover_color=theme.BG_HOVER,
            dropdown_text_color=theme.TEXT_PRIMARY,
        )

        for combo in (self.opt_font_name, self.opt_font_size):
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

        self.progress.configure(fg_color=theme.BG_SUBTLE, progress_color=theme.ACCENT)
        theme.retheme_frame_fast(
            self._stage_frame, fg_color=theme.BG_PREVIEW, border_color=theme.BORDER_LIGHT, bg_color=theme.BG_SURFACE
        )
        self.lbl_slide_stage.configure(text_color=theme.TEXT_MUTED)
        theme.sync_scrollable_frame_theme(self.song_pills_scroll, fg_color=theme.BG_SURFACE)
        theme.sync_scrollable_frame_theme(self.slide_chips_scroll, fg_color=theme.BG_PREVIEW)
        theme.sync_scrollable_frame_theme(
            self.template_scroll, fg_color=theme.BG_APP, border_color=theme.BORDER_LIGHT
        )

        if self._empty_tpl_label is not None and self._empty_tpl_label.winfo_exists():
            self._empty_tpl_label.configure(text_color=theme.TEXT_MUTED)

        for card in self._template_cards:
            is_selected = bool(card.get("selected"))
            is_external = bool(card.get("is_external"))
            card["frame"].configure(
                fg_color=theme.BG_SURFACE,
                border_color=theme.ACCENT if is_selected else theme.BORDER,
            )
            card["image"].configure(fg_color=theme.BG_APP, text_color=theme.TEXT_MUTED)
            card["caption"].configure(
                text_color=theme.ACCENT if is_external else theme.TEXT_SECONDARY
            )

        if hasattr(self, "_title_autocomplete"):
            self._title_autocomplete.apply_theme_colors()
        self._song_pill_states = [None] * len(self._song_pills)
        self._slide_chip_states = [None] * len(self._slide_chips)
        self._sync_left_hint_visibility()
        self._refresh_song_pills()
        self._restyle_slide_stage_chrome()

        if self._dest_preview_dialog is not None and self._dest_preview_dialog.winfo_exists():
            self._dest_preview_dialog.apply_theme_colors()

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
        if not draft.custom_filename_edited:
            suggested = format_song_filename(original_title, fallback="") if original_title.strip() else ""
            draft.output_filename = suggested
            self.entry_output_name.delete(0, "end")
            if suggested:
                self.entry_output_name.insert(0, suggested)
        self._refresh_song_pills()
        self._update_slide_preview()
        self.refresh_existence_badge()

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
            self._set_status("Đang xử lý tác vụ khác, vui lòng đợi xong rồi chọn bài.", "neutral")
            return
        self._save_current_song_fields()
        active_draft = self.songs[self.active_index]
        original_title = (
            self._title_before_search_edit
            if self._title_before_search_edit is not None
            else active_draft.title
        )
        self._title_before_search_edit = None

        has_content = bool(active_draft.raw_text.strip() or active_draft.slide_script.strip())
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
            self._apply_autocomplete_pptx(item.local_path, item.display_name, mode, active_draft, req_gen)
            return

        self._set_status(f"Đang tải slide bài '{item.display_name}' từ Kho Online...", "neutral")
        search_index = self._song_search_index

        def _download_worker() -> None:
            try:
                path = search_index.resolve_song_file(item)
            except Exception as exc:
                err = str(exc) or "Không thể tải bài từ Kho Online."
                self._safe_after(
                    lambda: (
                        self._set_status(f"Lỗi tải bài '{item.display_name}': {err}", "danger")
                        if req_gen == self._autocomplete_load_gen
                        else None
                    )
                )
                return
            self._safe_after(
                lambda: self._apply_autocomplete_pptx(path, item.display_name, mode, active_draft, req_gen)
            )

        threading.Thread(target=_download_worker, daemon=True).start()

    def _apply_autocomplete_pptx(
        self,
        path: Path,
        fallback_title: str,
        mode: str,
        target_draft: SlideSongDraft,
        req_gen: int,
    ) -> None:
        if not self.winfo_exists() or req_gen != self._autocomplete_load_gen:
            return
        try:
            new_title, new_script = import_slides_from_pptx(path, fallback_title=fallback_title)
        except Exception as exc:
            self._set_status(f"Không thể đọc file '{path.name}': {exc}", "danger")
            return

        self._save_current_song_fields()
        if mode == "append":
            new_draft = SlideSongDraft(
                title=new_title,
                raw_text=new_script,
                slide_script=new_script,
                script_manually_edited=True,
            )
            self.songs.append(new_draft)
            self._load_song_into_fields(len(self.songs) - 1)
        else:
            try:
                idx = self.songs.index(target_draft)
            except ValueError:
                new_draft = SlideSongDraft(
                    title=new_title,
                    raw_text=new_script,
                    slide_script=new_script,
                    script_manually_edited=True,
                )
                self.songs.append(new_draft)
                idx = len(self.songs) - 1
            else:
                target_draft.title = new_title
                target_draft.raw_text = new_script
                target_draft.slide_script = new_script
                target_draft.script_manually_edited = True
                target_draft.output_filename = ""
                target_draft.custom_filename_edited = False
            self._load_song_into_fields(idx)

        self._set_status("", "neutral")
