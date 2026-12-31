"""Tab 1: PowerPoint merger with first-slide and destination previews."""

from __future__ import annotations

import os
import queue
import re
import tempfile
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox
from typing import Callable

import customtkinter as ctk
from PIL import Image

from core.drive_library import DriveLibraryClient, get_drive_cache_root
from core.ppt_merger import merge_presentations
from core.ppt_preview import FirstSlidePreview, render_first_slide_previews, render_presentation_previews
from core.song_search import SongSearchIndex, SongSearchItem
from ui import theme
from ui.online_library_dialog import (
    OnlineLibraryDialog,
    build_drive_client,
    format_existence_badge,
    format_online_upload_status,
    make_threadsafe_overwrite_prompt,
    upload_files_with_confirmation,
)
from ui.song_autocomplete import SongAutocompleteController

_INVALID_FILENAME_RE = re.compile(r'[\\/:*?"<>|]')
_IMAGE_BG_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".webp"}

SAVE_TARGET_LOCAL = "Local"
SAVE_TARGET_ONLINE = "Online"
SAVE_TARGET_BOTH = "Cả hai"


def _load_ctk_image(png_path: Path, max_w: int, max_h: int) -> ctk.CTkImage:
    """Load PNG without keeping an OS file handle open, scaled proportionally."""
    with Image.open(png_path) as img:
        copied = img.copy()
    w, h = copied.size
    if w > 0 and h > 0:
        ratio = min(max_w / w, max_h / h)
        target_size = (max(1, round(w * ratio)), max(1, round(h * ratio)))
    else:
        target_size = (max_w, max_h)
    return ctk.CTkImage(light_image=copied, dark_image=copied, size=target_size)


def _configure_preview_card_image(
    card: dict[str, object], image: ctk.CTkImage | None, placeholder: str = ""
) -> None:
    """Clear CTkLabel's Tcl image option before releasing or replacing its photo image."""
    previous_image = card.get("image_ref")
    image_widget = card["image"]
    # CTkLabel's image=None path does not clear the underlying tkinter.Label image.
    # Explicitly set the empty image name first, or Tcl retains a dead pyimage name.
    image_widget.configure(image="")
    if image is None:
        image_widget.configure(text=placeholder)
    else:
        image_widget.configure(image=image)
        image_widget.configure(text="")
    card["image_ref"] = image
    del previous_image


class SlidePreviewDialog(ctk.CTkToplevel):
    """Modal viewer showing every slide of the merged destination PowerPoint."""

    def __init__(
        self,
        master,
        pptx_path: Path,
        slide_pngs: list[Path],
        *,
        parent_dialog: tk.Toplevel | None = None,
    ) -> None:
        super().__init__(master)
        self._parent_dialog = parent_dialog
        self.title(f"Xem trước slide — {pptx_path.name}")
        self.minsize(760, 560)
        self.configure(fg_color=theme.BG_APP)
        if parent_dialog is not None and parent_dialog.winfo_exists():
            self.transient(parent_dialog)
            theme.center_toplevel_on_parent(self, parent_dialog, 940, 680)
            self.grab_set()
        else:
            self.transient(master.winfo_toplevel())
            theme.center_toplevel_on_parent(self, master, 940, 680)

        self.slide_pngs = slide_pngs
        self.current_idx = 0
        self._main_img_ref: ctk.CTkImage | None = None
        self._thumb_refs: list[ctk.CTkImage] = []
        self._thumb_cards: list[ctk.CTkFrame] = []
        self._thumb_num_labels: list[ctk.CTkLabel] = []
        self._resize_after_id: str | None = None
        self._last_stage_size: tuple[int, int] = (840, 430)

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._build_header(pptx_path)
        self._build_main_stage()
        self._build_thumb_strip()

        self.bind("<Left>", lambda _e: self._go_prev())
        self.bind("<Right>", lambda _e: self._go_next())
        self.bind("<Escape>", lambda _e: self.destroy())
        self._show_slide(0)
        self.focus_set()

    def _build_header(self, pptx_path: Path) -> None:
        hdr = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._hdr_frame = hdr
        hdr.grid(row=0, column=0, sticky="ew", padx=18, pady=(14, 10))
        hdr.grid_columnconfigure(0, weight=1)

        self._lbl_hdr_title = ctk.CTkLabel(
            hdr,
            text=f"File đích: {pptx_path.name} ({len(self.slide_pngs)} trang)",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
        )
        self._lbl_hdr_title.grid(row=0, column=0, sticky="w", padx=14, pady=10)

        nav = ctk.CTkFrame(hdr, fg_color="transparent")
        nav.grid(row=0, column=1, sticky="e", padx=14, pady=8)

        self.btn_prev = ctk.CTkButton(
            nav,
            text="Trang trước",
            width=96,
            height=30,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            corner_radius=6,
            command=self._go_prev,
        )
        self.btn_prev.pack(side="left", padx=(0, 8))

        self.lbl_page = ctk.CTkLabel(
            nav,
            text="",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_PRIMARY,
            width=86,
        )
        self.lbl_page.pack(side="left", padx=(0, 8))

        self.btn_next = ctk.CTkButton(
            nav,
            text="Trang sau",
            width=96,
            height=30,
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            corner_radius=6,
            command=self._go_next,
        )
        self.btn_next.pack(side="left")

    def _build_main_stage(self) -> None:
        self.stage_frame = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self.stage_frame.grid(row=1, column=0, sticky="nsew", padx=18, pady=(0, 10))
        self.stage_frame.grid_columnconfigure(0, weight=1)
        self.stage_frame.grid_rowconfigure(0, weight=1)

        self.lbl_stage = ctk.CTkLabel(self.stage_frame, text="")
        self.lbl_stage.grid(row=0, column=0, padx=16, pady=16)
        self.stage_frame.bind("<Configure>", self._on_stage_configure)

    def _on_stage_configure(self, event) -> None:
        max_w = max(420, int(event.width) - 36)
        max_h = max(220, int(event.height) - 36)
        if abs(max_w - self._last_stage_size[0]) < 16 and abs(max_h - self._last_stage_size[1]) < 16:
            return
        self._last_stage_size = (max_w, max_h)
        if self._resize_after_id is not None:
            try:
                self.after_cancel(self._resize_after_id)
            except Exception:
                pass
        self._resize_after_id = self.after(60, self._refresh_current_stage_image)

    def _refresh_current_stage_image(self) -> None:
        self._resize_after_id = None
        if self.winfo_exists() and self.slide_pngs:
            self._show_slide(self.current_idx)

    def _build_thumb_strip(self) -> None:
        strip = ctk.CTkScrollableFrame(
            self,
            orientation="horizontal",
            height=110,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            scrollbar_button_color=theme.BORDER,
            scrollbar_button_hover_color=theme.TEXT_MUTED,
            corner_radius=theme.RADIUS,
        )
        self._thumb_strip = strip
        strip.grid(row=2, column=0, sticky="ew", padx=18, pady=(0, 14))
        theme.install_autohide_scrollable_frame_scrollbar(strip, orientation="horizontal")

        for idx, png_path in enumerate(self.slide_pngs):
            card = ctk.CTkFrame(
                strip,
                fg_color=theme.BG_APP,
                border_width=1,
                border_color=theme.BORDER_LIGHT,
                corner_radius=6,
            )
            card.pack(side="left", padx=(0, 8), pady=4)

            img = _load_ctk_image(png_path, 120, 68)
            self._thumb_refs.append(img)

            lbl_img = ctk.CTkLabel(card, text="", image=img)
            lbl_img.pack(padx=4, pady=(4, 2))

            lbl_num = ctk.CTkLabel(
                card,
                text=f"Trang {idx + 1}",
                font=(theme.FONT_UI, 11),
                text_color=theme.TEXT_SECONDARY,
            )
            lbl_num.pack(pady=(0, 4))
            self._thumb_num_labels.append(lbl_num)

            for w in (card, lbl_img, lbl_num):
                w.bind("<Button-1>", lambda _e, i=idx: self._show_slide(i))
            self._thumb_cards.append(card)

    def apply_theme_colors(self) -> None:
        """Retheme an open SlidePreviewDialog in-place to match the main window."""
        if not self.winfo_exists():
            return
        self.configure(fg_color=theme.BG_APP)
        self._hdr_frame.configure(fg_color=theme.BG_SURFACE, border_color=theme.BORDER_LIGHT)
        self._lbl_hdr_title.configure(text_color=theme.TEXT_PRIMARY)
        self.lbl_page.configure(text_color=theme.TEXT_PRIMARY)
        for btn in (self.btn_prev, self.btn_next):
            btn.configure(
                fg_color=theme.BG_SUBTLE,
                hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_PRIMARY,
                border_color=theme.BORDER,
            )
        self.stage_frame.configure(fg_color=theme.BG_SURFACE, border_color=theme.BORDER_LIGHT)
        theme.sync_scrollable_frame_theme(
            self._thumb_strip, fg_color=theme.BG_SURFACE, border_color=theme.BORDER_LIGHT
        )
        for idx, card in enumerate(self._thumb_cards):
            is_sel = idx == self.current_idx
            card.configure(
                fg_color=theme.BG_SELECTED if is_sel else theme.BG_APP,
                border_color=theme.ACCENT if is_sel else theme.BORDER_LIGHT,
            )
        for lbl in self._thumb_num_labels:
            lbl.configure(text_color=theme.TEXT_SECONDARY)

    def _show_slide(self, index: int) -> None:
        if not self.slide_pngs:
            return
        self.current_idx = max(0, min(index, len(self.slide_pngs) - 1))
        previous_img = self._main_img_ref
        max_w, max_h = self._last_stage_size
        new_img = _load_ctk_image(self.slide_pngs[self.current_idx], max_w, max_h)
        self.lbl_stage.configure(image=new_img)
        self._main_img_ref = new_img
        del previous_img
        self.lbl_page.configure(text=f"Trang {self.current_idx + 1} / {len(self.slide_pngs)}")

        self.btn_prev.configure(state="normal" if self.current_idx > 0 else "disabled")
        self.btn_next.configure(state="normal" if self.current_idx < len(self.slide_pngs) - 1 else "disabled")

        for idx, card in enumerate(self._thumb_cards):
            is_sel = idx == self.current_idx
            card.configure(
                fg_color=theme.BG_SELECTED if is_sel else theme.BG_APP,
                border_color=theme.ACCENT if is_sel else theme.BORDER_LIGHT,
            )

    def _go_prev(self) -> None:
        if self.current_idx > 0:
            self._show_slide(self.current_idx - 1)

    def _go_next(self) -> None:
        if self.current_idx < len(self.slide_pngs) - 1:
            self._show_slide(self.current_idx + 1)

    def destroy(self) -> None:
        try:
            self.grab_release()
        except Exception:
            pass
        parent_dlg = self._parent_dialog
        self._parent_dialog = None
        super().destroy()
        if parent_dlg is not None:
            try:
                if parent_dlg.winfo_exists():
                    parent_dlg.grab_set()
                    parent_dlg.lift()
                    parent_dlg.focus_force()
            except Exception:
                pass


class PowerPointMergeTab(ctk.CTkFrame):
    """PowerPoint merger with first-slide previews and destination slide preview."""

    def __init__(
        self,
        master,
        default_output_dir: Path | None = None,
        default_song_output_dir: Path | None = None,
        song_search_index: SongSearchIndex | None = None,
    ) -> None:
        super().__init__(master, fg_color="transparent")
        self.file_paths: list[Path] = []
        self.selected_index: int | None = None
        self.output_dir: Path | None = default_output_dir
        self.song_output_dir: Path | None = default_song_output_dir
        self._song_search_index: SongSearchIndex | None = song_search_index
        self.last_output_path: Path | None = None
        self._is_busy = False
        self._first_preview_gen = 0
        self._first_slide_previews: dict[Path, FirstSlidePreview] = {}
        self._first_slide_cards: list[dict[str, object]] = []
        self._selected_background_source: Path | None = None
        self._external_background_source: Path | None = None
        self._dest_preview_dialog: SlidePreviewDialog | None = None
        self._empty_preview_label: ctk.CTkLabel | None = None
        self._file_row_widgets: list[dict[str, object]] = []
        self._empty_file_label: ctk.CTkLabel | None = None
        self._hovered_index: int | None = None
        self._drag_index: int | None = None
        self._drag_target_index: int | None = None
        self._drag_start_y: int = 0
        self._drag_active = False
        self._drag_ghost: tk.Toplevel | None = None
        self._drag_row_bounds: list[tuple[int, int]] = []
        self._drag_ghost_geom: tuple[int, int, int] = (0, 320, 38)
        self._drag_autoscroll_id: str | None = None
        self._drag_autoscroll_dir: int = 0
        self._drag_last_pointer_y: int = 0
        self._preview_collapsed = False
        self._swap_flash_indices: set[int] = set()
        self._control_states: dict[str, str] = {}
        self._last_count_text: str = ""
        self._status_kind: str = "neutral"
        self._preview_status_kind: str = "neutral"
        self._online_url: str = ""
        self._online_pin: str = ""
        self._online_cache_root: Path | None = None
        self._online_dialog: OnlineLibraryDialog | None = None
        self._prompt_online_overwrite: Callable[[str, int], str] | None = None
        self._ui_queue: queue.SimpleQueue[Callable[[], None]] = queue.SimpleQueue()
        self._closed = False
        self._poll_after_id: str | None = None
        self._badge_after_id: str | None = None

        self._cache_root = Path(tempfile.gettempdir()) / "tool_slide_cache"
        self._first_slide_cache_dir = self._cache_root / "first_slide_preview"
        self._slide_preview_dir = self._cache_root / "dest_preview"

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        self._build_top_bar()
        self._build_search_bar()
        self._build_file_list_panel()
        self._build_first_slide_preview_panel()
        self._build_bottom_bar()
        self.refresh_existence_badge()
        self._refresh_list()
        self._refresh_first_slide_cards()
        self._poll_after_id = self.after(20, self._drain_ui_queue)

    def _build_top_bar(self) -> None:
        top = ctk.CTkFrame(
            self,
            height=52,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._top_bar = top
        top.grid(row=0, column=0, sticky="ew", pady=(0, theme.GAP))
        top.grid_propagate(False)
        top.grid_columnconfigure(0, weight=1)
        top.grid_rowconfigure(0, weight=1)

        self._lbl_top_title = ctk.CTkLabel(
            top,
            text="Danh sách file PowerPoint cần ghép",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
        )
        self._lbl_top_title.grid(row=0, column=0, sticky="w", padx=(14, 8), pady=8)

        btn_group = ctk.CTkFrame(top, fg_color="transparent")
        btn_group.grid(row=0, column=1, sticky="e", padx=(0, 12), pady=8)

        self.btn_pick_batch = ctk.CTkButton(
            btn_group,
            text="Chọn các file PowerPoint",
            font=(theme.FONT_UI, 12, "bold"),
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
            height=32,
            corner_radius=6,
            command=self._pick_batch_files,
        )
        self.btn_pick_batch.pack(side="left", padx=(0, 6))

        self.btn_add_more = ctk.CTkButton(
            btn_group,
            text="+ Thêm file",
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            height=32,
            width=96,
            corner_radius=6,
            command=self._add_more_files,
        )
        self.btn_add_more.pack(side="left", padx=(0, 6))

        self.btn_pick_online = ctk.CTkButton(
            btn_group,
            text="Kho Online",
            font=(theme.FONT_UI, 12),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            height=32,
            width=96,
            corner_radius=6,
            command=self._open_online_library_dialog,
        )
        self.btn_pick_online.pack(side="left")

    def _build_search_bar(self) -> None:
        bar = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._search_bar = bar
        bar.grid(row=1, column=0, sticky="ew", pady=(0, theme.GAP))
        bar.grid_columnconfigure(1, weight=1)

        self._lbl_quick_search = ctk.CTkLabel(
            bar,
            text="Tìm bài hát:",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_PRIMARY,
        )
        self._lbl_quick_search.grid(row=0, column=0, padx=(14, 8), pady=10, sticky="w")

        self.entry_quick_search = ctk.CTkEntry(
            bar,
            placeholder_text="Tìm nhanh bài hát (.pptx) từ Local & Online để thêm...",
            placeholder_text_color=theme.TEXT_MUTED,
            font=(theme.FONT_UI, 13),
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            height=34,
            corner_radius=6,
        )
        self.entry_quick_search.grid(row=0, column=1, padx=(0, 14), pady=10, sticky="ew")
        self._search_autocomplete = SongAutocompleteController(
            self.entry_quick_search,
            kind="ppt",
            search_index=self._song_search_index,
            on_select=self._on_quick_search_selected,
            schedule_ui=self._safe_after,
        )

    def _build_file_list_panel(self) -> None:
        panel = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._list_panel = panel
        panel.grid(row=2, column=0, sticky="nsew", pady=(0, theme.GAP))
        panel.grid_columnconfigure(0, weight=1)
        panel.grid_rowconfigure(1, weight=1)

        toolbar = ctk.CTkFrame(panel, fg_color="transparent")
        toolbar.grid(row=0, column=0, sticky="ew", padx=16, pady=(10, 6))
        toolbar.grid_columnconfigure(0, weight=1)

        self.lbl_count = ctk.CTkLabel(
            toolbar,
            text="0 file đã chọn",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_SECONDARY,
        )
        self.lbl_count.grid(row=0, column=0, sticky="w")

        actions = ctk.CTkFrame(toolbar, fg_color="transparent")
        actions.grid(row=0, column=1, sticky="e")

        self.btn_clear = ctk.CTkButton(
            actions,
            text="Xóa hết",
            width=74,
            font=(theme.FONT_UI, 12),
            fg_color="transparent",
            hover_color=theme.DANGER_BG,
            text_color=theme.DANGER,
            border_width=1,
            border_color=theme.DANGER_BORDER,
            height=28,
            corner_radius=6,
            command=self._clear_all,
        )
        self.btn_clear.pack(side="left")

        self.scroll_list = ctk.CTkScrollableFrame(
            panel,
            fg_color=theme.BG_APP,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            scrollbar_button_color=theme.BORDER,
            scrollbar_button_hover_color=theme.TEXT_MUTED,
            corner_radius=6,
        )
        self.scroll_list.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 12))
        self.scroll_list.grid_columnconfigure(0, weight=1)
        theme.install_autohide_scrollable_frame_scrollbar(self.scroll_list, orientation="vertical")

    def _build_first_slide_preview_panel(self) -> None:
        panel = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        self._preview_panel = panel
        panel.grid(row=3, column=0, sticky="ew", pady=(0, theme.GAP))
        panel.grid_columnconfigure(0, weight=1)

        hdr = ctk.CTkFrame(panel, fg_color="transparent")
        hdr.grid(row=0, column=0, sticky="ew", padx=14, pady=(8, 4))
        hdr.grid_columnconfigure(0, weight=1)

        self._lbl_preview_title = ctk.CTkLabel(
            hdr,
            text="Chọn nền từ slide đầu tiên (bấm lại để bỏ)",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_PRIMARY,
        )
        self._lbl_preview_title.grid(row=0, column=0, sticky="w")
        hdr_right = ctk.CTkFrame(hdr, fg_color="transparent")
        hdr_right.grid(row=0, column=1, sticky="e")

        self.lbl_first_preview_status = ctk.CTkLabel(
            hdr_right,
            text="Chưa chọn nền (giữ nguyên từng file)",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
        )
        self.lbl_first_preview_status.pack(side="left", padx=(0, 10))

        self.btn_pick_external_bg = ctk.CTkButton(
            hdr_right,
            text="+ Nền từ file khác",
            width=120,
            height=26,
            font=(theme.FONT_UI, 11),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            corner_radius=6,
            command=self._pick_external_background,
        )
        self.btn_pick_external_bg.pack(side="left", padx=(0, 6))

        self.btn_clear_external_bg = ctk.CTkButton(
            hdr_right,
            text="Bỏ nền ngoài",
            width=92,
            height=26,
            font=(theme.FONT_UI, 11),
            fg_color="transparent",
            hover_color=theme.DANGER_BG,
            text_color=theme.DANGER,
            border_width=1,
            border_color=theme.DANGER_BORDER,
            corner_radius=6,
            command=self._clear_external_background,
        )

        self.btn_toggle_preview = ctk.CTkButton(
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
            command=self._toggle_first_slide_preview,
        )
        self.btn_toggle_preview.pack(side="left")

        self.first_slide_scroll = ctk.CTkScrollableFrame(
            panel,
            orientation="horizontal",
            height=130,
            fg_color=theme.BG_APP,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            scrollbar_button_color=theme.BORDER,
            scrollbar_button_hover_color=theme.TEXT_MUTED,
            corner_radius=6,
        )
        self.first_slide_scroll.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 10))
        theme.install_autohide_scrollable_frame_scrollbar(self.first_slide_scroll, orientation="horizontal")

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
            placeholder_text="Ví dụ: Chuong_trinh_slide_chinh",
            placeholder_text_color=theme.TEXT_MUTED,
            font=(theme.FONT_UI, 13),
            fg_color=theme.BG_EDITOR,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            height=34,
            corner_radius=6,
        )
        self.entry_output_name.insert(0, "Slide_tong_hop")
        self.entry_output_name.bind("<KeyRelease>", lambda _e: self._schedule_existence_badge_refresh())
        self.entry_output_name.grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=(10, 6))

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

        self.btn_merge = ctk.CTkButton(
            action_right,
            text="Ghép PowerPoint",
            font=(theme.FONT_UI, 13, "bold"),
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
            height=36,
            width=150,
            corner_radius=theme.RADIUS,
            command=self._start_merge,
        )
        self.btn_merge.pack(side="left")

    def _set_status(self, text: str, kind: str = "neutral") -> None:
        self._status_kind = kind
        self.lbl_status.configure(text=text, text_color=theme.status_color(kind))

    def _set_preview_status(self, text: str, kind: str = "neutral") -> None:
        self._preview_status_kind = kind
        self.lbl_first_preview_status.configure(text=text, text_color=theme.status_color(kind))

    def _sync_external_bg_button(self) -> None:
        has_ext = self._external_background_source is not None
        if has_ext:
            if self.btn_clear_external_bg.winfo_manager() != "pack":
                self.btn_clear_external_bg.pack(
                    side="left", padx=(0, 6), before=self.btn_toggle_preview
                )
        else:
            if self.btn_clear_external_bg.winfo_manager() == "pack":
                self.btn_clear_external_bg.pack_forget()

    def _clear_external_background(self) -> None:
        if self._is_busy or self._external_background_source is None:
            return
        ext_resolved = self._external_background_source.resolve()
        self._external_background_source = None
        in_file_list = ext_resolved in {p.resolve() for p in self.file_paths}
        if not in_file_list:
            self._first_slide_previews.pop(ext_resolved, None)
        if self._selected_background_source == ext_resolved and not in_file_list:
            self._selected_background_source = None
            self._set_preview_status("Chưa chọn nền (giữ nguyên từng file)", "neutral")
        self._sync_external_bg_button()
        self._refresh_first_slide_cards()
        if self._selected_background_source is None:
            self._set_first_slide_preview_collapsed(False)

    def _pick_batch_files(self) -> None:
        paths = filedialog.askopenfilenames(
            parent=self,
            title="Chọn toàn bộ các file PowerPoint cần ghép",
            filetypes=[("PowerPoint files", "*.pptx *.ppt *.pptm"), ("All files", "*.*")],
        )
        if not paths:
            return
        self.file_paths = [Path(p).resolve() for p in paths]
        self.selected_index = 0 if self.file_paths else None
        self._sync_selected_background_with_files()
        if self.output_dir is None and self.file_paths:
            self.refresh_existence_badge()
        self._refresh_list()
        self._trigger_first_slide_preview()

    def _add_more_files(self) -> None:
        paths = filedialog.askopenfilenames(
            parent=self,
            title="Thêm file PowerPoint vào danh sách",
            filetypes=[("PowerPoint files", "*.pptx *.ppt *.pptm"), ("All files", "*.*")],
        )
        if not paths:
            return
        for p in paths:
            self.file_paths.append(Path(p).resolve())
        if self.selected_index is None and self.file_paths:
            self.selected_index = 0
        if self.output_dir is None and self.file_paths:
            self.refresh_existence_badge()
        self._refresh_list()
        self._trigger_first_slide_preview()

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
        if hasattr(self, "_search_autocomplete"):
            self._search_autocomplete.destroy()
        if hasattr(self, "_destroy_drag_ghost"):
            self._destroy_drag_ghost()
        for attr in ("_poll_after_id", "_badge_after_id"):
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

    def _open_online_library_dialog(self) -> None:
        client = self._get_drive_client()
        if client is None:
            self._set_status("Chưa cấu hình Link Kho Online trong Cài đặt.", "warning")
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
            kind="ppt",
            bucket="songs",
            client=client,
            on_confirm=self._add_downloaded_online_files,
            on_preview_ppt=self._preview_single_pptx_path,
        )

    def _resolve_default_save_dir(self, first_path: Path) -> Path:
        """Return first_path.parent unless first_path lives inside the Online Drive cache."""
        cache_root = (self._online_cache_root or get_drive_cache_root()).resolve()
        try:
            resolved_first = first_path.resolve()
            is_in_cache = resolved_first == cache_root or cache_root in resolved_first.parents
        except OSError:
            is_in_cache = False
        if is_in_cache:
            docs = Path.home() / "Documents"
            return docs if docs.exists() else Path.cwd()
        return first_path.parent

    def _add_downloaded_online_files(self, paths: list[Path]) -> None:
        if not paths:
            return
        for p in paths:
            self.file_paths.append(Path(p).resolve())
        if self.selected_index is None and self.file_paths:
            self.selected_index = 0
        if self.output_dir is None and self.file_paths:
            self.refresh_existence_badge()
        self._refresh_list()
        self._trigger_first_slide_preview()
        self._set_status(f"Đã thêm {len(paths)} file PowerPoint từ Kho Online.", "success")

    def _preview_single_pptx_path(self, pptx_path: Path) -> None:
        parent_dlg = (
            self._online_dialog
            if (self._online_dialog is not None and self._online_dialog.winfo_exists())
            else None
        )
        target_pptx = Path(pptx_path)
        if self._is_busy or not target_pptx.is_file():
            if parent_dlg is not None:
                try:
                    parent_dlg.grab_set()
                except Exception:
                    pass
            return
        self._is_busy = True
        self.progress.set(0)
        self._set_status(f"Đang tạo ảnh xem trước từng slide của {target_pptx.name}...", "neutral")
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
                self._safe_after(
                    lambda: self._on_dest_preview_ready(target_pptx, pngs, parent_dialog=parent_dlg)
                )
            except Exception as exc:
                self._safe_after(
                    lambda err=str(exc): self._on_dest_preview_error(err, parent_dialog=parent_dlg)
                )

        threading.Thread(target=_worker, daemon=True).start()

    def _preview_sources(self) -> list[Path]:
        sources: list[Path] = []
        if self._external_background_source is not None:
            ext_resolved = self._external_background_source.resolve()
            if ext_resolved not in {p.resolve() for p in self.file_paths}:
                sources.append(ext_resolved)
        sources.extend(self.file_paths)
        return sources

    def _pick_external_background(self) -> None:
        if self._is_busy:
            return
        chosen = filedialog.askopenfilename(
            parent=self,
            title="Chọn file PowerPoint hoặc ảnh làm nền chung",
            filetypes=[
                ("PowerPoint & Ảnh nền", "*.pptx *.ppt *.pptm *.png *.jpg *.jpeg *.bmp *.webp"),
                ("PowerPoint files", "*.pptx *.ppt *.pptm"),
                ("Image files", "*.png *.jpg *.jpeg *.bmp *.webp"),
                ("All files", "*.*"),
            ],
        )
        if not chosen:
            return
        self._set_external_background_source(Path(chosen))

    def _set_external_background_source(self, source_path: Path) -> None:
        resolved = source_path.resolve()
        self._external_background_source = resolved
        self._sync_external_bg_button()
        if self._preview_collapsed:
            self._toggle_first_slide_preview()

        if resolved.suffix.lower() in _IMAGE_BG_EXTS:
            self._first_slide_previews[resolved] = FirstSlidePreview(
                resolved, thumbnail_path=resolved, background_path=resolved
            )
            self._selected_background_source = resolved
            self._set_preview_status(
                f"Đang dùng nền ngoài: {resolved.name} (bấm lại để bỏ)", "accent"
            )
            self._refresh_first_slide_cards()
            if not self._preview_collapsed:
                self._toggle_first_slide_preview()
            return

        # Render slide 1 of the external PowerPoint file without adding it to file_paths
        self._first_preview_gen += 1
        generation = self._first_preview_gen
        self._set_preview_status(f"Đang trích nền từ: {resolved.name}...", "neutral")
        self._refresh_first_slide_cards()

        def _worker() -> None:
            try:
                previews = render_first_slide_previews(
                    [resolved],
                    self._first_slide_cache_dir,
                    width=320,
                )
                self._safe_after(lambda: self._on_external_bg_loaded(generation, resolved, previews))
            except Exception as exc:
                self._safe_after(lambda err=str(exc): self._on_first_slide_previews_error(generation, err))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_external_bg_loaded(
        self, generation: int, resolved: Path, previews: list[FirstSlidePreview]
    ) -> None:
        if not self.winfo_exists() or generation != self._first_preview_gen:
            return
        if previews:
            item = previews[0]
            self._first_slide_previews[resolved] = item
            if item.background_path is not None and item.background_path.is_file():
                self._selected_background_source = resolved
                self._set_preview_status(
                    f"Đang dùng nền ngoài: {resolved.name} (bấm lại để bỏ)", "accent"
                )
                self._refresh_first_slide_cards()
                if not self._preview_collapsed:
                    self._toggle_first_slide_preview()
                return
            else:
                self._set_preview_status(
                    f"Không trích được nền từ {resolved.name}", "warning"
                )
        self._refresh_first_slide_cards()

    def _trigger_first_slide_preview(self) -> None:
        self._first_preview_gen += 1
        generation = self._first_preview_gen
        sources = list(self.file_paths)
        if not sources:
            ext_key = self._external_background_source.resolve() if self._external_background_source else None
            ext_item = self._first_slide_previews.get(ext_key) if ext_key else None
            self._first_slide_previews.clear()
            if ext_key is not None and ext_item is not None:
                self._first_slide_previews[ext_key] = ext_item
            self._sync_selected_background_with_files()
            if self._selected_background_source is None:
                self._set_preview_status("Chưa chọn nền (giữ nguyên từng file)", "neutral")
            self._refresh_first_slide_cards()
            return

        self._set_preview_status("Đang tạo thumbnail trang đầu...", "neutral")
        self._refresh_first_slide_cards()

        def _worker() -> None:
            try:
                def _on_progress(done: int, total: int, msg: str) -> None:
                    ratio = (done / total) if total else 0.0
                    self._safe_after(lambda text=msg: self._on_first_preview_progress(generation, ratio, text))

                previews = render_first_slide_previews(
                    sources,
                    self._first_slide_cache_dir,
                    width=320,
                    progress_callback=_on_progress,
                )
                self._safe_after(lambda: self._on_first_slide_previews_loaded(generation, previews))
            except Exception as exc:
                self._safe_after(lambda err=str(exc): self._on_first_slide_previews_error(generation, err))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_first_preview_progress(self, generation: int, _ratio: float, message: str) -> None:
        if not self.winfo_exists():
            return
        if generation == self._first_preview_gen:
            self.lbl_first_preview_status.configure(text=message)

    def _on_first_slide_previews_loaded(
        self, generation: int, previews: list[FirstSlidePreview]
    ) -> None:
        if not self.winfo_exists() or generation != self._first_preview_gen:
            return
        ext_key = self._external_background_source.resolve() if self._external_background_source else None
        ext_item = self._first_slide_previews.get(ext_key) if ext_key else None
        self._first_slide_previews = {item.source_path.resolve(): item for item in previews}
        if ext_key is not None and ext_item is not None and ext_key not in self._first_slide_previews:
            self._first_slide_previews[ext_key] = ext_item
        self._sync_selected_background_with_files()
        success_count = sum(item.thumbnail_path is not None for item in previews)
        if self._selected_background_source:
            selected_name = self._selected_background_source.name
            prefix = "Đang dùng nền ngoài" if self._selected_background_source == ext_key else "Đang dùng nền từ"
            self._set_preview_status(f"{prefix}: {selected_name} (bấm lại để bỏ)", "accent")
        else:
            self._set_preview_status(
                f"Preview {success_count}/{len(previews)} file — Chưa chọn nền",
                "success" if success_count == len(previews) else "warning",
            )
        self._refresh_first_slide_cards()

    def _on_first_slide_previews_error(self, generation: int, error_msg: str) -> None:
        if not self.winfo_exists() or generation != self._first_preview_gen:
            return
        self._set_preview_status(f"Không tạo được preview: {error_msg}", "warning")
        self._refresh_first_slide_cards()

    def _refresh_first_slide_cards(self) -> None:
        preview_sources = self._preview_sources()
        if not preview_sources:
            while self._first_slide_cards:
                self._first_slide_cards.pop()["frame"].destroy()
            if self._empty_preview_label is None or not self._empty_preview_label.winfo_exists():
                self._empty_preview_label = ctk.CTkLabel(
                    self.first_slide_scroll,
                    text="Chọn file PowerPoint hoặc bấm '+ Nền từ file khác' để xem trước nền.",
                    font=(theme.FONT_UI, 12),
                    text_color=theme.TEXT_MUTED,
                )
                self._empty_preview_label.grid(row=0, column=0, padx=12, pady=24)
            return

        if self._empty_preview_label is not None and self._empty_preview_label.winfo_exists():
            self._empty_preview_label.destroy()
        self._empty_preview_label = None
        while len(self._first_slide_cards) > len(preview_sources):
            self._first_slide_cards.pop()["frame"].destroy()
        while len(self._first_slide_cards) < len(preview_sources):
            self._first_slide_cards.append(self._create_first_slide_card())

        ext_key = self._external_background_source.resolve() if self._external_background_source else None
        for index, (source, card) in enumerate(zip(preview_sources, self._first_slide_cards)):
            if card["grid_column"] != index:
                card["frame"].grid(row=0, column=index, padx=(4, 8), pady=4, sticky="n")
                card["grid_column"] = index
            is_external = ext_key is not None and source.resolve() == ext_key and ext_key not in {
                p.resolve() for p in self.file_paths
            }
            if card["source"] != source or card.get("is_external") != is_external:
                raw_label = f"Nền ngoài: {source.name}" if is_external else source.name
                label = raw_label if len(raw_label) <= 24 else raw_label[:21] + "..."
                card["caption"].configure(
                    text=label,
                    text_color=theme.ACCENT if is_external else theme.TEXT_SECONDARY,
                )
                card["source"] = source
                card["is_external"] = is_external
                card["preview_path"] = None
                card["has_result"] = None
            info = self._first_slide_previews.get(source.resolve())
            preview_path = info.thumbnail_path if info else None
            has_result = info is not None
            if card["preview_path"] != preview_path or card["has_result"] != has_result:
                if preview_path is not None and preview_path.exists():
                    image = _load_ctk_image(preview_path, 146, 78)
                    _configure_preview_card_image(card, image)
                else:
                    placeholder = "Đang tạo preview..." if info is None else "Không tạo được preview"
                    _configure_preview_card_image(card, None, placeholder)
                card["preview_path"] = preview_path
                card["has_result"] = has_result
            selected = self._selected_background_source == source.resolve()
            if card.get("selected") != selected:
                card["frame"].configure(
                    border_width=2 if selected else 1,
                    border_color=theme.ACCENT if selected else theme.BORDER,
                )
                card["selected"] = selected

    def _create_first_slide_card(self) -> dict[str, object]:
        frame = ctk.CTkFrame(
            self.first_slide_scroll,
            width=164,
            height=116,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER,
            corner_radius=6,
        )
        frame.grid_propagate(False)
        image = ctk.CTkLabel(
            frame,
            text="Đang tạo preview...",
            width=146,
            height=78,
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
        for widget in (frame, image, caption):
            widget.bind("<Button-1>", lambda _event, item=frame: self._toggle_background_selection(item))
        return {
            "frame": frame,
            "image": image,
            "caption": caption,
            "image_ref": None,
            "source": None,
            "preview_path": None,
            "has_result": None,
            "grid_column": None,
        }

    def _sync_selected_background_with_files(self) -> None:
        if self._selected_background_source is None:
            return
        valid_sources = {path.resolve() for path in self.file_paths}
        if self._external_background_source is not None:
            valid_sources.add(self._external_background_source.resolve())
        if self._selected_background_source not in valid_sources:
            self._selected_background_source = None
            self._set_preview_status("Chưa chọn nền (giữ nguyên từng file)", "neutral")
            self._set_first_slide_preview_collapsed(False)

    def _set_first_slide_preview_collapsed(self, collapsed: bool) -> None:
        if self._preview_collapsed == collapsed:
            return
        self._toggle_first_slide_preview()

    def _toggle_first_slide_preview(self) -> None:
        self._preview_collapsed = not self._preview_collapsed
        if self._preview_collapsed:
            self.first_slide_scroll.grid_forget()
            self.btn_toggle_preview.configure(text="Mở rộng ▴")
        else:
            self.first_slide_scroll.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 10))
            self.btn_toggle_preview.configure(text="Thu gọn ▾")

    def _toggle_background_selection(self, frame) -> None:
        card = next((item for item in self._first_slide_cards if item["frame"] is frame), None)
        if card is None or not isinstance(card.get("source"), Path):
            return
        source = card["source"].resolve()
        if self._selected_background_source == source:
            self._selected_background_source = None
            self._set_preview_status("Chưa chọn nền (giữ nguyên từng file)", "neutral")
            self._refresh_first_slide_cards()
            self._set_first_slide_preview_collapsed(False)
            return
        else:
            info = self._first_slide_previews.get(source)
            if info is None or info.background_path is None or not info.background_path.is_file():
                self._set_preview_status("Chưa trích xuất được nền của file này", "warning")
                return
            self._selected_background_source = source
            ext_key = self._external_background_source.resolve() if self._external_background_source else None
            prefix = "Đang dùng nền ngoài" if source == ext_key else "Đang dùng nền từ"
            self._set_preview_status(f"{prefix}: {source.name} (bấm lại để bỏ)", "accent")
            self._refresh_first_slide_cards()
            self._set_first_slide_preview_collapsed(True)
            return

    def set_default_output_dir(self, folder: Path | None) -> None:
        self.output_dir = folder
        self.refresh_existence_badge()

    def _refresh_list(self) -> None:
        count = len(self.file_paths)
        hint = " · Kéo thả hoặc bấm ▲ ▼ để đổi thứ tự" if count >= 2 else ""
        count_text = f"{count} file đã chọn{hint}"
        if count_text != self._last_count_text:
            self.lbl_count.configure(text=count_text)
            self._last_count_text = count_text

        if count == 0:
            while self._file_row_widgets:
                self._file_row_widgets.pop()["frame"].destroy()
            if self._empty_file_label is None or not self._empty_file_label.winfo_exists():
                self._empty_file_label = ctk.CTkLabel(
                    self.scroll_list,
                    text="Chưa có file nào. Nhấn 'Chọn các file PowerPoint' để chọn hàng loạt các file muốn ghép.",
                    font=(theme.FONT_UI, 13),
                    text_color=theme.TEXT_MUTED,
                )
                self._empty_file_label.grid(row=0, column=0, pady=36, padx=16)
        else:
            if self._empty_file_label is not None and self._empty_file_label.winfo_exists():
                self._empty_file_label.destroy()
            self._empty_file_label = None

            while len(self._file_row_widgets) > count:
                self._file_row_widgets.pop()["frame"].destroy()
            while len(self._file_row_widgets) < count:
                self._file_row_widgets.append(self._create_file_row())

            for idx, (path, row_data) in enumerate(zip(self.file_paths, self._file_row_widgets)):
                self._update_file_row(idx, path, row_data)

        self._update_controls_state()

    def _create_file_row(self) -> dict[str, object]:
        row = ctk.CTkFrame(
            self.scroll_list,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=6,
        )
        row.grid_columnconfigure(1, weight=1)

        num_lbl = ctk.CTkLabel(row, text="", font=(theme.FONT_UI, 12, "bold"), width=30, cursor="hand2")
        num_lbl.grid(row=0, column=0, padx=(10, 8), pady=4)

        name_lbl = ctk.CTkLabel(
            row,
            text="",
            font=(theme.FONT_UI, 13),
            text_color=theme.TEXT_PRIMARY,
            anchor="w",
            cursor="hand2",
        )
        name_lbl.grid(row=0, column=1, sticky="ew", pady=4)

        dir_lbl = ctk.CTkLabel(
            row,
            text="",
            font=(theme.FONT_UI, 11),
            text_color=theme.TEXT_MUTED,
            anchor="e",
            cursor="hand2",
        )
        dir_lbl.grid(row=0, column=2, padx=(10, 10), pady=4)

        action_box = ctk.CTkFrame(row, fg_color="transparent")
        action_box.grid(row=0, column=3, padx=(0, 8), pady=3, sticky="e")

        icon_btn_cfg = {
            "width": 28,
            "height": 26,
            "font": (theme.FONT_UI, 11, "bold"),
            "fg_color": theme.BG_SUBTLE,
            "hover_color": theme.BG_HOVER,
            "text_color": theme.TEXT_PRIMARY,
            "border_width": 1,
            "border_color": theme.BORDER,
            "corner_radius": 5,
        }
        btn_up = ctk.CTkButton(action_box, text="▲", **icon_btn_cfg)
        btn_up.pack(side="left", padx=(0, 4))

        btn_down = ctk.CTkButton(action_box, text="▼", **icon_btn_cfg)
        btn_down.pack(side="left", padx=(0, 6))

        btn_delete = ctk.CTkButton(
            action_box,
            text="✕",
            width=28,
            height=26,
            font=(theme.FONT_UI, 11, "bold"),
            fg_color="transparent",
            hover_color=theme.DANGER_BG,
            text_color=theme.DANGER,
            border_width=1,
            border_color=theme.DANGER_BORDER,
            corner_radius=5,
        )
        btn_delete.pack(side="left")

        row_data: dict[str, object] = {
            "frame": row,
            "number": num_lbl,
            "name": name_lbl,
            "directory": dir_lbl,
            "btn_up": btn_up,
            "btn_down": btn_down,
            "btn_delete": btn_delete,
            "up_state": None,
            "down_state": None,
            "del_state": None,
            "path": None,
            "visual_state": None,
            "grid_row": None,
        }
        btn_up.configure(command=lambda item=row_data: self._move_row_widget(item, -1))
        btn_down.configure(command=lambda item=row_data: self._move_row_widget(item, 1))
        btn_delete.configure(command=lambda item=row_data: self._remove_row_widget(item))

        for widget in (row, num_lbl, name_lbl, dir_lbl):
            widget.bind("<Enter>", lambda _event, item=row_data: self._on_row_enter(item))
            widget.bind("<Leave>", lambda _event, item=row_data: self._on_row_leave(item))
            widget.bind("<ButtonPress-1>", lambda event, item=row_data: self._on_row_drag_start(item, event))
            widget.bind("<B1-Motion>", self._on_row_drag_motion)
            widget.bind("<ButtonRelease-1>", self._on_row_drag_end)
            widget.bind("<MouseWheel>", self._on_drag_mousewheel)
        return row_data

    def _update_file_row(self, idx: int, path: Path, row_data: dict[str, object]) -> None:
        row = row_data["frame"]
        if row_data["grid_row"] != idx:
            row.grid(row=idx, column=0, sticky="ew", pady=(0, 4), padx=4)
            row_data["grid_row"] = idx
        if row_data["path"] != path:
            parent_str = str(path.parent)
            if len(parent_str) > 36:
                parent_str = "..." + parent_str[-33:]
            row_data["name"].configure(text=path.name)
            row_data["directory"].configure(text=parent_str)
            row_data["path"] = path
        if row_data.get("number_text") != f"{idx + 1:02d}":
            row_data["number"].configure(text=f"{idx + 1:02d}")
            row_data["number_text"] = f"{idx + 1:02d}"
        self._update_row_visual(idx)

    def _update_row_visual(self, idx: int | None) -> None:
        if idx is None or not (0 <= idx < len(self._file_row_widgets)):
            return
        row_data = self._file_row_widgets[idx]
        row = row_data["frame"]

        if self._drag_active and idx == self._drag_index:
            visual_state = "dragging_source"
        elif self._drag_active and idx == self._drag_target_index:
            visual_state = "drop_target"
        elif idx in self._swap_flash_indices:
            visual_state = "swapped"
        elif idx == self.selected_index:
            visual_state = "selected"
        elif idx == self._hovered_index and not self._drag_active:
            visual_state = "hover"
        else:
            visual_state = "normal"

        if row_data["visual_state"] != visual_state:
            if visual_state == "dragging_source":
                row.configure(fg_color=theme.BG_SUBTLE, border_color=theme.BORDER, border_width=1)
                row_data["number"].configure(text_color=theme.TEXT_MUTED)
                row_data["name"].configure(text_color=theme.TEXT_MUTED, font=(theme.FONT_UI, 13))
            elif visual_state == "drop_target":
                row.configure(fg_color=theme.BG_SELECTED, border_color=theme.ACCENT, border_width=2)
                row_data["number"].configure(text_color=theme.ACCENT)
                row_data["name"].configure(text_color=theme.ACCENT, font=(theme.FONT_UI, 13, "bold"))
            elif visual_state == "swapped":
                row.configure(fg_color=theme.SUCCESS_BG, border_color=theme.SUCCESS, border_width=2)
                row_data["number"].configure(text_color=theme.SUCCESS)
                row_data["name"].configure(text_color=theme.TEXT_PRIMARY, font=(theme.FONT_UI, 13, "bold"))
            elif visual_state == "selected":
                row.configure(fg_color=theme.BG_ROW_SELECTED, border_color=theme.ACCENT, border_width=1)
                row_data["number"].configure(text_color=theme.ACCENT)
                row_data["name"].configure(text_color=theme.TEXT_PRIMARY, font=(theme.FONT_UI, 13, "bold"))
            elif visual_state == "hover":
                row.configure(fg_color=theme.BG_SUBTLE, border_color=theme.BORDER, border_width=1)
                row_data["number"].configure(text_color=theme.TEXT_SECONDARY)
                row_data["name"].configure(text_color=theme.TEXT_PRIMARY, font=(theme.FONT_UI, 13))
            else:
                row.configure(fg_color=theme.BG_SURFACE, border_color=theme.BORDER_LIGHT, border_width=1)
                row_data["number"].configure(text_color=theme.TEXT_MUTED)
                row_data["name"].configure(text_color=theme.TEXT_PRIMARY, font=(theme.FONT_UI, 13))
            row_data["visual_state"] = visual_state

    def _row_index(self, row_data: dict[str, object]) -> int | None:
        try:
            return self._file_row_widgets.index(row_data)
        except ValueError:
            return None

    def _on_row_enter(self, row_data: dict[str, object]) -> None:
        if self._is_busy or self._drag_active:
            return
        idx = self._row_index(row_data)
        if idx is not None and self._hovered_index != idx:
            old_hovered = self._hovered_index
            self._hovered_index = idx
            self._update_row_visual(old_hovered)
            self._update_row_visual(idx)

    def _on_row_leave(self, row_data: dict[str, object]) -> None:
        if self._drag_active:
            return
        idx = self._row_index(row_data)
        if idx is None or self._hovered_index != idx:
            return
        # Ignore synthetic <Leave> when moving between child labels inside the same row
        frame = row_data["frame"]
        try:
            px, py = frame.winfo_pointerxy()
            rx, ry = frame.winfo_rootx(), frame.winfo_rooty()
            if rx <= px <= rx + frame.winfo_width() and ry <= py <= ry + frame.winfo_height():
                return
        except Exception:
            pass
        self._hovered_index = None
        self._update_row_visual(idx)

    def _refresh_drag_row_bounds(self) -> None:
        self._drag_row_bounds = [
            (item["frame"].winfo_rooty(), item["frame"].winfo_rooty() + item["frame"].winfo_height())
            for item in self._file_row_widgets
        ]

    def _update_drag_target_for_y(self, pointer_y: int) -> None:
        list_top = self.scroll_list.winfo_rooty()
        list_bottom = list_top + self.scroll_list.winfo_height()
        target_index: int | None = None
        if list_top <= pointer_y <= list_bottom:
            for idx, (top, bottom) in enumerate(self._drag_row_bounds):
                if top <= pointer_y <= bottom:
                    target_index = idx if idx != self._drag_index else None
                    break

        if target_index != self._drag_target_index:
            old_target = self._drag_target_index
            self._drag_target_index = target_index
            self._update_row_visual(old_target)
            self._update_row_visual(target_index)

    def _scroll_file_list_while_dragging(self, units: int) -> None:
        canvas = getattr(self.scroll_list, "_parent_canvas", None)
        if canvas is None or units == 0:
            return
        canvas.yview_scroll(units, "units")
        self.scroll_list.update_idletasks()
        self._refresh_drag_row_bounds()
        self._update_drag_target_for_y(self._drag_last_pointer_y)

    def _on_drag_mousewheel(self, event):
        if not self._drag_active:
            return None
        delta = getattr(event, "delta", 0)
        if delta == 0:
            return "break"
        units = -1 if delta > 0 else 1
        self._scroll_file_list_while_dragging(units * 2)
        return "break"

    def _start_drag_autoscroll(self, direction: int) -> None:
        self._drag_autoscroll_dir = direction
        if self._drag_autoscroll_id is None:
            self._drag_autoscroll_id = self.after(55, self._run_drag_autoscroll)

    def _stop_drag_autoscroll(self) -> None:
        self._drag_autoscroll_dir = 0
        if self._drag_autoscroll_id is not None:
            try:
                self.after_cancel(self._drag_autoscroll_id)
            except Exception:
                pass
            self._drag_autoscroll_id = None

    def _run_drag_autoscroll(self) -> None:
        self._drag_autoscroll_id = None
        if not self._drag_active or self._drag_autoscroll_dir == 0 or not self.winfo_exists():
            return
        self._scroll_file_list_while_dragging(self._drag_autoscroll_dir)
        self._drag_autoscroll_id = self.after(55, self._run_drag_autoscroll)

    def _show_drag_ghost(self, index: int, y_root: int) -> None:
        self._destroy_drag_ghost()
        if not (0 <= index < len(self.file_paths)):
            return
        path = self.file_paths[index]
        row_frame = self._file_row_widgets[index]["frame"]
        width = max(320, row_frame.winfo_width())
        height = max(34, row_frame.winfo_height())
        x_pos = row_frame.winfo_rootx()
        self._drag_ghost_geom = (x_pos, width, height)
        self._refresh_drag_row_bounds()

        ghost = tk.Toplevel(self)
        ghost.overrideredirect(True)
        try:
            ghost.attributes("-topmost", True)
            ghost.attributes("-alpha", 0.94)
        except tk.TclError:
            pass
        ghost.configure(bg=theme.ACCENT)

        inner = tk.Frame(ghost, bg=theme.BG_SURFACE, padx=10, pady=5)
        inner.pack(fill="both", expand=True, padx=2, pady=2)

        ghost_lbl = tk.Label(
            inner,
            text=f"{index + 1:02d}   {path.name}",
            bg=theme.BG_SURFACE,
            fg=theme.TEXT_PRIMARY,
            font=(theme.FONT_UI, 11, "bold"),
            anchor="w",
        )
        ghost_lbl.pack(side="left", fill="x", expand=True)

        for widget in (ghost, inner, ghost_lbl):
            widget.bind("<MouseWheel>", self._on_drag_mousewheel)

        ghost.geometry(f"{width}x{height}+{x_pos}+{max(0, y_root - height // 2)}")
        self._drag_ghost = ghost

    def _move_drag_ghost(self, y_root: int) -> None:
        if self._drag_ghost is None or not self._drag_ghost.winfo_exists():
            return
        x_pos, width, height = self._drag_ghost_geom
        self._drag_ghost.geometry(f"{width}x{height}+{x_pos}+{max(0, y_root - height // 2)}")

    def _destroy_drag_ghost(self) -> None:
        self._stop_drag_autoscroll()
        self._drag_row_bounds.clear()
        if self._drag_ghost is not None:
            try:
                if self._drag_ghost.winfo_exists():
                    self._drag_ghost.destroy()
            except Exception:
                pass
            self._drag_ghost = None

    def _on_row_drag_start(self, row_data: dict[str, object], event=None) -> None:
        if self._is_busy:
            return
        index = self._row_index(row_data)
        if index is None:
            return
        old_selected = self.selected_index
        self._drag_index = index
        self._drag_target_index = None
        self._drag_active = False
        self._drag_start_y = event.y_root if event is not None else 0
        self._drag_last_pointer_y = self._drag_start_y
        self.selected_index = index
        self._update_row_visual(old_selected)
        self._update_row_visual(index)

    def _on_row_drag_motion(self, event) -> None:
        if self._is_busy or self._drag_index is None or len(self._file_row_widgets) < 2:
            return
        pointer_y = event.y_root
        self._drag_last_pointer_y = pointer_y
        if not self._drag_active:
            if abs(pointer_y - self._drag_start_y) < 4:
                return
            self._drag_active = True
            old_hovered = self._hovered_index
            self._hovered_index = None
            self._show_drag_ghost(self._drag_index, pointer_y)
            self._update_row_visual(old_hovered)
            self._update_row_visual(self._drag_index)

        self._move_drag_ghost(pointer_y)
        self._update_drag_target_for_y(pointer_y)

        list_top = self.scroll_list.winfo_rooty()
        list_bottom = list_top + self.scroll_list.winfo_height()
        edge_zone = 28
        if pointer_y < list_top + edge_zone:
            self._start_drag_autoscroll(-1)
        elif pointer_y > list_bottom - edge_zone:
            self._start_drag_autoscroll(1)
        else:
            self._stop_drag_autoscroll()

    def _on_row_drag_end(self, _event=None) -> None:
        self._destroy_drag_ghost()
        if self._drag_index is None:
            return
        src = self._drag_index
        dst = self._drag_target_index
        was_active = self._drag_active
        self._drag_index = None
        self._drag_target_index = None
        self._drag_active = False

        if was_active and dst is not None and dst != src:
            self._swap_files(src, dst)
        else:
            self._update_row_visual(src)
            self._update_row_visual(dst)

    def _swap_files(self, idx_a: int, idx_b: int) -> None:
        if idx_a == idx_b:
            return
        if not (0 <= idx_a < len(self.file_paths) and 0 <= idx_b < len(self.file_paths)):
            return
        self.file_paths[idx_a], self.file_paths[idx_b] = self.file_paths[idx_b], self.file_paths[idx_a]
        self.selected_index = idx_b
        self._swap_flash_indices = {idx_a, idx_b}
        self._refresh_list()
        self._refresh_first_slide_cards()
        self._safe_after(lambda: self.after(260, self._clear_swap_flash))

    def _clear_swap_flash(self) -> None:
        if not self.winfo_exists():
            return
        if self._swap_flash_indices:
            flashed = list(self._swap_flash_indices)
            self._swap_flash_indices.clear()
            for idx in flashed:
                self._update_row_visual(idx)

    def _move_row_widget(self, row_data: dict[str, object], delta: int) -> None:
        if self._is_busy:
            return
        index = self._row_index(row_data)
        if index is None:
            return
        target = index + delta
        if 0 <= target < len(self.file_paths):
            self._swap_files(index, target)

    def _remove_row_widget(self, row_data: dict[str, object]) -> None:
        if self._is_busy:
            return
        index = self._row_index(row_data)
        if index is None:
            return
        self._remove_at(index)

    def _remove_at(self, index: int) -> None:
        if not (0 <= index < len(self.file_paths)):
            return
        self._file_row_widgets.pop(index)["frame"].destroy()
        del self.file_paths[index]
        self._hovered_index = None
        self._sync_selected_background_with_files()
        if not self.file_paths:
            self.selected_index = None
        elif self.selected_index is not None and self.selected_index >= len(self.file_paths):
            self.selected_index = len(self.file_paths) - 1
        self._refresh_list()
        self._trigger_first_slide_preview()

    def _clear_all(self) -> None:
        if not self.file_paths:
            return
        if len(self.file_paths) >= 3:
            confirm = messagebox.askyesno(
                "Xóa toàn bộ danh sách",
                f"Bạn có chắc muốn xóa cả {len(self.file_paths)} file khỏi danh sách không?",
                parent=self,
            )
            if not confirm:
                return
        self._destroy_drag_ghost()
        self.file_paths.clear()
        self.selected_index = None
        self._hovered_index = None
        self._drag_index = None
        self._drag_target_index = None
        self._drag_active = False
        self._swap_flash_indices.clear()
        self._refresh_list()
        self._trigger_first_slide_preview()

    def _set_btn_state(self, key: str, btn: ctk.CTkButton, state: str) -> None:
        if self._control_states.get(key) != state:
            btn.configure(state=state)
            self._control_states[key] = state

    def _update_controls_state(self) -> None:
        count = len(self.file_paths)
        has_files = count > 0
        disabled_all = self._is_busy
        has_output = self.last_output_path is not None and self.last_output_path.exists()

        self._set_btn_state("pick", self.btn_pick_batch, "disabled" if disabled_all else "normal")
        self._set_btn_state("add", self.btn_add_more, "disabled" if disabled_all else "normal")
        self._set_btn_state("pick_online", self.btn_pick_online, "disabled" if disabled_all else "normal")
        self._set_btn_state("ext_bg", self.btn_pick_external_bg, "disabled" if disabled_all else "normal")
        self._set_btn_state("clear_ext_bg", self.btn_clear_external_bg, "disabled" if disabled_all else "normal")
        self._set_btn_state("merge", self.btn_merge, "normal" if (has_files and not disabled_all) else "disabled")
        self._set_btn_state("clear", self.btn_clear, "normal" if (has_files and not disabled_all) else "disabled")

        for idx, row_data in enumerate(self._file_row_widgets):
            up_state = "normal" if (not disabled_all and idx > 0) else "disabled"
            down_state = "normal" if (not disabled_all and idx < count - 1) else "disabled"
            del_state = "disabled" if disabled_all else "normal"
            if row_data["up_state"] != up_state:
                row_data["btn_up"].configure(state=up_state)
                row_data["up_state"] = up_state
            if row_data["down_state"] != down_state:
                row_data["btn_down"].configure(state=down_state)
                row_data["down_state"] = down_state
            if row_data["del_state"] != del_state:
                row_data["btn_delete"].configure(state=del_state)
                row_data["del_state"] = del_state

        dest_state = "normal" if (has_output and not disabled_all) else "disabled"
        self._set_btn_state("open_file", self.btn_open_file, dest_state)
        self._set_btn_state("open_folder", self.btn_open_folder, dest_state)

    def set_default_song_output_dir(self, folder: Path | None) -> None:
        self.song_output_dir = folder

    def _start_merge(self) -> None:
        if self._is_busy:
            return
        if not self.file_paths:
            messagebox.showwarning("Thiếu file", "Vui lòng chọn ít nhất 1 file PowerPoint.", parent=self)
            return

        target_bucket = "list"
        if len(self.file_paths) == 1:
            choice = messagebox.askyesnocancel(
                "Chỉ có 1 file PowerPoint",
                "Hiện chỉ có 1 file PowerPoint. Bạn muốn lưu vào thư mục Songs (bài lẻ) "
                "thay vì List (file ghép) không?\n\n"
                "• Yes: Lưu vào Songs (bài lẻ)\n"
                "• No: Vẫn lưu vào List\n"
                "• Cancel: Hủy",
                parent=self,
            )
            if choice is None:
                return
            if choice is True:
                target_bucket = "songs"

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

        out_name = self.entry_output_name.get().strip()
        if not out_name:
            messagebox.showwarning("Thiếu tên file", "Vui lòng nhập tiêu đề / tên file đích.", parent=self)
            return
        if _INVALID_FILENAME_RE.search(out_name):
            messagebox.showwarning(
                "Tên file không hợp lệ",
                'Tên file không được chứa các ký tự: \\ / : * ? " < > |',
                parent=self,
            )
            return

        temp_dir_obj: tempfile.TemporaryDirectory[str] | None = None
        if save_local:
            if target_bucket == "songs":
                target_dir = self.song_output_dir or self.output_dir or self._resolve_default_save_dir(self.file_paths[0])
            else:
                target_dir = self.output_dir or self._resolve_default_save_dir(self.file_paths[0])
            try:
                target_dir.mkdir(parents=True, exist_ok=True)
            except OSError as exc:
                friendly = theme.format_file_save_error(exc, target_dir, "PowerPoint")
                self._set_status(f"Lỗi: {friendly.splitlines()[0]}", "danger")
                messagebox.showerror("Không thể tạo thư mục lưu", friendly, parent=self)
                return
        else:
            temp_dir_obj = tempfile.TemporaryDirectory(prefix="tool_slide_merge_online_")
            target_dir = Path(temp_dir_obj.name)

        out_path = target_dir / out_name
        if out_path.suffix.lower() != ".pptx":
            out_path = out_path.with_suffix(".pptx")

        if save_local and out_path.exists():
            overwrite = messagebox.askyesno(
                "File đã tồn tại",
                f"File '{out_path.name}' đã tồn tại trong thư mục đích.\nBạn có muốn ghi đè không?",
                parent=self,
            )
            if not overwrite:
                return

        files_copy = list(self.file_paths)
        background_image_path = None
        selected_background_name = None
        if self._selected_background_source is not None:
            selected_preview = self._first_slide_previews.get(self._selected_background_source)
            if (selected_preview is None or selected_preview.background_path is None
                    or not selected_preview.background_path.is_file()):
                if temp_dir_obj is not None:
                    temp_dir_obj.cleanup()
                messagebox.showwarning(
                    "Chưa có preview nền",
                    "Hãy chờ preview nền được tạo xong rồi chọn lại.",
                    parent=self,
                )
                return
            background_image_path = selected_preview.background_path
            selected_background_name = self._selected_background_source.name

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
        progress_text = (
            f"Đang ghép và áp nền từ: {selected_background_name}..."
            if selected_background_name else "Đang khởi tạo PowerPoint..."
        )
        self._set_status(progress_text, "neutral")
        self._update_controls_state()

        def _worker() -> None:
            try:
                def _on_progress(done: int, total: int, msg: str) -> None:
                    ratio = (done / total) if total else 0.0
                    self._safe_after(lambda r=ratio, m=msg: self._on_progress_ui(r, m))

                result = merge_presentations(
                    files_copy,
                    out_path,
                    progress_callback=_on_progress,
                    background_image_path=background_image_path,
                )
                upload_result: tuple[int, int, list[str]] | None = None
                if save_online and drive_client is not None:
                    self._safe_after(
                        lambda: self._on_progress_ui(1.0, "Đang tải lên Kho Online...")
                    )
                    try:
                        upload_result = upload_files_with_confirmation(
                            self,
                            drive_client,
                            "ppt",
                            [(result, result.name)],
                            prompt_fn=marshaled_prompt,
                            bucket=target_bucket,
                        )
                    except Exception as upload_exc:
                        upload_result = (0, 0, [f"Lỗi tải lên Kho Online: {upload_exc}"])
                self._safe_after(
                    lambda: self._on_merge_success(
                        result,
                        save_local=save_local,
                        save_online=save_online,
                        upload_result=upload_result,
                    )
                )
            except Exception as exc:
                friendly = theme.format_file_save_error(exc, out_path, "PowerPoint")
                self._safe_after(lambda err=friendly: self._on_merge_error(err))
            finally:
                if temp_dir_obj is not None:
                    temp_dir_obj.cleanup()

        threading.Thread(target=_worker, daemon=True).start()

    def _on_progress_ui(self, ratio: float, msg: str) -> None:
        if not self.winfo_exists():
            return
        self.progress.set(ratio)
        self._set_status(msg, "neutral")

    def _on_merge_success(
        self,
        result: Path,
        *,
        save_local: bool = True,
        save_online: bool = False,
        upload_result: tuple[int, int, list[str]] | None = None,
    ) -> None:
        if not self.winfo_exists():
            return
        self.progress.set(1.0)
        if save_local:
            self.last_output_path = result
        self._is_busy = False

        if save_online:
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
                local_saved_label=result.name if save_local else "",
                item_label="file PowerPoint",
            )
            self._set_status(status_text, status_kind)
            self._update_controls_state()
            self.refresh_existence_badge()
            if errors:
                messagebox.showerror("Lỗi tải lên Kho Online", "\n".join(errors), parent=self)
            return

        self._set_status(f"Hoàn tất! Đã lưu: {result.name}", "success")
        self._update_controls_state()
        self.refresh_existence_badge()

    def _on_merge_error(self, error_msg: str) -> None:
        if not self.winfo_exists():
            return
        self._is_busy = False
        self.progress.set(0)
        short_err = error_msg.splitlines()[0] if error_msg else "Không xác định"
        self._set_status(f"Lỗi: {short_err}", "danger")
        self._update_controls_state()
        messagebox.showerror("Không thể ghép PowerPoint", error_msg, parent=self)

    def _preview_destination_slides(self) -> None:
        if not self.last_output_path or not self.last_output_path.exists():
            return

        target_pptx = self.last_output_path
        self._is_busy = True
        self.progress.set(0)
        self.lbl_status.configure(text="Đang tạo ảnh xem trước từng slide...", text_color=theme.TEXT_SECONDARY)
        self._update_controls_state()

        def _worker() -> None:
            try:
                def _on_progress(done: int, total: int, msg: str) -> None:
                    ratio = (done / total) if total else 0.0
                    self._safe_after(lambda: self._on_progress_ui(ratio, msg))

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

    def _on_dest_preview_ready(
        self,
        pptx_path: Path,
        pngs: list[Path],
        *,
        parent_dialog: tk.Toplevel | None = None,
    ) -> None:
        if not self.winfo_exists():
            return
        self._is_busy = False
        self.progress.set(1.0)
        self._set_status(f"Đã tạo preview {len(pngs)} slide của {pptx_path.name}.", "success")
        self._update_controls_state()
        if not pngs:
            msg_parent = (
                parent_dialog
                if (parent_dialog is not None and parent_dialog.winfo_exists())
                else self
            )
            messagebox.showinfo("Trống", "File PowerPoint đích không có slide nào.", parent=msg_parent)
            if parent_dialog is not None and parent_dialog.winfo_exists():
                try:
                    parent_dialog.grab_set()
                except Exception:
                    pass
            return
        if self._dest_preview_dialog is not None and self._dest_preview_dialog.winfo_exists():
            self._dest_preview_dialog.destroy()
        self._dest_preview_dialog = SlidePreviewDialog(
            self, pptx_path, pngs, parent_dialog=parent_dialog
        )

    def _on_dest_preview_error(
        self,
        error_msg: str,
        *,
        parent_dialog: tk.Toplevel | None = None,
    ) -> None:
        if not self.winfo_exists():
            return
        self._is_busy = False
        self.progress.set(0)
        self._set_status(f"Lỗi tạo preview: {error_msg}", "danger")
        self._update_controls_state()
        msg_parent = (
            parent_dialog
            if (parent_dialog is not None and parent_dialog.winfo_exists())
            else self
        )
        messagebox.showerror("Không thể tạo preview", error_msg, parent=msg_parent)
        if parent_dialog is not None and parent_dialog.winfo_exists():
            try:
                parent_dialog.grab_set()
            except Exception:
                pass

    def apply_theme_colors(self) -> None:
        """Retheme all existing Tab 3 widgets and open preview dialog in-place without redundant redraws."""
        theme.retheme_frame_fast(self, fg_color="transparent", bg_color=theme.BG_APP)
        for panel in (self._top_bar, self._search_bar, self._list_panel, self._preview_panel, self._bottom_bar):
            theme.retheme_frame_fast(
                panel, fg_color=theme.BG_SURFACE, border_color=theme.BORDER_LIGHT, bg_color=theme.BG_APP
            )
        self._lbl_top_title.configure(text_color=theme.TEXT_PRIMARY)
        self._lbl_quick_search.configure(text_color=theme.TEXT_PRIMARY)
        theme.recolor_button_fast(
            self.btn_pick_batch,
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
        )
        for btn in (
            self.btn_add_more,
            self.btn_pick_online,
            self.btn_pick_external_bg,
            self.btn_toggle_preview,
            self.btn_open_file,
            self.btn_open_folder,
        ):
            theme.recolor_button_fast(
                btn,
                fg_color=theme.BG_SUBTLE,
                hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_PRIMARY,
                border_color=theme.BORDER,
            )
        for danger_btn in (self.btn_clear, self.btn_clear_external_bg):
            theme.recolor_button_fast(
                danger_btn,
                hover_color=theme.DANGER_BG,
                text_color=theme.DANGER,
                border_color=theme.DANGER_BORDER,
            )
        theme.recolor_button_fast(
            self.btn_merge,
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
        )

        for scroll in (self.scroll_list, self.first_slide_scroll):
            theme.sync_scrollable_frame_theme(
                scroll, fg_color=theme.BG_APP, border_color=theme.BORDER_LIGHT
            )

        self.lbl_count.configure(text_color=theme.TEXT_SECONDARY)
        self._lbl_preview_title.configure(text_color=theme.TEXT_PRIMARY)
        self.lbl_first_preview_status.configure(
            text_color=theme.status_color(self._preview_status_kind)
        )
        self._lbl_output_name.configure(text_color=theme.TEXT_PRIMARY)
        for entry in (self.entry_output_name, self.entry_quick_search):
            entry.configure(
                fg_color=theme.BG_EDITOR,
                border_color=theme.BORDER,
                text_color=theme.TEXT_PRIMARY,
                placeholder_text_color=theme.TEXT_MUTED,
            )
            if hasattr(entry, "_entry"):
                entry._entry.configure(insertbackground=theme.TEXT_PRIMARY)
        if hasattr(self, "_search_autocomplete"):
            self._search_autocomplete.apply_theme_colors()
        self._lbl_save_target.configure(text_color=theme.TEXT_SECONDARY)
        theme.sync_segmented_button_theme(self.seg_save_target)
        self.progress.configure(fg_color=theme.BG_SUBTLE, progress_color=theme.ACCENT)
        self.lbl_status.configure(text_color=theme.status_color(self._status_kind))
        self.refresh_existence_badge()

        if self._empty_file_label is not None and self._empty_file_label.winfo_exists():
            self._empty_file_label.configure(text_color=theme.TEXT_MUTED)
        if self._empty_preview_label is not None and self._empty_preview_label.winfo_exists():
            self._empty_preview_label.configure(text_color=theme.TEXT_MUTED)

        for idx, row in enumerate(self._file_row_widgets):
            row["visual_state"] = None
            row["number"].configure(text_color=theme.ACCENT)
            row["name"].configure(text_color=theme.TEXT_PRIMARY)
            row["directory"].configure(text_color=theme.TEXT_MUTED)
            for b in (row["btn_up"], row["btn_down"]):
                b.configure(
                    fg_color=theme.BG_SUBTLE,
                    hover_color=theme.BG_HOVER,
                    text_color=theme.TEXT_PRIMARY,
                    border_color=theme.BORDER,
                )
            row["btn_delete"].configure(
                hover_color=theme.DANGER_BG,
                text_color=theme.DANGER,
                border_color=theme.DANGER_BORDER,
            )
            self._update_row_visual(idx)

        for card in self._first_slide_cards:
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

        if self._dest_preview_dialog is not None and self._dest_preview_dialog.winfo_exists():
            self._dest_preview_dialog.apply_theme_colors()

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
        local_dir = self.output_dir
        if local_dir is None and self.file_paths:
            local_dir = self._resolve_default_save_dir(self.file_paths[0])
        if self._song_search_index is not None and name:
            exists_local, exists_online = self._song_search_index.check_file_existence(
                "ppt", "list", name, local_dir=local_dir
            )
        else:
            exists_local, exists_online = False, False
        text, txt_col, bg_col = format_existence_badge(exists_local, exists_online)
        self.lbl_exists_badge.configure(text=text, text_color=txt_col, fg_color=bg_col)

    def set_song_search_index(self, index: SongSearchIndex | None) -> None:
        self._song_search_index = index
        if hasattr(self, "_search_autocomplete"):
            self._search_autocomplete.set_search_index(index)

    def dismiss_autocomplete(self) -> None:
        if hasattr(self, "_search_autocomplete"):
            self._search_autocomplete.dismiss()

    def _on_quick_search_selected(self, item: SongSearchItem) -> None:
        if self._song_search_index is None:
            return
        if self._is_busy:
            self._set_status("Đang xử lý tác vụ khác, vui lòng đợi xong rồi thêm bài.", "neutral")
            return
        with self._search_autocomplete.suppress():
            self.entry_quick_search.delete(0, "end")

        if item.local_path is not None and item.local_path.is_file():
            self._add_quick_search_path(item.local_path, item.display_name)
            return

        self._set_status(f"Đang tải bài '{item.display_name}' từ Kho Online...", "neutral")
        search_index = self._song_search_index

        def _download_worker() -> None:
            try:
                path = search_index.resolve_song_file(item)
            except Exception as exc:
                err = str(exc) or "Không thể tải bài từ Kho Online."
                self._safe_after(
                    lambda: self._set_status(f"Lỗi tải bài '{item.display_name}': {err}", "danger")
                )
                return
            self._safe_after(lambda: self._add_quick_search_path(path, item.display_name))

        threading.Thread(target=_download_worker, daemon=True).start()

    def _add_quick_search_path(self, path: Path, display_name: str) -> None:
        if not self.winfo_exists():
            return
        resolved = path.resolve()
        if any(existing.resolve() == resolved for existing in self.file_paths):
            self._set_status(f"Bài '{display_name}' đã có sẵn trong danh sách.", "neutral")
            return
        self.file_paths.append(resolved)
        if self.selected_index is None:
            self.selected_index = 0
        if self.output_dir is None:
            self.refresh_existence_badge()
        self._refresh_list()
        self._trigger_first_slide_preview()
        self._set_status("", "neutral")

    def _open_last_file(self) -> None:
        if self.last_output_path and self.last_output_path.exists():
            os.startfile(str(self.last_output_path))

    def _open_last_folder(self) -> None:
        if self.last_output_path and self.last_output_path.parent.exists():
            os.startfile(str(self.last_output_path.parent))
