"""Tab 1: PowerPoint merger with first-slide and destination previews."""

from __future__ import annotations

import os
import tempfile
import threading
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk
from PIL import Image

from core.ppt_merger import merge_presentations
from core.ppt_preview import FirstSlidePreview, render_first_slide_previews, render_presentation_previews
from ui import theme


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

    def __init__(self, master, pptx_path: Path, slide_pngs: list[Path]) -> None:
        super().__init__(master)
        self.title(f"Xem trước slide — {pptx_path.name}")
        self.geometry("940x680")
        self.minsize(760, 560)
        self.configure(fg_color=theme.BG_APP)
        self.transient(master.winfo_toplevel())

        self.slide_pngs = slide_pngs
        self.current_idx = 0
        self._main_img_ref: ctk.CTkImage | None = None
        self._thumb_refs: list[ctk.CTkImage] = []
        self._thumb_cards: list[ctk.CTkFrame] = []

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._build_header(pptx_path)
        self._build_main_stage()
        self._build_thumb_strip()

        self.bind("<Left>", lambda _e: self._go_prev())
        self.bind("<Right>", lambda _e: self._go_next())
        self._show_slide(0)

    def _build_header(self, pptx_path: Path) -> None:
        hdr = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        hdr.grid(row=0, column=0, sticky="ew", padx=18, pady=(14, 10))
        hdr.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            hdr,
            text=f"File đích: {pptx_path.name} ({len(self.slide_pngs)} trang)",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
        ).grid(row=0, column=0, sticky="w", padx=14, pady=10)

        nav = ctk.CTkFrame(hdr, fg_color="transparent")
        nav.grid(row=0, column=1, sticky="e", padx=14, pady=8)

        self.btn_prev = ctk.CTkButton(
            nav,
            text="← Trang trước",
            width=102,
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
            text="Trang sau →",
            width=102,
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
        stage = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        stage.grid(row=1, column=0, sticky="nsew", padx=18, pady=(0, 10))
        stage.grid_columnconfigure(0, weight=1)
        stage.grid_rowconfigure(0, weight=1)

        self.lbl_stage = ctk.CTkLabel(stage, text="")
        self.lbl_stage.grid(row=0, column=0, padx=16, pady=16)

    def _build_thumb_strip(self) -> None:
        strip = ctk.CTkScrollableFrame(
            self,
            orientation="horizontal",
            height=110,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        strip.grid(row=2, column=0, sticky="ew", padx=18, pady=(0, 14))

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

            for w in (card, lbl_img, lbl_num):
                w.bind("<Button-1>", lambda _e, i=idx: self._show_slide(i))
            self._thumb_cards.append(card)

    def _show_slide(self, index: int) -> None:
        if not self.slide_pngs:
            return
        self.current_idx = max(0, min(index, len(self.slide_pngs) - 1))
        self._main_img_ref = _load_ctk_image(self.slide_pngs[self.current_idx], 840, 430)
        self.lbl_stage.configure(image=self._main_img_ref)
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


class PowerPointMergeTab(ctk.CTkFrame):
    """PowerPoint merger with first-slide previews and destination slide preview."""

    def __init__(self, master) -> None:
        super().__init__(master, fg_color="transparent")
        self.file_paths: list[Path] = []
        self.selected_index: int | None = None
        self.output_dir: Path | None = None
        self.last_output_path: Path | None = None
        self._is_busy = False
        self._first_preview_gen = 0
        self._first_slide_previews: dict[Path, FirstSlidePreview] = {}
        self._first_slide_cards: list[dict[str, object]] = []
        self._selected_background_source: Path | None = None
        self._empty_preview_label: ctk.CTkLabel | None = None
        self._file_row_widgets: list[dict[str, object]] = []
        self._empty_file_label: ctk.CTkLabel | None = None

        self._cache_root = Path(tempfile.gettempdir()) / "tool_slide_cache"
        self._first_slide_cache_dir = self._cache_root / "first_slide_preview"
        self._slide_preview_dir = self._cache_root / "dest_preview"

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._build_top_bar()
        self._build_file_list_panel()
        self._build_first_slide_preview_panel()
        self._build_bottom_bar()
        self._refresh_list()
        self._refresh_first_slide_cards()

    def _build_top_bar(self) -> None:
        top = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        top.grid(row=0, column=0, sticky="ew", pady=(0, theme.GAP))
        top.grid_columnconfigure(0, weight=1)

        left_info = ctk.CTkFrame(top, fg_color="transparent")
        left_info.grid(row=0, column=0, sticky="w", padx=16, pady=12)

        ctk.CTkLabel(
            left_info,
            text="Danh sách file PowerPoint cần ghép",
            font=(theme.FONT_UI, 14, "bold"),
            text_color=theme.TEXT_PRIMARY,
        ).pack(anchor="w")

        ctk.CTkLabel(
            left_info,
            text="Chọn 1 loạt toàn bộ các file muốn ghép, sau đó chỉnh lại thứ tự hoặc thêm/xóa nếu cần.",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
        ).pack(anchor="w", pady=(2, 0))

        btn_group = ctk.CTkFrame(top, fg_color="transparent")
        btn_group.grid(row=0, column=1, sticky="e", padx=16, pady=12)

        self.btn_pick_batch = ctk.CTkButton(
            btn_group,
            text="Chọn các file PowerPoint",
            font=(theme.FONT_UI, 13, "bold"),
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
            height=36,
            corner_radius=theme.RADIUS,
            command=self._pick_batch_files,
        )
        self.btn_pick_batch.pack(side="left", padx=(0, 8))

        self.btn_add_more = ctk.CTkButton(
            btn_group,
            text="+ Thêm file",
            font=(theme.FONT_UI, 13),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=1,
            border_color=theme.BORDER,
            height=36,
            width=104,
            corner_radius=theme.RADIUS,
            command=self._add_more_files,
        )
        self.btn_add_more.pack(side="left")

    def _build_file_list_panel(self) -> None:
        panel = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        panel.grid(row=1, column=0, sticky="nsew", pady=(0, theme.GAP))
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

        btn_cfg = {
            "font": (theme.FONT_UI, 12),
            "fg_color": theme.BG_SUBTLE,
            "hover_color": theme.BG_HOVER,
            "text_color": theme.TEXT_PRIMARY,
            "border_width": 1,
            "border_color": theme.BORDER,
            "height": 30,
            "corner_radius": 6,
        }

        self.btn_up = ctk.CTkButton(actions, text="Lên", width=64, command=self._move_up, **btn_cfg)
        self.btn_up.pack(side="left", padx=(0, 6))

        self.btn_down = ctk.CTkButton(actions, text="Xuống", width=68, command=self._move_down, **btn_cfg)
        self.btn_down.pack(side="left", padx=(0, 6))

        self.btn_remove = ctk.CTkButton(actions, text="Xóa file", width=76, command=self._remove_selected, **btn_cfg)
        self.btn_remove.pack(side="left", padx=(0, 6))

        self.btn_clear = ctk.CTkButton(
            actions,
            text="Xóa hết",
            width=76,
            font=(theme.FONT_UI, 12),
            fg_color="transparent",
            hover_color="#FEE2E2",
            text_color=theme.DANGER,
            border_width=1,
            border_color="#FCA5A5",
            height=30,
            corner_radius=6,
            command=self._clear_all,
        )
        self.btn_clear.pack(side="left")

        self.scroll_list = ctk.CTkScrollableFrame(
            panel,
            fg_color=theme.BG_APP,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=6,
        )
        self.scroll_list.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 12))
        self.scroll_list.grid_columnconfigure(0, weight=1)

    def _build_first_slide_preview_panel(self) -> None:
        panel = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        panel.grid(row=2, column=0, sticky="ew", pady=(0, theme.GAP))
        panel.grid_columnconfigure(0, weight=1)

        hdr = ctk.CTkFrame(panel, fg_color="transparent")
        hdr.grid(row=0, column=0, sticky="ew", padx=16, pady=(10, 4))
        hdr.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            hdr,
            text="Chọn nền từ slide đầu tiên (bấm lần nữa để bỏ chọn)",
            font=(theme.FONT_UI, 12, "bold"),
            text_color=theme.TEXT_PRIMARY,
        ).grid(row=0, column=0, sticky="w")
        self.lbl_first_preview_status = ctk.CTkLabel(
            hdr,
            text="· Không chọn: giữ nguyên định dạng từng file",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
        )
        self.lbl_first_preview_status.grid(row=0, column=1, sticky="e")

        self.first_slide_scroll = ctk.CTkScrollableFrame(
            panel,
            orientation="horizontal",
            height=134,
            fg_color=theme.BG_APP,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=6,
        )
        self.first_slide_scroll.grid(row=1, column=0, sticky="ew", padx=16, pady=(0, 12))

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
            text="Tên file sau khi ghép:",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
        ).grid(row=0, column=0, sticky="w", padx=(16, 10), pady=(12, 6))

        self.entry_output_name = ctk.CTkEntry(
            bottom,
            placeholder_text="Ví dụ: Chuong_trinh_slide_chinh",
            font=(theme.FONT_UI, 13),
            fg_color=theme.BG_SURFACE,
            border_color=theme.BORDER,
            text_color=theme.TEXT_PRIMARY,
            height=36,
            corner_radius=6,
        )
        self.entry_output_name.insert(0, "Slide_tong_hop")
        self.entry_output_name.grid(row=0, column=1, sticky="ew", padx=(0, 10), pady=(12, 6))

        folder_box = ctk.CTkFrame(bottom, fg_color="transparent")
        folder_box.grid(row=0, column=2, sticky="e", padx=(0, 16), pady=(12, 6))

        self.lbl_folder = ctk.CTkLabel(
            folder_box,
            text="Lưu tại: (theo file đầu tiên)",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
        )
        self.lbl_folder.pack(side="left", padx=(0, 8))

        self.btn_folder = ctk.CTkButton(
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
        )
        self.btn_folder.pack(side="left")

        status_row = ctk.CTkFrame(bottom, fg_color="transparent")
        status_row.grid(row=1, column=0, columnspan=3, sticky="ew", padx=16, pady=(4, 12))
        status_row.grid_columnconfigure(0, weight=1)

        left_status = ctk.CTkFrame(status_row, fg_color="transparent")
        left_status.grid(row=0, column=0, sticky="ew", padx=(0, 14))
        left_status.grid_columnconfigure(0, weight=1)

        self.progress = ctk.CTkProgressBar(
            left_status,
            height=6,
            corner_radius=3,
            fg_color=theme.BG_SUBTLE,
            progress_color=theme.ACCENT,
        )
        self.progress.set(0)
        self.progress.grid(row=0, column=0, sticky="ew", pady=(0, 4))

        self.lbl_status = ctk.CTkLabel(
            left_status,
            text="Mặc định giữ nguyên 100% theme và background gốc của từng file.",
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
            "height": 38,
            "corner_radius": theme.RADIUS,
            "state": "disabled",
        }

        self.btn_preview_dest = ctk.CTkButton(
            action_right,
            text="Xem trước slide",
            width=122,
            command=self._preview_destination_slides,
            **btn_secondary,
        )
        self.btn_preview_dest.pack(side="left", padx=(0, 8))

        self.btn_open_file = ctk.CTkButton(
            action_right,
            text="Mở file",
            width=76,
            command=self._open_last_file,
            **btn_secondary,
        )
        self.btn_open_file.pack(side="left", padx=(0, 8))

        self.btn_open_folder = ctk.CTkButton(
            action_right,
            text="Mở thư mục",
            width=94,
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
            height=38,
            width=154,
            corner_radius=theme.RADIUS,
            command=self._start_merge,
        )
        self.btn_merge.pack(side="left")

    def _pick_batch_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Chọn toàn bộ các file PowerPoint cần ghép",
            filetypes=[("PowerPoint files", "*.pptx *.ppt *.pptm"), ("All files", "*.*")],
        )
        if not paths:
            return
        self.file_paths = [Path(p).resolve() for p in paths]
        self.selected_index = 0 if self.file_paths else None
        if self.output_dir is None and self.file_paths:
            self._update_folder_label(self.file_paths[0].parent)
        self._refresh_list()
        self._trigger_first_slide_preview()

    def _add_more_files(self) -> None:
        paths = filedialog.askopenfilenames(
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
            self._update_folder_label(self.file_paths[0].parent)
        self._refresh_list()
        self._trigger_first_slide_preview()

    def _trigger_first_slide_preview(self) -> None:
        self._first_preview_gen += 1
        generation = self._first_preview_gen
        sources = list(self.file_paths)
        if not sources:
            self._first_slide_previews.clear()
            self._selected_background_source = None
            self.lbl_first_preview_status.configure(
                text="· Không chọn: giữ nguyên định dạng từng file",
                text_color=theme.TEXT_SECONDARY,
            )
            self._refresh_first_slide_cards()
            return

        self.lbl_first_preview_status.configure(
            text="· Đang tạo thumbnail trang đầu...",
            text_color=theme.TEXT_SECONDARY,
        )
        self._refresh_first_slide_cards()

        def _worker() -> None:
            try:
                def _on_progress(done: int, total: int, msg: str) -> None:
                    ratio = (done / total) if total else 0.0
                    self.after(0, lambda text=msg: self._on_first_preview_progress(generation, ratio, text))

                previews = render_first_slide_previews(
                    sources,
                    self._first_slide_cache_dir,
                    width=320,
                    progress_callback=_on_progress,
                )
                self.after(0, lambda: self._on_first_slide_previews_loaded(generation, previews))
            except Exception as exc:
                self.after(0, lambda err=str(exc): self._on_first_slide_previews_error(generation, err))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_first_preview_progress(self, generation: int, _ratio: float, message: str) -> None:
        if generation == self._first_preview_gen:
            self.lbl_first_preview_status.configure(text=f"· {message}")

    def _on_first_slide_previews_loaded(
        self, generation: int, previews: list[FirstSlidePreview]
    ) -> None:
        if generation != self._first_preview_gen:
            return
        self._first_slide_previews = {item.source_path.resolve(): item for item in previews}
        valid_sources = {path.resolve() for path in self.file_paths}
        if self._selected_background_source not in valid_sources:
            self._selected_background_source = None
        success_count = sum(item.thumbnail_path is not None for item in previews)
        if self._selected_background_source:
            selected_name = self._selected_background_source.name
            self.lbl_first_preview_status.configure(
                text=f"· Đang dùng nền từ: {selected_name} (bấm lại để bỏ)",
                text_color=theme.ACCENT,
            )
        else:
            self.lbl_first_preview_status.configure(
                text=f"· Preview: {success_count}/{len(previews)} file · Chưa chọn nền",
                text_color=theme.SUCCESS if success_count == len(previews) else theme.WARNING,
            )
        self._refresh_first_slide_cards()

    def _on_first_slide_previews_error(self, generation: int, error_msg: str) -> None:
        if generation != self._first_preview_gen:
            return
        self.lbl_first_preview_status.configure(
            text=f"· Không tạo được preview: {error_msg}",
            text_color=theme.WARNING,
        )
        self._refresh_first_slide_cards()

    def _refresh_first_slide_cards(self) -> None:
        if not self.file_paths:
            while self._first_slide_cards:
                self._first_slide_cards.pop()["frame"].destroy()
            if self._empty_preview_label is None or not self._empty_preview_label.winfo_exists():
                self._empty_preview_label = ctk.CTkLabel(
                    self.first_slide_scroll,
                    text="Chọn file PowerPoint để xem slide đầu tiên.",
                    font=(theme.FONT_UI, 12),
                    text_color=theme.TEXT_MUTED,
                )
                self._empty_preview_label.grid(row=0, column=0, padx=12, pady=24)
            return

        if self._empty_preview_label is not None and self._empty_preview_label.winfo_exists():
            self._empty_preview_label.destroy()
        self._empty_preview_label = None
        while len(self._first_slide_cards) > len(self.file_paths):
            self._first_slide_cards.pop()["frame"].destroy()
        while len(self._first_slide_cards) < len(self.file_paths):
            self._first_slide_cards.append(self._create_first_slide_card())

        for index, (source, card) in enumerate(zip(self.file_paths, self._first_slide_cards)):
            if card["grid_column"] != index:
                card["frame"].grid(row=0, column=index, padx=(4, 8), pady=4, sticky="n")
                card["grid_column"] = index
            if card["source"] != source:
                label = source.name
                if len(label) > 24:
                    label = label[:21] + "..."
                card["caption"].configure(text=label)
                card["source"] = source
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
            card["frame"].configure(
                border_width=2 if selected else 1,
                border_color=theme.ACCENT if selected else theme.BORDER,
            )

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

    def _toggle_background_selection(self, frame) -> None:
        card = next((item for item in self._first_slide_cards if item["frame"] is frame), None)
        if card is None or not isinstance(card.get("source"), Path):
            return
        source = card["source"].resolve()
        if self._selected_background_source == source:
            self._selected_background_source = None
            self.lbl_first_preview_status.configure(
                text="· Chưa chọn nền · Giữ nguyên định dạng từng file",
                text_color=theme.TEXT_SECONDARY,
            )
        else:
            info = self._first_slide_previews.get(source)
            if info is None or info.background_path is None or not info.background_path.is_file():
                self.lbl_first_preview_status.configure(
                    text="· Chưa trích xuất được nền của file này",
                    text_color=theme.WARNING,
                )
                return
            self._selected_background_source = source
            self.lbl_first_preview_status.configure(
                text=f"· Đang dùng nền từ: {source.name} (bấm lại để bỏ)",
                text_color=theme.ACCENT,
            )
        self._refresh_first_slide_cards()

    def _choose_output_dir(self) -> None:
        initial = str(self.output_dir or (self.file_paths[0].parent if self.file_paths else Path.home()))
        chosen = filedialog.askdirectory(title="Chọn thư mục lưu file PowerPoint", initialdir=initial)
        if chosen:
            self.output_dir = Path(chosen)
            self._update_folder_label(self.output_dir)

    def _update_folder_label(self, folder: Path) -> None:
        text = str(folder)
        if len(text) > 34:
            text = "..." + text[-31:]
        self.lbl_folder.configure(text=f"Lưu tại: {text}")

    def _refresh_list(self) -> None:
        count = len(self.file_paths)
        self.lbl_count.configure(text=f"{count} file đã chọn")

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
        num_lbl = ctk.CTkLabel(row, text="", font=(theme.FONT_UI, 12, "bold"), width=34)
        num_lbl.grid(row=0, column=0, padx=(10, 8), pady=8)
        name_lbl = ctk.CTkLabel(
            row,
            text="",
            font=(theme.FONT_UI, 13),
            text_color=theme.TEXT_PRIMARY,
            anchor="w",
        )
        name_lbl.grid(row=0, column=1, sticky="ew", pady=8)
        dir_lbl = ctk.CTkLabel(
            row,
            text="",
            font=(theme.FONT_UI, 11),
            text_color=theme.TEXT_MUTED,
            anchor="e",
        )
        dir_lbl.grid(row=0, column=2, padx=(10, 12), pady=8)
        row_data: dict[str, object] = {
            "frame": row,
            "number": num_lbl,
            "name": name_lbl,
            "directory": dir_lbl,
            "path": None,
            "selected": None,
            "grid_row": None,
        }
        for widget in (row, num_lbl, name_lbl, dir_lbl):
            widget.bind("<Button-1>", lambda _event, item=row_data: self._select_file_row(item))
        return row_data

    def _update_file_row(self, idx: int, path: Path, row_data: dict[str, object]) -> None:
        is_selected = idx == self.selected_index
        row = row_data["frame"]
        if row_data["grid_row"] != idx:
            row.grid(row=idx, column=0, sticky="ew", pady=(0, 6), padx=4)
            row_data["grid_row"] = idx
        if row_data["path"] != path:
            parent_str = str(path.parent)
            if len(parent_str) > 42:
                parent_str = "..." + parent_str[-39:]
            row_data["name"].configure(text=path.name)
            row_data["directory"].configure(text=parent_str)
            row_data["path"] = path
        if row_data.get("number_text") != f"{idx + 1:02d}":
            row_data["number"].configure(text=f"{idx + 1:02d}")
            row_data["number_text"] = f"{idx + 1:02d}"
        if row_data["selected"] != is_selected:
            row.configure(
                fg_color=theme.BG_SELECTED if is_selected else theme.BG_SURFACE,
                border_color=theme.ACCENT if is_selected else theme.BORDER_LIGHT,
            )
            row_data["number"].configure(text_color=theme.ACCENT if is_selected else theme.TEXT_MUTED)
            row_data["name"].configure(font=(theme.FONT_UI, 13, "bold" if is_selected else "normal"))
            row_data["selected"] = is_selected

    def _select_file_row(self, row_data: dict[str, object]) -> None:
        try:
            index = self._file_row_widgets.index(row_data)
        except ValueError:
            return
        self._select_row(index)

    def _select_row(self, index: int) -> None:
        if self._is_busy:
            return
        self.selected_index = index
        self._refresh_list()

    def _move_up(self) -> None:
        if self.selected_index is None or self.selected_index <= 0:
            return
        i = self.selected_index
        self.file_paths[i - 1], self.file_paths[i] = self.file_paths[i], self.file_paths[i - 1]
        self.selected_index = i - 1
        self._refresh_list()
        self._refresh_first_slide_cards()

    def _move_down(self) -> None:
        if self.selected_index is None or self.selected_index >= len(self.file_paths) - 1:
            return
        i = self.selected_index
        self.file_paths[i + 1], self.file_paths[i] = self.file_paths[i], self.file_paths[i + 1]
        self.selected_index = i + 1
        self._refresh_list()
        self._refresh_first_slide_cards()

    def _remove_selected(self) -> None:
        if self.selected_index is None or not self.file_paths:
            return
        removed_index = self.selected_index
        self._file_row_widgets.pop(removed_index)["frame"].destroy()
        del self.file_paths[removed_index]
        if not self.file_paths:
            self.selected_index = None
        elif self.selected_index >= len(self.file_paths):
            self.selected_index = len(self.file_paths) - 1
        self._refresh_list()
        self._trigger_first_slide_preview()

    def _clear_all(self) -> None:
        if not self.file_paths:
            return
        self.file_paths.clear()
        self.selected_index = None
        self._refresh_list()
        self._trigger_first_slide_preview()

    def _update_controls_state(self) -> None:
        has_files = len(self.file_paths) > 0
        has_sel = self.selected_index is not None and has_files
        disabled_all = self._is_busy
        has_output = self.last_output_path is not None and self.last_output_path.exists()

        self.btn_pick_batch.configure(state="disabled" if disabled_all else "normal")
        self.btn_add_more.configure(state="disabled" if disabled_all else "normal")
        self.btn_folder.configure(state="disabled" if disabled_all else "normal")
        self.btn_merge.configure(state="normal" if (has_files and not disabled_all) else "disabled")
        self.btn_clear.configure(state="normal" if (has_files and not disabled_all) else "disabled")

        can_up = has_sel and not disabled_all and (self.selected_index or 0) > 0
        can_down = has_sel and not disabled_all and (self.selected_index or 0) < len(self.file_paths) - 1
        self.btn_up.configure(state="normal" if can_up else "disabled")
        self.btn_down.configure(state="normal" if can_down else "disabled")
        self.btn_remove.configure(state="normal" if (has_sel and not disabled_all) else "disabled")

        dest_state = "normal" if (has_output and not disabled_all) else "disabled"
        self.btn_preview_dest.configure(state=dest_state)
        self.btn_open_file.configure(state=dest_state)
        self.btn_open_folder.configure(state=dest_state)

    def _start_merge(self) -> None:
        if not self.file_paths:
            messagebox.showwarning("Thiếu file", "Vui lòng chọn ít nhất 1 file PowerPoint.")
            return

        out_name = self.entry_output_name.get().strip()
        if not out_name:
            messagebox.showwarning("Thiếu tên file", "Vui lòng nhập tiêu đề / tên file đích.")
            return

        target_dir = self.output_dir or self.file_paths[0].parent
        out_path = target_dir / out_name
        if out_path.suffix.lower() != ".pptx":
            out_path = out_path.with_suffix(".pptx")

        if out_path.exists():
            overwrite = messagebox.askyesno(
                "File đã tồn tại",
                f"File '{out_path.name}' đã tồn tại trong thư mục đích.\nBạn có muốn ghi đè không?",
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
                messagebox.showwarning("Chưa có preview nền", "Hãy chờ preview nền được tạo xong rồi chọn lại.")
                return
            background_image_path = selected_preview.background_path
            selected_background_name = self._selected_background_source.name

        self._is_busy = True
        self.progress.set(0)
        progress_text = (
            f"Đang ghép và áp nền từ: {selected_background_name}..."
            if selected_background_name else "Đang khởi tạo PowerPoint..."
        )
        self.lbl_status.configure(text=progress_text, text_color=theme.TEXT_SECONDARY)
        self._update_controls_state()

        def _worker() -> None:
            try:
                def _on_progress(done: int, total: int, msg: str) -> None:
                    ratio = (done / total) if total else 0.0
                    self.after(0, lambda: self._on_progress_ui(ratio, msg))

                result = merge_presentations(
                    files_copy,
                    out_path,
                    progress_callback=_on_progress,
                    background_image_path=background_image_path,
                )
                self.after(0, lambda: self._on_merge_success(result))
            except Exception as exc:
                self.after(0, lambda err=str(exc): self._on_merge_error(err))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_progress_ui(self, ratio: float, msg: str) -> None:
        self.progress.set(ratio)
        self.lbl_status.configure(text=msg, text_color=theme.TEXT_SECONDARY)

    def _on_merge_success(self, result: Path) -> None:
        self._is_busy = False
        self.last_output_path = result
        self.progress.set(1.0)
        self.lbl_status.configure(
            text=f"Hoàn tất! Đã lưu: {result.name} (có thể bấm 'Xem trước slide' để kiểm tra)",
            text_color=theme.SUCCESS,
        )
        self._update_controls_state()

    def _on_merge_error(self, error_msg: str) -> None:
        self._is_busy = False
        self.progress.set(0)
        self.lbl_status.configure(text=f"Lỗi: {error_msg}", text_color=theme.DANGER)
        self._update_controls_state()
        messagebox.showerror("Không thể ghép PowerPoint", error_msg)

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
                    self.after(0, lambda: self._on_progress_ui(ratio, msg))

                pngs = render_presentation_previews(
                    target_pptx,
                    self._slide_preview_dir,
                    width=720,
                    progress_callback=_on_progress,
                )
                self.after(0, lambda: self._on_dest_preview_ready(target_pptx, pngs))
            except Exception as exc:
                self.after(0, lambda err=str(exc): self._on_dest_preview_error(err))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_dest_preview_ready(self, pptx_path: Path, pngs: list[Path]) -> None:
        self._is_busy = False
        self.progress.set(1.0)
        self.lbl_status.configure(
            text=f"Đã tạo preview {len(pngs)} slide của {pptx_path.name}.",
            text_color=theme.SUCCESS,
        )
        self._update_controls_state()
        if not pngs:
            messagebox.showinfo("Trống", "File PowerPoint đích không có slide nào.")
            return
        SlidePreviewDialog(self, pptx_path, pngs)

    def _on_dest_preview_error(self, error_msg: str) -> None:
        self._is_busy = False
        self.progress.set(0)
        self.lbl_status.configure(text=f"Lỗi tạo preview: {error_msg}", text_color=theme.DANGER)
        self._update_controls_state()
        messagebox.showerror("Không thể tạo preview", error_msg)

    def _open_last_file(self) -> None:
        if self.last_output_path and self.last_output_path.exists():
            os.startfile(str(self.last_output_path))

    def _open_last_folder(self) -> None:
        if self.last_output_path and self.last_output_path.parent.exists():
            os.startfile(str(self.last_output_path.parent))
