"""Tab 1: Batch PowerPoint merger UI keeping 100% source theme and background."""

from __future__ import annotations

import os
import threading
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

from core.ppt_merger import merge_presentations
from ui import theme


class PowerPointMergeTab(ctk.CTkFrame):
    """Minimal, direct PowerPoint merger tab."""

    def __init__(self, master) -> None:
        super().__init__(master, fg_color="transparent")
        self.file_paths: list[Path] = []
        self.selected_index: int | None = None
        self.output_dir: Path | None = None
        self.last_output_path: Path | None = None
        self._is_merging = False

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._build_top_bar()
        self._build_file_list_panel()
        self._build_bottom_bar()
        self._refresh_list()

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
        left_info.grid(row=0, column=0, sticky="w", padx=16, pady=14)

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
        btn_group.grid(row=0, column=1, sticky="e", padx=16, pady=14)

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
        toolbar.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 8))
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
        self.scroll_list.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 16))
        self.scroll_list.grid_columnconfigure(0, weight=1)

    def _build_bottom_bar(self) -> None:
        bottom = ctk.CTkFrame(
            self,
            fg_color=theme.BG_SURFACE,
            border_width=1,
            border_color=theme.BORDER_LIGHT,
            corner_radius=theme.RADIUS,
        )
        bottom.grid(row=2, column=0, sticky="ew")
        bottom.grid_columnconfigure(1, weight=1)

        # Row 0: Output filename & save folder
        ctk.CTkLabel(
            bottom,
            text="Tên file sau khi ghép:",
            font=(theme.FONT_UI, 13, "bold"),
            text_color=theme.TEXT_PRIMARY,
        ).grid(row=0, column=0, sticky="w", padx=(16, 10), pady=(14, 8))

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
        self.entry_output_name.grid(row=0, column=1, sticky="ew", padx=(0, 10), pady=(14, 8))

        folder_box = ctk.CTkFrame(bottom, fg_color="transparent")
        folder_box.grid(row=0, column=2, sticky="e", padx=(0, 16), pady=(14, 8))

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

        # Row 1: Progress, status & main action button
        status_row = ctk.CTkFrame(bottom, fg_color="transparent")
        status_row.grid(row=1, column=0, columnspan=3, sticky="ew", padx=16, pady=(4, 14))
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

        self.btn_open_file = ctk.CTkButton(
            action_right,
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
            command=self._open_last_file,
        )
        self.btn_open_file.pack(side="left", padx=(0, 8))

        self.btn_open_folder = ctk.CTkButton(
            action_right,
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
        self.file_paths = [Path(p) for p in paths]
        self.selected_index = 0 if self.file_paths else None
        if self.output_dir is None and self.file_paths:
            self._update_folder_label(self.file_paths[0].parent)
        self._refresh_list()

    def _add_more_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Thêm file PowerPoint vào danh sách",
            filetypes=[("PowerPoint files", "*.pptx *.ppt *.pptm"), ("All files", "*.*")],
        )
        if not paths:
            return
        for p in paths:
            self.file_paths.append(Path(p))
        if self.selected_index is None and self.file_paths:
            self.selected_index = 0
        if self.output_dir is None and self.file_paths:
            self._update_folder_label(self.file_paths[0].parent)
        self._refresh_list()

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
        for child in self.scroll_list.winfo_children():
            child.destroy()

        count = len(self.file_paths)
        self.lbl_count.configure(text=f"{count} file đã chọn")

        if count == 0:
            ctk.CTkLabel(
                self.scroll_list,
                text="Chưa có file nào. Nhấn 'Chọn các file PowerPoint' để chọn hàng loạt các file muốn ghép.",
                font=(theme.FONT_UI, 13),
                text_color=theme.TEXT_MUTED,
            ).grid(row=0, column=0, pady=48, padx=16)
        else:
            for idx, path in enumerate(self.file_paths):
                is_selected = idx == self.selected_index
                row_bg = theme.BG_SELECTED if is_selected else theme.BG_SURFACE
                row_border = theme.ACCENT if is_selected else theme.BORDER_LIGHT

                row = ctk.CTkFrame(
                    self.scroll_list,
                    fg_color=row_bg,
                    border_width=1,
                    border_color=row_border,
                    corner_radius=6,
                )
                row.grid(row=idx, column=0, sticky="ew", pady=(0, 6), padx=4)
                row.grid_columnconfigure(1, weight=1)

                num_lbl = ctk.CTkLabel(
                    row,
                    text=f"{idx + 1:02d}",
                    font=(theme.FONT_UI, 12, "bold"),
                    text_color=theme.ACCENT if is_selected else theme.TEXT_MUTED,
                    width=34,
                )
                num_lbl.grid(row=0, column=0, padx=(10, 8), pady=10)

                name_lbl = ctk.CTkLabel(
                    row,
                    text=path.name,
                    font=(theme.FONT_UI, 13, "bold" if is_selected else "normal"),
                    text_color=theme.TEXT_PRIMARY,
                    anchor="w",
                )
                name_lbl.grid(row=0, column=1, sticky="ew", pady=10)

                parent_str = str(path.parent)
                if len(parent_str) > 42:
                    parent_str = "..." + parent_str[-39:]
                dir_lbl = ctk.CTkLabel(
                    row,
                    text=parent_str,
                    font=(theme.FONT_UI, 11),
                    text_color=theme.TEXT_MUTED,
                    anchor="e",
                )
                dir_lbl.grid(row=0, column=2, padx=(10, 12), pady=10)

                for widget in (row, num_lbl, name_lbl, dir_lbl):
                    widget.bind("<Button-1>", lambda _e, i=idx: self._select_row(i))

        self._update_controls_state()

    def _select_row(self, index: int) -> None:
        if self._is_merging:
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

    def _move_down(self) -> None:
        if self.selected_index is None or self.selected_index >= len(self.file_paths) - 1:
            return
        i = self.selected_index
        self.file_paths[i + 1], self.file_paths[i] = self.file_paths[i], self.file_paths[i + 1]
        self.selected_index = i + 1
        self._refresh_list()

    def _remove_selected(self) -> None:
        if self.selected_index is None or not self.file_paths:
            return
        del self.file_paths[self.selected_index]
        if not self.file_paths:
            self.selected_index = None
        elif self.selected_index >= len(self.file_paths):
            self.selected_index = len(self.file_paths) - 1
        self._refresh_list()

    def _clear_all(self) -> None:
        if not self.file_paths:
            return
        self.file_paths.clear()
        self.selected_index = None
        self._refresh_list()

    def _update_controls_state(self) -> None:
        has_files = len(self.file_paths) > 0
        has_sel = self.selected_index is not None and has_files
        disabled_all = self._is_merging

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

        self._is_merging = True
        self.progress.set(0)
        self.btn_open_file.configure(state="disabled")
        self.btn_open_folder.configure(state="disabled")
        self.lbl_status.configure(text="Đang khởi tạo PowerPoint...", text_color=theme.TEXT_SECONDARY)
        self._update_controls_state()

        files_copy = list(self.file_paths)

        def _worker() -> None:
            try:
                def _on_progress(done: int, total: int, msg: str) -> None:
                    ratio = (done / total) if total else 0.0
                    self.after(0, lambda: self._on_progress_ui(ratio, msg))

                result = merge_presentations(files_copy, out_path, progress_callback=_on_progress)
                self.after(0, lambda: self._on_merge_success(result))
            except Exception as exc:
                self.after(0, lambda err=str(exc): self._on_merge_error(err))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_progress_ui(self, ratio: float, msg: str) -> None:
        self.progress.set(ratio)
        self.lbl_status.configure(text=msg, text_color=theme.TEXT_SECONDARY)

    def _on_merge_success(self, result: Path) -> None:
        self._is_merging = False
        self.last_output_path = result
        self.progress.set(1.0)
        self.lbl_status.configure(
            text=f"Hoàn tất! Đã lưu: {result.name}",
            text_color=theme.SUCCESS,
        )
        self.btn_open_file.configure(state="normal")
        self.btn_open_folder.configure(state="normal")
        self._update_controls_state()

    def _on_merge_error(self, error_msg: str) -> None:
        self._is_merging = False
        self.progress.set(0)
        self.lbl_status.configure(text=f"Lỗi: {error_msg}", text_color=theme.DANGER)
        self._update_controls_state()
        messagebox.showerror("Không thể ghép PowerPoint", error_msg)

    def _open_last_file(self) -> None:
        if self.last_output_path and self.last_output_path.exists():
            os.startfile(str(self.last_output_path))

    def _open_last_folder(self) -> None:
        if self.last_output_path and self.last_output_path.parent.exists():
            os.startfile(str(self.last_output_path.parent))
