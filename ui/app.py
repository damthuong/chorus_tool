"""Main desktop application window combining PowerPoint Merger & Word Exporter tabs."""

from __future__ import annotations

import os
import threading
import webbrowser
from tkinter import messagebox

import customtkinter as ctk

from core.ppt_worker import shutdown_ppt_worker
from core.updater import (
    UpdateApplyResult,
    UpdateCheckResult,
    check_for_updates,
    load_app_config,
    update_to_latest,
)
from ui import theme
from ui.chord_tab import ChordWordTab
from ui.ppt_tab import PowerPointMergeTab


class ToolSlideApp(ctk.CTk):
    """Root application window with clean equal-edge layout and 2-tab switcher."""

    def __init__(self) -> None:
        super().__init__()
        ctk.set_appearance_mode("light")

        self._app_config = load_app_config()
        self._latest_update_result: UpdateCheckResult | None = None
        self._checking_update = False
        self._applying_update = False

        self.title(f"{self._app_config.app_name} v{self._app_config.app_version}")
        self.geometry("1160x760")
        self.minsize(980, 640)
        self.configure(fg_color=theme.BG_APP)
        self.protocol("WM_DELETE_WINDOW", self._close_app)

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._build_header()
        self._build_content_area()
        self._switch_tab("Ghép PowerPoint")

        if self._app_config.auto_check_update and not os.environ.get("PYTEST_CURRENT_TEST"):
            self.after(600, lambda: self._start_update_check(silent=True))

    def _build_header(self) -> None:
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=theme.EDGE_PAD, pady=(18, 12))
        header.grid_columnconfigure(0, weight=1)

        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.grid(row=0, column=0, sticky="w")

        title_row = ctk.CTkFrame(title_box, fg_color="transparent")
        title_row.pack(anchor="w")

        ctk.CTkLabel(
            title_row,
            text=self._app_config.app_name,
            font=(theme.FONT_UI, 19, "bold"),
            text_color=theme.TEXT_PRIMARY,
        ).pack(side="left")

        self.btn_version_badge = ctk.CTkButton(
            title_row,
            text=f"v{self._app_config.app_version}",
            height=24,
            width=70,
            font=(theme.FONT_UI, 11, "bold"),
            fg_color=theme.BG_SUBTLE,
            hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_SECONDARY,
            border_width=1,
            border_color=theme.BORDER,
            corner_radius=12,
            command=self._on_version_badge_click,
        )
        self.btn_version_badge.pack(side="left", padx=(10, 0))

        ctk.CTkLabel(
            title_box,
            text="Ghép PowerPoint giữ nguyên định dạng gốc · Xóa hợp âm & xuất Word theo trang",
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
        ).pack(anchor="w", pady=(2, 0))

        self.tab_switcher = ctk.CTkSegmentedButton(
            header,
            values=["Ghép PowerPoint", "Xóa Hợp Âm & Xuất Word"],
            font=(theme.FONT_UI, 13, "bold"),
            fg_color=theme.BORDER_LIGHT,
            selected_color=theme.BG_SURFACE,
            selected_hover_color=theme.BG_SURFACE,
            unselected_color=theme.BORDER_LIGHT,
            unselected_hover_color=theme.BG_HOVER,
            text_color=theme.TEXT_PRIMARY,
            border_width=3,
            height=36,
            corner_radius=theme.RADIUS,
            command=self._switch_tab,
        )
        self.tab_switcher.set("Ghép PowerPoint")
        self.tab_switcher.grid(row=0, column=1, sticky="e")

    def _build_content_area(self) -> None:
        self.container = ctk.CTkFrame(self, fg_color="transparent")
        self.container.grid(
            row=1,
            column=0,
            sticky="nsew",
            padx=theme.EDGE_PAD,
            pady=(0, theme.EDGE_PAD),
        )
        self.container.grid_columnconfigure(0, weight=1)
        self.container.grid_rowconfigure(0, weight=1)

        self.ppt_tab = PowerPointMergeTab(self.container)
        self.chord_tab = ChordWordTab(self.container)

    def _switch_tab(self, name: str) -> None:
        if name == "Ghép PowerPoint":
            self.chord_tab.grid_forget()
            self.ppt_tab.grid(row=0, column=0, sticky="nsew")
        else:
            self.ppt_tab.grid_forget()
            self.chord_tab.grid(row=0, column=0, sticky="nsew")

    def _safe_after(self, callback) -> None:
        try:
            if self.winfo_exists():
                self.after(0, callback)
        except Exception:
            pass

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
            result = check_for_updates()
            self._safe_after(lambda: self._on_update_check_done(result, silent=silent))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_update_check_done(self, result: UpdateCheckResult, *, silent: bool) -> None:
        if not self.winfo_exists():
            return
        self._checking_update = False
        self._latest_update_result = result

        if result.has_update and result.latest_version:
            self.btn_version_badge.configure(
                text=f"Có bản v{result.latest_version} · Cập nhật",
                fg_color=theme.WARNING_BG,
                hover_color="#FDE68A",
                text_color=theme.WARNING,
                border_color="#F59E0B",
            )
            self._prompt_and_apply_update(result)
        elif result.status == "up_to_date":
            self.btn_version_badge.configure(
                text=f"v{result.current_version} · Mới nhất",
                fg_color=theme.SUCCESS_BG,
                hover_color="#BBF7D0",
                text_color=theme.SUCCESS,
                border_color="#86EFAC",
            )
            if not silent:
                messagebox.showinfo("Kiểm tra cập nhật", result.message)
        else:
            self.btn_version_badge.configure(
                text=f"v{result.current_version}",
                fg_color=theme.BG_SUBTLE,
                hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_SECONDARY,
                border_color=theme.BORDER,
            )
            if not silent:
                messagebox.showwarning("Không thể kiểm tra cập nhật", result.message)

    def _prompt_and_apply_update(self, result: UpdateCheckResult) -> None:
        confirm = messagebox.askyesno(
            "Có bản cập nhật mới",
            f"{result.message}\n\nBạn có muốn tải bản mới nhất ngay bây giờ không?",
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
            apply_res = update_to_latest()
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
                text_color=theme.SUCCESS,
                border_color="#86EFAC",
            )
            messagebox.showinfo("Cập nhật thành công", apply_res.message)
            if apply_res.requires_exit:
                self._close_app()
        elif apply_res.method == "frozen_exe" and apply_res.open_url:
            self.btn_version_badge.configure(
                text=f"v{self._app_config.app_version} · Mở GitHub",
                fg_color=theme.WARNING_BG,
                text_color=theme.WARNING,
                border_color="#F59E0B",
            )
            if messagebox.askyesno("Mở trang tải bản mới", apply_res.message):
                webbrowser.open(apply_res.open_url)
        else:
            self.btn_version_badge.configure(
                text=f"v{self._app_config.app_version}",
                fg_color=theme.BG_SUBTLE,
                text_color=theme.TEXT_SECONDARY,
                border_color=theme.BORDER,
            )
            messagebox.showerror("Không thể cập nhật", apply_res.message)

    def _close_app(self) -> None:
        self.withdraw()
        self.update_idletasks()
        shutdown_ppt_worker()
        self.destroy()


def run_app() -> None:
    app = ToolSlideApp()
    app.mainloop()
