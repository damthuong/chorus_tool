"""Main desktop application window combining PowerPoint Merger & Word Exporter tabs."""

from __future__ import annotations

import customtkinter as ctk

from core.ppt_worker import shutdown_ppt_worker
from ui import theme
from ui.chord_tab import ChordWordTab
from ui.ppt_tab import PowerPointMergeTab


class ToolSlideApp(ctk.CTk):
    """Root application window with clean equal-edge layout and 2-tab switcher."""

    def __init__(self) -> None:
        super().__init__()
        ctk.set_appearance_mode("light")

        self.title("Tool Slide & Lời Nhạc")
        self.geometry("1160x760")
        self.minsize(980, 640)
        self.configure(fg_color=theme.BG_APP)
        self.protocol("WM_DELETE_WINDOW", self._close_app)

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._build_header()
        self._build_content_area()
        self._switch_tab("Ghép PowerPoint")

    def _build_header(self) -> None:
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=theme.EDGE_PAD, pady=(18, 12))
        header.grid_columnconfigure(0, weight=1)

        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.grid(row=0, column=0, sticky="w")

        ctk.CTkLabel(
            title_box,
            text="Tool Slide & Lời Nhạc",
            font=(theme.FONT_UI, 19, "bold"),
            text_color=theme.TEXT_PRIMARY,
        ).pack(anchor="w")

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

    def _close_app(self) -> None:
        self.withdraw()
        self.update_idletasks()
        shutdown_ppt_worker()
        self.destroy()


def run_app() -> None:
    app = ToolSlideApp()
    app.mainloop()
