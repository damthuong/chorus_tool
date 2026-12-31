"""Reusable song title autocomplete dropdown and apply-mode confirmation dialog."""

from __future__ import annotations

import tkinter as tk
from contextlib import contextmanager
from typing import Callable, Iterator, Literal

import customtkinter as ctk

from core.song_search import SearchSnapshot, SongSearchIndex, SongSearchItem
from ui import theme

_IGNORED_KEYSYMS = frozenset(
    {
        "Up",
        "Down",
        "Left",
        "Right",
        "Return",
        "KP_Enter",
        "Escape",
        "Tab",
        "ISO_Left_Tab",
        "Shift_L",
        "Shift_R",
        "Control_L",
        "Control_R",
        "Alt_L",
        "Alt_R",
        "Caps_Lock",
        "Home",
        "End",
        "Prior",
        "Next",
    }
)

_SOURCE_BADGE_LABELS: dict[str, str] = {
    "local": "Local",
    "online": "Online",
    "both": "Cả 2",
}


def _unbind_single(widget: tk.Misc, sequence: str, funcid: str) -> None:
    """Remove only ``funcid`` from ``widget``'s ``sequence`` bindings without wiping sibling handlers."""
    try:
        current = widget.bind(sequence) or ""
    except tk.TclError:
        return
    if not current or funcid not in current:
        return
    kept = [line for line in current.splitlines() if funcid not in line]
    try:
        widget.bind(sequence, "\n".join(kept))
    except tk.TclError:
        pass
    try:
        widget.deletecommand(funcid)
    except tk.TclError:
        pass


def _truncate_label(text: str, max_chars: int = 48) -> str:
    cleaned = str(text or "").strip()
    if len(cleaned) <= max_chars:
        return cleaned
    return cleaned[: max_chars - 1].rstrip() + "…"


class SongApplyModeDialog(ctk.CTkToplevel):
    """Modal dialog asking whether to replace the active song or append a new song."""

    def __init__(self, master, song_title: str) -> None:
        super().__init__(master)
        self.result: Literal["replace", "append", "cancel"] = "cancel"

        self.title("Bài hiện tại đang có nội dung")
        self.resizable(False, False)
        self.configure(fg_color=theme.BG_APP)
        if master is not None:
            try:
                self.transient(master.winfo_toplevel())
            except Exception:
                pass
        theme.center_toplevel_on_parent(self, master, 470, 200)
        self.grab_set()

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

        ctk.CTkLabel(
            card,
            text="Bài hiện tại đang có nội dung",
            font=(theme.FONT_UI, 14, "bold"),
            text_color=theme.TEXT_PRIMARY,
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 6))

        ctk.CTkLabel(
            card,
            text=(
                f"Bạn muốn thay thế bài đang mở bằng \"{song_title}\" "
                f"hay thêm thành một bài mới?"
            ),
            font=(theme.FONT_UI, 12),
            text_color=theme.TEXT_SECONDARY,
            anchor="nw",
            justify="left",
            wraplength=404,
        ).grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 12))

        btn_row = ctk.CTkFrame(card, fg_color="transparent")
        btn_row.grid(row=2, column=0, sticky="e", padx=16, pady=(0, 14))

        subtle_cfg = {
            "font": (theme.FONT_UI, 12),
            "fg_color": theme.BG_SUBTLE,
            "hover_color": theme.BG_HOVER,
            "text_color": theme.TEXT_PRIMARY,
            "border_width": 1,
            "border_color": theme.BORDER,
            "height": 34,
            "corner_radius": 6,
        }

        self.btn_cancel = ctk.CTkButton(
            btn_row,
            text="Hủy",
            width=74,
            command=lambda: self._choose("cancel"),
            **subtle_cfg,
        )
        self.btn_cancel.pack(side="left", padx=(0, 8))

        self.btn_append = ctk.CTkButton(
            btn_row,
            text="Thêm bài mới",
            width=116,
            command=lambda: self._choose("append"),
            **subtle_cfg,
        )
        self.btn_append.pack(side="left", padx=(0, 8))

        self.btn_replace = ctk.CTkButton(
            btn_row,
            text="Thay thế bài hiện tại",
            width=154,
            height=34,
            font=(theme.FONT_UI, 12, "bold"),
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ACCENT_TEXT,
            corner_radius=6,
            command=lambda: self._choose("replace"),
        )
        self.btn_replace.pack(side="left")

        self.protocol("WM_DELETE_WINDOW", lambda: self._choose("cancel"))
        self.bind("<Escape>", lambda _e: self._choose("cancel"))
        self.focus_set()

    def _choose(self, value: Literal["replace", "append", "cancel"]) -> None:
        self.result = value
        try:
            self.grab_release()
        except Exception:
            pass
        self.destroy()


class SongAutocompleteController:
    """Attach a lightweight, non-focus-stealing song suggestion popup to a CTkEntry."""

    def __init__(
        self,
        entry: ctk.CTkEntry,
        *,
        kind: str,
        search_index: SongSearchIndex | None,
        on_select: Callable[[SongSearchItem], None],
        schedule_ui: Callable[[Callable[[], None]], None],
        debounce_ms: int = 150,
        max_results: int = 8,
    ) -> None:
        self._entry = entry
        self._tk_entry: tk.Entry = entry._entry
        self._kind = kind
        self._search_index = search_index
        self._on_select = on_select
        self._schedule_ui = schedule_ui
        self._debounce_ms = max(0, int(debounce_ms))
        self._max_results = max(1, int(max_results))

        self._suppressed_depth: int = 0
        self._destroyed: bool = False
        self._debounce_after_id: str | None = None
        self._focus_out_after_id: str | None = None
        self._last_query: str = ""

        self._popup: tk.Toplevel | None = None
        self._popup_anchor_pos: tuple[int, int] | None = None
        self._visible_items: list[SongSearchItem] = []
        self._row_frames: list[tuple[tk.Frame, tk.Label, tk.Label]] = []
        self._selected_idx: int | None = None
        self._hovered_idx: int | None = None

        self._toplevel: tk.Misc | None = None
        self._toplevel_cfg_bind_id: str | None = None
        self._toplevel_click_bind_id: str | None = None

        self._install_bindings()

    def _install_bindings(self) -> None:
        self._tk_entry.bind("<KeyRelease>", self._on_key_release, add="+")
        self._tk_entry.bind("<Down>", self._on_arrow_down, add="+")
        self._tk_entry.bind("<Up>", self._on_arrow_up, add="+")
        self._tk_entry.bind("<Return>", self._on_return, add="+")
        self._tk_entry.bind("<KP_Enter>", self._on_return, add="+")
        self._tk_entry.bind("<Escape>", self._on_escape, add="+")
        self._tk_entry.bind("<FocusOut>", self._on_focus_out, add="+")

        try:
            top = self._entry.winfo_toplevel()
            self._toplevel = top
            self._toplevel_cfg_bind_id = top.bind("<Configure>", self._on_toplevel_configure, add="+")
            self._toplevel_click_bind_id = top.bind("<Button-1>", self._on_toplevel_click, add="+")
        except Exception:
            self._toplevel = None

    def set_search_index(self, search_index: SongSearchIndex | None) -> None:
        self._search_index = search_index
        self.dismiss()

    @contextmanager
    def suppress(self) -> Iterator[None]:
        self._suppressed_depth += 1
        self._cancel_debounce()
        try:
            yield
        finally:
            self._suppressed_depth = max(0, self._suppressed_depth - 1)

    def is_open(self) -> bool:
        if self._popup is None:
            return False
        try:
            return bool(self._popup.winfo_exists() and self._popup.winfo_ismapped())
        except tk.TclError:
            return False

    def get_visible_items(self) -> list[SongSearchItem]:
        return list(self._visible_items)

    def apply_theme_colors(self) -> None:
        self.dismiss()

    def dismiss(self) -> None:
        self._cancel_debounce()
        self._cancel_focus_out()
        self._visible_items = []
        self._row_frames = []
        self._selected_idx = None
        self._hovered_idx = None
        self._popup_anchor_pos = None
        if self._popup is not None:
            try:
                if self._popup.winfo_exists():
                    self._popup.destroy()
            except Exception:
                pass
            self._popup = None

    def destroy(self) -> None:
        self._destroyed = True
        self.dismiss()
        if self._toplevel is not None:
            try:
                if self._toplevel.winfo_exists():
                    if self._toplevel_cfg_bind_id:
                        _unbind_single(self._toplevel, "<Configure>", self._toplevel_cfg_bind_id)
                    if self._toplevel_click_bind_id:
                        _unbind_single(self._toplevel, "<Button-1>", self._toplevel_click_bind_id)
            except Exception:
                pass
            self._toplevel = None

    def _cancel_debounce(self) -> None:
        if self._debounce_after_id is not None:
            try:
                self._entry.after_cancel(self._debounce_after_id)
            except Exception:
                pass
            self._debounce_after_id = None

    def _cancel_focus_out(self) -> None:
        if self._focus_out_after_id is not None:
            try:
                self._entry.after_cancel(self._focus_out_after_id)
            except Exception:
                pass
            self._focus_out_after_id = None

    def _on_key_release(self, event) -> None:
        if self._destroyed or self._suppressed_depth > 0 or self._search_index is None:
            return
        keysym = getattr(event, "keysym", "") or ""
        if keysym in _IGNORED_KEYSYMS:
            return
        query = self._entry.get().strip()
        if not query:
            self._last_query = ""
            self.dismiss()
            return
        self._last_query = query
        self._cancel_debounce()
        if self._debounce_ms == 0:
            self._run_search()
        else:
            try:
                self._debounce_after_id = self._entry.after(self._debounce_ms, self._run_search)
            except Exception:
                pass

    def _on_online_updated_bg(self) -> None:
        if self._destroyed:
            return
        self._schedule_ui(self._refresh_after_online_sync)

    def _refresh_after_online_sync(self) -> None:
        if self._destroyed or self._suppressed_depth > 0 or not self._last_query:
            return
        try:
            if not self._entry.winfo_exists():
                return
        except tk.TclError:
            return
        current = self._entry.get().strip()
        if not current or current != self._last_query:
            return
        # Only re-render if popup is open or entry still has focus
        try:
            focused = self._entry.focus_get()
        except Exception:
            focused = None
        if self.is_open() or focused == self._tk_entry:
            self._run_search()

    def _run_search(self) -> None:
        self._debounce_after_id = None
        if self._destroyed or self._suppressed_depth > 0 or self._search_index is None:
            return
        try:
            if not self._entry.winfo_exists():
                return
        except tk.TclError:
            return

        query = self._entry.get().strip()
        if not query:
            self.dismiss()
            return

        snapshot = self._search_index.search(
            self._kind,
            query,
            limit=self._max_results,
            on_online_updated=self._on_online_updated_bg,
        )
        self._render_snapshot(snapshot)

    def _badge_colors(self, source: str) -> tuple[str, str]:
        if source == "both":
            return (theme.SUCCESS_BG, theme.SUCCESS)
        if source == "online":
            fg = theme.ACCENT if theme.APPEARANCE_MODE == "light" else theme.TEXT_PRIMARY
            return (theme.BG_SELECTED, fg)
        return (theme.BG_SUBTLE, theme.TEXT_SECONDARY)

    def _render_snapshot(self, snapshot: SearchSnapshot) -> None:
        footer_text = ""
        if snapshot.online_loading:
            footer_text = "Đang đồng bộ Kho Online..."
        elif snapshot.online_error:
            footer_text = "Chỉ hiển thị Local (không kết nối được Online)"

        if not snapshot.items and not footer_text:
            self.dismiss()
            return

        # Destroy previous popup content and rebuild cleanly
        if self._popup is not None:
            try:
                if self._popup.winfo_exists():
                    self._popup.destroy()
            except Exception:
                pass
            self._popup = None

        self._visible_items = list(snapshot.items)
        self._row_frames = []
        self._selected_idx = None
        self._hovered_idx = None

        try:
            x = self._entry.winfo_rootx()
            y = self._entry.winfo_rooty() + self._entry.winfo_height() + 2
            width = max(int(self._entry.winfo_width()), 320)
        except tk.TclError:
            return

        popup = tk.Toplevel(self._entry.winfo_toplevel())
        popup.overrideredirect(True)
        try:
            popup.transient(self._entry.winfo_toplevel())
        except Exception:
            pass
        popup.configure(bg=theme.BORDER)
        self._popup = popup
        self._popup_anchor_pos = (x, y)

        inner = tk.Frame(popup, bg=theme.BG_SURFACE)
        inner.pack(fill="both", expand=True, padx=1, pady=1)

        font_item = (theme.FONT_UI, 10)
        font_badge = (theme.FONT_UI, 8, "bold")
        font_footer = (theme.FONT_UI, 8)

        for idx, item in enumerate(self._visible_items):
            row = tk.Frame(inner, bg=theme.BG_SURFACE, cursor="hand2")
            row.pack(fill="x", padx=2, pady=(2 if idx == 0 else 1, 1))

            lbl_name = tk.Label(
                row,
                text=_truncate_label(item.display_name),
                font=font_item,
                bg=theme.BG_SURFACE,
                fg=theme.TEXT_PRIMARY,
                anchor="w",
                padx=8,
                pady=4,
            )
            lbl_name.pack(side="left", fill="x", expand=True)

            badge_bg, badge_fg = self._badge_colors(item.source)
            lbl_badge = tk.Label(
                row,
                text=_SOURCE_BADGE_LABELS.get(item.source, item.source),
                font=font_badge,
                bg=badge_bg,
                fg=badge_fg,
                padx=6,
                pady=2,
            )
            lbl_badge.pack(side="right", padx=(6, 8), pady=3)

            self._row_frames.append((row, lbl_name, lbl_badge))

            for widget in (row, lbl_name, lbl_badge):
                widget.bind("<Enter>", lambda _e, i=idx: self._set_hovered(i))
                widget.bind("<Leave>", lambda _e, i=idx: self._clear_hovered(i))
                widget.bind("<ButtonPress-1>", lambda _e, it=item: self._pick_item(it))

        if footer_text:
            lbl_footer = tk.Label(
                inner,
                text=footer_text,
                font=font_footer,
                bg=theme.BG_SUBTLE,
                fg=theme.TEXT_MUTED,
                anchor="w",
                padx=10,
                pady=4,
            )
            lbl_footer.pack(fill="x", side="bottom")

        popup.update_idletasks()
        req_h = popup.winfo_reqheight()
        popup.geometry(f"{width}x{req_h}+{x}+{y}")
        popup.deiconify()
        popup.lift()

    def _update_row_highlights(self) -> None:
        for idx, (row, lbl_name, _lbl_badge) in enumerate(self._row_frames):
            if idx == self._selected_idx:
                bg = theme.BG_ROW_SELECTED
            elif idx == self._hovered_idx:
                bg = theme.BG_HOVER
            else:
                bg = theme.BG_SURFACE
            try:
                row.configure(bg=bg)
                lbl_name.configure(bg=bg)
            except tk.TclError:
                pass

    def _set_hovered(self, idx: int) -> None:
        self._hovered_idx = idx
        self._update_row_highlights()

    def _clear_hovered(self, idx: int) -> None:
        if self._hovered_idx == idx:
            self._hovered_idx = None
            self._update_row_highlights()

    def _on_arrow_down(self, _event=None):
        if not self.is_open() or not self._visible_items:
            return None
        if self._selected_idx is None:
            self._selected_idx = 0
        else:
            self._selected_idx = (self._selected_idx + 1) % len(self._visible_items)
        self._update_row_highlights()
        return "break"

    def _on_arrow_up(self, _event=None):
        if not self.is_open() or not self._visible_items:
            return None
        if self._selected_idx is None:
            self._selected_idx = len(self._visible_items) - 1
        else:
            self._selected_idx = (self._selected_idx - 1) % len(self._visible_items)
        self._update_row_highlights()
        return "break"

    def _on_return(self, _event=None):
        if not self.is_open() or self._selected_idx is None:
            return None
        if 0 <= self._selected_idx < len(self._visible_items):
            item = self._visible_items[self._selected_idx]
            self._pick_item(item)
            return "break"
        return None

    def _on_escape(self, _event=None):
        if self.is_open():
            self.dismiss()
            return "break"
        return None

    def _pick_item(self, item: SongSearchItem) -> None:
        self.dismiss()
        self._last_query = ""
        self._on_select(item)

    def _on_focus_out(self, _event=None) -> None:
        if not self.is_open():
            return
        self._cancel_focus_out()
        try:
            self._focus_out_after_id = self._entry.after(120, self._check_focus_and_dismiss)
        except Exception:
            pass

    def _check_focus_and_dismiss(self) -> None:
        self._focus_out_after_id = None
        if not self.is_open():
            return
        try:
            focused = self._entry.focus_get()
        except Exception:
            focused = None
        if focused == self._tk_entry:
            return
        if self._popup is not None and focused is not None:
            try:
                if focused.winfo_toplevel() == self._popup:
                    return
            except Exception:
                pass
        self.dismiss()

    def _on_toplevel_configure(self, _event=None) -> None:
        if not self.is_open() or self._popup_anchor_pos is None:
            return
        try:
            x = self._entry.winfo_rootx()
            y = self._entry.winfo_rooty() + self._entry.winfo_height() + 2
        except tk.TclError:
            self.dismiss()
            return
        if (x, y) != self._popup_anchor_pos:
            self.dismiss()

    def _on_toplevel_click(self, event) -> None:
        if not self.is_open():
            return
        widget = getattr(event, "widget", None)
        if widget is None:
            return
        if widget == self._tk_entry or widget == self._entry:
            return
        if self._popup is not None:
            try:
                if widget.winfo_toplevel() == self._popup:
                    return
            except Exception:
                pass
        self.dismiss()
