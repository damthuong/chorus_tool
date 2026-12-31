"""Reusable horizontal drag-and-drop reorder controller for song pill bars (Tab 1 & Tab 2)."""

from __future__ import annotations

import tkinter as tk
from typing import Callable

import customtkinter as ctk

from ui import theme

_DRAG_THRESHOLD_PX = 6


class HorizontalPillDragController:
    """Attach Tab-3-style floating-ghost horizontal drag-and-drop to song pill CTkButtons."""

    def __init__(
        self,
        scroll_frame: ctk.CTkScrollableFrame,
        *,
        get_pills: Callable[[], list[ctk.CTkButton]],
        on_click: Callable[[int], None],
        on_swap: Callable[[int, int], None],
        on_refresh_visuals: Callable[[], None],
    ) -> None:
        self._scroll = scroll_frame
        self._get_pills = get_pills
        self._on_click = on_click
        self._on_swap = on_swap
        self._on_refresh_visuals = on_refresh_visuals

        self._drag_index: int | None = None
        self._drag_target_index: int | None = None
        self._drag_start_x: int = 0
        self._drag_active: bool = False
        self._drag_ghost: tk.Toplevel | None = None
        self._drag_ghost_y: int = 0
        self._drag_ghost_w: int = 120
        self._drag_ghost_h: int = 32
        self._pill_bounds: list[tuple[int, int]] = []
        self._autoscroll_id: str | None = None
        self._autoscroll_dir: int = 0
        self._flash_indices: set[int] = set()
        self._flash_after_id: str | None = None

    @property
    def flash_indices(self) -> set[int]:
        return self._flash_indices

    def bind_pill(self, pill: ctk.CTkButton) -> None:
        """Bind press/drag/release once onto a pill CTkButton (its canvas and text label)."""
        targets = [pill]
        for attr in ("_canvas", "_text_label"):
            child = getattr(pill, attr, None)
            if child is not None:
                targets.append(child)
        for widget in targets:
            widget.bind("<ButtonPress-1>", lambda e, p=pill: self._on_press(p, e))
            widget.bind("<B1-Motion>", lambda e, p=pill: self._on_motion(p, e))
            widget.bind("<ButtonRelease-1>", lambda e, p=pill: self._on_release(p, e))

    def _pill_index(self, pill: ctk.CTkButton) -> int | None:
        try:
            return self._get_pills().index(pill)
        except ValueError:
            return None

    def _on_press(self, pill: ctk.CTkButton, event) -> None:
        idx = self._pill_index(pill)
        if idx is None:
            return
        self.cancel()
        self._drag_index = idx
        self._drag_target_index = None
        self._drag_start_x = int(getattr(event, "x_root", 0))
        self._drag_active = False

    def _capture_pill_bounds(self) -> None:
        bounds: list[tuple[int, int]] = []
        for p in self._get_pills():
            try:
                x0 = int(p.winfo_rootx())
                x1 = x0 + max(1, int(p.winfo_width()))
                bounds.append((x0, x1))
            except tk.TclError:
                bounds.append((0, 0))
        self._pill_bounds = bounds

    def _start_drag(self, pill: ctk.CTkButton, event) -> None:
        self._drag_active = True
        self._capture_pill_bounds()
        try:
            self._drag_ghost_y = int(pill.winfo_rooty()) - 2
            self._drag_ghost_w = max(84, int(pill.winfo_width()))
            self._drag_ghost_h = max(30, int(pill.winfo_height()))
            label_text = str(pill.cget("text") or "")
        except tk.TclError:
            return

        try:
            ghost = tk.Toplevel(self._scroll.winfo_toplevel())
            self._drag_ghost = ghost
            ghost.overrideredirect(True)
            ghost.attributes("-topmost", True)
            try:
                ghost.attributes("-alpha", 0.92)
            except Exception:
                pass
            ghost.configure(bg=theme.ACCENT)
            inner = tk.Frame(ghost, bg=theme.BG_SURFACE)
            inner.pack(fill="both", expand=True, padx=2, pady=2)
            tk.Label(
                inner,
                text=label_text,
                font=(theme.FONT_UI, 10, "bold"),
                bg=theme.BG_SURFACE,
                fg=theme.ACCENT,
                padx=8,
                pady=3,
            ).pack(fill="both", expand=True)
            self._move_ghost(int(getattr(event, "x_root", self._drag_start_x)))
        except Exception:
            self._destroy_ghost()

    def _move_ghost(self, x_root: int) -> None:
        if self._drag_ghost is None:
            return
        try:
            if self._drag_ghost.winfo_exists():
                gx = x_root - self._drag_ghost_w // 2
                self._drag_ghost.geometry(
                    f"{self._drag_ghost_w}x{self._drag_ghost_h}+{gx}+{self._drag_ghost_y}"
                )
        except tk.TclError:
            pass

    def _find_target_index(self, x_root: int) -> int | None:
        pills = self._get_pills()
        if not pills:
            return None
        if len(self._pill_bounds) != len(pills):
            self._capture_pill_bounds()
        for idx, (x0, x1) in enumerate(self._pill_bounds):
            if x0 <= x_root <= x1:
                return idx
        if self._pill_bounds:
            if x_root < self._pill_bounds[0][0]:
                return 0
            if x_root > self._pill_bounds[-1][1]:
                return len(self._pill_bounds) - 1
        return None

    def _apply_drag_highlights(self) -> None:
        pills = self._get_pills()
        for idx, pill in enumerate(pills):
            try:
                if idx == self._drag_index:
                    pill.configure(
                        fg_color=theme.BG_HOVER,
                        border_color=theme.BORDER,
                        text_color=theme.TEXT_MUTED,
                    )
                elif idx == self._drag_target_index:
                    pill.configure(
                        fg_color=theme.BG_SELECTED,
                        border_color=theme.ACCENT,
                        text_color=theme.ACCENT,
                    )
                else:
                    pill.configure(
                        fg_color=theme.BG_SUBTLE,
                        border_color=theme.BORDER,
                        text_color=theme.TEXT_PRIMARY,
                    )
            except tk.TclError:
                pass

    def _update_autoscroll(self, x_root: int) -> None:
        try:
            left = int(self._scroll.winfo_rootx())
            right = left + int(self._scroll.winfo_width())
        except tk.TclError:
            self._stop_autoscroll()
            return
        margin = 28
        if x_root < left + margin:
            self._start_autoscroll(-1)
        elif x_root > right - margin:
            self._start_autoscroll(1)
        else:
            self._stop_autoscroll()

    def _start_autoscroll(self, direction: int) -> None:
        self._autoscroll_dir = direction
        if self._autoscroll_id is None:
            self._tick_autoscroll()

    def _tick_autoscroll(self) -> None:
        self._autoscroll_id = None
        if not self._drag_active or self._autoscroll_dir == 0:
            return
        try:
            canvas = self._scroll._parent_canvas
            canvas.xview_scroll(self._autoscroll_dir, "units")
            self._capture_pill_bounds()
            self._autoscroll_id = self._scroll.after(45, self._tick_autoscroll)
        except Exception:
            self._autoscroll_dir = 0

    def _stop_autoscroll(self) -> None:
        self._autoscroll_dir = 0
        if self._autoscroll_id is not None:
            try:
                self._scroll.after_cancel(self._autoscroll_id)
            except Exception:
                pass
            self._autoscroll_id = None

    def _on_motion(self, pill: ctk.CTkButton, event) -> None:
        if self._drag_index is None or len(self._get_pills()) <= 1:
            return
        x_root = int(getattr(event, "x_root", self._drag_start_x))
        if not self._drag_active:
            if abs(x_root - self._drag_start_x) < _DRAG_THRESHOLD_PX:
                return
            self._start_drag(pill, event)

        self._move_ghost(x_root)
        self._update_autoscroll(x_root)
        new_target = self._find_target_index(x_root)
        if new_target != self._drag_target_index:
            self._drag_target_index = new_target
            self._apply_drag_highlights()

    def _on_release(self, pill: ctk.CTkButton, event) -> None:
        if self._drag_index is None:
            return
        src = self._drag_index
        was_drag = self._drag_active
        x_root = int(getattr(event, "x_root", self._drag_start_x))
        target = self._find_target_index(x_root) if was_drag else None
        self.cancel()

        if not was_drag:
            self._on_click(src)
            return

        if target is not None and target != src:
            self._on_swap(src, target)
            self._trigger_swap_flash({src, target})
        else:
            self._on_refresh_visuals()

    def _trigger_swap_flash(self, indices: set[int]) -> None:
        if self._flash_after_id is not None:
            try:
                self._scroll.after_cancel(self._flash_after_id)
            except Exception:
                pass
            self._flash_after_id = None
        self._flash_indices = set(indices)
        pills = self._get_pills()
        for idx in self._flash_indices:
            if 0 <= idx < len(pills):
                try:
                    pills[idx].configure(
                        fg_color=theme.SUCCESS_BG,
                        border_color=theme.SUCCESS,
                        text_color=theme.SUCCESS,
                    )
                except tk.TclError:
                    pass
        try:
            self._flash_after_id = self._scroll.after(280, self._clear_swap_flash)
        except Exception:
            self._flash_indices.clear()

    def _clear_swap_flash(self) -> None:
        self._flash_after_id = None
        self._flash_indices.clear()
        try:
            if not self._scroll.winfo_exists():
                return
        except tk.TclError:
            return
        self._on_refresh_visuals()

    def _destroy_ghost(self) -> None:
        if self._drag_ghost is not None:
            try:
                if self._drag_ghost.winfo_exists():
                    self._drag_ghost.destroy()
            except Exception:
                pass
            self._drag_ghost = None

    def cancel(self) -> None:
        self._stop_autoscroll()
        self._destroy_ghost()
        self._drag_index = None
        self._drag_target_index = None
        self._drag_active = False
        self._pill_bounds = []

    def destroy(self) -> None:
        self.cancel()
        if self._flash_after_id is not None:
            try:
                self._scroll.after_cancel(self._flash_after_id)
            except Exception:
                pass
            self._flash_after_id = None
        self._flash_indices.clear()
