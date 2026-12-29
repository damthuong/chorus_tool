"""Snapshot overlay for tear-free theme switching and tab transitions on Windows.

Captures the current client area via Win32 ``PrintWindow`` (never locking OS
redraw on the main window), displays the snapshot in a borderless ``Toplevel``
directly above ``root``, runs the UI update underneath, then releases the
overlay immediately or with a short alpha fade.
"""

from __future__ import annotations

import ctypes
from ctypes import wintypes
import sys
import time
import tkinter as tk
from typing import Callable

from PIL import Image, ImageTk

_PW_RENDERFULLCONTENT = 2
_BI_RGB = 0
_DIB_RGB_COLORS = 0


class _BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [
        ("biSize", wintypes.DWORD),
        ("biWidth", wintypes.LONG),
        ("biHeight", wintypes.LONG),
        ("biPlanes", wintypes.WORD),
        ("biBitCount", wintypes.WORD),
        ("biCompression", wintypes.DWORD),
        ("biSizeImage", wintypes.DWORD),
        ("biXPelsPerMeter", wintypes.LONG),
        ("biYPelsPerMeter", wintypes.LONG),
        ("biClrUsed", wintypes.DWORD),
        ("biClrImportant", wintypes.DWORD),
    ]


_WIN32_FUNCS_CONFIGURED = False


def _configure_win32_gdi() -> None:
    global _WIN32_FUNCS_CONFIGURED
    if _WIN32_FUNCS_CONFIGURED or sys.platform != "win32":
        return
    user32 = ctypes.windll.user32
    gdi32 = ctypes.windll.gdi32

    user32.GetClientRect.argtypes = [ctypes.c_void_p, ctypes.POINTER(wintypes.RECT)]
    user32.GetClientRect.restype = wintypes.BOOL
    user32.GetDC.argtypes = [ctypes.c_void_p]
    user32.GetDC.restype = ctypes.c_void_p
    user32.ReleaseDC.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
    user32.ReleaseDC.restype = ctypes.c_int
    user32.PrintWindow.argtypes = [ctypes.c_void_p, ctypes.c_void_p, wintypes.UINT]
    user32.PrintWindow.restype = wintypes.BOOL

    gdi32.CreateCompatibleDC.argtypes = [ctypes.c_void_p]
    gdi32.CreateCompatibleDC.restype = ctypes.c_void_p
    gdi32.CreateCompatibleBitmap.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_int]
    gdi32.CreateCompatibleBitmap.restype = ctypes.c_void_p
    gdi32.SelectObject.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
    gdi32.SelectObject.restype = ctypes.c_void_p
    gdi32.DeleteObject.argtypes = [ctypes.c_void_p]
    gdi32.DeleteObject.restype = wintypes.BOOL
    gdi32.DeleteDC.argtypes = [ctypes.c_void_p]
    gdi32.DeleteDC.restype = wintypes.BOOL
    gdi32.GetDIBits.argtypes = [
        ctypes.c_void_p,
        ctypes.c_void_p,
        wintypes.UINT,
        wintypes.UINT,
        ctypes.c_void_p,
        ctypes.c_void_p,
        wintypes.UINT,
    ]
    gdi32.GetDIBits.restype = ctypes.c_int
    _WIN32_FUNCS_CONFIGURED = True


def capture_window_image(root) -> Image.Image | None:
    """Capture the visible client area of ``root`` via Win32 ``PrintWindow``.

    Returns ``None`` on non-Windows platforms, when ``root`` is not mapped or
    minimized/withdrawn, or if GDI capture fails.
    """
    if sys.platform != "win32":
        return None
    try:
        if not root.winfo_exists() or not root.winfo_ismapped():
            return None
        if root.state() in ("iconic", "withdrawn"):
            return None
        hwnd = int(root.winfo_id())
    except Exception:
        return None
    if not hwnd:
        return None

    _configure_win32_gdi()
    user32 = ctypes.windll.user32
    gdi32 = ctypes.windll.gdi32

    rect = wintypes.RECT()
    if not user32.GetClientRect(hwnd, ctypes.byref(rect)):
        return None
    w = int(rect.right - rect.left)
    h = int(rect.bottom - rect.top)
    if w < 2 or h < 2:
        return None

    hdc_src = user32.GetDC(hwnd)
    if not hdc_src:
        return None
    hdc_mem = None
    hbm = None
    old_obj = None
    try:
        hdc_mem = gdi32.CreateCompatibleDC(hdc_src)
        if not hdc_mem:
            return None
        hbm = gdi32.CreateCompatibleBitmap(hdc_src, w, h)
        if not hbm:
            return None
        old_obj = gdi32.SelectObject(hdc_mem, hbm)
        ok = user32.PrintWindow(hwnd, hdc_mem, _PW_RENDERFULLCONTENT)
        if not ok:
            return None

        bmi = _BITMAPINFOHEADER()
        bmi.biSize = ctypes.sizeof(_BITMAPINFOHEADER)
        bmi.biWidth = w
        bmi.biHeight = -h  # top-down scanlines
        bmi.biPlanes = 1
        bmi.biBitCount = 32
        bmi.biCompression = _BI_RGB

        buf = ctypes.create_string_buffer(w * h * 4)
        lines = gdi32.GetDIBits(
            hdc_mem, hbm, 0, h, buf, ctypes.byref(bmi), _DIB_RGB_COLORS
        )
        if lines == 0:
            return None
        return Image.frombuffer("RGBA", (w, h), buf, "raw", "BGRA", 0, 1).convert("RGB")
    except Exception:
        return None
    finally:
        if hdc_mem and old_obj:
            gdi32.SelectObject(hdc_mem, old_obj)
        if hbm:
            gdi32.DeleteObject(hbm)
        if hdc_mem:
            gdi32.DeleteDC(hdc_mem)
        user32.ReleaseDC(hwnd, hdc_src)


class TransitionOverlay:
    """Borderless snapshot overlay placed directly above ``root`` during redraws."""

    def __init__(self, root, *, max_cover_ms: int = 600) -> None:
        self._root = root
        self._max_cover_ms = max(50, int(max_cover_ms))
        self._overlay: tk.Toplevel | None = None
        self._photo: ImageTk.PhotoImage | None = None
        self._fade_after_id: str | None = None
        self._watchdog_after_id: str | None = None
        self._fade_start: float = 0.0
        self._fade_duration_s: float = 0.0
        self._on_released: Callable[[], None] | None = None

    @property
    def is_active(self) -> bool:
        if self._overlay is None:
            return False
        try:
            return bool(self._overlay.winfo_exists())
        except Exception:
            return False

    def cover(self) -> bool:
        """Capture ``root`` and cover its client area with the snapshot."""
        self.release_now()
        img = capture_window_image(self._root)
        if img is None:
            return False

        try:
            x = int(self._root.winfo_rootx())
            y = int(self._root.winfo_rooty())
            w, h = img.size

            ov = tk.Toplevel(self._root)
            self._overlay = ov
            ov._is_transition_overlay = True
            ov.overrideredirect(True)
            ov.geometry(f"{w}x{h}+{x}+{y}")
            ov.attributes("-alpha", 1.0)

            photo = ImageTk.PhotoImage(img, master=ov)
            self._photo = photo
            lbl = tk.Label(ov, image=photo, bd=0, highlightthickness=0)
            lbl.pack(fill="both", expand=True)

            # Place immediately above root (below any open modal/child dialogs)
            ov.tk.call("raise", ov._w, self._root._w)
            ov.update()

            self._watchdog_after_id = self._root.after(
                self._max_cover_ms, self.release_now
            )
            return True
        except Exception:
            self.release_now()
            return False

    def release(self, fade_ms: int = 0, *, on_released: Callable[[], None] | None = None) -> None:
        """Release the overlay immediately (``fade_ms <= 0``) or fade out smoothly."""
        self._on_released = on_released
        if not self.is_active:
            self.release_now()
            return
        if fade_ms <= 0:
            self.release_now()
            return

        self._cancel_fade()
        self._fade_start = time.perf_counter()
        self._fade_duration_s = fade_ms / 1000.0
        self._step_fade()

    def _step_fade(self) -> None:
        self._fade_after_id = None
        if not self.is_active or self._overlay is None:
            self.release_now()
            return
        elapsed = time.perf_counter() - self._fade_start
        progress = elapsed / max(0.001, self._fade_duration_s)
        if progress >= 1.0:
            self.release_now()
            return
        alpha = max(0.0, 1.0 - progress)
        try:
            self._overlay.attributes("-alpha", alpha)
            self._fade_after_id = self._root.after(16, self._step_fade)
        except Exception:
            self.release_now()

    def _cancel_fade(self) -> None:
        if self._fade_after_id is not None:
            after_id = self._fade_after_id
            self._fade_after_id = None
            try:
                if self._root.winfo_exists():
                    self._root.after_cancel(after_id)
            except Exception:
                pass

    def _cancel_watchdog(self) -> None:
        if self._watchdog_after_id is not None:
            after_id = self._watchdog_after_id
            self._watchdog_after_id = None
            try:
                if self._root.winfo_exists():
                    self._root.after_cancel(after_id)
            except Exception:
                pass

    def release_now(self) -> None:
        """Destroy the overlay immediately and cancel all timers (idempotent)."""
        self._cancel_fade()
        self._cancel_watchdog()
        ov = self._overlay
        self._overlay = None
        self._photo = None
        if ov is not None:
            try:
                if ov.winfo_exists():
                    ov.destroy()
            except Exception:
                pass
        cb = self._on_released
        self._on_released = None
        if cb is not None:
            try:
                cb()
            except Exception:
                pass


def run_covered(
    root,
    action: Callable[[], None],
    *,
    fade_ms: int,
    overlay_holder: dict,
    max_cover_ms: int = 600,
) -> None:
    """Run ``action`` underneath a snapshot overlay, guaranteeing release on all paths."""
    existing = overlay_holder.get("current")
    if isinstance(existing, TransitionOverlay):
        existing.release_now()
        overlay_holder["current"] = None

    prev_focus = None
    try:
        prev_focus = root.focus_get()
    except Exception:
        prev_focus = None

    ov = TransitionOverlay(root, max_cover_ms=max_cover_ms)
    if not ov.cover():
        action()
        return

    overlay_holder["current"] = ov
    succeeded = False
    try:
        action()
        try:
            if root.winfo_exists():
                root.update_idletasks()
        except Exception:
            pass
        succeeded = True
    finally:
        if not succeeded:
            ov.release_now()
            if overlay_holder.get("current") is ov:
                overlay_holder["current"] = None
        else:
            def _clear_holder() -> None:
                if overlay_holder.get("current") is ov:
                    overlay_holder["current"] = None

            ov.release(fade_ms=fade_ms, on_released=_clear_holder)

        if prev_focus is not None:
            try:
                if prev_focus.winfo_exists():
                    cur_focus = root.focus_get()
                    if cur_focus is None or cur_focus is not prev_focus:
                        prev_focus.focus_set()
            except Exception:
                pass
