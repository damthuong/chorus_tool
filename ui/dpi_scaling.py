"""System DPI awareness configuration for CustomTkinter on Windows.

Selected after real multi-monitor benchmarking (see
``docs/superpowers/plans/2026-12-29-dpi-benchmark-report.md``):
- Disables CustomTkinter's Per-Monitor DPI polling/redraw loop (which froze the
  UI for ~2.1s when moving between monitors with different DPI scales).
- Enables ``PROCESS_SYSTEM_DPI_AWARE`` (1) so the app renders crisply at the
  primary monitor's native DPI while Windows DWM scales moves across monitors
  in ~3ms without flickering or blocking.
"""

from __future__ import annotations

import ctypes
import sys

import customtkinter as ctk

_configured = False
_applied_scale: float = 1.0


def get_process_dpi_awareness() -> int:
    """Return current Windows DPI awareness level (0=unaware, 1=system, 2=per-monitor)."""
    if sys.platform != "win32":
        return 0
    try:
        user32 = ctypes.windll.user32
        get_ctx = user32.GetThreadDpiAwarenessContext
        get_ctx.restype = ctypes.c_void_p
        get_awareness = user32.GetAwarenessFromDpiAwarenessContext
        get_awareness.argtypes = [ctypes.c_void_p]
        get_awareness.restype = ctypes.c_int
        ctx = get_ctx()
        return int(get_awareness(ctx))
    except Exception:
        return -1


def get_system_dpi() -> int:
    """Return Windows system DPI (96 = 100%, 120 = 125%, 144 = 150%, ...)."""
    if sys.platform != "win32":
        return 96
    try:
        user32 = ctypes.windll.user32
        user32.GetDpiForSystem.restype = ctypes.c_uint
        dpi = int(user32.GetDpiForSystem())
        return dpi if dpi > 0 else 96
    except Exception:
        return 96


def configure_system_dpi_awareness() -> float:
    """Configure System DPI Aware mode BEFORE the first ``ctk.CTk`` is created."""
    global _configured, _applied_scale
    if _configured:
        return _applied_scale

    ctk.deactivate_automatic_dpi_awareness()
    if sys.platform == "win32":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # PROCESS_SYSTEM_DPI_AWARE
        except Exception:
            pass
    scale = get_system_dpi() / 96.0
    ctk.set_widget_scaling(scale)
    ctk.set_window_scaling(scale)
    _applied_scale = scale
    _configured = True
    return scale
