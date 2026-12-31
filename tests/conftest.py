"""Pytest fixtures and shared helpers for ToolSlide test suite."""

from __future__ import annotations

import functools
import gc
import importlib.util
import sys
import time
from pathlib import Path
from typing import TYPE_CHECKING, Callable

import pytest

if TYPE_CHECKING:
    from core.user_settings import UserSettings
    from ui.app import ToolSlideApp


@functools.lru_cache(maxsize=1)
def _is_office_com_available() -> tuple[bool, str]:
    """Check whether pywin32 and Microsoft Office COM ProgIDs are available on this host."""
    if sys.platform != "win32":
        return False, "Office COM tests require Windows."
    if importlib.util.find_spec("win32com.client") is None or importlib.util.find_spec("pythoncom") is None:
        return False, "pywin32 (win32com/pythoncom) is not installed."
    import winreg

    missing: list[str] = []
    for prog_id in ("PowerPoint.Application", "Word.Application"):
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id):
                pass
        except OSError:
            missing.append(prog_id)
    if missing:
        return False, f"Microsoft Office COM ProgID(s) not registered: {', '.join(missing)}"
    return True, ""


def pytest_runtest_setup(item: pytest.Item) -> None:
    """Automatically skip COM-marked tests when Microsoft Office / pywin32 is unavailable."""
    if item.get_closest_marker("com") is not None:
        available, reason = _is_office_com_available()
        if not available:
            pytest.skip(reason)


def make_test_app(
    initial_settings: UserSettings | None = None,
    *,
    auto_update: bool = False,
    persist_settings: bool = False,
    lazy_tabs: bool = False,
    apply_os_chrome: bool = False,
    auto_render_templates: bool = False,
    smooth_transitions: bool = False,
    preload_search_index: bool = False,
) -> ToolSlideApp:
    """Instantiate ToolSlideApp with deterministic test-safe flags instead of env branching."""
    import tkinter as tk
    from ui.app import ToolSlideApp

    last_exc: Exception | None = None
    for attempt in range(3):
        try:
            return ToolSlideApp(
                initial_settings=initial_settings,
                auto_update=auto_update,
                persist_settings=persist_settings,
                lazy_tabs=lazy_tabs,
                apply_os_chrome=apply_os_chrome,
                auto_render_templates=auto_render_templates,
                smooth_transitions=smooth_transitions,
                preload_search_index=preload_search_index,
            )
        except tk.TclError as exc:
            if "Can't find a usable " not in str(exc) or attempt == 2:
                raise
            last_exc = exc
            gc.collect()
            time.sleep(0.1)
    assert last_exc is not None  # pragma: no cover
    raise last_exc  # pragma: no cover


def pump_until(root, predicate: Callable[[], object], timeout: float = 5.0) -> None:
    """Process real Tk events until predicate() is truthy or timeout expires."""
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        try:
            root.update()
        except Exception:
            break
        if predicate():
            return
        time.sleep(0.01)
    assert predicate(), f"Condition was not met within {timeout:.1f}s"


@pytest.fixture(autouse=True)
def _isolate_user_appdata(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    """Prevent any test from reading or mutating the real %APPDATA%\\ToolSlide or Worship directory."""
    monkeypatch.setenv("TOOL_SLIDE_SETTINGS_PATH", str(tmp_path / "_test_user_settings.json"))
    monkeypatch.setenv("TOOL_SLIDE_DRIVE_CACHE_DIR", str(tmp_path / "_test_drive_cache"))
    monkeypatch.setenv("TOOL_SLIDE_WORSHIP_ROOT", str(tmp_path / "_test_worship"))
    yield
    gc.collect()
