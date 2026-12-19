"""Pytest fixtures isolating AppData settings and Drive cache for every test."""

from __future__ import annotations

import gc
from pathlib import Path

import pytest


@pytest.fixture(autouse=True)
def _isolate_user_appdata(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    """Prevent any test from reading or mutating the real %APPDATA%\\ToolSlide directory."""
    monkeypatch.setenv("TOOL_SLIDE_SETTINGS_PATH", str(tmp_path / "_test_user_settings.json"))
    monkeypatch.setenv("TOOL_SLIDE_DRIVE_CACHE_DIR", str(tmp_path / "_test_drive_cache"))
    yield
    gc.collect()
