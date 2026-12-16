"""Unit tests for core.user_settings (AppData persistence and directory validation)."""

from __future__ import annotations

from pathlib import Path

from core.user_settings import (
    UserSettings,
    load_user_settings,
    resolve_existing_dir,
    save_user_settings,
)


def test_load_user_settings_defaults_when_missing_or_corrupt(tmp_path: Path):
    missing = tmp_path / "missing.json"
    assert load_user_settings(missing) == UserSettings()

    corrupt = tmp_path / "corrupt.json"
    corrupt.write_text("{not-valid-json", encoding="utf-8")
    assert load_user_settings(corrupt) == UserSettings()


def test_save_and_reload_user_settings_with_unicode_paths(tmp_path: Path):
    cfg_file = tmp_path / "AppData" / "ToolSlide" / "user_settings.json"
    ppt_dir = tmp_path / "Thư mục Slide"
    word_dir = tmp_path / "Thư mục Lời Nhạc"
    ppt_dir.mkdir()
    word_dir.mkdir()

    saved_path = save_user_settings(
        UserSettings(ppt_output_dir=str(ppt_dir), word_output_dir=str(word_dir)),
        settings_path=cfg_file,
    )
    assert saved_path.is_file()

    reloaded = load_user_settings(cfg_file)
    assert reloaded.ppt_output_dir == str(ppt_dir)
    assert reloaded.word_output_dir == str(word_dir)
    assert resolve_existing_dir(reloaded.ppt_output_dir) == ppt_dir
    assert resolve_existing_dir(str(tmp_path / "nonexistent_dir")) is None
