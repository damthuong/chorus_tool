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
    ppt_dir = tmp_path / "Thư mục Slide Ghép"
    word_dir = tmp_path / "Thư mục Lời Nhạc"
    tpl_dir = tmp_path / "Thư mục Mẫu Nền"
    song_slide_dir = tmp_path / "Thư mục Slide Bài Hát"
    for d in (ppt_dir, word_dir, tpl_dir, song_slide_dir):
        d.mkdir()

    saved_path = save_user_settings(
        UserSettings(
            ppt_output_dir=str(ppt_dir),
            word_output_dir=str(word_dir),
            slide_template_dir=str(tpl_dir),
            song_slide_output_dir=str(song_slide_dir),
            theme_id="dark_indigo",
        ),
        settings_path=cfg_file,
    )
    assert saved_path.is_file()

    reloaded = load_user_settings(cfg_file)
    assert reloaded.ppt_output_dir == str(ppt_dir)
    assert reloaded.word_output_dir == str(word_dir)
    assert reloaded.slide_template_dir == str(tpl_dir)
    assert reloaded.song_slide_output_dir == str(song_slide_dir)
    assert reloaded.theme_id == "dark_indigo"
    assert resolve_existing_dir(reloaded.ppt_output_dir) == ppt_dir
    assert resolve_existing_dir(reloaded.slide_template_dir) == tpl_dir
    assert resolve_existing_dir(reloaded.song_slide_output_dir) == song_slide_dir
    assert resolve_existing_dir(str(tmp_path / "nonexistent_dir")) is None


def test_invalid_theme_id_falls_back_to_light_blue(tmp_path: Path):
    cfg_file = tmp_path / "user_settings.json"
    cfg_file.write_text('{"theme_id": "unknown_theme"}', encoding="utf-8")
    loaded = load_user_settings(cfg_file)
    assert loaded.theme_id == "light_blue"
