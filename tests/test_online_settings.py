"""Tests for online library fields in UserSettings and Google Apps Script backend."""

from __future__ import annotations

import json
from pathlib import Path

from core.updater import AppConfig, load_app_config
from core.user_settings import UserSettings, load_user_settings, save_user_settings

PROJECT_ROOT = Path(__file__).resolve().parent.parent
APPS_SCRIPT_PATH = PROJECT_ROOT / "scripts" / "google_apps_script_library.gs"


def test_user_settings_persists_online_library_fields(tmp_path: Path):
    cfg_file = tmp_path / "user_settings.json"
    saved_path = save_user_settings(
        UserSettings(
            word_output_dir="D:/Word",
            online_library_url="  https://script.google.com/macros/s/abc/exec  ",
            online_library_pin="  123456  ",
        ),
        settings_path=cfg_file,
    )
    assert saved_path == cfg_file
    assert cfg_file.is_file()

    loaded = load_user_settings(cfg_file)
    assert loaded.word_output_dir == "D:/Word"
    assert loaded.online_library_url == "https://script.google.com/macros/s/abc/exec"
    assert loaded.online_library_pin == "123456"


def test_user_settings_backward_compatible_without_online_keys(tmp_path: Path):
    cfg_file = tmp_path / "user_settings.json"
    cfg_file.write_text(
        json.dumps({"word_output_dir": "D:/Word", "theme_id": "dark_blue"}),
        encoding="utf-8",
    )

    loaded = load_user_settings(cfg_file)
    assert loaded.word_output_dir == "D:/Word"
    assert loaded.theme_id == "dark_blue"
    assert loaded.online_library_url == ""
    assert loaded.online_library_pin == ""


def test_apps_script_file_contains_required_endpoints():
    assert APPS_SCRIPT_PATH.is_file(), f"Missing {APPS_SCRIPT_PATH}"
    content = APPS_SCRIPT_PATH.read_text(encoding="utf-8")

    for required in (
        "ROOT_FOLDER_ID",
        "WRITE_PIN",
        "function doGet",
        "function doPost",
        'action === "ping"',
        'action === "list"',
        'action === "download"',
        'action === "thumbnail"',
        "setTrashed(true)",
        "_getOrCreateSubfolder",
        "_getBucketFolder",
        "word_songs_count",
        "word_list_count",
        "ppt_songs_count",
        "ppt_list_count",
        '"Songs"',
        '"List"',
        '"Word"',
        '"Powerpoint"',
    ):
        assert required in content, f"Expected {required!r} in {APPS_SCRIPT_PATH.name}"


def test_app_config_loads_online_library_url_and_defaults_safely(tmp_path: Path):
    cfg_with_url = tmp_path / "app_config_with_url.json"
    cfg_with_url.write_text(
        json.dumps(
            {
                "app_name": "Tool Slide",
                "app_version": "1.2.4",
                "online_library_url": "  https://script.google.com/macros/s/shared/exec  ",
            }
        ),
        encoding="utf-8",
    )
    loaded = load_app_config(cfg_with_url)
    assert loaded.online_library_url == "https://script.google.com/macros/s/shared/exec"

    cfg_legacy = tmp_path / "app_config_legacy.json"
    cfg_legacy.write_text(
        json.dumps({"app_name": "Tool Slide", "app_version": "1.2.4"}),
        encoding="utf-8",
    )
    loaded_legacy = load_app_config(cfg_legacy)
    assert loaded_legacy.online_library_url == ""
    assert AppConfig().online_library_url == ""

    project_cfg_raw = json.loads((PROJECT_ROOT / "app_config.json").read_text(encoding="utf-8"))
    assert "online_library_url" in project_cfg_raw
