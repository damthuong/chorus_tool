"""Tests for online library fields in UserSettings and Google Apps Script backend."""

from __future__ import annotations

import json
from pathlib import Path

from core.updater import AppConfig, load_app_config
from core.user_settings import (
    BUCKET_FOLDER_NAMES,
    DEFAULT_WORSHIP_ROOT,
    KIND_FOLDER_NAMES,
    UserSettings,
    load_user_settings,
    resolve_local_bucket_dir,
    resolve_worship_root,
    save_user_settings,
)

PROJECT_ROOT = Path(__file__).resolve().parent.parent
APPS_SCRIPT_PATH = PROJECT_ROOT / "scripts" / "google_apps_script_library.gs"


def test_user_settings_persists_online_library_fields(tmp_path: Path):
    cfg_file = tmp_path / "user_settings.json"
    saved_path = save_user_settings(
        UserSettings(
            worship_root_dir="  D:/Hội thánh/nhạc thánh/Worship  ",
            word_output_dir="D:/Word/List",
            word_song_output_dir="  D:/Word/Songs  ",
            online_library_url="  https://script.google.com/macros/s/abc/exec  ",
            online_library_pin="  123456  ",
        ),
        settings_path=cfg_file,
    )
    assert saved_path == cfg_file
    assert cfg_file.is_file()

    loaded = load_user_settings(cfg_file)
    assert loaded.worship_root_dir == "D:/Hội thánh/nhạc thánh/Worship"
    assert loaded.word_output_dir == "D:/Word/List"
    assert loaded.word_song_output_dir == "D:/Word/Songs"
    assert loaded.online_library_url == "https://script.google.com/macros/s/abc/exec"
    assert loaded.online_library_pin == "123456"


def test_resolve_local_bucket_dir_creates_and_matches_case_insensitively(tmp_path: Path):
    assert KIND_FOLDER_NAMES == {"word": "Word", "ppt": "Powerpoint"}
    assert BUCKET_FOLDER_NAMES == {"songs": "Songs", "list": "List"}
    assert DEFAULT_WORSHIP_ROOT == r"D:\Hội thánh\nhạc thánh\Worship"

    worship = tmp_path / "Worship"
    worship.mkdir()
    assert resolve_worship_root(str(worship)) == worship

    # Pre-existing folders with different casing must be reused instead of duplicating
    existing_word_songs = worship / "word" / "songs"
    existing_ppt_list = worship / "POWERPOINT" / "list"
    existing_word_songs.mkdir(parents=True)
    existing_ppt_list.mkdir(parents=True)

    assert resolve_local_bucket_dir(worship, "word", "songs") == existing_word_songs
    assert resolve_local_bucket_dir(worship, "ppt", "list") == existing_ppt_list

    # Missing buckets resolve to canonical names and are created only when create=True
    word_list = resolve_local_bucket_dir(worship, "word", "list", create=False)
    assert word_list == worship / "word" / "List"
    assert not word_list.exists()

    ppt_songs = resolve_local_bucket_dir(worship, "ppt", "songs", create=True)
    assert ppt_songs == worship / "POWERPOINT" / "Songs"
    assert ppt_songs.is_dir()


def test_user_settings_backward_compatible_without_online_keys(tmp_path: Path):
    cfg_file = tmp_path / "user_settings.json"
    cfg_file.write_text(
        json.dumps({"word_output_dir": "D:/Word", "theme_id": "dark_blue"}),
        encoding="utf-8",
    )

    loaded = load_user_settings(cfg_file)
    assert loaded.word_output_dir == "D:/Word"
    assert loaded.word_song_output_dir == ""
    assert loaded.theme_id == "dark_blue"
    assert loaded.online_library_url == ""
    assert loaded.online_library_pin == ""


def test_apps_script_file_contains_required_endpoints():
    if not APPS_SCRIPT_PATH.is_file():
        import pytest

        pytest.skip(f"Local-only {APPS_SCRIPT_PATH} not present (scripts/ is gitignored)")
    content = APPS_SCRIPT_PATH.read_text(encoding="utf-8")

    for required in (
        "ROOT_FOLDER_ID",
        "WRITE_PIN",
        "PropertiesService.getScriptProperties()",
        "CacheService",
        "getParents()",
        "rate_limited",
        "forbidden",
        "allowed_bucket_folder_ids",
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

    assert "const WRITE_PIN =" not in content, "PIN must be read from Script Properties, not hardcoded"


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


def test_resolve_worship_root_falls_back_to_documents_when_d_drive_missing(tmp_path: Path, monkeypatch):
    import core.user_settings as us_module

    monkeypatch.delenv("TOOL_SLIDE_WORSHIP_ROOT", raising=False)
    orig_exists = Path.exists

    def _fake_exists(self: Path) -> bool:
        if str(self).upper() in ("D:\\", "D:/"):
            return False
        return orig_exists(self)

    monkeypatch.setattr(Path, "exists", _fake_exists)
    monkeypatch.setattr(Path, "home", classmethod(lambda cls: tmp_path))
    resolved = us_module.resolve_worship_root("")
    assert resolved == tmp_path / "Documents" / "Worship"
