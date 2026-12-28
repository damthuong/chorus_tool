"""Persistent per-user settings stored in AppData (preserved across app updates)."""

from __future__ import annotations

import json
import os
import re
import uuid
from dataclasses import asdict, dataclass
from pathlib import Path

VALID_THEME_IDS = ("light_blue", "dark_blue", "dark_indigo")
_VALID_CLIENT_ID_RE = re.compile(r"^[A-Za-z0-9_-]{8,64}$")

DEFAULT_WORSHIP_ROOT = r"D:\Hội thánh\nhạc thánh\Worship"

KIND_FOLDER_NAMES: dict[str, str] = {
    "word": "Word",
    "ppt": "Powerpoint",
}

BUCKET_FOLDER_NAMES: dict[str, str] = {
    "songs": "Songs",
    "list": "List",
}


@dataclass(frozen=True)
class UserSettings:
    """User-configurable Worship root folder, slide template folder, UI theme, and Online Drive settings."""

    worship_root_dir: str = ""
    slide_template_dir: str = ""
    theme_id: str = "light_blue"
    online_library_url: str = ""
    online_library_pin: str = ""
    # Backward-compatible optional overrides (kept for legacy user_settings.json & existing tests)
    ppt_output_dir: str = ""
    word_output_dir: str = ""
    word_song_output_dir: str = ""
    song_slide_output_dir: str = ""


def normalize_theme_id(raw: str | None) -> str:
    cleaned = str(raw or "").strip()
    return cleaned if cleaned in VALID_THEME_IDS else "light_blue"


def get_user_settings_path() -> Path:
    """Return a user-scoped settings path outside the app/exe folder."""
    override = os.environ.get("TOOL_SLIDE_SETTINGS_PATH", "").strip()
    if override:
        return Path(override)
    appdata = os.environ.get("APPDATA", "").strip()
    if appdata:
        return Path(appdata) / "ToolSlide" / "user_settings.json"
    return Path.home() / ".tool_slide_settings.json"


def get_or_create_client_id(settings_path: str | Path | None = None) -> str:
    """Return a persistent per-machine random client_id stored next to user_settings.json."""
    base_settings = Path(settings_path) if settings_path is not None else get_user_settings_path()
    id_path = base_settings.with_name("client_id.txt")
    try:
        if id_path.is_file():
            existing = id_path.read_text(encoding="utf-8").strip()
            if _VALID_CLIENT_ID_RE.match(existing):
                return existing
    except OSError:
        pass

    new_id = uuid.uuid4().hex
    try:
        id_path.parent.mkdir(parents=True, exist_ok=True)
        id_path.write_text(new_id + "\n", encoding="utf-8")
    except OSError:
        pass
    return new_id


def resolve_existing_dir(raw_path: str | None) -> Path | None:
    """Return a resolved directory Path if raw_path points to an existing folder, else None."""
    cleaned = str(raw_path or "").strip()
    if not cleaned:
        return None
    try:
        candidate = Path(cleaned).expanduser()
        if candidate.is_dir():
            return candidate
    except OSError:
        return None
    return None


def resolve_worship_root(raw_path: str | Path | None = None) -> Path:
    """Resolve the unified Worship root folder, defaulting to D:\\Hội thánh\\nhạc thánh\\Worship."""
    cleaned = str(raw_path or "").strip()
    if cleaned:
        return Path(cleaned).expanduser()
    env_root = os.environ.get("TOOL_SLIDE_WORSHIP_ROOT", "").strip()
    if env_root:
        return Path(env_root).expanduser()
    try:
        if Path("D:/").exists():
            return Path(DEFAULT_WORSHIP_ROOT)
    except OSError:
        pass
    return Path.home() / "Documents" / "Worship"


def _find_child_dir_case_insensitive(parent: Path, target_name: str) -> Path:
    """Return an existing child directory matching ``target_name`` case-insensitively, or ``parent / target_name``."""
    target_folded = target_name.casefold()
    try:
        if parent.is_dir():
            for child in parent.iterdir():
                if child.is_dir() and child.name.casefold() == target_folded:
                    return child
    except OSError:
        pass
    return parent / target_name


def resolve_local_bucket_dir(
    worship_root: str | Path | None,
    kind: str,
    bucket: str,
    *,
    create: bool = False,
) -> Path:
    """Resolve ``<Worship>/<Word|Powerpoint>/<Songs|List>`` with case-insensitive matching."""
    norm_kind = str(kind or "").strip().lower()
    if norm_kind not in KIND_FOLDER_NAMES:
        raise ValueError(f"Loại thư mục không hợp lệ: {kind!r}")
    norm_bucket = "list" if str(bucket or "").strip().lower() == "list" else "songs"

    base = resolve_worship_root(worship_root)
    kind_dir = _find_child_dir_case_insensitive(base, KIND_FOLDER_NAMES[norm_kind])
    target = _find_child_dir_case_insensitive(kind_dir, BUCKET_FOLDER_NAMES[norm_bucket])
    if create:
        target.mkdir(parents=True, exist_ok=True)
    return target


def load_user_settings(settings_path: str | Path | None = None) -> UserSettings:
    """Load UserSettings from disk, falling back to defaults if missing or invalid."""
    path = Path(settings_path) if settings_path is not None else get_user_settings_path()
    if not path.is_file():
        return UserSettings()
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return UserSettings()
    if not isinstance(raw, dict):
        return UserSettings()
    return UserSettings(
        worship_root_dir=str(raw.get("worship_root_dir") or "").strip(),
        slide_template_dir=str(raw.get("slide_template_dir") or "").strip(),
        theme_id=normalize_theme_id(raw.get("theme_id")),
        online_library_url=str(raw.get("online_library_url") or "").strip(),
        online_library_pin=str(raw.get("online_library_pin") or "").strip(),
        ppt_output_dir=str(raw.get("ppt_output_dir") or "").strip(),
        word_output_dir=str(raw.get("word_output_dir") or "").strip(),
        word_song_output_dir=str(raw.get("word_song_output_dir") or "").strip(),
        song_slide_output_dir=str(raw.get("song_slide_output_dir") or "").strip(),
    )


def save_user_settings(
    settings: UserSettings,
    settings_path: str | Path | None = None,
) -> Path:
    """Persist UserSettings as UTF-8 JSON and return the written path."""
    path = Path(settings_path) if settings_path is not None else get_user_settings_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    normalized = UserSettings(
        worship_root_dir=str(settings.worship_root_dir or "").strip(),
        slide_template_dir=str(settings.slide_template_dir or "").strip(),
        theme_id=normalize_theme_id(settings.theme_id),
        online_library_url=str(settings.online_library_url or "").strip(),
        online_library_pin=str(settings.online_library_pin or "").strip(),
        ppt_output_dir=str(settings.ppt_output_dir or "").strip(),
        word_output_dir=str(settings.word_output_dir or "").strip(),
        word_song_output_dir=str(settings.word_song_output_dir or "").strip(),
        song_slide_output_dir=str(settings.song_slide_output_dir or "").strip(),
    )
    payload = asdict(normalized)
    path.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return path
