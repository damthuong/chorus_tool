"""Persistent per-user settings stored in AppData (preserved across app updates)."""

from __future__ import annotations

import json
import os
from dataclasses import asdict, dataclass
from pathlib import Path


@dataclass(frozen=True)
class UserSettings:
    """User-configurable default save directories for PowerPoint and Word exports."""

    ppt_output_dir: str = ""
    word_output_dir: str = ""


def get_user_settings_path() -> Path:
    """Return a user-scoped settings path outside the app/exe folder."""
    override = os.environ.get("TOOL_SLIDE_SETTINGS_PATH", "").strip()
    if override:
        return Path(override)
    appdata = os.environ.get("APPDATA", "").strip()
    if appdata:
        return Path(appdata) / "ToolSlide" / "user_settings.json"
    return Path.home() / ".tool_slide_settings.json"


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
        ppt_output_dir=str(raw.get("ppt_output_dir") or "").strip(),
        word_output_dir=str(raw.get("word_output_dir") or "").strip(),
    )


def save_user_settings(
    settings: UserSettings,
    settings_path: str | Path | None = None,
) -> Path:
    """Persist UserSettings as UTF-8 JSON and return the written path."""
    path = Path(settings_path) if settings_path is not None else get_user_settings_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    payload = asdict(settings)
    path.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return path
