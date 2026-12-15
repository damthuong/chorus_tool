"""Unit tests for core.updater (version config, remote checks, Git pull & ZIP fallback)."""

from __future__ import annotations

import io
import json
import subprocess
import zipfile
from pathlib import Path

import core.updater as updater


def test_parse_and_compare_semver_versions():
    assert updater.parse_version("1.0.0") == (1, 0, 0)
    assert updater.parse_version("v1.2.10") == (1, 2, 10)
    assert updater.is_newer_version("1.0.10", "1.0.2") is True
    assert updater.is_newer_version("1.0.0", "1.0.0") is False
    assert updater.is_newer_version("0.9.9", "1.0.0") is False


def test_load_app_config_reads_project_json():
    cfg = updater.load_app_config()
    assert cfg.app_version == "1.0.0"
    assert cfg.git_remote == "origin"
    assert cfg.git_branch == "main"
    assert "github.com/damthuong/chorus_tool" in cfg.repo_url


def test_check_for_updates_detects_newer_and_up_to_date(tmp_path: Path, monkeypatch):
    (tmp_path / "app_config.json").write_text(
        json.dumps({"app_version": "1.0.0", "repo_url": "https://github.com/damthuong/chorus_tool.git"}),
        encoding="utf-8",
    )

    monkeypatch.setattr(updater, "_fetch_remote_config_via_http", lambda _cfg, timeout=8.0: {"app_version": "1.1.0"})
    res_new = updater.check_for_updates(tmp_path)
    assert res_new.has_update is True
    assert res_new.status == "update_available"
    assert res_new.latest_version == "1.1.0"

    monkeypatch.setattr(updater, "_fetch_remote_config_via_http", lambda _cfg, timeout=8.0: {"app_version": "1.0.0"})
    res_same = updater.check_for_updates(tmp_path)
    assert res_same.has_update is False
    assert res_same.status == "up_to_date"


def test_update_to_latest_uses_git_pull_and_blocks_dirty_tree(tmp_path: Path, monkeypatch):
    (tmp_path / ".git").mkdir()
    (tmp_path / "app_config.json").write_text(json.dumps({"app_version": "1.0.0"}), encoding="utf-8")
    monkeypatch.setattr(updater.shutil, "which", lambda _name: "git")

    # Dirty working tree should refuse automatic pull
    monkeypatch.setattr(
        updater,
        "_run_git",
        lambda args, cwd, timeout=15.0: subprocess.CompletedProcess(args, 0, stdout=" M main.py\n", stderr=""),
    )
    dirty_res = updater.update_to_latest(tmp_path)
    assert dirty_res.ok is False
    assert dirty_res.method == "git"

    # Clean working tree runs git pull --ff-only
    calls: list[list[str]] = []

    def fake_git(args, cwd, timeout=15.0):
        calls.append(args)
        if args[0] == "pull":
            (tmp_path / "app_config.json").write_text(json.dumps({"app_version": "1.2.0"}), encoding="utf-8")
        return subprocess.CompletedProcess(args, 0, stdout="", stderr="")

    monkeypatch.setattr(updater, "_run_git", fake_git)
    ok_res = updater.update_to_latest(tmp_path)
    assert ok_res.ok is True
    assert ok_res.method == "git"
    assert ok_res.new_version == "1.2.0"
    assert ["pull", "--ff-only", "origin", "main"] in calls


def test_update_to_latest_falls_back_to_github_zip_without_git(tmp_path: Path, monkeypatch):
    (tmp_path / "app_config.json").write_text(
        json.dumps({"app_version": "1.0.0", "repo_url": "https://github.com/damthuong/chorus_tool.git"}),
        encoding="utf-8",
    )
    venv_marker = tmp_path / ".venv" / "keep.txt"
    venv_marker.parent.mkdir()
    venv_marker.write_text("keep-me", encoding="utf-8")

    # Build an in-memory GitHub archive zip
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("chorus_tool-main/app_config.json", json.dumps({"app_version": "1.3.0"}))
        zf.writestr("chorus_tool-main/main.py", "# updated main")
        zf.writestr("chorus_tool-main/.venv/keep.txt", "should-not-overwrite")
    zip_bytes = buf.getvalue()

    class _FakeResp:
        def __enter__(self):
            return self

        def __exit__(self, *_args):
            return False

        def read(self):
            return zip_bytes

    monkeypatch.setattr(updater.shutil, "which", lambda _name: None)
    monkeypatch.setattr(updater.urllib.request, "urlopen", lambda _req, timeout=30.0: _FakeResp())

    res = updater.update_to_latest(tmp_path)
    assert res.ok is True
    assert res.method == "zip"
    assert res.new_version == "1.3.0"
    assert (tmp_path / "main.py").read_text(encoding="utf-8") == "# updated main"
    assert venv_marker.read_text(encoding="utf-8") == "keep-me"
