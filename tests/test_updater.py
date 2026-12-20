"""Unit tests for core.updater (version config, remote checks, Git pull & ZIP fallback)."""

from __future__ import annotations

import io
import json
import re
import subprocess
import zipfile
from pathlib import Path

import pytest

import core.updater as updater


def test_parse_and_compare_semver_versions():
    assert updater.parse_version("1.0.0") == (1, 0, 0)
    assert updater.parse_version("v1.2.10") == (1, 2, 10)
    assert updater.is_newer_version("1.0.10", "1.0.2") is True
    assert updater.is_newer_version("1.0.0", "1.0.0") is False
    assert updater.is_newer_version("0.9.9", "1.0.0") is False


def test_load_app_config_reads_project_json():
    raw = json.loads((Path(__file__).resolve().parent.parent / "app_config.json").read_text(encoding="utf-8"))
    cfg = updater.load_app_config()
    assert cfg.app_version == raw["app_version"]
    assert updater.parse_version(cfg.app_version) >= (1, 0, 0)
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
    monkeypatch.setattr(updater.urllib.request, "urlopen", lambda _req, timeout=30.0, **_kw: _FakeResp())

    res = updater.update_to_latest(tmp_path)
    assert res.ok is True
    assert res.method == "zip"
    assert res.new_version == "1.3.0"
    assert (tmp_path / "main.py").read_text(encoding="utf-8") == "# updated main"
    assert venv_marker.read_text(encoding="utf-8") == "keep-me"


def test_frozen_exe_prefers_meipass_config_and_self_replaces_with_unicode_path(tmp_path: Path, monkeypatch):
    import base64

    meipass_dir = tmp_path / "meipass"
    app_dir = tmp_path / "Thư mục Tiếng Việt"
    meipass_dir.mkdir()
    app_dir.mkdir()
    (meipass_dir / "app_config.json").write_text(json.dumps({"app_version": "2.0.0"}), encoding="utf-8")
    (app_dir / "app_config.json").write_text(json.dumps({"app_version": "1.0.0"}), encoding="utf-8")

    fake_exe = app_dir / "ToolSlide.exe"
    fake_exe.write_bytes(b"MZ" + b"0" * 64)

    monkeypatch.setattr(updater.sys, "frozen", True, raising=False)
    monkeypatch.setattr(updater.sys, "_MEIPASS", str(meipass_dir), raising=False)
    monkeypatch.setattr(updater.sys, "executable", str(fake_exe))

    cfg = updater.load_app_config()
    assert cfg.app_version == "2.0.0"

    # Reject non-PE HTML payload and remove staged .new file
    class _HtmlResp:
        def __enter__(self):
            return self

        def __exit__(self, *_args):
            return False

        def read(self, _n=-1):
            return b"<html>404</html>"

    bad_payload = io.BytesIO(b"<html>404</html>")
    monkeypatch.setattr(updater.urllib.request, "urlopen", lambda _req, timeout=60.0, **_kw: bad_payload)
    bad_res = updater._apply_frozen_exe_update(cfg, current_exe=fake_exe, min_exe_bytes=16)
    assert bad_res.ok is False
    assert bad_res.method == "frozen_exe"
    assert not (app_dir / "ToolSlide.exe.new").exists()

    # Valid PE binary spawns UTF-16LE encoded PowerShell replacer with Unicode path intact
    spawned: list[tuple[int, Path, Path, int | None]] = []
    valid_pe = io.BytesIO(b"MZ" + b"\x90" * 128)
    captured_contexts: list[object] = []

    def _fake_urlopen(_req, timeout=60.0, context=None):
        captured_contexts.append(context)
        return valid_pe

    monkeypatch.setattr(updater.urllib.request, "urlopen", _fake_urlopen)
    monkeypatch.setattr(
        updater,
        "_spawn_exe_replacer",
        lambda pid, src, dst, *, parent_pid=None: spawned.append((pid, src, dst, parent_pid)),
    )

    ok_res = updater._apply_frozen_exe_update(cfg, current_exe=fake_exe, min_exe_bytes=32)
    assert ok_res.ok is True
    assert ok_res.method == "exe_replace"
    assert ok_res.requires_exit is True
    assert len(spawned) == 1
    assert spawned[0][1] == app_dir / "ToolSlide.exe.new"
    assert spawned[0][2] == fake_exe
    assert spawned[0][3] is not None

    assert len(captured_contexts) == 1
    assert isinstance(captured_contexts[0], updater.ssl.SSLContext)
    assert captured_contexts[0].verify_mode == updater.ssl.CERT_REQUIRED
    assert captured_contexts[0].check_hostname is True

    encoded_ps = updater._build_exe_replace_ps_command(1234, spawned[0][1], spawned[0][2])
    decoded_ps = base64.b64decode(encoded_ps).decode("utf-16le")
    assert "Thư mục Tiếng Việt" in decoded_ps
    assert "$appPid = 1234" in decoded_ps
    assert "Wait-Process -Id $appPid" in decoded_ps
    assert re.search(r"\$pid\b", decoded_ps, re.IGNORECASE) is None


def test_create_ssl_context_loads_verified_ca_bundle(monkeypatch):
    ctx = updater._create_ssl_context()
    assert isinstance(ctx, updater.ssl.SSLContext)
    assert ctx.verify_mode == updater.ssl.CERT_REQUIRED
    assert ctx.check_hostname is True
    assert ctx.cert_store_stats()["x509_ca"] > 50

    # Also verify Windows ROOT-only fallback path when certifi is unavailable
    import builtins

    real_import = builtins.__import__

    def _no_certifi(name, *args, **kwargs):
        if name == "certifi":
            raise ImportError("simulated missing certifi")
        return real_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, "__import__", _no_certifi)
    fallback_ctx = updater._create_ssl_context()
    assert isinstance(fallback_ctx, updater.ssl.SSLContext)
    assert fallback_ctx.verify_mode == updater.ssl.CERT_REQUIRED
    assert fallback_ctx.check_hostname is True
    assert fallback_ctx.cert_store_stats()["x509_ca"] > 0


def test_build_exe_replace_ps_command_uses_app_and_boot_pid_after_dst(tmp_path: Path):
    import base64

    staged = tmp_path / "ToolSlide.exe.new"
    target = tmp_path / "ToolSlide.exe"
    encoded = updater._build_exe_replace_ps_command(1111, staged, target, parent_pid=2222)
    decoded = base64.b64decode(encoded).decode("utf-16le")

    assert "$appPid = 1111" in decoded
    assert "$bootPid = 2222" in decoded
    assert re.search(r"\$pid\b", decoded, re.IGNORECASE) is None
    assert decoded.index("$dst =") < decoded.index("$p.Path -eq $dst")
    assert "$i -lt 40" in decoded


def test_cleanup_stale_staged_exe_removes_leftover_file(tmp_path: Path):
    fake_exe = tmp_path / "ToolSlide.exe"
    staged = tmp_path / "ToolSlide.exe.new"
    fake_exe.write_bytes(b"MZ" + b"0" * 32)
    staged.write_bytes(b"stale-download")

    assert updater.cleanup_stale_staged_exe(fake_exe) is True
    assert not staged.exists()
    assert fake_exe.exists()
    assert updater.cleanup_stale_staged_exe(fake_exe) is False


def test_safe_extract_zip_blocks_zip_slip_real_archive(tmp_path: Path):
    evil_zip = tmp_path / "malicious.zip"
    with zipfile.ZipFile(evil_zip, "w") as zf:
        zf.writestr("../evil.txt", "pwned")

    extract_dir = tmp_path / "extracted"
    with zipfile.ZipFile(evil_zip, "r") as zf:
        with pytest.raises(ValueError):
            updater._safe_extract_zip(zf, extract_dir)

    assert not (tmp_path / "evil.txt").exists()
    assert not (extract_dir.parent / "evil.txt").exists()


def test_spawn_exe_replacer_runs_real_powershell_and_replaces_target(tmp_path: Path):
    """End-to-end Windows check: real PowerShell waits for PID, replaces target, and relaunches it."""
    import sys
    import time

    if sys.platform != "win32":
        pytest.skip("Windows-only PowerShell self-replace test")

    marker = tmp_path / "relaunched.txt"
    target = tmp_path / "fake_app.cmd"
    staged = tmp_path / "fake_app.cmd.new"
    target.write_text("@echo OLD\r\n", encoding="utf-8")
    staged.write_text(f'@echo LAUNCHED>"{marker}"\r\n', encoding="utf-8")

    # Spawn a short-lived dummy process so Wait-Process genuinely waits for it to exit
    dummy = subprocess.Popen(
        [sys.executable, "-c", "import time; time.sleep(0.25)"],
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    updater._spawn_exe_replacer(dummy.pid, staged, target)

    deadline = time.monotonic() + 15.0
    while time.monotonic() < deadline:
        if not staged.exists() and marker.is_file():
            break
        time.sleep(0.1)

    dummy.wait(timeout=5)
    assert not staged.exists(), "Staged .new file was not moved onto target (PowerShell failed to run)"
    assert target.is_file()
    assert "LAUNCHED" in target.read_text(encoding="utf-8")
    assert marker.is_file(), "Target was replaced but Start-Process did not relaunch it"
