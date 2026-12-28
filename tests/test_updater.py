"""Real end-to-end tests for core.updater (HTTP server, Git repo, ZIP, PowerShell self-replace & UI)."""

from __future__ import annotations

import base64
import http.server
import io
import json
import os
import re
import subprocess
import sys
import threading
import time
import zipfile
from pathlib import Path

import pytest

import core.updater as updater


class _LocalUpdateHttpServer:
    """Real localhost HTTP server serving app_config.json, ZIP archive, and EXE binary."""

    def __init__(self) -> None:
        self.config_payload: dict | None = {"app_version": "1.1.0"}
        self.config_status: int = 200
        self.zip_bytes: bytes = b""
        self.exe_bytes: bytes = b""
        self.exe_status: int = 200
        self.exe_truncate_after: int | None = None
        self.requests: list[str] = []
        self._server: http.server.ThreadingHTTPServer | None = None
        self._thread: threading.Thread | None = None

    @property
    def url(self) -> str:
        assert self._server is not None
        host, port = self._server.server_address[:2]
        return f"http://{host}:{port}"

    def __enter__(self) -> "_LocalUpdateHttpServer":
        outer = self

        class _Handler(http.server.BaseHTTPRequestHandler):
            def log_message(self, _format, *_args):
                return

            def do_GET(self):
                path = self.path.split("?", 1)[0]
                outer.requests.append(path)
                if path == "/app_config.json":
                    if outer.config_status != 200 or outer.config_payload is None:
                        self.send_response(outer.config_status)
                        self.end_headers()
                        self.wfile.write(b"error")
                        return
                    body = json.dumps(outer.config_payload).encode("utf-8")
                    self.send_response(200)
                    self.send_header("Content-Type", "application/json")
                    self.send_header("Content-Length", str(len(body)))
                    self.end_headers()
                    self.wfile.write(body)
                    return

                if path == "/archive.zip":
                    body = outer.zip_bytes
                    self.send_response(200)
                    self.send_header("Content-Type", "application/zip")
                    self.send_header("Content-Length", str(len(body)))
                    self.end_headers()
                    self.wfile.write(body)
                    return

                if path == "/ToolSlide.exe":
                    if outer.exe_status != 200:
                        body = b"<html>404 Not Found</html>"
                        self.send_response(outer.exe_status)
                        self.send_header("Content-Type", "text/html")
                        self.send_header("Content-Length", str(len(body)))
                        self.end_headers()
                        self.wfile.write(body)
                        return
                    body = outer.exe_bytes
                    if outer.exe_truncate_after is not None:
                        self.send_response(200)
                        self.send_header("Content-Type", "application/octet-stream")
                        self.send_header("Content-Length", str(len(body) + 4096))
                        self.end_headers()
                        self.wfile.write(body[: outer.exe_truncate_after])
                        self.wfile.flush()
                        return
                    self.send_response(200)
                    self.send_header("Content-Type", "application/octet-stream")
                    self.send_header("Content-Length", str(len(body)))
                    self.end_headers()
                    self.wfile.write(body)
                    return

                self.send_response(404)
                self.end_headers()

        self._server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), _Handler)
        self._thread = threading.Thread(target=self._server.serve_forever, daemon=True)
        self._thread.start()
        return self

    def __exit__(self, *_args) -> None:
        if self._server is not None:
            self._server.shutdown()
            self._server.server_close()
        if self._thread is not None:
            self._thread.join(timeout=3.0)


def _git(args: list[str], cwd: Path) -> subprocess.CompletedProcess[str]:
    env = os.environ.copy()
    env["GIT_TERMINAL_PROMPT"] = "0"
    proc = subprocess.run(
        ["git", *args],
        cwd=str(cwd),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        timeout=20.0,
    )
    assert proc.returncode == 0, f"git {' '.join(args)} failed: {proc.stderr or proc.stdout}"
    return proc


def _init_real_git_remote_and_clone(tmp_path: Path, initial_ver: str = "1.0.0", remote_ver: str = "1.2.0") -> tuple[Path, Path]:
    """Create a real bare Git remote and a real cloned local repo with a newer commit on origin/main."""
    remote = tmp_path / "remote.git"
    publisher = tmp_path / "publisher"
    local_app = tmp_path / "local_app"
    remote.mkdir()
    publisher.mkdir()

    _git(["init", "--bare", "--initial-branch=main"], cwd=remote)
    _git(["init", "--initial-branch=main"], cwd=publisher)
    _git(["config", "user.email", "test@toolslide.local"], cwd=publisher)
    _git(["config", "user.name", "ToolSlide Test"], cwd=publisher)
    _git(["remote", "add", "origin", str(remote)], cwd=publisher)

    (publisher / "app_config.json").write_text(
        json.dumps({"app_version": initial_ver, "repo_url": str(remote), "git_remote": "origin", "git_branch": "main"}),
        encoding="utf-8",
    )
    (publisher / "main.py").write_text(f"# version {initial_ver}\n", encoding="utf-8")
    _git(["add", "."], cwd=publisher)
    _git(["commit", "-m", f"release {initial_ver}"], cwd=publisher)
    _git(["push", "-u", "origin", "main"], cwd=publisher)

    # Clone into local_app at initial_ver
    _git(["clone", "--branch", "main", str(remote), str(local_app)], cwd=tmp_path)

    # Publish a newer commit to remote.git
    (publisher / "app_config.json").write_text(
        json.dumps({"app_version": remote_ver, "repo_url": str(remote), "git_remote": "origin", "git_branch": "main"}),
        encoding="utf-8",
    )
    (publisher / "main.py").write_text(f"# version {remote_ver}\n", encoding="utf-8")
    _git(["add", "."], cwd=publisher)
    _git(["commit", "-m", f"release {remote_ver}"], cwd=publisher)
    _git(["push", "origin", "main"], cwd=publisher)

    return remote, local_app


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


def test_check_for_updates_via_real_local_http_server(tmp_path: Path, monkeypatch):
    (tmp_path / "app_config.json").write_text(
        json.dumps({"app_version": "1.0.0", "repo_url": "https://github.com/damthuong/chorus_tool.git"}),
        encoding="utf-8",
    )

    with _LocalUpdateHttpServer() as srv:
        monkeypatch.setattr(updater, "_github_raw_config_url", lambda _cfg: f"{srv.url}/app_config.json")

        srv.config_payload = {"app_version": "1.1.0"}
        res_new = updater.check_for_updates(tmp_path)
        assert res_new.has_update is True
        assert res_new.status == "update_available"
        assert res_new.latest_version == "1.1.0"
        assert res_new.source == "github_raw"

        srv.config_payload = {"app_version": "1.0.0"}
        res_same = updater.check_for_updates(tmp_path)
        assert res_same.has_update is False
        assert res_same.status == "up_to_date"

        srv.config_status = 500
        res_err = updater.check_for_updates(tmp_path)
        assert res_err.has_update is False
        assert res_err.status == "error"
        assert len(srv.requests) == 3


def test_update_to_latest_uses_real_git_fetch_status_and_pull(tmp_path: Path):
    if updater.shutil.which("git") is None:
        pytest.skip("git CLI not installed")

    _remote, local_app = _init_real_git_remote_and_clone(tmp_path, initial_ver="1.0.0", remote_ver="1.2.0")

    # Non-github repo_url skips github_raw and checks remote via real `git fetch` + `git show`
    check_res = updater.check_for_updates(local_app)
    assert check_res.has_update is True
    assert check_res.source == "git"
    assert check_res.latest_version == "1.2.0"

    # Dirty working tree blocks real `git pull`
    (local_app / "main.py").write_text("# uncommitted edit\n", encoding="utf-8")
    dirty_res = updater.update_to_latest(local_app)
    assert dirty_res.ok is False
    assert dirty_res.method == "git"
    assert "chưa commit" in dirty_res.message

    # Clean working tree runs real `git pull --ff-only origin main`
    (local_app / "main.py").write_text("# version 1.0.0\n", encoding="utf-8")
    ok_res = updater.update_to_latest(local_app)
    assert ok_res.ok is True
    assert ok_res.method == "git"
    assert ok_res.new_version == "1.2.0"
    assert (local_app / "main.py").read_text(encoding="utf-8").strip() == "# version 1.2.0"


def test_update_to_latest_downloads_real_zip_over_http_without_git(tmp_path: Path, monkeypatch):
    app_dir = tmp_path / "no_git_app"
    app_dir.mkdir()
    (app_dir / "app_config.json").write_text(
        json.dumps({"app_version": "1.0.0", "repo_url": "https://github.com/damthuong/chorus_tool.git"}),
        encoding="utf-8",
    )
    venv_marker = app_dir / ".venv" / "keep.txt"
    venv_marker.parent.mkdir()
    venv_marker.write_text("keep-me", encoding="utf-8")

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("chorus_tool-main/app_config.json", json.dumps({"app_version": "1.3.0"}))
        zf.writestr("chorus_tool-main/main.py", "# updated via real http zip\n")
        zf.writestr("chorus_tool-main/.venv/keep.txt", "should-not-overwrite")

    with _LocalUpdateHttpServer() as srv:
        srv.zip_bytes = buf.getvalue()
        monkeypatch.setattr(updater, "_github_zip_url", lambda _cfg: f"{srv.url}/archive.zip")

        # No .git folder in app_dir naturally triggers real HTTP ZIP download & extraction
        res = updater.update_to_latest(app_dir)
        assert res.ok is True
        assert res.method == "zip"
        assert res.new_version == "1.3.0"
        assert (app_dir / "main.py").read_text(encoding="utf-8") == "# updated via real http zip\n"
        assert venv_marker.read_text(encoding="utf-8") == "keep-me"
        assert "/archive.zip" in srv.requests


def test_frozen_exe_real_http_download_rejects_bad_and_replaces_via_real_powershell(tmp_path: Path, monkeypatch):
    """Real HTTP download + real PowerShell self-replace in a Unicode directory with spaces."""
    if sys.platform != "win32":
        pytest.skip("Windows-only PowerShell self-replace test")

    real_python = sys.executable
    meipass_dir = tmp_path / "meipass"
    app_dir = tmp_path / "Thư mục Tiếng Việt"
    meipass_dir.mkdir()
    app_dir.mkdir()

    target_cmd = app_dir / "ToolSlide.cmd"
    target_cmd.write_text("@echo OLD\n", encoding="utf-8")
    marker = tmp_path / "relaunched_ok.txt"

    with _LocalUpdateHttpServer() as srv:
        exe_url = f"{srv.url}/ToolSlide.exe"
        (meipass_dir / "app_config.json").write_text(
            json.dumps({"app_version": "2.0.0", "exe_download_url": exe_url}),
            encoding="utf-8",
        )
        (app_dir / "app_config.json").write_text(
            json.dumps({"app_version": "1.0.0", "exe_download_url": exe_url}),
            encoding="utf-8",
        )

        # Verify frozen config resolution prefers _MEIPASS over stale external app_config.json
        monkeypatch.setattr(updater.sys, "frozen", True, raising=False)
        monkeypatch.setattr(updater.sys, "_MEIPASS", str(meipass_dir), raising=False)
        monkeypatch.setattr(updater.sys, "executable", str(target_cmd))
        cfg = updater.load_app_config()
        assert cfg.app_version == "2.0.0"
        assert cfg.exe_download_url == exe_url

        # 1. HTTP 404 HTML payload is rejected and .new file is cleaned up
        srv.exe_status = 404
        res_404 = updater._apply_frozen_exe_update(cfg, current_exe=target_cmd, min_exe_bytes=16)
        assert res_404.ok is False
        assert res_404.method == "frozen_exe"
        assert not (app_dir / "ToolSlide.cmd.new").exists()

        # 2. HTTP 200 with non-PE HTML content is rejected and .new file is cleaned up
        srv.exe_status = 200
        srv.exe_bytes = b"<html>not an exe</html>" * 10
        res_html = updater._apply_frozen_exe_update(cfg, current_exe=target_cmd, min_exe_bytes=16)
        assert res_html.ok is False
        assert res_html.method == "frozen_exe"
        assert not (app_dir / "ToolSlide.cmd.new").exists()

        # 3. Truncated stream (simulated mid-download disconnect) is rejected cleanly
        srv.exe_bytes = b"MZ" + b"X" * 100
        srv.exe_truncate_after = 12
        res_trunc = updater._apply_frozen_exe_update(cfg, current_exe=target_cmd, min_exe_bytes=64)
        assert res_trunc.ok is False
        assert not (app_dir / "ToolSlide.cmd.new").exists()
        assert target_cmd.read_text(encoding="utf-8").strip() == "@echo OLD"

        # 4. Valid real Windows PE executable downloaded over real HTTP in a real child Python process
        # that exits, letting real PowerShell move .new onto target in a Unicode folder and launch it.
        srv.exe_truncate_after = None
        real_pe_path = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "hostname.exe"
        assert real_pe_path.is_file(), f"Missing system PE binary for test: {real_pe_path}"
        real_pe_bytes = real_pe_path.read_bytes()
        srv.exe_bytes = real_pe_bytes

        target_exe = app_dir / "ToolSlide.exe"
        target_exe.write_bytes(b"MZ" + b"OLD_BINARY" * 8)

        child_code = (
            "from pathlib import Path\n"
            "import core.updater as u\n"
            f"cfg = u.AppConfig(app_version='2.0.0', exe_download_url={exe_url!r})\n"
            f"res = u._apply_frozen_exe_update(cfg, current_exe=Path({str(target_exe)!r}), min_exe_bytes=1024)\n"
            "assert res.ok and res.method == 'exe_replace' and res.requires_exit, res\n"
        )
        project_root = Path(__file__).resolve().parent.parent
        proc = subprocess.run(
            [real_python, "-c", child_code],
            cwd=str(project_root),
            capture_output=True,
            text=True,
            timeout=20.0,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        assert proc.returncode == 0, f"Child update runner failed: {proc.stderr or proc.stdout}"

        deadline = time.monotonic() + 15.0
        while time.monotonic() < deadline:
            if not (app_dir / "ToolSlide.exe.new").exists() and target_exe.read_bytes() == real_pe_bytes:
                break
            time.sleep(0.1)

        assert not (app_dir / "ToolSlide.exe.new").exists(), "Staged .new file was not moved onto target"
        assert target_exe.read_bytes() == real_pe_bytes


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
    """End-to-end Windows check: real PowerShell waits for PID, replaces target in Unicode path, and relaunches it."""
    if sys.platform != "win32":
        pytest.skip("Windows-only PowerShell self-replace test")

    unicode_dir = tmp_path / "Thư mục Cập Nhật"
    unicode_dir.mkdir()
    marker = tmp_path / "relaunched.txt"
    target = unicode_dir / "fake_app.cmd"
    staged = unicode_dir / "fake_app.cmd.new"
    target.write_text("@echo OLD\n", encoding="utf-8")
    staged.write_text(f'@echo LAUNCHED>"{marker}"\n', encoding="utf-8")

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


def test_app_ui_update_badge_real_http_check_and_real_git_apply(tmp_path: Path, monkeypatch):
    """Real UI flow: click version badge on ToolSlideApp, check via real HTTP, apply via real git pull."""
    if updater.shutil.which("git") is None:
        pytest.skip("git CLI not installed")

    import ui.app as app_module
    from core.user_settings import UserSettings
    from tests.conftest import make_test_app, pump_until

    _remote, local_app = _init_real_git_remote_and_clone(tmp_path, initial_ver="1.0.0", remote_ver="9.9.9")

    # Point project root to local_app so ToolSlideApp checks & updates that real Git repo
    monkeypatch.setattr(updater, "get_project_root", lambda: local_app)
    info_messages: list[str] = []
    monkeypatch.setattr(app_module.messagebox, "askyesno", lambda *_a, **_kw: True)
    monkeypatch.setattr(app_module.messagebox, "showinfo", lambda _t, m, **_kw: info_messages.append(m))

    with _LocalUpdateHttpServer() as srv:
        srv.config_payload = {"app_version": "9.9.9"}
        monkeypatch.setattr(updater, "_github_raw_config_url", lambda _cfg: f"{srv.url}/app_config.json")

        app = make_test_app(initial_settings=UserSettings(worship_root_dir=str(tmp_path / "Worship")))
        app.withdraw()
        try:
            app._start_update_check(silent=True)
            pump_until(app, lambda: not app._checking_update, timeout=10.0)
            assert app._latest_update_result is not None
            assert app._latest_update_result.has_update is True
            assert "9.9.9" in app.btn_version_badge.cget("text")

            # User clicks the version badge -> confirms -> real background thread runs real git pull
            app.btn_version_badge.invoke()
            pump_until(app, lambda: not app._applying_update and len(info_messages) == 1, timeout=15.0)

            assert "9.9.9" in app.btn_version_badge.cget("text")
            assert "Đã cập nhật" in app.btn_version_badge.cget("text")
            assert (local_app / "main.py").read_text(encoding="utf-8").strip() == "# version 9.9.9"
        finally:
            app.destroy()


def test_ps_replacer_handles_unicode_curly_quote_path_safely(tmp_path: Path):
    """Real PowerShell 5.1 AST parse + live replace on a directory containing curly quote U+2019."""
    if sys.platform != "win32":
        pytest.skip("Windows-only PowerShell test")

    # 1. Parse-only AST verification for both inline-quoted and env-var modes
    crafted_src = Path("C:\\tmp\\a\u2019;Write-Output AUDIT;#\\ToolSlide.exe.new")
    crafted_dst = Path("C:\\tmp\\a\u2018b\u2019\\ToolSlide.exe")
    for use_env in (False, True):
        encoded = updater._build_exe_replace_ps_command(
            99999, crafted_src, crafted_dst, parent_pid=88888, use_env_vars=use_env
        )
        ps_check = subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-Command",
                "$script = [Text.Encoding]::Unicode.GetString([Convert]::FromBase64String('"
                + encoded
                + "'));"
                "$tokens = $null; $errors = $null;"
                "[void][System.Management.Automation.Language.Parser]::ParseInput($script, [ref]$tokens, [ref]$errors);"
                "$bad = @($tokens | Where-Object { $_.Text -eq 'Write-Output' -or $_.Text -eq 'AUDIT' });"
                "Write-Output ('ERRORS=' + $errors.Count + '|BAD=' + $bad.Count)",
            ],
            capture_output=True,
            text=True,
            timeout=15,
        )
        assert ps_check.returncode == 0
        assert ps_check.stdout.strip() == "ERRORS=0|BAD=0", ps_check.stdout

    # 2. Live end-to-end replacement inside a real folder containing curly quote U+2019
    curly_dir = tmp_path / "Cập nhật \u2019Test"
    curly_dir.mkdir()
    marker = tmp_path / "curly_relaunched.txt"
    target = curly_dir / "fake_app.cmd"
    staged = curly_dir / "fake_app.cmd.new"
    target.write_text("@echo OLD\n", encoding="utf-8")
    staged.write_text(f'@echo CURLY_OK>"{marker}"\n', encoding="utf-8")

    dummy = subprocess.Popen(
        [sys.executable, "-c", "import time; time.sleep(0.2)"],
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    updater._spawn_exe_replacer(dummy.pid, staged, target)

    deadline = time.monotonic() + 15.0
    while time.monotonic() < deadline:
        if not staged.exists() and marker.is_file():
            break
        time.sleep(0.1)

    dummy.wait(timeout=5)
    assert not staged.exists(), "Staged .new file was not moved onto target in curly-quote folder"
    assert target.is_file()
    assert "CURLY_OK" in target.read_text(encoding="utf-8")
    assert marker.is_file()


def test_spawn_exe_replacer_strips_pyinstaller_meipass_env_on_relaunch(tmp_path: Path):
    """Real PowerShell relaunch must not leak _MEIPASS2/_PYI_* to the restarted app."""
    if sys.platform != "win32":
        pytest.skip("Windows-only PowerShell test")

    marker = tmp_path / "relaunch_env.txt"
    target = tmp_path / "fake_app.cmd"
    staged = tmp_path / "fake_app.cmd.new"
    target.write_text("@echo OLD\n", encoding="utf-8")
    staged.write_text(
        "@echo off\n"
        f'(echo MEIPASS2=%_MEIPASS2%& echo PYI_LVL=%_PYI_PARENT_PROCESS_LEVEL%& echo PYI_ARC=%_PYI_ARCHIVE_FILE%& echo TCL=%TCL_LIBRARY%& echo TK=%TK_LIBRARY%)>"{marker}"\n',
        encoding="utf-8",
    )

    injected = {
        "_MEIPASS2": r"C:\Temp\_MEI_STALE_OLD",
        "_PYI_PARENT_PROCESS_LEVEL": "1",
        "_PYI_ARCHIVE_FILE": r"C:\Temp\old.exe",
        "TCL_LIBRARY": r"C:\Temp\_MEI_STALE_OLD\tcl",
        "TK_LIBRARY": r"C:\Temp\_MEI_STALE_OLD\tk",
    }
    previous = {k: os.environ.get(k) for k in injected}
    try:
        os.environ.update(injected)
        dummy = subprocess.Popen(
            [sys.executable, "-c", "import time; time.sleep(0.2)"],
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        updater._spawn_exe_replacer(dummy.pid, staged, target)

        deadline = time.monotonic() + 15.0
        while time.monotonic() < deadline:
            if not staged.exists() and marker.is_file():
                break
            time.sleep(0.1)

        dummy.wait(timeout=5)
    finally:
        for k, old_val in previous.items():
            if old_val is None:
                os.environ.pop(k, None)
            else:
                os.environ[k] = old_val

    assert not staged.exists()
    assert marker.is_file()
    lines = [ln.strip() for ln in marker.read_text(encoding="utf-8").splitlines() if ln.strip()]
    assert lines == ["MEIPASS2=", "PYI_LVL=", "PYI_ARC=", "TCL=", "TK="]
