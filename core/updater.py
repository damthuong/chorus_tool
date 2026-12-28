"""App version config loader, remote version checker, and Git / ZIP self-updater."""

from __future__ import annotations

import base64
import json
import os
import re
import shutil
import ssl
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.request
import zipfile
from dataclasses import dataclass
from pathlib import Path

_DEFAULT_REPO_URL = "https://github.com/damthuong/chorus_tool.git"
_DEFAULT_EXE_URL = "https://github.com/damthuong/chorus_tool/releases/latest/download/ToolSlide.exe"
_MIN_VALID_EXE_BYTES = 1_000_000
_SKIP_OVERWRITE_NAMES = {".venv", ".git", "__pycache__", ".pytest_cache", "dist", "build"}


@dataclass(frozen=True)
class AppConfig:
    """Application metadata and update settings loaded from app_config.json."""

    app_name: str = "Tool Slide & Lời Nhạc"
    app_version: str = "1.0.0"
    git_remote: str = "origin"
    git_branch: str = "main"
    repo_url: str = _DEFAULT_REPO_URL
    exe_download_url: str = _DEFAULT_EXE_URL
    auto_check_update: bool = True
    online_library_url: str = ""


@dataclass(frozen=True)
class UpdateCheckResult:
    """Outcome of comparing local app_version against the remote repository."""

    current_version: str
    latest_version: str | None
    has_update: bool
    status: str  # "up_to_date" | "update_available" | "error"
    message: str
    source: str = ""  # "github_raw" | "git" | ""


@dataclass(frozen=True)
class UpdateApplyResult:
    """Outcome of applying the latest version via Git pull, GitHub ZIP, or EXE self-replace."""

    ok: bool
    method: str  # "git" | "zip" | "exe_replace" | "frozen_exe" | "error"
    message: str
    new_version: str | None = None
    open_url: str | None = None
    requires_exit: bool = False


def get_project_root() -> Path:
    """Return project root when running from source, or executable folder when frozen."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def _resolve_config_path(config_path: str | Path | None = None) -> Path:
    if config_path is not None:
        return Path(config_path)
    candidates: list[Path] = []
    meipass = getattr(sys, "_MEIPASS", None)
    # When running as a frozen .exe, prefer the bundled config so an external
    # stale app_config.json in the same folder cannot report the wrong version.
    if getattr(sys, "frozen", False) and meipass:
        candidates.append(Path(meipass) / "app_config.json")
    candidates.append(get_project_root() / "app_config.json")
    if meipass and Path(meipass) / "app_config.json" not in candidates:
        candidates.append(Path(meipass) / "app_config.json")
    candidates.append(Path(__file__).resolve().parent.parent / "app_config.json")
    for cand in candidates:
        if cand.is_file():
            return cand
    return candidates[0]


def load_app_config(config_path: str | Path | None = None) -> AppConfig:
    """Load AppConfig from app_config.json, falling back to safe defaults if missing."""
    path = _resolve_config_path(config_path)
    if not path.is_file():
        return AppConfig()
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return AppConfig()
    if not isinstance(raw, dict):
        return AppConfig()
    repo_url = str(raw.get("repo_url") or AppConfig.repo_url).strip()
    raw_exe_url = str(raw.get("exe_download_url") or "").strip()
    if not raw_exe_url:
        parsed_gh = _parse_github_owner_repo(repo_url)
        raw_exe_url = (
            f"https://github.com/{parsed_gh[0]}/{parsed_gh[1]}/releases/latest/download/ToolSlide.exe"
            if parsed_gh
            else AppConfig.exe_download_url
        )
    return AppConfig(
        app_name=str(raw.get("app_name") or AppConfig.app_name).strip(),
        app_version=str(raw.get("app_version") or AppConfig.app_version).strip(),
        git_remote=str(raw.get("git_remote") or AppConfig.git_remote).strip(),
        git_branch=str(raw.get("git_branch") or AppConfig.git_branch).strip(),
        repo_url=repo_url,
        exe_download_url=raw_exe_url,
        auto_check_update=bool(raw.get("auto_check_update", True)),
        online_library_url=str(raw.get("online_library_url") or "").strip(),
    )


def parse_version(version_str: str) -> tuple[int, ...]:
    """Parse a semantic version string such as 'v1.0.10' into a comparable integer tuple."""
    nums = [int(part) for part in re.findall(r"\d+", str(version_str or ""))]
    return tuple(nums) if nums else (0,)


def is_newer_version(latest: str, current: str) -> bool:
    """Return True if latest version is strictly greater than current version."""
    v_latest = parse_version(latest)
    v_current = parse_version(current)
    max_len = max(len(v_latest), len(v_current))
    v_latest = v_latest + (0,) * (max_len - len(v_latest))
    v_current = v_current + (0,) * (max_len - len(v_current))
    return v_latest > v_current


def _parse_github_owner_repo(repo_url: str) -> tuple[str, str] | None:
    match = re.search(r"github\.com[:/]([^/]+)/([^/\s]+?)(?:\.git)?/?$", repo_url.strip(), re.IGNORECASE)
    if not match:
        return None
    return (match.group(1), match.group(2))


def _github_raw_config_url(config: AppConfig) -> str | None:
    parsed = _parse_github_owner_repo(config.repo_url)
    if not parsed:
        return None
    owner, repo = parsed
    return f"https://raw.githubusercontent.com/{owner}/{repo}/{config.git_branch}/app_config.json?t={int(time.time())}"


def _github_zip_url(config: AppConfig) -> str | None:
    parsed = _parse_github_owner_repo(config.repo_url)
    if not parsed:
        return None
    owner, repo = parsed
    return f"https://github.com/{owner}/{repo}/archive/refs/heads/{config.git_branch}.zip"


def _github_web_url(config: AppConfig) -> str:
    parsed = _parse_github_owner_repo(config.repo_url)
    if parsed:
        owner, repo = parsed
        return f"https://github.com/{owner}/{repo}/releases/latest"
    return config.repo_url


_PS_SINGLE_QUOTES = ("'", "\u2018", "\u2019", "\u201a", "\u201b")
_PYINSTALLER_ENV_EXACT = frozenset({"_MEIPASS2", "TCL_LIBRARY", "TK_LIBRARY"})


def _build_clean_relaunch_env(staged_exe: Path, target_exe: Path) -> dict[str, str]:
    """Build a child process environment stripped of PyInstaller onefile temp variables.

    Without clearing _MEIPASS2 / _PYI_* before spawning the updater PowerShell script,
    the relaunched ToolSlide.exe inherits the exiting process's deleted _MEI* folder
    and fails with 'Failed to load Python DLL ...\\_MEI...\\python310.dll'.
    """
    env = os.environ.copy()
    for key in list(env.keys()):
        upper = key.upper()
        if upper in _PYINSTALLER_ENV_EXACT or upper.startswith("_PYI_"):
            env.pop(key, None)

    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        meipass_norm = os.path.normcase(os.path.normpath(str(meipass)))
        for path_key in list(env.keys()):
            if path_key.upper() == "PATH":
                entries = env[path_key].split(os.pathsep)
                filtered = [
                    entry
                    for entry in entries
                    if entry and os.path.normcase(os.path.normpath(entry)) != meipass_norm
                ]
                env[path_key] = os.pathsep.join(filtered)

    env["TOOLSLIDE_SRC"] = str(staged_exe)
    env["TOOLSLIDE_DST"] = str(target_exe)
    return env


def _ps_single_quote(value: str) -> str:
    escaped = value
    for quote_char in _PS_SINGLE_QUOTES:
        escaped = escaped.replace(quote_char, quote_char * 2)
    return "'" + escaped + "'"


def _build_exe_replace_ps_command(
    pid: int,
    staged_exe: Path,
    target_exe: Path,
    *,
    parent_pid: int | None = None,
    use_env_vars: bool = False,
) -> str:
    """Build a UTF-16LE Base64 PowerShell command safe for Unicode paths & spaces."""
    if use_env_vars:
        src_assign = "$src = $env:TOOLSLIDE_SRC; "
        dst_assign = "$dst = $env:TOOLSLIDE_DST; "
    else:
        src_assign = f"$src = {_ps_single_quote(str(staged_exe))}; "
        dst_assign = f"$dst = {_ps_single_quote(str(target_exe))}; "

    parts = [
        f"$appPid = {int(pid)}; ",
        src_assign,
        dst_assign,
        "Wait-Process -Id $appPid -ErrorAction SilentlyContinue; ",
    ]
    if parent_pid is not None and int(parent_pid) > 0 and int(parent_pid) != int(pid):
        parts.append(
            f"$bootPid = {int(parent_pid)}; "
            "$p = Get-Process -Id $bootPid -ErrorAction SilentlyContinue; "
            "if ($p -and $p.Path -eq $dst) { Wait-Process -Id $bootPid -ErrorAction SilentlyContinue }; "
        )
    parts.append(
        "for ($i = 0; $i -lt 40; $i++) { "
        "try { Move-Item -LiteralPath $src -Destination $dst -Force -ErrorAction Stop; break } "
        "catch { Start-Sleep -Milliseconds 300 } "
        "}; "
        "Remove-Item Env:_MEIPASS2, Env:_PYI_* -ErrorAction SilentlyContinue; "
        "if (Test-Path -LiteralPath $dst) { Start-Process -FilePath $dst }"
    )
    script = "".join(parts)
    return base64.b64encode(script.encode("utf-16le")).decode("ascii")


def _spawn_exe_replacer(
    pid: int,
    staged_exe: Path,
    target_exe: Path,
    *,
    parent_pid: int | None = None,
) -> None:
    encoded = _build_exe_replace_ps_command(
        pid, staged_exe, target_exe, parent_pid=parent_pid, use_env_vars=True
    )
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(
        subprocess, "CREATE_NEW_PROCESS_GROUP", 0
    )
    env = _build_clean_relaunch_env(staged_exe, target_exe)
    subprocess.Popen(
        [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-WindowStyle",
            "Hidden",
            "-EncodedCommand",
            encoded,
        ],
        close_fds=True,
        creationflags=creationflags,
        env=env,
    )


def cleanup_stale_staged_exe(current_exe: Path | None = None) -> bool:
    """Remove leftover '<exe>.new' staged file from a previous failed/interrupted update."""
    target_exe = (current_exe or Path(sys.executable)).resolve()
    staged_exe = target_exe.with_name(f"{target_exe.name}.new")
    if not staged_exe.exists():
        return False
    try:
        staged_exe.unlink()
        return True
    except OSError:
        return False


def _create_ssl_context() -> ssl.SSLContext:
    """Build a reliable TLS client context resilient to Windows CA-store collisions.

    On Windows with OpenSSL 1.1.1, Python's default context mixes the Windows
    ``CA`` (intermediate) and ``ROOT`` stores into one ``X509_STORE``. Duplicate
    subjects (e.g. a cross-signed ``USERTrust ECC Certification Authority`` in
    ``CA`` alongside the self-signed root in ``ROOT``) can cause intermittent
    ``unable to get issuer certificate`` failures against GitHub.
    """
    try:
        import certifi

        cafile = certifi.where()
        if cafile and Path(cafile).is_file():
            return ssl.create_default_context(cafile=cafile)
    except Exception:
        pass

    if hasattr(ssl, "enum_certificates"):
        try:
            ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
            ctx.check_hostname = True
            ctx.verify_mode = ssl.CERT_REQUIRED
            if hasattr(ssl, "VERIFY_X509_TRUSTED_FIRST"):
                ctx.verify_flags |= ssl.VERIFY_X509_TRUSTED_FIRST
            purpose_oid = ssl.Purpose.SERVER_AUTH.oid
            der_certs = bytearray()
            for cert_bytes, encoding, trust in ssl.enum_certificates("ROOT"):
                if encoding != "x509_asn":
                    continue
                if trust is True or (isinstance(trust, (set, frozenset)) and purpose_oid in trust):
                    der_certs.extend(cert_bytes)
            if der_certs:
                ctx.load_verify_locations(cadata=bytes(der_certs))
                return ctx
        except Exception:
            pass

    return ssl.create_default_context()


def _urlopen(req: urllib.request.Request, *, timeout: float):
    """Open an HTTPS/HTTP request using the project's hardened SSL context."""
    return urllib.request.urlopen(req, timeout=timeout, context=_create_ssl_context())


def _apply_frozen_exe_update(
    config: AppConfig,
    *,
    current_exe: Path | None = None,
    timeout: float = 60.0,
    min_exe_bytes: int = _MIN_VALID_EXE_BYTES,
) -> UpdateApplyResult:
    target_exe = (current_exe or Path(sys.executable)).resolve()
    cleanup_stale_staged_exe(target_exe)
    releases_url = _github_web_url(config)
    download_url = config.exe_download_url.strip()
    if not download_url:
        return UpdateApplyResult(
            ok=False,
            method="frozen_exe",
            open_url=releases_url,
            message="Chưa cấu hình đường dẫn tải bản .exe mới. Bạn có muốn mở trang GitHub Releases không?",
        )

    staged_exe = target_exe.with_name(f"{target_exe.name}.new")
    # Verify write permission before downloading a large binary
    try:
        staged_exe.write_bytes(b"")
        staged_exe.unlink(missing_ok=True)
    except OSError:
        return UpdateApplyResult(
            ok=False,
            method="frozen_exe",
            open_url=releases_url,
            message=(
                f"Không có quyền ghi đè tại thư mục '{target_exe.parent}'. "
                "Bạn có muốn mở trang GitHub Releases để tải bản mới thủ công không?"
            ),
        )

    try:
        req = urllib.request.Request(download_url, headers={"User-Agent": "ToolSlideUpdater/1.0"})
        with _urlopen(req, timeout=timeout) as resp:
            with staged_exe.open("wb") as out_f:
                shutil.copyfileobj(resp, out_f, length=65536)

        size = staged_exe.stat().st_size if staged_exe.exists() else 0
        with staged_exe.open("rb") as chk:
            magic = chk.read(2)
        if size < min_exe_bytes or magic != b"MZ":
            staged_exe.unlink(missing_ok=True)
            return UpdateApplyResult(
                ok=False,
                method="frozen_exe",
                open_url=releases_url,
                message=(
                    "File tải về không phải bản .exe hợp lệ (có thể chưa đăng Release trên GitHub). "
                    "Bạn có muốn mở trang GitHub Releases không?"
                ),
            )

        parent_pid = os.getppid() if getattr(sys, "frozen", False) else None
        _spawn_exe_replacer(os.getpid(), staged_exe, target_exe, parent_pid=parent_pid)
        return UpdateApplyResult(
            ok=True,
            method="exe_replace",
            requires_exit=True,
            message="Đã tải xong phiên bản mới! Ứng dụng sẽ tự đóng, cập nhật và mở lại trong giây lát.",
        )
    except urllib.error.HTTPError as exc:
        staged_exe.unlink(missing_ok=True)
        return UpdateApplyResult(
            ok=False,
            method="frozen_exe",
            open_url=releases_url,
            message=(
                f"Chưa tìm thấy file ToolSlide.exe trên GitHub Releases (HTTP {exc.code}). "
                "Bạn có muốn mở trang GitHub để kiểm tra không?"
            ),
        )
    except Exception as exc:
        staged_exe.unlink(missing_ok=True)
        return UpdateApplyResult(
            ok=False,
            method="frozen_exe",
            open_url=releases_url,
            message=f"Không thể tải tự động bản .exe mới ({exc}). Bạn có muốn mở trang GitHub không?",
        )


def _run_git(args: list[str], cwd: Path, timeout: float = 15.0) -> subprocess.CompletedProcess[str]:
    env = os.environ.copy()
    env["GIT_TERMINAL_PROMPT"] = "0"
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    return subprocess.run(
        ["git", *args],
        cwd=str(cwd),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
        env=env,
        creationflags=creationflags,
    )


def _fetch_remote_config_via_http(config: AppConfig, timeout: float = 8.0) -> dict | None:
    url = _github_raw_config_url(config)
    if not url:
        return None
    req = urllib.request.Request(url, headers={"User-Agent": "ToolSlideUpdater/1.0"})
    with _urlopen(req, timeout=timeout) as resp:
        data = resp.read().decode("utf-8", errors="replace")
    parsed = json.loads(data)
    return parsed if isinstance(parsed, dict) else None


def _fetch_remote_config_via_git(project_dir: Path, config: AppConfig, timeout: float = 12.0) -> dict | None:
    if not (project_dir / ".git").exists() or shutil.which("git") is None:
        return None
    fetch = _run_git(["fetch", config.git_remote, config.git_branch], cwd=project_dir, timeout=timeout)
    if fetch.returncode != 0:
        return None
    show = _run_git(
        ["show", f"{config.git_remote}/{config.git_branch}:app_config.json"],
        cwd=project_dir,
        timeout=timeout,
    )
    if show.returncode != 0 or not show.stdout.strip():
        return None
    parsed = json.loads(show.stdout)
    return parsed if isinstance(parsed, dict) else None


def check_for_updates(
    project_dir: str | Path | None = None,
    *,
    timeout: float = 8.0,
) -> UpdateCheckResult:
    """Check whether a newer app_version exists on GitHub / Git remote."""
    if getattr(sys, "frozen", False):
        cleanup_stale_staged_exe()
    root = Path(project_dir).resolve() if project_dir is not None else get_project_root()
    config = load_app_config(root / "app_config.json" if project_dir is not None else None)
    current = config.app_version

    remote_data: dict | None = None
    source = ""
    last_error = ""

    try:
        remote_data = _fetch_remote_config_via_http(config, timeout=timeout)
        if remote_data is not None:
            source = "github_raw"
    except Exception as exc:
        last_error = str(exc)

    if remote_data is None:
        try:
            remote_data = _fetch_remote_config_via_git(root, config, timeout=max(timeout, 10.0))
            if remote_data is not None:
                source = "git"
        except Exception as exc:
            last_error = str(exc)

    if remote_data is None:
        return UpdateCheckResult(
            current_version=current,
            latest_version=None,
            has_update=False,
            status="error",
            message=f"Không thể kiểm tra cập nhật ({last_error or 'không có kết nối'}).",
            source="",
        )

    latest = str(remote_data.get("app_version") or "").strip()
    if not latest:
        return UpdateCheckResult(
            current_version=current,
            latest_version=None,
            has_update=False,
            status="error",
            message="File app_config.json trên remote không có trường app_version.",
            source=source,
        )

    if is_newer_version(latest, current):
        return UpdateCheckResult(
            current_version=current,
            latest_version=latest,
            has_update=True,
            status="update_available",
            message=f"Đã có phiên bản mới v{latest} (hiện tại: v{current}).",
            source=source,
        )

    return UpdateCheckResult(
        current_version=current,
        latest_version=latest,
        has_update=False,
        status="up_to_date",
        message=f"Bạn đang dùng phiên bản mới nhất (v{current}).",
        source=source,
    )


def _safe_extract_zip(zf: zipfile.ZipFile, extract_dir: Path) -> None:
    """Extract ZIP entries safely while rejecting Zip Slip path traversal."""
    extract_dir.mkdir(parents=True, exist_ok=True)
    base_resolved = extract_dir.resolve()
    for member in zf.infolist():
        raw_name = member.filename.replace("\\", "/")
        member_path = Path(raw_name)
        if (
            raw_name.startswith("/")
            or member_path.is_absolute()
            or bool(member_path.drive)
            or ".." in member_path.parts
        ):
            raise ValueError(f"Đường dẫn không hợp lệ trong file ZIP: {member.filename}")
        target_path = (base_resolved / member_path).resolve()
        if not target_path.is_relative_to(base_resolved):
            raise ValueError(f"Đường dẫn thoát khỏi thư mục giải nén trong file ZIP: {member.filename}")
    zf.extractall(extract_dir)


def _apply_update_from_zip(project_dir: Path, config: AppConfig, timeout: float = 30.0) -> UpdateApplyResult:
    zip_url = _github_zip_url(config)
    if not zip_url:
        return UpdateApplyResult(
            ok=False,
            method="error",
            message="Không xác định được đường dẫn tải ZIP từ repo_url.",
        )

    req = urllib.request.Request(zip_url, headers={"User-Agent": "ToolSlideUpdater/1.0"})
    with tempfile.TemporaryDirectory(prefix="tool_slide_update_") as tmp_dir:
        tmp_path = Path(tmp_dir)
        zip_path = tmp_path / "latest.zip"
        with _urlopen(req, timeout=timeout) as resp:
            zip_path.write_bytes(resp.read())

        extract_dir = tmp_path / "extracted"
        with zipfile.ZipFile(zip_path, "r") as zf:
            _safe_extract_zip(zf, extract_dir)

        top_entries = [p for p in extract_dir.iterdir() if p.is_dir()]
        source_root = top_entries[0] if len(top_entries) == 1 else extract_dir

        for item in source_root.iterdir():
            if item.name in _SKIP_OVERWRITE_NAMES:
                continue
            dest = project_dir / item.name
            if item.is_dir():
                shutil.copytree(item, dest, dirs_exist_ok=True)
            else:
                shutil.copy2(item, dest)

    updated_cfg = load_app_config(project_dir / "app_config.json")
    return UpdateApplyResult(
        ok=True,
        method="zip",
        new_version=updated_cfg.app_version,
        message=f"Đã tải và cập nhật lên v{updated_cfg.app_version} từ GitHub (không cần Git). Vui lòng mở lại ứng dụng.",
    )


def update_to_latest(
    project_dir: str | Path | None = None,
    *,
    timeout: float = 30.0,
) -> UpdateApplyResult:
    """Update the application via EXE self-replace (frozen), Git pull, or GitHub ZIP fallback."""
    if project_dir is None and getattr(sys, "frozen", False):
        config = load_app_config()
        return _apply_frozen_exe_update(config, timeout=max(timeout, 60.0))

    root = Path(project_dir).resolve() if project_dir is not None else get_project_root()
    config = load_app_config(root / "app_config.json")

    if (root / ".git").exists() and shutil.which("git") is not None:
        status_proc = _run_git(["status", "--porcelain"], cwd=root, timeout=10.0)
        if status_proc.returncode == 0 and status_proc.stdout.strip():
            return UpdateApplyResult(
                ok=False,
                method="git",
                message="Thư mục hiện có thay đổi chưa commit nên không thể tự động git pull. Vui lòng commit/stash trước.",
            )

        pull_proc = _run_git(
            ["pull", "--ff-only", config.git_remote, config.git_branch],
            cwd=root,
            timeout=timeout,
        )
        if pull_proc.returncode != 0:
            err_detail = (pull_proc.stderr or pull_proc.stdout or "").strip()
            return UpdateApplyResult(
                ok=False,
                method="git",
                message=f"Không thể chạy git pull: {err_detail or 'lỗi không xác định'}",
            )

        updated_cfg = load_app_config(root / "app_config.json")
        return UpdateApplyResult(
            ok=True,
            method="git",
            new_version=updated_cfg.app_version,
            message=f"Đã cập nhật thành công lên v{updated_cfg.app_version} qua Git. Vui lòng mở lại ứng dụng.",
        )

    try:
        return _apply_update_from_zip(root, config, timeout=timeout)
    except Exception as exc:
        return UpdateApplyResult(
            ok=False,
            method="error",
            message=f"Không thể tải bản cập nhật mới: {exc}",
        )
