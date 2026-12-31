"""Online Google Drive Library client (via Google Apps Script Web App) and smart disk cache."""

from __future__ import annotations

import base64
import json
import os
import re
import tempfile
import threading
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from core.updater import _create_ssl_context
from core.user_settings import (
    BUCKET_FOLDER_NAMES,
    KIND_FOLDER_NAMES,
    get_or_create_client_id,
)

MAX_UPLOAD_BYTES = 25 * 1024 * 1024
DEFAULT_UPLOAD_TIMEOUT = 150.0

_KIND_EXT = {
    "word": ".docx",
    "ppt": ".pptx",
}

__all__ = [
    "BUCKET_FOLDER_NAMES",
    "DEFAULT_UPLOAD_TIMEOUT",
    "KIND_FOLDER_NAMES",
    "MAX_UPLOAD_BYTES",
    "OnlineFileEntry",
    "OnlinePinCheckResult",
    "OnlinePingResult",
    "OnlineUploadResult",
    "DriveLibraryClient",
    "get_drive_cache_root",
    "is_deleted_online_error",
    "normalize_search_text",
]

_PATH_LOCKS_GUARD = threading.Lock()
_PATH_LOCKS: dict[Path, threading.RLock] = {}
_DELETED_ERROR_TOKENS = ("file đã bị xóa", "bị xóa", "không tìm thấy", "not found")


def _get_path_lock(dest: Path) -> threading.RLock:
    key = dest.resolve()
    with _PATH_LOCKS_GUARD:
        lock = _PATH_LOCKS.get(key)
        if lock is None:
            lock = threading.RLock()
            _PATH_LOCKS[key] = lock
        return lock


def is_deleted_online_error(exc_or_msg: object) -> bool:
    """Return True if an exception/message indicates the Drive file was deleted or missing."""
    msg = str(exc_or_msg or "").strip().lower()
    return any(tok in msg for tok in _DELETED_ERROR_TOKENS)

_USER_AGENT = "ToolSlideDriveClient/1.0"
_INVALID_FS_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')


@dataclass(frozen=True)
class OnlineFileEntry:
    """Metadata for a single file stored in the Online Drive library."""

    id: str
    name: str
    kind: str
    size: int
    modified_time: str
    download_url: str
    thumbnail_url: str
    bucket: str = "songs"


@dataclass(frozen=True)
class OnlinePinCheckResult:
    """Result of verifying the write PIN against the Apps Script Web App."""

    ok: bool
    status: str  # "ok" | "invalid_pin" | "pin_not_configured" | "rate_limited" | "empty" | "unsupported" | "error"
    message: str = ""


@dataclass(frozen=True)
class OnlinePingResult:
    """Result of testing connectivity to the Online Drive Apps Script Web App."""

    ok: bool
    word_count: int = 0
    ppt_count: int = 0
    message: str = ""
    pin_status: str = ""


@dataclass(frozen=True)
class OnlineUploadResult:
    """Result of uploading a local file to the Online Drive library."""

    ok: bool
    status: str  # "uploaded" | "exists" | "invalid_pin" | "pin_not_configured" | "rate_limited" | "too_large" | "error"
    message: str = ""
    file_entry: OnlineFileEntry | None = None
    existing_entry: OnlineFileEntry | None = None


def normalize_search_text(text: str) -> str:
    """Normalize Vietnamese text for accent- and case-insensitive search."""
    raw = str(text or "").replace("Đ", "D").replace("đ", "d")
    decomposed = unicodedata.normalize("NFD", raw)
    stripped = "".join(ch for ch in decomposed if unicodedata.category(ch) != "Mn")
    return " ".join(stripped.lower().split())


def get_drive_cache_root() -> Path:
    """Resolve the local disk cache root directory for Online Drive files."""
    env_dir = os.environ.get("TOOL_SLIDE_DRIVE_CACHE_DIR", "").strip()
    if env_dir:
        return Path(env_dir)
    appdata = os.environ.get("APPDATA", "").strip()
    if appdata:
        return Path(appdata) / "ToolSlide" / "drive_cache"
    return Path.home() / ".tool_slide_drive_cache"


def _normalize_nfc_lower(name: str) -> str:
    return unicodedata.normalize("NFC", str(name or "").strip()).lower()


def _normalize_bucket(bucket: str | None) -> str:
    return "list" if str(bucket or "").strip().lower() == "list" else "songs"


def _safe_fs_segment(value: str, fallback: str = "item") -> str:
    cleaned = _INVALID_FS_CHARS.sub("_", str(value or "").strip()).strip(". ")
    return cleaned or fallback


def _detect_image_ext(data: bytes) -> str | None:
    if not data:
        return None
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        return ".png"
    if data.startswith(b"\xff\xd8\xff"):
        return ".jpg"
    if data.startswith((b"GIF87a", b"GIF89a")):
        return ".gif"
    if len(data) >= 12 and data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return ".webp"
    return None


def _looks_like_html(data: bytes, content_type: str = "") -> bool:
    if "text/html" in (content_type or "").lower():
        return True
    head = data[:512].lstrip().lower()
    return head.startswith((b"<!doctype html", b"<html", b"<!--"))


def _write_bytes_atomic(dest: Path, data: bytes) -> None:
    lock = _get_path_lock(dest)
    with lock:
        dest.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(prefix=".tmp_", dir=str(dest.parent))
        try:
            with os.fdopen(fd, "wb") as handle:
                handle.write(data)
                handle.flush()
            last_err: OSError | None = None
            for attempt in range(5):
                try:
                    os.replace(tmp_name, dest)
                    last_err = None
                    break
                except PermissionError as exc:
                    last_err = exc
                    time.sleep(0.02 * (attempt + 1))
            if last_err is not None:
                raise last_err
        except Exception:
            try:
                os.unlink(tmp_name)
            except OSError:
                pass
            raise


def _write_json_atomic(dest: Path, payload: dict[str, Any]) -> None:
    encoded = json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")
    _write_bytes_atomic(dest, encoded)


def _format_limit_label(limit_bytes: int) -> str:
    if limit_bytes >= 1024 * 1024 and limit_bytes % (1024 * 1024) == 0:
        return f"{limit_bytes // (1024 * 1024)} MB"
    if limit_bytes >= 1024 * 1024:
        return f"{limit_bytes / (1024 * 1024):.1f} MB"
    return f"{limit_bytes} bytes"


class DriveLibraryClient:
    """HTTP client and thread-safe disk cache for the ToolSlide Online Drive library."""

    def __init__(
        self,
        base_url: str,
        pin: str = "",
        cache_root: Path | None = None,
        timeout: float = 20.0,
        upload_timeout: float = DEFAULT_UPLOAD_TIMEOUT,
        client_id: str | None = None,
    ) -> None:
        self.base_url = str(base_url or "").strip().rstrip("/")
        self.pin = str(pin or "")
        self.cache_root = Path(cache_root) if cache_root is not None else get_drive_cache_root()
        self.timeout = float(timeout)
        self.upload_timeout = float(upload_timeout)
        cleaned_cid = str(client_id).strip() if client_id is not None else ""
        self.client_id = cleaned_cid or get_or_create_client_id()

        self._lock = threading.RLock()
        self._files_dir = self.cache_root / "files"
        self._thumbs_dir = self.cache_root / "thumbnails"
        self._index_path = self.cache_root / "cache_index.json"

    def _open_url(self, req: urllib.request.Request, *, timeout: float | None = None):
        effective_timeout = self.timeout if timeout is None else float(timeout)
        url = req.full_url.lower()
        if url.startswith("https://"):
            return urllib.request.urlopen(req, timeout=effective_timeout, context=_create_ssl_context())
        return urllib.request.urlopen(req, timeout=effective_timeout)

    def _build_action_url(self, action: str, **params: str) -> str:
        if not self.base_url:
            raise ValueError("Chưa cấu hình đường dẫn Web App (URL) cho thư viện Online.")
        split = urllib.parse.urlsplit(self.base_url)
        query_items = urllib.parse.parse_qsl(split.query, keep_blank_values=True)
        query_dict = dict(query_items)
        query_dict["action"] = action
        for key, value in params.items():
            query_dict[key] = value
        new_query = urllib.parse.urlencode(query_dict)
        return urllib.parse.urlunsplit((split.scheme, split.netloc, split.path, new_query, split.fragment))

    def _get_json(self, url: str) -> dict[str, Any]:
        req = urllib.request.Request(
            url,
            headers={"User-Agent": _USER_AGENT, "Accept": "application/json"},
        )
        with self._open_url(req) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
        parsed = json.loads(raw)
        if not isinstance(parsed, dict):
            raise ValueError("Phản hồi JSON từ máy chủ không hợp lệ.")
        return parsed

    def _post_json(
        self,
        url: str,
        payload: dict[str, Any],
        *,
        timeout: float | None = None,
    ) -> dict[str, Any]:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request(
            url,
            data=body,
            method="POST",
            headers={
                "User-Agent": _USER_AGENT,
                "Content-Type": "application/json; charset=utf-8",
                "Accept": "application/json",
            },
        )
        with self._open_url(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
        parsed = json.loads(raw)
        if not isinstance(parsed, dict):
            raise ValueError("Phản hồi JSON từ máy chủ không hợp lệ.")
        return parsed

    def _load_index_locked(self) -> dict[str, dict[str, Any]]:
        if not self._index_path.is_file():
            return {"files": {}, "thumbnails": {}}
        try:
            raw = json.loads(self._index_path.read_text(encoding="utf-8"))
        except Exception:
            return {"files": {}, "thumbnails": {}}
        if not isinstance(raw, dict):
            return {"files": {}, "thumbnails": {}}
        files = raw.get("files") if isinstance(raw.get("files"), dict) else {}
        thumbs = raw.get("thumbnails") if isinstance(raw.get("thumbnails"), dict) else {}
        return {"files": dict(files), "thumbnails": dict(thumbs)}

    def _save_index_locked(self, index: dict[str, dict[str, Any]]) -> None:
        self.cache_root.mkdir(parents=True, exist_ok=True)
        _write_json_atomic(self._index_path, index)

    def _resolve_cached_path(self, rel_or_abs: str) -> Path:
        candidate = Path(rel_or_abs)
        if candidate.is_absolute():
            return candidate
        return self.cache_root / candidate

    def _evict_stale_for_name_locked(
        self,
        index: dict[str, dict[str, Any]],
        kind: str,
        name: str,
        *,
        bucket: str = "songs",
        keep_file_id: str | None = None,
    ) -> bool:
        norm_target = _normalize_nfc_lower(name)
        norm_bucket = _normalize_bucket(bucket)
        stale_ids = [
            fid
            for fid, meta in index["files"].items()
            if fid != keep_file_id
            and isinstance(meta, dict)
            and str(meta.get("kind") or "") == kind
            and _normalize_bucket(meta.get("bucket")) == norm_bucket
            and str(meta.get("norm_name") or _normalize_nfc_lower(meta.get("name", ""))) == norm_target
        ]
        if not stale_ids:
            return False

        for fid in stale_ids:
            meta = index["files"].pop(fid, None)
            if isinstance(meta, dict) and meta.get("local_path"):
                try:
                    self._resolve_cached_path(str(meta["local_path"])).unlink(missing_ok=True)
                except OSError:
                    pass
            thumb_meta = index["thumbnails"].pop(fid, None)
            if isinstance(thumb_meta, dict) and thumb_meta.get("local_path"):
                try:
                    self._resolve_cached_path(str(thumb_meta["local_path"])).unlink(missing_ok=True)
                except OSError:
                    pass
        return True

    @staticmethod
    def _entry_from_dict(kind: str, raw: dict[str, Any], *, bucket: str = "songs") -> OnlineFileEntry:
        return OnlineFileEntry(
            id=str(raw.get("id") or ""),
            name=str(raw.get("name") or ""),
            kind=kind,
            size=int(raw.get("size") or 0),
            modified_time=str(raw.get("modified_time") or ""),
            download_url=str(raw.get("download_url") or ""),
            thumbnail_url=str(raw.get("thumbnail_url") or ""),
            bucket=_normalize_bucket(raw.get("bucket") or bucket),
        )

    def ping(self) -> OnlinePingResult:
        """Test connectivity and return file counts from the Apps Script endpoint."""
        try:
            url = self._build_action_url("ping")
            data = self._get_json(url)
        except Exception as exc:
            return OnlinePingResult(
                ok=False,
                message=f"Không thể kết nối tới thư viện Online ({exc}).",
            )

        if not data.get("ok"):
            return OnlinePingResult(
                ok=False,
                message=str(data.get("error") or "Kết nối thất bại."),
            )

        return OnlinePingResult(
            ok=True,
            word_count=int(data.get("word_count") or 0),
            ppt_count=int(data.get("ppt_count") or 0),
            message="Kết nối thư viện Online thành công.",
        )

    def verify_pin(self) -> OnlinePinCheckResult:
        """Verify the configured write PIN against the Apps Script Web App."""
        if not self.base_url:
            return OnlinePinCheckResult(
                ok=False,
                status="error",
                message="Chưa cấu hình đường dẫn Web App (URL) cho thư viện Online.",
            )
        if not self.pin:
            return OnlinePinCheckResult(
                ok=False,
                status="empty",
                message="Chưa nhập mã ghi file (PIN).",
            )

        try:
            data = self._post_json(
                self.base_url,
                {"action": "verify_pin", "pin": self.pin, "client_id": self.client_id},
                timeout=self.timeout,
            )
        except Exception as exc:
            return OnlinePinCheckResult(
                ok=False,
                status="error",
                message=f"Không thể kiểm tra mã PIN ({exc}).",
            )

        if data.get("ok"):
            return OnlinePinCheckResult(
                ok=True,
                status="ok",
                message="Mã ghi file (PIN) hợp lệ.",
            )

        code = str(data.get("code") or "").strip().lower()
        err_msg = str(data.get("error") or "").strip()
        if code == "rate_limited":
            return OnlinePinCheckResult(
                ok=False,
                status="rate_limited",
                message=err_msg or "Nhập sai mã PIN quá nhiều lần. Vui lòng thử lại sau 15 phút.",
            )
        if code == "pin_not_configured":
            return OnlinePinCheckResult(
                ok=False,
                status="pin_not_configured",
                message=err_msg
                or "Chưa cấu hình WRITE_PIN trong Script Properties trên Google Apps Script.",
            )
        if code == "invalid_pin":
            return OnlinePinCheckResult(
                ok=False,
                status="invalid_pin",
                message=err_msg or "Sai mã ghi file (PIN).",
            )
        if "action không hợp lệ" in err_msg.lower() and "verify_pin" in err_msg.lower():
            return OnlinePinCheckResult(
                ok=False,
                status="unsupported",
                message="Apps Script chưa cập nhật hỗ trợ kiểm tra mã PIN (verify_pin).",
            )
        return OnlinePinCheckResult(
            ok=False,
            status="error",
            message=err_msg or "Không thể kiểm tra mã PIN.",
        )

    @staticmethod
    def _entry_to_dict(entry: OnlineFileEntry) -> dict[str, Any]:
        return {
            "id": entry.id,
            "name": entry.name,
            "kind": entry.kind,
            "size": entry.size,
            "modified_time": entry.modified_time,
            "download_url": entry.download_url,
            "thumbnail_url": entry.thumbnail_url,
            "bucket": entry.bucket,
        }

    def _list_cache_path(self, kind: str, bucket: str) -> Path:
        norm_kind = str(kind or "").strip().lower()
        if norm_kind not in _KIND_EXT:
            raise ValueError(f"Loại thư viện không hợp lệ: {kind}")
        norm_bucket = _normalize_bucket(bucket)
        return self.cache_root / f"list_cache_{norm_kind}_{norm_bucket}.json"

    def get_cached_list(self, kind: str, *, bucket: str = "songs") -> list[OnlineFileEntry] | None:
        """Read cached Online file list from disk if valid for ``self.base_url``, else None."""
        norm_kind = str(kind or "").strip().lower()
        if norm_kind not in _KIND_EXT:
            raise ValueError(f"Loại thư viện không hợp lệ: {kind}")
        if not self.base_url:
            return None
        norm_bucket = _normalize_bucket(bucket)
        cache_path = self._list_cache_path(norm_kind, norm_bucket)
        lock = _get_path_lock(cache_path)
        with lock:
            if not cache_path.is_file():
                return None
            try:
                raw = json.loads(cache_path.read_text(encoding="utf-8"))
            except Exception:
                return None
        if not isinstance(raw, dict):
            return None
        if str(raw.get("base_url") or "").strip().rstrip("/") != self.base_url:
            return None
        files = raw.get("files")
        if not isinstance(files, list):
            return None
        ext = _KIND_EXT[norm_kind]
        entries: list[OnlineFileEntry] = []
        for item in files:
            if not isinstance(item, dict):
                continue
            name = str(item.get("name") or "")
            if not name.lower().endswith(ext):
                continue
            entries.append(self._entry_from_dict(norm_kind, item, bucket=norm_bucket))
        return entries

    def _save_cached_list(self, kind: str, bucket: str, entries: list[OnlineFileEntry]) -> None:
        if not self.base_url:
            return
        cache_path = self._list_cache_path(kind, bucket)
        payload = {
            "base_url": self.base_url,
            "kind": kind,
            "bucket": bucket,
            "files": [self._entry_to_dict(e) for e in entries],
        }
        try:
            _write_json_atomic(cache_path, payload)
        except OSError:
            pass

    def upsert_cached_entry(self, entry: OnlineFileEntry) -> bool:
        """Insert or update ``entry`` in an existing valid disk list cache (0 network queries)."""
        if not self.base_url:
            return False
        norm_kind = str(entry.kind or "").strip().lower()
        if norm_kind not in _KIND_EXT:
            return False
        norm_bucket = _normalize_bucket(entry.bucket)
        cache_path = self._list_cache_path(norm_kind, norm_bucket)
        lock = _get_path_lock(cache_path)
        with lock:
            existing = self.get_cached_list(norm_kind, bucket=norm_bucket)
            if existing is None:
                return False
            norm_name = _normalize_nfc_lower(entry.name)
            updated: list[OnlineFileEntry] = []
            replaced = False
            for item in existing:
                if (entry.id and item.id == entry.id) or _normalize_nfc_lower(item.name) == norm_name:
                    if not replaced:
                        updated.append(entry)
                        replaced = True
                else:
                    updated.append(item)
            if not replaced:
                updated.append(entry)
            updated.sort(key=lambda e: e.name.lower())
            self._save_cached_list(norm_kind, norm_bucket, updated)
            return True

    def clear_list_cache(self, kind: str | None = None, *, bucket: str | None = None) -> None:
        """Delete cached list JSON file(s) from disk."""
        kinds = [str(kind).strip().lower()] if kind is not None else list(_KIND_EXT.keys())
        buckets = [_normalize_bucket(bucket)] if bucket is not None else ["songs", "list"]
        for k in kinds:
            if k not in _KIND_EXT:
                continue
            for b in buckets:
                cache_path = self._list_cache_path(k, b)
                lock = _get_path_lock(cache_path)
                with lock:
                    try:
                        cache_path.unlink(missing_ok=True)
                    except OSError:
                        pass

    def list_files(
        self,
        kind: str,
        *,
        bucket: str = "songs",
        save_cache: bool = True,
    ) -> list[OnlineFileEntry]:
        """Fetch the list of valid files for ``kind`` ('word' or 'ppt') and ``bucket`` ('songs' or 'list')."""
        norm_kind = str(kind or "").strip().lower()
        if norm_kind not in _KIND_EXT:
            raise ValueError(f"Loại thư viện không hợp lệ: {kind}")
        norm_bucket = _normalize_bucket(bucket)

        url = self._build_action_url("list", kind=norm_kind, bucket=norm_bucket)
        data = self._get_json(url)
        if not data.get("ok"):
            raise RuntimeError(str(data.get("error") or "Không thể tải danh sách file online."))

        ext = _KIND_EXT[norm_kind]
        entries: list[OnlineFileEntry] = []
        for item in data.get("files") or []:
            if not isinstance(item, dict):
                continue
            name = str(item.get("name") or "")
            if not name.lower().endswith(ext):
                continue
            entries.append(self._entry_from_dict(norm_kind, item, bucket=norm_bucket))
        if save_cache:
            self._save_cached_list(norm_kind, norm_bucket, entries)
        return entries

    def search_files(self, files: list[OnlineFileEntry], query: str) -> list[OnlineFileEntry]:
        """Filter ``files`` using Vietnamese accent- and case-insensitive matching."""
        norm_query = normalize_search_text(query)
        if not norm_query:
            return list(files)
        tokens = norm_query.split()
        result: list[OnlineFileEntry] = []
        for entry in files:
            norm_name = normalize_search_text(entry.name)
            if all(tok in norm_name for tok in tokens):
                result.append(entry)
        return result

    def _try_direct_download(self, url: str) -> bytes | None:
        if not url:
            return None
        try:
            req = urllib.request.Request(url, headers={"User-Agent": _USER_AGENT})
            with self._open_url(req) as resp:
                status = getattr(resp, "status", 200)
                if status != 200:
                    return None
                content_type = resp.headers.get("Content-Type", "")
                raw = resp.read()
        except Exception:
            return None

        if _looks_like_html(raw, content_type):
            return None

        # Real Apps Script Web Apps may set download_url to ?action=download&id=... returning JSON.
        if "application/json" in content_type.lower() or "action=download" in url:
            try:
                parsed = json.loads(raw.decode("utf-8", errors="replace"))
            except Exception:
                return None
            if isinstance(parsed, dict) and parsed.get("ok") and parsed.get("content_base64"):
                try:
                    return base64.b64decode(str(parsed["content_base64"]))
                except Exception:
                    return None
            return None

        return raw

    def _download_via_script(self, file_id: str) -> bytes:
        url = self._build_action_url("download", id=file_id)
        data = self._get_json(url)
        if not data.get("ok") or not data.get("content_base64"):
            raise RuntimeError(str(data.get("error") or f"Không thể tải file {file_id}."))
        return base64.b64decode(str(data["content_base64"]))

    def download_file(self, entry: OnlineFileEntry) -> Path:
        """Download ``entry`` or return its up-to-date cached path on disk."""
        with self._lock:
            index = self._load_index_locked()
            meta = index["files"].get(entry.id)
            if isinstance(meta, dict) and meta.get("modified_time") == entry.modified_time:
                local_rel = str(meta.get("local_path") or "")
                if local_rel:
                    cached = self._resolve_cached_path(local_rel)
                    if cached.is_file():
                        return cached

        raw_bytes = self._try_direct_download(entry.download_url)
        if raw_bytes is None:
            if "action=download" in (entry.download_url or ""):
                raise RuntimeError(f"Không thể tải file {entry.name or entry.id}.")
            raw_bytes = self._download_via_script(entry.id)

        norm_bucket = _normalize_bucket(entry.bucket)
        safe_id = _safe_fs_segment(entry.id, "file")
        safe_name = _safe_fs_segment(entry.name, f"file{_KIND_EXT.get(entry.kind, '')}")
        rel_path = (
            Path("files")
            / _safe_fs_segment(entry.kind, "other")
            / _safe_fs_segment(norm_bucket, "songs")
            / f"{safe_id}_{safe_name}"
        )
        dest_path = self.cache_root / rel_path

        with self._lock:
            _write_bytes_atomic(dest_path, raw_bytes)
            index = self._load_index_locked()
            self._evict_stale_for_name_locked(
                index,
                entry.kind,
                entry.name,
                bucket=norm_bucket,
                keep_file_id=entry.id,
            )
            index["files"][entry.id] = {
                "id": entry.id,
                "kind": entry.kind,
                "bucket": norm_bucket,
                "name": entry.name,
                "norm_name": _normalize_nfc_lower(entry.name),
                "modified_time": entry.modified_time,
                "local_path": rel_path.as_posix(),
            }
            self._save_index_locked(index)
            return dest_path

    def download_files_parallel(self, entries: list[OnlineFileEntry], max_workers: int = 4) -> list[Path]:
        """Download multiple entries concurrently while preserving input order."""
        if not entries:
            return []
        worker_count = max(1, min(int(max_workers), len(entries)))
        with ThreadPoolExecutor(max_workers=worker_count) as pool:
            return list(pool.map(self.download_file, entries))

    def _try_direct_thumbnail(self, url: str) -> tuple[bytes, str] | None:
        if not url:
            return None
        try:
            req = urllib.request.Request(url, headers={"User-Agent": _USER_AGENT})
            with self._open_url(req) as resp:
                status = getattr(resp, "status", 200)
                if status != 200:
                    return None
                content_type = resp.headers.get("Content-Type", "")
                raw = resp.read()
        except Exception:
            return None

        if "application/json" in content_type.lower() or "action=thumbnail" in url:
            try:
                parsed = json.loads(raw.decode("utf-8", errors="replace"))
            except Exception:
                return None
            if isinstance(parsed, dict) and parsed.get("ok") and parsed.get("content_base64"):
                try:
                    decoded = base64.b64decode(str(parsed["content_base64"]))
                except Exception:
                    return None
                ext = _detect_image_ext(decoded)
                return (decoded, ext) if ext else None
            return None

        ext = _detect_image_ext(raw)
        if ext is None:
            return None
        return (raw, ext)

    def _thumbnail_via_script(self, file_id: str) -> tuple[bytes, str] | None:
        try:
            url = self._build_action_url("thumbnail", id=file_id)
            data = self._get_json(url)
        except Exception:
            return None
        if not data.get("ok") or not data.get("content_base64"):
            return None
        try:
            decoded = base64.b64decode(str(data["content_base64"]))
        except Exception:
            return None
        ext = _detect_image_ext(decoded)
        if ext is None:
            return None
        return (decoded, ext)

    def get_thumbnail_path(self, entry: OnlineFileEntry) -> Path | None:
        """Fetch and cache the thumbnail image for ``entry``, or return None if unavailable."""
        with self._lock:
            index = self._load_index_locked()
            meta = index["thumbnails"].get(entry.id)
            if isinstance(meta, dict) and meta.get("modified_time") == entry.modified_time:
                local_rel = str(meta.get("local_path") or "")
                if local_rel:
                    cached = self._resolve_cached_path(local_rel)
                    if cached.is_file():
                        return cached

        fetched = self._try_direct_thumbnail(entry.thumbnail_url)
        if fetched is None and "action=thumbnail" not in (entry.thumbnail_url or ""):
            fetched = self._thumbnail_via_script(entry.id)
        if fetched is None:
            return None

        img_bytes, ext = fetched
        safe_id = _safe_fs_segment(entry.id, "thumb")
        rel_path = Path("thumbnails") / f"{safe_id}{ext}"
        dest_path = self.cache_root / rel_path

        with self._lock:
            _write_bytes_atomic(dest_path, img_bytes)
            index = self._load_index_locked()
            index["thumbnails"][entry.id] = {
                "id": entry.id,
                "modified_time": entry.modified_time,
                "local_path": rel_path.as_posix(),
            }
            self._save_index_locked(index)
            return dest_path

    def upload_file(
        self,
        kind: str,
        local_path: str | Path,
        *,
        filename: str | None = None,
        overwrite: bool = False,
        bucket: str = "songs",
    ) -> OnlineUploadResult:
        """Upload a local .docx or .pptx file to the Online Drive library."""
        norm_kind = str(kind or "").strip().lower()
        if norm_kind not in _KIND_EXT:
            return OnlineUploadResult(
                ok=False,
                status="error",
                message=f"Loại thư viện không hợp lệ: {kind}",
            )
        norm_bucket = _normalize_bucket(bucket)

        path = Path(local_path)
        if not path.is_file():
            return OnlineUploadResult(
                ok=False,
                status="error",
                message=f"Không tìm thấy file cục bộ: {path}",
            )

        file_size = path.stat().st_size
        if file_size > MAX_UPLOAD_BYTES:
            limit_label = _format_limit_label(MAX_UPLOAD_BYTES)
            return OnlineUploadResult(
                ok=False,
                status="too_large",
                message=f"File vượt quá giới hạn dung lượng tối đa ({limit_label}).",
            )

        if not self.base_url:
            return OnlineUploadResult(
                ok=False,
                status="error",
                message="Chưa cấu hình đường dẫn Web App (URL) cho thư viện Online.",
            )

        target_name = Path(filename).name.strip() if filename else path.name
        payload = {
            "action": "upload",
            "pin": self.pin,
            "client_id": self.client_id,
            "kind": norm_kind,
            "bucket": norm_bucket,
            "filename": target_name,
            "content_base64": base64.b64encode(path.read_bytes()).decode("ascii"),
            "overwrite": bool(overwrite),
        }

        try:
            data = self._post_json(self.base_url, payload, timeout=self.upload_timeout)
        except Exception as exc:
            return OnlineUploadResult(
                ok=False,
                status="error",
                message=f"Không thể tải file lên thư viện Online ({exc}).",
            )

        if data.get("ok"):
            file_raw = data.get("file") if isinstance(data.get("file"), dict) else {}
            entry = self._entry_from_dict(norm_kind, file_raw, bucket=norm_bucket)
            with self._lock:
                index = self._load_index_locked()
                if self._evict_stale_for_name_locked(
                    index,
                    norm_kind,
                    entry.name,
                    bucket=norm_bucket,
                    keep_file_id=entry.id,
                ):
                    self._save_index_locked(index)
            return OnlineUploadResult(
                ok=True,
                status="uploaded",
                message="Tải file lên thư viện Online thành công.",
                file_entry=entry,
            )

        code = str(data.get("code") or "").strip().lower()
        if code == "rate_limited":
            return OnlineUploadResult(
                ok=False,
                status="rate_limited",
                message=str(
                    data.get("error")
                    or "Nhập sai mã PIN quá nhiều lần. Vui lòng thử lại sau 15 phút."
                ),
            )

        if code == "pin_not_configured":
            return OnlineUploadResult(
                ok=False,
                status="pin_not_configured",
                message=str(
                    data.get("error")
                    or "Chưa cấu hình WRITE_PIN trong Script Properties trên Google Apps Script."
                ),
            )

        if code == "invalid_pin":
            return OnlineUploadResult(
                ok=False,
                status="invalid_pin",
                message=str(data.get("error") or "Sai mã ghi file (PIN)."),
            )

        if code == "exists":
            existing_raw = data.get("existing") if isinstance(data.get("existing"), dict) else None
            existing_entry = (
                self._entry_from_dict(norm_kind, existing_raw, bucket=norm_bucket)
                if existing_raw
                else None
            )
            return OnlineUploadResult(
                ok=False,
                status="exists",
                message=str(data.get("error") or "File đã tồn tại trên thư viện Online."),
                existing_entry=existing_entry,
            )

        return OnlineUploadResult(
            ok=False,
            status="error",
            message=str(data.get("error") or "Không thể tải file lên thư viện Online."),
        )
