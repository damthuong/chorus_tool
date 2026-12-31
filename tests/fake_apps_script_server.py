"""Local HTTP test server mimicking the ToolSlide Google Apps Script Web App."""

from __future__ import annotations

import base64
import json
import re
import threading
import time
import unicodedata
from dataclasses import dataclass
from datetime import datetime, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any
from urllib.parse import parse_qs, urlparse

# Valid 1x1 transparent PNG image for default thumbnails.
DEFAULT_THUMBNAIL_PNG = (
    b"\x89PNG\r\n\x1a\n"
    b"\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00\x1f\x15\xc4\x89"
    b"\x00\x00\x00\x0bIDATx\x9cc\x00\x01\x00\x00\x05\x00\x01\r\n-\xb4"
    b"\x00\x00\x00\x00IEND\xaeB`\x82"
)

_KIND_CONFIG = {
    "word": {
        "ext": ".docx",
        "mime": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    },
    "ppt": {
        "ext": ".pptx",
        "mime": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    },
}


def _normalize_name(name: str) -> str:
    return unicodedata.normalize("NFC", str(name or "").strip()).lower()


def _normalize_bucket(bucket: str | None) -> str:
    return "list" if str(bucket or "").strip().lower() == "list" else "songs"


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")


@dataclass
class _StoredFile:
    id: str
    kind: str
    name: str
    content: bytes
    modified_time: str
    thumbnail_bytes: bytes | None
    bucket: str = "songs"
    trashed: bool = False


class FakeAppsScriptServer:
    """Thread-safe local HTTP server implementing the Apps Script Drive contract."""

    def __init__(
        self,
        pin: str = "123456",
        private_mode: bool = False,
        *,
        upload_delay: float = 0.0,
        ping_delay: float = 0.0,
        max_pin_failures: int = 0,
        support_verify_pin: bool = True,
        pin_not_configured: bool = False,
    ) -> None:
        self.pin = str(pin)
        self.private_mode = bool(private_mode)
        self.upload_delay = float(upload_delay)
        self.ping_delay = float(ping_delay)
        self.max_pin_failures = int(max_pin_failures)
        self.support_verify_pin = bool(support_verify_pin)
        self.pin_not_configured = bool(pin_not_configured)
        self.force_rate_limited = False
        self.forbidden_file_ids: set[str] = set()

        self._lock = threading.RLock()
        self._id_seq = 0
        self._files: dict[str, _StoredFile] = {}
        self._pin_fail_counts: dict[str, int] = {}

        self.list_hits = 0
        self.download_hits = 0
        self.download_fallback_hits = 0
        self.thumbnail_hits = 0
        self.thumbnail_fallback_hits = 0
        self.upload_requests = 0

        self._httpd: ThreadingHTTPServer | None = None
        self._thread: threading.Thread | None = None
        self._cached_origin: str = ""

    @property
    def url(self) -> str:
        if self._httpd is None:
            raise RuntimeError("FakeAppsScriptServer has not been started.")
        host, port = self._httpd.server_address[:2]
        return f"http://{host}:{port}/exec"

    @property
    def _base_origin(self) -> str:
        if self._httpd is not None:
            host, port = self._httpd.server_address[:2]
            return f"http://{host}:{port}"
        if self._cached_origin:
            return self._cached_origin
        raise RuntimeError("FakeAppsScriptServer has not been started.")

    def start(self) -> "FakeAppsScriptServer":
        if self._httpd is not None:
            return self
        server_ref = self

        class _Handler(BaseHTTPRequestHandler):
            def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
                return

            def _send_json(self, payload: dict[str, Any], status: int = 200) -> None:
                body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
                try:
                    self.send_response(status)
                    self.send_header("Content-Type", "application/json; charset=utf-8")
                    self.send_header("Content-Length", str(len(body)))
                    self.end_headers()
                    self.wfile.write(body)
                except (BrokenPipeError, ConnectionAbortedError, ConnectionResetError):
                    return

            def _send_bytes(self, body: bytes, content_type: str, status: int = 200) -> None:
                self.send_response(status)
                self.send_header("Content-Type", content_type)
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

            def do_GET(self) -> None:  # noqa: N802
                parsed = urlparse(self.path)
                path = parsed.path

                if path.startswith("/direct-download/"):
                    file_id = path[len("/direct-download/") :]
                    server_ref._handle_direct_download(self, file_id)
                    return

                if path.startswith("/direct-thumb/"):
                    file_id = path[len("/direct-thumb/") :]
                    server_ref._handle_direct_thumbnail(self, file_id)
                    return

                if path == "/exec":
                    params = {k: v[0] for k, v in parse_qs(parsed.query).items() if v}
                    payload = server_ref._handle_exec_get(params)
                    self._send_json(payload)
                    return

                self._send_bytes(b"Not Found", "text/plain; charset=utf-8", status=404)

            def do_POST(self) -> None:  # noqa: N802
                parsed = urlparse(self.path)
                if parsed.path != "/exec":
                    self._send_bytes(b"Not Found", "text/plain; charset=utf-8", status=404)
                    return
                length = int(self.headers.get("Content-Length", "0") or "0")
                raw = self.rfile.read(length) if length > 0 else b"{}"
                try:
                    body = json.loads(raw.decode("utf-8"))
                except Exception as exc:
                    self._send_json({"ok": False, "error": f"Invalid JSON: {exc}"})
                    return
                payload = server_ref._handle_exec_post(body if isinstance(body, dict) else {})
                self._send_json(payload)

        self._httpd = ThreadingHTTPServer(("127.0.0.1", 0), _Handler)
        host, port = self._httpd.server_address[:2]
        self._cached_origin = f"http://{host}:{port}"
        self._thread = threading.Thread(target=self._httpd.serve_forever, daemon=True)
        self._thread.start()
        return self

    def delete_file(self, file_id: str) -> None:
        """Simulate deleting/trashing a file on Drive while a client still holds its entry."""
        with self._lock:
            self._files.pop(file_id, None)

    def stop(self) -> None:
        if self._httpd is not None:
            self._httpd.shutdown()
            self._httpd.server_close()
            self._httpd = None
        if self._thread is not None:
            self._thread.join(timeout=5.0)
            self._thread = None

    def __enter__(self) -> "FakeAppsScriptServer":
        return self.start()

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        self.stop()

    def _next_id(self) -> str:
        self._id_seq += 1
        return f"file_{self._id_seq:04d}"

    def add_file(
        self,
        kind: str,
        name: str,
        content: bytes,
        *,
        bucket: str = "songs",
        modified_time: str | None = None,
        thumbnail_bytes: bytes | None = None,
    ) -> str:
        norm_kind = str(kind or "").strip().lower()
        if norm_kind not in _KIND_CONFIG:
            raise ValueError(f"Unsupported kind: {kind}")
        norm_bucket = _normalize_bucket(bucket)
        with self._lock:
            file_id = self._next_id()
            thumb = DEFAULT_THUMBNAIL_PNG if thumbnail_bytes is None else (thumbnail_bytes or None)
            self._files[file_id] = _StoredFile(
                id=file_id,
                kind=norm_kind,
                name=str(name),
                content=bytes(content),
                modified_time=modified_time or _utc_now_iso(),
                thumbnail_bytes=thumb,
                bucket=norm_bucket,
            )
            return file_id

    def update_file(
        self,
        file_id: str,
        content: bytes,
        *,
        modified_time: str | None = None,
        thumbnail_bytes: bytes | None = None,
    ) -> None:
        with self._lock:
            record = self._files[file_id]
            record.content = bytes(content)
            record.modified_time = modified_time or _utc_now_iso()
            if thumbnail_bytes is not None:
                record.thumbnail_bytes = thumbnail_bytes or None

    def add_raw_other_file(
        self, kind: str, name: str, content: bytes, *, bucket: str = "songs"
    ) -> str:
        """Add an arbitrary non-matching file (e.g. .pdf) to test strict filtering."""
        norm_kind = str(kind or "").strip().lower()
        if norm_kind not in _KIND_CONFIG:
            raise ValueError(f"Unsupported kind: {kind}")
        norm_bucket = _normalize_bucket(bucket)
        with self._lock:
            file_id = self._next_id()
            self._files[file_id] = _StoredFile(
                id=file_id,
                kind=norm_kind,
                name=str(name),
                content=bytes(content),
                modified_time=_utc_now_iso(),
                thumbnail_bytes=None,
                bucket=norm_bucket,
            )
            return file_id

    def _serialize_file(self, record: _StoredFile) -> dict[str, Any]:
        origin = self._base_origin
        return {
            "id": record.id,
            "name": record.name,
            "bucket": record.bucket,
            "size": len(record.content),
            "modified_time": record.modified_time,
            "download_url": f"{origin}/direct-download/{record.id}",
            "thumbnail_url": f"{origin}/direct-thumb/{record.id}",
        }

    def _list_valid_files(self, kind: str, bucket: str | None = None) -> list[_StoredFile]:
        cfg = _KIND_CONFIG.get(kind)
        if cfg is None:
            raise ValueError(f"Loại thư viện không hợp lệ: {kind}")
        ext = cfg["ext"]
        norm_bucket = _normalize_bucket(bucket) if bucket is not None else None
        items = [
            f
            for f in self._files.values()
            if not f.trashed
            and f.kind == kind
            and (norm_bucket is None or f.bucket == norm_bucket)
            and f.name.lower().endswith(ext)
        ]
        items.sort(key=lambda f: f.name.lower())
        return items

    def _handle_direct_download(self, handler: BaseHTTPRequestHandler, file_id: str) -> None:
        with self._lock:
            if self.private_mode:
                handler._send_bytes(b"<html><body>Forbidden</body></html>", "text/html", status=403)
                return
            record = self._files.get(file_id)
            if record is None or record.trashed:
                handler._send_bytes(b"Not Found", "text/plain", status=404)
                return
            self.download_hits += 1
            content = record.content
            mime = _KIND_CONFIG[record.kind]["mime"]
        handler._send_bytes(content, mime, status=200)

    def _handle_direct_thumbnail(self, handler: BaseHTTPRequestHandler, file_id: str) -> None:
        with self._lock:
            if self.private_mode:
                handler._send_bytes(b"<html><body>Forbidden</body></html>", "text/html", status=403)
                return
            record = self._files.get(file_id)
            if record is None or record.trashed or not record.thumbnail_bytes:
                handler._send_bytes(b"Not Found", "text/plain", status=404)
                return
            self.thumbnail_hits += 1
            thumb = record.thumbnail_bytes
        handler._send_bytes(thumb, "image/png", status=200)

    def _handle_exec_get(self, params: dict[str, str]) -> dict[str, Any]:
        action = str(params.get("action") or "").strip()
        if action == "ping" and self.ping_delay > 0:
            time.sleep(self.ping_delay)
        with self._lock:
            if action == "ping":
                word_songs = len(self._list_valid_files("word", "songs"))
                word_list = len(self._list_valid_files("word", "list"))
                ppt_songs = len(self._list_valid_files("ppt", "songs"))
                ppt_list = len(self._list_valid_files("ppt", "list"))
                return {
                    "ok": True,
                    "word_count": word_songs + word_list,
                    "ppt_count": ppt_songs + ppt_list,
                    "word_songs_count": word_songs,
                    "word_list_count": word_list,
                    "ppt_songs_count": ppt_songs,
                    "ppt_list_count": ppt_list,
                }

            if action == "list":
                kind = str(params.get("kind") or "word").strip().lower()
                if kind not in _KIND_CONFIG:
                    return {"ok": False, "error": f"Loại thư viện không hợp lệ: {kind}"}
                self.list_hits += 1
                bucket = _normalize_bucket(params.get("bucket"))
                files = [self._serialize_file(f) for f in self._list_valid_files(kind, bucket)]
                return {"ok": True, "files": files}

            if action == "download":
                file_id = str(params.get("id") or "").strip()
                if not file_id:
                    return {"ok": False, "error": "Thiếu tham số id."}
                if file_id in self.forbidden_file_ids:
                    return {
                        "ok": False,
                        "code": "forbidden",
                        "error": "Không có quyền truy cập file ngoài Kho Online.",
                    }
                record = self._files.get(file_id)
                if record is None or record.trashed:
                    return {"ok": False, "error": "File đã bị xóa."}
                self.download_hits += 1
                self.download_fallback_hits += 1
                return {
                    "ok": True,
                    "name": record.name,
                    "mime_type": _KIND_CONFIG[record.kind]["mime"],
                    "content_base64": base64.b64encode(record.content).decode("ascii"),
                }

            if action == "thumbnail":
                file_id = str(params.get("id") or "").strip()
                if not file_id:
                    return {"ok": False, "error": "Thiếu tham số id."}
                if file_id in self.forbidden_file_ids:
                    return {"ok": False, "code": "forbidden", "error": "no_thumbnail"}
                record = self._files.get(file_id)
                if record is None or record.trashed or not record.thumbnail_bytes:
                    return {"ok": False, "error": "no_thumbnail"}
                self.thumbnail_hits += 1
                self.thumbnail_fallback_hits += 1
                return {
                    "ok": True,
                    "mime_type": "image/png",
                    "content_base64": base64.b64encode(record.thumbnail_bytes).decode("ascii"),
                }

            return {"ok": False, "error": f"Action không hợp lệ: {action}"}

    @staticmethod
    def _resolve_client_key(payload: dict[str, Any]) -> str:
        raw = str(payload.get("client_id") or "").strip()
        safe = re.sub(r"[^a-zA-Z0-9_-]", "", raw)
        if 8 <= len(safe) <= 64:
            return safe
        return "legacy_default"

    def _verify_write_pin(self, payload: dict[str, Any]) -> dict[str, Any]:
        client_key = self._resolve_client_key(payload)
        fail_count = self._pin_fail_counts.get(client_key, 0)
        if self.force_rate_limited or (
            self.max_pin_failures > 0 and fail_count >= self.max_pin_failures
        ):
            return {
                "ok": False,
                "code": "rate_limited",
                "error": "Nhập sai mã PIN quá nhiều lần trên máy này. Vui lòng thử lại sau 15 phút.",
            }

        if self.pin_not_configured or not self.pin:
            return {
                "ok": False,
                "code": "pin_not_configured",
                "error": "Chưa cấu hình WRITE_PIN trong Script Properties trên Google Apps Script.",
            }

        pin = str(payload.get("pin") or "")
        if pin != self.pin:
            if self.max_pin_failures > 0:
                self._pin_fail_counts[client_key] = fail_count + 1
            return {
                "ok": False,
                "code": "invalid_pin",
                "error": "Sai mã ghi file (PIN).",
            }
        self._pin_fail_counts.pop(client_key, None)
        return {"ok": True}

    def _handle_exec_post(self, payload: dict[str, Any]) -> dict[str, Any]:
        action = str(payload.get("action") or "").strip()
        if action == "verify_pin" and self.support_verify_pin:
            with self._lock:
                pin_check = self._verify_write_pin(payload)
                if not pin_check.get("ok"):
                    return pin_check
                return {"ok": True, "pin_ok": True}

        if action != "upload":
            return {"ok": False, "error": f"Action không hợp lệ: {action}"}

        if self.upload_delay > 0:
            time.sleep(self.upload_delay)

        with self._lock:
            self.upload_requests += 1

            pin_check = self._verify_write_pin(payload)
            if not pin_check.get("ok"):
                return pin_check

            kind = str(payload.get("kind") or "").strip().lower()
            cfg = _KIND_CONFIG.get(kind)
            if cfg is None:
                return {"ok": False, "error": f"Loại thư viện không hợp lệ: {kind}"}
            bucket = _normalize_bucket(payload.get("bucket"))

            raw_name = str(payload.get("filename") or "").strip()
            filename = raw_name.replace("\\", "/").split("/")[-1]
            if not filename or not filename.lower().endswith(cfg["ext"]):
                return {
                    "ok": False,
                    "error": f"Tên file không hợp lệ (cần đuôi {cfg['ext']}).",
                }

            content_b64 = str(payload.get("content_base64") or "").strip()
            if not content_b64:
                return {"ok": False, "error": "Thiếu nội dung file (content_base64)."}

            overwrite = bool(payload.get("overwrite"))
            target_norm = _normalize_name(filename)
            matches = [
                f
                for f in self._files.values()
                if not f.trashed
                and f.kind == kind
                and f.bucket == bucket
                and _normalize_name(f.name) == target_norm
            ]

            if matches and not overwrite:
                existing = matches[0]
                return {
                    "ok": False,
                    "code": "exists",
                    "existing": {
                        "id": existing.id,
                        "name": existing.name,
                        "bucket": existing.bucket,
                        "size": len(existing.content),
                        "modified_time": existing.modified_time,
                    },
                }

            for old_file in matches:
                old_file.trashed = True

            data = base64.b64decode(content_b64)
            new_id = self._next_id()
            created = _StoredFile(
                id=new_id,
                kind=kind,
                name=filename,
                content=data,
                modified_time=_utc_now_iso(),
                thumbnail_bytes=DEFAULT_THUMBNAIL_PNG,
                bucket=bucket,
            )
            self._files[new_id] = created
            return {"ok": True, "file": self._serialize_file(created)}
