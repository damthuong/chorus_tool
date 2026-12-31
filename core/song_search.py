"""Unified Local + Online song search & existence index backed by disk list cache."""

from __future__ import annotations

import os
import threading
import time
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Literal

from core.drive_library import (
    DriveLibraryClient,
    OnlineFileEntry,
    is_deleted_online_error,
    normalize_search_text,
)
from core.user_settings import resolve_local_bucket_dir

_KIND_EXT: dict[str, str] = {
    "word": ".docx",
    "ppt": ".pptx",
}

_UNSET = object()


def _normalize_bucket(bucket: str | None) -> str:
    return "list" if str(bucket or "").strip().lower() == "list" else "songs"


def _normalize_stem_key(filename: str) -> str:
    stem = Path(str(filename or "")).stem
    return unicodedata.normalize("NFC", stem).strip().lower()


def _display_name_from_filename(filename: str) -> str:
    return unicodedata.normalize("NFC", Path(str(filename or "")).stem).strip()


@dataclass(frozen=True)
class SongSearchItem:
    """A merged song entry searchable across Local and Online 'Songs' libraries."""

    display_name: str
    filename: str
    kind: str
    local_path: Path | None
    online_entry: OnlineFileEntry | None
    norm_key: str
    norm_search: str

    @property
    def source(self) -> Literal["local", "online", "both"]:
        has_local = self.local_path is not None
        has_online = self.online_entry is not None
        if has_local and has_online:
            return "both"
        if has_local:
            return "local"
        return "online"


@dataclass(frozen=True)
class SearchSnapshot:
    """Result of a non-blocking song search query."""

    items: list[SongSearchItem]
    online_loading: bool = False
    online_error: str = ""


class SongSearchIndex:
    """Shared thread-safe index merging Local Worship folders and disk-cached Online Drive lists."""

    def __init__(
        self,
        worship_root: str | Path | None = None,
        online_url: str = "",
        online_pin: str = "",
        cache_root: Path | None = None,
        *,
        online_error_cooldown_seconds: float = 15.0,
        online_timeout: float = 15.0,
    ) -> None:
        self._lock = threading.RLock()
        self._worship_root: str | Path | None = worship_root
        self._online_url: str = str(online_url or "").strip().rstrip("/")
        self._online_pin: str = str(online_pin or "").strip()
        self._cache_root: Path | None = Path(cache_root) if cache_root is not None else None
        self._online_error_cooldown_seconds: float = float(online_error_cooldown_seconds)
        self._online_timeout: float = float(online_timeout)

        # Local scan cache per (dir_path, ext): (mtime_ns, list[Path])
        self._local_cache: dict[tuple[Path, str], tuple[int, list[Path]]] = {}

        # Lightweight disk-stat memo to avoid re-parsing JSON when file hasn't changed:
        # (kind, bucket) -> (base_url, cache_path, mtime_ns, size, list[OnlineFileEntry], frozenset[str])
        self._disk_memo: dict[
            tuple[str, str],
            tuple[str, Path, int, int, list[OnlineFileEntry], frozenset[str]],
        ] = {}

        # Background network sync state per (kind, bucket)
        self._online_loading: set[tuple[str, str]] = set()
        self._online_error: dict[tuple[str, str], str] = {}
        self._online_failed_at: dict[tuple[str, str], float] = {}
        self._online_listeners: dict[tuple[str, str], list[Callable[[], None]]] = {}
        self._online_gen: dict[tuple[str, str], int] = {}
        self._generation: int = 0

    def configure(
        self,
        *,
        worship_root: str | Path | None | object = _UNSET,
        online_url: str | object = _UNSET,
        online_pin: str | object = _UNSET,
        cache_root: Path | None | object = _UNSET,
    ) -> None:
        """Update Worship root and/or Online Drive settings, invalidating stale state only when needed."""
        with self._lock:
            if worship_root is not _UNSET:
                self._worship_root = worship_root  # type: ignore[assignment]
                self._local_cache.clear()
            url_or_cache_changed = False
            if online_url is not _UNSET:
                new_url = str(online_url or "").strip().rstrip("/")
                if new_url != self._online_url:
                    self._online_url = new_url
                    url_or_cache_changed = True
            if online_pin is not _UNSET:
                self._online_pin = str(online_pin or "").strip()
            if cache_root is not _UNSET:
                new_cache = Path(cache_root) if cache_root is not None else None  # type: ignore[arg-type]
                if new_cache != self._cache_root:
                    self._cache_root = new_cache
                    url_or_cache_changed = True
            if url_or_cache_changed:
                self._generation += 1
                self._disk_memo.clear()
                self._online_loading.clear()
                self._online_error.clear()
                self._online_failed_at.clear()
                self._online_listeners.clear()

    def _build_client_locked(self) -> DriveLibraryClient | None:
        if not self._online_url:
            return None
        return DriveLibraryClient(
            self._online_url,
            pin=self._online_pin,
            cache_root=self._cache_root,
            timeout=self._online_timeout,
        )

    @staticmethod
    def _normalize_kind(kind: str) -> str:
        norm = str(kind or "").strip().lower()
        if norm not in _KIND_EXT:
            raise ValueError(f"Loại thư viện không hợp lệ: {kind!r}")
        return norm

    def _read_disk_entries(
        self, kind: str, bucket: str
    ) -> tuple[list[OnlineFileEntry] | None, frozenset[str]]:
        """Read disk list cache with mtime/size memoization (0 network calls)."""
        with self._lock:
            client = self._build_client_locked()
            url = self._online_url
        if client is None:
            return (None, frozenset())

        cache_path = client._list_cache_path(kind, bucket)
        try:
            st = cache_path.stat()
            mtime_ns = st.st_mtime_ns
            size = st.st_size
        except OSError:
            with self._lock:
                self._disk_memo.pop((kind, bucket), None)
            return (None, frozenset())

        with self._lock:
            memo = self._disk_memo.get((kind, bucket))
            if (
                memo is not None
                and memo[0] == url
                and memo[1] == cache_path
                and memo[2] == mtime_ns
                and memo[3] == size
            ):
                return (list(memo[4]), memo[5])

        entries = client.get_cached_list(kind, bucket=bucket)
        if entries is None:
            with self._lock:
                self._disk_memo.pop((kind, bucket), None)
            return (None, frozenset())

        stem_keys = frozenset(_normalize_stem_key(e.name) for e in entries if e.name)
        with self._lock:
            if url == self._online_url:
                self._disk_memo[(kind, bucket)] = (
                    url,
                    cache_path,
                    mtime_ns,
                    size,
                    list(entries),
                    stem_keys,
                )
        return (entries, stem_keys)

    def invalidate_online(self, kind: str | None = None, *, bucket: str | None = None) -> None:
        """Clear error cooldown and bump generation for ``kind``/``bucket`` (forces next refresh)."""
        with self._lock:
            kinds = [self._normalize_kind(kind)] if kind is not None else list(_KIND_EXT.keys())
            buckets = [_normalize_bucket(bucket)] if bucket is not None else ["songs", "list"]
            for k in kinds:
                for b in buckets:
                    key = (k, b)
                    self._online_gen[key] = self._online_gen.get(key, 0) + 1
                    self._online_loading.discard(key)
                    self._online_error.pop(key, None)
                    self._online_failed_at.pop(key, None)
                    self._disk_memo.pop(key, None)

    def upsert_online_entry(self, entry: OnlineFileEntry) -> bool:
        """Update existing disk list cache with ``entry`` (0 network queries); refresh if no cache yet."""
        with self._lock:
            client = self._build_client_locked()
        if client is None:
            return False
        updated = client.upsert_cached_entry(entry)
        norm_kind = self._normalize_kind(entry.kind)
        norm_bucket = _normalize_bucket(entry.bucket)
        with self._lock:
            self._disk_memo.pop((norm_kind, norm_bucket), None)
        if not updated:
            self.refresh_online_async(norm_kind, bucket=norm_bucket)
        return updated

    def refresh_online_async(
        self,
        kind: str,
        *,
        bucket: str = "songs",
        on_updated: Callable[[], None] | None = None,
    ) -> bool:
        """Fetch Online list from Google Apps Script in background and overwrite disk cache."""
        norm_kind = self._normalize_kind(kind)
        norm_bucket = _normalize_bucket(bucket)
        key = (norm_kind, norm_bucket)

        with self._lock:
            url = self._online_url
            if not url:
                return False
            if on_updated is not None:
                listeners = self._online_listeners.setdefault(key, [])
                if on_updated not in listeners:
                    listeners.append(on_updated)
            if key in self._online_loading:
                return True
            self._online_loading.add(key)
            self._online_error.pop(key, None)
            gen = self._generation
            key_gen = self._online_gen.get(key, 0)
            pin = self._online_pin
            cache_root = self._cache_root
            timeout = self._online_timeout

        def _worker() -> None:
            ok = False
            err_msg = ""
            try:
                client = DriveLibraryClient(
                    url,
                    pin=pin,
                    cache_root=cache_root,
                    timeout=timeout,
                )
                # Guard: only overwrite disk cache if URL hasn't changed while fetching
                entries = client.list_files(norm_kind, bucket=norm_bucket, save_cache=False)
                with self._lock:
                    still_valid = (
                        gen == self._generation
                        and key_gen == self._online_gen.get(key, 0)
                        and url == self._online_url
                    )
                if still_valid:
                    client._save_cached_list(norm_kind, norm_bucket, entries)
                    ok = True
            except Exception as exc:
                err_msg = str(exc) or "Không thể kết nối Kho Online."

            callbacks: list[Callable[[], None]] = []
            with self._lock:
                if gen == self._generation and key_gen == self._online_gen.get(key, 0):
                    self._online_loading.discard(key)
                    self._disk_memo.pop(key, None)
                    if ok:
                        self._online_error.pop(key, None)
                        self._online_failed_at.pop(key, None)
                    else:
                        self._online_error[key] = err_msg
                        self._online_failed_at[key] = time.monotonic()
                    callbacks = self._online_listeners.pop(key, [])

            for cb in callbacks:
                try:
                    cb()
                except Exception:
                    pass

        threading.Thread(target=_worker, daemon=True).start()
        return True

    def ensure_online_loaded(
        self,
        kind: str,
        *,
        bucket: str = "songs",
        on_updated: Callable[[], None] | None = None,
    ) -> bool:
        """Start background Online fetch ONLY if disk cache is missing and not in error cooldown."""
        norm_kind = self._normalize_kind(kind)
        norm_bucket = _normalize_bucket(bucket)
        key = (norm_kind, norm_bucket)

        with self._lock:
            if not self._online_url:
                return False
            if key in self._online_loading:
                if on_updated is not None:
                    listeners = self._online_listeners.setdefault(key, [])
                    if on_updated not in listeners:
                        listeners.append(on_updated)
                return True

        cached, _ = self._read_disk_entries(norm_kind, norm_bucket)
        if cached is not None:
            return False

        with self._lock:
            failed_at = self._online_failed_at.get(key)
            if failed_at is not None and (time.monotonic() - failed_at) < self._online_error_cooldown_seconds:
                return False

        return self.refresh_online_async(norm_kind, bucket=norm_bucket, on_updated=on_updated)

    def _scan_dir_files(self, folder: Path, ext: str) -> list[Path]:
        try:
            stat = folder.stat()
            mtime_ns = stat.st_mtime_ns
        except OSError:
            return []

        cache_key = (folder, ext)
        with self._lock:
            cached = self._local_cache.get(cache_key)
            if cached is not None and cached[0] == mtime_ns:
                return list(cached[1])

        found: list[Path] = []
        try:
            with os.scandir(folder) as it:
                for entry in it:
                    name = entry.name
                    if name.startswith("~$"):
                        continue
                    if not name.lower().endswith(ext):
                        continue
                    try:
                        if entry.is_file():
                            found.append(Path(entry.path))
                    except OSError:
                        continue
        except OSError:
            return []

        with self._lock:
            self._local_cache[cache_key] = (mtime_ns, list(found))
        return found

    def _scan_local_files(self, kind: str, bucket: str = "songs") -> list[Path]:
        ext = _KIND_EXT[kind]
        with self._lock:
            worship_root = self._worship_root
        target_dir = resolve_local_bucket_dir(worship_root, kind, bucket, create=False)
        return self._scan_dir_files(target_dir, ext)

    def _merge_items(
        self,
        kind: str,
        local_paths: list[Path],
        online_entries: list[OnlineFileEntry],
    ) -> list[SongSearchItem]:
        merged: dict[str, SongSearchItem] = {}

        for path in local_paths:
            key = _normalize_stem_key(path.name)
            if not key or key in merged:
                continue
            display = _display_name_from_filename(path.name)
            merged[key] = SongSearchItem(
                display_name=display,
                filename=path.name,
                kind=kind,
                local_path=path,
                online_entry=None,
                norm_key=key,
                norm_search=normalize_search_text(display),
            )

        for entry in online_entries:
            key = _normalize_stem_key(entry.name)
            if not key:
                continue
            existing = merged.get(key)
            if existing is not None:
                if existing.online_entry is None:
                    merged[key] = SongSearchItem(
                        display_name=existing.display_name,
                        filename=existing.filename,
                        kind=kind,
                        local_path=existing.local_path,
                        online_entry=entry,
                        norm_key=key,
                        norm_search=existing.norm_search,
                    )
            else:
                display = _display_name_from_filename(entry.name)
                merged[key] = SongSearchItem(
                    display_name=display,
                    filename=entry.name,
                    kind=kind,
                    local_path=None,
                    online_entry=entry,
                    norm_key=key,
                    norm_search=normalize_search_text(display),
                )

        return list(merged.values())

    @staticmethod
    def _rank_match(item: SongSearchItem, norm_query: str, tokens: list[str]) -> tuple[int, int, str] | None:
        text = item.norm_search
        if not all(tok in text for tok in tokens):
            return None

        if text == norm_query:
            tier = 0
        elif text.startswith(norm_query):
            tier = 1
        elif any(word.startswith(tokens[0]) for word in text.split()):
            tier = 2
        else:
            tier = 3

        source_prio = 0 if item.source in ("both", "local") else 1
        return (tier, source_prio, text)

    def search(
        self,
        kind: str,
        query: str,
        *,
        limit: int = 8,
        on_online_updated: Callable[[], None] | None = None,
    ) -> SearchSnapshot:
        """Search merged Local + Online 'Songs' immediately without blocking on network."""
        norm_kind = self._normalize_kind(kind)
        norm_query = normalize_search_text(query)
        if not norm_query:
            return SearchSnapshot(items=[], online_loading=False, online_error="")

        loading = self.ensure_online_loaded(norm_kind, bucket="songs", on_updated=on_online_updated)
        local_paths = self._scan_local_files(norm_kind, bucket="songs")
        cached_online, _ = self._read_disk_entries(norm_kind, "songs")
        online_entries = cached_online or []

        key = (norm_kind, "songs")
        with self._lock:
            online_loading = loading or (key in self._online_loading)
            online_error = "" if online_loading else self._online_error.get(key, "")

        merged = self._merge_items(norm_kind, local_paths, online_entries)
        tokens = norm_query.split()

        scored: list[tuple[tuple[int, int, str], SongSearchItem]] = []
        for item in merged:
            rank = self._rank_match(item, norm_query, tokens)
            if rank is not None:
                scored.append((rank, item))

        scored.sort(key=lambda pair: pair[0])
        top_items = [item for _, item in scored[: max(1, int(limit))]]
        return SearchSnapshot(
            items=top_items,
            online_loading=online_loading,
            online_error=online_error,
        )

    def check_file_existence(
        self,
        kind: str,
        bucket: str,
        filename: str,
        *,
        local_dir: Path | None | object = _UNSET,
    ) -> tuple[bool, bool]:
        """Return (exists_local, exists_online) using fast Local scan and disk-cached Online list."""
        norm_kind = self._normalize_kind(kind)
        norm_bucket = _normalize_bucket(bucket)
        cleaned = str(filename or "").strip()
        if not cleaned:
            return (False, False)

        ext = _KIND_EXT[norm_kind]
        target_name = cleaned if cleaned.lower().endswith(ext) else f"{cleaned}{ext}"
        target_stem = _normalize_stem_key(target_name)
        if not target_stem:
            return (False, False)

        exists_local = False
        if local_dir is _UNSET:
            local_files = self._scan_local_files(norm_kind, norm_bucket)
            exists_local = any(_normalize_stem_key(p.name) == target_stem for p in local_files)
        elif local_dir is not None:
            local_files = self._scan_dir_files(Path(local_dir), ext)
            exists_local = any(_normalize_stem_key(p.name) == target_stem for p in local_files)

        _, online_stems = self._read_disk_entries(norm_kind, norm_bucket)
        exists_online = target_stem in online_stems
        return (exists_local, exists_online)

    def resolve_song_file(self, item: SongSearchItem) -> Path:
        """Return a ready local Path for ``item`` (preferring Local, else downloading from Online)."""
        if item.local_path is not None and item.local_path.is_file():
            return item.local_path
        if item.online_entry is None:
            raise FileNotFoundError(f"Không tìm thấy file cho bài hát '{item.display_name}'.")
        with self._lock:
            client = self._build_client_locked()
        if client is None:
            raise RuntimeError("Chưa cấu hình đường dẫn Web App (URL) cho thư viện Online.")
        try:
            return client.download_file(item.online_entry)
        except Exception as exc:
            if is_deleted_online_error(exc):
                self.refresh_online_async(item.kind, bucket="songs")
            raise
