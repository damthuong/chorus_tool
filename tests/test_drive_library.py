"""Tests for core.drive_library using FakeAppsScriptServer over real HTTP."""

from __future__ import annotations

import unicodedata
from pathlib import Path

import pytest

import core.drive_library as drive_library
from core.drive_library import (
    DriveLibraryClient,
    get_drive_cache_root,
    normalize_search_text,
)
from tests.fake_apps_script_server import DEFAULT_THUMBNAIL_PNG, FakeAppsScriptServer


def test_normalize_search_text_vietnamese() -> None:
    assert normalize_search_text("Aba Cha Yêu Ơi.pptx") == "aba cha yeu oi.pptx"
    assert normalize_search_text("Bởi Ân Điển") == "boi an dien"
    assert normalize_search_text("Điệp khúc") == "diep khuc"


def test_ping_and_list_filters_strictly(tmp_path: Path) -> None:
    with FakeAppsScriptServer() as server:
        server.add_file("ppt", "Aba Cha Yêu Ơi.pptx", b"ppt-1")
        server.add_file("ppt", "Bởi Ân Điển.pptx", b"ppt-2")
        server.add_file("word", "Lời Nhạc 1.docx", b"word-1")
        server.add_raw_other_file("ppt", "ignored_manual.pdf", b"%PDF-1.4")
        server.add_raw_other_file("word", "notes.pdf", b"%PDF-1.4")

        client = DriveLibraryClient(server.url, cache_root=tmp_path / "cache")

        ping_res = client.ping()
        assert ping_res.ok is True
        assert ping_res.ppt_count == 2
        assert ping_res.word_count == 1

        ppt_files = client.list_files("ppt")
        assert [f.name for f in ppt_files] == ["Aba Cha Yêu Ơi.pptx", "Bởi Ân Điển.pptx"]
        assert all(f.kind == "ppt" for f in ppt_files)

        word_files = client.list_files("word")
        assert [f.name for f in word_files] == ["Lời Nhạc 1.docx"]
        assert all(f.kind == "word" for f in word_files)

        # Verify accent-insensitive search on real listed entries
        found = client.search_files(ppt_files, "boi an dien")
        assert [f.name for f in found] == ["Bởi Ân Điển.pptx"]


def test_download_uses_cache_on_same_modified_time_and_refreshes_on_change(tmp_path: Path) -> None:
    with FakeAppsScriptServer() as server:
        file_id = server.add_file(
            "ppt",
            "Ca Ngợi Chúa.pptx",
            b"version-1-bytes",
            modified_time="2026-01-01T10:00:00Z",
        )
        client = DriveLibraryClient(server.url, cache_root=tmp_path / "cache")

        entry_v1 = client.list_files("ppt")[0]
        path1 = client.download_file(entry_v1)
        assert path1.is_file()
        assert path1.read_bytes() == b"version-1-bytes"
        assert server.download_hits == 1

        # Second download with identical modified_time must serve from cache
        path2 = client.download_file(entry_v1)
        assert path2 == path1
        assert path2.read_bytes() == b"version-1-bytes"
        assert server.download_hits == 1

        # Update file on server with new modified_time -> cache must refresh
        server.update_file(
            file_id,
            b"version-2-updated-bytes",
            modified_time="2026-01-02T12:00:00Z",
        )
        entry_v2 = client.list_files("ppt")[0]
        path3 = client.download_file(entry_v2)
        assert path3.is_file()
        assert path3.read_bytes() == b"version-2-updated-bytes"
        assert server.download_hits == 2


def test_private_mode_falls_back_to_script_download_and_thumbnail(tmp_path: Path) -> None:
    with FakeAppsScriptServer(private_mode=True) as server:
        server.add_file(
            "ppt",
            "Điệp Khúc Riêng Tư.pptx",
            b"private-ppt-content",
            modified_time="2026-02-01T08:00:00Z",
            thumbnail_bytes=DEFAULT_THUMBNAIL_PNG,
        )
        client = DriveLibraryClient(server.url, cache_root=tmp_path / "cache")

        entry = client.list_files("ppt")[0]

        downloaded = client.download_file(entry)
        assert downloaded.is_file()
        assert downloaded.read_bytes() == b"private-ppt-content"
        assert server.download_fallback_hits == 1

        thumb_path = client.get_thumbnail_path(entry)
        assert thumb_path is not None
        assert thumb_path.is_file()
        assert thumb_path.read_bytes().startswith(b"\x89PNG\r\n\x1a\n")
        assert server.thumbnail_fallback_hits == 1

        # Subsequent thumbnail fetch should hit local cache
        thumb_path_cached = client.get_thumbnail_path(entry)
        assert thumb_path_cached == thumb_path
        assert server.thumbnail_fallback_hits == 1


def test_upload_checks_pin_duplicate_nfd_and_evicts_old_cache_on_overwrite(tmp_path: Path) -> None:
    nfc_name = unicodedata.normalize("NFC", "Bởi Ân Điển.pptx")
    nfd_name = unicodedata.normalize("NFD", "Bởi Ân Điển.pptx")
    assert nfc_name != nfd_name

    with FakeAppsScriptServer(pin="246810") as server:
        old_id = server.add_file(
            "ppt",
            nfc_name,
            b"old-server-content",
            modified_time="2026-03-01T09:00:00Z",
        )
        cache_root = tmp_path / "cache"

        # Pre-populate cache with the old file
        reader_client = DriveLibraryClient(server.url, pin="wrong-pin", cache_root=cache_root)
        old_entry = reader_client.list_files("ppt")[0]
        old_cached_path = reader_client.download_file(old_entry)
        assert old_cached_path.is_file()
        assert old_cached_path.read_bytes() == b"old-server-content"

        local_upload = tmp_path / "upload_source.pptx"
        local_upload.write_bytes(b"new-overwritten-content")

        # 1. Invalid PIN
        res_bad_pin = reader_client.upload_file("ppt", local_upload, filename=nfd_name, overwrite=False)
        assert res_bad_pin.ok is False
        assert res_bad_pin.status == "invalid_pin"

        # 2. Valid PIN, NFD filename matching NFC existing file with overwrite=False -> exists
        writer_client = DriveLibraryClient(server.url, pin="246810", cache_root=cache_root)
        res_exists = writer_client.upload_file("ppt", local_upload, filename=nfd_name, overwrite=False)
        assert res_exists.ok is False
        assert res_exists.status == "exists"
        assert res_exists.existing_entry is not None
        assert res_exists.existing_entry.id == old_id

        # 3. Valid PIN with overwrite=True -> uploaded, file_id rotates, old cache evicted
        res_overwrite = writer_client.upload_file("ppt", local_upload, filename=nfd_name, overwrite=True)
        assert res_overwrite.ok is True
        assert res_overwrite.status == "uploaded"
        assert res_overwrite.file_entry is not None
        assert res_overwrite.file_entry.id != old_id
        assert not old_cached_path.exists()

        # Subsequent download returns the new bytes
        refreshed_entries = writer_client.list_files("ppt")
        assert len(refreshed_entries) == 1
        assert refreshed_entries[0].id == res_overwrite.file_entry.id
        new_cached_path = writer_client.download_file(refreshed_entries[0])
        assert new_cached_path.is_file()
        assert new_cached_path.read_bytes() == b"new-overwritten-content"


def test_upload_rejects_file_over_25mb(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(drive_library, "MAX_UPLOAD_BYTES", 1024)
    oversized = tmp_path / "huge.pptx"
    oversized.write_bytes(b"x" * 2048)

    with FakeAppsScriptServer(pin="123456") as server:
        client = DriveLibraryClient(server.url, pin="123456", cache_root=tmp_path / "cache")
        res = client.upload_file("ppt", oversized)
        assert res.ok is False
        assert res.status == "too_large"
        assert "vượt quá" in res.message.lower()
        assert server.upload_requests == 0


def test_download_files_parallel_preserves_order(tmp_path: Path) -> None:
    with FakeAppsScriptServer() as server:
        server.add_file("word", "A.docx", b"doc-A")
        server.add_file("word", "B.docx", b"doc-B")
        server.add_file("word", "C.docx", b"doc-C")

        client = DriveLibraryClient(server.url, cache_root=tmp_path / "cache")
        entries = client.list_files("word")
        paths = client.download_files_parallel(entries, max_workers=3)

        assert [p.read_bytes() for p in paths] == [b"doc-A", b"doc-B", b"doc-C"]


def test_get_drive_cache_root_respects_env(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    custom = tmp_path / "custom_cache"
    monkeypatch.setenv("TOOL_SLIDE_DRIVE_CACHE_DIR", str(custom))
    assert get_drive_cache_root() == custom


def test_no_duplicate_fallback_when_url_is_already_script_endpoint(tmp_path: Path) -> None:
    with FakeAppsScriptServer() as server:
        client = DriveLibraryClient(server.url, cache_root=tmp_path / "cache")
        seen_urls: list[str] = []
        orig_open = client._open_url

        def _counting_open(req):
            seen_urls.append(req.full_url)
            return orig_open(req)

        client._open_url = _counting_open  # type: ignore[method-assign]
        missing_entry = drive_library.OnlineFileEntry(
            id="nonexistent_id",
            name="Missing.pptx",
            kind="ppt",
            size=10,
            modified_time="2026-01-01T00:00:00Z",
            download_url=f"{server.url}?action=download&id=nonexistent_id",
            thumbnail_url=f"{server.url}?action=thumbnail&id=nonexistent_id",
        )
        with pytest.raises(RuntimeError):
            client.download_file(missing_entry)
        assert len(seen_urls) == 1

        seen_urls.clear()
        thumb = client.get_thumbnail_path(missing_entry)
        assert thumb is None
        assert len(seen_urls) == 1


def test_drive_library_separates_songs_and_list_buckets_without_collision(tmp_path: Path) -> None:
    with FakeAppsScriptServer(pin="123456") as server:
        server.add_file("word", "Shared.docx", b"word-songs-v1", bucket="songs")
        server.add_file("word", "Shared.docx", b"word-list-v1", bucket="list")
        server.add_file("ppt", "Slide.pptx", b"ppt-songs-v1", bucket="songs")

        client = DriveLibraryClient(server.url, pin="123456", cache_root=tmp_path / "cache")

        ping_res = client.ping()
        assert ping_res.ok is True
        assert ping_res.word_count == 2
        assert ping_res.ppt_count == 1

        word_songs = client.list_files("word", bucket="songs")
        word_list = client.list_files("word", bucket="list")
        assert [e.name for e in word_songs] == ["Shared.docx"]
        assert word_songs[0].bucket == "songs"
        assert [e.name for e in word_list] == ["Shared.docx"]
        assert word_list[0].bucket == "list"

        # Cache paths must be namespaced by (kind, bucket) and never collide
        cached_song = client.download_file(word_songs[0])
        cached_list = client.download_file(word_list[0])
        assert cached_song != cached_list
        assert cached_song.read_bytes() == b"word-songs-v1"
        assert cached_list.read_bytes() == b"word-list-v1"

        # Upload same filename to list bucket must not collide with songs bucket, and overwriting list must not evict songs cache
        local_new_list = tmp_path / "Shared.docx"
        local_new_list.write_bytes(b"word-list-v2")
        res_exists = client.upload_file("word", local_new_list, filename="Shared.docx", bucket="list", overwrite=False)
        assert res_exists.ok is False
        assert res_exists.status == "exists"

        res_overwrite = client.upload_file("word", local_new_list, filename="Shared.docx", bucket="list", overwrite=True)
        assert res_overwrite.ok is True
        assert res_overwrite.file_entry is not None
        assert res_overwrite.file_entry.bucket == "list"
        assert cached_song.is_file()
        assert cached_song.read_bytes() == b"word-songs-v1"
        assert not cached_list.exists()

        # Upload a brand new file with same name as ppt/songs into ppt/list -> succeeds with overwrite=False
        local_ppt = tmp_path / "Slide.pptx"
        local_ppt.write_bytes(b"ppt-list-v1")
        res_ppt_list = client.upload_file("ppt", local_ppt, filename="Slide.pptx", bucket="list", overwrite=False)
        assert res_ppt_list.ok is True
        assert [e.name for e in client.list_files("ppt", bucket="songs")] == ["Slide.pptx"]
        assert [e.name for e in client.list_files("ppt", bucket="list")] == ["Slide.pptx"]


def test_upload_uses_separate_upload_timeout_from_general_timeout(tmp_path: Path) -> None:
    local_file = tmp_path / "SlowUpload.docx"
    local_file.write_bytes(b"docx-content")

    with FakeAppsScriptServer(pin="123456", upload_delay=0.5, ping_delay=0.5) as server:
        # Short general timeout (0.15s) fails ping, but generous upload_timeout (2.0s) succeeds upload
        client_long_upload = DriveLibraryClient(
            server.url,
            pin="123456",
            cache_root=tmp_path / "cache1",
            timeout=0.15,
            upload_timeout=2.0,
        )
        ping_res = client_long_upload.ping()
        assert ping_res.ok is False

        upload_res = client_long_upload.upload_file("word", local_file, overwrite=True)
        assert upload_res.ok is True
        assert upload_res.status == "uploaded"

        # Generous general timeout (2.0s) succeeds ping, but short upload_timeout (0.15s) fails upload
        client_short_upload = DriveLibraryClient(
            server.url,
            pin="123456",
            cache_root=tmp_path / "cache2",
            timeout=2.0,
            upload_timeout=0.15,
        )
        ping_ok = client_short_upload.ping()
        assert ping_ok.ok is True

        upload_timeout_res = client_short_upload.upload_file("word", local_file, overwrite=True)
        assert upload_timeout_res.ok is False
        assert upload_timeout_res.status == "error"


def test_upload_handles_rate_limited_response_from_server(tmp_path: Path) -> None:
    local_file = tmp_path / "RateLimit.pptx"
    local_file.write_bytes(b"pptx-content")

    with FakeAppsScriptServer(pin="999999", max_pin_failures=2) as server:
        bad_client = DriveLibraryClient(server.url, pin="wrong", cache_root=tmp_path / "cache")

        r1 = bad_client.upload_file("ppt", local_file)
        assert r1.ok is False
        assert r1.status == "invalid_pin"

        r2 = bad_client.upload_file("ppt", local_file)
        assert r2.ok is False
        assert r2.status == "invalid_pin"

        r3 = bad_client.upload_file("ppt", local_file)
        assert r3.ok is False
        assert r3.status == "rate_limited"
        assert "15 phút" in r3.message


def test_verify_pin_statuses_and_pin_not_configured_upload(tmp_path: Path) -> None:
    local_file = tmp_path / "NoPin.docx"
    local_file.write_bytes(b"docx-content")

    with FakeAppsScriptServer(pin="secret2026", max_pin_failures=2) as server:
        empty_client = DriveLibraryClient(server.url, pin="", cache_root=tmp_path / "c1")
        empty_res = empty_client.verify_pin()
        assert empty_res.ok is False
        assert empty_res.status == "empty"

        ok_client = DriveLibraryClient(server.url, pin="secret2026", cache_root=tmp_path / "c2")
        ok_res = ok_client.verify_pin()
        assert ok_res.ok is True
        assert ok_res.status == "ok"

        wrong_client = DriveLibraryClient(server.url, pin="bad", cache_root=tmp_path / "c3")
        w1 = wrong_client.verify_pin()
        assert w1.ok is False
        assert w1.status == "invalid_pin"

        w2 = wrong_client.verify_pin()
        assert w2.ok is False
        assert w2.status == "invalid_pin"

        w3 = wrong_client.verify_pin()
        assert w3.ok is False
        assert w3.status == "rate_limited"

    with FakeAppsScriptServer(pin_not_configured=True) as server:
        client = DriveLibraryClient(server.url, pin="anything", cache_root=tmp_path / "c4")
        pin_res = client.verify_pin()
        assert pin_res.ok is False
        assert pin_res.status == "pin_not_configured"
        assert "WRITE_PIN" in pin_res.message

        up_res = client.upload_file("word", local_file)
        assert up_res.ok is False
        assert up_res.status == "pin_not_configured"

    with FakeAppsScriptServer(pin="secret2026", support_verify_pin=False) as server:
        legacy_client = DriveLibraryClient(server.url, pin="secret2026", cache_root=tmp_path / "c5")
        legacy_res = legacy_client.verify_pin()
        assert legacy_res.ok is False
        assert legacy_res.status == "unsupported"


def test_pin_rate_limit_is_isolated_per_client_id(tmp_path: Path) -> None:
    local_file = tmp_path / "MachineB.docx"
    local_file.write_bytes(b"docx-from-machine-b")

    with FakeAppsScriptServer(pin="secret2026", max_pin_failures=2) as server:
        machine_a = DriveLibraryClient(
            server.url,
            pin="wrong-pin",
            cache_root=tmp_path / "cache_a",
            client_id="machine_alpha_001",
        )
        machine_b = DriveLibraryClient(
            server.url,
            pin="secret2026",
            cache_root=tmp_path / "cache_b",
            client_id="machine_beta_002",
        )

        # Machine A exhausts its own 2-attempt limit
        assert machine_a.verify_pin().status == "invalid_pin"
        assert machine_a.verify_pin().status == "invalid_pin"
        locked_res = machine_a.verify_pin()
        assert locked_res.ok is False
        assert locked_res.status == "rate_limited"

        # Machine B with a different client_id must remain completely unaffected
        b_verify = machine_b.verify_pin()
        assert b_verify.ok is True
        assert b_verify.status == "ok"

        b_upload = machine_b.upload_file("word", local_file)
        assert b_upload.ok is True
        assert b_upload.status == "uploaded"
