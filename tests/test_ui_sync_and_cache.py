"""Real E2E tests for Disk List Cache, OnlineLibraryDialog optimization, Pill Drag,
Unified 3-Tab Top/Search/Bottom Bars, and Live Local/Online Existence Badge."""

from __future__ import annotations

import socket
import threading
import time
import unicodedata
from pathlib import Path

from core.drive_library import DriveLibraryClient, OnlineFileEntry
from core.word_exporter import SongInput, export_songs_to_word
from tests.fake_apps_script_server import FakeAppsScriptServer


def _make_docx_bytes(tmp_path: Path, title: str, lyrics: str) -> bytes:
    out = tmp_path / f"_tmp_{abs(hash((title, lyrics)))}.docx"
    export_songs_to_word([SongInput(title=title, raw_text=lyrics)], out)
    return out.read_bytes()


def _pick_closed_local_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return int(sock.getsockname()[1])


# ---------------------------------------------------------------------------
# Task 1: Disk list cache & SongSearchIndex existence / deleted-file tests
# ---------------------------------------------------------------------------


def test_disk_list_cache_persists_across_instances_with_zero_network_hits(tmp_path: Path) -> None:
    from core.song_search import SongSearchIndex

    worship = tmp_path / "Worship"
    (worship / "Word" / "Songs").mkdir(parents=True)
    cache_root = tmp_path / "drive_cache"

    with FakeAppsScriptServer() as server:
        server.add_file("word", "Ngợi Khen Cha.docx", _make_docx_bytes(tmp_path, "Ngợi Khen Cha", "Lời 1"), bucket="songs")
        client1 = DriveLibraryClient(server.url, cache_root=cache_root)
        assert client1.get_cached_list("word", bucket="songs") is None

        fetched = client1.list_files("word", bucket="songs")
        assert len(fetched) == 1
        assert server.list_hits == 1

        # Simulate restarting the app with brand-new instances pointing to the same disk cache
        client2 = DriveLibraryClient(server.url, cache_root=cache_root)
        cached = client2.get_cached_list("word", bucket="songs")
        assert cached is not None
        assert [e.name for e in cached] == ["Ngợi Khen Cha.docx"]
        assert server.list_hits == 1

        index2 = SongSearchIndex(worship_root=worship, online_url=server.url, cache_root=cache_root)
        snap = index2.search("word", "ngoi khen")
        assert [it.display_name for it in snap.items] == ["Ngợi Khen Cha"]
        assert snap.online_loading is False
        assert server.list_hits == 1

        # Different URL must NOT see the previous URL's disk cache
        other_client = DriveLibraryClient("http://127.0.0.1:9/other", cache_root=cache_root)
        assert other_client.get_cached_list("word", bucket="songs") is None


def test_disk_list_cache_distinguishes_empty_list_vs_missing_and_corrupt(tmp_path: Path) -> None:
    cache_root = tmp_path / "drive_cache"
    with FakeAppsScriptServer() as server:
        client = DriveLibraryClient(server.url, cache_root=cache_root)
        # Empty bucket on server -> valid empty list cached on disk ([] != None)
        assert client.list_files("word", bucket="list") == []
        assert server.list_hits == 1

        cached_empty = client.get_cached_list("word", bucket="list")
        assert cached_empty == []
        assert server.list_hits == 1

        # Corrupt JSON on disk -> returns None cleanly without crashing
        cache_file = cache_root / "list_cache_word_list.json"
        assert cache_file.is_file()
        cache_file.write_text("{corrupt json", encoding="utf-8")
        assert client.get_cached_list("word", bucket="list") is None


def test_upsert_cached_entry_updates_disk_cache_without_network_query(tmp_path: Path) -> None:
    cache_root = tmp_path / "drive_cache"
    with FakeAppsScriptServer() as server:
        client = DriveLibraryClient(server.url, cache_root=cache_root)
        # No cache yet -> upsert returns False (never creates a partial 1-item cache)
        entry = OnlineFileEntry(
            id="file_new",
            name="Bài Mới.docx",
            kind="word",
            size=123,
            modified_time="2026-12-29T00:00:00Z",
            download_url="",
            thumbnail_url="",
            bucket="songs",
        )
        assert client.upsert_cached_entry(entry) is False
        assert client.get_cached_list("word", bucket="songs") is None

        # Populate valid cache first, then upsert
        client.list_files("word", bucket="songs")
        hits_before = server.list_hits
        assert client.upsert_cached_entry(entry) is True
        cached = client.get_cached_list("word", bucket="songs")
        assert cached is not None
        assert [e.name for e in cached] == ["Bài Mới.docx"]
        assert server.list_hits == hits_before


def test_deleted_online_file_triggers_single_background_refresh(tmp_path: Path) -> None:
    from core.song_search import SongSearchIndex

    worship = tmp_path / "Worship"
    (worship / "Word" / "Songs").mkdir(parents=True)
    cache_root = tmp_path / "drive_cache"

    with FakeAppsScriptServer() as server:
        fid = server.add_file("word", "Bài Đã Xóa.docx", _make_docx_bytes(tmp_path, "Bài Đã Xóa", "Lời"), bucket="songs")
        client = DriveLibraryClient(server.url, cache_root=cache_root)
        client.list_files("word", bucket="songs")
        assert server.list_hits == 1

        # Delete the file on Drive behind the app's back
        server.delete_file(fid)

        index = SongSearchIndex(worship_root=worship, online_url=server.url, cache_root=cache_root)
        snap = index.search("word", "da xoa")
        assert len(snap.items) == 1
        item = snap.items[0]

        import pytest
        with pytest.raises(RuntimeError):
            index.resolve_song_file(item)

        # Wait for the single background refresh triggered by the deleted-file error
        deadline = time.monotonic() + 5.0
        while time.monotonic() < deadline:
            if server.list_hits >= 2 and not index.search("word", "da xoa").items:
                break
            time.sleep(0.02)
        assert server.list_hits == 2
        assert index.search("word", "da xoa").items == []


def test_check_file_existence_all_four_states_and_unicode_normalization(tmp_path: Path) -> None:
    from core.song_search import SongSearchIndex

    worship = tmp_path / "Worship"
    word_songs = worship / "Word" / "Songs"
    word_songs.mkdir(parents=True)
    cache_root = tmp_path / "drive_cache"

    # Write Local files (one with NFD Vietnamese name)
    (word_songs / "Chỉ Local.docx").write_bytes(_make_docx_bytes(tmp_path, "Chỉ Local", "Lời"))
    (word_songs / unicodedata.normalize("NFD", "Hòa Bình.docx")).write_bytes(
        _make_docx_bytes(tmp_path, "Hòa Bình", "Lời")
    )

    with FakeAppsScriptServer() as server:
        server.add_file("word", "Chỉ Online.docx", _make_docx_bytes(tmp_path, "Chỉ Online", "Lời"), bucket="songs")
        server.add_file(
            "word",
            unicodedata.normalize("NFC", "Hòa Bình.docx"),
            _make_docx_bytes(tmp_path, "Hòa Bình", "Lời"),
            bucket="songs",
        )
        DriveLibraryClient(server.url, cache_root=cache_root).list_files("word", bucket="songs")

        index = SongSearchIndex(worship_root=worship, online_url=server.url, cache_root=cache_root)
        assert index.check_file_existence("word", "songs", "Chưa Có") == (False, False)
        assert index.check_file_existence("word", "songs", "chỉ local") == (True, False)
        assert index.check_file_existence("word", "songs", "Chỉ Online.docx") == (False, True)
        assert index.check_file_existence("word", "songs", "Hòa Bình") == (True, True)
        assert index.check_file_existence("word", "songs", "") == (False, False)
        assert index.check_file_existence("word", "songs", "Chỉ Online", local_dir=None) == (False, True)


def test_offline_search_does_not_loop_network_requests(tmp_path: Path) -> None:
    from core.song_search import SongSearchIndex

    worship = tmp_path / "Worship"
    (worship / "Word" / "Songs").mkdir(parents=True)
    port = _pick_closed_local_port()
    done = threading.Event()
    index = SongSearchIndex(
        worship_root=worship,
        online_url=f"http://127.0.0.1:{port}/exec",
        cache_root=tmp_path / "cache",
        online_timeout=1.0,
    )
    index.search("word", "a", on_online_updated=done.set)
    assert done.wait(timeout=4.0)

    # Subsequent keystrokes during cooldown must NOT start new loading threads
    snap2 = index.search("word", "ab")
    assert snap2.online_loading is False
    assert snap2.online_error != ""


# ---------------------------------------------------------------------------
# Task 2: OnlineLibraryDialog disk cache, manual refresh & fast light rows
# ---------------------------------------------------------------------------


def test_online_dialog_reuses_disk_cache_and_refreshes_only_on_manual_click(tmp_path: Path) -> None:
    import customtkinter as ctk
    from tests.conftest import pump_until
    from ui.online_library_dialog import BUCKET_LABEL_LIST, BUCKET_LABEL_SONGS, OnlineLibraryDialog

    cache_root = tmp_path / "drive_cache"
    with FakeAppsScriptServer() as server:
        fid1 = server.add_file("word", "Bài Một.docx", _make_docx_bytes(tmp_path, "Bài Một", "Lời 1"), bucket="songs")
        server.add_file("word", "Tập Hợp.docx", _make_docx_bytes(tmp_path, "Tập Hợp", "Lời 2"), bucket="list")
        client = DriveLibraryClient(server.url, cache_root=cache_root)

        root = ctk.CTk()
        root.withdraw()
        try:
            # First open: no disk cache yet -> fetches songs once (list_hits = 1)
            dlg1 = OnlineLibraryDialog(root, kind="word", client=client, on_confirm=lambda _p: None, bucket="songs")
            pump_until(root, lambda: len(dlg1._row_widgets) == 1)
            assert server.list_hits == 1

            # Switch to List bucket -> fetches list once (list_hits = 2)
            dlg1.seg_bucket.set(BUCKET_LABEL_LIST)
            dlg1._on_bucket_changed(BUCKET_LABEL_LIST)
            pump_until(root, lambda: len(dlg1._row_widgets) == 1 and dlg1._row_widgets[0]["entry"].name == "Tập Hợp.docx")
            assert server.list_hits == 2

            # Switch back to Songs -> reads disk cache (list_hits stays 2!)
            dlg1.seg_bucket.set(BUCKET_LABEL_SONGS)
            dlg1._on_bucket_changed(BUCKET_LABEL_SONGS)
            pump_until(root, lambda: len(dlg1._row_widgets) == 1 and dlg1._row_widgets[0]["entry"].name == "Bài Một.docx")
            assert server.list_hits == 2
            dlg1.destroy()

            # Reopen dialog -> reads disk cache immediately (list_hits still 2!)
            dlg2 = OnlineLibraryDialog(root, kind="word", client=client, on_confirm=lambda _p: None, bucket="songs")
            pump_until(root, lambda: len(dlg2._row_widgets) == 1)
            assert server.list_hits == 2

            # Delete file on server, click Refresh -> calls network (list_hits = 3) and removes deleted song
            server.delete_file(fid1)
            dlg2.btn_refresh.invoke()
            pump_until(root, lambda: server.list_hits == 3 and len(dlg2._row_widgets) == 0)
            dlg2.destroy()
        finally:
            root.destroy()


def test_online_dialog_renders_150_rows_fast_and_supports_three_themes(tmp_path: Path) -> None:
    import customtkinter as ctk
    from tests.conftest import pump_until
    from ui import theme
    from ui.online_library_dialog import OnlineLibraryDialog

    cache_root = tmp_path / "drive_cache"
    with FakeAppsScriptServer() as server:
        dummy_bytes = b"PK\x03\x04dummy"
        for idx in range(150):
            server.add_file("ppt", f"Bài Hát Số {idx:03d}.pptx", dummy_bytes, bucket="songs")
        client = DriveLibraryClient(server.url, cache_root=cache_root)
        client.list_files("ppt", bucket="songs")

        root = ctk.CTk()
        root.withdraw()
        try:
            dlg = OnlineLibraryDialog(root, kind="ppt", client=client, on_confirm=lambda _p: None, bucket="songs")
            pump_until(root, lambda: len(dlg._row_widgets) == 150)

            t0 = time.perf_counter()
            dlg._apply_filter()
            root.update_idletasks()
            elapsed = time.perf_counter() - t0
            assert elapsed < 1.2, f"Rendering 150 rows took too long: {elapsed:.2f}s"

            for theme_id in ("dark_blue", "dark_indigo", "light_blue"):
                theme.apply_theme(theme_id)
                dlg.apply_theme()
                root.update()
            dlg.destroy()
        finally:
            theme.apply_theme("light_blue")
            root.destroy()


# ---------------------------------------------------------------------------
# Tasks 3-7: Pill Drag, Unified 3-Tab Bars, Collapsible Typography & Save Badge
# ---------------------------------------------------------------------------


def test_tab1_and_tab2_horizontal_pill_drag_swaps_songs_and_preserves_edits(tmp_path: Path) -> None:
    from core.user_settings import UserSettings
    from tests.conftest import make_test_app
    from ui.app import TAB_SLIDE

    worship = tmp_path / "Worship"
    (worship / "Word" / "Songs").mkdir(parents=True)
    app = make_test_app(UserSettings(worship_root_dir=str(worship)))
    try:
        app.song_search_index.configure(online_url="")
        # Tab 1: removed legacy buttons
        t1 = app.chord_tab
        assert not hasattr(t1, "btn_import_docx")
        assert not hasattr(t1, "btn_song_up")
        assert not hasattr(t1, "btn_song_down")
        assert not hasattr(t1, "seg_export_mode")

        t1.songs[0].title = "Bài Một"
        t1.songs[0].raw_text = "Lời một"
        t1._load_song_into_fields(0)
        t1._add_song()
        t1.songs[1].title = "Bài Hai"
        t1.songs[1].raw_text = "Lời hai"
        t1._load_song_into_fields(1)
        app.update()

        # Simulate horizontal drag of pill 0 onto pill 1 via controller
        p0, p1 = t1._song_pills[0], t1._song_pills[1]
        x0 = p0.winfo_rootx() + 10
        x1 = p1.winfo_rootx() + p1.winfo_width() // 2
        ev_press = type("Ev", (), {"x_root": x0})()
        ev_move = type("Ev", (), {"x_root": x1})()
        t1._pill_drag._on_press(p0, ev_press)
        t1._pill_drag._on_motion(p0, ev_move)
        assert t1._pill_drag._drag_active is True
        t1._pill_drag._on_release(p0, ev_move)
        app.update()

        assert [s.title for s in t1.songs] == ["Bài Hai", "Bài Một"]
        assert t1.songs[0].raw_text == "Lời hai"
        assert t1.songs[1].raw_text == "Lời một"
        assert t1._pill_drag._drag_ghost is None

        # Tab 2: horizontal drag also swaps songs cleanly
        app._switch_tab(TAB_SLIDE)
        t2 = app.slide_tab
        assert t2 is not None
        assert not hasattr(t2, "opt_lines_mode")
        assert not hasattr(t2, "chk_include_title")
        assert not hasattr(t2, "chk_hide_structure")

        t2.songs[0].title = "Slide A"
        t2._load_song_into_fields(0)
        t2._add_song()
        t2.songs[1].title = "Slide B"
        t2._load_song_into_fields(1)
        app.update()

        sp0, sp1 = t2._song_pills[0], t2._song_pills[1]
        sx0 = sp0.winfo_rootx() + 10
        sx1 = sp1.winfo_rootx() + sp1.winfo_width() // 2
        t2._pill_drag._on_press(sp0, type("Ev", (), {"x_root": sx0})())
        t2._pill_drag._on_motion(sp0, type("Ev", (), {"x_root": sx1})())
        t2._pill_drag._on_release(sp0, type("Ev", (), {"x_root": sx1})())
        app.update()

        assert [s.title for s in t2.songs] == ["Slide B", "Slide A"]
    finally:
        app.destroy()


def test_collapsible_typography_and_uniform_bar_heights_at_minsize_980x640(tmp_path: Path) -> None:
    from core.user_settings import UserSettings
    from tests.conftest import make_test_app
    from ui.app import TAB_MERGE, TAB_SLIDE, TAB_WORD

    worship = tmp_path / "Worship"
    (worship / "Word" / "Songs").mkdir(parents=True)
    app = make_test_app(UserSettings(worship_root_dir=str(worship)))
    try:
        app.song_search_index.configure(online_url="")
        app.geometry("980x640")
        app.update()

        # Tab 1: typography row collapsed by default, toggles cleanly
        t1 = app.chord_tab
        assert not t1._typo_row.winfo_ismapped()
        h1_bar1 = t1._song_bar.winfo_height()
        h1_bar2 = t1._cfg_bar.winfo_height()
        h1_bot = t1._bottom_bar.winfo_height()
        assert int(t1.entry_title.cget("height")) == 34

        t1.btn_toggle_typo.invoke()
        app.update()
        assert t1._typo_row.winfo_ismapped()
        assert "▴" in t1.btn_toggle_typo.cget("text")
        t1.btn_toggle_typo.invoke()
        app.update()
        assert not t1._typo_row.winfo_ismapped()

        # Tab 2: typography row collapsed by default, matches Tab 1 heights
        app._switch_tab(TAB_SLIDE)
        app.update()
        t2 = app.slide_tab
        assert t2 is not None
        assert not t2._typo_row.winfo_ismapped()
        h2_bar1 = t2._song_bar.winfo_height()
        h2_bar2 = t2._cfg_bar.winfo_height()
        h2_bot = t2._bottom_bar.winfo_height()
        assert int(t2.entry_title.cget("height")) == 34

        t2.btn_toggle_typo.invoke()
        app.update()
        assert t2._typo_row.winfo_ismapped()
        t2.btn_toggle_typo.invoke()
        app.update()
        assert not t2._typo_row.winfo_ismapped()

        # Tab 3: separate search bar matches Tab 1 & Tab 2 heights
        app._switch_tab(TAB_MERGE)
        app.update()
        t3 = app.ppt_tab
        assert t3 is not None
        h3_bar1 = t3._top_bar.winfo_height()
        h3_bar2 = t3._search_bar.winfo_height()
        h3_bot = t3._bottom_bar.winfo_height()
        assert int(t3.entry_quick_search.cget("height")) == 34

        # Bar 1, Bar 2, and Bottom Bar heights are uniform across all 3 tabs
        assert abs(h1_bar1 - h2_bar1) <= 2 and abs(h2_bar1 - h3_bar1) <= 2
        assert abs(h1_bar2 - h2_bar2) <= 2 and abs(h2_bar2 - h3_bar2) <= 2
        assert abs(h1_bot - h2_bot) <= 6 and abs(h2_bot - h3_bot) <= 6

        # At 980x640, bottom status region remains readable (>= 150px wide)
        app._switch_tab(TAB_WORD)
        app.update()
        assert t1.lbl_word_status.winfo_width() >= 150
    finally:
        app.destroy()


def test_existence_badge_and_tab1_split_export_buttons(tmp_path: Path) -> None:
    from core.user_settings import UserSettings
    from tests.conftest import make_test_app
    from ui.app import TAB_MERGE, TAB_SLIDE

    worship = tmp_path / "Worship"
    word_songs = worship / "Word" / "Songs"
    word_list = worship / "Word" / "List"
    ppt_songs = worship / "Powerpoint" / "Songs"
    ppt_list = worship / "Powerpoint" / "List"
    for d in (word_songs, word_list, ppt_songs, ppt_list):
        d.mkdir(parents=True)

    (word_songs / "Bài Local.docx").write_bytes(_make_docx_bytes(tmp_path, "Bài Local", "Lời"))
    (word_songs / "Bài Cả Hai.docx").write_bytes(_make_docx_bytes(tmp_path, "Bài Cả Hai", "Lời"))
    (ppt_songs / "Slide Local.pptx").write_bytes(b"PK\x03\x04local")
    (ppt_list / "Ghep Local.pptx").write_bytes(b"PK\x03\x04list")

    cache_root = tmp_path / "drive_cache"
    with FakeAppsScriptServer() as server:
        server.add_file("word", "Bài Online.docx", _make_docx_bytes(tmp_path, "Bài Online", "Lời"), bucket="songs")
        server.add_file("word", "Bài Cả Hai.docx", _make_docx_bytes(tmp_path, "Bài Cả Hai", "Lời"), bucket="songs")
        server.add_file("ppt", "Slide Online.pptx", b"PK\x03\x04online", bucket="songs")
        server.add_file("ppt", "Ghep Online.pptx", b"PK\x03\x04olist", bucket="list")

        client = DriveLibraryClient(server.url, cache_root=cache_root)
        for kind in ("word", "ppt"):
            for bucket in ("songs", "list"):
                client.list_files(kind, bucket=bucket)

        app = make_test_app(UserSettings(worship_root_dir=str(worship), online_library_url=server.url))
        try:
            app.song_search_index.configure(cache_root=cache_root)

            # Tab 1: 1 song -> single export button + live 4-state badge
            t1 = app.chord_tab
            assert not t1.btn_export_individual.winfo_manager()
            for fname, expected_badge in (
                ("Chưa Tồn Tại", "Chưa có"),
                ("Bài Local", "Đã có: Local"),
                ("Bài Online", "Đã có: Online"),
                ("Bài Cả Hai", "Đã có: Cả 2"),
            ):
                t1.entry_word_name.delete(0, "end")
                t1.entry_word_name.insert(0, fname)
                t1.refresh_existence_badge()
                assert t1.lbl_exists_badge.cget("text") == expected_badge

            # Add 2nd song -> shows both "Lưu từng bài" and "Ghép 1 file"
            t1.songs[0].title = "Bài A"
            t1.songs[0].raw_text = "Lời A"
            t1.songs[0].custom_filename = ""
            t1._load_song_into_fields(0)
            t1._add_song()
            t1.songs[1].title = "Bài B"
            t1.songs[1].raw_text = "Lời B"
            t1._load_song_into_fields(1)
            app.update()
            assert bool(t1.btn_export_individual.winfo_manager())
            assert t1.btn_export_word.cget("text") == "Ghép 1 file"

            # Clicking "Lưu từng bài" writes 2 files to Word/Songs
            t1.btn_export_individual.invoke()
            assert (word_songs / "Bài A.docx").is_file()
            assert (word_songs / "Bài B.docx").is_file()

            # Clicking "Ghép 1 file" writes 1 merged file to Word/List
            t1.entry_word_name.delete(0, "end")
            t1.entry_word_name.insert(0, "Tuyen_Tap_Moi")
            t1.btn_export_word.invoke()
            assert (word_list / "Tuyen_Tap_Moi.docx").is_file()
            assert t1.lbl_exists_badge.cget("text") == "Đã có: Local"

            # Tab 2: badge checks Powerpoint/Songs
            app._switch_tab(TAB_SLIDE)
            t2 = app.slide_tab
            assert t2 is not None
            for fname, expected_badge in (
                ("Slide Local", "Đã có: Local"),
                ("Slide Online", "Đã có: Online"),
                ("Khong Co", "Chưa có"),
            ):
                t2.entry_output_name.delete(0, "end")
                t2.entry_output_name.insert(0, fname)
                t2.refresh_existence_badge()
                assert t2.lbl_exists_badge.cget("text") == expected_badge

            # Tab 3: badge checks Powerpoint/List
            app._switch_tab(TAB_MERGE)
            t3 = app.ppt_tab
            assert t3 is not None
            for fname, expected_badge in (
                ("Ghep Local", "Đã có: Local"),
                ("Ghep Online", "Đã có: Online"),
                ("Khong Co", "Chưa có"),
            ):
                t3.entry_output_name.delete(0, "end")
                t3.entry_output_name.insert(0, fname)
                t3.refresh_existence_badge()
                assert t3.lbl_exists_badge.cget("text") == expected_badge
        finally:
            app.destroy()


def test_bottom_bar_folder_chip_divider_hide_button_and_no_preview_dest(tmp_path: Path) -> None:
    from core.user_settings import UserSettings
    from tests.conftest import make_test_app
    from ui import theme
    from ui.app import TAB_MERGE, TAB_SLIDE, TAB_WORD

    worship = tmp_path / "Worship"
    for d in (
        worship / "Word" / "Songs",
        worship / "Word" / "List",
        worship / "Powerpoint" / "Songs",
        worship / "Powerpoint" / "List",
    ):
        d.mkdir(parents=True)

    app = make_test_app(UserSettings(worship_root_dir=str(worship)))
    try:
        t1 = app.chord_tab
        app._switch_tab(TAB_SLIDE)
        t2 = app.slide_tab
        assert t2 is not None
        app._switch_tab(TAB_MERGE)
        t3 = app.ppt_tab
        assert t3 is not None

        removed_attrs = (
            "lbl_word_folder",
            "lbl_folder",
            "_btn_word_folder",
            "btn_folder",
            "_folder_box",
            "_bottom_divider",
            "_choose_output_dir",
            "btn_preview_dest",
        )
        for tab in (t1, t2, t3):
            for attr in removed_attrs:
                assert not hasattr(tab, attr), f"{type(tab).__name__} should not have {attr}"

        tabs_spec = [
            (TAB_WORD, t1),
            (TAB_SLIDE, t2),
            (TAB_MERGE, t3),
        ]
        for tab_id, tab in tabs_spec:
            app._switch_tab(tab_id)
            app.update()

            for target in ("Local", "Cả hai", "Online"):
                tab.seg_save_target.set(target)
                tab._on_save_target_changed(target)
                app.update_idletasks()
                assert tab.seg_save_target.get() == target

            # Restore Local
            tab.seg_save_target.set("Local")
            tab._on_save_target_changed("Local")
            app.update_idletasks()
            assert tab.seg_save_target.get() == "Local"

        app._switch_tab(TAB_WORD)
        app.update_idletasks()
        assert t1._lbl_word_name.cget("text") == "Tên file:"
        t1._add_song()
        app.update_idletasks()
        assert t1._lbl_word_name.cget("text") == "Tên file ghép:"
        t1._delete_current_song()
        app.update_idletasks()
        assert t1._lbl_word_name.cget("text") == "Tên file:"

        for theme_id in ("dark_blue", "dark_indigo", "light_blue"):
            app._apply_theme_in_place(theme_id)
            app.update()
            assert app.cget("fg_color") == theme.BG_APP
    finally:
        app.destroy()
