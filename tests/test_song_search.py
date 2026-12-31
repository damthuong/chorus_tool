"""Real end-to-end tests for unified Local + Online direct song search."""

from __future__ import annotations

import socket
import threading
import time
import unicodedata
from pathlib import Path

import pytest

from core.word_exporter import SongInput, export_songs_to_word
from tests.fake_apps_script_server import FakeAppsScriptServer


def _make_docx_bytes(tmp_path: Path, title: str, lyrics: str) -> bytes:
    """Create a real .docx file using export_songs_to_word and return its bytes."""
    out = tmp_path / f"_fixture_{abs(hash((title, lyrics)))}.docx"
    export_songs_to_word([SongInput(title=title, raw_text=lyrics)], out)
    return out.read_bytes()


def _pick_closed_local_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return int(sock.getsockname()[1])


def _wait_for_condition(predicate, timeout: float = 5.0) -> None:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if predicate():
            return
        time.sleep(0.02)
    assert predicate(), f"Condition was not met within {timeout:.1f}s"


# ---------------------------------------------------------------------------
# Task 1: Core SongSearchIndex tests
# ---------------------------------------------------------------------------


def test_local_scan_ignores_temp_files_and_list_bucket(tmp_path: Path) -> None:
    from core.song_search import SongSearchIndex

    worship = tmp_path / "Worship"
    word_songs = worship / "Word" / "Songs"
    word_list = worship / "Word" / "List"
    word_songs.mkdir(parents=True)
    word_list.mkdir(parents=True)

    (word_songs / "Ngợi Khen Cha.docx").write_bytes(_make_docx_bytes(tmp_path, "Ngợi Khen Cha", "Verse 1\nNgợi khen Cha"))
    (word_songs / "~$Ngợi Khen Cha.docx").write_bytes(b"temp lock file")
    (word_list / "Tap_hop.docx").write_bytes(_make_docx_bytes(tmp_path, "Tap hop", "Verse 1\nNoi dung"))

    index = SongSearchIndex(worship_root=worship)
    snap = index.search("word", "ngoi")
    assert len(snap.items) == 1
    assert snap.items[0].display_name == "Ngợi Khen Cha"
    assert snap.items[0].source == "local"
    assert snap.items[0].local_path == word_songs / "Ngợi Khen Cha.docx"

    snap_list = index.search("word", "tap")
    assert snap_list.items == []


def test_merge_dedup_vietnamese_nfc_and_nfd(tmp_path: Path) -> None:
    from core.song_search import SongSearchIndex

    worship = tmp_path / "Worship"
    word_songs = worship / "Word" / "Songs"
    word_songs.mkdir(parents=True)

    nfd_name = unicodedata.normalize("NFD", "Hòa Bình.docx")
    nfc_name = unicodedata.normalize("NFC", "Hòa Bình.docx")
    local_bytes = _make_docx_bytes(tmp_path, "Hòa Bình", "Verse 1\nBản Local")
    online_bytes = _make_docx_bytes(tmp_path, "Hòa Bình", "Verse 1\nBản Online")

    local_file = word_songs / nfd_name
    local_file.write_bytes(local_bytes)

    with FakeAppsScriptServer() as server:
        server.add_file("word", nfc_name, online_bytes, bucket="songs")
        done = threading.Event()
        index = SongSearchIndex(
            worship_root=worship,
            online_url=server.url,
            cache_root=tmp_path / "cache",
        )
        index.search("word", "hoa binh", on_online_updated=done.set)
        assert done.wait(timeout=5.0), "Online background sync did not complete"

        snap = index.search("word", "hoa binh")
        assert len(snap.items) == 1
        item = snap.items[0]
        assert item.source == "both"
        assert item.local_path is not None and item.local_path.is_file()
        assert item.online_entry is not None

        resolved = index.resolve_song_file(item)
        assert resolved == item.local_path
        assert server.download_hits == 0
        assert server.download_fallback_hits == 0


def test_search_ranking_vietnamese_accent_insensitive(tmp_path: Path) -> None:
    from core.song_search import SongSearchIndex

    worship = tmp_path / "Worship"
    word_songs = worship / "Word" / "Songs"
    word_songs.mkdir(parents=True)

    for name in ("Hãy Ngợi Khen Ngài", "Ngợi Khen Cha", "Ngợi Khen"):
        (word_songs / f"{name}.docx").write_bytes(_make_docx_bytes(tmp_path, name, "Verse 1\nLời"))

    index = SongSearchIndex(worship_root=worship)
    snap = index.search("word", "ngoi khen")
    assert [it.display_name for it in snap.items] == [
        "Ngợi Khen",
        "Ngợi Khen Cha",
        "Hãy Ngợi Khen Ngài",
    ]


def test_resolve_online_only_downloads_and_uses_cache(tmp_path: Path) -> None:
    from core.song_search import SongSearchIndex

    worship = tmp_path / "Worship"
    (worship / "Word" / "Songs").mkdir(parents=True)
    online_bytes = _make_docx_bytes(tmp_path, "Chúa Yêu Em", "Verse 1\nChúa yêu em lắm")

    with FakeAppsScriptServer() as server:
        server.add_file("word", "Chúa Yêu Em.docx", online_bytes, bucket="songs")
        done = threading.Event()
        index = SongSearchIndex(
            worship_root=worship,
            online_url=server.url,
            cache_root=tmp_path / "cache",
        )
        index.search("word", "chua yeu", on_online_updated=done.set)
        assert done.wait(timeout=5.0)

        snap = index.search("word", "chua yeu")
        assert len(snap.items) == 1
        item = snap.items[0]
        assert item.source == "online"
        assert item.local_path is None

        first_path = index.resolve_song_file(item)
        assert first_path.is_file()
        assert first_path.read_bytes() == online_bytes
        hits_after_first = server.download_hits + server.download_fallback_hits
        assert hits_after_first == 1

        second_path = index.resolve_song_file(item)
        assert second_path == first_path
        assert (server.download_hits + server.download_fallback_hits) == hits_after_first


def test_search_graceful_fallback_when_online_unreachable(tmp_path: Path) -> None:
    from core.song_search import SongSearchIndex

    worship = tmp_path / "Worship"
    word_songs = worship / "Word" / "Songs"
    word_songs.mkdir(parents=True)
    (word_songs / "Bình An.docx").write_bytes(_make_docx_bytes(tmp_path, "Bình An", "Verse 1\nBình an"))

    closed_port = _pick_closed_local_port()
    done = threading.Event()
    index = SongSearchIndex(
        worship_root=worship,
        online_url=f"http://127.0.0.1:{closed_port}/exec",
        cache_root=tmp_path / "cache",
        online_timeout=1.5,
    )
    snap0 = index.search("word", "binh an", on_online_updated=done.set)
    assert [it.display_name for it in snap0.items] == ["Bình An"]

    assert done.wait(timeout=5.0)
    snap1 = index.search("word", "binh an")
    assert [it.display_name for it in snap1.items] == ["Bình An"]
    assert snap1.online_loading is False
    assert snap1.online_error != ""


# ---------------------------------------------------------------------------
# Task 2: UI SongAutocompleteController & SongApplyModeDialog tests
# ---------------------------------------------------------------------------


def test_autocomplete_popup_shows_items_and_selects_with_keyboard(tmp_path: Path) -> None:
    import customtkinter as ctk
    from core.song_search import SongSearchIndex
    from tests.conftest import pump_until
    from ui.song_autocomplete import SongAutocompleteController

    worship = tmp_path / "Worship"
    word_songs = worship / "Word" / "Songs"
    word_songs.mkdir(parents=True)
    (word_songs / "Ngợi Khen Cha.docx").write_bytes(_make_docx_bytes(tmp_path, "Ngợi Khen Cha", "Verse 1\nLời 1"))
    (word_songs / "Ngợi Khen Ngài.docx").write_bytes(_make_docx_bytes(tmp_path, "Ngợi Khen Ngài", "Verse 1\nLời 2"))

    index = SongSearchIndex(worship_root=worship)
    root = ctk.CTk()
    root.geometry("500x300")
    try:
        entry = ctk.CTkEntry(root, width=320)
        entry.pack(padx=20, pady=20)
        root.update()

        selected: list[str] = []
        ctrl = SongAutocompleteController(
            entry,
            kind="word",
            search_index=index,
            on_select=lambda item: selected.append(item.display_name),
            schedule_ui=lambda fn: root.after(0, fn),
            debounce_ms=20,
        )

        entry._entry.focus_force()
        root.update()
        entry.insert(0, "ngoi")
        entry._entry.event_generate("<KeyRelease>", keysym="i")
        pump_until(root, lambda: ctrl.is_open() and len(ctrl.get_visible_items()) == 2)

        assert [it.display_name for it in ctrl.get_visible_items()] == ["Ngợi Khen Cha", "Ngợi Khen Ngài"]

        entry._entry.event_generate("<Down>")
        entry._entry.event_generate("<Return>")
        pump_until(root, lambda: len(selected) == 1)

        assert selected == ["Ngợi Khen Cha"]
        assert ctrl.is_open() is False
        ctrl.destroy()
    finally:
        root.destroy()


def test_return_without_arrow_selection_does_not_pick_suggestion(tmp_path: Path) -> None:
    import customtkinter as ctk
    from core.song_search import SongSearchIndex
    from tests.conftest import pump_until
    from ui.song_autocomplete import SongAutocompleteController

    worship = tmp_path / "Worship"
    word_songs = worship / "Word" / "Songs"
    word_songs.mkdir(parents=True)
    (word_songs / "Ngợi Khen Cha.docx").write_bytes(_make_docx_bytes(tmp_path, "Ngợi Khen Cha", "Verse 1\nLời 1"))

    index = SongSearchIndex(worship_root=worship)
    root = ctk.CTk()
    root.geometry("500x300")
    try:
        entry = ctk.CTkEntry(root, width=320)
        entry.pack(padx=20, pady=20)
        root.update()

        selected: list[str] = []
        ctrl = SongAutocompleteController(
            entry,
            kind="word",
            search_index=index,
            on_select=lambda item: selected.append(item.display_name),
            schedule_ui=lambda fn: root.after(0, fn),
            debounce_ms=20,
        )

        entry._entry.focus_force()
        root.update()
        entry.insert(0, "ngoi")
        entry._entry.event_generate("<KeyRelease>", keysym="i")
        pump_until(root, lambda: ctrl.is_open())

        # Press Return directly without pressing Down first -> must NOT pick suggestion
        entry._entry.event_generate("<Return>")
        root.update()
        assert selected == []
        ctrl.destroy()
    finally:
        root.destroy()


def test_autocomplete_suppress_prevents_popup_on_programmatic_set(tmp_path: Path) -> None:
    import customtkinter as ctk
    from core.song_search import SongSearchIndex
    from ui.song_autocomplete import SongAutocompleteController

    worship = tmp_path / "Worship"
    word_songs = worship / "Word" / "Songs"
    word_songs.mkdir(parents=True)
    (word_songs / "Ngợi Khen Cha.docx").write_bytes(_make_docx_bytes(tmp_path, "Ngợi Khen Cha", "Verse 1\nLời 1"))

    index = SongSearchIndex(worship_root=worship)
    root = ctk.CTk()
    root.geometry("500x300")
    try:
        entry = ctk.CTkEntry(root, width=320)
        entry.pack(padx=20, pady=20)
        root.update()

        ctrl = SongAutocompleteController(
            entry,
            kind="word",
            search_index=index,
            on_select=lambda _item: None,
            schedule_ui=lambda fn: root.after(0, fn),
            debounce_ms=10,
        )

        entry._entry.focus_force()
        root.update()
        with ctrl.suppress():
            entry.insert(0, "ngoi")
            entry._entry.event_generate("<KeyRelease>", keysym="i")
        time.sleep(0.05)
        root.update()
        assert ctrl.is_open() is False
        ctrl.destroy()
    finally:
        root.destroy()


def test_song_apply_mode_dialog_choices() -> None:
    import customtkinter as ctk
    from ui.song_autocomplete import SongApplyModeDialog

    root = ctk.CTk()
    root.geometry("400x200")
    try:
        root.update()
        for btn_attr, expected in (
            ("btn_replace", "replace"),
            ("btn_append", "append"),
            ("btn_cancel", "cancel"),
        ):
            dlg = SongApplyModeDialog(root, "Ngợi Khen Cha")
            root.update()
            getattr(dlg, btn_attr).invoke()
            root.update()
            assert dlg.result == expected
    finally:
        root.destroy()


# ---------------------------------------------------------------------------
# Task 3: ToolSlideApp + Tab 1 (ChordWordTab) E2E tests
# ---------------------------------------------------------------------------


def test_tab1_search_and_load_local_into_empty_song(tmp_path: Path) -> None:
    from core.user_settings import UserSettings
    from tests.conftest import make_test_app, pump_until

    worship = tmp_path / "Worship"
    word_songs = worship / "Word" / "Songs"
    word_songs.mkdir(parents=True)
    (word_songs / "Ngợi Khen Cha.docx").write_bytes(
        _make_docx_bytes(tmp_path, "Ngợi Khen Cha", "Verse 1\nNgợi khen Cha yêu thương")
    )

    app = make_test_app(UserSettings(worship_root_dir=str(worship)))
    try:
        app.song_search_index.configure(online_url="")
        tab = app.chord_tab
        tab._title_autocomplete._debounce_ms = 20
        tab.entry_title._entry.focus_force()
        app.update()

        tab.entry_title.insert(0, "ngoi khen")
        tab.entry_title._entry.event_generate("<KeyRelease>", keysym="n")
        pump_until(app, lambda: tab._title_autocomplete.is_open())

        tab.entry_title._entry.event_generate("<Down>")
        tab.entry_title._entry.event_generate("<Return>")
        pump_until(app, lambda: "Ngợi khen Cha yêu thương" in tab.txt_input.get("1.0", "end-1c"))

        assert tab.entry_title.get().strip() == "Ngợi Khen Cha"
        assert len(tab.songs) == 1
        assert tab.lbl_word_status.cget("text") == ""
    finally:
        app.destroy()


def test_tab1_search_and_load_online_only_song(tmp_path: Path) -> None:
    from core.user_settings import UserSettings
    from tests.conftest import make_test_app, pump_until

    worship = tmp_path / "Worship"
    (worship / "Word" / "Songs").mkdir(parents=True)
    online_bytes = _make_docx_bytes(tmp_path, "Chúa Yêu Em", "Verse 1\nChúa yêu em vô bờ")

    with FakeAppsScriptServer() as server:
        server.add_file("word", "Chúa Yêu Em.docx", online_bytes, bucket="songs")
        app = make_test_app(
            UserSettings(worship_root_dir=str(worship), online_library_url=server.url)
        )
        try:
            tab = app.chord_tab
            tab._title_autocomplete._debounce_ms = 20
            tab.entry_title._entry.focus_force()
            app.update()

            tab.entry_title.insert(0, "chua yeu")
            tab.entry_title._entry.event_generate("<KeyRelease>", keysym="u")
            pump_until(
                app,
                lambda: tab._title_autocomplete.is_open()
                and any(it.display_name == "Chúa Yêu Em" for it in tab._title_autocomplete.get_visible_items()),
            )

            tab.entry_title._entry.event_generate("<Down>")
            tab.entry_title._entry.event_generate("<Return>")
            pump_until(app, lambda: "Chúa yêu em vô bờ" in tab.txt_input.get("1.0", "end-1c"))

            assert tab.entry_title.get().strip() == "Chúa Yêu Em"
            assert tab.lbl_word_status.cget("text") == ""
        finally:
            app.destroy()


def test_tab1_append_and_cancel_restore_previous_title(tmp_path: Path) -> None:
    from core.user_settings import UserSettings
    from tests.conftest import make_test_app, pump_until

    worship = tmp_path / "Worship"
    word_songs = worship / "Word" / "Songs"
    word_songs.mkdir(parents=True)
    (word_songs / "Ngợi Khen Cha.docx").write_bytes(
        _make_docx_bytes(tmp_path, "Ngợi Khen Cha", "Verse 1\nLời bài mới")
    )

    app = make_test_app(UserSettings(worship_root_dir=str(worship)))
    try:
        app.song_search_index.configure(online_url="")
        tab = app.chord_tab
        tab._title_autocomplete._debounce_ms = 20

        # Populate active song 0
        tab.songs[0].title = "Chúa Yêu Tôi"
        tab.songs[0].raw_text = "Verse 1\nLời bài cũ"
        tab._load_song_into_fields(0)
        app.update()

        # 1) Cancel must restore previous title and keep 1 song
        tab._prompt_song_apply_mode = lambda _title: "cancel"
        tab.entry_title._entry.focus_force()
        tab.entry_title._entry.event_generate("<FocusIn>")
        app.update()
        tab.entry_title.delete(0, "end")
        tab.entry_title.insert(0, "ngoi")
        tab.entry_title._entry.event_generate("<KeyRelease>", keysym="i")
        pump_until(app, lambda: tab._title_autocomplete.is_open())
        tab.entry_title._entry.event_generate("<Down>")
        tab.entry_title._entry.event_generate("<Return>")
        pump_until(app, lambda: not tab._title_autocomplete.is_open())

        assert len(tab.songs) == 1
        assert tab.songs[0].title == "Chúa Yêu Tôi"
        assert tab.entry_title.get() == "Chúa Yêu Tôi"

        # 2) Append must restore song 0 title and add song 1 with new song
        tab._prompt_song_apply_mode = lambda _title: "append"
        tab.entry_title._entry.focus_force()
        tab.entry_title._entry.event_generate("<FocusIn>")
        app.update()
        tab.entry_title.delete(0, "end")
        tab.entry_title.insert(0, "ngoi")
        tab.entry_title._entry.event_generate("<KeyRelease>", keysym="i")
        pump_until(app, lambda: tab._title_autocomplete.is_open())
        tab.entry_title._entry.event_generate("<Down>")
        tab.entry_title._entry.event_generate("<Return>")
        pump_until(app, lambda: len(tab.songs) == 2)

        assert tab.songs[0].title == "Chúa Yêu Tôi"
        assert "Lời bài cũ" in tab.songs[0].raw_text
        assert tab.songs[1].title == "Ngợi Khen Cha"
        assert "Lời bài mới" in tab.songs[1].raw_text

        # 3) Replace on song 0 replaces song 0 in place
        tab._switch_song(0)
        tab._prompt_song_apply_mode = lambda _title: "replace"
        tab.entry_title._entry.focus_force()
        tab.entry_title._entry.event_generate("<FocusIn>")
        app.update()
        tab.entry_title.delete(0, "end")
        tab.entry_title.insert(0, "ngoi")
        tab.entry_title._entry.event_generate("<KeyRelease>", keysym="i")
        pump_until(app, lambda: tab._title_autocomplete.is_open())
        tab.entry_title._entry.event_generate("<Down>")
        tab.entry_title._entry.event_generate("<Return>")
        pump_until(app, lambda: "Lời bài mới" in tab.songs[0].raw_text)

        assert len(tab.songs) == 2
        assert tab.songs[0].title == "Ngợi Khen Cha"
    finally:
        app.destroy()


def _make_pptx_with_slides_bytes(slides_lines: list[list[str]]) -> bytes:
    """Create a real .pptx ZIP containing ordered slide XMLs with actual text paragraphs."""
    import io
    import zipfile
    from xml.sax.saxutils import escape

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>',
        )
        sld_ids: list[str] = []
        rels: list[str] = []
        for idx, lines in enumerate(slides_lines, start=1):
            rid = f"rId{idx}"
            sld_ids.append(f'<p:sldId id="{255 + idx}" r:id="{rid}"/>')
            rels.append(
                f'<Relationship Id="{rid}" '
                f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
                f'Target="slides/slide{idx}.xml"/>'
            )
            paras = "".join(
                f'<a:p><a:r><a:t>{escape(line)}</a:t></a:r></a:p>'
                for line in lines
            )
            slide_xml = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                f'<p:cSld><p:spTree><p:sp><p:txBody>{paras}</p:txBody></p:sp></p:spTree></p:cSld>'
                '</p:sld>'
            )
            zf.writestr(f"ppt/slides/slide{idx}.xml", slide_xml)

        pres_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<p:sldIdLst>{"".join(sld_ids)}</p:sldIdLst>'
            '</p:presentation>'
        )
        rels_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'{"".join(rels)}'
            '</Relationships>'
        )
        zf.writestr("ppt/presentation.xml", pres_xml)
        zf.writestr("ppt/_rels/presentation.xml.rels", rels_xml)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Task 4: Tab 2 (SongSlideTab) E2E tests — searches .pptx and loads slides
# ---------------------------------------------------------------------------


def test_tab2_search_pptx_loads_title_and_slides(tmp_path: Path) -> None:
    from core.user_settings import UserSettings
    from tests.conftest import make_test_app, pump_until
    from ui.app import TAB_SLIDE

    worship = tmp_path / "Worship"
    ppt_songs = worship / "Powerpoint" / "Songs"
    ppt_songs.mkdir(parents=True)
    (ppt_songs / "Aba Cha Yêu Ơi.pptx").write_bytes(
        _make_pptx_with_slides_bytes(
            [
                ["Aba Cha Yêu Ơi"],
                ["Aba Cha yêu ơi", "Con đến tôn thờ Ngài"],
                ["Đời con thuộc về Chúa", "Mãi mãi không đổi dời"],
            ]
        )
    )
    online_pptx = _make_pptx_with_slides_bytes(
        [
            ["Aba Chúa Trên Cao"],
            ["Aba Chúa trên cao", "Ngài là Đấng thánh khiết"],
        ]
    )

    with FakeAppsScriptServer() as server:
        server.add_file("ppt", "Aba Chúa Trên Cao.pptx", online_pptx, bucket="songs")
        app = make_test_app(
            UserSettings(worship_root_dir=str(worship), online_library_url=server.url)
        )
        try:
            app._switch_tab(TAB_SLIDE)
            tab = app.slide_tab
            assert tab is not None
            tab._title_autocomplete._debounce_ms = 20

            tab.entry_title._entry.focus_force()
            app.update()
            tab.entry_title.insert(0, "aba")
            tab.entry_title._entry.event_generate("<KeyRelease>", keysym="a")
            pump_until(
                app,
                lambda: tab._title_autocomplete.is_open()
                and len(tab._title_autocomplete.get_visible_items()) == 2,
            )

            # Pick Online-only .pptx -> downloads and loads title + slides into Tab 2
            tab.entry_title._entry.event_generate("<Down>")
            tab.entry_title._entry.event_generate("<Down>")
            tab.entry_title._entry.event_generate("<Return>")
            pump_until(app, lambda: "Ngài là Đấng thánh khiết" in tab.txt_script.get("1.0", "end-1c"))

            assert tab.entry_title.get().strip() == "Aba Chúa Trên Cao"
            assert tab.entry_output_name.get().strip() == "Aba Chúa Trên Cao"
            assert len(tab._current_slides) == 2
            assert tab.lbl_status.cget("text") == ""

            # Now active song has content -> pick Local .pptx with "append" restores old title & adds song 1
            tab._prompt_song_apply_mode = lambda _t: "append"
            tab.entry_title._entry.focus_force()
            tab.entry_title._entry.event_generate("<FocusIn>")
            app.update()
            tab.entry_title.delete(0, "end")
            tab.entry_title.insert(0, "aba cha")
            tab.entry_title._entry.event_generate("<KeyRelease>", keysym="a")
            pump_until(app, lambda: tab._title_autocomplete.is_open())
            tab.entry_title._entry.event_generate("<Down>")
            tab.entry_title._entry.event_generate("<Return>")
            pump_until(app, lambda: len(tab.songs) == 2)

            assert tab.songs[0].title == "Aba Chúa Trên Cao"
            assert tab.songs[1].title == "Aba Cha Yêu Ơi"
            assert "Con đến tôn thờ Ngài" in tab.songs[1].slide_script
            assert "Mãi mãi không đổi dời" in tab.songs[1].slide_script
            assert len(tab._current_slides) == 3
            assert tab.lbl_status.cget("text") == ""
        finally:
            app.destroy()


def test_app_preloads_online_index_for_instant_search(tmp_path: Path) -> None:
    from core.user_settings import UserSettings
    from tests.conftest import make_test_app, pump_until

    worship = tmp_path / "Worship"
    (worship / "Word" / "Songs").mkdir(parents=True)
    (worship / "Powerpoint" / "Songs").mkdir(parents=True)

    with FakeAppsScriptServer() as server:
        server.add_file("word", "Ngợi Khen Cha.docx", _make_docx_bytes(tmp_path, "Ngợi Khen Cha", "Lời"), bucket="songs")
        server.add_file("ppt", "Aba Cha Yêu Ơi.pptx", _make_minimal_pptx_bytes(), bucket="songs")
        app = make_test_app(
            UserSettings(worship_root_dir=str(worship), online_library_url=server.url),
            preload_search_index=True,
        )
        try:
            pump_until(
                app,
                lambda: (
                    len(app.song_search_index.search("word", "ngoi").items) == 1
                    and len(app.song_search_index.search("ppt", "aba").items) == 1
                    and not app.song_search_index.search("ppt", "aba").online_loading
                ),
                timeout=5.0,
            )
            snap_ppt = app.song_search_index.search("ppt", "aba")
            assert snap_ppt.items[0].display_name == "Aba Cha Yêu Ơi"
            assert snap_ppt.online_loading is False
        finally:
            app.destroy()


# ---------------------------------------------------------------------------
# Task 5: Tab 3 (PowerPointMergeTab) E2E & 3-theme tests
# ---------------------------------------------------------------------------


def _make_minimal_pptx_bytes() -> bytes:
    """Create a minimal valid ZIP-based .pptx payload for merge list tests."""
    import io
    import zipfile

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>')
    return buf.getvalue()


def test_tab3_quick_search_adds_local_and_online_pptx_and_clears_entry(tmp_path: Path) -> None:
    from core.user_settings import UserSettings
    from tests.conftest import make_test_app, pump_until
    from ui.app import TAB_MERGE

    worship = tmp_path / "Worship"
    ppt_songs = worship / "Powerpoint" / "Songs"
    ppt_songs.mkdir(parents=True)
    local_pptx = ppt_songs / "Ngợi Khen Cha.pptx"
    local_pptx.write_bytes(_make_minimal_pptx_bytes())

    with FakeAppsScriptServer() as server:
        server.add_file("ppt", "Chúa Yêu Em.pptx", _make_minimal_pptx_bytes(), bucket="songs")
        app = make_test_app(
            UserSettings(worship_root_dir=str(worship), online_library_url=server.url)
        )
        try:
            app._switch_tab(TAB_MERGE)
            tab = app.ppt_tab
            assert tab is not None
            tab._search_autocomplete._debounce_ms = 20

            # 1) Add Local .pptx via quick search
            tab.entry_quick_search._entry.focus_force()
            app.update()
            tab.entry_quick_search.insert(0, "ngoi")
            tab.entry_quick_search._entry.event_generate("<KeyRelease>", keysym="i")
            pump_until(app, lambda: tab._search_autocomplete.is_open())

            tab.entry_quick_search._entry.event_generate("<Down>")
            tab.entry_quick_search._entry.event_generate("<Return>")
            pump_until(app, lambda: len(tab.file_paths) == 1)
            assert tab.file_paths[0].resolve() == local_pptx.resolve()
            assert tab.entry_quick_search.get() == ""
            assert tab.lbl_status.cget("text") == ""

            # 2) Selecting same Local .pptx again must NOT duplicate
            tab.entry_quick_search._entry.focus_force()
            app.update()
            tab.entry_quick_search.insert(0, "ngoi")
            tab.entry_quick_search._entry.event_generate("<KeyRelease>", keysym="i")
            pump_until(app, lambda: tab._search_autocomplete.is_open())
            tab.entry_quick_search._entry.event_generate("<Down>")
            tab.entry_quick_search._entry.event_generate("<Return>")
            pump_until(app, lambda: not tab._search_autocomplete.is_open())
            assert len(tab.file_paths) == 1

            # 3) Add Online-only .pptx via quick search
            tab.entry_quick_search._entry.focus_force()
            app.update()
            tab.entry_quick_search.insert(0, "chua yeu")
            tab.entry_quick_search._entry.event_generate("<KeyRelease>", keysym="u")
            pump_until(
                app,
                lambda: tab._search_autocomplete.is_open()
                and any(it.display_name == "Chúa Yêu Em" for it in tab._search_autocomplete.get_visible_items()),
            )
            tab.entry_quick_search._entry.event_generate("<Down>")
            tab.entry_quick_search._entry.event_generate("<Return>")
            pump_until(app, lambda: len(tab.file_paths) == 2)
            assert tab.file_paths[1].is_file()
            assert tab.entry_quick_search.get() == ""
            assert tab.lbl_status.cget("text") == ""
        finally:
            app.destroy()


def test_tab3_top_bar_height_and_three_themes(tmp_path: Path) -> None:
    from core.user_settings import UserSettings
    from tests.conftest import make_test_app, pump_until
    from ui.app import TAB_MERGE

    worship = tmp_path / "Worship"
    ppt_songs = worship / "Powerpoint" / "Songs"
    ppt_songs.mkdir(parents=True)
    (ppt_songs / "Ngợi Khen Cha.pptx").write_bytes(_make_minimal_pptx_bytes())

    app = make_test_app(UserSettings(worship_root_dir=str(worship)))
    try:
        app.song_search_index.configure(online_url="")
        app._switch_tab(TAB_MERGE)
        tab = app.ppt_tab
        assert tab is not None
        app.update()

        assert int(tab._top_bar.cget("height")) == 52

        tab._search_autocomplete._debounce_ms = 20
        tab.entry_quick_search._entry.focus_force()
        app.update()
        tab.entry_quick_search.insert(0, "ngoi")
        tab.entry_quick_search._entry.event_generate("<KeyRelease>", keysym="i")
        pump_until(app, lambda: tab._search_autocomplete.is_open())

        for theme_id in ("dark_blue", "dark_indigo", "light_blue"):
            app._apply_theme_in_place(theme_id)
            app.update()
            assert tab._search_autocomplete.is_open() is False
    finally:
        app.destroy()


# ---------------------------------------------------------------------------
# Review Fix Regression Tests (Critical #1 & Important #1, #2, #3, #5, #6)
# ---------------------------------------------------------------------------


def test_destroy_single_autocomplete_preserves_sibling_toplevel_bindings(tmp_path: Path) -> None:
    import customtkinter as ctk
    from core.song_search import SongSearchIndex
    from ui.song_autocomplete import SongAutocompleteController

    index = SongSearchIndex(worship_root=tmp_path / "Worship")
    root = ctk.CTk()
    root.geometry("400x200")
    try:
        e1 = ctk.CTkEntry(root, width=200)
        e2 = ctk.CTkEntry(root, width=200)
        e1.pack(pady=4)
        e2.pack(pady=4)
        root.update()

        c1 = SongAutocompleteController(
            e1, kind="word", search_index=index, on_select=lambda _i: None, schedule_ui=lambda fn: root.after(0, fn)
        )
        c2 = SongAutocompleteController(
            e2, kind="word", search_index=index, on_select=lambda _i: None, schedule_ui=lambda fn: root.after(0, fn)
        )
        c2_cfg_id = c2._toplevel_cfg_bind_id
        assert c2_cfg_id is not None

        c1.destroy()
        remaining = root.bind("<Configure>")
        assert c2_cfg_id in remaining, "Destroying c1 wiped c2's <Configure> binding on shared toplevel"
        c2.destroy()
    finally:
        root.destroy()


def test_tab1_rename_blur_refocus_search_cancel_keeps_renamed_title(tmp_path: Path) -> None:
    from core.user_settings import UserSettings
    from tests.conftest import make_test_app, pump_until

    worship = tmp_path / "Worship"
    word_songs = worship / "Word" / "Songs"
    word_songs.mkdir(parents=True)
    (word_songs / "Ngợi Khen Cha.docx").write_bytes(
        _make_docx_bytes(tmp_path, "Ngợi Khen Cha", "Verse 1\nLời mới")
    )

    app = make_test_app(UserSettings(worship_root_dir=str(worship)))
    try:
        app.song_search_index.configure(online_url="")
        tab = app.chord_tab
        tab._title_autocomplete._debounce_ms = 20

        tab.songs[0].title = "Chúa Yêu Tôi"
        tab.songs[0].raw_text = "Verse 1\nLời cũ"
        tab._load_song_into_fields(0)
        app.update()

        # User focuses title, intentionally renames it, then moves focus to lyrics
        tab.entry_title._entry.focus_force()
        tab.entry_title._entry.event_generate("<FocusIn>")
        app.update()
        tab.entry_title.delete(0, "end")
        tab.entry_title.insert(0, "Tình Yêu Chúa")
        tab._on_title_typed()
        tab.txt_input._textbox.focus_force()
        app.update()

        # Later user refocuses title, searches, and cancels -> must keep "Tình Yêu Chúa"
        tab._prompt_song_apply_mode = lambda _t: "cancel"
        tab.entry_title._entry.focus_force()
        tab.entry_title._entry.event_generate("<FocusIn>")
        app.update()
        tab.entry_title.delete(0, "end")
        tab.entry_title.insert(0, "ngoi")
        tab.entry_title._entry.event_generate("<KeyRelease>", keysym="i")
        pump_until(app, lambda: tab._title_autocomplete.is_open())
        tab.entry_title._entry.event_generate("<Down>")
        tab.entry_title._entry.event_generate("<Return>")
        pump_until(app, lambda: not tab._title_autocomplete.is_open())

        assert tab.songs[0].title == "Tình Yêu Chúa"
        assert tab.entry_title.get() == "Tình Yêu Chúa"
    finally:
        app.destroy()


def test_tab1_online_titleless_docx_does_not_leak_file_id_and_preserves_columns(tmp_path: Path) -> None:
    from docx import Document
    from core.user_settings import UserSettings
    from tests.conftest import make_test_app, pump_until

    worship = tmp_path / "Worship"
    (worship / "Word" / "Songs").mkdir(parents=True)

    # Create a plain title-less 2-column .docx (import_songs_from_docx falls back to path.stem)
    plain_path = tmp_path / "_plain_2col.docx"
    doc = Document()
    doc.sections[0]._sectPr.xpath("./w:cols")
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    cols = doc.sections[0]._sectPr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        doc.sections[0]._sectPr.append(cols)
    cols.set(qn("w:num"), "2")
    doc.add_paragraph("Dòng lời thứ nhất")
    doc.add_paragraph("Dòng lời thứ hai")
    doc.save(str(plain_path))

    with FakeAppsScriptServer() as server:
        server.add_file("word", "Tình Yêu Diệu Kỳ.docx", plain_path.read_bytes(), bucket="songs")
        app = make_test_app(
            UserSettings(worship_root_dir=str(worship), online_library_url=server.url)
        )
        try:
            tab = app.chord_tab
            tab._title_autocomplete._debounce_ms = 20
            tab.entry_title._entry.focus_force()
            app.update()

            tab.entry_title.insert(0, "tinh yeu")
            tab.entry_title._entry.event_generate("<KeyRelease>", keysym="u")
            pump_until(
                app,
                lambda: tab._title_autocomplete.is_open()
                and any(it.display_name == "Tình Yêu Diệu Kỳ" for it in tab._title_autocomplete.get_visible_items()),
            )
            tab.entry_title._entry.event_generate("<Down>")
            tab.entry_title._entry.event_generate("<Return>")
            pump_until(app, lambda: "Dòng lời thứ nhất" in tab.txt_input.get("1.0", "end-1c"))

            assert tab.entry_title.get().strip() == "Tình Yêu Diệu Kỳ"
            assert "file_" not in tab.entry_title.get()
            assert tab.songs[0].columns == 2
        finally:
            app.destroy()
