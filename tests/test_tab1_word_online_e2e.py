"""Real-app E2E tests for Tab 1 (Lời Nhạc Word): multi-.docx import, individual/merged export & Online/Local save."""

from __future__ import annotations

import time
from pathlib import Path

import customtkinter as ctk

from core.drive_library import DriveLibraryClient
from core.user_settings import UserSettings
from core.word_exporter import SongInput, export_songs_to_word, import_songs_from_docx
from tests.fake_apps_script_server import FakeAppsScriptServer
import ui.chord_tab as chord_tab_module
from ui.app import ToolSlideApp
from ui.online_library_dialog import OnlineLibraryDialog


def _pump(root: ctk.CTk, predicate, timeout: float = 5.0) -> None:
    """Process real Tk events until predicate() is truthy or timeout expires."""
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        try:
            root.update()
        except Exception:
            break
        if predicate():
            return
        time.sleep(0.01)
    assert predicate(), f"Condition was not met within {timeout:.1f}s"


def _make_real_docx(path: Path, title: str, lyrics: str, *, columns: int = 1) -> Path:
    return export_songs_to_word(
        [SongInput(title=title, raw_text=lyrics, columns=columns)],
        path,
    )


def _find_online_dialog(app: ToolSlideApp) -> OnlineLibraryDialog | None:
    for child in app.winfo_children():
        if isinstance(child, OnlineLibraryDialog) and child.winfo_exists():
            return child
    for child in app.chord_tab.winfo_children():
        if isinstance(child, OnlineLibraryDialog) and child.winfo_exists():
            return child
    return None


def test_tab1_import_multiple_local_docx_replaces_empty_default_and_appends(tmp_path: Path):
    p1 = _make_real_docx(
        tmp_path / "aba_cha.docx",
        "Aba Cha Yêu Ơi",
        "[Chorus]\nAba Cha yêu ơi\nLòng con tôn vinh Ngài",
        columns=1,
    )
    p2 = _make_real_docx(
        tmp_path / "boi_an_dien.docx",
        "Bởi Ân Điển",
        "[Verse 1]\nBởi ân điển Chúa ban\nCon bước đi bình an\n\n[Chorus]\nNgợi khen danh Ngài\nCho đến muôn đời",
        columns=2,
    )
    p3 = _make_real_docx(
        tmp_path / "ngoi_khen.docx",
        "Ngợi Khen Giê-xu",
        "Ngợi khen Chúa Giê-xu\nVua muôn vua",
        columns=1,
    )

    app = ToolSlideApp(initial_settings=UserSettings(word_output_dir=str(tmp_path)))
    app.withdraw()
    try:
        app.update_idletasks()
        tab = app.chord_tab

        assert hasattr(tab, "btn_import_docx")
        assert len(tab.songs) == 1
        assert tab.songs[0].title == ""
        assert tab.songs[0].raw_text == ""

        loaded_count = tab._load_docx_paths([p1, p2])
        app.update_idletasks()

        assert loaded_count == 2
        assert len(tab.songs) == 2
        assert tab.songs[0].title == "Aba Cha Yêu Ơi"
        assert "Aba Cha yêu ơi" in tab.songs[0].raw_text
        assert tab.songs[0].columns == 1
        assert tab.songs[1].title == "Bởi Ân Điển"
        assert "Bởi ân điển Chúa ban" in tab.songs[1].raw_text
        assert tab.songs[1].columns == 2

        # Active song fields reflect the first imported song
        assert tab.entry_title.get() == "Aba Cha Yêu Ơi"
        assert "Aba Cha yêu ơi" in tab.txt_input.get("1.0", "end-1c")

        # Switching to second song reflects its 2-column layout and lyrics
        tab._switch_song(1)
        app.update_idletasks()
        assert tab.entry_title.get() == "Bởi Ân Điển"
        assert "Bởi ân điển Chúa ban" in tab.txt_input.get("1.0", "end-1c")
        assert tab.seg_columns.get() == "2 cột"

        # Loading a 3rd .docx appends instead of replacing
        loaded_more = tab._load_docx_paths([p3])
        app.update_idletasks()
        assert loaded_more == 1
        assert len(tab.songs) == 3
        assert tab.songs[2].title == "Ngợi Khen Giê-xu"
        assert tab.entry_title.get() == "Ngợi Khen Giê-xu"
    finally:
        app.destroy()


def test_tab1_import_online_docx_via_dialog(tmp_path: Path):
    d1 = _make_real_docx(
        tmp_path / "song1.docx",
        "Chúa Là Sức Mạnh Con",
        "Chúa là sức mạnh đời con\nCon tin cậy nơi Ngài",
    )
    d2 = _make_real_docx(
        tmp_path / "song2.docx",
        "Tình Yêu Thiên Chúa",
        "Tình yêu Thiên Chúa lớn lao thay\nKhông chi sánh bằng",
    )

    with FakeAppsScriptServer(pin="123456") as server:
        server.add_file("word", "Chúa Là Sức Mạnh Con.docx", d1.read_bytes())
        server.add_file("word", "Tình Yêu Thiên Chúa.docx", d2.read_bytes())

        app = ToolSlideApp(
            initial_settings=UserSettings(
                word_output_dir=str(tmp_path),
                online_library_url=server.url,
                online_library_pin="123456",
            )
        )
        app.withdraw()
        try:
            app.update_idletasks()
            tab = app.chord_tab

            tab.btn_import_online.invoke()
            _pump(app, lambda: _find_online_dialog(app) is not None)
            dlg = _find_online_dialog(app)
            assert dlg is not None

            _pump(app, lambda: len(dlg._row_widgets) == 2)

            for row in dlg._row_widgets:
                row["checkbox"].toggle()
            _pump(app, lambda: len(dlg._selected_ids) == 2)

            dlg.btn_confirm.invoke()
            _pump(app, lambda: len(tab.songs) == 2 and tab.songs[0].title != "")

            titles = [s.title for s in tab.songs]
            assert "Chúa Là Sức Mạnh Con" in titles
            assert "Tình Yêu Thiên Chúa" in titles
            assert any("Chúa là sức mạnh đời con" in s.raw_text for s in tab.songs)
            assert any("Tình yêu Thiên Chúa lớn lao thay" in s.raw_text for s in tab.songs)
        finally:
            app.destroy()


def test_tab1_export_individual_local_online_and_both_with_overwrite(tmp_path: Path):
    local_dir = tmp_path / "local_out"
    local_dir.mkdir()
    empty_local_dir = tmp_path / "empty_local_out"
    empty_local_dir.mkdir()
    both_local_dir = tmp_path / "both_local_out"
    both_local_dir.mkdir()

    with FakeAppsScriptServer(pin="123456") as server:
        app = ToolSlideApp(
            initial_settings=UserSettings(
                word_output_dir=str(local_dir),
                online_library_url=server.url,
                online_library_pin="123456",
            )
        )
        app.withdraw()
        try:
            app.update_idletasks()
            tab = app.chord_tab

            # Song 1
            tab.entry_title.delete(0, "end")
            tab.entry_title.insert(0, "hãy tôn vinh ngài")
            tab.txt_input.delete("1.0", "end")
            tab.txt_input.insert("1.0", "[Chorus]\nHãy[C] tôn vinh Ngài luôn")
            tab._on_field_changed()

            # Song 2
            tab.btn_add_song.invoke()
            app.update_idletasks()
            tab.entry_title.delete(0, "end")
            tab.entry_title.insert(0, "bởi ân điển")
            tab.txt_input.delete("1.0", "end")
            tab.txt_input.insert("1.0", "Bởi[G] ân điển Chúa ban")
            tab._on_field_changed()

            # Switch export mode to Individual -> entry shows friendly placeholder, restores on Merged
            tab.entry_word_name.delete(0, "end")
            tab.entry_word_name.insert(0, "Tuyen_tap_CN")
            tab.seg_export_mode.set("Từng bài riêng")
            tab._on_export_mode_changed("Từng bài riêng")
            app.update_idletasks()
            assert tab.entry_word_name.get() == "(Tự đặt theo tiêu đề từng bài)"
            tab.seg_export_mode.set("Ghép 1 file")
            tab._on_export_mode_changed("Ghép 1 file")
            app.update_idletasks()
            assert tab.entry_word_name.get() == "Tuyen_tap_CN"
            tab.seg_export_mode.set("Từng bài riêng")
            tab._on_export_mode_changed("Từng bài riêng")
            app.update_idletasks()

            # 1) Local export
            tab.seg_save_target.set("Local")
            tab.btn_export_word.invoke()
            app.update_idletasks()

            local_files = sorted(p.name for p in local_dir.glob("*.docx"))
            assert local_files == ["Bởi Ân Điển.docx", "Hãy Tôn Vinh Ngài.docx"]

            # 2) Online-only export with Local dir pointed to empty_local_dir (async background upload)
            tab.set_default_output_dir(empty_local_dir)
            tab.seg_save_target.set("Online")
            tab.btn_export_word.invoke()
            client = DriveLibraryClient(server.url, pin="123456", cache_root=tmp_path / "verify_cache")
            _pump(
                app,
                lambda: not tab._is_busy and len(client.list_files("word")) == 2,
            )

            assert list(empty_local_dir.iterdir()) == []
            remote_entries = client.list_files("word")
            assert sorted(e.name for e in remote_entries) == [
                "Bởi Ân Điển.docx",
                "Hãy Tôn Vinh Ngài.docx",
            ]

            # 2b) Online-only export with skip_all -> neutral status, NOT green "Đã tải lên Kho Online"
            tab._prompt_online_overwrite = lambda _name, _rem: "skip_all"
            tab.btn_export_word.invoke()
            _pump(
                app,
                lambda: not tab._is_busy and "bỏ qua" in tab.lbl_word_status.cget("text").lower(),
            )
            assert tab._word_status_kind == "neutral"
            assert "Đã tải lên Kho Online" not in tab.lbl_word_status.cget("text")

            # 3) Edit song 2 lyrics, switch to "Cả hai", automate overwrite prompt -> "overwrite_all"
            tab.txt_input.delete("1.0", "end")
            tab.txt_input.insert("1.0", "Bởi[G] ân điển Chúa ban phiên bản mới")
            tab._on_field_changed()

            prompts_seen: list[tuple[str, int]] = []
            tab._prompt_online_overwrite = lambda name, rem: (
                prompts_seen.append((name, rem)) or "overwrite_all"
            )
            tab.set_default_output_dir(both_local_dir)
            tab.seg_save_target.set("Cả hai")
            tab.btn_export_word.invoke()
            _pump(
                app,
                lambda: not tab._is_busy
                and len(prompts_seen) == 1
                and tab._word_status_kind == "success",
            )

            # Overwrite prompt triggered once for first conflict, then overwrite_all handled the second
            assert len(prompts_seen) == 1
            assert sorted(p.name for p in both_local_dir.glob("*.docx")) == [
                "Bởi Ân Điển.docx",
                "Hãy Tôn Vinh Ngài.docx",
            ]

            # Verify both local and server copy of Song 2 contain updated lyrics
            local_song2 = import_songs_from_docx(both_local_dir / "Bởi Ân Điển.docx")
            assert "phiên bản mới" in local_song2[0].raw_text

            refreshed_entries = {e.name: e for e in client.list_files("word", bucket="songs")}
            downloaded = client.download_file(refreshed_entries["Bởi Ân Điển.docx"])
            remote_song2 = import_songs_from_docx(downloaded)
            assert "phiên bản mới" in remote_song2[0].raw_text
            assert client.list_files("word", bucket="list") == []

            # 4) Switch export mode to "Ghép 1 file" + Online -> uploads to word/list bucket
            tab.seg_export_mode.set("Ghép 1 file")
            tab._on_export_mode_changed("Ghép 1 file")
            tab.entry_word_name.delete(0, "end")
            tab.entry_word_name.insert(0, "Chuong_trinh_CN")
            tab.seg_save_target.set("Online")
            tab._on_save_target_changed("Online")
            tab.btn_export_word.invoke()
            _pump(
                app,
                lambda: not tab._is_busy
                and any(e.name == "Chuong_trinh_CN.docx" for e in client.list_files("word", bucket="list")),
            )
            assert [e.name for e in client.list_files("word", bucket="list")] == ["Chuong_trinh_CN.docx"]
            assert sorted(e.name for e in client.list_files("word", bucket="songs")) == [
                "Bởi Ân Điển.docx",
                "Hãy Tôn Vinh Ngài.docx",
            ]
        finally:
            app.destroy()


def test_tab1_online_export_without_url_shows_error_cleanly(tmp_path: Path, monkeypatch):
    captured: list[tuple[str, str, str]] = []
    monkeypatch.setattr(
        chord_tab_module.messagebox,
        "showwarning",
        lambda title, msg, **_kw: captured.append(("warning", title, msg)),
    )
    monkeypatch.setattr(
        chord_tab_module.messagebox,
        "showerror",
        lambda title, msg, **_kw: captured.append(("error", title, msg)),
    )

    app = ToolSlideApp(initial_settings=UserSettings(word_output_dir=str(tmp_path)))
    app.withdraw()
    try:
        app.update_idletasks()
        tab = app.chord_tab

        tab.set_online_config("", "")
        tab.entry_title.delete(0, "end")
        tab.entry_title.insert(0, "Bài Hát Thử Nghiệm")
        tab.txt_input.delete("1.0", "end")
        tab.txt_input.insert("1.0", "Lời bài hát thử nghiệm")
        tab._on_field_changed()

        tab.seg_save_target.set("Online")
        tab.btn_export_word.invoke()
        app.update_idletasks()

        assert len(captured) == 1
        _kind, title, msg = captured[0]
        assert "Online" in title or "Online" in msg
        assert "Cài đặt" in msg or "URL" in msg or "Link" in msg
    finally:
        app.destroy()
