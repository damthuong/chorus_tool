"""Real-UI tests for OnlineLibraryDialog and overwrite confirmation helpers."""

from __future__ import annotations

import io
import json
import time
import zipfile
from pathlib import Path

import customtkinter as ctk
from PIL import Image

from core.drive_library import DriveLibraryClient
from core.user_settings import UserSettings
from core.word_exporter import SongInput, export_songs_to_word
from tests.fake_apps_script_server import FakeAppsScriptServer
from ui.app import ToolSlideApp
from ui.online_library_dialog import (
    OnlineLibraryDialog,
    OverwriteConfirmDialog,
    confirm_online_overwrite,
    upload_files_with_confirmation,
)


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


def _make_pptx_bytes(title_text: str) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
            "</Types>",
        )
        zf.writestr(
            "ppt/presentation.xml",
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation title="{title_text}"/>',
        )
    return buf.getvalue()


def _make_png_16x9(color: tuple[int, int, int]) -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", (320, 180), color).save(buf, format="PNG")
    return buf.getvalue()


def test_online_dialog_search_preview_and_confirm_download_ppt(tmp_path: Path):
    aba_bytes = _make_pptx_bytes("Aba Cha Yêu Ơi")
    an_dien_bytes = _make_pptx_bytes("Bởi Ân Điển")
    aba_thumb = _make_png_16x9((29, 78, 216))
    an_dien_thumb = _make_png_16x9((21, 128, 61))

    with FakeAppsScriptServer(pin="123456") as server:
        server.add_file("ppt", "Aba Cha Yêu Ơi.pptx", aba_bytes, thumbnail_bytes=aba_thumb)
        server.add_file("ppt", "Bởi Ân Điển.pptx", an_dien_bytes, thumbnail_bytes=an_dien_thumb)

        client = DriveLibraryClient(server.url, pin="123456", cache_root=tmp_path / "cache")
        received_paths: list[Path] = []

        root = ctk.CTk()
        root.withdraw()
        try:
            dlg = OnlineLibraryDialog(
                root,
                kind="ppt",
                client=client,
                on_confirm=lambda paths: received_paths.extend(paths),
            )
            _pump(root, lambda: len(dlg._all_entries) == 2 and len(dlg._row_widgets) == 2)

            # Type Vietnamese-normalized search query and trigger real <KeyRelease>
            dlg.entry_search._entry.focus_force()
            dlg.entry_search.delete(0, "end")
            dlg.entry_search.insert(0, "aba cha")
            dlg.entry_search._entry.event_generate("<KeyRelease>")
            _pump(root, lambda: len(dlg._filtered_entries) == 1)

            assert [e.name for e in dlg._filtered_entries] == ["Aba Cha Yêu Ơi.pptx"]
            assert len(dlg._row_widgets) == 1

            # Click the filtered row to trigger background thumbnail preview
            row = dlg._row_widgets[0]
            row["lbl_name"]._label.event_generate("<Button-1>")
            _pump(
                root,
                lambda: dlg.lbl_preview_image is not None
                and bool(dlg.lbl_preview_image.cget("image")),
            )

            # Toggle checkbox on the row and click confirm button
            row["checkbox"].toggle()
            _pump(root, lambda: len(dlg._selected_ids) == 1)
            assert dlg.btn_confirm.cget("state") == "normal"

            dlg.btn_confirm.invoke()
            _pump(root, lambda: len(received_paths) == 1)

            assert received_paths[0].is_file()
            assert received_paths[0].read_bytes() == aba_bytes
        finally:
            try:
                root.destroy()
            except Exception:
                pass


def test_online_dialog_word_preview_displays_lyrics(tmp_path: Path):
    docx_file = tmp_path / "Ngợi Khen Chúa.docx"
    export_songs_to_word(
        [
            SongInput(
                title="Ngợi Khen Chúa",
                raw_text="[Chorus]\nNgợi khen Chúa Giê-xu muôn đời\nTình yêu Ngài lớn lao thay",
            )
        ],
        docx_file,
    )

    with FakeAppsScriptServer(pin="123456") as server:
        server.add_file("word", "Ngợi Khen Chúa.docx", docx_file.read_bytes())
        client = DriveLibraryClient(server.url, pin="123456", cache_root=tmp_path / "cache")

        root = ctk.CTk()
        root.withdraw()
        try:
            dlg = OnlineLibraryDialog(
                root,
                kind="word",
                client=client,
                on_confirm=lambda _paths: None,
            )
            _pump(root, lambda: len(dlg._row_widgets) == 1)

            dlg._row_widgets[0]["lbl_name"]._label.event_generate("<Button-1>")
            _pump(
                root,
                lambda: dlg.txt_preview_word is not None
                and "Ngợi khen Chúa Giê-xu muôn đời"
                in dlg.txt_preview_word.get("1.0", "end-1c"),
            )

            preview_text = dlg.txt_preview_word.get("1.0", "end-1c")
            assert "Ngợi Khen Chúa" in preview_text
            assert "Tình yêu Ngài lớn lao thay" in preview_text
        finally:
            try:
                root.destroy()
            except Exception:
                pass


def test_upload_files_with_confirmation_handles_overwrite_skip_and_overwrite_all(tmp_path: Path):
    with FakeAppsScriptServer(pin="123456") as server:
        server.add_file("word", "Bai_1.docx", b"old-1")
        server.add_file("word", "Bai_2.docx", b"old-2")
        server.add_file("word", "Bai_3.docx", b"old-3")
        server.add_file("word", "Bai_4.docx", b"old-4")

        client = DriveLibraryClient(server.url, pin="123456", cache_root=tmp_path / "cache")

        f1 = tmp_path / "Bai_1.docx"
        f2 = tmp_path / "Bai_2.docx"
        f3 = tmp_path / "Bai_3.docx"
        f4 = tmp_path / "Bai_4.docx"
        f1.write_bytes(b"new-1")
        f2.write_bytes(b"new-2")
        f3.write_bytes(b"new-3")
        f4.write_bytes(b"new-4")

        # 1) skip Bai_1, overwrite Bai_2, overwrite_all on Bai_3 -> Bai_4 overwrites without prompt
        prompts: list[tuple[str, int]] = []
        responses = iter(["skip", "overwrite", "overwrite_all"])

        def _prompt(filename: str, remaining: int) -> str:
            prompts.append((filename, remaining))
            return next(responses)

        uploaded, skipped, errors = upload_files_with_confirmation(
            None,
            client,
            "word",
            [
                (f1, "Bai_1.docx"),
                (f2, "Bai_2.docx"),
                (f3, "Bai_3.docx"),
                (f4, "Bai_4.docx"),
            ],
            prompt_fn=_prompt,
        )

        assert uploaded == 3
        assert skipped == 1
        assert errors == []
        assert prompts == [
            ("Bai_1.docx", 3),
            ("Bai_2.docx", 2),
            ("Bai_3.docx", 1),
        ]

        # Verify actual server contents match skip / overwrite / overwrite_all decisions
        entries_by_name = {e.name: e for e in client.list_files("word")}
        assert client.download_file(entries_by_name["Bai_1.docx"]).read_bytes() == b"old-1"
        assert client.download_file(entries_by_name["Bai_2.docx"]).read_bytes() == b"new-2"
        assert client.download_file(entries_by_name["Bai_3.docx"]).read_bytes() == b"new-3"
        assert client.download_file(entries_by_name["Bai_4.docx"]).read_bytes() == b"new-4"


def test_confirm_online_overwrite_dialog_real_button_click():
    root = ctk.CTk()
    root.withdraw()
    try:
        dlg = OverwriteConfirmDialog(root, "Aba Cha Yêu Ơi.pptx", remaining_count=2)

        def _force_close_dlg():
            if dlg.winfo_exists():
                dlg.destroy()

        click_id = root.after(50, lambda: dlg.btn_overwrite.invoke())
        timeout_id = root.after(3000, _force_close_dlg)
        root.wait_window(dlg)
        for aid in (click_id, timeout_id):
            try:
                root.after_cancel(aid)
            except Exception:
                pass
        assert dlg.result == "overwrite"

        # Also verify confirm_online_overwrite wrapper with single file (remaining_count=0)
        def _click_skip():
            for child in root.winfo_children():
                if isinstance(child, OverwriteConfirmDialog):
                    assert child.btn_overwrite_all is None
                    assert child.btn_skip_all is None
                    child.btn_skip.invoke()
                    return

        def _force_close_any():
            for child in root.winfo_children():
                if isinstance(child, OverwriteConfirmDialog) and child.winfo_exists():
                    child.destroy()

        click_id2 = root.after(50, _click_skip)
        timeout_id2 = root.after(3000, _force_close_any)
        choice = confirm_online_overwrite(root, "Single.docx", remaining_count=0)
        for aid in (click_id2, timeout_id2):
            try:
                root.after_cancel(aid)
            except Exception:
                pass
        assert choice == "skip"
    finally:
        try:
            root.destroy()
        except Exception:
            pass


def test_settings_dialog_saves_online_config_and_tests_connection(tmp_path: Path, monkeypatch):
    settings_path = tmp_path / "settings.json"
    monkeypatch.setenv("TOOL_SLIDE_SETTINGS_PATH", str(settings_path))

    with FakeAppsScriptServer(pin="123456") as server:
        server.add_file("word", "Bai_1.docx", b"word-bytes")
        server.add_file("ppt", "Slide_1.pptx", _make_pptx_bytes("Slide 1"))
        server.add_file("ppt", "Slide_2.pptx", _make_pptx_bytes("Slide 2"))

        app = ToolSlideApp(initial_settings=UserSettings(word_output_dir=str(tmp_path)))
        app.withdraw()
        try:
            app.update_idletasks()
            synced_configs: list[tuple[str, str]] = []
            monkeypatch.setattr(
                app.chord_tab,
                "set_online_config",
                lambda url, pin: synced_configs.append((url, pin)),
                raising=False,
            )

            app.btn_settings.invoke()
            app.update()

            dlg = app._settings_dialog
            assert dlg is not None
            assert dlg.entry_word_dir.get() == str(tmp_path)

            dlg.entry_online_url.delete(0, "end")
            dlg.entry_online_url.insert(0, server.url)
            dlg.entry_online_pin.delete(0, "end")
            dlg.entry_online_pin.insert(0, "123456")

            assert dlg.entry_online_pin.cget("show") == "•"
            dlg.btn_toggle_pin.invoke()
            app.update_idletasks()
            assert dlg.entry_online_pin.cget("show") == ""
            dlg.btn_toggle_pin.invoke()
            app.update_idletasks()
            assert dlg.entry_online_pin.cget("show") == "•"

            dlg.btn_test_online.invoke()
            _pump(
                app,
                lambda: "1" in dlg.lbl_online_status.cget("text")
                and "2" in dlg.lbl_online_status.cget("text"),
            )

            dlg._save()
            app.update()

            assert app._user_settings.word_output_dir == str(tmp_path)
            assert app._user_settings.online_library_url == server.url
            assert app._user_settings.online_library_pin == "123456"
            assert synced_configs == [(server.url, "123456")]
            assert settings_path.is_file()
            saved = json.loads(settings_path.read_text(encoding="utf-8"))
            assert saved["word_output_dir"] == str(tmp_path)
            assert saved["online_library_url"] == server.url
            assert saved["online_library_pin"] == "123456"
        finally:
            try:
                app.destroy()
            except Exception:
                pass


def test_online_dialog_switches_between_songs_and_list_buckets(tmp_path: Path):
    song_bytes = _make_pptx_bytes("Bài Lẻ 1")
    list_bytes = _make_pptx_bytes("Chương Trình CN")

    with FakeAppsScriptServer(pin="123456") as server:
        server.add_file("ppt", "Bai_Le_1.pptx", song_bytes, bucket="songs")
        server.add_file("ppt", "Chuong_Trinh_CN.pptx", list_bytes, bucket="list")

        client = DriveLibraryClient(server.url, pin="123456", cache_root=tmp_path / "cache")
        received_paths: list[Path] = []

        root = ctk.CTk()
        root.withdraw()
        try:
            dlg = OnlineLibraryDialog(
                root,
                kind="ppt",
                bucket="songs",
                client=client,
                on_confirm=lambda paths: received_paths.extend(paths),
            )
            _pump(root, lambda: len(dlg._row_widgets) == 1)
            assert dlg.seg_bucket.get() == "Bài lẻ (Songs)"
            assert [e.name for e in dlg._all_entries] == ["Bai_Le_1.pptx"]

            # Select a row in Songs, then switch to List -> selection clears and List entries load
            dlg._row_widgets[0]["checkbox"].toggle()
            _pump(root, lambda: len(dlg._selected_ids) == 1)

            dlg.seg_bucket.set("File ghép (List)")
            dlg._on_bucket_changed("File ghép (List)")
            _pump(
                root,
                lambda: len(dlg._all_entries) == 1
                and dlg._all_entries[0].name == "Chuong_Trinh_CN.pptx"
                and len(dlg._row_widgets) == 1,
            )
            assert len(dlg._selected_ids) == 0

            # Retheme open dialog cleanly (includes seg_bucket)
            dlg.apply_theme()
            root.update_idletasks()

            dlg._row_widgets[0]["checkbox"].toggle()
            _pump(root, lambda: len(dlg._selected_ids) == 1)
            dlg.btn_confirm.invoke()
            _pump(root, lambda: len(received_paths) == 1)
            assert received_paths[0].read_bytes() == list_bytes
        finally:
            try:
                root.destroy()
            except Exception:
                pass


def test_app_falls_back_to_app_config_online_url_and_allows_override(tmp_path: Path, monkeypatch):
    from core.updater import AppConfig
    import ui.app as app_module

    with FakeAppsScriptServer(pin="123456") as shared_server, FakeAppsScriptServer(pin="999999") as custom_server:
        shared_server.add_file("word", "Shared.docx", b"shared", bucket="songs")
        shared_server.add_file("ppt", "Shared_List.pptx", _make_pptx_bytes("Shared"), bucket="list")

        monkeypatch.setattr(
            app_module,
            "load_app_config",
            lambda: AppConfig(online_library_url=shared_server.url),
        )

        app = ToolSlideApp(initial_settings=UserSettings(word_output_dir=str(tmp_path)))
        app.withdraw()
        try:
            app.update_idletasks()
            assert app._effective_online_url() == shared_server.url
            assert app.chord_tab._online_url == shared_server.url
            assert app.slide_tab is not None and app.slide_tab._online_url == shared_server.url
            assert app.ppt_tab is not None and app.ppt_tab._online_url == shared_server.url

            # SettingsDialog shows shared placeholder and tests shared URL even when entry is blank
            app.btn_settings.invoke()
            app.update()
            dlg = app._settings_dialog
            assert dlg is not None
            assert dlg.entry_online_url.get() == ""
            assert "app_config.json" in str(dlg.entry_online_url.cget("placeholder_text"))

            dlg.btn_test_online.invoke()
            _pump(
                app,
                lambda: "1 file Word" in dlg.lbl_online_status.cget("text")
                and "1 file PPT" in dlg.lbl_online_status.cget("text"),
            )

            # Entering a custom URL overrides app_config.json
            dlg.entry_online_url.insert(0, custom_server.url)
            dlg._save()
            app.update()
            assert app._effective_online_url() == custom_server.url
            assert app.chord_tab._online_url == custom_server.url
        finally:
            try:
                app.destroy()
            except Exception:
                pass

