"""Real-app E2E tests for Tab 2 (Tạo Slide) & Tab 3 (Ghép Slide) Online Library + 3-Theme Audit."""

from __future__ import annotations

import time
from pathlib import Path

import customtkinter as ctk

from core.drive_library import DriveLibraryClient
from core.slide_builder import SlideSpec, create_song_presentation
from core.user_settings import UserSettings
from tests.fake_apps_script_server import FakeAppsScriptServer
import ui.ppt_tab as ppt_tab_module
import ui.slide_tab as slide_tab_module
from ui import theme
from ui.app import TAB_MERGE, TAB_SLIDE, TAB_WORD, ToolSlideApp
from ui.online_library_dialog import OnlineLibraryDialog


def _pump(root: ctk.CTk, predicate, timeout: float = 6.0) -> None:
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


def _make_real_pptx(path: Path, title: str, lines: list[str]) -> Path:
    slides = [SlideSpec(kind="lyric", lines=lines)]
    return create_song_presentation(slides, path, template_path=None)


def _find_online_dialog(app: ToolSlideApp) -> OnlineLibraryDialog | None:
    parents = [app, app.chord_tab, app.slide_tab, app.ppt_tab]
    for parent in parents:
        if parent is None:
            continue
        for child in parent.winfo_children():
            if isinstance(child, OnlineLibraryDialog) and child.winfo_exists():
                return child
    return None


def test_tab3_pick_online_ppt_adds_to_merge_list_and_reuses_cache(tmp_path: Path, monkeypatch):
    monkeypatch.setenv("TOOL_SLIDE_DRIVE_CACHE_DIR", str(tmp_path / "drive_cache"))
    monkeypatch.setattr(ppt_tab_module, "render_first_slide_previews", lambda *_a, **_kw: [])

    p1 = _make_real_pptx(tmp_path / "aba.pptx", "Aba Cha Yêu Ơi", ["Aba Cha yêu ơi", "Lòng con tôn vinh Ngài"])
    p2 = _make_real_pptx(tmp_path / "an_dien.pptx", "Bởi Ân Điển", ["Bởi ân điển Chúa ban"])

    with FakeAppsScriptServer(pin="123456") as server:
        server.add_file("ppt", "Aba Cha Yêu Ơi.pptx", p1.read_bytes())
        server.add_file("ppt", "Bởi Ân Điển.pptx", p2.read_bytes())

        worship_dir = tmp_path / "Worship"
        worship_dir.mkdir()
        app = ToolSlideApp(
            initial_settings=UserSettings(
                worship_root_dir=str(worship_dir),
                online_library_url=server.url,
                online_library_pin="123456",
            )
        )
        app.withdraw()
        try:
            app._switch_tab(TAB_MERGE)
            app.update_idletasks()
            tab = app.ppt_tab
            assert tab is not None
            assert tab.output_dir == worship_dir / "Powerpoint" / "List"

            # Clear output_dir explicitly to also verify _resolve_default_save_dir never points into drive_cache
            tab.set_default_output_dir(None)
            assert tab.output_dir is None

            # 1st pick from Online Library
            tab.btn_pick_online.invoke()
            _pump(app, lambda: _find_online_dialog(app) is not None)
            dlg = _find_online_dialog(app)
            assert dlg is not None
            _pump(app, lambda: len(dlg._row_widgets) == 2)

            dlg.entry_search._entry.focus_force()
            dlg.entry_search.delete(0, "end")
            dlg.entry_search.insert(0, "aba cha")
            dlg.entry_search._entry.event_generate("<KeyRelease>")
            _pump(app, lambda: len(dlg._filtered_entries) == 1 and len(dlg._row_widgets) == 1)

            dlg._row_widgets[0]["checkbox"].toggle()
            _pump(app, lambda: len(dlg._selected_ids) == 1)
            dlg.btn_confirm.invoke()

            _pump(app, lambda: len(tab.file_paths) == 1 and _find_online_dialog(app) is None)
            assert tab.file_paths[0].is_file()
            assert "Aba Cha Yêu Ơi" in tab.file_paths[0].name
            assert len(tab._file_row_widgets) == 1
            assert "Aba Cha Yêu Ơi" in tab._file_row_widgets[0]["name"].cget("text")

            # Critical 2: default save dir must NEVER point into drive_cache when only Online files are added
            resolved_default_dir = tab._resolve_default_save_dir(tab.file_paths[0])
            cache_root = (tmp_path / "drive_cache").resolve()
            assert resolved_default_dir.resolve() != cache_root
            assert cache_root not in resolved_default_dir.resolve().parents
            assert "drive_cache" not in tab.lbl_folder.cget("text").lower()

            hits_after_first = server.download_hits
            assert hits_after_first == 1

            # 2nd pick of the same file -> must reuse cache without hitting server download again
            tab.btn_pick_online.invoke()
            _pump(app, lambda: _find_online_dialog(app) is not None)
            dlg2 = _find_online_dialog(app)
            assert dlg2 is not None
            _pump(app, lambda: len(dlg2._row_widgets) == 2)

            dlg2.entry_search._entry.focus_force()
            dlg2.entry_search.delete(0, "end")
            dlg2.entry_search.insert(0, "aba cha")
            dlg2.entry_search._entry.event_generate("<KeyRelease>")
            _pump(app, lambda: len(dlg2._filtered_entries) == 1 and len(dlg2._row_widgets) == 1)

            dlg2._row_widgets[0]["checkbox"].toggle()
            _pump(app, lambda: len(dlg2._selected_ids) == 1)
            dlg2.btn_confirm.invoke()

            _pump(app, lambda: len(tab.file_paths) == 2 and _find_online_dialog(app) is None)
            assert server.download_hits == hits_after_first
        finally:
            app.destroy()


def test_tab3_online_save_target_uploads_and_confirms_overwrite(tmp_path: Path, monkeypatch):
    monkeypatch.setenv("TOOL_SLIDE_DRIVE_CACHE_DIR", str(tmp_path / "drive_cache"))
    monkeypatch.setattr(ppt_tab_module, "render_first_slide_previews", lambda *_a, **_kw: [])

    local_dir = tmp_path / "local_merge_out"
    local_dir.mkdir()
    src_ppt = _make_real_pptx(tmp_path / "source.pptx", "Bài 1", ["Dòng 1", "Dòng 2"])

    def _fake_merge(_files, out_path: Path, **_kw) -> Path:
        return _make_real_pptx(out_path, "Merged", ["Slide ghép 1", "Slide ghép 2"])

    monkeypatch.setattr(ppt_tab_module, "merge_presentations", _fake_merge)

    captured_alerts: list[tuple[str, str, str]] = []
    monkeypatch.setattr(
        ppt_tab_module.messagebox,
        "showwarning",
        lambda title, msg, **_kw: captured_alerts.append(("warning", title, msg)),
    )
    monkeypatch.setattr(
        ppt_tab_module.messagebox,
        "showerror",
        lambda title, msg, **_kw: captured_alerts.append(("error", title, msg)),
    )

    with FakeAppsScriptServer(pin="123456") as server:
        app = ToolSlideApp(
            initial_settings=UserSettings(
                ppt_output_dir=str(local_dir),
                online_library_url=server.url,
                online_library_pin="123456",
            )
        )
        app.withdraw()
        try:
            app._switch_tab(TAB_MERGE)
            app.update_idletasks()
            tab = app.ppt_tab
            assert tab is not None

            assert tab.seg_save_target.cget("values") == ["Local", "Online", "Cả hai"]
            assert tab.seg_save_target.get() == "Local"

            src_ppt_2 = _make_real_pptx(tmp_path / "source_2.pptx", "Bài 2", ["Dòng 3", "Dòng 4"])
            tab.file_paths = [src_ppt, src_ppt_2]
            tab._refresh_list()
            tab.entry_output_name.delete(0, "end")
            tab.entry_output_name.insert(0, "Chuong_trinh_CN")

            # Missing URL -> clean warning, no crash
            tab.set_online_config("", "")
            tab.seg_save_target.set("Online")
            tab._on_save_target_changed("Online")
            tab.btn_merge.invoke()
            app.update_idletasks()
            assert len(captured_alerts) == 1
            assert "Online" in captured_alerts[0][1] or "Online" in captured_alerts[0][2]

            # Valid Online-only merge -> uploads to ppt/list bucket on server, Local dir stays untouched
            tab.set_online_config(server.url, "123456")
            tab.btn_merge.invoke()
            client = DriveLibraryClient(server.url, pin="123456", cache_root=tmp_path / "verify_cache")
            _pump(
                app,
                lambda: not tab._is_busy
                and any(e.name == "Chuong_trinh_CN.pptx" for e in client.list_files("ppt", bucket="list")),
            )
            assert client.list_files("ppt", bucket="songs") == []
            assert list(local_dir.iterdir()) == []

            # Second Online-only merge with same name -> skip must NOT report green success
            skip_prompts: list[tuple[str, int]] = []
            tab._prompt_online_overwrite = lambda name, rem: (
                skip_prompts.append((name, rem)) or "skip"
            )
            tab.btn_merge.invoke()
            _pump(app, lambda: not tab._is_busy and len(skip_prompts) == 1)
            assert tab._status_kind == "neutral"
            assert "Đã tải lên Kho Online" not in tab.lbl_status.cget("text")
            assert "bỏ qua" in tab.lbl_status.cget("text").lower()

            # Third Online-only merge with same name -> overwrite succeeds
            prompts_seen: list[tuple[str, int]] = []
            tab._prompt_online_overwrite = lambda name, rem: (
                prompts_seen.append((name, rem)) or "overwrite"
            )
            tab.btn_merge.invoke()
            _pump(
                app,
                lambda: not tab._is_busy
                and len(prompts_seen) == 1
                and tab._status_kind == "success",
            )
            assert prompts_seen[0][0] == "Chuong_trinh_CN.pptx"
            assert list(local_dir.iterdir()) == []
        finally:
            app.destroy()


def test_tab2_online_save_target_validates_config_and_uploads(tmp_path: Path, monkeypatch):
    monkeypatch.setenv("TOOL_SLIDE_DRIVE_CACHE_DIR", str(tmp_path / "drive_cache"))
    local_dir = tmp_path / "local_slide_out"
    local_dir.mkdir()

    captured_alerts: list[tuple[str, str, str]] = []
    monkeypatch.setattr(
        slide_tab_module.messagebox,
        "showwarning",
        lambda title, msg, **_kw: captured_alerts.append(("warning", title, msg)),
    )
    monkeypatch.setattr(
        slide_tab_module.messagebox,
        "showerror",
        lambda title, msg, **_kw: captured_alerts.append(("error", title, msg)),
    )

    with FakeAppsScriptServer(pin="123456") as server:
        app = ToolSlideApp(
            initial_settings=UserSettings(
                song_slide_output_dir=str(local_dir),
                online_library_url=server.url,
                online_library_pin="123456",
            )
        )
        app.withdraw()
        try:
            app._switch_tab(TAB_SLIDE)
            app.update_idletasks()
            tab = app.slide_tab
            assert tab is not None

            assert tab.seg_save_target.cget("values") == ["Local", "Online", "Cả hai"]
            assert tab.seg_save_target.get() == "Local"

            tab.entry_title.delete(0, "end")
            tab.entry_title.insert(0, "Aba Cha Yêu Ơi")
            tab._on_title_typed()
            tab.txt_script.delete("1.0", "end")
            tab.txt_script.insert("1.0", "Aba Cha yêu ơi\nLòng con tôn vinh Ngài")
            tab._on_script_typed()

            # Missing URL -> Vietnamese warning cleanly
            tab.set_online_config("", "")
            tab.seg_save_target.set("Online")
            tab._on_save_target_changed("Online")
            tab.btn_create_ppt.invoke()
            app.update_idletasks()
            assert len(captured_alerts) == 1
            assert "Online" in captured_alerts[0][1] or "Online" in captured_alerts[0][2]

            # Online-only export -> uploads to ppt/songs bucket on server, Local dir stays empty
            tab.set_online_config(server.url, "123456")
            tab.btn_create_ppt.invoke()
            client = DriveLibraryClient(server.url, pin="123456", cache_root=tmp_path / "verify_cache")
            _pump(
                app,
                lambda: not tab._is_busy
                and any(e.name == "Aba Cha Yêu Ơi.pptx" for e in client.list_files("ppt", bucket="songs")),
            )
            assert client.list_files("ppt", bucket="list") == []
            assert list(local_dir.iterdir()) == []

            # Export with Online-only + cancel -> neutral status, NOT green success
            cancel_prompts: list[tuple[str, int]] = []
            tab._prompt_online_overwrite = lambda name, rem: (
                cancel_prompts.append((name, rem)) or "cancel"
            )
            tab.btn_create_ppt.invoke()
            _pump(app, lambda: not tab._is_busy and len(cancel_prompts) == 1)
            assert tab._status_kind == "neutral"
            assert "Đã tải lên Kho Online" not in tab.lbl_status.cget("text")
            assert "hủy" in tab.lbl_status.cget("text").lower()

            # Export with "Cả hai" -> saves Local AND asks overwrite confirmation for Online
            prompts_seen: list[tuple[str, int]] = []
            tab._prompt_online_overwrite = lambda name, rem: (
                prompts_seen.append((name, rem)) or "overwrite"
            )
            tab.seg_save_target.set("Cả hai")
            tab._on_save_target_changed("Cả hai")
            tab.btn_create_ppt.invoke()
            _pump(
                app,
                lambda: not tab._is_busy
                and len(prompts_seen) == 1
                and tab._status_kind == "success"
                and (local_dir / "Aba Cha Yêu Ơi.pptx").is_file(),
            )
            assert prompts_seen[0][0] == "Aba Cha Yêu Ơi.pptx"
        finally:
            app.destroy()


def test_three_theme_audit_on_new_online_widgets(tmp_path: Path):
    app = ToolSlideApp(
        initial_settings=UserSettings(
            theme_id="light_blue",
            word_output_dir=str(tmp_path),
            song_slide_output_dir=str(tmp_path),
            ppt_output_dir=str(tmp_path),
        )
    )
    app.withdraw()
    try:
        for theme_id in ("light_blue", "dark_blue", "dark_indigo"):
            app._on_theme_selected(theme.THEME_LABELS[theme_id])
            app.update_idletasks()
            assert theme.CURRENT_THEME_ID == theme_id

            # Tab 1
            app._switch_tab(TAB_WORD)
            app.update_idletasks()
            c_tab = app.chord_tab
            assert c_tab._song_bar.cget("height") == 52
            for btn in (c_tab.btn_import_docx, c_tab.btn_import_online):
                assert btn.cget("fg_color") == theme.BG_SUBTLE
                assert btn.cget("text_color") == theme.TEXT_PRIMARY
                assert btn.cget("border_color") == theme.BORDER
            for seg in (c_tab.seg_export_mode, c_tab.seg_save_target):
                assert seg.cget("fg_color") == theme.BG_SUBTLE
                assert seg.cget("selected_color") == theme.BG_SURFACE
                assert seg.cget("text_color") == theme.TEXT_PRIMARY

            # Tab 2
            app._switch_tab(TAB_SLIDE)
            app.update_idletasks()
            s_tab = app.slide_tab
            assert s_tab is not None
            assert s_tab._song_bar.cget("height") == 52
            assert s_tab.seg_save_target.cget("fg_color") == theme.BG_SUBTLE
            assert s_tab.seg_save_target.cget("selected_color") == theme.BG_SURFACE
            assert s_tab.seg_save_target.cget("text_color") == theme.TEXT_PRIMARY

            # Tab 3
            app._switch_tab(TAB_MERGE)
            app.update_idletasks()
            p_tab = app.ppt_tab
            assert p_tab is not None
            assert p_tab._top_bar.cget("height") == 52
            assert p_tab.btn_pick_online.cget("fg_color") == theme.BG_SUBTLE
            assert p_tab.btn_pick_online.cget("text_color") == theme.TEXT_PRIMARY
            assert p_tab.btn_pick_online.cget("border_color") == theme.BORDER
            assert p_tab.seg_save_target.cget("fg_color") == theme.BG_SUBTLE
            assert p_tab.seg_save_target.cget("selected_color") == theme.BG_SURFACE
            assert p_tab.seg_save_target.cget("text_color") == theme.TEXT_PRIMARY
    finally:
        app.destroy()


def test_tab3_single_ppt_warns_and_can_route_to_songs(tmp_path: Path, monkeypatch):
    worship_dir = tmp_path / "Worship"
    worship_dir.mkdir()
    src_ppt = _make_real_pptx(tmp_path / "Aba Cha Yêu Ơi.pptx", "Aba Cha Yêu Ơi", ["Aba Cha"])

    def _fake_merge(files, out_path, progress_callback=None, background_image_path=None):
        out = _make_real_pptx(Path(out_path), "Single", ["Aba Cha"])
        if progress_callback:
            progress_callback(1, 1, "done")
        return out

    monkeypatch.setattr(ppt_tab_module, "merge_presentations", _fake_merge)

    with FakeAppsScriptServer(pin="123456") as server:
        app = ToolSlideApp(
            initial_settings=UserSettings(
                worship_root_dir=str(worship_dir),
                online_library_url=server.url,
                online_library_pin="123456",
            )
        )
        app.withdraw()
        try:
            app._switch_tab(TAB_MERGE)
            app.update_idletasks()
            tab = app.ppt_tab
            assert tab is not None

            tab.file_paths = [src_ppt]
            tab._refresh_list()
            tab.entry_output_name.delete(0, "end")
            tab.entry_output_name.insert(0, "Aba Cha Yêu Ơi")
            tab.seg_save_target.set("Cả hai")
            tab._on_save_target_changed("Cả hai")

            # Choosing Cancel -> aborts without saving
            monkeypatch.setattr(ppt_tab_module.messagebox, "askyesnocancel", lambda *_a, **_kw: None)
            tab.btn_merge.invoke()
            app.update_idletasks()
            assert not (worship_dir / "Powerpoint" / "Songs").exists()
            assert not (worship_dir / "Powerpoint" / "List").exists()

            # Choosing Yes -> saves to Powerpoint/Songs (Local & Online ppt/songs)
            monkeypatch.setattr(ppt_tab_module.messagebox, "askyesnocancel", lambda *_a, **_kw: True)
            tab.btn_merge.invoke()
            client = DriveLibraryClient(server.url, pin="123456", cache_root=tmp_path / "verify_cache")
            _pump(
                app,
                lambda: not tab._is_busy
                and any(e.name == "Aba Cha Yêu Ơi.pptx" for e in client.list_files("ppt", bucket="songs")),
            )
            assert (worship_dir / "Powerpoint" / "Songs" / "Aba Cha Yêu Ơi.pptx").is_file()
            assert not (worship_dir / "Powerpoint" / "List").exists()
            assert client.list_files("ppt", bucket="list") == []
        finally:
            app.destroy()


def test_tab2_rescans_template_dir_when_files_added_after_first_visit(tmp_path: Path):
    worship_dir = tmp_path / "Worship"
    songs_dir = worship_dir / "Powerpoint" / "Songs"
    songs_dir.mkdir(parents=True)

    app = ToolSlideApp(initial_settings=UserSettings(worship_root_dir=str(worship_dir)))
    app.withdraw()
    try:
        app._switch_tab(TAB_SLIDE)
        app.update_idletasks()
        tab = app.slide_tab
        assert tab is not None
        assert tab._dir_templates == []

        # User copies .pptx files into Worship/Powerpoint/Songs while app is open
        copied = _make_real_pptx(songs_dir / "Aba Cha Yêu Ơi.pptx", "Aba Cha Yêu Ơi", ["Aba Cha"])

        # Switching away and back to Tab 2 discovers the newly copied template automatically
        app._switch_tab(TAB_WORD)
        app._switch_tab(TAB_SLIDE)
        app.update_idletasks()
        assert tab._dir_templates == [copied.resolve()]
    finally:
        app.destroy()


def test_tab3_online_preview_all_slides_releases_and_restores_dialog_grab(tmp_path: Path, monkeypatch):
    from PIL import Image

    slide_png = tmp_path / "slide_1.png"
    Image.new("RGB", (320, 180), (30, 64, 175)).save(slide_png, format="PNG")
    monkeypatch.setattr(ppt_tab_module, "render_presentation_previews", lambda *_a, **_kw: [slide_png])

    with FakeAppsScriptServer(pin="123456") as server:
        ppt_bytes = _make_real_pptx(tmp_path / "seed.pptx", "Aba Cha", ["Aba Cha"]).read_bytes()
        server.add_file("ppt", "Aba Cha Yêu Ơi.pptx", ppt_bytes, bucket="songs")

        app = ToolSlideApp(
            initial_settings=UserSettings(
                worship_root_dir=str(tmp_path / "Worship"),
                online_library_url=server.url,
                online_library_pin="123456",
            )
        )
        app.withdraw()
        try:
            app._switch_tab(TAB_MERGE)
            app.update_idletasks()
            tab = app.ppt_tab
            assert tab is not None

            tab.btn_pick_online.invoke()
            dlg = tab._online_dialog
            assert dlg is not None
            _pump(app, lambda: len(dlg._row_widgets) == 1)

            dlg._row_widgets[0]["lbl_name"].event_generate("<Button-1>")
            _pump(
                app,
                lambda: dlg.btn_preview_all_slides is not None
                and dlg.btn_preview_all_slides.cget("state") == "normal",
            )

            dlg.btn_preview_all_slides.invoke()
            _pump(
                app,
                lambda: tab._dest_preview_dialog is not None
                and tab._dest_preview_dialog.winfo_exists(),
            )
            preview_dlg = tab._dest_preview_dialog
            assert preview_dlg is not None
            assert preview_dlg._parent_dialog is dlg

            # Closing SlidePreviewDialog must leave OnlineLibraryDialog open and responsive
            preview_dlg.destroy()
            app.update_idletasks()
            assert dlg.winfo_exists()
            dlg.destroy()
        finally:
            app.destroy()


def test_tab2_online_upload_cancel_midway_shows_exact_total(tmp_path: Path):
    with FakeAppsScriptServer(pin="123456") as server:
        seed_bytes = _make_real_pptx(tmp_path / "seed.pptx", "Seed", ["Seed"]).read_bytes()
        server.add_file("ppt", "Bài Một.pptx", seed_bytes, bucket="songs")
        server.add_file("ppt", "Bài Hai.pptx", seed_bytes, bucket="songs")

        app = ToolSlideApp(
            initial_settings=UserSettings(
                worship_root_dir=str(tmp_path / "Worship"),
                online_library_url=server.url,
                online_library_pin="123456",
            )
        )
        app.withdraw()
        try:
            app._switch_tab(TAB_SLIDE)
            app.update_idletasks()
            tab = app.slide_tab
            assert tab is not None

            tab.import_songs([("Bài Một", "Lời 1"), ("Bài Hai", "Lời 2")])
            tab.seg_save_target.set("Online")
            tab._on_save_target_changed("Online")

            choices = iter(["overwrite", "cancel"])
            tab._prompt_online_overwrite = lambda _name, _rem: next(choices)

            tab.btn_create_ppt.invoke()
            _pump(app, lambda: not tab._is_busy and "1/2" in tab.lbl_status.cget("text"), timeout=25.0)
            assert "1/2" in tab.lbl_status.cget("text")
        finally:
            app.destroy()


def test_tab2_upload_exception_preserves_local_export_and_reports_upload_error(
    tmp_path: Path, monkeypatch
):
    worship_dir = tmp_path / "Worship"
    errors_shown: list[tuple[str, str]] = []
    monkeypatch.setattr(
        slide_tab_module.messagebox,
        "showerror",
        lambda title, msg, **_kw: errors_shown.append((title, msg)),
    )
    monkeypatch.setattr(
        slide_tab_module,
        "upload_files_with_confirmation",
        lambda *_a, **_kw: (_ for _ in ()).throw(RuntimeError("drive boom")),
    )

    app = ToolSlideApp(
        initial_settings=UserSettings(
            worship_root_dir=str(worship_dir),
            online_library_url="http://127.0.0.1:9/fake",
            online_library_pin="123456",
        )
    )
    app.withdraw()
    try:
        app._switch_tab(TAB_SLIDE)
        app.update_idletasks()
        tab = app.slide_tab
        assert tab is not None

        tab.import_songs([("Bài Lỗi Upload", "Dòng 1")])
        tab.seg_save_target.set("Cả hai")
        tab._on_save_target_changed("Cả hai")
        tab.btn_create_ppt.invoke()

        _pump(app, lambda: not tab._is_busy and len(errors_shown) == 1, timeout=25.0)
        assert (worship_dir / "Powerpoint" / "Songs" / "Bài Lỗi Upload.pptx").is_file()
        assert tab.last_output_path == worship_dir / "Powerpoint" / "Songs" / "Bài Lỗi Upload.pptx"
        assert errors_shown[0][0] == "Lỗi tải lên Kho Online"
        assert "drive boom" in errors_shown[0][1]
    finally:
        app.destroy()


def test_tab3_busy_guard_custom_dir_on_single_song_yes_and_upload_error_isolation(
    tmp_path: Path, monkeypatch
):
    worship_dir = tmp_path / "Worship"
    custom_dir = tmp_path / "CustomMergeOut"
    custom_dir.mkdir()
    src_ppt = _make_real_pptx(tmp_path / "single.pptx", "Bài Lẻ", ["Dòng 1"])

    app = ToolSlideApp(
        initial_settings=UserSettings(
            worship_root_dir=str(worship_dir),
            online_library_url="http://127.0.0.1:9/fake",
            online_library_pin="123456",
        )
    )
    app.withdraw()
    try:
        app._switch_tab(TAB_MERGE)
        app.update_idletasks()
        tab = app.ppt_tab
        assert tab is not None

        # 1. _is_busy guard blocks double-click immediately
        warnings: list[str] = []
        monkeypatch.setattr(
            ppt_tab_module.messagebox,
            "showwarning",
            lambda title, _msg, **_kw: warnings.append(title),
        )
        tab._is_busy = True
        tab._start_merge()
        assert warnings == []
        tab._is_busy = False

        # 2. User chooses custom output dir, then answers Yes on 1-file Songs prompt -> respects custom_dir
        tab.file_paths = [src_ppt]
        tab._refresh_list()
        monkeypatch.setattr(ppt_tab_module.filedialog, "askdirectory", lambda **_kw: str(custom_dir))
        tab._choose_output_dir()
        assert tab._user_chose_output_dir is True
        assert tab.output_dir == custom_dir

        tab.entry_output_name.delete(0, "end")
        tab.entry_output_name.insert(0, "Bai_Le_Custom")
        tab.seg_save_target.set("Local")
        tab._on_save_target_changed("Local")

        monkeypatch.setattr(ppt_tab_module.messagebox, "askyesnocancel", lambda *_a, **_kw: True)
        tab._start_merge()
        _pump(
            app,
            lambda: not tab._is_busy and (custom_dir / "Bai_Le_Custom.pptx").is_file(),
            timeout=25.0,
        )
        assert (custom_dir / "Bai_Le_Custom.pptx").is_file()
        assert not (worship_dir / "Powerpoint" / "Songs" / "Bai_Le_Custom.pptx").exists()

        # 3. Upload exception is isolated from merge success
        errors_shown: list[tuple[str, str]] = []
        monkeypatch.setattr(
            ppt_tab_module.messagebox,
            "showerror",
            lambda title, msg, **_kw: errors_shown.append((title, msg)),
        )
        monkeypatch.setattr(
            ppt_tab_module,
            "upload_files_with_confirmation",
            lambda *_a, **_kw: (_ for _ in ()).throw(RuntimeError("merge upload boom")),
        )
        tab.entry_output_name.delete(0, "end")
        tab.entry_output_name.insert(0, "Bai_Le_Upload_Err")
        tab.seg_save_target.set("Cả hai")
        tab._on_save_target_changed("Cả hai")
        tab._start_merge()

        _pump(app, lambda: not tab._is_busy and len(errors_shown) == 1, timeout=25.0)
        assert (custom_dir / "Bai_Le_Upload_Err.pptx").is_file()
        assert tab.last_output_path == custom_dir / "Bai_Le_Upload_Err.pptx"
        assert errors_shown[0][0] == "Lỗi tải lên Kho Online"
        assert "merge upload boom" in errors_shown[0][1]
    finally:
        app.destroy()


def test_tabs23_online_only_folder_labels(tmp_path: Path):
    app = ToolSlideApp(initial_settings=UserSettings(worship_root_dir=str(tmp_path / "Worship")))
    app.withdraw()
    try:
        app._switch_tab(TAB_SLIDE)
        app.update_idletasks()
        assert app.slide_tab is not None
        app.slide_tab.seg_save_target.set("Online")
        app.slide_tab._on_save_target_changed("Online")
        assert app.slide_tab.lbl_folder.cget("text") == "Lưu tại: Kho Online (Songs)"

        app.slide_tab.seg_save_target.set("Local")
        app.slide_tab._on_save_target_changed("Local")
        assert "Kho Online" not in app.slide_tab.lbl_folder.cget("text")

        app._switch_tab(TAB_MERGE)
        app.update_idletasks()
        assert app.ppt_tab is not None
        app.ppt_tab.seg_save_target.set("Online")
        app.ppt_tab._on_save_target_changed("Online")
        assert app.ppt_tab.lbl_folder.cget("text") == "Lưu tại: Kho Online (List)"

        app.ppt_tab.seg_save_target.set("Local")
        app.ppt_tab._on_save_target_changed("Local")
        assert "Kho Online" not in app.ppt_tab.lbl_folder.cget("text")
    finally:
        app.destroy()
