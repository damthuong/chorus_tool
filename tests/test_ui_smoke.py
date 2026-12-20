"""Smoke tests for the CustomTkinter desktop UI (both tabs, previews, and song-list actions)."""

from pathlib import Path
from types import SimpleNamespace

import pytest
from PIL import Image

from core.ppt_preview import FirstSlidePreview, render_presentation_previews
from core.slide_builder import SlideSpec, create_song_presentation
from tests.conftest import make_test_app, pump_until
import ui.ppt_tab as ppt_tab_module
from ui.ppt_tab import SlidePreviewDialog


def test_app_initializes_tabs_and_chord_preview():
    app = make_test_app()
    try:
        app.update_idletasks()

        # Verify Tab 1 (PowerPoint) initial state
        assert app.ppt_tab.file_paths == []
        assert app.ppt_tab.entry_output_name.get() == "Slide_tong_hop"
        assert not hasattr(app.ppt_tab, "selected_master_key")
        assert not hasattr(app.ppt_tab, "btn_add_master_file")
        assert app.ppt_tab.first_slide_scroll is not None

        # Switch to Tab 2 (Word) and test Cách 1 workflow
        app._switch_tab("Xóa Hợp Âm & Xuất Word")
        app.chord_tab.entry_title.insert(0, "Hãy Tôn Vinh Ngài")
        app.chord_tab.txt_input.insert("1.0", "[Chorus]\nHãy[Am] tôn vinh Ngài")
        app.chord_tab._on_field_changed()

        preview_content = app.chord_tab.preview_text.get("1.0", "end-1c")
        assert "Hãy Tôn Vinh Ngài" in preview_content
        assert "Hãy tôn vinh Ngài" in preview_content
        assert "[Am]" not in preview_content

        # Add a second song and switch between songs
        app.chord_tab._add_song()
        assert len(app.chord_tab.songs) == 2
        assert app.chord_tab.active_index == 1
        app.chord_tab.entry_title.insert(0, "Bài Số Hai")
        app.chord_tab.seg_columns.set("2 cột")
        app.chord_tab._on_columns_changed("2 cột")
        assert app.chord_tab.songs[1].columns == 2

        # Switch back to Song 1 and verify state was preserved
        app.chord_tab._switch_song(0)
        assert app.chord_tab.entry_title.get() == "Hãy Tôn Vinh Ngài"
        assert app.chord_tab.songs[0].columns == 1
    finally:
        app.destroy()


def test_ppt_first_slide_preview_cards_and_destination_dialog(tmp_path: Path):
    thumb = tmp_path / "first_slide.png"
    slide1 = tmp_path / "slide_001.png"
    slide2 = tmp_path / "slide_002.png"
    for p, color in [(thumb, (20, 83, 45)), (slide1, (20, 83, 45)), (slide2, (16, 42, 67))]:
        Image.new("RGB", (320, 180), color).save(p)

    app = make_test_app()
    try:
        app.update_idletasks()
        source = tmp_path / "source.pptx"
        app.ppt_tab.file_paths = [source]
        app.ppt_tab.selected_index = 0
        app.ppt_tab._refresh_list()
        preview = FirstSlidePreview(source.resolve(), thumb)
        app.ppt_tab._on_first_slide_previews_loaded(app.ppt_tab._first_preview_gen, [preview])
        assert len(app.ppt_tab._first_slide_cards) == 1
        assert app.ppt_tab._first_slide_cards[0]["preview_path"] == thumb
        assert "1/1" in app.ppt_tab.lbl_first_preview_status.cget("text")

        dlg = SlidePreviewDialog(app.ppt_tab, tmp_path / "merged.pptx", [slide1, slide2])
        dlg.update_idletasks()
        assert dlg.current_idx == 0
        dlg._go_next()
        assert dlg.current_idx == 1
        dlg._go_prev()
        assert dlg.current_idx == 0
        dlg.destroy()
    finally:
        app.destroy()


def test_clicking_first_slide_preview_selects_and_deselects_background(tmp_path: Path):
    thumb = tmp_path / "first_slide.png"
    background = tmp_path / "first_slide_background.png"
    Image.new("RGB", (320, 180), (20, 83, 45)).save(thumb)
    Image.new("RGB", (960, 540), (20, 83, 45)).save(background)
    source = (tmp_path / "source.pptx").resolve()

    app = make_test_app()
    try:
        tab = app.ppt_tab
        tab.file_paths = [source]
        tab._first_slide_previews = {
            source: FirstSlidePreview(source, thumb, background_path=background)
        }
        tab._refresh_first_slide_cards()
        app.update()

        card = tab._first_slide_cards[0]
        card["image"]._label.event_generate("<Button-1>")
        app.update()
        assert tab._selected_background_source == source
        assert card["frame"].cget("border_width") == 2
        # Selecting a background auto-collapses the preview strip
        assert tab._preview_collapsed is True

        # Re-expand to click again and deselect
        tab._toggle_first_slide_preview()
        app.update()
        card["image"]._label.event_generate("<Button-1>")
        app.update()
        assert tab._selected_background_source is None
        assert card["frame"].cget("border_width") == 1
    finally:
        app.destroy()


@pytest.mark.com
def test_merge_button_forwards_selected_background_and_none_when_deselected(tmp_path: Path):
    source = create_song_presentation(
        [SlideSpec(kind="lyric", lines=("Slide nguồn 1",))],
        (tmp_path / "source.pptx").resolve(),
        template_path=None,
    )
    source_2 = create_song_presentation(
        [SlideSpec(kind="lyric", lines=("Slide nguồn 2",))],
        (tmp_path / "source_2.pptx").resolve(),
        template_path=None,
    )
    background = tmp_path / "background.png"
    Image.new("RGB", (960, 540), (20, 83, 45)).save(background)

    app = make_test_app()
    try:
        tab = app.ppt_tab
        tab.file_paths = [source, source_2]
        tab.output_dir = tmp_path
        tab._selected_background_source = source
        tab._first_slide_previews[source] = FirstSlidePreview(
            source, None, background_path=background
        )

        # 1. Merge with selected green background -> real background thread & real PowerPoint COM
        tab.entry_output_name.delete(0, "end")
        tab.entry_output_name.insert(0, "Merged_With_Bg")
        out_with_bg = tmp_path / "Merged_With_Bg.pptx"
        tab._start_merge()
        pump_until(app, lambda: not tab._is_busy and out_with_bg.is_file(), timeout=25.0)
        assert tab._status_kind == "success"

        rendered_bg = render_presentation_previews(out_with_bg, tmp_path / "preview_bg", width=320)
        with Image.open(rendered_bg[0]) as img:
            r, g, b = img.convert("RGB").getpixel((5, 5))
            assert abs(r - 20) <= 15 and abs(g - 83) <= 15 and abs(b - 45) <= 15

        # 2. Deselect background -> merged file retains original dark slide background (#0F172A)
        tab._selected_background_source = None
        tab.entry_output_name.delete(0, "end")
        tab.entry_output_name.insert(0, "Merged_No_Bg")
        out_no_bg = tmp_path / "Merged_No_Bg.pptx"
        tab._start_merge()
        pump_until(app, lambda: not tab._is_busy and out_no_bg.is_file(), timeout=25.0)
        assert tab._status_kind == "success"

        rendered_no_bg = render_presentation_previews(out_no_bg, tmp_path / "preview_no_bg", width=320)
        with Image.open(rendered_no_bg[0]) as img:
            r2, g2, b2 = img.convert("RGB").getpixel((5, 5))
            assert not (abs(r2 - 20) <= 15 and abs(g2 - 83) <= 15 and abs(b2 - 45) <= 15)
    finally:
        app.destroy()


def test_chord_tab_two_column_preview_splits_by_line_and_supports_custom_font_inputs():
    app = make_test_app()
    try:
        app._switch_tab("Xóa Hợp Âm & Xuất Word")
        tab = app.chord_tab
        tab.entry_title.insert(0, "Bài Hai Cột")
        tab.txt_input.insert(
            "1.0",
            "[Verse 1]\nLời[C] đoạn 1\n\n[Chorus]\nLời[G] đoạn 2\n\n[Bridge]\nLời[Am] đoạn 3",
        )
        tab.seg_columns.set("2 cột")
        tab._on_columns_changed("2 cột")
        app.update_idletasks()

        assert tab.preview_two_col_frame.winfo_manager() == "grid"
        assert tab.preview_text.winfo_manager() == ""
        assert tab.preview_title_label.cget("text") == "Bài Hai Cột"

        left_text = tab.preview_col_left.get("1.0", "end-1c")
        right_text = tab.preview_col_right.get("1.0", "end-1c")
        assert "Verse 1" in left_text
        assert "[Verse 1]" not in left_text
        assert "Bridge" in right_text
        assert "[Bridge]" not in right_text

        # Non-structure [...] like [x2] is removed just like chords, while [Chorus] keeps inner text
        tab.txt_input.insert("end", "\nHát lên [x2]")
        tab._on_field_changed()
        combined_preview = (
            tab.preview_col_left.get("1.0", "end-1c")
            + "\n"
            + tab.preview_col_right.get("1.0", "end-1c")
        )
        assert "[x2]" not in combined_preview
        assert "x2" not in combined_preview
        assert "Hát lên" in combined_preview

        # Shift split point by 1 line left and verify label updates to "Dòng X/7"
        before_split = tab._last_effective_split
        tab._shift_column_split(-1)
        assert tab.songs[0].column_split_line == before_split - 1
        assert f"Dòng {before_split - 1}/7" == tab.btn_split_auto.cget("text")

        # Reset back to auto
        tab._reset_column_split()
        assert tab.songs[0].column_split_line is None
        assert tab.btn_split_auto.cget("text") == "Tự động"

        # Partial single-digit input "1" while typing "17" must not jump to 8pt
        tab.opt_font_size.set("1")
        tab._on_font_size_typed()
        assert tab.songs[0].lyric_font_size == 20

        # Verify custom typed font size & font name via CTkComboBox
        tab.opt_font_size.set("17")
        tab._commit_font_size_input()
        assert tab.songs[0].lyric_font_size == 17

        tab.opt_font_name.set("Tahoma")
        tab._on_font_name_changed("Tahoma")
        assert tab._get_font_name() == "Tahoma"

        # Verify concise non-clipped header, removed bracket checkbox, concise fit badge, and Vietnamese PermissionError helper
        from ui import theme

        assert tab._lbl_right_hdr.cget("text") == "Xem trước (Word)"
        assert not hasattr(tab, "chk_strip_brackets")
        assert "(" not in tab.lbl_fit.cget("text")
        friendly = theme.format_file_save_error(
            PermissionError(13, "Permission denied"), Path("Loi_bai_hat_sach.docx"), "Microsoft Word"
        )
        assert "đang được mở trong Microsoft Word" in friendly
    finally:
        app.destroy()


@pytest.mark.com
def test_ppt_file_rows_support_inline_move_delete_drag_and_clear_all(tmp_path: Path):
    f1 = create_song_presentation([SlideSpec(kind="lyric", lines=("Bài A",))], (tmp_path / "a.pptx").resolve())
    f2 = create_song_presentation([SlideSpec(kind="lyric", lines=("Bài B",))], (tmp_path / "b.pptx").resolve())
    f3 = create_song_presentation([SlideSpec(kind="lyric", lines=("Bài C",))], (tmp_path / "c.pptx").resolve())

    app = make_test_app()
    try:
        tab = app.ppt_tab

        tab.file_paths = [f1, f2, f3]
        tab.selected_index = 0
        tab._refresh_list()
        app.update_idletasks()

        assert hasattr(tab, "btn_clear")
        assert len(tab._file_row_widgets) == 3
        assert "drag" not in tab._file_row_widgets[0]
        assert tab._file_row_widgets[0]["btn_up"].cget("state") == "disabled"
        assert tab._file_row_widgets[2]["btn_down"].cget("state") == "disabled"

        # Inline ▲ on row 2 moves f3 above f2 without selecting it first
        tab._move_row_widget(tab._file_row_widgets[2], -1)
        assert tab.file_paths == [f1, f3, f2]

        # Inline ▼ on row 0 moves f1 below f3
        tab._move_row_widget(tab._file_row_widgets[0], 1)
        assert tab.file_paths == [f3, f1, f2]

        # Drag row 2 (f2) onto row 0 (f3) -> direct 2-row swap with flash confirmation
        tab._on_row_drag_start(tab._file_row_widgets[2], SimpleNamespace(y_root=200))
        tab._drag_active = True
        tab._drag_target_index = 0
        tab._refresh_list()
        assert tab._file_row_widgets[2]["visual_state"] == "dragging_source"
        assert tab._file_row_widgets[0]["visual_state"] == "drop_target"

        tab._on_row_drag_end(None)
        assert tab.file_paths == [f2, f1, f3]
        assert tab._swap_flash_indices == {0, 2}

        # Deleting the file selected as background clears _selected_background_source and re-expands preview
        tab._selected_background_source = f1
        tab._set_first_slide_preview_collapsed(True)
        tab._remove_row_widget(tab._file_row_widgets[1])
        assert tab.file_paths == [f2, f3]
        assert tab._selected_background_source is None
        assert tab._preview_collapsed is False

        # Collapse / expand first-slide preview to enlarge file list
        tab._toggle_first_slide_preview()
        assert tab._preview_collapsed is True
        assert tab.first_slide_scroll._parent_frame.winfo_manager() == ""
        assert "Mở rộng" in tab.btn_toggle_preview.cget("text")

        tab._toggle_first_slide_preview()
        assert tab._preview_collapsed is False
        assert tab.first_slide_scroll._parent_frame.winfo_manager() == "grid"
        assert "Thu gọn" in tab.btn_toggle_preview.cget("text")

        # Mouse wheel while dragging returns "break" and updates drag bounds cleanly
        tab._drag_active = True
        tab._drag_index = 0
        assert tab._on_drag_mousewheel(SimpleNamespace(delta=-120)) == "break"
        tab._drag_active = False
        tab._drag_index = None

        # Clear all still empties the entire list
        tab._clear_all()
        assert tab.file_paths == []
    finally:
        app.destroy()


def test_chord_editor_supports_word_like_undo_redo_and_app_settings(tmp_path: Path):
    from core.user_settings import UserSettings

    ppt_dir = tmp_path / "PPT_Out"
    word_dir = tmp_path / "Word_Out"
    tpl_dir = tmp_path / "Slide_Templates"
    song_slide_dir = tmp_path / "Song_Slides_Out"
    for d in (ppt_dir, word_dir, tpl_dir, song_slide_dir):
        d.mkdir()

    app = make_test_app()
    try:
        app._switch_tab("Xóa Hợp Âm & Xuất Word")
        tab = app.chord_tab
        tb = tab.txt_input._textbox

        # Type lyrics then accidentally click Clear -> Ctrl+Z restores full lyrics & preview
        tb.edit_separator()
        tb.insert("1.0", "[Chorus]\nHãy[Am] tôn vinh Ngài")
        tb.edit_separator()
        tab._on_field_changed()
        assert "Hãy tôn vinh Ngài" in tab.preview_text.get("1.0", "end-1c")

        tab._clear_editor()
        assert tab.txt_input.get("1.0", "end-1c") == ""

        tab._undo_editor()
        assert "Hãy[Am] tôn vinh Ngài" in tab.txt_input.get("1.0", "end-1c")
        assert "Hãy tôn vinh Ngài" in tab.preview_text.get("1.0", "end-1c")

        tab._redo_editor()
        assert tab.txt_input.get("1.0", "end-1c") == ""

        # Undo restores again, then switching to a new song resets undo stack so songs don't bleed
        tab._undo_editor()
        tab._add_song()
        tab._undo_editor()
        assert tab.txt_input.get("1.0", "end-1c") == ""

        # Apply user settings updates all 4 separated folder paths across all 3 tabs immediately
        app._apply_user_settings(
            UserSettings(
                ppt_output_dir=str(ppt_dir),
                word_output_dir=str(word_dir),
                slide_template_dir=str(tpl_dir),
                song_slide_output_dir=str(song_slide_dir),
            ),
            persist=False,
        )
        assert app.ppt_tab.output_dir == ppt_dir
        assert app.chord_tab.output_dir == word_dir
        assert app.slide_tab.template_dir == tpl_dir
        assert app.slide_tab.output_dir == song_slide_dir

        # Resetting to default UserSettings resolves to unified Worship/{Powerpoint}/{List,Songs}
        from core.user_settings import resolve_local_bucket_dir, resolve_worship_root

        default_worship = resolve_worship_root("")
        app._apply_user_settings(UserSettings(), persist=False)
        assert app.ppt_tab.output_dir == resolve_local_bucket_dir(default_worship, "ppt", "list")
        assert app.slide_tab.template_dir == resolve_local_bucket_dir(
            default_worship, "ppt", "songs"
        ).resolve()
    finally:
        app.destroy()


@pytest.mark.com
def test_external_background_selection_and_silent_update_badge_only(tmp_path: Path, monkeypatch):
    from core.updater import UpdateCheckResult
    import ui.app as app_module

    deck = create_song_presentation(
        [SlideSpec(kind="lyric", lines=("Bài hát mẫu",))],
        (tmp_path / "song.pptx").resolve(),
        template_path=None,
    )
    ext_bg = (tmp_path / "custom_bg.png").resolve()
    Image.new("RGB", (960, 540), (15, 94, 89)).save(ext_bg)

    popup_calls = []
    monkeypatch.setattr(app_module.messagebox, "askyesno", lambda *a, **k: popup_calls.append(a) or False)
    monkeypatch.setattr(ppt_tab_module.messagebox, "askyesnocancel", lambda *a, **k: False)

    app = make_test_app()
    try:
        # Silent update check with newer version highlights badge without popping askyesno
        app._on_update_check_done(
            UpdateCheckResult(
                current_version="1.0.0",
                latest_version="1.2.0",
                has_update=True,
                status="update_available",
                message="Đã có v1.2.0",
            ),
            silent=True,
        )
        assert "1.2.0" in app.btn_version_badge.cget("text")
        assert popup_calls == []

        # Picking an external background image keeps file_paths untouched and applies it via real COM merge
        tab = app.ppt_tab
        tab.file_paths = [deck]
        tab.output_dir = tmp_path
        tab._set_external_background_source(ext_bg)
        app.update_idletasks()

        assert tab.file_paths == [deck]
        assert tab._selected_background_source == ext_bg
        assert len(tab._first_slide_cards) == 2

        out_path = tmp_path / "Slide_tong_hop.pptx"
        tab._start_merge()
        pump_until(app, lambda: not tab._is_busy and out_path.is_file(), timeout=25.0)
        assert tab._status_kind == "success"

        rendered = render_presentation_previews(out_path, tmp_path / "preview_ext_bg", width=320)
        with Image.open(rendered[0]) as img:
            r, g, b = img.convert("RGB").getpixel((5, 5))
            assert abs(r - 15) <= 15 and abs(g - 94) <= 15 and abs(b - 89) <= 15

        # Tab 2 Live Preview font tag scales dynamically when lyric_font_size changes
        app.chord_tab.songs[0].lyric_font_size = 14
        app.chord_tab._update_preview()
        small_font = app.chord_tab.preview_text.tag_cget("lyric", "font")
        app.chord_tab.songs[0].lyric_font_size = 24
        app.chord_tab._update_preview()
        large_font = app.chord_tab.preview_text.tag_cget("lyric", "font")
        assert small_font != large_font
    finally:
        app.destroy()


def test_live_switching_all_three_themes_preserves_both_tabs_state(tmp_path: Path):
    from ui import theme

    deck = (tmp_path / "worship_song.pptx").resolve()
    app = make_test_app()
    try:
        assert theme.CURRENT_THEME_ID == "light_blue"
        assert app.opt_theme.get() == "Daylight"
        assert app.ppt_tab.lbl_status.cget("text") == ""
        ppt_tab_id = id(app.ppt_tab)
        chord_tab_id = id(app.chord_tab)

        # Populate state in both tabs
        app.ppt_tab.file_paths = [deck]
        app.ppt_tab._refresh_list()
        app._switch_tab("Xóa Hợp Âm & Xuất Word")
        app.chord_tab.entry_title.insert(0, "Ngài Là Vua")
        app.chord_tab.txt_input.insert("1.0", "[Chorus]\nNgài[G] là Vua muôn vua")
        app.chord_tab._on_field_changed()

        # Select any theme directly in arbitrary order (light_blue -> dark_indigo -> dark_blue -> light_blue)
        app._on_theme_selected("Midnight Studio")
        assert theme.CURRENT_THEME_ID == "dark_indigo"
        assert app.opt_theme.get() == "Midnight Studio"
        assert id(app.ppt_tab) == ppt_tab_id
        assert id(app.chord_tab) == chord_tab_id
        assert app._current_tab_name == "Lời Nhạc (Word)"
        assert app.ppt_tab.file_paths == [deck]
        assert app.chord_tab.entry_title.get() == "Ngài Là Vua"
        assert "Ngài[G] là Vua muôn vua" in app.chord_tab.txt_input.get("1.0", "end-1c")

        app._on_theme_selected("Stage Dark")
        assert theme.CURRENT_THEME_ID == "dark_blue"
        assert app.opt_theme.get() == "Stage Dark"
        assert id(app.ppt_tab) == ppt_tab_id
        assert id(app.chord_tab) == chord_tab_id
        assert app.ppt_tab.file_paths == [deck]
        assert app.chord_tab.entry_title.get() == "Ngài Là Vua"

        app._on_theme_selected("Daylight")
        assert theme.CURRENT_THEME_ID == "light_blue"
        assert app.opt_theme.get() == "Daylight"
        assert app.ppt_tab.file_paths == [deck]
        assert app.chord_tab.entry_title.get() == "Ngài Là Vua"
    finally:
        app.destroy()


def _collect_stale_theme_colors(root, expected_theme_id: str) -> list[str]:
    """Recursively inspect every Tk & CTk widget under root and report any color belonging only to another theme."""
    import tkinter as tk
    import customtkinter as ctk
    from ui import theme

    allowed = {v.lower() for k, v in theme.THEMES[expected_theme_id].items() if v.startswith("#")}
    other_only: set[str] = set()
    for tid, palette in theme.THEMES.items():
        if tid == expected_theme_id:
            continue
        for val in palette.values():
            if val.startswith("#") and val.lower() not in allowed:
                other_only.add(val.lower())

    stale: list[str] = []

    def _check_value(widget_path: str, opt: str, val) -> None:
        if isinstance(val, str) and val.lower() in other_only:
            stale.append(f"{widget_path} [{opt}={val}]")
        elif isinstance(val, (tuple, list)):
            for item in val:
                if isinstance(item, str) and item.lower() in other_only:
                    stale.append(f"{widget_path} [{opt}={val}]")
                    break

    def _walk(widget) -> None:
        wpath = f"{widget.__class__.__name__}({widget})"
        if isinstance(widget, ctk.CTkBaseClass):
            for opt in (
                "bg_color",
                "fg_color",
                "text_color",
                "border_color",
                "hover_color",
                "button_color",
                "button_hover_color",
                "scrollbar_button_color",
                "scrollbar_button_hover_color",
                "progress_color",
                "selected_color",
                "unselected_color",
                "placeholder_text_color",
            ):
                try:
                    _check_value(wpath, opt, widget.cget(opt))
                except Exception:
                    pass
        elif isinstance(widget, (tk.Canvas, tk.Text, tk.Label, tk.Frame, tk.Entry)):
            for opt in ("bg", "fg", "insertbackground"):
                try:
                    _check_value(wpath, opt, widget.cget(opt))
                except Exception:
                    pass

        for child in widget.winfo_children():
            _walk(child)

    _walk(root)
    return stale


def test_full_widget_tree_theme_audit_and_autohide_scrollbars_and_clear_external_bg(tmp_path: Path):
    from core.user_settings import UserSettings
    from ui import theme

    deck = (tmp_path / "song_a.pptx").resolve()
    ext_bg = (tmp_path / "stage_bg.png").resolve()
    slide1 = (tmp_path / "slide1.png").resolve()
    Image.new("RGB", (640, 360), (24, 52, 92)).save(ext_bg)
    Image.new("RGB", (640, 360), (40, 80, 120)).save(slide1)

    # Start directly in Stage Dark (reproduces dark -> light transition bug cleanly)
    app = make_test_app(initial_settings=UserSettings(theme_id="dark_blue"))
    try:
        app.update_idletasks()
        assert theme.CURRENT_THEME_ID == "dark_blue"

        # Populate Tab 1 (Word) + Tab 2 (Tạo Slide) + Tab 3 (Ghép Slide)
        app.ppt_tab.file_paths = [deck]
        app.ppt_tab._refresh_list()
        app.ppt_tab._set_external_background_source(ext_bg)
        app.ppt_tab._set_status("Hoàn tất! Đã lưu: Slide_tong_hop.pptx", "success")
        assert app.ppt_tab.btn_clear_external_bg.winfo_manager() == "pack"

        dlg = SlidePreviewDialog(app.ppt_tab, tmp_path / "merged.pptx", [slide1])
        app.ppt_tab._dest_preview_dialog = dlg

        app.chord_tab.entry_title.insert(0, "Bài Kiểm Toán")
        app.chord_tab.txt_input.insert("1.0", "[Verse]\nLời[C] bài hát thử nghiệm")
        app.chord_tab._on_field_changed()
        app.chord_tab._set_word_status("Lỗi: thử giữ màu đỏ", "danger")

        app.slide_tab.import_songs([("ngợi khen cha", "[Chorus]\nNgợi[C] khen Cha nhân từ\nNgợi[G] khen danh Ngài")])
        app.slide_tab.set_custom_template(ext_bg)
        assert app.slide_tab._tpl_collapsed is True
        app.slide_tab._set_status("Hoàn tất! Đã tạo: Ngợi Khen Cha.pptx", "success")
        app.update()

        # Re-expand strips briefly to verify scrollbars auto-hide cleanly across all 3 tabs
        app.ppt_tab._toggle_first_slide_preview()
        app.slide_tab._toggle_template_strip()
        app.update()

        # Verify scrollbars auto-hide across all 3 tabs + SlidePreviewDialog
        assert not app.ppt_tab.scroll_list._scrollbar.winfo_ismapped()
        assert not app.ppt_tab.first_slide_scroll._scrollbar.winfo_ismapped()
        assert not app.chord_tab.song_pills_scroll._scrollbar.winfo_ismapped()
        assert not app.chord_tab.preview_scroll.winfo_ismapped()
        assert not app.slide_tab.song_pills_scroll._scrollbar.winfo_ismapped()
        assert not app.slide_tab.slide_chips_scroll._scrollbar.winfo_ismapped()
        assert not app.slide_tab.template_scroll._scrollbar.winfo_ismapped()
        assert not dlg._thumb_strip._scrollbar.winfo_ismapped()

        # Transition across all themes starting from Stage Dark -> Daylight -> Midnight Studio -> Daylight
        for label, expected_id in (
            ("Daylight", "light_blue"),
            ("Midnight Studio", "dark_indigo"),
            ("Stage Dark", "dark_blue"),
            ("Daylight", "light_blue"),
        ):
            app._on_theme_selected(label)
            app.update()
            stale_main = _collect_stale_theme_colors(app, expected_id)
            stale_dlg = _collect_stale_theme_colors(dlg, expected_id)
            assert stale_main == [], f"Stale colors in main window for {expected_id}: {stale_main}"
            assert stale_dlg == [], f"Stale colors in SlidePreviewDialog for {expected_id}: {stale_dlg}"
            # Semantic status colors preserved across theme switches on all 3 tabs
            assert app.ppt_tab.lbl_status.cget("text_color") == theme.THEMES[expected_id]["SUCCESS"]
            assert app.slide_tab.lbl_status.cget("text_color") == theme.THEMES[expected_id]["SUCCESS"]
            assert app.chord_tab.lbl_word_status.cget("text_color") == theme.THEMES[expected_id]["DANGER"]
            # Caret color matches current text color
            assert app.chord_tab.txt_input._textbox.cget("insertbackground") == theme.THEMES[expected_id]["TEXT_PRIMARY"]
            assert not hasattr(app.slide_tab, "txt_input")
            assert not hasattr(app.slide_tab, "seg_left_mode")
            assert app.slide_tab.txt_script._textbox.cget("insertbackground") == theme.THEMES[expected_id]["TEXT_PRIMARY"]

        # Verify "Bỏ nền ngoài" removes external background card, hides button, and auto-expands preview strip
        app.ppt_tab._set_first_slide_preview_collapsed(True)
        app.ppt_tab._clear_external_background()
        app.update_idletasks()
        assert app.ppt_tab._external_background_source is None
        assert app.ppt_tab._selected_background_source is None
        assert app.ppt_tab._preview_collapsed is False
        assert app.ppt_tab.btn_clear_external_bg.winfo_manager() == ""
        assert len(app.ppt_tab._first_slide_cards) == 1

        # Verify "Bỏ mẫu ngoài" on Tab 2 clears template and auto-expands template strip
        app.slide_tab._set_template_strip_collapsed(True)
        app.slide_tab._clear_custom_template()
        app.update_idletasks()
        assert app.slide_tab._selected_template_source is None
        assert app.slide_tab._tpl_collapsed is False

        dlg.destroy()
    finally:
        app.destroy()


@pytest.mark.com
def test_three_tab_order_and_slide_tab_import_picker_and_export(tmp_path: Path):
    import zipfile
    import ui.slide_tab as slide_tab_module
    from ui.app import TAB_MERGE, TAB_SLIDE, TAB_WORD

    app = make_test_app()
    try:
        # Verify new 3-tab order & default tab
        assert app.tab_switcher.cget("values") == [TAB_WORD, TAB_SLIDE, TAB_MERGE]
        assert app._current_tab_name == TAB_WORD

        # Create 2 songs in Tab 1 (Lời Nhạc Word) with longer full title
        app.chord_tab.entry_title.insert(0, "ngợi khen cha")
        app.chord_tab.txt_input.insert("1.0", "[Verse]\nNgợi[C] khen Cha nhân từ\nNgợi[G] khen danh Ngài")
        app.chord_tab._on_field_changed()
        app.chord_tab._add_song()
        app.chord_tab.entry_title.insert(0, "cùng đến dâng lên lời suy tôn")
        app.chord_tab.txt_input.insert("1.0", "[Chorus]\nCùng[Am] đến dâng lên lời suy tôn")
        app.chord_tab._on_field_changed()

        # Switch to Tab 2 (Tạo Slide) and simulate selecting only Song 1 from the Word picker
        app._switch_tab(TAB_SLIDE)
        word_songs = app.chord_tab.get_songs_snapshot()
        assert len(word_songs) == 2

        picker = slide_tab_module.WordSongPickerDialog(
            app.slide_tab, word_songs, on_confirm=app.slide_tab.import_songs
        )
        picker._vars[0].set(True)
        picker._vars[1].set(False)
        picker._confirm()
        app.update_idletasks()

        # Importing populates the single Chỉnh Slide editor and 16:9 visual stage preview
        assert not hasattr(app.slide_tab, "txt_input")
        assert len(app.slide_tab.songs) == 1
        assert app.slide_tab.entry_output_name.get() == "Ngợi Khen Cha"
        assert len(app.slide_tab._current_slides) == 2  # Slide 1 Title + Slide 2 Lyrics
        assert app.slide_tab._stage_img_ref is not None
        assert len(app.slide_tab._slide_chips) == 2

        # Custom edit in Chỉnh Slide: Enter x2 (blank line) splits into 2 separate lyric slides
        app.slide_tab.txt_script.delete("1.0", "end")
        app.slide_tab.txt_script.insert("1.0", "Ngợi khen Cha nhân từ\n\nNgợi khen danh Ngài")
        app.slide_tab._on_script_typed()
        app.slide_tab._update_slide_preview()
        assert len(app.slide_tab._current_slides) == 3  # Slide 1 Title + 2 custom lyric slides
        assert len(app.slide_tab._slide_chips) == 3

        # Toggling 'Ẩn [Verse]/[Chorus]' after manual edits must NEVER revert or erase manual edits
        app.slide_tab.var_hide_structure.set(False)
        app.slide_tab._on_hide_structure_changed()
        assert app.slide_tab.txt_script.get("1.0", "end-1c") == "Ngợi khen Cha nhân từ\n\nNgợi khen danh Ngài"
        assert len(app.slide_tab._current_slides) == 3
        app.slide_tab.var_hide_structure.set(True)
        app.slide_tab._on_hide_structure_changed()
        assert app.slide_tab.txt_script.get("1.0", "end-1c") == "Ngợi khen Cha nhân từ\n\nNgợi khen danh Ngài"

        # Navigate 16:9 preview slides with ◀ / ▶ and chip selection
        app.slide_tab._select_preview_slide(0)
        assert app.slide_tab._preview_slide_idx == 0
        app.slide_tab._go_next_preview_slide()
        assert app.slide_tab._preview_slide_idx == 1
        app.slide_tab._go_prev_preview_slide()
        assert app.slide_tab._preview_slide_idx == 0

        # Manually edit filename, then edit title -> manual filename must be preserved
        app.slide_tab.entry_output_name.delete(0, "end")
        app.slide_tab.entry_output_name.insert(0, "Ngợi Khen Cha (Bản Mới)")
        app.slide_tab._on_filename_typed()
        app.slide_tab.entry_title.insert("end", " Yêu")
        app.slide_tab._on_title_typed()
        assert app.slide_tab.entry_output_name.get() == "Ngợi Khen Cha (Bản Mới)"

        # Also import Song 2 -> full readable title shown on pill (not truncated at 18 chars)
        app.slide_tab.import_songs([word_songs[1]])
        assert len(app.slide_tab.songs) == 2
        assert "Cùng Đến Dâng Lên Lời Suy Tôn" == app.slide_tab.entry_output_name.get()
        assert "cùng đến dâng lên lời suy tôn" in app.slide_tab._song_pills[1].cget("text")
        assert "2 file" in app.slide_tab.btn_create_ppt.cget("text")

        app.slide_tab.output_dir = tmp_path
        out_song_1 = tmp_path / "Ngợi Khen Cha (Bản Mới).pptx"
        out_song_2 = tmp_path / "Cùng Đến Dâng Lên Lời Suy Tôn.pptx"
        app.slide_tab._start_export()
        pump_until(
            app,
            lambda: not app.slide_tab._is_busy and out_song_1.is_file() and out_song_2.is_file(),
            timeout=30.0,
        )
        assert app.slide_tab._status_kind == "success"

        # Song 1 exported exactly 3 real slides matching the user's Enter x2 manual split
        with zipfile.ZipFile(out_song_1, "r") as zf:
            slide_xmls = sorted(n for n in zf.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml"))
            assert len(slide_xmls) == 3
            s2_xml = zf.read("ppt/slides/slide2.xml").decode("utf-8")
            s3_xml = zf.read("ppt/slides/slide3.xml").decode("utf-8")
            assert "Ngợi khen Cha nhân từ" in s2_xml
            assert "Ngợi khen danh Ngài" in s3_xml
        # Default typography controls show concrete values (never 'Theo mẫu')
        assert app.slide_tab.opt_font_name.get() == "Segoe UI"
        assert app.slide_tab.opt_font_size.get() == "36"
        assert app.slide_tab.opt_text_color.get() == "Trắng"
        assert "Theo mẫu" not in app.slide_tab.opt_font_name.cget("values")

        # Verify removed buttons and new 'Gọn lời' button (with Ctrl+Z undo) on both tabs
        assert not hasattr(app.chord_tab, "_btn_paste")
        assert not hasattr(app.chord_tab, "_btn_clear_txt")
        assert not hasattr(app.slide_tab, "_btn_resplit")
        assert not hasattr(app.slide_tab, "_btn_paste")
        assert not hasattr(app.slide_tab, "_btn_clear_txt")
        assert hasattr(app.ppt_tab, "btn_clear")

        app._switch_tab(TAB_WORD)
        app.chord_tab.txt_input._textbox.edit_reset()
        app.chord_tab.txt_input.delete("1.0", "end")
        app.chord_tab.txt_input.insert("1.0", "1. Ngợi[C] khen Cha,...\n2) Hát lên nào: ?")
        app.chord_tab._trim_editor_edges()
        assert app.chord_tab.txt_input.get("1.0", "end-1c") == "Ngợi[C] khen Cha\nHát lên nào"
        app.chord_tab._undo_editor()
        assert "1. Ngợi[C] khen Cha,..." in app.chord_tab.txt_input.get("1.0", "end-1c")

        app._switch_tab(TAB_SLIDE)
        app.slide_tab.txt_script.delete("1.0", "end")
        app.slide_tab.txt_script.insert("1.0", "1. Ngợi khen Cha,...\n\n2) Hát lên nào?!")
        app.slide_tab._on_script_typed()
        app.slide_tab._trim_editor_edges()
        assert app.slide_tab.txt_script.get("1.0", "end-1c") == "Ngợi khen Cha\n\nHát lên nào"
    finally:
        app.destroy()


@pytest.mark.com
def test_slide_tab_keeps_selected_template_after_changing_folder_and_real_com_exports(tmp_path: Path):
    """End-to-end UI + real PowerPoint COM + real background thread test verifying template is never lost."""
    import os
    from core.ppt_worker import run_in_ppt_worker
    from core.slide_builder import _hex_to_bgr_int

    dir_a = tmp_path / "kho_mau"
    dir_b = tmp_path / "thu_muc_luu_moi"
    dir_a.mkdir()
    dir_b.mkdir()

    # Create 4 files in dir_a where Mau_Sang.pptx is the oldest of the 4
    mau_sang = (dir_a / "Mau_Sang.pptx").resolve()
    light_bg_bgr = _hex_to_bgr_int("#E2E8F0")
    black_bgr = _hex_to_bgr_int("#000000")

    def _make_template(ppt) -> None:
        pres = ppt.Presentations.Add(WithWindow=False)
        try:
            pres.PageSetup.SlideWidth = 960
            pres.PageSetup.SlideHeight = 540
            for idx, (text, sz) in enumerate([("Tiêu Đề Mẫu", 46), ("Lời mẫu dòng 1\nLời mẫu dòng 2", 34)], start=1):
                sl = pres.Slides.Add(idx, 12)
                sl.FollowMasterBackground = 0
                sl.Background.Fill.Solid()
                sl.Background.Fill.ForeColor.RGB = light_bg_bgr
                box = sl.Shapes.AddTextbox(1, 60, 140, 840, 240)
                box.TextFrame.TextRange.Text = text
                box.TextFrame.TextRange.Font.Name = "Tahoma"
                box.TextFrame.TextRange.Font.Size = sz
                box.TextFrame.TextRange.Font.Color.RGB = black_bgr
            pres.SaveAs(str(mau_sang))
        finally:
            pres.Close()

    run_in_ppt_worker(_make_template)
    os.utime(mau_sang, (1000, 1000))
    for i in range(3):
        other = dir_a / f"Other_{i}.pptx"
        other.write_bytes(mau_sang.read_bytes())
        os.utime(other, (2000 + i * 100, 2000 + i * 100))

    app = make_test_app()
    try:
        tab = app.slide_tab
        tab.set_template_dir(dir_a)

        # Select Mau_Sang.pptx (oldest of the 4 cards in template_dir)
        target_card = next(c for c in tab._template_cards if c["source"] == mau_sang)
        tab._toggle_template_selection(target_card["frame"])
        assert tab._selected_template_source == mau_sang
        assert tab.opt_text_color.get() == "Đen"
        # Template's own font and size are pinned at the top of dropdown lists so user can switch back anytime
        assert tab.opt_font_name.get() == "Tahoma (Mẫu)"
        assert tab.opt_font_name.cget("values")[0] == "Tahoma (Mẫu)"
        assert tab.opt_font_size.get() == "34 (Mẫu)"
        assert tab.opt_font_size.cget("values")[0] == "34 (Mẫu)"

        # Switching to another font/size then back to template's "(Mẫu)" option restores exact template defaults
        tab.opt_font_name.set("Arial")
        tab.opt_font_size.set("44")
        assert tab._collect_options().font_name_override == "Arial"
        assert tab._collect_options().font_size_override == 44
        tab.opt_font_name.set("Tahoma (Mẫu)")
        tab.opt_font_size.set("34 (Mẫu)")
        assert tab._collect_options().font_name_override is None
        assert tab._collect_options().font_size_override is None

        # Changing output_dir to dir_b is completely decoupled from template_dir & selected template
        tab.output_dir = dir_b
        assert tab.template_dir == dir_a
        assert tab._selected_template_source == mau_sang

        # Populate song and export for real via real background thread + PowerPoint COM
        tab.import_songs([("Bởi Thần Ta", "Có núi ngăn trở\nNúi nhọn và cao trước mặt")])
        out_file_1 = dir_b / "Bởi Thần Ta.pptx"
        tab._start_export()
        pump_until(app, lambda: not tab._is_busy and out_file_1.is_file(), timeout=25.0)
        assert out_file_1.is_file()

        # Verify exported file has template's light background & black Tahoma text (NOT #0F172A dark fallback)
        def _inspect(ppt, path: Path):
            pres = ppt.Presentations.Open(str(path), True, False, False)
            try:
                s2 = pres.Slides(2)
                bg_rgb = int(s2.Background.Fill.ForeColor.RGB)
                for sh_i in range(1, s2.Shapes.Count + 1):
                    shp = s2.Shapes(sh_i)
                    if shp.HasTextFrame and shp.TextFrame.HasText:
                        f = shp.TextFrame.TextRange.Runs(1).Font
                        return (bg_rgb, str(f.Name), float(f.Size), int(f.Color.RGB))
                return None
            finally:
                pres.Close()

        info_1 = run_in_ppt_worker(lambda ppt: _inspect(ppt, out_file_1))
        assert info_1 == (light_bg_bgr, "Tahoma", 34.0, black_bgr)

        # Even if user exports into dir_a and rescans template_dir pushing Mau_Sang past top-4 newest files
        tab.output_dir = dir_a
        tab.entry_output_name.delete(0, "end")
        tab.entry_output_name.insert(0, "Bài Mới Đẩy Top 4")
        tab._on_filename_typed()
        out_file_2 = dir_a / "Bài Mới Đẩy Top 4.pptx"
        tab._start_export()
        pump_until(app, lambda: not tab._is_busy and out_file_2.is_file(), timeout=25.0)
        tab._scan_template_dir(trigger_render=False)

        # Selected template must STILL remain Mau_Sang.pptx even after pushing it past top-4 newest files
        assert tab._selected_template_source == mau_sang
        info_2 = run_in_ppt_worker(lambda ppt: _inspect(ppt, out_file_2))
        assert info_2 == (light_bg_bgr, "Tahoma", 34.0, black_bgr)
    finally:
        app.destroy()


def test_lazy_theme_defers_hidden_tabs_and_rethemes_on_tab_switch():
    from ui.app import TAB_MERGE, TAB_SLIDE, TAB_WORD

    app = make_test_app()
    try:
        app._lazy_theme_tabs = True
        assert app._current_tab_name == TAB_WORD
        assert app.slide_tab._template_dir_scanned is False

        # Switching theme on Tab 1 marks hidden tabs dirty without retheming them yet
        app._on_theme_selected("Stage Dark")
        assert app._dirty_theme_tabs == {TAB_SLIDE, TAB_MERGE}
        assert _collect_stale_theme_colors(app.chord_tab, "dark_blue") == []

        # Switching to Tab 2 flushes its theme update and triggers lazy template scan
        app._switch_tab(TAB_SLIDE)
        app.update()
        assert TAB_SLIDE not in app._dirty_theme_tabs
        assert TAB_MERGE in app._dirty_theme_tabs
        assert app.slide_tab._template_dir_scanned is True
        assert _collect_stale_theme_colors(app.slide_tab, "dark_blue") == []

        # Switching to Tab 3 flushes its theme update cleanly
        app._switch_tab(TAB_MERGE)
        app.update()
        assert app._dirty_theme_tabs == set()
        assert _collect_stale_theme_colors(app.ppt_tab, "dark_blue") == []

        # Top bars across all 3 tabs must have identical pixel height
        heights = []
        for tab_name, bar in (
            (TAB_WORD, app.chord_tab._song_bar),
            (TAB_SLIDE, app.slide_tab._song_bar),
            (TAB_MERGE, app.ppt_tab._top_bar),
        ):
            app._switch_tab(tab_name)
            app.update()
            heights.append(bar.winfo_height())
        assert len(set(heights)) == 1, f"Top bar heights diverged across tabs: {heights}"
    finally:
        app.destroy()


def test_switching_theme_preserves_custom_tab_dirs_and_does_not_rescan_templates(
    tmp_path: Path, monkeypatch
):
    from core.user_settings import UserSettings
    import ui.chord_tab as chord_tab_module
    import ui.ppt_tab as ppt_tab_module
    import ui.slide_tab as slide_tab_module

    worship_dir = tmp_path / "Worship"
    custom_word_songs = tmp_path / "CustomWordSongs"
    custom_slide_out = tmp_path / "CustomSlideOut"
    custom_ppt_out = tmp_path / "CustomPptOut"
    for d in (worship_dir, custom_word_songs, custom_slide_out, custom_ppt_out):
        d.mkdir(parents=True, exist_ok=True)

    app = make_test_app(initial_settings=UserSettings(worship_root_dir=str(worship_dir)))
    app.withdraw()
    try:
        app.update_idletasks()
        assert app.slide_tab is not None
        assert app.ppt_tab is not None

        # User picks custom folders via "Đổi thư mục" on all 3 tabs
        monkeypatch.setattr(chord_tab_module.filedialog, "askdirectory", lambda **_kw: str(custom_word_songs))
        app.chord_tab._choose_output_dir()

        monkeypatch.setattr(slide_tab_module.filedialog, "askdirectory", lambda **_kw: str(custom_slide_out))
        app.slide_tab._choose_output_dir()

        monkeypatch.setattr(ppt_tab_module.filedialog, "askdirectory", lambda **_kw: str(custom_ppt_out))
        app.ppt_tab._choose_output_dir()

        assert app.chord_tab.song_output_dir == custom_word_songs
        assert app.slide_tab.output_dir == custom_slide_out
        assert app.ppt_tab.output_dir == custom_ppt_out

        # Track set_template_dir calls on Tab 2
        template_set_calls: list[Path | None] = []
        orig_set_tpl = app.slide_tab.set_template_dir

        def _spy_set_tpl(folder: Path | None) -> None:
            template_set_calls.append(folder)
            orig_set_tpl(folder)

        monkeypatch.setattr(app.slide_tab, "set_template_dir", _spy_set_tpl)

        # Switching themes must NOT reset custom dirs or trigger template rescan
        app._on_theme_selected("Stage Dark")
        app.update_idletasks()
        app._on_theme_selected("Midnight Studio")
        app.update_idletasks()

        assert app.chord_tab.song_output_dir == custom_word_songs
        assert app.slide_tab.output_dir == custom_slide_out
        assert app.ppt_tab.output_dir == custom_ppt_out
        assert template_set_calls == []
    finally:
        app.destroy()


def test_update_check_exception_resets_flag_and_badge_via_ui_queue(tmp_path: Path, monkeypatch):
    import time
    from core.user_settings import UserSettings
    import ui.app as app_module

    def _boom():
        raise RuntimeError("simulated network failure")

    monkeypatch.setattr(app_module, "check_for_updates", _boom)

    app = make_test_app(initial_settings=UserSettings(worship_root_dir=str(tmp_path / "Worship")))
    app.withdraw()
    try:
        app.update_idletasks()
        app._start_update_check(silent=True)
        assert app._checking_update is True

        deadline = time.monotonic() + 3.0
        while time.monotonic() < deadline and app._checking_update:
            app.update()
            time.sleep(0.01)

        assert app._checking_update is False
        assert app._latest_update_result is not None
        assert app._latest_update_result.status == "error"
        assert "Đang kiểm tra" not in app.btn_version_badge.cget("text")
    finally:
        app.destroy()
