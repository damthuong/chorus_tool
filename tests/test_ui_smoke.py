"""Smoke tests for the CustomTkinter desktop UI (both tabs, previews, and song-list actions)."""

from pathlib import Path
from types import SimpleNamespace

from PIL import Image

from core.ppt_preview import FirstSlidePreview
import ui.ppt_tab as ppt_tab_module
from ui.app import ToolSlideApp
from ui.ppt_tab import SlidePreviewDialog


def test_app_initializes_tabs_and_chord_preview():
    app = ToolSlideApp()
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

    app = ToolSlideApp()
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

    app = ToolSlideApp()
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

        card["image"]._label.event_generate("<Button-1>")
        app.update()
        assert tab._selected_background_source is None
        assert card["frame"].cget("border_width") == 1
    finally:
        app.destroy()


def test_merge_button_forwards_selected_background_and_none_when_deselected(tmp_path: Path, monkeypatch):
    source = (tmp_path / "source.pptx").resolve()
    source.write_bytes(b"ppt")
    background = tmp_path / "background.png"
    Image.new("RGB", (960, 540), (20, 83, 45)).save(background)
    calls = []

    class ImmediateThread:
        def __init__(self, *, target, **_kwargs):
            self.target = target

        def start(self):
            self.target()

    monkeypatch.setattr(ppt_tab_module, "threading", SimpleNamespace(Thread=ImmediateThread))
    monkeypatch.setattr(
        ppt_tab_module,
        "merge_presentations",
        lambda files, output, **kwargs: calls.append((files, output, kwargs)) or output,
    )

    app = ToolSlideApp()
    try:
        tab = app.ppt_tab
        tab.file_paths = [source]
        tab.output_dir = tmp_path
        tab._selected_background_source = source
        tab._first_slide_previews[source] = FirstSlidePreview(
            source, None, background_path=background
        )

        tab._start_merge()
        app.update()
        assert calls[-1][2]["background_image_path"] == background

        tab._selected_background_source = None
        tab._start_merge()
        app.update()
        assert calls[-1][2]["background_image_path"] is None
    finally:
        app.destroy()


def test_chord_tab_two_column_preview_splits_by_line_and_supports_custom_font_inputs():
    app = ToolSlideApp()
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
        assert "[Verse 1]" in left_text
        assert "[Bridge]" in right_text

        # Shift split point by 1 line left and verify label updates to "Dòng X/6"
        before_split = tab._last_effective_split
        tab._shift_column_split(-1)
        assert tab.songs[0].column_split_line == before_split - 1
        assert f"Dòng {before_split - 1}/6" == tab.btn_split_auto.cget("text")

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
    finally:
        app.destroy()


def test_ppt_file_rows_support_inline_move_delete_drag_and_clear_all(tmp_path: Path, monkeypatch):
    f1 = (tmp_path / "a.pptx").resolve()
    f2 = (tmp_path / "b.pptx").resolve()
    f3 = (tmp_path / "c.pptx").resolve()

    app = ToolSlideApp()
    try:
        tab = app.ppt_tab
        monkeypatch.setattr(tab, "_trigger_first_slide_preview", lambda: None)

        tab.file_paths = [f1, f2, f3]
        tab.selected_index = 0
        tab._refresh_list()
        app.update_idletasks()

        assert hasattr(tab, "btn_clear")
        assert len(tab._file_row_widgets) == 3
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

        # Deleting the file selected as background immediately clears _selected_background_source
        tab._selected_background_source = f1
        tab._remove_row_widget(tab._file_row_widgets[1])
        assert tab.file_paths == [f2, f3]
        assert tab._selected_background_source is None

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
    ppt_dir.mkdir()
    word_dir.mkdir()

    app = ToolSlideApp()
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

        # Apply user settings updates both tabs immediately and resetting restores defaults
        app._apply_user_settings(
            UserSettings(ppt_output_dir=str(ppt_dir), word_output_dir=str(word_dir)),
            persist=False,
        )
        assert app.ppt_tab.output_dir == ppt_dir
        assert app.chord_tab.output_dir == word_dir

        app._apply_user_settings(UserSettings(), persist=False)
        assert app.ppt_tab.output_dir is None
        assert "theo file đầu tiên" in app.ppt_tab.lbl_folder.cget("text")
    finally:
        app.destroy()


def test_external_background_selection_and_silent_update_badge_only(tmp_path: Path, monkeypatch):
    from core.updater import UpdateCheckResult
    import ui.app as app_module

    deck = (tmp_path / "song.pptx").resolve()
    deck.write_bytes(b"ppt")
    ext_bg = (tmp_path / "custom_bg.png").resolve()
    Image.new("RGB", (960, 540), (15, 94, 89)).save(ext_bg)

    calls = []
    popup_calls = []

    class ImmediateThread:
        def __init__(self, *, target, **_kwargs):
            self.target = target

        def start(self):
            self.target()

    monkeypatch.setattr(ppt_tab_module, "threading", SimpleNamespace(Thread=ImmediateThread))
    monkeypatch.setattr(
        ppt_tab_module,
        "merge_presentations",
        lambda files, output, **kwargs: calls.append((files, output, kwargs)) or output,
    )
    monkeypatch.setattr(app_module.messagebox, "askyesno", lambda *a, **k: popup_calls.append(a) or False)

    app = ToolSlideApp()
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

        # Picking an external background image keeps file_paths untouched and forwards background on merge
        tab = app.ppt_tab
        tab.file_paths = [deck]
        tab.output_dir = tmp_path
        tab._set_external_background_source(ext_bg)
        app.update_idletasks()

        assert tab.file_paths == [deck]
        assert tab._selected_background_source == ext_bg
        assert len(tab._first_slide_cards) == 2

        tab._start_merge()
        app.update()
        assert calls[-1][0] == [deck]
        assert calls[-1][2]["background_image_path"] == ext_bg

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
    app = ToolSlideApp()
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
        assert app._current_tab_name == "Xóa Hợp Âm & Xuất Word"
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
    app = ToolSlideApp(initial_settings=UserSettings(theme_id="dark_blue"))
    try:
        app.update_idletasks()
        assert theme.CURRENT_THEME_ID == "dark_blue"

        # Populate Tab 1 (list row, external bg, status success, open SlidePreviewDialog)
        app.ppt_tab.file_paths = [deck]
        app.ppt_tab._refresh_list()
        app.ppt_tab._set_external_background_source(ext_bg)
        app.ppt_tab._set_status("Hoàn tất! Đã lưu: Slide_tong_hop.pptx", "success")
        assert app.ppt_tab.btn_clear_external_bg.winfo_manager() == "pack"

        dlg = SlidePreviewDialog(app.ppt_tab, tmp_path / "merged.pptx", [slide1])
        app.ppt_tab._dest_preview_dialog = dlg

        # Populate Tab 2 (1 song + 2-column mode + status danger)
        app.chord_tab.entry_title.insert(0, "Bài Kiểm Toán")
        app.chord_tab.txt_input.insert("1.0", "[Verse]\nLời[C] bài hát thử nghiệm")
        app.chord_tab._on_field_changed()
        app.chord_tab._set_word_status("Lỗi: thử giữ màu đỏ", "danger")
        app.update()

        # Verify scrollbars auto-hide when content does not overflow
        assert not app.ppt_tab.scroll_list._scrollbar.winfo_ismapped()
        assert not app.ppt_tab.first_slide_scroll._scrollbar.winfo_ismapped()
        assert not app.chord_tab.song_pills_scroll._scrollbar.winfo_ismapped()
        assert not app.chord_tab.preview_scroll.winfo_ismapped()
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
            # Semantic status colors preserved across theme switches
            assert app.ppt_tab.lbl_status.cget("text_color") == theme.THEMES[expected_id]["SUCCESS"]
            assert app.chord_tab.lbl_word_status.cget("text_color") == theme.THEMES[expected_id]["DANGER"]
            # Caret color matches current text color
            assert app.chord_tab.txt_input._textbox.cget("insertbackground") == theme.THEMES[expected_id]["TEXT_PRIMARY"]

        # Verify "Bỏ nền ngoài" completely removes external background card & hides button
        app.ppt_tab._clear_external_background()
        app.update_idletasks()
        assert app.ppt_tab._external_background_source is None
        assert app.ppt_tab._selected_background_source is None
        assert app.ppt_tab.btn_clear_external_bg.winfo_manager() == ""
        assert len(app.ppt_tab._first_slide_cards) == 1

        dlg.destroy()
    finally:
        app.destroy()
