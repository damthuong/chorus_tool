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
