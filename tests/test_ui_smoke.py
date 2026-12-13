"""Smoke tests for the CustomTkinter desktop UI (both tabs and song-list actions)."""

from ui.app import ToolSlideApp


def test_app_initializes_tabs_and_chord_preview():
    app = ToolSlideApp()
    try:
        app.update_idletasks()

        # Verify Tab 1 (PowerPoint) initial state
        assert app.ppt_tab.file_paths == []
        assert app.ppt_tab.entry_output_name.get() == "Slide_tong_hop"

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
