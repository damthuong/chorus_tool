"""Real-Tk tests for smooth theme and tab transitions (overlay, scrollbar, slide stage, fast recolor)."""

from __future__ import annotations

import tkinter as tk
import pytest

from tests.conftest import make_test_app, pump_until


def _overlay_toplevels(root) -> list[tk.Toplevel]:
    return [
        w
        for w in root.winfo_children()
        if isinstance(w, tk.Toplevel) and getattr(w, "_is_transition_overlay", False)
    ]


def test_overlay_released_on_exception():
    from ui.transition_overlay import run_covered

    app = make_test_app()
    try:
        app.update()
        holder: dict = {"current": None}

        def _fail() -> None:
            raise RuntimeError("simulated transition error")

        with pytest.raises(RuntimeError):
            run_covered(app, _fail, fade_ms=0, overlay_holder=holder)
        app.update_idletasks()
        assert _overlay_toplevels(app) == []
        assert holder["current"] is None
    finally:
        app.destroy()


def test_watchdog_releases_stuck_overlay():
    from ui.transition_overlay import TransitionOverlay

    app = make_test_app()
    try:
        app.update()
        ov = TransitionOverlay(app, max_cover_ms=300)
        assert ov.cover() is True
        assert ov.is_active is True
        assert len(_overlay_toplevels(app)) == 1
        pump_until(app, lambda: not ov.is_active, timeout=0.6)
        assert _overlay_toplevels(app) == []
    finally:
        app.destroy()


def test_overlay_skipped_when_iconic():
    from ui.transition_overlay import TransitionOverlay

    app = make_test_app()
    try:
        app.update()
        app.iconify()
        app.update()
        ov = TransitionOverlay(app, max_cover_ms=300)
        assert ov.cover() is False
        assert ov.is_active is False
        assert _overlay_toplevels(app) == []
    finally:
        app.destroy()


def test_scrollbar_autohide_resynced_after_theme(tmp_path):
    from ui import theme
    from ui.app import TAB_MERGE

    app = make_test_app()
    try:
        app._switch_tab(TAB_MERGE)
        files = []
        for i in range(25):
            p = tmp_path / f"song_{i:02d}.pptx"
            p.write_bytes(b"PK\x03\x04")
            files.append(p)
        app.ppt_tab.file_paths = files
        app.ppt_tab._refresh_list()
        app.update()

        sb = app.ppt_tab.scroll_list._scrollbar
        with theme.suspend_scrollbar_autohide(app):
            app._apply_theme_in_place("dark_blue")
        pump_until(app, lambda: sb.winfo_ismapped(), timeout=1.0)
        assert bool(sb.winfo_ismapped()) is True

        app.ppt_tab.file_paths = [files[0]]
        app.ppt_tab._refresh_list()
        app.update()
        with theme.suspend_scrollbar_autohide(app):
            app._apply_theme_in_place("light_blue")
        pump_until(app, lambda: not sb.winfo_ismapped(), timeout=1.0)
        assert bool(sb.winfo_ismapped()) is False
    finally:
        app.destroy()


def test_theme_change_keeps_slide_preview_image():
    from ui import theme
    from ui.app import TAB_SLIDE

    app = make_test_app()
    try:
        app._switch_tab(TAB_SLIDE)
        st = app.slide_tab
        st.entry_title.delete(0, "end")
        st.entry_title.insert(0, "Ngợi Khen Cha")
        st.txt_script.delete("1.0", "end")
        st.txt_script.insert("1.0", "Dòng 1 hát mừng\nDòng 2 tôn vinh\n\nDòng 3 ngợi khen\nDòng 4 cảm tạ")
        st._on_script_typed()
        st._update_slide_preview()
        app.update()

        assert len(st._current_slides) >= 2
        ref_before = st._stage_img_ref
        assert ref_before is not None

        app._apply_theme_in_place("dark_blue")
        app.update_idletasks()
        assert st._stage_img_ref is ref_before
        expected_fg = theme.BG_SELECTED if st._current_slides[st._preview_slide_idx].kind == "title" else theme.SUCCESS_BG
        assert st.lbl_slide_count.cget("fg_color") == expected_fg
    finally:
        app.destroy()


def test_fast_recolor_matches_configure_colors():
    import customtkinter as ctk
    from ui import theme

    app = make_test_app()
    try:
        app.update()
        ref_primary = ctk.CTkButton(app, text="Ref Primary", border_width=0)
        ref_secondary = ctk.CTkButton(app, text="Ref Secondary", border_width=1)
        ref_seg = ctk.CTkSegmentedButton(app, values=["Local", "Online", "Cả hai"])
        ref_seg.set("Local")
        app.update_idletasks()

        for theme_id in theme.THEME_ORDER:
            theme.apply_theme(theme_id)
            primary_kw = dict(
                fg_color=theme.ACCENT,
                hover_color=theme.ACCENT_HOVER,
                text_color=theme.ACCENT_TEXT,
            )
            secondary_kw = dict(
                fg_color=theme.BG_SUBTLE,
                hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_PRIMARY,
                border_color=theme.BORDER,
            )

            ref_primary.configure(**primary_kw)
            theme.recolor_button_fast(app.chord_tab.btn_export_word, **primary_kw)

            ref_secondary.configure(**secondary_kw)
            theme.recolor_button_fast(app.chord_tab.btn_import_online, **secondary_kw)

            ref_seg.configure(
                bg_color=theme.BG_SURFACE,
                fg_color=theme.BG_SUBTLE,
                selected_color=theme.BG_SURFACE,
                selected_hover_color=theme.BG_SURFACE,
                unselected_color=theme.BG_SUBTLE,
                unselected_hover_color=theme.BG_HOVER,
                text_color=theme.TEXT_PRIMARY,
            )
            for b in ref_seg._buttons_dict.values():
                b.configure(bg_color=theme.BG_SUBTLE)
            app.chord_tab.seg_save_target._bg_color = theme.BG_SURFACE
            theme.recolor_segmented_fast(app.chord_tab.seg_save_target)
            app.update_idletasks()

            for fast_btn, ref_btn in (
                (app.chord_tab.btn_export_word, ref_primary),
                (app.chord_tab.btn_import_online, ref_secondary),
            ):
                assert fast_btn._canvas.itemcget("inner_parts", "fill") == ref_btn._canvas.itemcget("inner_parts", "fill")
                assert fast_btn._canvas.itemcget("border_parts", "fill") == ref_btn._canvas.itemcget("border_parts", "fill")
                assert fast_btn._text_label.cget("fg") == ref_btn._text_label.cget("fg")
                assert fast_btn._text_label.cget("bg") == ref_btn._text_label.cget("bg")

                # Hover still updates canvas fill to hover_color
                fast_btn._on_enter()
                assert fast_btn._canvas.itemcget("inner_parts", "fill") == fast_btn._apply_appearance_mode(fast_btn._hover_color)
                fast_btn._on_leave()

            for val in ("Local", "Online", "Cả hai"):
                fb = app.chord_tab.seg_save_target._buttons_dict[val]
                rb = ref_seg._buttons_dict[val]
                assert fb._canvas.itemcget("inner_parts", "fill") == rb._canvas.itemcget("inner_parts", "fill")
                assert fb._text_label.cget("fg") == rb._text_label.cget("fg")
                for corner_tag in (
                    "background_corner_top_left",
                    "background_corner_top_right",
                    "background_corner_bottom_right",
                    "background_corner_bottom_left",
                ):
                    assert fb._canvas.itemcget(corner_tag, "fill") == rb._canvas.itemcget(corner_tag, "fill")
    finally:
        app.destroy()


def _hex_to_rgb(hex_color: str) -> tuple[int, int, int]:
    h = hex_color.lstrip("#")
    return tuple(int(h[i : i + 2], 16) for i in (0, 2, 4))


def test_theme_change_repaints_screen_without_user_input():
    from ui import theme
    from ui.transition_overlay import capture_window_image

    app = make_test_app(lazy_tabs=True, smooth_transitions=True)
    try:
        app.update()
        app._on_theme_selected(theme.THEME_LABELS["dark_blue"])
        # No mouse or keyboard events; overlay must finish fading & release within 350ms
        pump_until(
            app,
            lambda: app._overlay_holder["current"] is None and not _overlay_toplevels(app),
            timeout=0.35,
        )
        img = capture_window_image(app)
        assert img is not None
        actual_rgb = img.getpixel((6, 6))
        expected_rgb = _hex_to_rgb(theme.BG_APP)
        max_diff = max(abs(a - b) for a, b in zip(actual_rgb, expected_rgb))
        assert max_diff <= 8, f"Expected {expected_rgb}, got {actual_rgb}"
    finally:
        app.destroy()


def test_tab_switch_instant_and_correct():
    from ui.app import TAB_MERGE, TAB_SLIDE

    app = make_test_app(lazy_tabs=True, smooth_transitions=True)
    try:
        app.update()
        app._switch_tab(TAB_SLIDE)
        # fade_ms=0 -> overlay is gone immediately after _switch_tab returns
        assert _overlay_toplevels(app) == []
        assert app._overlay_holder["current"] is None
        assert bool(app.slide_tab.winfo_ismapped()) is True
        children = [str(w) for w in app.tk.call("winfo", "children", app.container._w)]
        assert children[-1] == str(app.slide_tab._w)

        app._switch_tab(TAB_MERGE)
        assert _overlay_toplevels(app) == []
        assert bool(app.ppt_tab.winfo_ismapped()) is True
        children = [str(w) for w in app.tk.call("winfo", "children", app.container._w)]
        assert children[-1] == str(app.ppt_tab._w)
    finally:
        app.destroy()


def test_rapid_theme_changes_keep_single_overlay():
    from ui import theme

    app = make_test_app(lazy_tabs=True, smooth_transitions=True)
    try:
        app.update()
        for tid in ("dark_blue", "dark_indigo", "light_blue"):
            app._on_theme_selected(theme.THEME_LABELS[tid])
            assert len(_overlay_toplevels(app)) <= 1
        pump_until(
            app,
            lambda: app._overlay_holder["current"] is None and not _overlay_toplevels(app),
            timeout=0.5,
        )
        assert theme.CURRENT_THEME_ID == "light_blue"
        assert _overlay_toplevels(app) == []
    finally:
        app.destroy()


def test_overlay_does_not_steal_focus_or_cover_dialog():
    from ui import theme

    app = make_test_app(lazy_tabs=True, smooth_transitions=True)
    try:
        app.update()
        target_textbox = app.chord_tab.txt_input._textbox
        target_textbox.focus_force()
        app.update()
        assert app.focus_get() == target_textbox

        app._on_theme_selected(theme.THEME_LABELS["dark_blue"])
        pump_until(
            app,
            lambda: app._overlay_holder["current"] is None and not _overlay_toplevels(app),
            timeout=0.5,
        )
        assert app.focus_get() == target_textbox

        # With SettingsDialog open, overlay must stay below the dialog
        app._open_settings_dialog()
        dlg = app._settings_dialog
        assert dlg is not None
        dlg.update()
        try:
            app._on_theme_selected(theme.THEME_LABELS["dark_indigo"])
            overlays = _overlay_toplevels(app)
            assert len(overlays) == 1
            order = app.tk.call("wm", "stackorder", app._w)
            order_list = [str(x) for x in order] if isinstance(order, (list, tuple)) else str(order).split()
            assert overlays[0]._w in order_list and dlg._w in order_list
            assert order_list.index(overlays[0]._w) < order_list.index(dlg._w)
            pump_until(
                app,
                lambda: app._overlay_holder["current"] is None and not _overlay_toplevels(app),
                timeout=0.5,
            )
        finally:
            if dlg.winfo_exists():
                dlg.destroy()
    finally:
        app.destroy()


