"""Unit and PowerPoint COM integration tests for core.ppt_merger."""

import gc
from pathlib import Path

import pytest
import pythoncom
import win32com.client

from core.ppt_merger import merge_presentations


def _rgb(r: int, g: int, b: int) -> int:
    """Convert R, G, B (0-255) to PowerPoint OLE/BGR color integer."""
    return r + (g << 8) + (b << 16)


def _create_styled_pptx(
    ppt,
    path: Path,
    *,
    master_bg_rgb: tuple[int, int, int],
    slide_specs: list[tuple[str, tuple[int, int, int] | None]],
    master_accent_rgb: tuple[int, int, int],
) -> None:
    """Create a real .pptx via PowerPoint COM with distinct Slide Master & per-slide backgrounds."""
    pres = ppt.Presentations.Add(WithWindow=False)
    try:
        master = pres.SlideMaster
        master.Background.Fill.Visible = -1
        master.Background.Fill.Solid()
        master.Background.Fill.ForeColor.RGB = _rgb(*master_bg_rgb)
        master.Theme.ThemeColorScheme(5).RGB = _rgb(*master_accent_rgb)

        for idx, (text, override_bg) in enumerate(slide_specs, start=1):
            slide = pres.Slides.Add(idx, 12)  # ppLayoutBlank
            if override_bg is None:
                slide.FollowMasterBackground = -1
            else:
                slide.FollowMasterBackground = 0
                slide.Background.Fill.Visible = -1
                slide.Background.Fill.Solid()
                slide.Background.Fill.ForeColor.RGB = _rgb(*override_bg)

            tb = slide.Shapes.AddTextbox(1, 80, 120, 560, 120)
            tb.TextFrame.TextRange.Text = text
            tb.TextFrame.TextRange.Font.Size = 36
            tb.TextFrame.TextRange.Font.Color.RGB = _rgb(255, 255, 255)

        pres.SaveAs(str(path))
    finally:
        master = None
        slide = None
        tb = None
        pres.Close()
        pres = None
        gc.collect()


def test_merge_validation_errors(tmp_path: Path):
    with pytest.raises(ValueError):
        merge_presentations([], tmp_path / "out.pptx")

    missing = tmp_path / "missing.pptx"
    with pytest.raises(FileNotFoundError):
        merge_presentations([missing], tmp_path / "out.pptx")

    bad_file = tmp_path / "notes.txt"
    bad_file.write_text("hello", encoding="utf-8")
    with pytest.raises(ValueError):
        merge_presentations([bad_file], tmp_path / "out.pptx")


def test_merge_preserves_order_and_100_percent_source_themes_and_backgrounds(tmp_path: Path):
    f1 = tmp_path / "deck_navy.pptx"
    f2 = tmp_path / "deck_crimson.pptx"
    f3 = tmp_path / "deck_emerald.pptx"
    out = tmp_path / "merged_output"  # deliberately omit .pptx to verify auto-extension

    navy = (16, 42, 67)
    crimson = (127, 29, 29)
    purple_override = (88, 28, 135)
    emerald = (20, 83, 45)

    pythoncom.CoInitialize()
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    try:
        _create_styled_pptx(
            ppt,
            f1,
            master_bg_rgb=navy,
            slide_specs=[("Deck1-Slide1", None), ("Deck1-Slide2", None)],
            master_accent_rgb=(56, 189, 248),
        )
        _create_styled_pptx(
            ppt,
            f2,
            master_bg_rgb=crimson,
            slide_specs=[("Deck2-Slide1", None), ("Deck2-Slide2", purple_override)],
            master_accent_rgb=(251, 146, 60),
        )
        _create_styled_pptx(
            ppt,
            f3,
            master_bg_rgb=emerald,
            slide_specs=[("Deck3-Slide1", None)],
            master_accent_rgb=(74, 222, 128),
        )
    finally:
        gc.collect()
        ppt.Quit()
        ppt = None
        gc.collect()
        pythoncom.CoUninitialize()

    progress_events: list[tuple[int, int, str]] = []
    merged_path = merge_presentations(
        [f1, f2, f3],
        out,
        progress_callback=lambda d, t, m: progress_events.append((d, t, m)),
    )

    assert merged_path.exists()
    assert merged_path.suffix == ".pptx"
    assert progress_events[-1][0] == 3
    assert progress_events[-1][1] == 3

    pythoncom.CoInitialize()
    ppt_check = win32com.client.DispatchEx("PowerPoint.Application")
    pres = None
    try:
        pres = ppt_check.Presentations.Open(
            str(merged_path), ReadOnly=True, Untitled=False, WithWindow=False
        )
        assert pres.Slides.Count == 5

        expected_titles = [
            "Deck1-Slide1",
            "Deck1-Slide2",
            "Deck2-Slide1",
            "Deck2-Slide2",
            "Deck3-Slide1",
        ]
        expected_bgs = [
            _rgb(*navy),
            _rgb(*navy),
            _rgb(*crimson),
            _rgb(*purple_override),
            _rgb(*emerald),
        ]
        expected_master_accents = [
            _rgb(56, 189, 248),
            _rgb(56, 189, 248),
            _rgb(251, 146, 60),
            _rgb(251, 146, 60),
            _rgb(74, 222, 128),
        ]

        for idx in range(1, 6):
            slide = pres.Slides(idx)
            assert slide.Shapes(1).TextFrame.TextRange.Text == expected_titles[idx - 1]
            assert slide.Background.Fill.ForeColor.RGB == expected_bgs[idx - 1]
            assert slide.Design.SlideMaster.Theme.ThemeColorScheme(5).RGB == expected_master_accents[idx - 1]
    finally:
        slide = None
        if pres is not None:
            pres.Close()
            pres = None
        gc.collect()
        ppt_check.Quit()
        ppt_check = None
        gc.collect()
        pythoncom.CoUninitialize()
