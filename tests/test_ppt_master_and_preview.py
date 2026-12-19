"""Integration tests for Slide Master preview extraction, Master override merge, and destination slide previews."""

import gc
from pathlib import Path

import pytest
import pythoncom
import win32com.client
from PIL import Image

from core.ppt_merger import MasterOverrideSpec, merge_presentations
from core.ppt_preview import extract_slide_masters, render_presentation_previews


def _rgb(r: int, g: int, b: int) -> int:
    return r + (g << 8) + (b << 16)


def _create_deck(
    ppt,
    path: Path,
    *,
    design_name: str,
    master_bg: tuple[int, int, int],
    master_accent: tuple[int, int, int],
    body_font_name: str,
    body_font_size: float,
    title_font_name: str = "Arial",
    title_font_size: float = 36.0,
    slides: list[tuple[str, str, tuple[int, int, int] | None]],
) -> None:
    """Create a .pptx with distinct Design name, Master TextStyles, and slides."""
    pres = ppt.Presentations.Add(WithWindow=False)
    try:
        design = pres.Designs(1)
        design.Name = design_name
        master = pres.SlideMaster
        master.Background.Fill.Visible = -1
        master.Background.Fill.Solid()
        master.Background.Fill.ForeColor.RGB = _rgb(*master_bg)
        master.Theme.ThemeColorScheme(5).RGB = _rgb(*master_accent)

        # Configure Master TitleStyle (1) and BodyStyle (2)
        title_font = master.TextStyles(1).Levels(1).Font
        title_font.Name = title_font_name
        title_font.Size = title_font_size

        body_font = master.TextStyles(2).Levels(1).Font
        body_font.Name = body_font_name
        body_font.Size = body_font_size

        for idx, (title_txt, body_txt, override_bg) in enumerate(slides, start=1):
            slide = pres.Slides.Add(idx, 2)  # ppLayoutText (has Title + Body placeholders)
            if override_bg is None:
                slide.FollowMasterBackground = -1
            else:
                slide.FollowMasterBackground = 0
                slide.Background.Fill.Visible = -1
                slide.Background.Fill.Solid()
                slide.Background.Fill.ForeColor.RGB = _rgb(*override_bg)

            slide.Shapes(1).TextFrame.TextRange.Text = title_txt
            slide.Shapes(2).TextFrame.TextRange.Text = body_txt

        pres.SaveAs(str(path))
    finally:
        design = None
        master = None
        title_font = None
        body_font = None
        slide = None
        pres.Close()
        pres = None
        gc.collect()


@pytest.mark.com
def test_extract_slide_masters_and_apply_override_and_render_dest_previews(tmp_path: Path):
    f1 = tmp_path / "song1.pptx"
    f2 = tmp_path / "song2.pptx"
    tpl = tmp_path / "template_master.pptx"
    out = tmp_path / "merged_with_master.pptx"

    navy = (16, 42, 67)
    crimson = (127, 29, 29)
    purple_override = (88, 28, 135)
    emerald = (20, 83, 45)
    emerald_accent = (74, 222, 128)

    pythoncom.CoInitialize()
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    try:
        _create_deck(
            ppt,
            f1,
            design_name="NavyTheme",
            master_bg=navy,
            master_accent=(56, 189, 248),
            title_font_name="Calibri",
            title_font_size=32.0,
            body_font_name="Calibri",
            body_font_size=18.0,
            slides=[("Song 1 Title", "Song 1 Lyric", None)],
        )
        _create_deck(
            ppt,
            f2,
            design_name="CrimsonTheme",
            master_bg=crimson,
            master_accent=(251, 146, 60),
            title_font_name="Arial",
            title_font_size=30.0,
            body_font_name="Arial",
            body_font_size=16.0,
            slides=[
                ("Song 2 Slide 1", "Lyric A", None),
                ("Song 2 Slide 2", "Lyric B", purple_override),
            ],
        )
        _create_deck(
            ppt,
            tpl,
            design_name="EmeraldWorship",
            master_bg=emerald,
            master_accent=emerald_accent,
            title_font_name="Times New Roman",
            title_font_size=42.0,
            body_font_name="Times New Roman",
            body_font_size=28.0,
            slides=[("Template Sample", "Sample body", None)],
        )
    finally:
        gc.collect()
        ppt.Quit()
        ppt = None
        gc.collect()
        pythoncom.CoUninitialize()

    # 1. Test Slide Master thumbnail extraction + disk caching
    cache_dir = tmp_path / "master_cache"
    masters = extract_slide_masters([f1, f2, tpl], cache_dir, thumb_width=320)
    assert len(masters) == 3
    for info in masters:
        assert info.thumbnail_path.exists()
        with Image.open(info.thumbnail_path) as img:
            assert img.size[0] == 320
            assert img.size[1] > 100

    # Second call reuses existing cached PNGs
    cached_mtimes = [m.thumbnail_path.stat().st_mtime_ns for m in masters]
    masters_again = extract_slide_masters([f1, f2, tpl], cache_dir, thumb_width=320)
    assert [m.thumbnail_path.stat().st_mtime_ns for m in masters_again] == cached_mtimes

    # 2. Merge f1 + f2 using tpl's EmeraldWorship Slide Master (background + fonts + sizes)
    tpl_master = next(m for m in masters if m.source_path.resolve() == tpl.resolve())
    merged = merge_presentations(
        [f1, f2],
        out,
        master_override=MasterOverrideSpec(
            source_path=tpl_master.source_path,
            design_index=tpl_master.design_index,
            sync_textbox_styles=True,
        ),
    )
    assert merged.exists()

    # Verify all 3 merged slides got EmeraldWorship background, theme accent, and Times New Roman 42/28
    pythoncom.CoInitialize()
    ppt_chk = win32com.client.DispatchEx("PowerPoint.Application")
    pres = None
    try:
        pres = ppt_chk.Presentations.Open(str(merged), ReadOnly=True, Untitled=False, WithWindow=False)
        assert pres.Slides.Count == 3

        expected_texts = [
            ("Song 1 Title", "Song 1 Lyric"),
            ("Song 2 Slide 1", "Lyric A"),
            ("Song 2 Slide 2", "Lyric B"),
        ]
        for idx in range(1, 4):
            slide = pres.Slides(idx)
            assert slide.FollowMasterBackground == -1
            assert slide.Background.Fill.ForeColor.RGB == _rgb(*emerald)
            assert slide.Design.SlideMaster.Theme.ThemeColorScheme(5).RGB == _rgb(*emerald_accent)

            title_rng = slide.Shapes(1).TextFrame.TextRange
            body_rng = slide.Shapes(2).TextFrame.TextRange
            assert title_rng.Text == expected_texts[idx - 1][0]
            assert body_rng.Text == expected_texts[idx - 1][1]
            assert title_rng.Font.Name == "Times New Roman"
            assert title_rng.Font.Size == 42.0
            assert body_rng.Font.Name == "Times New Roman"
            assert body_rng.Font.Size == 28.0
    finally:
        slide = None
        title_rng = None
        body_rng = None
        if pres is not None:
            pres.Close()
            pres = None
        gc.collect()
        ppt_chk.Quit()
        ppt_chk = None
        gc.collect()
        pythoncom.CoUninitialize()

    # 3. Render destination slide previews
    preview_dir = tmp_path / "dest_previews"
    preview_pngs = render_presentation_previews(merged, preview_dir, width=640)
    assert len(preview_pngs) == 3
    for png in preview_pngs:
        assert png.exists()
        with Image.open(png) as img:
            assert img.size[0] == 640
            assert img.size[1] > 200
