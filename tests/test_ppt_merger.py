"""Unit and PowerPoint COM integration tests for core.ppt_merger."""

import gc
from pathlib import Path

import pytest
import pythoncom
import win32com.client
from PIL import Image

from core.ppt_merger import _apply_background_image, merge_presentations
from core.ppt_preview import render_first_slide_previews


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
    master_shape_rgb: tuple[int, int, int] | None = None,
    slide_shape_rgb: tuple[int, int, int] | None = None,
) -> None:
    """Create a real .pptx via PowerPoint COM with distinct Slide Master & per-slide backgrounds."""
    pres = ppt.Presentations.Add(WithWindow=False)
    try:
        master = pres.SlideMaster
        master.Background.Fill.Visible = -1
        master.Background.Fill.Solid()
        master.Background.Fill.ForeColor.RGB = _rgb(*master_bg_rgb)
        master.Theme.ThemeColorScheme(5).RGB = _rgb(*master_accent_rgb)
        if master_shape_rgb is not None:
            master_bg = master.Shapes.AddShape(
                1, 0, 0, pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight
            )
            master_bg.Fill.Solid()
            master_bg.Fill.ForeColor.RGB = _rgb(*master_shape_rgb)

        for idx, (text, override_bg) in enumerate(slide_specs, start=1):
            slide = pres.Slides.Add(idx, 12)  # ppLayoutBlank
            if slide_shape_rgb is not None:
                slide_bg = slide.Shapes.AddShape(
                    1, 0, 0, pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight
                )
                slide_bg.Fill.Solid()
                slide_bg.Fill.ForeColor.RGB = _rgb(*slide_shape_rgb)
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


def test_merge_cleans_up_temp_output_when_worker_fails(tmp_path: Path, monkeypatch):
    import core.ppt_merger as merger_mod

    src = tmp_path / "deck.pptx"
    src2 = tmp_path / "deck2.pptx"
    src.write_bytes(b"pptx1")
    src2.write_bytes(b"pptx2")

    def failing_worker(_job, **_kwargs):
        raise RuntimeError("simulated COM failure")

    monkeypatch.setattr(merger_mod, "run_in_ppt_worker", failing_worker)

    with pytest.raises(RuntimeError, match="simulated COM failure"):
        merge_presentations([src, src2], src)

    assert list(tmp_path.glob(".__tmp_merge_*")) == []
    assert src.read_bytes() == b"pptx1"


def test_merge_fails_early_when_output_file_is_locked(tmp_path: Path):
    import win32con
    import win32file

    src1 = tmp_path / "src1.pptx"
    src2 = tmp_path / "src2.pptx"
    out = tmp_path / "locked_output.pptx"
    src1.write_bytes(b"src1-data")
    src2.write_bytes(b"src2-data")
    out.write_bytes(b"original-locked-content")

    handle = win32file.CreateFile(
        str(out),
        win32con.GENERIC_READ | win32con.GENERIC_WRITE,
        0,  # exclusive lock (no sharing), mimicking PowerPoint holding file open
        None,
        win32con.OPEN_EXISTING,
        win32con.FILE_ATTRIBUTE_NORMAL,
        None,
    )
    try:
        with pytest.raises(PermissionError):
            merge_presentations([src1, src2], out)
    finally:
        win32file.CloseHandle(handle)

    assert out.read_bytes() == b"original-locked-content"
    assert list(tmp_path.glob(".__tmp_merge_*")) == []


@pytest.mark.com
def test_merge_corrupt_source_preserves_existing_output_and_cleans_temp(tmp_path: Path):
    from core.ppt_worker import run_in_ppt_worker

    valid_src = tmp_path / "valid.pptx"
    corrupt_src = tmp_path / "corrupt.pptx"
    out = tmp_path / "existing_dest.pptx"

    run_in_ppt_worker(
        lambda ppt: _create_styled_pptx(
            ppt,
            valid_src,
            master_bg_rgb=(16, 42, 67),
            slide_specs=[("Valid Slide", None)],
            master_accent_rgb=(56, 189, 248),
        )
    )

    corrupt_src.write_bytes(b"NOT_A_VALID_PPTX_ARCHIVE_PAYLOAD")
    sentinel = b"EXISTING_VALID_OUTPUT_CONTENT_KEEP_INTACT"
    out.write_bytes(sentinel)

    with pytest.raises(Exception):
        merge_presentations([valid_src, corrupt_src], out)

    assert out.read_bytes() == sentinel
    assert list(tmp_path.glob(".__tmp_merge_*")) == []


def test_apply_background_image_targets_every_slide_and_disables_master_background(tmp_path: Path):
    image = tmp_path / "background.png"
    image.write_bytes(b"image")

    class Fill:
        def __init__(self):
            self.picture = None

        def UserPicture(self, path):
            self.picture = path

    class Slide:
        def __init__(self):
            self.FollowMasterBackground = -1
            self.Background = type("Background", (), {"Fill": Fill()})()
            self.Shapes = ShapeCollection()

    class ShapeCollection:
        Count = 0

        def __init__(self):
            self.pictures = []

        def AddPicture(self, *_args):
            shape = type("PictureShape", (), {})()
            shape.ZOrder = lambda order: setattr(shape, "z_order", order)
            self.pictures.append(shape)
            return shape

    slides = [Slide(), Slide(), Slide()]

    class SlideCollection:
        Count = len(slides)

        def __call__(self, index):
            return slides[index - 1]

    pres = type("Presentation", (), {
        "Slides": SlideCollection(),
        "PageSetup": type("PageSetup", (), {"SlideWidth": 960, "SlideHeight": 540})(),
    })()
    _apply_background_image(pres, image)

    assert all(slide.FollowMasterBackground == 0 for slide in slides)
    assert all(slide.Background.Fill.picture == str(image.resolve()) for slide in slides)
    assert all(slide.Shapes.pictures[0].z_order == 1 for slide in slides)


@pytest.mark.com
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

@pytest.mark.com
def test_merge_applies_selected_background_image_to_every_real_slide(tmp_path: Path):
    first = tmp_path / "first_red.pptx"
    second = tmp_path / "second_blue.pptx"
    output = tmp_path / "merged_green.pptx"

    pythoncom.CoInitialize()
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    try:
        _create_styled_pptx(
            ppt, first, master_bg_rgb=(180, 20, 20),
            slide_specs=[("First text", None)], master_accent_rgb=(1, 2, 3),
            master_shape_rgb=(180, 20, 20),
            slide_shape_rgb=(180, 20, 20),
        )
        _create_styled_pptx(
            ppt, second, master_bg_rgb=(20, 20, 180),
            slide_specs=[("Second text", None)], master_accent_rgb=(4, 5, 6),
            master_shape_rgb=(20, 20, 180),
            slide_shape_rgb=(20, 20, 180),
        )
    finally:
        ppt.Quit()
        ppt = None
        gc.collect()
        pythoncom.CoUninitialize()

    first_preview = render_first_slide_previews([first], tmp_path / "preview_cache")[0]
    assert first_preview.background_path is not None
    with Image.open(first_preview.background_path).convert("RGB") as rendered_background:
        preview_pixel = rendered_background.getpixel((10, 10))
        assert all(abs(actual - wanted) <= 2 for actual, wanted in zip(preview_pixel, (180, 20, 20)))

    merged = merge_presentations([first, second], output, background_image_path=first_preview.background_path)

    pythoncom.CoInitialize()
    ppt_check = win32com.client.DispatchEx("PowerPoint.Application")
    pres = None
    try:
        pres = ppt_check.Presentations.Open(str(merged), ReadOnly=True, Untitled=False, WithWindow=False)
        assert pres.Slides.Count == 2
        for index in range(1, 3):
            slide = pres.Slides(index)
            slide_text = []
            for shape_index in range(1, slide.Shapes.Count + 1):
                shape = slide.Shapes(shape_index)
                try:
                    if shape.HasTextFrame and shape.TextFrame.HasText:
                        slide_text.append(str(shape.TextFrame.TextRange.Text).strip())
                except Exception:
                    continue
            assert ("First text" if index == 1 else "Second text") in slide_text
            assert slide.FollowMasterBackground == 0
            exported = tmp_path / f"verified_{index}.png"
            slide.Export(str(exported), "PNG", 960, 540)
            with Image.open(exported).convert("RGB") as rendered:
                pixel = rendered.getpixel((10, 10))
                assert all(abs(actual - wanted) <= 2 for actual, wanted in zip(pixel, (180, 20, 20)))
    finally:
        if pres is not None:
            pres.Close()
        ppt_check.Quit()
        gc.collect()
        pythoncom.CoUninitialize()
