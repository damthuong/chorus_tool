"""Real PowerPoint COM and real CustomTkinter widget tests for first-slide preview."""

from __future__ import annotations

import gc
import weakref
from pathlib import Path

import customtkinter as ctk
import pytest
from PIL import Image

import core.ppt_preview as preview
from core.ppt_worker import run_in_ppt_worker
from ui.ppt_tab import _configure_preview_card_image


def _rgb_to_bgr(rgb: tuple[int, int, int]) -> int:
    r, g, b = rgb
    return r + (g << 8) + (b << 16)


def _create_real_solid_pptx(
    path: Path,
    *,
    bg_rgb: tuple[int, int, int] = (20, 83, 45),
    text: str = "Tiêu đề bài hát",
) -> Path:
    def _build(ppt) -> None:
        pres = ppt.Presentations.Add(WithWindow=False)
        try:
            pres.PageSetup.SlideWidth = 960
            pres.PageSetup.SlideHeight = 540
            slide = pres.Slides.Add(1, 12)
            slide.FollowMasterBackground = 0
            slide.Background.Fill.Solid()
            slide.Background.Fill.ForeColor.RGB = _rgb_to_bgr(bg_rgb)
            box = slide.Shapes.AddTextbox(1, 120, 200, 720, 140)
            box.TextFrame.TextRange.Text = text
            box.TextFrame.TextRange.Font.Size = 44
            box.TextFrame.TextRange.Font.Color.RGB = _rgb_to_bgr((255, 255, 255))
            pres.SaveAs(str(path.resolve()))
        finally:
            pres.Close()

    run_in_ppt_worker(_build)
    return path


@pytest.mark.com
def test_first_slide_preview_exports_page_one_and_reuses_cache(tmp_path: Path, monkeypatch):
    source = _create_real_solid_pptx(tmp_path / "source.pptx", bg_rgb=(20, 83, 45), text="Aba Cha Yêu Ơi")
    cache = tmp_path / "cache"

    first = preview.render_first_slide_previews([source], cache, width=320)

    assert len(first) == 1
    assert first[0].thumbnail_path is not None and first[0].thumbnail_path.is_file()
    assert first[0].background_path is not None and first[0].background_path.is_file()
    assert first[0].error == ""
    assert list(tmp_path.glob(".__first_slide_*")) == []

    with Image.open(first[0].thumbnail_path) as image:
        assert image.size == (320, 180)
        r, g, b = image.convert("RGB").getpixel((5, 5))
        assert abs(r - 20) <= 12 and abs(g - 83) <= 12 and abs(b - 45) <= 12

    with Image.open(first[0].background_path) as image:
        assert image.size == (1920, 1080)
        # Center area where textbox used to sit must be solid green background (text cleared)
        cr, cg, cb = image.convert("RGB").getpixel((960, 540))
        assert abs(cr - 20) <= 12 and abs(cg - 83) <= 12 and abs(cb - 45) <= 12

    thumb_mtime = first[0].thumbnail_path.stat().st_mtime_ns
    bg_mtime = first[0].background_path.stat().st_mtime_ns

    # Second call with unchanged file must hit disk cache without invoking PowerPoint COM again
    worker_calls = 0
    real_worker = preview.run_in_ppt_worker

    def _spy_worker(job, **kwargs):
        nonlocal worker_calls
        worker_calls += 1
        return real_worker(job, **kwargs)

    monkeypatch.setattr(preview, "run_in_ppt_worker", _spy_worker)
    second = preview.render_first_slide_previews([source], cache, width=320)

    assert worker_calls == 0
    assert second[0].thumbnail_path == first[0].thumbnail_path
    assert second[0].background_path == first[0].background_path
    assert second[0].thumbnail_path.stat().st_mtime_ns == thumb_mtime
    assert second[0].background_path.stat().st_mtime_ns == bg_mtime


@pytest.mark.com
def test_first_slide_preview_reports_file_error_without_dropping_other_cards(tmp_path: Path):
    good = _create_real_solid_pptx(tmp_path / "good.pptx", bg_rgb=(20, 83, 45))
    bad = tmp_path / "bad.pptx"
    bad.write_bytes(b"corrupted-not-a-real-pptx-archive")

    results = preview.render_first_slide_previews([good, bad], tmp_path / "cache")

    assert len(results) == 2
    assert results[0].thumbnail_path is not None and results[0].thumbnail_path.is_file()
    assert results[0].error == ""
    assert results[1].thumbnail_path is None
    assert results[1].error != ""


def test_clearing_preview_keeps_previous_tk_image_alive_until_reconfigured():
    root = ctk.CTk()
    root.withdraw()
    try:
        pil_img = Image.new("RGB", (160, 90), (20, 83, 45))
        ctk_img = ctk.CTkImage(light_image=pil_img, dark_image=pil_img, size=(160, 90))
        lbl = ctk.CTkLabel(root, text="", image=ctk_img)
        lbl.pack()
        root.update_idletasks()

        old_image_ref = weakref.ref(ctk_img)
        card = {"image_ref": ctk_img, "image": lbl}
        del ctk_img

        _configure_preview_card_image(card, None, "Đang tạo preview...")
        root.update_idletasks()
        gc.collect()

        assert card["image_ref"] is None
        assert lbl.cget("text") == "Đang tạo preview..."
        assert lbl.cget("image") == ""
        assert old_image_ref() is None
    finally:
        root.destroy()


@pytest.mark.com
def test_clear_slide_text_shapes_clears_grouped_and_table_text():
    """Verify _clear_slide_text_shapes clears plain textbox, real PowerPoint Group, and real Table cells."""

    def _run_com_check(ppt) -> tuple[str, list[str], str]:
        pres = ppt.Presentations.Add(WithWindow=False)
        try:
            slide = pres.Slides.Add(1, 12)

            plain = slide.Shapes.AddTextbox(1, 40, 40, 300, 60)
            plain.TextFrame.TextRange.Text = "Tiêu đề"

            g1 = slide.Shapes.AddTextbox(1, 40, 120, 220, 50)
            g1.TextFrame.TextRange.Text = "Chữ trong group 1"
            g2 = slide.Shapes.AddTextbox(1, 280, 120, 220, 50)
            g2.TextFrame.TextRange.Text = "Chữ trong group 2"
            grouped = slide.Shapes.Range([g1.Name, g2.Name]).Group()

            table_shape = slide.Shapes.AddTable(1, 1, 40, 220, 300, 80)
            table_shape.Table.Cell(1, 1).Shape.TextFrame.TextRange.Text = "Chữ trong bảng"

            preview._clear_slide_text_shapes(slide)

            plain_after = str(plain.TextFrame.TextRange.Text)
            group_after = [
                str(grouped.GroupItems(i).TextFrame.TextRange.Text)
                for i in range(1, grouped.GroupItems.Count + 1)
            ]
            table_after = str(table_shape.Table.Cell(1, 1).Shape.TextFrame.TextRange.Text)
            return plain_after, group_after, table_after
        finally:
            pres.Close()

    plain_text, group_texts, table_text = run_in_ppt_worker(_run_com_check)
    assert plain_text == ""
    assert group_texts == ["", ""]
    assert table_text == ""
