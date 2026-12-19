"""Unit & PowerPoint COM integration tests for core.slide_builder."""

from __future__ import annotations

import os
from pathlib import Path

import pytest
from PIL import Image

from core.ppt_worker import run_in_ppt_worker
from core.slide_builder import (
    SongSlideOptions,
    _hex_to_bgr_int,
    build_song_slides,
    create_song_presentation,
    discover_templates_in_dir,
    extract_song_display_title,
    format_slides_to_script,
    format_song_filename,
    parse_script_to_slides,
    read_pptx_template_preview_styles,
    render_slide_preview_image,
)


def test_format_song_filename_vietnamese_title_case_and_sanitization():
    assert format_song_filename("ngợi khen cha") == "Ngợi Khen Cha"
    assert format_song_filename("NGỢI KHEN CHA") == "Ngợi Khen Cha"
    assert format_song_filename("  cùng đến: dâng lên?  ") == "Cùng Đến Dâng Lên"
    assert format_song_filename("đức chúa trời (tôn vinh)") == "Đức Chúa Trời (Tôn Vinh)"
    assert format_song_filename("   ///   ", fallback="Bài Hát 1") == "Bài Hát 1"


def test_build_song_slides_balanced_2_3_never_mixes_stanzas():
    raw = """
    [Verse 1]
    Dòng[C] một đoạn một
    Dòng[G] hai đoạn một
    Dòng[Am] ba đoạn một
    Dòng[F] bốn đoạn một

    [Chorus]
    Điệp[C] khúc dòng một
    Điệp[G] khúc dòng hai
    Điệp[Am] khúc dòng ba
    Điệp[F] khúc dòng bốn
    Điệp[G] khúc dòng năm

    Bridge: Câu[C] mở đầu bridge
    Câu[G] số hai bridge
    """
    slides = build_song_slides(
        raw,
        song_title="Ngợi Khen Cha",
        lines_mode="balanced_2_3",
        include_title_slide=True,
        hide_structure_labels=True,
    )

    # Slide 0 = Title, Stanza 0 (4 lines) -> 2 + 2, Stanza 1 (5 lines) -> 3 + 2, Stanza 2 (2 lines) -> 2
    assert slides[0].kind == "title"
    assert slides[0].lines == ("Ngợi Khen Cha",)

    lyric_slides = slides[1:]
    assert [len(s.lines) for s in lyric_slides] == [2, 2, 3, 2, 2]
    # Verify stanza boundaries are strictly respected
    assert [s.stanza_index for s in lyric_slides] == [0, 0, 1, 1, 2]
    # Verify chords and structure labels are stripped
    all_text = "\n".join("\n".join(s.lines) for s in lyric_slides)
    assert "[C]" not in all_text
    assert "[Verse 1]" not in all_text
    assert "[Chorus]" not in all_text
    assert "Bridge:" not in all_text
    assert "Câu mở đầu bridge" in lyric_slides[-1].lines[0]

    # Test 7-line stanza splits as 3 + 2 + 2 (never 3 + 3 + 1)
    seven_lines = "\n".join(f"Lời dòng {i}" for i in range(1, 8))
    slides_7 = build_song_slides(seven_lines, include_title_slide=False)
    assert [len(s.lines) for s in slides_7] == [3, 2, 2]

    # Test max_2 and hide_structure_labels=False
    slides_keep = build_song_slides(
        "[Chorus]\nLời[C] một\nLời[G] hai",
        include_title_slide=False,
        lines_mode="max_2",
        hide_structure_labels=False,
    )
    assert slides_keep[0].lines == ("[Chorus]", "Lời một")
    assert slides_keep[1].lines == ("Lời hai",)


def test_slide_script_single_and_double_newline_rules_and_display_title():
    auto = build_song_slides(
        "Dòng 1\nDòng 2\nDòng 3\nDòng 4",
        song_title="Ngợi Khen Cha",
        include_title_slide=True,
    )
    script = format_slides_to_script(auto)
    assert script == "Dòng 1\nDòng 2\n\nDòng 3\nDòng 4"

    # User customizes: put 1 line on slide 1, 3 lines on slide 2 (Enter x1 = same slide, Enter x2 = new slide)
    edited_script = "Dòng 1\n\nDòng 2\nDòng 3\nDòng 4"
    parsed = parse_script_to_slides(edited_script, song_title="Ngợi Khen Cha", include_title_slide=True)
    assert len(parsed) == 3
    assert parsed[0].kind == "title"
    assert parsed[0].lines == ("Ngợi Khen Cha",)
    assert parsed[1].lines == ("Dòng 1",)
    assert parsed[2].lines == ("Dòng 2", "Dòng 3", "Dòng 4")

    # Display title extraction fallback when explicit title is empty
    assert extract_song_display_title("Ngợi Khen Cha", "Lời hát") == "Ngợi Khen Cha"
    assert extract_song_display_title("", "# Cùng Đến Dâng Lên\nLời[C] hát") == "Cùng Đến Dâng Lên"
    assert extract_song_display_title("", "[Verse]\nDương[C] quang cõi trần") == "Dương quang cõi trần"


def test_discover_templates_in_dir_orders_by_mtime_and_ignores_temp(tmp_path: Path):
    files = []
    for i in range(6):
        p = tmp_path / f"Song_{i}.pptx"
        p.write_bytes(b"data")
        os.utime(p, (1000 + i * 100, 1000 + i * 100))
        files.append(p.resolve())
    for ignored in ("~$Song_5.pptx", ".__tmp_song_1234.pptx", "notes.txt"):
        (tmp_path / ignored).write_bytes(b"data")

    # Default limit is 4 most recently modified PowerPoint files
    found = discover_templates_in_dir(tmp_path)
    assert found == [files[5], files[4], files[3], files[2]]


def _create_sample_template_deck(path: Path) -> None:
    """Create a real 2-slide PowerPoint template: Slide 1 = Title style, Slide 2 = Lyric style."""
    title_bgr = _hex_to_bgr_int("#FACC15")
    lyric_bgr = _hex_to_bgr_int("#E2E8F0")
    bg_bgr = _hex_to_bgr_int("#1E293B")

    def _make(ppt) -> None:
        pres = ppt.Presentations.Add(WithWindow=False)
        try:
            pres.PageSetup.SlideWidth = 960
            pres.PageSetup.SlideHeight = 540

            # Slide 1: Title template (Georgia, 44pt, Yellow)
            s1 = pres.Slides.Add(1, 12)
            s1.FollowMasterBackground = 0
            s1.Background.Fill.Solid()
            s1.Background.Fill.ForeColor.RGB = bg_bgr
            tbox = s1.Shapes.AddTextbox(1, 60, 180, 840, 160)
            tbox.TextFrame.TextRange.Text = "Tên Bài Hát Mẫu"
            tbox.TextFrame.TextRange.Font.Name = "Georgia"
            tbox.TextFrame.TextRange.Font.Size = 44
            tbox.TextFrame.TextRange.Font.Bold = -1
            tbox.TextFrame.TextRange.Font.Color.RGB = title_bgr

            # Slide 2: Lyric template (Calibri, 32pt, Light slate) + extra leftover shape
            s2 = pres.Slides.Add(2, 12)
            s2.FollowMasterBackground = 0
            s2.Background.Fill.Solid()
            s2.Background.Fill.ForeColor.RGB = bg_bgr
            lbox = s2.Shapes.AddTextbox(1, 60, 120, 840, 300)
            lbox.TextFrame.TextRange.Text = "Lời mẫu dòng 1\nLời mẫu dòng 2"
            lbox.TextFrame.TextRange.Font.Name = "Calibri"
            lbox.TextFrame.TextRange.Font.Size = 32
            lbox.TextFrame.TextRange.Font.Color.RGB = lyric_bgr
            extra = s2.Shapes.AddTextbox(1, 40, 480, 200, 40)
            extra.TextFrame.TextRange.Text = "Chữ thừa bài cũ"

            pres.SaveAs(str(path.resolve()))
        finally:
            pres.Close()

    run_in_ppt_worker(_make)


@pytest.mark.com
def test_create_song_presentation_inherits_template_slide1_title_and_slide2_lyric_styles(tmp_path: Path):
    template = tmp_path / "Mau_Bai_Hat.pptx"
    output = tmp_path / "Ngợi Khen Cha.pptx"
    _create_sample_template_deck(template)

    slides = build_song_slides(
        "[Verse 1]\nNgợi[C] khen Cha nhân từ\nNgợi[G] khen danh thánh Ngài\n\n[Chorus]\nHát[Am] tôn vinh Ngài mãi\nHát[F] tôn vinh Cha yêu",
        song_title="Ngợi Khen Cha",
    )
    saved = create_song_presentation(slides, output, template_path=template)
    assert saved.is_file()

    def _inspect(ppt):
        pres = ppt.Presentations.Open(str(saved), True, False, False)
        try:
            info = []
            for idx in range(1, pres.Slides.Count + 1):
                sl = pres.Slides(idx)
                texts = []
                primary = None
                for sh_i in range(1, sl.Shapes.Count + 1):
                    shp = sl.Shapes(sh_i)
                    if shp.HasTextFrame and shp.TextFrame.HasText:
                        txt = str(shp.TextFrame.TextRange.Text).strip()
                        if txt:
                            texts.append(txt)
                            if primary is None:
                                f = shp.TextFrame.TextRange.Runs(1).Font
                                primary = (str(f.Name), float(f.Size), int(f.Color.RGB))
                info.append((texts, primary))
            return info
        finally:
            pres.Close()

    inspected = run_in_ppt_worker(_inspect)
    assert len(inspected) == 3  # Slide 1 Title + 2 Lyric slides

    # Slide 1 inherited Georgia 44pt Yellow from Template Slide 1
    assert inspected[0][0] == ["Ngợi Khen Cha"]
    assert inspected[0][1] == ("Georgia", 44.0, _hex_to_bgr_int("#FACC15"))

    # Slides 2 & 3 inherited Calibri 32pt Light slate from Template Slide 2, and leftover extra text cleared
    assert "Ngợi khen Cha nhân từ" in inspected[1][0][0]
    assert len(inspected[1][0]) == 1
    assert inspected[1][1] == ("Calibri", 32.0, _hex_to_bgr_int("#E2E8F0"))
    assert "Hát tôn vinh Ngài mãi" in inspected[2][0][0]
    assert inspected[2][1] == ("Calibri", 32.0, _hex_to_bgr_int("#E2E8F0"))

    # Fast XML preview style reader matches template Slide 1 & Slide 2 without COM
    xml_style = read_pptx_template_preview_styles(template)
    assert xml_style.title_font == "Georgia"
    assert xml_style.title_size == 44.0
    assert xml_style.title_color_hex == "#FACC15"
    assert xml_style.lyric_font == "Calibri"
    assert xml_style.lyric_size == 32.0
    assert xml_style.lyric_color_hex == "#E2E8F0"

    # Pillow 16:9 stage renderer produces crisp 720x405 RGB preview with background image
    bg_img = Image.new("RGB", (640, 360), (16, 48, 88))
    rendered = render_slide_preview_image(slides[0], background_image=bg_img, template_style=xml_style)
    assert rendered.size == (720, 405)
    assert rendered.getpixel((4, 4)) == (16, 48, 88)


@pytest.mark.com
def test_create_song_presentation_with_overrides_and_image_template(tmp_path: Path):
    bg_img = tmp_path / "worship_bg.png"
    Image.new("RGB", (960, 540), (15, 23, 42)).save(bg_img)
    output = tmp_path / "Cùng Đến Dâng Lên.pptx"

    slides = build_song_slides("Hãy[Am] hát tôn vinh Ngài\nNgợi[G] khen danh thánh", song_title="Cùng Đến Dâng Lên")
    opts = SongSlideOptions(
        font_name_override="Arial",
        font_size_override=40,
        text_color_hex_override="#FEF08A",
    )
    saved = create_song_presentation(slides, output, template_path=bg_img, options=opts)
    assert saved.is_file()

    def _inspect(ppt):
        pres = ppt.Presentations.Open(str(saved), True, False, False)
        try:
            s2 = pres.Slides(2)
            for sh_i in range(1, s2.Shapes.Count + 1):
                shp = s2.Shapes(sh_i)
                if shp.HasTextFrame and shp.TextFrame.HasText:
                    f = shp.TextFrame.TextRange.Runs(1).Font
                    return (pres.Slides.Count, str(f.Name), float(f.Size), int(f.Color.RGB))
            return None
        finally:
            pres.Close()

    result = run_in_ppt_worker(_inspect)
    assert result == (2, "Arial", 40.0, _hex_to_bgr_int("#FEF08A"))


def test_read_pptx_template_preview_styles_resolves_theme_black_text_without_srgb(tmp_path: Path):
    """Ensure light-background decks inheriting theme tx1/dk1 black text resolve to #000000, not white."""
    import zipfile

    pptx = tmp_path / "theme_black_text.pptx"
    theme_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <a:themeElements>
        <a:clrScheme name="Office">
          <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
          <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
        </a:clrScheme>
        <a:fontScheme name="Office">
          <a:majorFont><a:latin typeface="Arial"/></a:majorFont>
          <a:minorFont><a:latin typeface="Calibri"/></a:minorFont>
        </a:fontScheme>
      </a:themeElements>
    </a:theme>"""
    master_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
      <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/>
      <p:txStyles>
        <p:titleStyle><a:lvl1pPr><a:defRPr sz="4800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl1pPr></p:titleStyle>
        <p:bodyStyle><a:lvl1pPr><a:defRPr sz="4000"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl1pPr></p:bodyStyle>
      </p:txStyles>
    </p:sldMaster>"""
    slide1_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
           xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
      <p:cSld><p:spTree>
        <p:sp><p:txBody><a:p><a:r><a:rPr lang="vi-VN"/><a:t>Hô-Sa-Na!</a:t></a:r></a:p></p:txBody></p:sp>
      </p:spTree></p:cSld>
    </p:sld>"""
    slide2_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
           xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
      <p:cSld><p:spTree>
        <p:sp><p:txBody><a:p><a:r><a:rPr sz="4200"><a:latin typeface="+mn-lt"/></a:rPr><a:t>Ca ngợi Vua hiển vinh</a:t></a:r></a:p></p:txBody></p:sp>
      </p:spTree></p:cSld>
    </p:sld>"""

    with zipfile.ZipFile(pptx, "w") as zf:
        zf.writestr("ppt/theme/theme1.xml", theme_xml)
        zf.writestr("ppt/slideMasters/slideMaster1.xml", master_xml)
        zf.writestr("ppt/slides/slide1.xml", slide1_xml)
        zf.writestr("ppt/slides/slide2.xml", slide2_xml)

    style = read_pptx_template_preview_styles(pptx)
    assert style.title_color_hex == "#000000"
    assert style.lyric_color_hex == "#000000"
    assert style.lyric_font == "Calibri"
    assert style.lyric_size == 42.0
    assert style.lyric_bold is False
    assert style.lyric_shadow is False


@pytest.mark.com
def test_template_skips_leading_textless_slides_for_xml_and_com_export(tmp_path: Path):
    """When Slide 1 has no text, Slide 2 (first text slide) becomes Title and Slide 3 becomes Lyrics."""
    template = tmp_path / "LeadingBlankTemplate.pptx"
    output = tmp_path / "Hô Sa Na.pptx"
    black_bgr = _hex_to_bgr_int("#000000")
    blue_bgr = _hex_to_bgr_int("#1E3A8A")
    light_bg_bgr = _hex_to_bgr_int("#E2E8F0")

    def _make(ppt) -> None:
        pres = ppt.Presentations.Add(WithWindow=False)
        try:
            pres.PageSetup.SlideWidth = 960
            pres.PageSetup.SlideHeight = 540

            # Slide 1: Cover/blank slide with NO text at all
            s1 = pres.Slides.Add(1, 12)
            s1.FollowMasterBackground = 0
            s1.Background.Fill.Solid()
            s1.Background.Fill.ForeColor.RGB = _hex_to_bgr_int("#000000")

            # Slide 2: First slide with text -> Title template (Arial 46pt Blue)
            s2 = pres.Slides.Add(2, 12)
            s2.FollowMasterBackground = 0
            s2.Background.Fill.Solid()
            s2.Background.Fill.ForeColor.RGB = light_bg_bgr
            tbox = s2.Shapes.AddTextbox(1, 60, 180, 840, 160)
            tbox.TextFrame.TextRange.Text = "Hô-Sa-Na!"
            tbox.TextFrame.TextRange.Font.Name = "Arial"
            tbox.TextFrame.TextRange.Font.Size = 46
            tbox.TextFrame.TextRange.Font.Color.RGB = blue_bgr

            # Slide 3: Next slide with text -> Lyric template (Tahoma 34pt Black)
            s3 = pres.Slides.Add(3, 12)
            s3.FollowMasterBackground = 0
            s3.Background.Fill.Solid()
            s3.Background.Fill.ForeColor.RGB = light_bg_bgr
            lbox = s3.Shapes.AddTextbox(1, 60, 120, 840, 300)
            lbox.TextFrame.TextRange.Text = "Ca ngợi Vua hiển vinh"
            lbox.TextFrame.TextRange.Font.Name = "Tahoma"
            lbox.TextFrame.TextRange.Font.Size = 34
            lbox.TextFrame.TextRange.Font.Color.RGB = black_bgr

            pres.SaveAs(str(template.resolve()))
        finally:
            pres.Close()

    run_in_ppt_worker(_make)

    # XML reader skips Slide 1 (no text) and reads Slide 2 as Title + Slide 3 as Lyrics
    xml_style = read_pptx_template_preview_styles(template)
    assert xml_style.title_font == "Arial"
    assert xml_style.title_size == 46.0
    assert xml_style.title_color_hex == "#1E3A8A"
    assert xml_style.lyric_font == "Tahoma"
    assert xml_style.lyric_size == 34.0
    assert xml_style.lyric_color_hex == "#000000"

    # COM export skips Slide 1 (no text) and preserves exact Title (Slide 2) & Lyric (Slide 3) formatting
    slides = build_song_slides("Ngợi[C] khen Chúa nhân từ\nCa[G] ngợi danh Ngài", song_title="Hô Sa Na")
    saved = create_song_presentation(slides, output, template_path=template)
    assert saved.is_file()

    def _inspect(ppt):
        pres = ppt.Presentations.Open(str(saved), True, False, False)
        try:
            out = []
            for idx in range(1, pres.Slides.Count + 1):
                sl = pres.Slides(idx)
                for sh_i in range(1, sl.Shapes.Count + 1):
                    shp = sl.Shapes(sh_i)
                    if shp.HasTextFrame and shp.TextFrame.HasText:
                        f = shp.TextFrame.TextRange.Runs(1).Font
                        out.append((str(shp.TextFrame.TextRange.Text).strip(), str(f.Name), float(f.Size), int(f.Color.RGB)))
                        break
            return out
        finally:
            pres.Close()

    inspected = run_in_ppt_worker(_inspect)
    assert inspected[0] == ("Hô Sa Na", "Arial", 46.0, blue_bgr)
    assert inspected[1][1:] == ("Tahoma", 34.0, black_bgr)


@pytest.mark.com
def test_preview_line_wrapping_and_geometry_match_real_powerpoint(tmp_path: Path):
    """Verify XML reads exact slide/textbox geometry and preview wraps identically to PowerPoint."""
    from PIL import ImageDraw
    from core.slide_builder import SlideSpec, _load_pil_font, _wrap_line_to_width

    template_864 = tmp_path / "MacFont864Template.pptx"
    template_900 = tmp_path / "MacFont900Template.pptx"
    ppt_png_864 = tmp_path / "real_ppt_864.png"

    def _make(ppt, path: Path, left: float, box_w: float, export_png: Path | None) -> None:
        pres = ppt.Presentations.Add(WithWindow=False)
        try:
            pres.PageSetup.SlideWidth = 960
            pres.PageSetup.SlideHeight = 540
            s1 = pres.Slides.Add(1, 12)
            tbox = s1.Shapes.AddTextbox(1, left, 180, box_w, 160)
            tbox.TextFrame.TextRange.Text = "Bởi Thần Ta"
            tbox.TextFrame.TextRange.Font.Name = "BlinkMacSystemFont"
            tbox.TextFrame.TextRange.Font.Size = 70

            s2 = pres.Slides.Add(2, 12)
            s2.FollowMasterBackground = 0
            s2.Background.Fill.Solid()
            s2.Background.Fill.ForeColor.RGB = 0xFFFFFF
            lbox = s2.Shapes.AddTextbox(1, left, 80, box_w, 380)
            lbox.TextFrame.WordWrap = -1
            tr = lbox.TextFrame.TextRange
            tr.Text = "Có núi ngăn trở hành trình con chăng\nNúi nhọn và cao trước mặt"
            tr.Font.Name = "BlinkMacSystemFont"
            tr.Font.Size = 70
            tr.Font.Color.RGB = 0x000000
            tr.ParagraphFormat.Alignment = 2

            pres.SaveAs(str(path.resolve()))
            if export_png is not None:
                s2.Export(str(export_png.resolve()), "PNG", 720, 405)
        finally:
            pres.Close()

    run_in_ppt_worker(lambda ppt: _make(ppt, template_864, 48.0, 864.0, ppt_png_864))
    run_in_ppt_worker(lambda ppt: _make(ppt, template_900, 30.0, 900.0, None))

    # Case 1: 864pt textbox -> both PowerPoint and Preview wrap to ["...hành trình", "con chăng"] + 1-line line 2
    style_864 = read_pptx_template_preview_styles(template_864)
    assert style_864.slide_width_pt == 960.0
    assert style_864.slide_height_pt == 540.0
    assert abs(style_864.lyric_layout.left_pt - 48.0) < 1.0
    assert abs(style_864.lyric_layout.width_pt - 864.0) < 1.0
    assert style_864.lyric_layout.align == "ctr"

    def _wrapped_for(style):
        sx = 720.0 / style.slide_width_pt
        sy = 405.0 / style.slide_height_pt
        mw = (style.lyric_layout.width_pt - style.lyric_layout.inset_left_pt - style.lyric_layout.inset_right_pt) * sx
        f = _load_pil_font(style.lyric_font, round(style.lyric_size * sy), style.lyric_bold, fallback_font=style.theme_minor_font)
        d = ImageDraw.Draw(Image.new("RGB", (720, 405)))
        return (
            _wrap_line_to_width(d, "Có núi ngăn trở hành trình con chăng", f, mw),
            _wrap_line_to_width(d, "Núi nhọn và cao trước mặt", f, mw),
        )

    w1_864, w2_864 = _wrapped_for(style_864)
    assert w1_864 == ["Có núi ngăn trở hành trình", "con chăng"]
    assert w2_864 == ["Núi nhọn và cao trước mặt"]

    # Case 2: 900pt wide textbox -> wraps to ["...hành trình con", "chăng"] + 1-line line 2
    style_900 = read_pptx_template_preview_styles(template_900)
    assert abs(style_900.lyric_layout.width_pt - 900.0) < 1.0
    w1_900, w2_900 = _wrapped_for(style_900)
    assert w1_900 == ["Có núi ngăn trở hành trình con", "chăng"]
    assert w2_900 == ["Núi nhọn và cao trước mặt"]

    # Rendered PNG text span width must match real PowerPoint's exported PNG within <= 8px
    spec = SlideSpec(
        kind="lyric",
        lines=("Có núi ngăn trở hành trình con chăng", "Núi nhọn và cao trước mặt"),
        stanza_index=0,
    )
    rendered = render_slide_preview_image(
        spec,
        width=720,
        height=405,
        background_image=Image.new("RGB", (720, 405), (255, 255, 255)),
        template_style=style_864,
    )
    assert rendered.size == (720, 405)

    def _dark_x_span(img: Image.Image) -> int:
        gray = img.convert("L")
        px = gray.load()
        xs = [x for y in range(gray.height) for x in range(gray.width) if px[x, y] < 200]
        return (max(xs) - min(xs)) if xs else 0

    ppt_span = _dark_x_span(Image.open(ppt_png_864))
    pil_span = _dark_x_span(rendered)
    assert abs(pil_span - ppt_span) <= 8, f"Preview span {pil_span}px diverged from PowerPoint {ppt_span}px"
