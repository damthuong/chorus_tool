"""Unit tests for core.word_exporter."""

from pathlib import Path

import pytest
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt

from core.word_exporter import SongInput, export_songs_to_word


def _get_section_cols(section) -> int:
    cols = section._sectPr.find(qn("w:cols"))
    if cols is None:
        return 1
    return int(cols.get(qn("w:num"), "1"))


def test_export_empty_list_raises():
    with pytest.raises(ValueError):
        export_songs_to_word([], Path("unused.docx"))


def test_single_song_typography_and_vietnamese_fonts(tmp_path: Path):
    out = tmp_path / "single_song"
    song = SongInput(
        title="Hãy Tôn Vinh Ngài",
        raw_text=(
            "Hãy[Am] tôn vinh Ngài\n\n"
            "[Chorus]\n"
            "Chúa[C] mãi nhân từ\n\n"
            "Bright:\n"
            "Ngợi[G] khen danh Ngài\n\n"
            "Điệp khúc: Hát[F] vang lên nào"
        ),
    )
    saved = export_songs_to_word([song], out, font_name="Times New Roman")
    assert saved.exists()
    assert saved.suffix == ".docx"

    doc = Document(str(saved))
    non_empty = [p for p in doc.paragraphs if p.text.strip()]

    # Title: 24pt, bold, centered
    p_title = non_empty[0]
    assert p_title.text == "Hãy Tôn Vinh Ngài"
    assert p_title.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert p_title.runs[0].bold is True
    assert p_title.runs[0].font.size == Pt(24)

    # Check XML rFonts applied for Vietnamese characters
    r_fonts = p_title.runs[0]._element.rPr.find(qn("w:rFonts"))
    assert r_fonts is not None
    assert r_fonts.get(qn("w:ascii")) == "Times New Roman"
    assert r_fonts.get(qn("w:cs")) == "Times New Roman"

    # Lyric: 20pt, regular, left-aligned
    p_lyric = non_empty[1]
    assert p_lyric.text == "Hãy tôn vinh Ngài"
    assert p_lyric.alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert p_lyric.runs[0].font.size == Pt(20)
    assert p_lyric.runs[0].bold is False
    assert p_lyric.runs[0].italic is False

    # [Chorus] & Bright: bold + italic, 20pt, left-aligned
    for struct_text in ("[Chorus]", "Bright:"):
        match_p = next(p for p in non_empty if p.text == struct_text)
        assert match_p.alignment == WD_ALIGN_PARAGRAPH.LEFT
        assert match_p.runs[0].bold is True
        assert match_p.runs[0].italic is True
        assert match_p.runs[0].font.size == Pt(20)

    # Inline structure prefix
    p_inline = non_empty[-1]
    assert p_inline.runs[0].text == "Điệp khúc: "
    assert p_inline.runs[0].bold is True
    assert p_inline.runs[0].italic is True
    assert p_inline.runs[1].text == "Hát vang lên nào"
    assert p_inline.runs[1].bold is False
    assert p_inline.runs[1].italic is False


def test_multi_song_one_per_page_with_two_columns_and_custom_font_size(tmp_path: Path):
    out = tmp_path / "tuyen_tap.docx"
    songs = [
        SongInput(
            title="Bài Một",
            raw_text="Lời[Am] bài một",
            lyric_font_size=20,
            columns=1,
        ),
        SongInput(
            title="Bài Hai Dài",
            raw_text="[Chorus]\n" + "\n".join(f"Câu[G] hát số {i}" for i in range(1, 25)),
            lyric_font_size=16,
            columns=2,
        ),
        SongInput(
            title="Bài Ba",
            raw_text="Lời[C] bài ba",
            lyric_font_size=20,
            columns=1,
        ),
    ]

    saved = export_songs_to_word(songs, out)
    doc = Document(str(saved))

    # Section layout expected:
    # sec 0: Bài Một (1 col, NEW_PAGE/initial)
    # sec 1: Bài Hai header/title (1 col, NEW_PAGE -> ensures Bài Hai starts on page 2 with centered title)
    # sec 2: Bài Hai body (2 cols, CONTINUOUS)
    # sec 3: Bài Ba (1 col, NEW_PAGE -> ensures Bài Ba starts on page 3)
    assert len(doc.sections) == 4
    assert _get_section_cols(doc.sections[0]) == 1
    assert doc.sections[1].start_type == WD_SECTION.NEW_PAGE
    assert _get_section_cols(doc.sections[1]) == 1
    assert doc.sections[2].start_type == WD_SECTION.CONTINUOUS
    assert _get_section_cols(doc.sections[2]) == 2
    assert doc.sections[3].start_type == WD_SECTION.NEW_PAGE
    assert _get_section_cols(doc.sections[3]) == 1

    # Verify Bài Hai lyric size is 16pt while Bài Ba returns to 20pt
    p_bai2_line = next(p for p in doc.paragraphs if "Câu hát số 1" in p.text)
    assert p_bai2_line.runs[0].font.size == Pt(16)

    p_bai3_line = next(p for p in doc.paragraphs if "Lời bài ba" in p.text)
    assert p_bai3_line.runs[0].font.size == Pt(20)


def test_two_column_export_places_column_break_at_start_of_column_two(tmp_path: Path):
    out = tmp_path / "two_col_balanced.docx"
    song = SongInput(
        title="Bài Hai Đoạn",
        raw_text=(
            "[Verse 1]\n"
            "Lời[C] đoạn một dòng một\n"
            "Lời[G] đoạn một dòng hai\n\n"
            "[Chorus]\n"
            "Lời[Am] đoạn hai dòng một\n"
            "Lời[F] đoạn hai dòng hai"
        ),
        columns=2,
    )
    saved = export_songs_to_word([song], out)
    doc = Document(str(saved))

    col_break_paras = [
        p
        for p in doc.paragraphs
        if any(br.get(qn("w:type")) == "column" for br in p._element.findall(f".//{qn('w:br')}"))
    ]
    assert [p.text for p in col_break_paras] == ["[Chorus]"]
    # Column break must be in the very first run before the text so column 2 aligns with column 1
    first_run_breaks = col_break_paras[0].runs[0]._element.findall(f".//{qn('w:br')}")
    assert any(br.get(qn("w:type")) == "column" for br in first_run_breaks)
    assert col_break_paras[0].paragraph_format.space_before == Pt(0)

    # Manual column_split_line shifts the break to an exact line inside the song
    out_manual = tmp_path / "two_col_manual.docx"
    song_manual = SongInput(
        title="Bài Chỉnh Dòng",
        raw_text="[Verse 1]\nDòng 1\nDòng 2\nDòng 3\nDòng 4",
        columns=2,
        column_split_line=2,
    )
    saved_manual = export_songs_to_word([song_manual], out_manual)
    doc_manual = Document(str(saved_manual))
    manual_breaks = [
        p.text
        for p in doc_manual.paragraphs
        if any(br.get(qn("w:type")) == "column" for br in p._element.findall(f".//{qn('w:br')}"))
    ]
    assert manual_breaks == ["Dòng 2"]


@pytest.mark.com
def test_estimate_page_fit_matches_real_microsoft_word_pagination(tmp_path: Path):
    """Verify estimate_page_fit matches real Microsoft Word page counts across fonts, columns & sizes."""
    import faulthandler
    import gc
    import pythoncom
    import win32com.client
    from core.chord_cleaner import estimate_page_fit, parse_song_lyrics

    boi_than_ta = (
        "1. Có núi[C] ngăn trở hành trình con chăng?\n"
        "Núi [G7]nhọn và cao trước [C]mặt. [C7]\n"
        "Nhìn [F]lên chăm xem Chúa Giê-xu [C/E]Christ,\n"
        "núi [D7]này ắt phải dời [G]đi.\n"
        "Điệp khúc:\n"
        "Không bởi [C]quyền, với năng lực,\n"
        "bởi đại [G7]quyền Thánh Linh muôn [C]đời.\n"
        "Không bởi [C]quyền, với năng lực,\n"
        "bởi đại [G7]quyền Chúa ban cho người[C]. [C7]\n"
        "Đồi cao[F] kia sẽ bị đổi [Em]dời, [Am]\n"
        "núi đồi[Dm] kia [G]sẽ bị đổi dời[C], [C7]\n"
        "đồi [F]cao kia sẽ bị đổi [Em]dời, [Am]\n"
        "bởi đại [Dm]quyền Thánh [G7]Linh muôn [C]đời\n"
        "2. Sông [C]sâu ngăn trở hành trình con chăng?\n"
        "Sông [G7]rộng và sâu trước [C]mặt. [C7]\n"
        "Bước [F]tới sông kia ắt chia đôi [C/E]liền.\n"
        "Con [D7]được qua đến bờ [G]kia.\n"
        "3. Khi [C]con đang gặp nguy nan thử thách?\n"
        "Con [G7]sợ và kinh hãi [C]chăng? [C7]\n"
        "Nhìn [F]lên chăm xem Chúa Giê-xu [C/E]Christ,\n"
        "con [D7]được vững chí bình [G]an.\n"
        "4. Ta [C]tin duy một Giê-xu quyền năng.\n"
        "Chúa truyền[G7] cuồng phong khiếp [C]phục. [C7]\n"
        "Lòng [F]ta can đảm quyết không nao [C/E]sờn.\n"
        "Chính [D7]Ngài sẽ mở đường [G]đi."
    )
    parsed = parse_song_lyrics(boi_than_ta, song_title="Bởi Thần Ta")

    cases = [
        ("Times New Roman", 1, 18),
        ("Times New Roman", 1, 20),
        ("Times New Roman", 2, 20),
        ("Times New Roman", 2, 22),
        ("Times New Roman", 2, 24),
        ("Arial", 2, 20),
        ("Arial", 2, 22),
        ("Calibri", 2, 22),
        ("Calibri", 2, 24),
    ]

    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        for font_name, cols, sz in cases:
            out = tmp_path / f"{font_name}_{cols}_{sz}.docx"
            export_songs_to_word(
                [SongInput(title="Bởi Thần Ta", raw_text=boi_than_ta, lyric_font_size=sz, columns=cols)],
                out,
                font_name=font_name,
            )
            doc = word.Documents.Open(str(out.resolve()), ReadOnly=True)
            try:
                doc.Repaginate()
                real_pages = doc.ComputeStatistics(2)
            finally:
                doc.Close(False)
                doc = None
                gc.collect()
            _, _, est_overflow = estimate_page_fit(
                parsed, lyric_font_size=sz, columns=cols, font_name=font_name
            )
            assert est_overflow == (real_pages > 1), (
                f"Mismatch for {font_name} cols={cols} sz={sz}: Word pages={real_pages}, est_overflow={est_overflow}"
            )
    finally:
        doc = None
        gc.collect()
        if word is not None:
            fh_was_enabled = faulthandler.is_enabled()
            if fh_was_enabled:
                faulthandler.disable()
            try:
                try:
                    word.Quit(0)
                except Exception:
                    pass
                word = None
                gc.collect()
            finally:
                if fh_was_enabled:
                    faulthandler.enable()
        gc.collect()
        pythoncom.CoUninitialize()
