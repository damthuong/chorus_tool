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
