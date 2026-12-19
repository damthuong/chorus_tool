"""Unit tests for individual .docx export and multi-song .docx import."""

from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.shared import Pt

from core.word_exporter import (
    SongInput,
    export_songs_individually,
    export_songs_to_word,
    import_songs_from_docx,
    plan_individual_docx_stems,
)


def test_export_songs_individually_uses_title_case_and_deduplicates(tmp_path: Path):
    songs = [
        SongInput(title="ngợi khen cha", raw_text="Verse 1\nNgợi khen danh Chúa"),
        SongInput(title="NGỢI KHEN CHA", raw_text="Verse 1\nLời khác"),
        SongInput(title="", raw_text="Bài không tiêu đề"),
    ]

    exported = export_songs_individually(songs, tmp_path)

    assert [p.name for p in exported] == [
        "Ngợi Khen Cha.docx",
        "Ngợi Khen Cha (2).docx",
        "Bai_3.docx",
    ]
    assert all(p.is_file() for p in exported)

    first_doc = Document(str(exported[0]))
    assert any("Ngợi khen danh Chúa" in p.text for p in first_doc.paragraphs)
    assert not any("Lời khác" in p.text for p in first_doc.paragraphs)


def test_import_songs_from_docx_roundtrips_single_and_multi_song_with_columns(tmp_path: Path):
    song1 = SongInput(
        title="Aba Cha Yêu Ơi",
        columns=2,
        raw_text="[Chorus]\nAba Cha yêu ơi\nCon dâng lên Ngài",
    )
    song2 = SongInput(
        title="Bởi Ân Điển",
        columns=1,
        raw_text="Verse 1\nBởi ân điển Chúa",
    )

    single_path = export_songs_to_word([song1], tmp_path / "single.docx")
    imported_single = import_songs_from_docx(single_path)
    assert len(imported_single) == 1
    assert imported_single[0].title == "Aba Cha Yêu Ơi"
    assert imported_single[0].columns == 2
    assert imported_single[0].raw_text == "[Chorus]\nAba Cha yêu ơi\nCon dâng lên Ngài"

    merged_path = export_songs_to_word([song1, song2], tmp_path / "merged.docx")
    imported_multi = import_songs_from_docx(merged_path)
    assert len(imported_multi) == 2

    assert imported_multi[0].title == "Aba Cha Yêu Ơi"
    assert imported_multi[0].columns == 2
    assert imported_multi[0].raw_text == "[Chorus]\nAba Cha yêu ơi\nCon dâng lên Ngài"

    assert imported_multi[1].title == "Bởi Ân Điển"
    assert imported_multi[1].columns == 1
    assert imported_multi[1].raw_text == "Verse 1\nBởi ân điển Chúa"


def test_import_plain_docx_without_styled_title_falls_back_to_filename_stem(tmp_path: Path):
    plain_path = tmp_path / "Bài Ca Ngợi Khen.docx"
    doc = Document()
    doc.add_paragraph("Dòng lời thứ nhất")
    doc.add_paragraph("Dòng lời thứ hai")
    doc.save(str(plain_path))

    imported = import_songs_from_docx(plain_path)

    assert len(imported) == 1
    assert imported[0].title == "Bài Ca Ngợi Khen"
    assert imported[0].columns == 1
    assert "Dòng lời thứ nhất" in imported[0].raw_text
    assert "Dòng lời thứ hai" in imported[0].raw_text


def test_import_empty_docx_returns_single_empty_song_with_stem(tmp_path: Path):
    empty_path = tmp_path / "Trong_Khong.docx"
    doc = Document()
    doc.save(str(empty_path))

    imported = import_songs_from_docx(empty_path)

    assert imported == [SongInput(title="Trong_Khong", raw_text="")]


def test_import_detects_bold_larger_left_aligned_title_and_skips_empty_trailing_section(
    tmp_path: Path,
):
    docx_path = tmp_path / "external.docx"
    doc = Document()
    p_title = doc.add_paragraph()
    r_title = p_title.add_run("Chúa Là Đấng Chăn Giữ")
    r_title.bold = True
    r_title.font.size = Pt(18)

    p_body = doc.add_paragraph()
    r_body = p_body.add_run("Tôi chẳng thiếu thốn gì")
    r_body.font.size = Pt(12)

    doc.add_section(WD_SECTION.NEW_PAGE)
    doc.save(str(docx_path))

    imported = import_songs_from_docx(docx_path)

    assert len(imported) == 1
    assert imported[0].title == "Chúa Là Đấng Chăn Giữ"
    assert imported[0].raw_text == "Tôi chẳng thiếu thốn gì"


def test_plan_individual_docx_stems_handles_custom_sanitization_and_dedup(tmp_path: Path):
    songs = [
        SongInput(title="ngợi khen cha", raw_text="Lời 1"),
        SongInput(title="NGỢI KHEN CHA", raw_text="Lời 2"),
        SongInput(title="Bài 3", raw_text="Lời 3", custom_filename="Custom:Name*.docx"),
        SongInput(title="Bài 4", raw_text="Lời 4", custom_filename="custom name"),
        SongInput(title="", raw_text="Lời 5", custom_filename="..."),
    ]

    stems = plan_individual_docx_stems(songs)
    assert stems == [
        "Ngợi Khen Cha",
        "Ngợi Khen Cha (2)",
        "Custom Name",
        "custom name (2)",
        "Bai_5",
    ]

    exported = export_songs_individually(songs, tmp_path)
    assert [p.stem for p in exported] == stems
