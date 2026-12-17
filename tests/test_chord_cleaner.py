"""Unit tests for core.chord_cleaner."""

from core.chord_cleaner import (
    clean_lyric_line,
    estimate_page_fit,
    is_chord_group,
    parse_song_lyrics,
    split_lines_for_two_columns,
    trim_edge_markers,
)


def test_user_example_removes_chord_cleanly():
    assert clean_lyric_line("Hãy[Am] tôn vinh Ngài") == "Hãy tôn vinh Ngài"


def test_complex_chords_and_spacing_normalization():
    assert clean_lyric_line("Hãy [Am] tôn   vinh [G7/B]Ngài") == "Hãy tôn vinh Ngài"
    assert clean_lyric_line("[C]Hãy tôn[Fmaj7] vinh[C#m7] Ngài[Asus4]") == "Hãy tôn vinh Ngài"
    assert clean_lyric_line("Ngài [C], mãi mãi [G]!") == "Ngài, mãi mãi!"
    assert clean_lyric_line("Tôn vinh [Am G] Ngài [C - F/C]") == "Tôn vinh Ngài"
    assert clean_lyric_line("Dừng lại [N.C.] một nhịp") == "Dừng lại một nhịp"


def test_chord_detection_does_not_match_structure_labels():
    assert is_chord_group("Am") is True
    assert is_chord_group("F#m7/C#") is True
    assert is_chord_group("Cmaj7") is True
    assert is_chord_group("Chorus") is False
    assert is_chord_group("Bridge") is False
    assert is_chord_group("Bright") is False
    assert is_chord_group("Coda") is False
    assert is_chord_group("Ending") is False
    assert is_chord_group("ĐK") is False


def test_parse_song_classifies_title_structure_and_lyrics():
    raw = """
    [Verse 1]
    Hãy[Am] tôn vinh [F]Ngài

    [Chorus]
    [C]Chúa rất nhân [G]từ

    Bright:
    Ngợi[Dm] khen danh [G]Ngài

    Điệp khúc: Hãy[C] hát lên [G]nào
    """
    parsed = parse_song_lyrics(raw, song_title="Hãy Tôn Vinh Ngài")

    assert parsed[0].kind == "title"
    assert parsed[0].plain_text == "Hãy Tôn Vinh Ngài"
    assert parsed[0].segments[0].bold is True

    structures = [ln for ln in parsed if ln.kind == "structure"]
    assert [s.plain_text for s in structures] == ["[Verse 1]", "[Chorus]", "Bright:"]
    for s in structures:
        assert s.segments[0].bold is True
        assert s.segments[0].italic is True

    inline_line = parsed[-1]
    assert inline_line.kind == "lyric"
    assert inline_line.segments[0].text == "Điệp khúc: "
    assert inline_line.segments[0].bold is True
    assert inline_line.segments[0].italic is True
    assert inline_line.segments[1].text == "Hãy hát lên nào"
    assert inline_line.segments[1].bold is False
    assert inline_line.segments[1].italic is False

    # Explicit # title matching song_title should not duplicate title line
    dedup = parse_song_lyrics("# Hãy Tôn Vinh Ngài\nLời[C] hát", song_title="Hãy Tôn Vinh Ngài")
    assert len([ln for ln in dedup if ln.kind == "title"]) == 1


def test_strip_structure_brackets_option():
    raw = "[Điệp khúc]\nHãy[Am] hát lên"
    parsed = parse_song_lyrics(raw, strip_structure_brackets=True)
    assert parsed[0].kind == "structure"
    assert parsed[0].plain_text == "Điệp khúc"
    assert parsed[1].plain_text == "Hãy hát lên"


def test_trim_edge_markers_strips_numbers_and_punctuation_without_breaking_chords_or_structure():
    raw = "\n".join(
        [
            "# Ngợi Khen Cha",
            "[Verse 1]",
            "1. Dương quang cõi trần,...",
            "2) Hãy[Am] tôn vinh Ngài: ?",
            "- Chúa yêu con thật bao la! 1",
            "",
            "Điệp khúc: 3. Hát lên nào,,;",
            "Ngợi khen Ngài[G].",
        ]
    )
    cleaned = trim_edge_markers(raw)
    assert cleaned.splitlines() == [
        "# Ngợi Khen Cha",
        "[Verse 1]",
        "Dương quang cõi trần",
        "Hãy[Am] tôn vinh Ngài",
        "Chúa yêu con thật bao la",
        "",
        "Điệp khúc: Hát lên nào",
        "Ngợi khen Ngài[G]",
    ]


def test_estimate_page_fit_handles_font_size_and_two_columns():
    long_body = "\n".join(f"Lời ca số {i}" for i in range(1, 30))
    parsed = parse_song_lyrics(long_body, song_title="Bài Dài")

    lines_20_1c, cap_20_1c, over_20_1c = estimate_page_fit(parsed, lyric_font_size=20, columns=1)
    lines_20_2c, cap_20_2c, over_20_2c = estimate_page_fit(parsed, lyric_font_size=20, columns=2)
    _, cap_14_1c, _ = estimate_page_fit(parsed, lyric_font_size=14, columns=1)

    assert lines_20_1c == 29
    assert over_20_1c is True
    assert cap_20_2c > cap_20_1c
    assert lines_20_2c <= cap_20_2c
    assert over_20_2c is False
    assert cap_14_1c > cap_20_1c

    # Lopsided manual split pushing 25 lines into column 1 must warn overflow even though total fits 2 columns
    _, _, over_lopsided = estimate_page_fit(
        parsed, lyric_font_size=20, columns=2, column_split_line=25
    )
    assert over_lopsided is True


def test_split_lines_for_two_columns_balances_stanzas_and_supports_line_shift():
    raw = """
    [Verse 1]
    Dòng một[C] đoạn một
    Dòng hai[G] đoạn một

    [Chorus]
    Dòng một[Am] điệp khúc
    Dòng hai[F] điệp khúc
    """
    parsed = parse_song_lyrics(raw)
    left, right, split_line, total_lines = split_lines_for_two_columns(parsed)

    assert total_lines == 6
    assert split_line == 3
    assert [ln.plain_text for ln in left] == ["[Verse 1]", "Dòng một đoạn một", "Dòng hai đoạn một"]
    assert [ln.plain_text for ln in right] == ["[Chorus]", "Dòng một điệp khúc", "Dòng hai điệp khúc"]

    # Manual line-level shift moves 1 line from left to right without leaving leading empty lines
    left_m, right_m, split_m, _ = split_lines_for_two_columns(parsed, column_split_line=2)
    assert split_m == 2
    assert [ln.plain_text for ln in left_m] == ["[Verse 1]", "Dòng một đoạn một"]
    assert right_m[0].plain_text == "Dòng hai đoạn một"
    assert right_m[-1].plain_text == "Dòng hai điệp khúc"

    # Very long middle stanza falls back to line-level balancing instead of lopsided columns
    long_middle = parse_song_lyrics(
        "Mở đầu 1\nMở đầu 2\n\n"
        + "\n".join(f"Câu giữa {i}" for i in range(1, 13))
        + "\n\nKết 1\nKết 2"
    )
    left_lm, right_lm, _, total_lm = split_lines_for_two_columns(long_middle)
    assert total_lm == 16
    assert abs(len([x for x in left_lm if x.kind != "empty"]) - len([x for x in right_lm if x.kind != "empty"])) <= 2
