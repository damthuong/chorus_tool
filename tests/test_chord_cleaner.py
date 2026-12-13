"""Unit tests for core.chord_cleaner."""

from core.chord_cleaner import (
    clean_lyric_line,
    estimate_page_fit,
    is_chord_group,
    parse_song_lyrics,
    split_songs_from_text,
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


def test_strip_structure_brackets_option():
    raw = "[Điệp khúc]\nHãy[Am] hát lên"
    parsed = parse_song_lyrics(raw, strip_structure_brackets=True)
    assert parsed[0].kind == "structure"
    assert parsed[0].plain_text == "Điệp khúc"
    assert parsed[1].plain_text == "Hãy hát lên"


def test_split_songs_from_text_utility():
    text = """
    # Bài Một
    Hãy[Am] tôn vinh Ngài
    ---
    # Bài Hai
    Chúa[C] là ánh sáng
    """
    songs = split_songs_from_text(text)
    assert len(songs) == 2
    assert songs[0][0] == "Bài Một"
    assert "Hãy[Am] tôn vinh Ngài" in songs[0][1]
    assert songs[1][0] == "Bài Hai"
    assert "Chúa[C] là ánh sáng" in songs[1][1]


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
