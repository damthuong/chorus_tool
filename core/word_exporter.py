"""Export cleaned multi-song lyrics to formatted Microsoft Word (.docx) files."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Mm, Pt

from core.chord_cleaner import ParsedLine, parse_song_lyrics, split_lines_for_two_columns


@dataclass
class SongInput:
    """Represents one song to be placed on its own Word page."""

    title: str
    raw_text: str
    lyric_font_size: int = 20
    title_font_size: int = 24
    columns: int = 1
    smart_chord_only: bool = True
    strip_structure_brackets: bool = False
    column_split_line: int | None = None


def _apply_font_family(run_or_style, font_name: str) -> None:
    """Apply font family across ASCII, HAnsi, and Complex Script XML attributes."""
    run_or_style.font.name = font_name
    r_pr = run_or_style._element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), font_name)
    r_fonts.set(qn("w:hAnsi"), font_name)
    r_fonts.set(qn("w:cs"), font_name)


def _configure_a4_section(section) -> None:
    """Configure A4 dimensions and balanced margins for large-font lyric sheets."""
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)


def _set_section_columns(section, num_columns: int, space_twips: int = 420) -> None:
    """Set w:cols on a Word section so 2-column lyrics keep the centered title above."""
    sect_pr = section._sectPr
    cols = sect_pr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        pg_mar = sect_pr.find(qn("w:pgMar"))
        if pg_mar is not None:
            pg_mar.addnext(cols)
        else:
            sect_pr.append(cols)
    cols.set(qn("w:num"), str(max(1, num_columns)))
    cols.set(qn("w:space"), str(space_twips))


def _render_lines_into_doc(
    doc: Document,
    lines: list[ParsedLine],
    *,
    font_name: str,
    lyric_font_size: int,
    title_font_size: int,
    line_spacing: float,
    leading_column_break: bool = False,
):
    """Append styled paragraphs for a list of ParsedLine objects and return the last paragraph."""
    last_paragraph = None
    for idx, line in enumerate(lines):
        if line.kind == "empty":
            p = doc.add_paragraph()
            if idx == 0 and leading_column_break:
                p.add_run().add_break(WD_BREAK.COLUMN)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.0
            last_paragraph = p
            continue

        p = doc.add_paragraph()
        if idx == 0 and leading_column_break:
            # Put the column break at the start of column 2's first paragraph so
            # Word does not push a trailing empty line onto the top of column 2.
            p.add_run().add_break(WD_BREAK.COLUMN)
        p.paragraph_format.line_spacing = line_spacing
        last_paragraph = p

        if line.kind == "title":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(10)
            for seg in line.segments:
                run = p.add_run(seg.text)
                _apply_font_family(run, font_name)
                run.font.size = Pt(title_font_size)
                run.bold = True
                run.italic = seg.italic
        elif line.kind == "structure":
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(6 if idx > 0 else 0)
            p.paragraph_format.space_after = Pt(2)
            for seg in line.segments:
                run = p.add_run(seg.text)
                _apply_font_family(run, font_name)
                run.font.size = Pt(lyric_font_size)
                run.bold = True
                run.italic = True
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(2)
            for seg in line.segments:
                run = p.add_run(seg.text)
                _apply_font_family(run, font_name)
                run.font.size = Pt(lyric_font_size)
                run.bold = seg.bold
                run.italic = seg.italic
    return last_paragraph


def export_songs_to_word(
    songs: Iterable[SongInput],
    output_path: str | Path,
    *,
    font_name: str = "Times New Roman",
    line_spacing: float = 1.15,
) -> Path:
    """Create a single .docx containing all songs, each on its own page.

    Rules enforced:
    - Each song starts on a new page.
    - Title: default 24pt, bold, center-aligned across the full page width.
    - Structure tags (Bright/Bridge, Chorus, Điệp khúc...): bold + italic, left-aligned.
    - Lyrics: default 20pt (customizable per song), regular, left-aligned.
    - If a song uses 2 columns, a Continuous Section Break places the body in
      2 columns while keeping the centered title above.
    """
    song_list = list(songs)
    if not song_list:
        raise ValueError("Danh sách bài hát trống, không thể xuất file Word.")

    out = Path(output_path)
    if out.suffix.lower() != ".docx":
        out = out.with_suffix(".docx")
    out.parent.mkdir(parents=True, exist_ok=True)

    doc = Document()
    normal_style = doc.styles["Normal"]
    _apply_font_family(normal_style, font_name)
    normal_style.font.size = Pt(20)

    for song_idx, song in enumerate(song_list):
        if song_idx == 0:
            header_sec = doc.sections[0]
        else:
            header_sec = doc.add_section(WD_SECTION.NEW_PAGE)

        _configure_a4_section(header_sec)
        _set_section_columns(header_sec, num_columns=1)

        parsed = parse_song_lyrics(
            song.raw_text,
            song_title=song.title,
            smart_chord_only=song.smart_chord_only,
            strip_structure_brackets=song.strip_structure_brackets,
        )

        title_lines = [ln for ln in parsed if ln.kind == "title"]
        body_lines = [ln for ln in parsed if ln.kind != "title"]

        # Trim leading empty lines right after title
        while body_lines and body_lines[0].kind == "empty":
            body_lines.pop(0)

        if title_lines:
            _render_lines_into_doc(
                doc,
                title_lines,
                font_name=font_name,
                lyric_font_size=song.lyric_font_size,
                title_font_size=song.title_font_size,
                line_spacing=line_spacing,
            )

        if song.columns >= 2 and body_lines:
            body_sec = doc.add_section(WD_SECTION.CONTINUOUS)
            _configure_a4_section(body_sec)
            _set_section_columns(body_sec, num_columns=2)

            left_lines, right_lines, _, _ = split_lines_for_two_columns(
                body_lines,
                column_split_line=song.column_split_line,
                lyric_font_size=song.lyric_font_size,
                font_name=font_name,
            )
            _render_lines_into_doc(
                doc,
                left_lines,
                font_name=font_name,
                lyric_font_size=song.lyric_font_size,
                title_font_size=song.title_font_size,
                line_spacing=line_spacing,
            )
            if right_lines:
                _render_lines_into_doc(
                    doc,
                    right_lines,
                    font_name=font_name,
                    lyric_font_size=song.lyric_font_size,
                    title_font_size=song.title_font_size,
                    line_spacing=line_spacing,
                    leading_column_break=bool(left_lines),
                )
        elif body_lines:
            _render_lines_into_doc(
                doc,
                body_lines,
                font_name=font_name,
                lyric_font_size=song.lyric_font_size,
                title_font_size=song.title_font_size,
                line_spacing=line_spacing,
            )

    doc.save(str(out))
    return out
