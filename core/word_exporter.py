"""Export cleaned multi-song lyrics to formatted Microsoft Word (.docx) files."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re
from typing import Iterable

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Mm, Pt
from docx.text.paragraph import Paragraph

from core.chord_cleaner import (
    ParsedLine,
    _STANDALONE_STRUCTURE_RE,
    parse_song_lyrics,
    split_lines_for_two_columns,
)
from core.slide_builder import format_song_filename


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
    custom_filename: str = ""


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


def _extract_section_meta(sect_pr) -> tuple[str, int]:
    """Return (start_type, num_columns) from a Word w:sectPr element."""
    type_el = sect_pr.find(qn("w:type"))
    start_type = (type_el.get(qn("w:val")) if type_el is not None else None) or "nextPage"
    cols_el = sect_pr.find(qn("w:cols"))
    num_cols = 1
    if cols_el is not None:
        try:
            num_cols = max(1, int(cols_el.get(qn("w:num"), "1")))
        except (TypeError, ValueError):
            num_cols = 1
    return start_type, num_cols


def _paragraph_is_centered(para: Paragraph) -> bool:
    """Return True if a paragraph or its style specifies center alignment."""
    if para.alignment == WD_ALIGN_PARAGRAPH.CENTER:
        return True
    if para.alignment is None and para.style is not None:
        return para.style.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER
    return False


def _effective_run_pt(para: Paragraph, run, fallback_pt: float) -> float:
    """Resolve effective font size in points for a run via run, paragraph style, or fallback."""
    if run.font.size is not None:
        return float(run.font.size.pt)
    if para.style is not None and para.style.font.size is not None:
        return float(para.style.font.size.pt)
    return fallback_pt


def _effective_run_bold(para: Paragraph, run) -> bool:
    """Resolve effective bold flag for a run via run or paragraph style."""
    if run.bold is not None:
        return bool(run.bold)
    if para.style is not None and para.style.font.bold is not None:
        return bool(para.style.font.bold)
    return False


def _first_paragraph_is_title(non_empty_paras: list[Paragraph], normal_pt: float | None) -> bool:
    """Return True when the first non-empty paragraph looks like a song title."""
    first_p = non_empty_paras[0]
    if _paragraph_is_centered(first_p):
        return True

    first_runs = [r for r in first_p.runs if r.text.strip()]
    body_runs = [(bp, r) for bp in non_empty_paras[1:] for r in bp.runs if r.text.strip()]
    if not first_runs or not body_runs:
        return False

    fallback_pt = normal_pt if normal_pt is not None else 12.0
    first_sizes = [_effective_run_pt(first_p, r, fallback_pt) for r in first_runs]
    body_sizes = [_effective_run_pt(bp, r, fallback_pt) for bp, r in body_runs]
    if max(first_sizes) > max(body_sizes):
        return True

    return (
        all(_effective_run_bold(first_p, r) for r in first_runs)
        and any(not _effective_run_bold(bp, r) for bp, r in body_runs)
        and not _STANDALONE_STRUCTURE_RE.match(first_p.text.strip())
    )


def _normalize_chunk_lines(paragraphs: list[Paragraph]) -> str:
    """Convert Word paragraphs to normalized newline-joined lyric text."""
    cleaned: list[str] = []
    for para in paragraphs:
        sublines = para.text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
        for sub in sublines:
            text = sub.strip()
            if not text:
                if cleaned and cleaned[-1] != "":
                    cleaned.append("")
            else:
                cleaned.append(text)
    while cleaned and cleaned[-1] == "":
        cleaned.pop()
    return "\n".join(cleaned)


def import_songs_from_docx(docx_path: str | Path) -> list[SongInput]:
    """Import one or more songs from a .docx file, preserving 1/2-column layout."""
    path = Path(docx_path)
    doc = Document(str(path))
    stem = path.stem

    sections: list[tuple[list[Paragraph], str, int]] = []
    current_paras: list[Paragraph] = []
    for child in doc.element.body:
        local_tag = child.tag.split("}")[-1]
        if local_tag == "p":
            para = Paragraph(child, doc)
            current_paras.append(para)
            p_pr = child.find(qn("w:pPr"))
            sect_pr = p_pr.find(qn("w:sectPr")) if p_pr is not None else None
            if sect_pr is not None:
                start_type, num_cols = _extract_section_meta(sect_pr)
                sections.append((current_paras, start_type, num_cols))
                current_paras = []
        elif local_tag == "sectPr":
            start_type, num_cols = _extract_section_meta(child)
            sections.append((current_paras, start_type, num_cols))
            current_paras = []

    if current_paras:
        sections.append((current_paras, "nextPage", 1))

    chunks: list[tuple[list[Paragraph], int]] = []
    for sec_idx, (sec_paras, start_type, num_cols) in enumerate(sections):
        sec_columns = 2 if num_cols >= 2 else 1
        if sec_idx > 0 and start_type.casefold() == "continuous" and chunks:
            prev_paras, prev_cols = chunks[-1]
            prev_paras.extend(sec_paras)
            chunks[-1] = (prev_paras, max(prev_cols, sec_columns))
        else:
            chunks.append((list(sec_paras), sec_columns))

    non_empty_chunks = [
        (paras, cols) for paras, cols in chunks if any(p.text.strip() for p in paras)
    ]
    if not non_empty_chunks:
        return [SongInput(title=stem, raw_text="")]

    normal_style = doc.styles["Normal"] if "Normal" in doc.styles else None
    normal_pt = (
        float(normal_style.font.size.pt)
        if (normal_style is not None and normal_style.font.size is not None)
        else None
    )
    single_chunk = len(non_empty_chunks) == 1

    songs: list[SongInput] = []
    for chunk_paras, cols in non_empty_chunks:
        non_empty_paras = [p for p in chunk_paras if p.text.strip()]
        if _first_paragraph_is_title(non_empty_paras, normal_pt):
            first_p = non_empty_paras[0]
            title = first_p.text.strip()
            first_idx = next(
                i for i, p in enumerate(chunk_paras) if p._element is first_p._element
            )
            raw_text = _normalize_chunk_lines(chunk_paras[first_idx + 1 :])
        else:
            title = stem if single_chunk else ""
            raw_text = _normalize_chunk_lines(chunk_paras)

        songs.append(SongInput(title=title, raw_text=raw_text, columns=cols))

    return songs


def plan_individual_docx_stems(songs: Iterable[SongInput]) -> list[str]:
    """Compute deduplicated .docx filename stems for individual song exports."""
    song_list = list(songs)
    seen_stems: set[str] = set()
    stems: list[str] = []
    for idx, song in enumerate(song_list, start=1):
        raw_custom = (song.custom_filename or "").strip()
        if raw_custom.lower().endswith(".docx"):
            raw_custom = raw_custom[:-5].strip()
        if raw_custom:
            safe_custom = re.sub(r'[\\/:*?"<>|]+', " ", raw_custom).strip().strip(".")
            base_stem = safe_custom or format_song_filename(song.title, fallback=f"Bai_{idx}")
        else:
            base_stem = format_song_filename(song.title, fallback=f"Bai_{idx}")
        candidate = base_stem
        if candidate.casefold() in seen_stems:
            suffix_num = 2
            while f"{base_stem} ({suffix_num})".casefold() in seen_stems:
                suffix_num += 1
            candidate = f"{base_stem} ({suffix_num})"
        seen_stems.add(candidate.casefold())
        stems.append(candidate)
    return stems


def export_songs_individually(
    songs: Iterable[SongInput],
    output_dir: str | Path,
    *,
    font_name: str = "Times New Roman",
    line_spacing: float = 1.15,
) -> list[Path]:
    """Export each song as an individual Title-Cased .docx file inside output_dir."""
    song_list = list(songs)
    if not song_list:
        raise ValueError("Danh sách bài hát trống, không thể xuất file Word.")

    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    stems = plan_individual_docx_stems(song_list)
    exported_paths: list[Path] = []
    for song, candidate in zip(song_list, stems):
        out_path = out_dir / f"{candidate}.docx"
        saved = export_songs_to_word(
            [song],
            out_path,
            font_name=font_name,
            line_spacing=line_spacing,
        )
        exported_paths.append(saved)

    return exported_paths
