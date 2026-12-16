"""Chord removal, structure-tag detection, and lyric parsing for Word export."""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Literal

LineKind = Literal["empty", "title", "structure", "lyric"]

# Strict musical chord pattern (root A-G uppercase to avoid matching words like
# "Chorus", "Bridge", "Bright", "Ending", "Intro", "ĐK").
_SINGLE_CHORD_RE = re.compile(
    r"^(?:"
    r"[A-G](?:[#b♯♭])?"
    r"(?:(?:maj|min|dim|aug|sus|add|m|M)?[0-9]{0,2}(?:[#b+\-][0-9]{1,2})?)*"
    r"(?:\((?:maj|min|dim|aug|sus|add|[#b+\-0-9,])+\))?"
    r"(?:[°ø+])?"
    r"(?:/[A-G](?:[#b♯♭])?)?"
    r"|N\.?C\.?|Tacet"
    r")$"
)

_BRACKET_RE = re.compile(r"\[([^\[\]]+)\]")

# Structure keywords (includes user's "bright" alongside "bridge", plus Vietnamese & English terms)
_STRUCTURE_KEYWORDS = (
    r"pre[-\s]?chorus"
    r"|chorus"
    r"|điệp\s*khúc"
    r"|đk"
    r"|bridge"
    r"|bright"
    r"|verse"
    r"|phiên\s*khúc"
    r"|pk"
    r"|intro"
    r"|outro"
    r"|giang\s*tấu"
    r"|gian\s*tấu"
    r"|dạo(?:\s*nhạc)?"
    r"|kết"
    r"|coda"
    r"|ending"
    r"|tag"
    r"|hook"
    r"|vamp"
    r"|lời\s*\d*"
)

_STANDALONE_STRUCTURE_RE = re.compile(
    rf"^\s*(?:\[\s*(?:{_STRUCTURE_KEYWORDS})(?:\s*\d+[a-zA-Z]?)?\s*\]"
    rf"|(?:{_STRUCTURE_KEYWORDS})(?:\s*\d+[a-zA-Z]?)?\s*[:.\-]?)\s*$",
    re.IGNORECASE,
)

_INLINE_STRUCTURE_PREFIX_RE = re.compile(
    rf"^\s*(\[\s*(?:{_STRUCTURE_KEYWORDS})(?:\s*\d+[a-zA-Z]?)?\s*\]"
    rf"|(?:{_STRUCTURE_KEYWORDS})(?:\s*\d+[a-zA-Z]?)?\s*[:.])\s+(.+)$",
    re.IGNORECASE,
)

_SONG_SEPARATOR_RE = re.compile(r"^\s*(?:---+|===+)\s*$")
_EXPLICIT_TITLE_RE = re.compile(r"^\s*(?:#\s+|tiêu\s*đề\s*:\s*)(.+)$", re.IGNORECASE)


@dataclass(frozen=True)
class TextSegment:
    """A styled run segment inside a parsed lyric line."""

    text: str
    bold: bool = False
    italic: bool = False


@dataclass(frozen=True)
class ParsedLine:
    """Cleaned line with its semantic role and segment styles."""

    kind: LineKind
    segments: tuple[TextSegment, ...]

    @property
    def plain_text(self) -> str:
        return "".join(seg.text for seg in self.segments)


def is_chord_group(content: str) -> bool:
    """Return True if the text inside [...] contains only musical chord tokens."""
    stripped = content.strip()
    if not stripped:
        return False

    tokens = re.split(r"[\s,|]+", stripped)
    has_chord = False
    for tok in tokens:
        if not tok or tok in {"-", "–", "—", "/"}:
            continue
        if not _SINGLE_CHORD_RE.match(tok):
            return False
        has_chord = True
    return has_chord


def is_structure_token(content: str) -> bool:
    """Return True if bracket content is a song structure marker (Chorus, Bright, Điệp khúc...)."""
    return bool(
        re.match(
            rf"^\s*(?:{_STRUCTURE_KEYWORDS})(?:\s*\d+[a-zA-Z]?)?\s*$",
            content,
            re.IGNORECASE,
        )
    )


def _normalize_spacing(line: str) -> str:
    """Collapse repeated horizontal spaces caused by chord removal and tidy punctuation."""
    cleaned = re.sub(r"[ \t]{2,}", " ", line)
    cleaned = re.sub(r"\s+([,.;:!?])", r"\1", cleaned)
    return cleaned.strip()


def clean_lyric_line(
    line: str,
    *,
    smart_chord_only: bool = True,
    strip_structure_brackets: bool = False,
) -> str:
    """Remove chord annotations from a single line and normalize whitespace."""

    def _replace_bracket(match: re.Match[str]) -> str:
        inner = match.group(1)
        if is_structure_token(inner):
            return inner.strip() if strip_structure_brackets else match.group(0)
        if smart_chord_only:
            return "" if is_chord_group(inner) else match.group(0)
        return ""

    without_chords = _BRACKET_RE.sub(_replace_bracket, line)
    return _normalize_spacing(without_chords)


def parse_song_lyrics(
    raw_text: str,
    *,
    song_title: str = "",
    smart_chord_only: bool = True,
    strip_structure_brackets: bool = False,
) -> list[ParsedLine]:
    """Parse one song's text into styled lines (title, structure, lyric, empty)."""
    parsed: list[ParsedLine] = []

    clean_title = song_title.strip()
    if clean_title:
        parsed.append(
            ParsedLine(
                kind="title",
                segments=(TextSegment(clean_title, bold=True, italic=False),),
            )
        )

    lines = raw_text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    for raw_line in lines:
        cleaned = clean_lyric_line(
            raw_line,
            smart_chord_only=smart_chord_only,
            strip_structure_brackets=strip_structure_brackets,
        )

        if not cleaned:
            if parsed and parsed[-1].kind != "empty":
                parsed.append(ParsedLine(kind="empty", segments=()))
            continue

        title_match = _EXPLICIT_TITLE_RE.match(cleaned)
        if title_match:
            title_text = title_match.group(1).strip()
            if title_text:
                if clean_title and title_text.casefold() == clean_title.casefold():
                    continue
                parsed.append(
                    ParsedLine(
                        kind="title",
                        segments=(TextSegment(title_text, bold=True, italic=False),),
                    )
                )
                continue

        if _STANDALONE_STRUCTURE_RE.match(cleaned):
            label = cleaned
            if strip_structure_brackets and label.startswith("[") and label.endswith("]"):
                label = label[1:-1].strip()
            parsed.append(
                ParsedLine(
                    kind="structure",
                    segments=(TextSegment(label, bold=True, italic=True),),
                )
            )
            continue

        inline_match = _INLINE_STRUCTURE_PREFIX_RE.match(cleaned)
        if inline_match:
            prefix = inline_match.group(1).strip()
            rest = inline_match.group(2).strip()
            if strip_structure_brackets and prefix.startswith("[") and prefix.endswith("]"):
                prefix = prefix[1:-1].strip()
            parsed.append(
                ParsedLine(
                    kind="lyric",
                    segments=(
                        TextSegment(prefix + " ", bold=True, italic=True),
                        TextSegment(rest, bold=False, italic=False),
                    ),
                )
            )
            continue

        parsed.append(
            ParsedLine(
                kind="lyric",
                segments=(TextSegment(cleaned, bold=False, italic=False),),
            )
        )

    while parsed and parsed[-1].kind == "empty":
        parsed.pop()

    return parsed


def split_songs_from_text(raw_text: str) -> list[tuple[str, str]]:
    """Utility to split a multi-song block separated by --- / === into (title, body) pairs."""
    normalized = raw_text.replace("\r\n", "\n").replace("\r", "\n")
    blocks: list[list[str]] = [[]]
    for line in normalized.split("\n"):
        if _SONG_SEPARATOR_RE.match(line):
            blocks.append([])
        else:
            blocks[-1].append(line)

    songs: list[tuple[str, str]] = []
    for block in blocks:
        # Trim leading/trailing empty lines inside each block
        while block and not block[0].strip():
            block.pop(0)
        while block and not block[-1].strip():
            block.pop()
        if not block:
            continue

        title = ""
        first_match = _EXPLICIT_TITLE_RE.match(block[0])
        if first_match:
            title = first_match.group(1).strip()
            body = "\n".join(block[1:]).lstrip("\n")
        else:
            body = "\n".join(block)
        songs.append((title, body))

    return songs


def _trim_empty_lines(lines: list[ParsedLine]) -> list[ParsedLine]:
    trimmed = list(lines)
    while trimmed and trimmed[0].kind == "empty":
        trimmed.pop(0)
    while trimmed and trimmed[-1].kind == "empty":
        trimmed.pop()
    return trimmed


def _line_visual_weight(line: ParsedLine, chars_per_line: int) -> int:
    if line.kind == "empty":
        return 1
    return max(1, (len(line.plain_text) + chars_per_line - 1) // chars_per_line)


def split_body_into_stanzas(body_lines: list[ParsedLine]) -> list[list[ParsedLine]]:
    """Group non-title parsed lines into logical stanzas separated by blank lines or structure tags."""
    trimmed = _trim_empty_lines(body_lines)
    stanzas: list[list[ParsedLine]] = []
    current: list[ParsedLine] = []
    for line in trimmed:
        if line.kind == "empty":
            if current:
                stanzas.append(current)
                current = []
            continue
        if line.kind == "structure" and current and any(item.kind != "structure" for item in current):
            stanzas.append(current)
            current = [line]
            continue
        current.append(line)

    if current:
        stanzas.append(current)
    return stanzas


def split_lines_for_two_columns(
    body_lines: list[ParsedLine],
    *,
    column_split_line: int | None = None,
    lyric_font_size: int = 20,
) -> tuple[list[ParsedLine], list[ParsedLine], int, int]:
    """Split song body lines into balanced left/right columns with line-level precision.

    In automatic mode (column_split_line=None), prefers clean stanza boundaries when
    they produce a reasonably balanced split, and falls back to line-level balancing
    if a very long stanza would leave the two columns lopsided.

    Returns (left_lines, right_lines, effective_split_line, total_content_lines).
    """
    trimmed = _trim_empty_lines(body_lines)
    content_indices = [idx for idx, line in enumerate(trimmed) if line.kind != "empty"]
    total_lines = len(content_indices)
    if total_lines == 0:
        return ([], [], 0, 0)
    if total_lines == 1:
        return (trimmed, [], 1, 1)

    if column_split_line is not None:
        split_line = max(1, min(column_split_line, total_lines - 1))
    else:
        chars_per_line = max(14, round(21 * (20 / max(10, lyric_font_size))))
        best_stanza: tuple[tuple[int, int], int, int, int] | None = None
        best_any: tuple[tuple[int, int, int], int] | None = None

        for k in range(1, total_lines):
            prev_idx = content_indices[k - 1]
            next_idx = content_indices[k]
            cut_pos = prev_idx + 1
            left_part = _trim_empty_lines(trimmed[:cut_pos])
            right_part = _trim_empty_lines(trimmed[cut_pos:])
            left_w = sum(_line_visual_weight(ln, chars_per_line) for ln in left_part)
            right_w = sum(_line_visual_weight(ln, chars_per_line) for ln in right_part)
            diff = abs(left_w - right_w)
            tie_break = 0 if left_w >= right_w else 1

            leaves_orphan_structure = trimmed[prev_idx].kind == "structure"
            has_blank_between = next_idx > prev_idx + 1
            starts_new_structure = trimmed[next_idx].kind == "structure" and not leaves_orphan_structure
            is_stanza_boundary = has_blank_between or starts_new_structure

            if is_stanza_boundary and not leaves_orphan_structure:
                stanza_score = (diff, tie_break)
                if best_stanza is None or stanza_score < best_stanza[0]:
                    best_stanza = (stanza_score, k, diff, left_w + right_w)

            any_score = (1 if leaves_orphan_structure else 0, diff, tie_break)
            if best_any is None or any_score < best_any[0]:
                best_any = (any_score, k)

        if best_stanza is not None:
            _, stanza_k, stanza_diff, total_w = best_stanza
            max_allowed_diff = max(4, round(0.25 * total_w))
            if stanza_diff <= max_allowed_diff:
                split_line = stanza_k
            else:
                split_line = best_any[1] if best_any is not None else stanza_k
        else:
            split_line = best_any[1] if best_any is not None else 1

    cut_pos = content_indices[split_line - 1] + 1
    left_lines = _trim_empty_lines(trimmed[:cut_pos])
    right_lines = _trim_empty_lines(trimmed[cut_pos:])
    return (left_lines, right_lines, split_line, total_lines)


def estimate_page_fit(
    parsed_lines: list[ParsedLine],
    *,
    lyric_font_size: int = 20,
    columns: int = 1,
    column_split_line: int | None = None,
) -> tuple[int, int, bool]:
    """Estimate wrapped line count vs approximate A4 single-page capacity.

    Returns (estimated_lines, max_capacity_lines, likely_overflows).
    """
    if not parsed_lines:
        return (0, 22, False)

    # Approximate A4 capacity at ~0.75-0.8in top/bottom margins:
    # At 20pt with 1.15 spacing, ~24 lines fit per column; 16pt fits ~31 lines, etc.
    base_capacity_per_col = max(14, round(24 * (20 / max(10, lyric_font_size))))
    chars_per_line = (
        max(14, round(21 * (20 / max(10, lyric_font_size))))
        if columns >= 2
        else max(28, round(46 * (20 / max(10, lyric_font_size))))
    )

    body_items: list[ParsedLine] = []
    body_lines = 0
    has_title = False
    for item in parsed_lines:
        if item.kind == "title":
            has_title = True
            continue
        body_items.append(item)
        body_lines += _line_visual_weight(item, chars_per_line)

    # Title takes ~2.5 body lines at the top of the page
    title_reserve = 3 if has_title else 0
    usable_per_col = max(10, base_capacity_per_col - title_reserve)
    total_capacity = usable_per_col * (2 if columns >= 2 else 1)

    overflows = body_lines > total_capacity
    if columns >= 2 and body_items and not overflows:
        left_lines, right_lines, _, _ = split_lines_for_two_columns(
            body_items,
            column_split_line=column_split_line,
            lyric_font_size=lyric_font_size,
        )
        left_w = sum(_line_visual_weight(ln, chars_per_line) for ln in left_lines)
        right_w = sum(_line_visual_weight(ln, chars_per_line) for ln in right_lines)
        if max(left_w, right_w) > usable_per_col:
            overflows = True

    return (body_lines, total_capacity, overflows)
