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


def estimate_page_fit(
    parsed_lines: list[ParsedLine],
    *,
    lyric_font_size: int = 20,
    columns: int = 1,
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

    body_lines = 0
    has_title = False
    for item in parsed_lines:
        if item.kind == "title":
            has_title = True
            continue
        if item.kind == "empty":
            body_lines += 1
            continue
        text_len = len(item.plain_text)
        wrapped = max(1, (text_len + chars_per_line - 1) // chars_per_line)
        body_lines += wrapped

    # Title takes ~2.5 body lines at the top of the page
    title_reserve = 3 if has_title else 0
    usable_per_col = max(10, base_capacity_per_col - title_reserve)
    total_capacity = usable_per_col * (2 if columns >= 2 else 1)

    return (body_lines, total_capacity, body_lines > total_capacity)
