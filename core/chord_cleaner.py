"""Chord removal, structure-tag detection, and lyric parsing for Word export."""

from __future__ import annotations

import functools
import os
import re
import struct
from dataclasses import dataclass
from pathlib import Path
from typing import Literal

try:
    import winreg
except ImportError:  # pragma: no cover
    winreg = None

try:
    from PIL import Image, ImageDraw, ImageFont
except ImportError:  # pragma: no cover
    Image = None
    ImageDraw = None
    ImageFont = None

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

_EXPLICIT_TITLE_RE = re.compile(r"^\s*(?:#\s+|tiêu\s*đề\s*:\s*)(.+)$", re.IGNORECASE)
_LEADING_NUMBER_RE = re.compile(r"^\s*\d+(?:\s*[\.\)\-:/]+|\s+)")
_LEADING_PUNCT_RE = re.compile(r"""^[\s\.,;:\?\!\-–—•·\*…/\\|~'"“”‘’]+""")
_TRAILING_PUNCT_RE = re.compile(r"""[\s\.,;:\?\!\-–—•·\*…/\\|~'"“”‘’]+$""")
_TRAILING_NUMBER_RE = re.compile(r"(?:^|\s+)[\.\-\(\[]*\d+[\.\)\]]*$")


def trim_edge_markers(raw_text: str) -> str:
    """Strip leading numbers (1., 2), 3...) and edge punctuation (.,;:?!-...) on lyric lines.

    Preserves blank lines, explicit '# Title' headers, standalone structure labels
    ('[Verse 1]', 'Điệp khúc:'), and chord brackets ('[Am]', '[G]').
    """
    normalized = str(raw_text or "").replace("\r\n", "\n").replace("\r", "\n")
    cleaned_lines: list[str] = []
    for raw_line in normalized.split("\n"):
        stripped = raw_line.strip()
        if not stripped:
            cleaned_lines.append("")
            continue
        if _EXPLICIT_TITLE_RE.match(stripped) or _STANDALONE_STRUCTURE_RE.match(stripped):
            cleaned_lines.append(stripped)
            continue

        # Preserve inline structure prefix like "Điệp khúc: 1. Lời hát..."
        inline_match = _INLINE_STRUCTURE_PREFIX_RE.match(stripped)
        prefix = ""
        body = stripped
        if inline_match:
            prefix = inline_match.group(1).strip() + " "
            body = inline_match.group(2).strip()

        prev = None
        while body != prev:
            prev = body
            body = _LEADING_NUMBER_RE.sub("", body)
            body = _LEADING_PUNCT_RE.sub("", body)
            body = _TRAILING_PUNCT_RE.sub("", body)
            # Only strip trailing standalone numbers (e.g. "... Ngài 1", "... 2") without touching words
            body = _TRAILING_NUMBER_RE.sub("", body)
            body = body.strip()

        cleaned_lines.append(f"{prefix}{body}".strip())

    return "\n".join(cleaned_lines)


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


def _trim_empty_lines(lines: list[ParsedLine]) -> list[ParsedLine]:
    trimmed = list(lines)
    while trimmed and trimmed[0].kind == "empty":
        trimmed.pop(0)
    while trimmed and trimmed[-1].kind == "empty":
        trimmed.pop()
    return trimmed


# A4 page geometry matching core/word_exporter.py (210x297mm, margins 0.65in T/B, 0.70in L/R)
_WORD_A4_WIDTH_PT = 210.0 * 72.0 / 25.4      # 595.276 pt
_WORD_A4_HEIGHT_PT = 297.0 * 72.0 / 25.4     # 841.890 pt
_WORD_PRINT_WIDTH_PT = _WORD_A4_WIDTH_PT - 2.0 * (0.70 * 72.0)   # 494.476 pt
_WORD_PRINT_HEIGHT_PT = _WORD_A4_HEIGHT_PT - 2.0 * (0.65 * 72.0) # 748.290 pt
_WORD_COL2_GAP_PT = 420.0 / 20.0             # 21.0 pt (space_twips=420)
_WORD_COL2_WIDTH_PT = (_WORD_PRINT_WIDTH_PT - _WORD_COL2_GAP_PT) / 2.0  # 236.738 pt
_WORD_MEASURE_SCALE = 4.0

_WORD_KNOWN_FONTS: dict[str, tuple[str, str]] = {
    "times new roman": ("timesbd.ttf", "times.ttf"),
    "arial": ("arialbd.ttf", "arial.ttf"),
    "calibri": ("calibrib.ttf", "calibri.ttf"),
    "tahoma": ("tahomabd.ttf", "tahoma.ttf"),
    "segoe ui": ("segoeuib.ttf", "segoeui.ttf"),
    "georgia": ("georgiab.ttf", "georgia.ttf"),
    "cambria": ("cambriab.ttf", "cambria.ttc"),
    "verdana": ("verdanab.ttf", "verdana.ttf"),
}


@functools.lru_cache(maxsize=1)
def _scan_windows_font_registry() -> dict[str, tuple[str | None, str | None]]:
    mapping: dict[str, list[str | None]] = {}
    if winreg is None:
        return {}
    fonts_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    for hive, subkey in (
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
    ):
        try:
            with winreg.OpenKey(hive, subkey) as key:
                count = winreg.QueryInfoKey(key)[1]
                for i in range(count):
                    try:
                        name, value, _ = winreg.EnumValue(key, i)
                    except OSError:
                        continue
                    if not isinstance(value, str):
                        continue
                    low_val = value.lower()
                    if not (low_val.endswith(".ttf") or low_val.endswith(".otf") or low_val.endswith(".ttc")):
                        continue
                    fpath = Path(value)
                    if not fpath.is_absolute():
                        fpath = fonts_dir / fpath
                    if not fpath.is_file():
                        continue
                    clean_name = re.sub(
                        r"\s*\((TrueType|OpenType)\)\s*$", "", str(name), flags=re.IGNORECASE
                    ).strip()
                    low_name = clean_name.lower()
                    if "italic" in low_name or "oblique" in low_name:
                        continue
                    is_bold = bool(re.search(r"\bbold\b", low_name))
                    family = re.sub(r"\s+\b(bold|regular)\b$", "", low_name).strip()
                    if not family:
                        continue
                    slot = mapping.setdefault(family, [None, None])
                    if is_bold and slot[0] is None:
                        slot[0] = str(fpath)
                    elif not is_bold and slot[1] is None:
                        slot[1] = str(fpath)
        except OSError:
            continue
    return {k: (v[0], v[1]) for k, v in mapping.items()}


@functools.lru_cache(maxsize=64)
def _resolve_word_font_path(font_name: str, bold: bool) -> Path | None:
    fonts_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    key = str(font_name or "Times New Roman").strip().lower()
    if key in _WORD_KNOWN_FONTS:
        b_file, r_file = _WORD_KNOWN_FONTS[key]
        for fname in ([b_file, r_file] if bold else [r_file, b_file]):
            p = fonts_dir / fname
            if p.is_file():
                return p
    reg = _scan_windows_font_registry()
    entry = reg.get(key)
    if entry is not None:
        b_path, r_path = entry
        for raw in ([b_path, r_path] if bold else [r_path, b_path]):
            if raw:
                p = Path(raw)
                if p.is_file():
                    return p
    for fb_key in ("times new roman", "calibri", "arial"):
        b_file, r_file = _WORD_KNOWN_FONTS[fb_key]
        p = fonts_dir / (b_file if bold else r_file)
        if p.is_file():
            return p
    return None


@functools.lru_cache(maxsize=64)
def _read_ttf_word_single_line_ratio(fpath: Path | None) -> float:
    """Read Word's exact single-line height ratio: (usWinAscent + usWinDescent + max(0, hhea.lineGap)) / upm."""
    if fpath is None or not fpath.is_file():
        return 1.15
    try:
        data = fpath.read_bytes()
        off0 = struct.unpack(">I", data[12:16])[0] if data[:4] == b"ttcf" else 0
        num_tables = struct.unpack(">H", data[off0 + 4 : off0 + 6])[0]
        tables: dict[bytes, tuple[int, int]] = {}
        for i in range(num_tables):
            pos = off0 + 12 + i * 16
            tag = data[pos : pos + 4]
            t_off, t_len = struct.unpack(">II", data[pos + 8 : pos + 16])
            tables[tag] = (t_off, t_len)
        if b"head" not in tables or b"OS/2" not in tables:
            return 1.15
        h_off = tables[b"head"][0]
        upm = struct.unpack(">H", data[h_off + 18 : h_off + 20])[0]
        if upm <= 0:
            return 1.15
        o_off = tables[b"OS/2"][0]
        win_asc, win_desc = struct.unpack(">HH", data[o_off + 74 : o_off + 78])
        win_total = win_asc + win_desc
        hhea_total = 0
        if b"hhea" in tables:
            hh_off = tables[b"hhea"][0]
            hh_asc, hh_desc, hh_gap = struct.unpack(">hhh", data[hh_off + 4 : hh_off + 10])
            hhea_total = hh_asc - hh_desc + max(0, hh_gap)
        ratio = max(win_total, hhea_total) / float(upm)
        if 0.9 <= ratio <= 1.8:
            return ratio
    except Exception:
        pass
    return 1.15


@functools.lru_cache(maxsize=128)
def _load_word_pil_font(font_name: str, pt_size: float, bold: bool):
    if ImageFont is None:
        return None
    fpath = _resolve_word_font_path(font_name, bold)
    if fpath is None:
        return None
    try:
        return ImageFont.truetype(str(fpath), size=max(8, round(pt_size * _WORD_MEASURE_SCALE)))
    except Exception:
        return None


@functools.lru_cache(maxsize=1)
def _get_measure_draw():
    if Image is None or ImageDraw is None:
        return None
    return ImageDraw.Draw(Image.new("RGB", (8, 8)))


def _count_word_wrapped_lines(
    text: str,
    *,
    font_name: str,
    pt_size: float,
    bold: bool,
    col_width_pt: float,
) -> int:
    """Count exact visual wrapped lines in Word for a paragraph at the given font & column width."""
    cleaned = text.strip()
    if not cleaned:
        return 1
    draw = _get_measure_draw()
    font = _load_word_pil_font(font_name, pt_size, bold)
    if draw is None or font is None:
        # Fallback character heuristic only if Pillow/font unavailable
        approx_chars = max(12, round((col_width_pt / max(8.0, pt_size)) * 2.15))
        return max(1, (len(cleaned) + approx_chars - 1) // approx_chars)

    max_w_px = col_width_pt * _WORD_MEASURE_SCALE
    words = cleaned.split(" ")
    lines = 1
    current = words[0]
    for word in words[1:]:
        candidate = f"{current} {word}"
        if draw.textlength(candidate, font=font) <= max_w_px:
            current = candidate
        else:
            lines += 1
            current = word
    return lines


def _line_visual_weight(
    line: ParsedLine,
    *,
    font_name: str = "Times New Roman",
    lyric_font_size: int = 20,
    col_width_pt: float = _WORD_COL2_WIDTH_PT,
) -> int:
    if line.kind == "empty":
        return 1
    is_bold = line.kind in ("title", "structure")
    return _count_word_wrapped_lines(
        line.plain_text,
        font_name=font_name,
        pt_size=float(lyric_font_size),
        bold=is_bold,
        col_width_pt=col_width_pt,
    )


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
    font_name: str = "Times New Roman",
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
        weights = [
            _line_visual_weight(
                ln,
                font_name=font_name,
                lyric_font_size=lyric_font_size,
                col_width_pt=_WORD_COL2_WIDTH_PT,
            )
            for ln in trimmed
        ]
        best_stanza: tuple[tuple[int, int], int, int, int] | None = None
        best_any: tuple[tuple[int, int, int], int] | None = None

        for k in range(1, total_lines):
            prev_idx = content_indices[k - 1]
            next_idx = content_indices[k]
            cut_pos = prev_idx + 1
            # Trim empty lines at boundaries of left and right halves
            l_start = 0
            l_end = cut_pos
            while l_start < l_end and trimmed[l_start].kind == "empty":
                l_start += 1
            while l_end > l_start and trimmed[l_end - 1].kind == "empty":
                l_end -= 1
            r_start = cut_pos
            r_end = len(trimmed)
            while r_start < r_end and trimmed[r_start].kind == "empty":
                r_start += 1
            while r_end > r_start and trimmed[r_end - 1].kind == "empty":
                r_end -= 1

            left_w = sum(weights[l_start:l_end])
            right_w = sum(weights[r_start:r_end])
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
    font_name: str = "Times New Roman",
    title_font_size: int = 24,
    line_spacing: float = 1.15,
) -> tuple[int, int, bool]:
    """Estimate exact wrapped line count & A4 single-page fit calibrated to Microsoft Word.

    Uses real A4 printable geometry (core/word_exporter.py), TrueType OS/2+hhea single-line
    metrics, and true font-advance line wrapping.

    Returns (estimated_lines, max_capacity_lines, likely_overflows).
    """
    if not parsed_lines:
        return (0, 24, False)

    eff_size = max(8.0, float(lyric_font_size))
    reg_path = _resolve_word_font_path(font_name, bold=False)
    single_ratio = _read_ttf_word_single_line_ratio(reg_path)
    lyric_line_h = eff_size * single_ratio * line_spacing
    empty_line_h = eff_size * single_ratio + 4.0

    title_lines = [ln for ln in parsed_lines if ln.kind == "title"]
    body_items = _trim_empty_lines([ln for ln in parsed_lines if ln.kind != "title"])

    title_h_pt = 0.0
    for t_ln in title_lines:
        t_wrapped = _count_word_wrapped_lines(
            t_ln.plain_text,
            font_name=font_name,
            pt_size=float(title_font_size),
            bold=True,
            col_width_pt=_WORD_PRINT_WIDTH_PT,
        )
        title_h_pt += t_wrapped * (float(title_font_size) * single_ratio * line_spacing) + 10.0

    avail_h_pt = max(60.0, _WORD_PRINT_HEIGHT_PT - title_h_pt)
    col_width_pt = _WORD_COL2_WIDTH_PT if columns >= 2 else _WORD_PRINT_WIDTH_PT

    def _measure_column(col_lines: list[ParsedLine]) -> tuple[float, int]:
        total_h = 0.0
        vis_lines = 0
        for idx, item in enumerate(col_lines):
            if item.kind == "empty":
                total_h += empty_line_h
                vis_lines += 1
                continue
            wrapped_cnt = _count_word_wrapped_lines(
                item.plain_text,
                font_name=font_name,
                pt_size=eff_size,
                bold=(item.kind == "structure"),
                col_width_pt=col_width_pt,
            )
            vis_lines += wrapped_cnt
            space_before = 6.0 if (item.kind == "structure" and idx > 0) else 0.0
            total_h += space_before + wrapped_cnt * lyric_line_h + 2.0
        return total_h, vis_lines

    avg_para_line_h = lyric_line_h + 1.4
    usable_per_col = max(8, int(avail_h_pt // avg_para_line_h))
    total_capacity = usable_per_col * (2 if columns >= 2 else 1)

    if columns >= 2 and body_items:
        left_lines, right_lines, _, _ = split_lines_for_two_columns(
            body_items,
            column_split_line=column_split_line,
            lyric_font_size=lyric_font_size,
            font_name=font_name,
        )
        left_h, left_vis = _measure_column(left_lines)
        right_h, right_vis = _measure_column(right_lines)
        body_vis = left_vis + right_vis
        overflows = max(left_h, right_h) > avail_h_pt
    else:
        body_h, body_vis = _measure_column(body_items)
        overflows = body_h > avail_h_pt

    return (body_vis, total_capacity, overflows)
