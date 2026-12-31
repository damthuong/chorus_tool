"""Build PowerPoint song decks from chord-cleaned lyrics with stanza-aware 2-3 line slides."""

from __future__ import annotations

import functools
import math
import os
import posixpath
import re
import shutil
import uuid
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

try:
    import winreg
except ImportError:  # pragma: no cover
    winreg = None

from PIL import Image, ImageDraw, ImageFont

from core.chord_cleaner import ParsedLine, parse_song_lyrics
from core.ppt_merger import _apply_background_image, _resolve_theme_font_name
from core.ppt_worker import run_in_ppt_worker

ProgressCallback = Callable[[int, int, str], None]

PPT_TEMPLATE_EXTS = {".pptx", ".ppt", ".pptm"}
IMAGE_TEMPLATE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".webp"}
_INVALID_FILENAME_CHARS_RE = re.compile(r'[\\/:*?"<>|]+')
_MULTISPACE_RE = re.compile(r"\s+")


@dataclass(frozen=True)
class SlideSpec:
    """One slide planned for a song presentation."""

    kind: str  # "title" | "lyric"
    lines: tuple[str, ...]
    stanza_index: int | None = None


@dataclass(frozen=True)
class SongSlideOptions:
    """Layout and optional typography overrides when generating a song PowerPoint."""

    lines_mode: str = "balanced_2_3"  # "balanced_2_3" | "max_2" | "max_3"
    include_title_slide: bool = True
    hide_structure_labels: bool = True
    font_name_override: str | None = None
    font_size_override: int | None = None
    text_color_hex_override: str | None = None


@dataclass(frozen=True)
class _TextStyleSnapshot:
    font_name: str | None = None
    font_size: float | None = None
    bold: int | None = None
    italic: int | None = None
    color_rgb: int | None = None
    shadow: int | None = None
    alignment: int | None = None


def format_song_filename(title: str, fallback: str = "Bai_Hat_Moi") -> str:
    """Format a Vietnamese song title into Title Case filename preserving diacritics.

    Example: 'ngợi khen cha' -> 'Ngợi Khen Cha' (used as 'Ngợi Khen Cha.pptx').
    """
    cleaned = _INVALID_FILENAME_CHARS_RE.sub(" ", str(title or ""))
    cleaned = _MULTISPACE_RE.sub(" ", cleaned).strip().strip(".")
    if not cleaned:
        return fallback

    words: list[str] = []
    for raw_word in cleaned.split(" "):
        if not raw_word:
            continue
        # Capitalize the first alphabetic character in each word, lowercase the rest
        chars = list(raw_word)
        cap_done = False
        for i, ch in enumerate(chars):
            if ch.isalpha():
                if not cap_done:
                    chars[i] = ch.upper()
                    cap_done = True
                else:
                    chars[i] = ch.lower()
        words.append("".join(chars))
    return " ".join(words) or fallback


def discover_templates_in_dir(folder: Path | None, limit: int = 4) -> list[Path]:
    """Return up to `limit` most recently modified PowerPoint files inside `folder`."""
    if folder is None or not folder.is_dir():
        return []
    candidates: list[tuple[float, Path]] = []
    try:
        for entry in folder.iterdir():
            if not entry.is_file():
                continue
            if entry.name.startswith("~$") or entry.name.startswith(".__tmp_"):
                continue
            if entry.suffix.lower() not in PPT_TEMPLATE_EXTS:
                continue
            try:
                mtime = entry.stat().st_mtime
            except OSError:
                mtime = 0.0
            candidates.append((mtime, entry.resolve()))
    except OSError:
        return []
    candidates.sort(key=lambda pair: (-pair[0], pair[1].name.lower()))
    return [path for _, path in candidates[: max(1, limit)]]


def _split_stanza_into_chunks(lines: list[str], lines_mode: str) -> list[tuple[str, ...]]:
    """Split one stanza's lines into slides without mixing lines across stanzas."""
    n = len(lines)
    if n == 0:
        return []
    if lines_mode == "max_2":
        return [tuple(lines[i : i + 2]) for i in range(0, n, 2)]
    if lines_mode == "max_3":
        return [tuple(lines[i : i + 3]) for i in range(0, n, 3)]

    # Default balanced_2_3: evenly distribute across ceil(n / 3) slides so every slide
    # has 2 or 3 lines (e.g. 4 -> 2+2, 5 -> 3+2, 7 -> 3+2+2, never a lonely 1-line tail).
    slide_count = max(1, math.ceil(n / 3))
    base, remainder = divmod(n, slide_count)
    chunks: list[tuple[str, ...]] = []
    cursor = 0
    for idx in range(slide_count):
        take = base + (1 if idx < remainder else 0)
        chunks.append(tuple(lines[cursor : cursor + take]))
        cursor += take
    return chunks


def _extract_stanzas_from_parsed(
    parsed: list[ParsedLine], *, hide_structure_labels: bool
) -> tuple[str, list[list[str]]]:
    """Extract song title and stanza line lists from parsed lyric lines."""
    detected_title = ""
    stanzas: list[list[str]] = []
    current: list[str] = []

    def _flush() -> None:
        nonlocal current
        if current:
            stanzas.append(current)
            current = []

    for line in parsed:
        if line.kind == "title":
            if not detected_title and line.plain_text.strip():
                detected_title = line.plain_text.strip()
            continue

        if line.kind == "empty":
            _flush()
            continue

        if line.kind == "structure":
            # Structure headers always start a new stanza boundary
            _flush()
            if not hide_structure_labels and line.plain_text.strip():
                current.append(line.plain_text.strip())
            continue

        # Regular lyric line (may contain an inline structure prefix like "Điệp khúc: Lời...")
        has_inline_prefix = (
            len(line.segments) >= 2
            and line.segments[0].bold
            and line.segments[0].italic
        )
        if has_inline_prefix:
            _flush()
            if hide_structure_labels:
                lyric_only = "".join(
                    seg.text for seg in line.segments[1:]
                ).strip()
                if lyric_only:
                    current.append(lyric_only)
            else:
                text = line.plain_text.strip()
                if text:
                    current.append(text)
            continue

        text = line.plain_text.strip()
        if text:
            current.append(text)

    _flush()
    return detected_title, stanzas


def build_song_slides(
    raw_text: str,
    *,
    song_title: str = "",
    lines_mode: str = "balanced_2_3",
    include_title_slide: bool = True,
    hide_structure_labels: bool = True,
) -> list[SlideSpec]:
    """Clean chords from raw lyrics and split into Title slide + stanza-aware lyric slides."""
    parsed = parse_song_lyrics(
        raw_text,
        song_title=song_title,
        smart_chord_only=True,
        strip_structure_brackets=False,
    )
    detected_title, stanzas = _extract_stanzas_from_parsed(
        parsed, hide_structure_labels=hide_structure_labels
    )
    effective_title = song_title.strip() or detected_title

    slides: list[SlideSpec] = []
    if include_title_slide and effective_title:
        slides.append(SlideSpec(kind="title", lines=(effective_title,), stanza_index=None))

    for stanza_idx, stanza_lines in enumerate(stanzas):
        for chunk in _split_stanza_into_chunks(stanza_lines, lines_mode):
            slides.append(SlideSpec(kind="lyric", lines=chunk, stanza_index=stanza_idx))

    return slides


def extract_song_display_title(title: str, raw_text: str, fallback: str = "") -> str:
    """Return a clear readable title from explicit title, # heading, or first cleaned lyric line."""
    cleaned_title = str(title or "").strip()
    if cleaned_title:
        return cleaned_title
    parsed = parse_song_lyrics(raw_text or "", song_title="", smart_chord_only=True)
    for line in parsed:
        if line.kind == "title" and line.plain_text.strip():
            return line.plain_text.strip()
    for line in parsed:
        if line.kind == "lyric" and line.plain_text.strip():
            text = line.plain_text.strip()
            return text if len(text) <= 44 else text[:41] + "..."
    return fallback


def format_slides_to_script(slides: list[SlideSpec]) -> str:
    """Serialize lyric slides to editable text: 1 newline = line break, 2 newlines = next slide."""
    blocks = ["\n".join(spec.lines) for spec in slides if spec.kind == "lyric" and spec.lines]
    return "\n\n".join(blocks)


def parse_script_to_slides(
    script_text: str,
    *,
    song_title: str = "",
    include_title_slide: bool = True,
    hide_structure_labels: bool = False,
) -> list[SlideSpec]:
    """Parse editable slide script using the strict rule:

    - Single newline ('\\n'): line break inside the same PowerPoint slide.
    - Double newline ('\\n\\n', blank line): start a new PowerPoint slide.

    Also strips musical chord brackets (e.g. [Am], [G7/B]) if pasted directly,
    and optionally hides structure labels ([Verse]/[Chorus]) without mutating user text.
    """
    slides: list[SlideSpec] = []
    effective_title = str(song_title or "").strip()
    if include_title_slide and effective_title:
        slides.append(SlideSpec(kind="title", lines=(effective_title,), stanza_index=None))

    normalized = str(script_text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not normalized:
        return slides

    raw_blocks = re.split(r"\n[ \t]*\n+", normalized)
    for block_idx, block in enumerate(raw_blocks):
        lines: list[str] = []
        for raw_ln in block.split("\n"):
            stripped = raw_ln.strip()
            if not stripped:
                continue
            parsed_lines = parse_song_lyrics(
                stripped,
                song_title="",
                smart_chord_only=True,
                strip_structure_brackets=False,
            )
            for pl in parsed_lines:
                if pl.kind == "empty":
                    continue
                if pl.kind == "structure":
                    if not hide_structure_labels and pl.plain_text.strip():
                        lines.append(pl.plain_text.strip())
                    continue
                has_inline_prefix = (
                    len(pl.segments) >= 2 and pl.segments[0].bold and pl.segments[0].italic
                )
                if has_inline_prefix and hide_structure_labels:
                    lyric_only = "".join(seg.text for seg in pl.segments[1:]).strip()
                    if lyric_only:
                        lines.append(lyric_only)
                else:
                    text = pl.plain_text.strip()
                    if text:
                        lines.append(text)
        if lines:
            slides.append(SlideSpec(kind="lyric", lines=tuple(lines), stanza_index=block_idx))

    return slides


def _hex_to_bgr_int(hex_color: str) -> int | None:
    """Convert '#RRGGBB' to Windows OLE/COM BGR integer expected by PowerPoint Font.Color.RGB."""
    cleaned = str(hex_color or "").strip().lstrip("#")
    if len(cleaned) != 6:
        return None
    try:
        r = int(cleaned[0:2], 16)
        g = int(cleaned[2:4], 16)
        b = int(cleaned[4:6], 16)
    except ValueError:
        return None
    return (b << 16) | (g << 8) | r


def _shape_has_text_frame(shp) -> bool:
    try:
        return bool(shp.HasTextFrame)
    except Exception:
        return False


def _shape_text(shp) -> str:
    try:
        return str(shp.TextFrame.TextRange.Text or "").strip()
    except Exception:
        return ""


def _shape_area(shp) -> float:
    try:
        return max(0.0, float(shp.Width)) * max(0.0, float(shp.Height))
    except Exception:
        return 0.0


def _shape_font_size(shp) -> float:
    try:
        tr = shp.TextFrame.TextRange
        if tr.Length > 0:
            sz = float(tr.Runs(1).Font.Size)
            if 4.0 <= sz <= 300.0:
                return sz
        sz = float(tr.Font.Size)
        if 4.0 <= sz <= 300.0:
            return sz
    except Exception:
        pass
    return 0.0


def _is_title_placeholder(shp) -> bool:
    try:
        if shp.Type == 14:  # msoPlaceholder
            return shp.PlaceholderFormat.Type in (1, 3)
    except Exception:
        pass
    return False


def _is_body_placeholder(shp) -> bool:
    try:
        if shp.Type == 14:  # msoPlaceholder
            return shp.PlaceholderFormat.Type in (2, 7)
    except Exception:
        pass
    return False


def _is_footer_or_number_placeholder(shp) -> bool:
    """Ignore slide number (13), footer (15), date (16), header (14) placeholders."""
    try:
        if shp.Type == 14:  # msoPlaceholder
            return shp.PlaceholderFormat.Type in (13, 14, 15, 16)
    except Exception:
        pass
    return False


def _find_primary_text_shape_index(slide, *, prefer_title: bool) -> int | None:
    """Return 1-based shape index of the main title/lyric text shape on a template slide."""
    candidates: list[tuple[tuple[int, int, float, float], int]] = []
    for idx in range(1, slide.Shapes.Count + 1):
        shp = slide.Shapes(idx)
        if not _shape_has_text_frame(shp) or _is_footer_or_number_placeholder(shp):
            continue
        text = _shape_text(shp)
        has_text = 1 if text else 0
        area = _shape_area(shp)
        font_sz = _shape_font_size(shp)
        if prefer_title:
            role_rank = 2 if _is_title_placeholder(shp) else (1 if has_text else 0)
            score = (role_rank, has_text, font_sz, area)
        else:
            role_rank = 2 if _is_body_placeholder(shp) else (1 if has_text else 0)
            score = (role_rank, has_text, area, font_sz)
        candidates.append((score, idx))
    if not candidates:
        return None
    candidates.sort(key=lambda item: item[0], reverse=True)
    return candidates[0][1]


def _snapshot_text_style(shp, design) -> _TextStyleSnapshot:
    """Capture run-level font & paragraph formatting before overwriting shape text."""
    font_name = None
    font_size = None
    bold = None
    italic = None
    color_rgb = None
    shadow = None
    alignment = None
    try:
        tr = shp.TextFrame.TextRange
        font_obj = tr.Runs(1).Font if tr.Length > 0 else tr.Font
        raw_name = str(font_obj.Name or "").strip()
        font_name = _resolve_theme_font_name(raw_name, design) or (raw_name or None)
        try:
            sz = float(font_obj.Size)
            if 4.0 <= sz <= 300.0:
                font_size = sz
        except Exception:
            pass
        for attr_name in ("Bold", "Italic", "Shadow"):
            try:
                val = int(getattr(font_obj, attr_name))
                if val in (0, -1):
                    if attr_name == "Bold":
                        bold = val
                    elif attr_name == "Italic":
                        italic = val
                    else:
                        shadow = val
            except Exception:
                pass
        try:
            rgb_val = int(font_obj.Color.RGB)
            if rgb_val >= 0:
                color_rgb = rgb_val
        except Exception:
            pass
        try:
            align_val = int(tr.Paragraphs(1).ParagraphFormat.Alignment)
            if 1 <= align_val <= 5:
                alignment = align_val
        except Exception:
            pass
    except Exception:
        pass
    return _TextStyleSnapshot(
        font_name=font_name,
        font_size=font_size,
        bold=bold,
        italic=italic,
        color_rgb=color_rgb,
        shadow=shadow,
        alignment=alignment,
    )


def _apply_text_and_style(
    shp,
    text: str,
    options: SongSlideOptions,
    *,
    is_title: bool = False,
) -> None:
    """Replace shape text while keeping 100% of the template's original formatting intact.

    Only applies explicit user overrides when the user changed a field away from the template.
    """
    tr = shp.TextFrame.TextRange
    tr.Text = text
    font_obj = tr.Font

    if options.font_name_override:
        try:
            font_obj.Name = options.font_name_override
        except Exception:
            pass

    if options.font_size_override and not is_title:
        try:
            font_obj.Size = float(options.font_size_override)
        except Exception:
            pass

    if options.text_color_hex_override:
        override_bgr = _hex_to_bgr_int(options.text_color_hex_override)
        if override_bgr is not None:
            try:
                font_obj.Color.RGB = override_bgr
            except Exception:
                pass


def _add_centered_textbox(
    slide,
    slide_w: float,
    slide_h: float,
    text: str,
    *,
    is_title: bool,
    options: SongSlideOptions,
) -> None:
    """Add a cleanly centered textbox on blank / image-only slides."""
    margin_x = slide_w * 0.06
    margin_y = slide_h * 0.10
    box = slide.Shapes.AddTextbox(
        1,  # msoTextOrientationHorizontal
        margin_x,
        margin_y,
        slide_w - 2 * margin_x,
        slide_h - 2 * margin_y,
    )
    tf = box.TextFrame
    tf.WordWrap = -1
    try:
        tf.VerticalAnchor = 3  # msoAnchorMiddle
    except Exception:
        pass
    tr = tf.TextRange
    tr.Text = text
    tr.ParagraphFormat.Alignment = 2  # ppAlignCenter
    font_obj = tr.Font
    font_obj.Name = options.font_name_override or "Segoe UI"
    font_obj.Size = (
        float(options.font_size_override)
        if (options.font_size_override and not is_title)
        else (48.0 if is_title else 36.0)
    )
    font_obj.Bold = -1
    font_obj.Shadow = -1
    override_bgr = _hex_to_bgr_int(options.text_color_hex_override) if options.text_color_hex_override else None
    font_obj.Color.RGB = override_bgr if override_bgr is not None else _hex_to_bgr_int("#FFFFFF")


def _slide_has_non_empty_text(slide) -> bool:
    """Return True if a COM slide contains at least one non-empty content text shape."""
    for idx in range(1, slide.Shapes.Count + 1):
        shp = slide.Shapes(idx)
        if _shape_has_text_frame(shp) and not _is_footer_or_number_placeholder(shp) and _shape_text(shp):
            return True
    return False


def _clear_other_text_shapes(slide, keep_index: int) -> None:
    """Clear leftover sample text and remove empty extra placeholders on cloned template slides."""
    for idx in range(slide.Shapes.Count, 0, -1):
        if idx == keep_index:
            continue
        shp = slide.Shapes(idx)
        if _shape_has_text_frame(shp):
            try:
                is_placeholder = shp.Type == 14  # msoPlaceholder
            except Exception:
                is_placeholder = False
            if is_placeholder:
                try:
                    shp.Delete()
                    continue
                except Exception:
                    pass
            try:
                if shp.TextFrame.HasText:
                    shp.TextFrame.TextRange.Text = ""
            except Exception:
                pass


def create_song_presentation(
    slides: list[SlideSpec],
    output_path: str | Path,
    *,
    template_path: str | Path | None = None,
    options: SongSlideOptions | None = None,
    progress_callback: ProgressCallback | None = None,
) -> Path:
    """Generate a new PowerPoint file for one song using a .pptx template, image, or clean dark deck."""
    if not slides:
        raise ValueError("Bài hát chưa có nội dung để tạo slide.")

    opts = options or SongSlideOptions()
    out_path = Path(output_path).resolve()
    if out_path.suffix.lower() != ".pptx":
        out_path = out_path.with_suffix(".pptx")
    out_path.parent.mkdir(parents=True, exist_ok=True)

    tpl_path = Path(template_path).resolve() if template_path else None
    if tpl_path is not None and not tpl_path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file mẫu: {tpl_path}")

    def _emit(step: int, total: int, message: str) -> None:
        if progress_callback:
            progress_callback(step, total, message)

    total_steps = len(slides) + 2

    def _build_in_com(ppt) -> Path:
        pres = None
        work_copy: Path | None = None
        tmp_out = out_path.parent / f".__tmp_song_{uuid.uuid4().hex[:8]}.pptx"
        try:
            _emit(0, total_steps, f"Đang khởi tạo slide cho {out_path.name}...")

            if tpl_path is not None and tpl_path.suffix.lower() in PPT_TEMPLATE_EXTS:
                # Clone directly from a temporary copy of the template deck so original is untouched
                work_copy = out_path.parent / f".__tmp_tpl_{uuid.uuid4().hex[:8]}{tpl_path.suffix}"
                shutil.copy2(tpl_path, work_copy)
                pres = ppt.Presentations.Open(str(work_copy), False, False, False)
                orig_count = pres.Slides.Count
                if orig_count < 1:
                    raise ValueError("File PowerPoint mẫu không có slide nào.")

                # Skip leading blank/image-only slides: first slide with text = Title, next = Lyrics
                text_slide_indices = [
                    idx for idx in range(1, orig_count + 1) if _slide_has_non_empty_text(pres.Slides(idx))
                ]
                if text_slide_indices:
                    title_tpl_idx = text_slide_indices[0]
                    lyric_tpl_idx = text_slide_indices[1] if len(text_slide_indices) >= 2 else text_slide_indices[0]
                else:
                    title_tpl_idx = 1
                    lyric_tpl_idx = 2 if orig_count >= 2 else 1

                title_slide_tpl = pres.Slides(title_tpl_idx)
                lyric_slide_tpl = pres.Slides(lyric_tpl_idx)
                title_shape_idx = _find_primary_text_shape_index(title_slide_tpl, prefer_title=True)
                lyric_shape_idx = _find_primary_text_shape_index(lyric_slide_tpl, prefer_title=False)

                slide_w = float(pres.PageSetup.SlideWidth)
                slide_h = float(pres.PageSetup.SlideHeight)

                for i, spec in enumerate(slides, start=1):
                    is_title = spec.kind == "title"
                    src_idx = title_tpl_idx if is_title else lyric_tpl_idx
                    dup_range = pres.Slides(src_idx).Duplicate()
                    dup_slide = dup_range.Item(1)
                    dup_slide.MoveTo(pres.Slides.Count)

                    text_body = "\n".join(spec.lines)
                    target_shape_idx = title_shape_idx if is_title else lyric_shape_idx

                    if target_shape_idx is not None and target_shape_idx <= dup_slide.Shapes.Count:
                        _apply_text_and_style(
                            dup_slide.Shapes(target_shape_idx),
                            text_body,
                            opts,
                            is_title=is_title,
                        )
                        _clear_other_text_shapes(dup_slide, target_shape_idx)
                    else:
                        _add_centered_textbox(
                            dup_slide, slide_w, slide_h, text_body, is_title=is_title, options=opts
                        )

                    _emit(i, total_steps, f"Đang tạo slide {i}/{len(slides)} ({out_path.name})...")

                # Remove the original template slides from the front of the deck
                for _ in range(orig_count):
                    pres.Slides(1).Delete()
            else:
                # Image template or clean dark 16:9 default presentation
                pres = ppt.Presentations.Add(WithWindow=False)
                pres.PageSetup.SlideWidth = 960
                pres.PageSetup.SlideHeight = 540
                slide_w = float(pres.PageSetup.SlideWidth)
                slide_h = float(pres.PageSetup.SlideHeight)
                default_bg_bgr = _hex_to_bgr_int("#0F172A")

                for i, spec in enumerate(slides, start=1):
                    slide = pres.Slides.Add(pres.Slides.Count + 1, 12)  # ppLayoutBlank
                    if tpl_path is None and default_bg_bgr is not None:
                        slide.FollowMasterBackground = 0
                        slide.Background.Fill.Solid()
                        slide.Background.Fill.ForeColor.RGB = default_bg_bgr
                    _add_centered_textbox(
                        slide,
                        slide_w,
                        slide_h,
                        "\n".join(spec.lines),
                        is_title=(spec.kind == "title"),
                        options=opts,
                    )
                    _emit(i, total_steps, f"Đang tạo slide {i}/{len(slides)} ({out_path.name})...")

                if tpl_path is not None and tpl_path.suffix.lower() in IMAGE_TEMPLATE_EXTS:
                    _apply_background_image(pres, tpl_path)

            _emit(len(slides) + 1, total_steps, f"Đang lưu {out_path.name}...")
            pres.SaveAs(str(tmp_out))
            pres.Close()
            pres = None

            os.replace(tmp_out, out_path)
            _emit(total_steps, total_steps, f"Đã tạo xong {out_path.name}")
            return out_path
        finally:
            if pres is not None:
                try:
                    pres.Close()
                except Exception:
                    pass
            for leftover in (tmp_out, work_copy):
                if leftover is not None and leftover.exists():
                    try:
                        leftover.unlink()
                    except OSError:
                        pass

    return run_in_ppt_worker(_build_in_com)


@dataclass(frozen=True)
class SlideTextBoxLayout:
    """Exact text-box bounds and paragraph layout (in PowerPoint points) for 1:1 preview wrapping."""

    left_pt: float = 57.6
    top_pt: float = 75.6
    width_pt: float = 844.8
    height_pt: float = 388.8
    inset_left_pt: float = 7.2
    inset_right_pt: float = 7.2
    inset_top_pt: float = 3.6
    inset_bottom_pt: float = 3.6
    align: str = "ctr"  # "ctr" | "l" | "r"
    anchor: str = "ctr"  # "ctr" | "t" | "b"
    line_spacing: float = 1.0
    font_scale: float = 1.0
    norm_autofit: bool = False


@dataclass(frozen=True)
class TemplatePreviewStyle:
    """Lightweight typography & layout geometry read from a .pptx template for 1:1 live preview."""

    title_font: str = "Segoe UI"
    title_size: float = 48.0
    title_color_hex: str = "#FFFFFF"
    title_bold: bool = True
    title_shadow: bool = True
    lyric_font: str = "Segoe UI"
    lyric_size: float = 36.0
    lyric_color_hex: str = "#FFFFFF"
    lyric_bold: bool = True
    lyric_shadow: bool = True
    slide_width_pt: float = 960.0
    slide_height_pt: float = 540.0
    theme_major_font: str = "Calibri"
    theme_minor_font: str = "Calibri"
    title_layout: SlideTextBoxLayout = field(default_factory=SlideTextBoxLayout)
    lyric_layout: SlideTextBoxLayout = field(default_factory=SlideTextBoxLayout)


_OPENXML_NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
_EMU_PER_PT = 12700.0


def _read_slide_dimensions_pt(zf: zipfile.ZipFile) -> tuple[float, float]:
    """Read slide width & height in points from ppt/presentation.xml (<p:sldSz>)."""
    try:
        root = ET.fromstring(zf.read("ppt/presentation.xml"))
        sz = root.find(".//p:sldSz", _OPENXML_NS)
        if sz is not None:
            cx = int(sz.attrib.get("cx", "0"))
            cy = int(sz.attrib.get("cy", "0"))
            if cx > 0 and cy > 0:
                return cx / _EMU_PER_PT, cy / _EMU_PER_PT
    except Exception:
        pass
    return 960.0, 540.0


def _read_slide_layout_root(zf: zipfile.ZipFile, slide_entry: str) -> ET.Element | None:
    """Resolve the slideLayout XML referenced by a slide's .rels file."""
    if not slide_entry:
        return None
    slide_dir = posixpath.dirname(slide_entry)
    slide_name = posixpath.basename(slide_entry)
    rels_entry = f"{slide_dir}/_rels/{slide_name}.rels"
    if rels_entry not in zf.namelist():
        return None
    try:
        rels_root = ET.fromstring(zf.read(rels_entry))
        for rel in rels_root.findall("rel:Relationship", _OPENXML_NS):
            rtype = rel.attrib.get("Type", "")
            if rtype.endswith("/slideLayout"):
                target = rel.attrib.get("Target", "")
                if target:
                    resolved = posixpath.normpath(posixpath.join(slide_dir, target))
                    if resolved in zf.namelist():
                        return ET.fromstring(zf.read(resolved))
    except Exception:
        pass
    return None


def _read_slide_master_root(zf: zipfile.ZipFile) -> ET.Element | None:
    master_entries = sorted(
        n for n in zf.namelist() if n.startswith("ppt/slideMasters/slideMaster") and n.endswith(".xml")
    )
    if not master_entries:
        return None
    try:
        return ET.fromstring(zf.read(master_entries[0]))
    except Exception:
        return None


def _find_matching_placeholder_sp(
    container_root: ET.Element | None, ph_type: str, ph_idx: str
) -> ET.Element | None:
    """Find a matching placeholder <p:sp> in a slideLayout or slideMaster XML."""
    if container_root is None:
        return None
    by_type: ET.Element | None = None
    for sp in container_root.findall(".//p:sp", _OPENXML_NS):
        ph = sp.find(".//p:nvSpPr/p:nvPr/p:ph", _OPENXML_NS)
        if ph is None:
            continue
        cur_type = ph.attrib.get("type", "")
        cur_idx = ph.attrib.get("idx", "")
        if ph_idx and cur_idx == ph_idx:
            return sp
        if ph_type and cur_type == ph_type and by_type is None:
            by_type = sp
        elif not ph_type and not ph_idx and cur_type in ("body", "") and by_type is None:
            by_type = sp
    return by_type


def _extract_xfrm_pt(sp: ET.Element | None) -> tuple[float, float, float, float] | None:
    if sp is None:
        return None
    xfrm = sp.find("p:spPr/a:xfrm", _OPENXML_NS)
    if xfrm is None:
        return None
    off = xfrm.find("a:off", _OPENXML_NS)
    ext = xfrm.find("a:ext", _OPENXML_NS)
    if off is None or ext is None:
        return None
    try:
        x = int(off.attrib["x"]) / _EMU_PER_PT
        y = int(off.attrib["y"]) / _EMU_PER_PT
        cx = int(ext.attrib["cx"]) / _EMU_PER_PT
        cy = int(ext.attrib["cy"]) / _EMU_PER_PT
        if cx > 10.0 and cy > 10.0:
            return x, y, cx, cy
    except Exception:
        pass
    return None


def _extract_shape_layout(
    chosen_sp: ET.Element | None,
    layout_root: ET.Element | None,
    master_root: ET.Element | None,
    slide_w_pt: float,
    slide_h_pt: float,
) -> SlideTextBoxLayout:
    """Extract exact text-box position, size, insets, alignment & autofit from slide/layout/master."""
    default_box = SlideTextBoxLayout(
        left_pt=slide_w_pt * 0.06,
        top_pt=slide_h_pt * 0.14,
        width_pt=slide_w_pt * 0.88,
        height_pt=slide_h_pt * 0.72,
    )
    if chosen_sp is None:
        return default_box

    ph = chosen_sp.find(".//p:nvSpPr/p:nvPr/p:ph", _OPENXML_NS)
    ph_type = ph.attrib.get("type", "") if ph is not None else ""
    ph_idx = ph.attrib.get("idx", "") if ph is not None else ""
    layout_sp = (
        _find_matching_placeholder_sp(layout_root, ph_type, ph_idx)
        if ph is not None
        else None
    )
    master_sp = (
        _find_matching_placeholder_sp(master_root, ph_type, ph_idx)
        if ph is not None
        else None
    )
    sp_chain = [sp for sp in (chosen_sp, layout_sp, master_sp) if sp is not None]

    # 1) Bounding box (left, top, width, height) in points
    xfrm_vals = None
    for sp in sp_chain:
        xfrm_vals = _extract_xfrm_pt(sp)
        if xfrm_vals is not None:
            break
    if xfrm_vals is not None:
        left_pt, top_pt, width_pt, height_pt = xfrm_vals
    else:
        left_pt = default_box.left_pt
        top_pt = default_box.top_pt
        width_pt = default_box.width_pt
        height_pt = default_box.height_pt

    # 2) Inner text insets, vertical anchor, and normAutofit from <a:bodyPr>
    inset_l = 7.2
    inset_r = 7.2
    inset_t = 3.6
    inset_b = 3.6
    got_l = got_r = got_t = got_b = False
    anchor: str | None = None
    font_scale: float | None = None
    norm_autofit: bool | None = None

    for sp in sp_chain:
        bpr = sp.find("p:txBody/a:bodyPr", _OPENXML_NS)
        if bpr is None:
            continue
        if not got_l and "lIns" in bpr.attrib:
            try:
                inset_l = max(0.0, int(bpr.attrib["lIns"]) / _EMU_PER_PT)
                got_l = True
            except Exception:
                pass
        if not got_r and "rIns" in bpr.attrib:
            try:
                inset_r = max(0.0, int(bpr.attrib["rIns"]) / _EMU_PER_PT)
                got_r = True
            except Exception:
                pass
        if not got_t and "tIns" in bpr.attrib:
            try:
                inset_t = max(0.0, int(bpr.attrib["tIns"]) / _EMU_PER_PT)
                got_t = True
            except Exception:
                pass
        if not got_b and "bIns" in bpr.attrib:
            try:
                inset_b = max(0.0, int(bpr.attrib["bIns"]) / _EMU_PER_PT)
                got_b = True
            except Exception:
                pass
        if anchor is None and bpr.attrib.get("anchor") in ("t", "ctr", "b"):
            anchor = bpr.attrib["anchor"]
        if norm_autofit is None:
            naf = bpr.find("a:normAutofit", _OPENXML_NS)
            if naf is not None:
                norm_autofit = True
                fs_raw = naf.attrib.get("fontScale")
                if fs_raw and fs_raw.isdigit():
                    fs_val = int(fs_raw) / 100000.0
                    if 0.2 <= fs_val <= 1.5:
                        font_scale = fs_val
            elif bpr.find("a:noAutofit", _OPENXML_NS) is not None or bpr.find("a:spAutoFit", _OPENXML_NS) is not None:
                norm_autofit = False

    # 3) Paragraph alignment & line spacing from first non-empty paragraph (fallback lstStyle / layout)
    align: str | None = None
    line_spacing: float | None = None
    ppr_chain: list[ET.Element | None] = []
    for p_el in chosen_sp.findall(".//p:txBody/a:p", _OPENXML_NS):
        if any((t.text or "").strip() for t in p_el.findall(".//a:t", _OPENXML_NS)):
            ppr_chain.append(p_el.find("a:pPr", _OPENXML_NS))
            break
    for sp in sp_chain:
        ppr_chain.append(sp.find("p:txBody/a:lstStyle/a:lvl1pPr", _OPENXML_NS))
    for ppr in ppr_chain:
        if ppr is None:
            continue
        if align is None and ppr.attrib.get("algn") in ("l", "ctr", "r"):
            align = ppr.attrib["algn"]
        if line_spacing is None:
            spc = ppr.find("a:lnSpc/a:spcPct", _OPENXML_NS)
            if spc is not None and spc.attrib.get("val", "").isdigit():
                val = int(spc.attrib["val"]) / 100000.0
                if 0.6 <= val <= 3.0:
                    line_spacing = val

    return SlideTextBoxLayout(
        left_pt=left_pt,
        top_pt=top_pt,
        width_pt=width_pt,
        height_pt=height_pt,
        inset_left_pt=inset_l,
        inset_right_pt=inset_r,
        inset_top_pt=inset_t,
        inset_bottom_pt=inset_b,
        align=align or "ctr",
        anchor=anchor or "ctr",
        line_spacing=line_spacing or 1.0,
        font_scale=font_scale or 1.0,
        norm_autofit=bool(norm_autofit),
    )


def _read_theme_palette_and_fonts(
    zf: zipfile.ZipFile,
) -> tuple[dict[str, str], dict[str, str], str, str]:
    """Read theme clrScheme, master clrMap, majorFont, and minorFont from a .pptx ZIP."""
    clr_scheme: dict[str, str] = {
        "dk1": "#000000",
        "lt1": "#FFFFFF",
        "dk2": "#1F2937",
        "lt2": "#E5E7EB",
    }
    clr_map: dict[str, str] = {
        "bg1": "lt1",
        "tx1": "dk1",
        "bg2": "lt2",
        "tx2": "dk2",
    }
    major_font = "Calibri"
    minor_font = "Calibri"

    names = zf.namelist()
    theme_entries = sorted(n for n in names if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
    if theme_entries:
        try:
            root = ET.fromstring(zf.read(theme_entries[0]))
            scheme_el = root.find(".//a:clrScheme", _OPENXML_NS)
            if scheme_el is not None:
                for child in scheme_el:
                    slot = child.tag.split("}")[-1]
                    srgb = child.find("a:srgbClr", _OPENXML_NS)
                    sys_clr = child.find("a:sysClr", _OPENXML_NS)
                    if srgb is not None and len(srgb.attrib.get("val", "")) == 6:
                        clr_scheme[slot] = f"#{srgb.attrib['val'].upper()}"
                    elif sys_clr is not None and len(sys_clr.attrib.get("lastClr", "")) == 6:
                        clr_scheme[slot] = f"#{sys_clr.attrib['lastClr'].upper()}"
            maj = root.find(".//a:fontScheme/a:majorFont/a:latin", _OPENXML_NS)
            if maj is not None and maj.attrib.get("typeface"):
                major_font = maj.attrib["typeface"].strip()
            minf = root.find(".//a:fontScheme/a:minorFont/a:latin", _OPENXML_NS)
            if minf is not None and minf.attrib.get("typeface"):
                minor_font = minf.attrib["typeface"].strip()
        except Exception:
            pass

    master_entries = sorted(
        n for n in names if n.startswith("ppt/slideMasters/slideMaster") and n.endswith(".xml")
    )
    if master_entries:
        try:
            mroot = ET.fromstring(zf.read(master_entries[0]))
            cmap_el = mroot.find(".//p:clrMap", _OPENXML_NS)
            if cmap_el is not None:
                for key in ("bg1", "tx1", "bg2", "tx2"):
                    if cmap_el.attrib.get(key):
                        clr_map[key] = cmap_el.attrib[key]
        except Exception:
            pass

    return clr_scheme, clr_map, major_font, minor_font


def _resolve_color_from_rpr(
    rpr_elem: ET.Element | None, clr_scheme: dict[str, str], clr_map: dict[str, str]
) -> str | None:
    if rpr_elem is None:
        return None
    solid = rpr_elem.find("a:solidFill", _OPENXML_NS)
    if solid is None:
        return None
    srgb = solid.find("a:srgbClr", _OPENXML_NS)
    if srgb is not None and len(srgb.attrib.get("val", "")) == 6:
        return f"#{srgb.attrib['val'].upper()}"
    scheme = solid.find("a:schemeClr", _OPENXML_NS)
    if scheme is not None:
        raw_slot = str(scheme.attrib.get("val") or "").strip()
        mapped = clr_map.get(raw_slot, raw_slot)
        if mapped in clr_scheme:
            return clr_scheme[mapped]
    sys_clr = solid.find("a:sysClr", _OPENXML_NS)
    if sys_clr is not None and len(sys_clr.attrib.get("lastClr", "")) == 6:
        return f"#{sys_clr.attrib['lastClr'].upper()}"
    return None


def _resolve_font_from_rpr(
    rpr_elem: ET.Element | None, major_font: str, minor_font: str
) -> str | None:
    if rpr_elem is None:
        return None
    latin = rpr_elem.find("a:latin", _OPENXML_NS)
    if latin is None:
        return None
    tf = str(latin.attrib.get("typeface") or "").strip()
    if not tf:
        return None
    if tf.startswith("+mj"):
        return major_font
    if tf.startswith("+mn"):
        return minor_font
    return tf


def _parse_rpr_props(
    rpr_elem: ET.Element | None,
    clr_scheme: dict[str, str],
    clr_map: dict[str, str],
    major_font: str,
    minor_font: str,
) -> tuple[str | None, float | None, str | None, bool | None, bool | None]:
    if rpr_elem is None:
        return None, None, None, None, None
    font_name = _resolve_font_from_rpr(rpr_elem, major_font, minor_font)
    font_size = None
    sz_raw = rpr_elem.attrib.get("sz")
    if sz_raw and sz_raw.isdigit():
        val = int(sz_raw) / 100.0
        if 8.0 <= val <= 160.0:
            font_size = val
    color_hex = _resolve_color_from_rpr(rpr_elem, clr_scheme, clr_map)
    bold = None
    b_raw = rpr_elem.attrib.get("b")
    if b_raw in ("0", "1"):
        bold = b_raw == "1"
    shadow = None
    if rpr_elem.find("a:effectLst/a:outerShdw", _OPENXML_NS) is not None:
        shadow = True
    return font_name, font_size, color_hex, bold, shadow


def _read_master_txstyle_defaults(
    zf: zipfile.ZipFile,
    clr_scheme: dict[str, str],
    clr_map: dict[str, str],
    major_font: str,
    minor_font: str,
    *,
    is_title: bool,
) -> tuple[str | None, float | None, str | None, bool | None, bool | None]:
    master_entries = sorted(
        n for n in zf.namelist() if n.startswith("ppt/slideMasters/slideMaster") and n.endswith(".xml")
    )
    if not master_entries:
        return None, None, None, None, None
    try:
        mroot = ET.fromstring(zf.read(master_entries[0]))
        tag = "p:titleStyle" if is_title else "p:bodyStyle"
        def_rpr = mroot.find(f".//p:txStyles/{tag}/a:lvl1pPr/a:defRPr", _OPENXML_NS)
        return _parse_rpr_props(def_rpr, clr_scheme, clr_map, major_font, minor_font)
    except Exception:
        return None, None, None, None, None


def _extract_slide_xml_style(
    xml_bytes: bytes,
    *,
    clr_scheme: dict[str, str],
    clr_map: dict[str, str],
    major_font: str,
    minor_font: str,
    master_defaults: tuple[str | None, float | None, str | None, bool | None, bool | None],
    layout_root: ET.Element | None,
    master_root: ET.Element | None,
    slide_w_pt: float,
    slide_h_pt: float,
    is_title: bool,
    default_size: float,
) -> tuple[str, float, str, bool, bool, SlideTextBoxLayout]:
    """Read primary shape typography & exact text-box layout from slide XML."""
    m_font, m_size, m_color, m_bold, m_shadow = master_defaults
    theme_tx1 = clr_scheme.get(clr_map.get("tx1", "dk1"), "#000000")
    fallback_font = m_font or (major_font if is_title else minor_font) or "Calibri"
    fallback_size = m_size if m_size is not None else default_size
    fallback_color = m_color or theme_tx1
    fallback_bold = m_bold if m_bold is not None else False
    fallback_shadow = bool(m_shadow)
    fallback_layout = SlideTextBoxLayout(
        left_pt=slide_w_pt * 0.06,
        top_pt=slide_h_pt * 0.14,
        width_pt=slide_w_pt * 0.88,
        height_pt=slide_h_pt * 0.72,
    )

    try:
        root = ET.fromstring(xml_bytes)
        candidates: list[tuple[tuple[int, int], ET.Element]] = []
        for sp in root.findall(".//p:sp", _OPENXML_NS):
            ph = sp.find(".//p:nvSpPr/p:nvPr/p:ph", _OPENXML_NS)
            ph_type = ph.attrib.get("type", "") if ph is not None else ""
            if ph_type in ("sldNum", "ftr", "dt", "hdr"):
                continue
            texts = [
                (t.text or "").strip()
                for t in sp.findall(".//a:t", _OPENXML_NS)
                if (t.text or "").strip()
            ]
            if not texts:
                continue
            if is_title:
                role_rank = 2 if ph_type in ("title", "ctrTitle") else 1
            else:
                role_rank = 2 if ph_type in ("body", "") else 1
            candidates.append(((role_rank, sum(len(t) for t in texts)), sp))

        if not candidates:
            return (
                fallback_font,
                fallback_size,
                fallback_color,
                fallback_bold,
                fallback_shadow,
                fallback_layout,
            )

        candidates.sort(key=lambda item: item[0], reverse=True)
        chosen_sp = candidates[0][1]
        box_layout = _extract_shape_layout(
            chosen_sp, layout_root, master_root, slide_w_pt, slide_h_pt
        )

        # Collect run rPr (first non-empty run), paragraph defRPr, and shape lstStyle defRPr
        rpr_chain: list[ET.Element | None] = []
        for run in chosen_sp.findall(".//a:r", _OPENXML_NS):
            t_el = run.find("a:t", _OPENXML_NS)
            if t_el is not None and (t_el.text or "").strip():
                rpr_chain.append(run.find("a:rPr", _OPENXML_NS))
                break
        rpr_chain.append(chosen_sp.find(".//a:p/a:pPr/a:defRPr", _OPENXML_NS))
        rpr_chain.append(chosen_sp.find(".//p:txBody/a:lstStyle/a:lvl1pPr/a:defRPr", _OPENXML_NS))

        font_name: str | None = None
        font_size: float | None = None
        color_hex: str | None = None
        is_bold: bool | None = None
        has_shadow: bool | None = None

        for rpr in rpr_chain:
            f, s, c, b, sh = _parse_rpr_props(rpr, clr_scheme, clr_map, major_font, minor_font)
            if font_name is None and f is not None:
                font_name = f
            if font_size is None and s is not None:
                font_size = s
            if color_hex is None and c is not None:
                color_hex = c
            if is_bold is None and b is not None:
                is_bold = b
            if has_shadow is None and sh is not None:
                has_shadow = sh

        return (
            font_name or fallback_font,
            font_size if font_size is not None else fallback_size,
            color_hex or fallback_color,
            is_bold if is_bold is not None else fallback_bold,
            has_shadow if has_shadow is not None else fallback_shadow,
            box_layout,
        )
    except Exception:
        return (
            fallback_font,
            fallback_size,
            fallback_color,
            fallback_bold,
            fallback_shadow,
            fallback_layout,
        )


def _slide_xml_has_text(xml_bytes: bytes) -> bool:
    try:
        root = ET.fromstring(xml_bytes)
        for sp in root.findall(".//p:sp", _OPENXML_NS):
            ph = sp.find(".//p:nvSpPr/p:nvPr/p:ph", _OPENXML_NS)
            ph_type = ph.attrib.get("type", "") if ph is not None else ""
            if ph_type in ("sldNum", "ftr", "dt", "hdr"):
                continue
            for t in sp.findall(".//a:t", _OPENXML_NS):
                if (t.text or "").strip():
                    return True
    except Exception:
        pass
    return False


_SLIDE_XML_NUM_RE = re.compile(r"^ppt/slides/slide(\d+)\.xml$")


def read_pptx_template_preview_styles(template_path: str | Path | None) -> TemplatePreviewStyle:
    """Read first text-bearing slide (title) and next text-bearing slide (lyric) from .pptx XML."""
    if not template_path:
        return TemplatePreviewStyle()
    path = Path(template_path)
    if not path.is_file() or path.suffix.lower() != ".pptx":
        return TemplatePreviewStyle()
    try:
        with zipfile.ZipFile(path, "r") as zf:
            names = zf.namelist()
            slide_w_pt, slide_h_pt = _read_slide_dimensions_pt(zf)
            clr_scheme, clr_map, major_font, minor_font = _read_theme_palette_and_fonts(zf)
            master_root = _read_slide_master_root(zf)
            title_master = _read_master_txstyle_defaults(
                zf, clr_scheme, clr_map, major_font, minor_font, is_title=True
            )
            body_master = _read_master_txstyle_defaults(
                zf, clr_scheme, clr_map, major_font, minor_font, is_title=False
            )

            slide_entries: list[tuple[int, str]] = []
            for n in names:
                m = _SLIDE_XML_NUM_RE.match(n)
                if m:
                    slide_entries.append((int(m.group(1)), n))
            slide_entries.sort(key=lambda pair: pair[0])

            # Skip blank / image-only slides: title starts at first slide with text, next is lyrics
            text_slides: list[tuple[str, bytes]] = []
            for _, entry_name in slide_entries:
                raw_bytes = zf.read(entry_name)
                if _slide_xml_has_text(raw_bytes):
                    text_slides.append((entry_name, raw_bytes))
                    if len(text_slides) >= 2:
                        break

            if text_slides:
                s1_entry, s1_bytes = text_slides[0]
                s2_entry, s2_bytes = text_slides[1] if len(text_slides) >= 2 else text_slides[0]
            elif slide_entries:
                s1_entry = slide_entries[0][1]
                s1_bytes = zf.read(s1_entry)
                if len(slide_entries) >= 2:
                    s2_entry = slide_entries[1][1]
                    s2_bytes = zf.read(s2_entry)
                else:
                    s2_entry, s2_bytes = s1_entry, s1_bytes
            else:
                s1_entry, s1_bytes = "", b""
                s2_entry, s2_bytes = "", b""

            s1_layout_root = _read_slide_layout_root(zf, s1_entry)
            s2_layout_root = (
                s1_layout_root
                if s2_entry == s1_entry
                else _read_slide_layout_root(zf, s2_entry)
            )
    except Exception:
        return TemplatePreviewStyle()

    t_font, t_size, t_color, t_bold, t_shadow, t_layout = _extract_slide_xml_style(
        s1_bytes,
        clr_scheme=clr_scheme,
        clr_map=clr_map,
        major_font=major_font,
        minor_font=minor_font,
        master_defaults=title_master,
        layout_root=s1_layout_root,
        master_root=master_root,
        slide_w_pt=slide_w_pt,
        slide_h_pt=slide_h_pt,
        is_title=True,
        default_size=48.0,
    )
    l_font, l_size, l_color, l_bold, l_shadow, l_layout = _extract_slide_xml_style(
        s2_bytes,
        clr_scheme=clr_scheme,
        clr_map=clr_map,
        major_font=major_font,
        minor_font=minor_font,
        master_defaults=body_master,
        layout_root=s2_layout_root,
        master_root=master_root,
        slide_w_pt=slide_w_pt,
        slide_h_pt=slide_h_pt,
        is_title=False,
        default_size=36.0,
    )
    return TemplatePreviewStyle(
        title_font=t_font,
        title_size=t_size,
        title_color_hex=t_color,
        title_bold=t_bold,
        title_shadow=t_shadow,
        lyric_font=l_font,
        lyric_size=l_size,
        lyric_color_hex=l_color,
        lyric_bold=l_bold,
        lyric_shadow=l_shadow,
        slide_width_pt=slide_w_pt,
        slide_height_pt=slide_h_pt,
        theme_major_font=major_font or "Calibri",
        theme_minor_font=minor_font or "Calibri",
        title_layout=t_layout,
        lyric_layout=l_layout,
    )


_WINDOWS_FONT_FILES: dict[str, tuple[str, str]] = {
    "segoe ui": ("segoeuib.ttf", "segoeui.ttf"),
    "arial": ("arialbd.ttf", "arial.ttf"),
    "times new roman": ("timesbd.ttf", "times.ttf"),
    "calibri": ("calibrib.ttf", "calibri.ttf"),
    "tahoma": ("tahomabd.ttf", "tahoma.ttf"),
    "georgia": ("georgiab.ttf", "georgia.ttf"),
    "cambria": ("cambriab.ttf", "cambria.ttc"),
    "verdana": ("verdanab.ttf", "verdana.ttf"),
}


@functools.lru_cache(maxsize=1)
def _load_windows_font_registry() -> dict[str, tuple[str | None, str | None]]:
    """Scan Windows Registry Fonts once to map any installed font family -> (bold_path, regular_path)."""
    mapping: dict[str, list[str | None]] = {}
    if winreg is None:
        return {}
    fonts_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    roots = [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
    ]
    for hive, subkey in roots:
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
                    clean_name = re.sub(r"\s*\((TrueType|OpenType)\)\s*$", "", str(name), flags=re.IGNORECASE).strip()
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


def _resolve_font_file_candidates(font_name: str, bold: bool) -> list[Path]:
    fonts_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    key = str(font_name or "").strip().lower()
    paths: list[Path] = []
    if key in _WINDOWS_FONT_FILES:
        b_file, r_file = _WINDOWS_FONT_FILES[key]
        for fname in ([b_file, r_file] if bold else [r_file, b_file]):
            p = fonts_dir / fname
            if p.is_file():
                paths.append(p)
    if not paths and key:
        reg = _load_windows_font_registry()
        entry = reg.get(key)
        if entry is not None:
            b_path, r_path = entry
            for raw in ([b_path, r_path] if bold else [r_path, b_path]):
                if raw:
                    p = Path(raw)
                    if p.is_file():
                        paths.append(p)
    return paths


@functools.lru_cache(maxsize=96)
def _load_pil_font(
    font_name: str, px_size: int, bold: bool, fallback_font: str = "Calibri"
) -> ImageFont.ImageFont:
    # Match PowerPoint on Windows: installed font -> theme fallback (usually Calibri) -> Calibri -> Arial -> Segoe UI
    candidates = _resolve_font_file_candidates(font_name, bold)
    if not candidates and fallback_font:
        candidates = _resolve_font_file_candidates(fallback_font, bold)
    if not candidates:
        for fb in ("Calibri", "Arial", "Segoe UI", "Tahoma"):
            candidates.extend(_resolve_font_file_candidates(fb, bold))
    for fpath in candidates:
        try:
            return ImageFont.truetype(str(fpath), size=max(8, px_size))
        except Exception:
            continue
    return ImageFont.load_default()


def _wrap_line_to_width(
    draw: ImageDraw.ImageDraw, text: str, font: ImageFont.ImageFont, max_width: float
) -> list[str]:
    words = text.split(" ")
    if not words:
        return [""]
    wrapped: list[str] = []
    current = words[0]
    for word in words[1:]:
        candidate = f"{current} {word}"
        if draw.textlength(candidate, font=font) <= max_width:
            current = candidate
        else:
            wrapped.append(current)
            current = word
    wrapped.append(current)
    return wrapped


def render_slide_preview_image(
    slide: SlideSpec,
    *,
    width: int = 720,
    height: int = 405,
    background_image: Image.Image | None = None,
    template_style: TemplatePreviewStyle | None = None,
    options: SongSlideOptions | None = None,
) -> Image.Image:
    """Render a 1:1 PowerPoint-calibrated slide preview matching template geometry & line wrapping."""
    tpl = template_style or TemplatePreviewStyle()
    opts = options or SongSlideOptions()
    is_title = slide.kind == "title"
    layout = tpl.title_layout if is_title else tpl.lyric_layout

    if background_image is not None:
        canvas = background_image.convert("RGBA").resize(
            (width, height), Image.Resampling.LANCZOS
        )
    else:
        canvas = Image.new("RGBA", (width, height), (15, 23, 42, 255))

    draw = ImageDraw.Draw(canvas)

    font_name = opts.font_name_override or (tpl.title_font if is_title else tpl.lyric_font)
    fallback_font = tpl.theme_major_font if is_title else tpl.theme_minor_font
    user_overrode_size = bool(opts.font_size_override and not is_title)
    pt_size = (
        float(opts.font_size_override)
        if user_overrode_size
        else (tpl.title_size if is_title else tpl.lyric_size)
    )
    bold = tpl.title_bold if is_title else tpl.lyric_bold
    color_hex = opts.text_color_hex_override or (
        tpl.title_color_hex if is_title else tpl.lyric_color_hex
    )

    scale_x = width / max(1.0, tpl.slide_width_pt)
    scale_y = height / max(1.0, tpl.slide_height_pt)

    box_left = (layout.left_pt + layout.inset_left_pt) * scale_x
    box_right = (layout.left_pt + layout.width_pt - layout.inset_right_pt) * scale_x
    box_top = (layout.top_pt + layout.inset_top_pt) * scale_y
    box_bottom = (layout.top_pt + layout.height_pt - layout.inset_bottom_pt) * scale_y
    max_text_w = max(40.0, box_right - box_left)
    box_h = max(20.0, box_bottom - box_top)

    effective_pt = pt_size * (1.0 if user_overrode_size else layout.font_scale)
    px_size = max(8, round(effective_pt * scale_y))
    font = _load_pil_font(font_name, px_size, bold, fallback_font=fallback_font)

    display_lines: list[str] = []
    for raw_line in slide.lines:
        display_lines.extend(_wrap_line_to_width(draw, raw_line, font, max_text_w))

    # Only shrink-to-fit if the template shape itself has PowerPoint normAutofit enabled
    if layout.norm_autofit:
        while len(display_lines) > 0 and px_size > 10:
            line_h = max(10, round(px_size * 1.22 * layout.line_spacing))
            if line_h * len(display_lines) <= box_h:
                break
            px_size = max(10, px_size - 2)
            font = _load_pil_font(font_name, px_size, bold, fallback_font=fallback_font)
            display_lines = []
            for raw_line in slide.lines:
                display_lines.extend(_wrap_line_to_width(draw, raw_line, font, max_text_w))

    line_h = max(10, round(px_size * 1.22 * layout.line_spacing))
    total_h = line_h * len(display_lines)
    if layout.anchor == "t":
        start_y = round(box_top)
    elif layout.anchor == "b":
        start_y = round(box_bottom - total_h)
    else:
        start_y = round(box_top + (box_h - total_h) / 2.0)
    # Keep multi-line lyrics inside the visible slide canvas if template sample box was 1-line tall
    start_y = max(4, min(start_y, max(4, height - total_h - 4)))

    # Only draw subtle dark drop-shadow when template has shadow enabled (or bright text on image)
    use_shadow = tpl.title_shadow if is_title else tpl.lyric_shadow
    hex_clean = color_hex.lstrip("#")
    try:
        lum = (
            0.299 * int(hex_clean[0:2], 16)
            + 0.587 * int(hex_clean[2:4], 16)
            + 0.114 * int(hex_clean[4:6], 16)
        )
    except Exception:
        lum = 255.0
    draw_shadow = use_shadow and lum >= 140
    shadow_offset = max(1, round(px_size * 0.06))

    for i, line_txt in enumerate(display_lines):
        text_w = draw.textlength(line_txt, font=font)
        if layout.align == "l":
            x = round(box_left)
        elif layout.align == "r":
            x = round(box_right - text_w)
        else:
            x = round(box_left + (max_text_w - text_w) / 2.0)
        y = start_y + i * line_h
        if draw_shadow:
            draw.text((x + shadow_offset, y + shadow_offset), line_txt, font=font, fill=(0, 0, 0, 170))
        draw.text((x, y), line_txt, font=font, fill=color_hex)

    return canvas.convert("RGB")


def _extract_slide_text_lines(slide_xml: bytes) -> list[str]:
    """Extract readable text lines from a single slide XML, skipping footer/page-number placeholders."""
    ns_p = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    ns_a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    skip_ph_types = {"sldNum", "ftr", "dt", "hdr"}

    try:
        root = ET.fromstring(slide_xml)
    except ET.ParseError:
        return []

    lines: list[str] = []
    for sp in root.iter(f"{ns_p}sp"):
        ph = sp.find(f".//{ns_p}ph")
        if ph is not None and ph.attrib.get("type") in skip_ph_types:
            continue
        tx_body = sp.find(f"{ns_p}txBody")
        if tx_body is None:
            continue
        for para in tx_body.findall(f"{ns_a}p"):
            buf: list[str] = []
            for child in para:
                tag = child.tag
                if tag == f"{ns_a}r":
                    t_el = child.find(f"{ns_a}t")
                    if t_el is not None and t_el.text:
                        buf.append(t_el.text)
                elif tag == f"{ns_a}br":
                    part = "".join(buf).strip()
                    if part:
                        lines.append(part)
                    buf = []
                elif tag == f"{ns_a}fld":
                    if child.attrib.get("type") == "slidenum":
                        continue
                    t_el = child.find(f"{ns_a}t")
                    if t_el is not None and t_el.text:
                        buf.append(t_el.text)
            tail = "".join(buf).strip()
            if tail:
                lines.append(tail)
    return lines


def import_slides_from_pptx(
    pptx_path: str | Path,
    *,
    fallback_title: str = "",
) -> tuple[str, str]:
    """Read a .pptx song file into (song_title, slide_script) preserving exact slide breaks."""
    path = Path(pptx_path)
    ns_p = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    ns_r = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

    slide_paths: list[str] = []
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        if "ppt/presentation.xml" in names and "ppt/_rels/presentation.xml.rels" in names:
            try:
                rels_root = ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
                rid_to_target: dict[str, str] = {}
                for rel in rels_root:
                    rid = rel.attrib.get("Id")
                    target = rel.attrib.get("Target")
                    if rid and target:
                        resolved = posixpath.normpath(posixpath.join("ppt", target.lstrip("/")))
                        if resolved.startswith("ppt/ppt/"):
                            resolved = resolved[4:]
                        rid_to_target[rid] = resolved
                pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
                for sld_id in pres_root.findall(f".//{ns_p}sldIdLst/{ns_p}sldId"):
                    rid = sld_id.attrib.get(f"{ns_r}id")
                    target = rid_to_target.get(rid or "")
                    if target and target in names:
                        slide_paths.append(target)
            except ET.ParseError:
                slide_paths = []

        if not slide_paths:
            def _slide_num(name: str) -> int:
                m = re.search(r"slide(\d+)\.xml$", name)
                return int(m.group(1)) if m else 0

            slide_paths = sorted(
                (n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")),
                key=_slide_num,
            )

        blocks: list[list[str]] = []
        for s_path in slide_paths:
            lines = _extract_slide_text_lines(zf.read(s_path))
            if lines:
                blocks.append(lines)

    clean_fallback = (fallback_title or "").strip() or path.stem
    if not blocks:
        return (clean_fallback, "")

    if len(blocks) >= 2 and len(blocks[0]) <= 2 and all(len(ln) <= 80 for ln in blocks[0]):
        title = " ".join(blocks[0]).strip() or clean_fallback
        lyric_blocks = blocks[1:]
    else:
        title = clean_fallback
        lyric_blocks = blocks

    script = "\n\n".join("\n".join(b) for b in lyric_blocks)
    return (title, script)
