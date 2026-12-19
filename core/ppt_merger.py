"""Merge multiple PowerPoint files into one presentation preserving 100% source theme & background,
with optional unified Slide Master override."""

from __future__ import annotations

import gc
import os
import shutil
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable

from core.ppt_worker import run_in_ppt_worker


@dataclass(frozen=True)
class MasterOverrideSpec:
    """Optional Slide Master selection to unify background, fonts & sizes across all merged slides."""

    source_path: Path
    design_index: int = 1
    sync_textbox_styles: bool = True


@dataclass(frozen=True)
class _MasterTextStyle:
    font_name: str | None
    font_size: float | None
    color_rgb: int | None


def _ensure_pptx_output_path(output_path: str | Path) -> Path:
    out = Path(output_path)
    if out.suffix.lower() != ".pptx":
        out = out.with_suffix(".pptx")
    out.parent.mkdir(parents=True, exist_ok=True)
    return out


def _validate_source_files(source_paths: Iterable[str | Path]) -> list[Path]:
    files = [Path(p).resolve() for p in source_paths]
    if not files:
        raise ValueError("Vui lòng chọn ít nhất 1 file PowerPoint để ghép.")

    allowed_exts = {".pptx", ".ppt", ".pptm"}
    for f in files:
        if not f.exists() or not f.is_file():
            raise FileNotFoundError(f"Không tìm thấy file: {f}")
        if f.suffix.lower() not in allowed_exts:
            raise ValueError(f"Định dạng không hỗ trợ ({f.name}). Chỉ nhận .pptx, .ppt, .pptm.")
    return files


def _clone_source_designs(src_pres, dest_pres) -> dict[str, object]:
    """Clone all Slide Master Designs from src_pres into dest_pres and return a lookup map."""
    design_map: dict[str, object] = {}
    for d_idx in range(1, src_pres.Designs.Count + 1):
        src_design = src_pres.Designs(d_idx)
        cloned = dest_pres.Designs.Clone(src_design)
        design_map[src_design.Name] = cloned
    return design_map


def _match_custom_layout(src_slide, target_design) -> object | None:
    """Find the matching CustomLayout inside target_design by layout name."""
    try:
        wanted_name = src_slide.CustomLayout.Name
        layouts = target_design.SlideMaster.CustomLayouts
        for l_idx in range(1, layouts.Count + 1):
            layout = layouts(l_idx)
            if layout.Name == wanted_name:
                return layout
    except Exception:
        return None
    return None


def _preserve_slide_design_and_background(src_slide, dst_slide, design_map: dict[str, object]) -> None:
    """Apply the cloned source Design/Layout and preserve custom per-slide background overrides."""
    try:
        src_design_name = src_slide.Design.Name
        target_design = design_map.get(src_design_name) or next(iter(design_map.values()), None)
    except Exception:
        target_design = next(iter(design_map.values()), None)

    if target_design is not None:
        dst_slide.Design = target_design
        matched_layout = _match_custom_layout(src_slide, target_design)
        if matched_layout is not None:
            try:
                dst_slide.CustomLayout = matched_layout
            except Exception:
                pass

    # Assigning Design resets FollowMasterBackground to -1; restore custom slide backgrounds if set
    try:
        if src_slide.FollowMasterBackground == 0:
            src_fill = src_slide.Background.Fill
            dst_slide.FollowMasterBackground = 0
            dst_fill = dst_slide.Background.Fill
            dst_fill.Visible = src_fill.Visible
            fill_type = src_fill.Type
            if fill_type == 1:  # msoFillSolid
                dst_fill.Solid()
                dst_fill.ForeColor.RGB = src_fill.ForeColor.RGB
                try:
                    dst_fill.Transparency = src_fill.Transparency
                except Exception:
                    pass
            elif fill_type == 3:  # msoFillGradient
                try:
                    dst_fill.TwoColorGradient(src_fill.GradientStyle, src_fill.GradientVariant)
                    dst_fill.ForeColor.RGB = src_fill.ForeColor.RGB
                    dst_fill.BackColor.RGB = src_fill.BackColor.RGB
                except Exception:
                    pass
    except Exception:
        pass


def _resolve_theme_font_name(raw_name: str | None, design) -> str | None:
    """Resolve PowerPoint theme font aliases (+mj-lt, +mn-lt) to actual font names."""
    if not raw_name:
        return None
    try:
        if raw_name.startswith("+mj"):
            resolved = str(design.SlideMaster.Theme.ThemeFontScheme.MajorFont(1).Name or "").strip()
            return resolved or None
        if raw_name.startswith("+mn"):
            resolved = str(design.SlideMaster.Theme.ThemeFontScheme.MinorFont(1).Name or "").strip()
            return resolved or None
    except Exception:
        return None
    return raw_name


def _extract_master_text_style(design, style_index: int) -> _MasterTextStyle:
    """Read font name, size, and color from SlideMaster.TextStyles(ppTitleStyle=1 / ppBodyStyle=2)."""
    font_name: str | None = None
    font_size: float | None = None
    color_rgb: int | None = None
    try:
        font_obj = design.SlideMaster.TextStyles(style_index).Levels(1).Font
        raw_name = str(font_obj.Name or "").strip()
        font_name = _resolve_theme_font_name(raw_name, design)

        size_val = float(font_obj.Size)
        if 6.0 <= size_val <= 200.0:
            font_size = size_val

        rgb_val = int(font_obj.Color.RGB)
        if rgb_val >= 0:
            color_rgb = rgb_val
    except Exception:
        pass

    # Fallback to theme font if TextStyle didn't report a concrete name
    if not font_name:
        try:
            scheme = design.SlideMaster.Theme.ThemeFontScheme
            font_name = str((scheme.MajorFont(1) if style_index == 1 else scheme.MinorFont(1)).Name or "").strip() or None
        except Exception:
            pass

    return _MasterTextStyle(font_name=font_name, font_size=font_size, color_rgb=color_rgb)


def _is_title_shape(shp) -> bool:
    """Identify whether a shape acts as a slide title placeholder."""
    try:
        if shp.Type == 14:  # msoPlaceholder
            return shp.PlaceholderFormat.Type in (1, 3)  # ppPlaceholderTitle, ppPlaceholderCenterTitle
    except Exception:
        pass
    return False


def _apply_style_to_shape(shp, style: _MasterTextStyle) -> None:
    """Apply font name, size, and color from MasterTextStyle to a text-bearing shape."""
    try:
        if not shp.HasTextFrame or not shp.TextFrame.HasText:
            return
        font = shp.TextFrame.TextRange.Font
        if style.font_name:
            font.Name = style.font_name
        if style.font_size is not None:
            font.Size = style.font_size
        if style.color_rgb is not None:
            font.Color.RGB = style.color_rgb
    except Exception:
        pass


def _apply_master_override(ppt_app, dest_pres, spec: MasterOverrideSpec) -> None:
    """Apply chosen Slide Master background, theme, layout, font & size to every slide."""
    master_src = Path(spec.source_path).resolve()
    if not master_src.exists():
        raise FileNotFoundError(f"Không tìm thấy file chứa Slide Master: {master_src}")

    src_pres = None
    src_design = None
    try:
        src_pres = ppt_app.Presentations.Open(
            str(master_src), ReadOnly=True, Untitled=False, WithWindow=False
        )
        if spec.design_index < 1 or spec.design_index > src_pres.Designs.Count:
            raise IndexError(f"Slide Master số {spec.design_index} không tồn tại trong {master_src.name}.")

        src_design = src_pres.Designs(spec.design_index)
        # Extract Title & Body styles from the original source Design before Designs.Clone(),
        # because PowerPoint COM's Designs.Clone can reset TextStyles(1) on the cloned copy.
        title_style = _extract_master_text_style(src_design, 1)  # ppTitleStyle
        body_style = _extract_master_text_style(src_design, 2)   # ppBodyStyle
        chosen_design = dest_pres.Designs.Clone(src_design)
    finally:
        src_design = None
        if src_pres is not None:
            try:
                src_pres.Close()
            except Exception:
                pass
            src_pres = None

    # Restore extracted Title/Body styles onto the cloned Master as well
    try:
        m_title = chosen_design.SlideMaster.TextStyles(1).Levels(1).Font
        if title_style.font_name:
            m_title.Name = title_style.font_name
        if title_style.font_size is not None:
            m_title.Size = title_style.font_size
        m_body = chosen_design.SlideMaster.TextStyles(2).Levels(1).Font
        if body_style.font_name:
            m_body.Name = body_style.font_name
        if body_style.font_size is not None:
            m_body.Size = body_style.font_size
    except Exception:
        pass

    for s_idx in range(1, dest_pres.Slides.Count + 1):
        slide = dest_pres.Slides(s_idx)

        # Record title-shape indexes before Design/Layout reassignment
        title_shape_indices: set[int] = set()
        if spec.sync_textbox_styles:
            for sh_i in range(1, slide.Shapes.Count + 1):
                if _is_title_shape(slide.Shapes(sh_i)):
                    title_shape_indices.add(sh_i)

        matched_layout = _match_custom_layout(slide, chosen_design)
        slide.Design = chosen_design
        if matched_layout is not None:
            try:
                slide.CustomLayout = matched_layout
            except Exception:
                pass
        slide.FollowMasterBackground = -1

        if spec.sync_textbox_styles:
            for sh_i in range(1, slide.Shapes.Count + 1):
                shp = slide.Shapes(sh_i)
                use_title = (sh_i in title_shape_indices) or _is_title_shape(shp)
                _apply_style_to_shape(shp, title_style if use_title else body_style)

    chosen_design = None


def _apply_background_image(dest_pres, image_path: str | Path) -> None:
    """Place one image behind slide content but above opaque Slide Master artwork."""
    picture = str(Path(image_path).resolve())
    slide_width = float(dest_pres.PageSetup.SlideWidth)
    slide_height = float(dest_pres.PageSetup.SlideHeight)
    for index in range(1, dest_pres.Slides.Count + 1):
        slide = dest_pres.Slides(index)
        slide.FollowMasterBackground = 0
        slide.Background.Fill.UserPicture(picture)
        # Some decks use a full-bleed slide-level picture/rectangle instead of a
        # background fill. Remove those textless canvas-sized shapes so they cannot
        # sit above and hide the selected background.
        for shape_index in range(slide.Shapes.Count, 0, -1):
            shape = slide.Shapes(shape_index)
            try:
                if shape.Type == 6:  # msoGroup may contain foreground artwork/text
                    continue
                if shape.HasTextFrame and shape.TextFrame.HasText:
                    continue
                covers_canvas = (
                    float(shape.Left) <= 1.0
                    and float(shape.Top) <= 1.0
                    and float(shape.Width) >= slide_width * 0.98
                    and float(shape.Height) >= slide_height * 0.98
                )
                if covers_canvas:
                    shape.Delete()
            except Exception:
                continue
        # A Slide Master can contain a full-slide image/shape that covers Background.Fill.
        # A slide-level picture sent to the back stays above master artwork and below
        # the slide's own text, images and shapes.
        background_shape = slide.Shapes.AddPicture(
            picture, False, True, 0, 0, slide_width, slide_height
        )
        background_shape.ZOrder(1)  # msoSendToBack


def merge_presentations(
    source_paths: Iterable[str | Path],
    output_path: str | Path,
    *,
    progress_callback: Callable[[int, int, str], None] | None = None,
    master_override: MasterOverrideSpec | None = None,
    background_image_path: str | Path | None = None,
) -> Path:
    """Merge PowerPoint presentations in order while keeping 100% source theme & background.

    If master_override is provided, applies the chosen Slide Master's background,
    theme, font, and text sizing uniformly across every slide in the merged file.
    """
    files = _validate_source_files(source_paths)
    out = _ensure_pptx_output_path(output_path)
    if background_image_path is not None:
        background_image = Path(background_image_path).resolve()
        if not background_image.is_file():
            raise FileNotFoundError(f"Không tìm thấy ảnh nền đã chọn: {background_image}")
        background_image_path = background_image

    if out.exists():
        # Verify early that destination file is not locked (e.g. open in PowerPoint)
        with out.open("r+b"):
            pass

    out.parent.mkdir(parents=True, exist_ok=True)
    working_out = out.with_name(f".__tmp_merge_{out.stem}_{uuid.uuid4().hex[:8]}.pptx")

    total = len(files)
    if progress_callback:
        progress_callback(0, total, f"Đang chuẩn bị ghép {total} file...")

    remaining_files = files[1:]
    need_save_first = files[0].suffix.lower() != ".pptx"

    def _merge_job(ppt_app) -> None:
        first_pres = None
        dest_pres = None
        src_pres = None
        try:
            if need_save_first:
                first_pres = ppt_app.Presentations.Open(
                    str(files[0]), ReadOnly=True, Untitled=False, WithWindow=False
                )
                first_pres.SaveAs(str(working_out))
                first_pres.Close()
                first_pres = None
                if progress_callback:
                    progress_callback(1, total, f"Đã nạp file 1/{total}: {files[0].name}")

            if remaining_files or master_override is not None or background_image_path is not None:
                dest_pres = ppt_app.Presentations.Open(
                    str(working_out), ReadOnly=False, Untitled=False, WithWindow=False
                )

                for offset, src_path in enumerate(remaining_files, start=2):
                    if progress_callback:
                        progress_callback(
                            offset - 1, total, f"Đang ghép file {offset}/{total}: {src_path.name}"
                        )

                    src_pres = ppt_app.Presentations.Open(
                        str(src_path), ReadOnly=True, Untitled=False, WithWindow=False
                    )
                    slide_count = src_pres.Slides.Count
                    if slide_count > 0:
                        design_map = _clone_source_designs(src_pres, dest_pres)
                        dest_before = dest_pres.Slides.Count
                        dest_pres.Slides.InsertFromFile(str(src_path), dest_before)

                        for idx in range(1, slide_count + 1):
                            _preserve_slide_design_and_background(
                                src_pres.Slides(idx),
                                dest_pres.Slides(dest_before + idx),
                                design_map,
                            )

                    src_pres.Close()
                    src_pres = None

                    if progress_callback:
                        progress_callback(offset, total, f"Đã ghép xong {offset}/{total}: {src_path.name}")

                if master_override is not None:
                    if progress_callback:
                        progress_callback(total, total, "Đang áp dụng Slide Master đã chọn...")
                    _apply_master_override(ppt_app, dest_pres, master_override)

                if background_image_path is not None:
                    if progress_callback:
                        progress_callback(total, total, "Đang áp dụng nền đã chọn cho toàn bộ slide...")
                    _apply_background_image(dest_pres, background_image_path)

                dest_pres.Save()
                dest_pres.Close()
                dest_pres = None
        finally:
            for pres in (first_pres, src_pres, dest_pres):
                if pres is not None:
                    try:
                        pres.Close()
                    except Exception:
                        pass
            gc.collect()

    com_timeout = max(120.0, 60.0 + 45.0 * len(files))

    try:
        if not need_save_first:
            shutil.copy2(files[0], working_out)
            if progress_callback:
                progress_callback(1, total, f"Đã nạp file 1/{total}: {files[0].name}")

        if need_save_first or remaining_files or master_override is not None or background_image_path is not None:
            run_in_ppt_worker(_merge_job, timeout=com_timeout)

        os.replace(str(working_out), str(out))
    except Exception:
        try:
            working_out.unlink(missing_ok=True)
        except OSError:
            pass
        raise

    return out
