"""Merge multiple PowerPoint files into one presentation preserving 100% source theme & background."""

from __future__ import annotations

import gc
import shutil
from pathlib import Path
from typing import Callable, Iterable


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


def merge_presentations(
    source_paths: Iterable[str | Path],
    output_path: str | Path,
    *,
    progress_callback: Callable[[int, int, str], None] | None = None,
) -> Path:
    """Merge PowerPoint presentations in order while keeping 100% source theme & background.

    Uses Microsoft PowerPoint COM Automation (pywin32):
    - Starts from the first presentation so its master/theme/slides stay intact.
    - For each subsequent file, clones its Slide Master Designs into the destination,
      inserts its slides synchronously via InsertFromFile, and binds each inserted slide
      to its cloned source Design, CustomLayout, and custom background if any.
    """
    files = _validate_source_files(source_paths)
    out = _ensure_pptx_output_path(output_path)

    same_as_source = any(out.resolve() == f for f in files)
    working_out = out.with_name(f".__tmp_merge_{out.stem}.pptx") if same_as_source else out

    import pythoncom
    import win32com.client

    total = len(files)
    if progress_callback:
        progress_callback(0, total, f"Đang chuẩn bị ghép {total} file...")

    if files[0].suffix.lower() == ".pptx":
        shutil.copy2(files[0], working_out)
        if progress_callback:
            progress_callback(1, total, f"Đã nạp file 1/{total}: {files[0].name}")
        remaining_files = files[1:]
        need_save_first = False
    else:
        remaining_files = files[1:]
        need_save_first = True

    pythoncom.CoInitialize()
    ppt_app = None
    dest_pres = None
    src_pres = None
    try:
        ppt_app = win32com.client.DispatchEx("PowerPoint.Application")
        try:
            ppt_app.DisplayAlerts = 1  # ppAlertsNone
        except Exception:
            pass

        if need_save_first:
            first_pres = ppt_app.Presentations.Open(
                str(files[0]), ReadOnly=True, Untitled=False, WithWindow=False
            )
            first_pres.SaveAs(str(working_out))
            first_pres.Close()
            del first_pres
            if progress_callback:
                progress_callback(1, total, f"Đã nạp file 1/{total}: {files[0].name}")

        if remaining_files:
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

            dest_pres.Save()
            dest_pres.Close()
            dest_pres = None

    finally:
        if src_pres is not None:
            try:
                src_pres.Close()
            except Exception:
                pass
            src_pres = None
        if dest_pres is not None:
            try:
                dest_pres.Close()
            except Exception:
                pass
            dest_pres = None
        if ppt_app is not None:
            try:
                ppt_app.Quit()
            except Exception:
                pass
            ppt_app = None
        gc.collect()
        pythoncom.CoUninitialize()

    if same_as_source:
        shutil.move(str(working_out), str(out))

    return out
