"""Fast Slide Master thumbnail extraction (ZIP/XML + Pillow) and cached batch destination previews."""

from __future__ import annotations

import hashlib
import io
import json
import posixpath
import re
import shutil
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable

from PIL import Image, ImageDraw

from core.ppt_worker import run_in_ppt_worker

_NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_ZIP_EXTS = {".pptx", ".pptm", ".potx", ".potm"}


@dataclass(frozen=True)
class SlideMasterInfo:
    """Metadata and cached thumbnail path for a single Slide Master design."""

    source_path: Path
    design_index: int
    design_name: str
    thumbnail_path: Path

    @property
    def display_label(self) -> str:
        name = self.design_name.strip() or f"Master {self.design_index}"
        return f"{name}\n{self.source_path.name}"


@dataclass(frozen=True)
class FirstSlidePreview:
    """Cached thumbnail of the first rendered slide in a source presentation."""

    source_path: Path
    thumbnail_path: Path | None
    error: str = ""
    background_path: Path | None = None


def _calc_export_dimensions(pres, target_width: int) -> tuple[int, int]:
    """Compute proportional (width, height) in pixels matching presentation aspect ratio."""
    try:
        sw = float(pres.PageSetup.SlideWidth)
        sh = float(pres.PageSetup.SlideHeight)
        if sw > 0 and sh > 0:
            return (target_width, max(80, round(target_width * (sh / sw))))
    except Exception:
        pass
    return (target_width, round(target_width * 9 / 16))


def _cache_key(path: Path, design_index: int) -> str:
    stat = path.stat()
    raw = f"{path.resolve()}|{stat.st_mtime_ns}|{stat.st_size}|{design_index}".encode("utf-8")
    return hashlib.sha1(raw).hexdigest()[:16]


def _resolve_zip_target(base_part: str, target: str) -> str:
    """Resolve an OOXML relationship target relative to base_part inside a .pptx zip."""
    if target.startswith("/"):
        return target.lstrip("/")
    base_dir = posixpath.dirname(base_part)
    joined = posixpath.normpath(posixpath.join(base_dir, target))
    return joined.replace("\\", "/")


def _read_rels(zf: zipfile.ZipFile, part_path: str) -> dict[str, tuple[str, str]]:
    """Return {rId: (rel_type, resolved_target)} for an OOXML part."""
    part_dir = posixpath.dirname(part_path)
    part_file = posixpath.basename(part_path)
    rels_path = posixpath.join(part_dir, "_rels", f"{part_file}.rels").replace("\\", "/")
    if rels_path not in zf.namelist():
        return {}
    root = ET.fromstring(zf.read(rels_path))
    mapping: dict[str, tuple[str, str]] = {}
    for rel in root:
        if rel.tag.endswith("Relationship"):
            rid = rel.attrib.get("Id", "")
            rtype = rel.attrib.get("Type", "")
            target = rel.attrib.get("Target", "")
            if rid and target:
                mapping[rid] = (rtype, _resolve_zip_target(part_path, target))
    return mapping


def _parse_hex_rgb(val: str) -> tuple[int, int, int] | None:
    cleaned = val.strip().lstrip("#")
    if len(cleaned) == 6:
        try:
            return (int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))
        except ValueError:
            return None
    return None


def _parse_theme_colors(zf: zipfile.ZipFile, theme_path: str) -> tuple[str, dict[str, tuple[int, int, int]]]:
    """Extract theme name and color scheme map from ppt/theme/theme*.xml."""
    if theme_path not in zf.namelist():
        return ("", {})
    root = ET.fromstring(zf.read(theme_path))
    theme_name = root.attrib.get("name", "").strip()
    colors: dict[str, tuple[int, int, int]] = {}
    clr_scheme = root.find(".//a:clrScheme", _NS)
    if clr_scheme is not None:
        for child in clr_scheme:
            tag_name = child.tag.split("}")[-1]
            srgb = child.find("a:srgbClr", _NS)
            if srgb is not None and "val" in srgb.attrib:
                rgb = _parse_hex_rgb(srgb.attrib["val"])
                if rgb:
                    colors[tag_name] = rgb
                continue
            sys_clr = child.find("a:sysClr", _NS)
            if sys_clr is not None and "lastClr" in sys_clr.attrib:
                rgb = _parse_hex_rgb(sys_clr.attrib["lastClr"])
                if rgb:
                    colors[tag_name] = rgb
    return (theme_name, colors)


def _resolve_color_elem(
    elem: ET.Element | None,
    scheme_colors: dict[str, tuple[int, int, int]],
    clr_map: dict[str, str],
) -> tuple[int, int, int] | None:
    if elem is None:
        return None
    srgb = elem.find("a:srgbClr", _NS)
    if srgb is not None and "val" in srgb.attrib:
        return _parse_hex_rgb(srgb.attrib["val"])
    sch = elem.find("a:schemeClr", _NS)
    if sch is not None and "val" in sch.attrib:
        key = sch.attrib["val"]
        mapped = clr_map.get(key, key)
        if mapped in scheme_colors:
            return scheme_colors[mapped]
    return None


def _render_gradient(size: tuple[int, int], c1: tuple[int, int, int], c2: tuple[int, int, int]) -> Image.Image:
    w, h = size
    img = Image.new("RGB", (w, h), c1)
    draw = ImageDraw.Draw(img)
    for y in range(h):
        t = y / max(1, h - 1)
        r = round(c1[0] + (c2[0] - c1[0]) * t)
        g = round(c1[1] + (c2[1] - c1[1]) * t)
        b = round(c1[2] + (c2[2] - c1[2]) * t)
        draw.line([(0, y), (w, y)], fill=(r, g, b))
    return img


def _render_master_thumbnail_fast(
    zf: zipfile.ZipFile,
    master_path: str,
    thumb_path: Path,
    size: tuple[int, int],
) -> str:
    """Render a Slide Master's background directly from OOXML + Pillow and return its name."""
    root = ET.fromstring(zf.read(master_path))
    rels = _read_rels(zf, master_path)

    # Resolve theme
    theme_name = ""
    scheme_colors: dict[str, tuple[int, int, int]] = {}
    for _rid, (rtype, target) in rels.items():
        if rtype.endswith("/theme") and target in zf.namelist():
            theme_name, scheme_colors = _parse_theme_colors(zf, target)
            break

    # Color map on slideMaster (e.g. bg1="lt1")
    clr_map: dict[str, str] = {}
    clr_map_el = root.find("p:clrMap", _NS)
    if clr_map_el is not None:
        clr_map = dict(clr_map_el.attrib)

    c_sld = root.find("p:cSld", _NS)
    master_name = (c_sld.attrib.get("name", "") if c_sld is not None else "").strip()
    display_name = master_name or theme_name or Path(master_path).stem

    img: Image.Image | None = None
    bg = c_sld.find("p:bg", _NS) if c_sld is not None else None
    if bg is not None:
        bg_pr = bg.find("p:bgPr", _NS)
        if bg_pr is not None:
            # 1. Picture background (blipFill)
            blip = bg_pr.find(".//a:blip", _NS)
            if blip is not None:
                embed_id = blip.attrib.get(f"{{{_NS['r']}}}embed", "")
                if embed_id in rels:
                    media_path = rels[embed_id][1]
                    if media_path in zf.namelist():
                        with Image.open(io.BytesIO(zf.read(media_path))) as raw_img:
                            img = raw_img.convert("RGB").resize(size, Image.Resampling.LANCZOS)

            # 2. Gradient background (gradFill)
            if img is None:
                grad = bg_pr.find("a:gradFill", _NS)
                if grad is not None:
                    stops = grad.findall(".//a:gs", _NS)
                    resolved = [
                        c for c in (_resolve_color_elem(gs, scheme_colors, clr_map) for gs in stops) if c
                    ]
                    if len(resolved) >= 2:
                        img = _render_gradient(size, resolved[0], resolved[-1])
                    elif len(resolved) == 1:
                        img = Image.new("RGB", size, resolved[0])

            # 3. Solid background (solidFill)
            if img is None:
                solid = bg_pr.find("a:solidFill", _NS)
                rgb = _resolve_color_elem(bg_pr, scheme_colors, clr_map) if solid is not None else None
                if rgb is not None:
                    img = Image.new("RGB", size, rgb)

        # 4. Background reference (bgRef)
        if img is None:
            bg_ref = bg.find("p:bgRef", _NS)
            rgb = _resolve_color_elem(bg_ref, scheme_colors, clr_map)
            if rgb is not None:
                img = Image.new("RGB", size, rgb)

    # 5. Fallback: check if Master has a decorative/background picture inside spTree
    if img is None and c_sld is not None:
        pic_blip = c_sld.find(".//p:spTree/p:pic//a:blip", _NS)
        if pic_blip is not None:
            embed_id = pic_blip.attrib.get(f"{{{_NS['r']}}}embed", "")
            if embed_id in rels and rels[embed_id][1] in zf.namelist():
                with Image.open(io.BytesIO(zf.read(rels[embed_id][1]))) as raw_img:
                    img = raw_img.convert("RGB").resize(size, Image.Resampling.LANCZOS)

    # 6. Fallback: theme bg1 / lt1 or clean white with theme accent bar
    if img is None:
        bg_rgb = scheme_colors.get(clr_map.get("bg1", "lt1"), (255, 255, 255))
        img = Image.new("RGB", size, bg_rgb)
        accent = scheme_colors.get("accent1")
        if accent:
            draw = ImageDraw.Draw(img)
            draw.rectangle([(0, 0), (size[0], max(6, size[1] // 14))], fill=accent)

    img.save(thumb_path, format="PNG")
    return display_name


def _extract_masters_fast_zip(
    src_path: Path,
    cache_root: Path,
    thumb_width: int,
    *,
    force_refresh: bool = False,
) -> list[SlideMasterInfo]:
    """Extract Slide Master thumbnails from a .pptx/.potx zip without launching PowerPoint."""
    with zipfile.ZipFile(src_path, "r") as zf:
        names = set(zf.namelist())
        if "ppt/presentation.xml" not in names:
            raise ValueError("Missing ppt/presentation.xml")

        pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
        pres_rels = _read_rels(zf, "ppt/presentation.xml")

        # Determine aspect ratio from slide size
        size = (thumb_width, round(thumb_width * 9 / 16))
        sld_sz = pres_root.find("p:sldSz", _NS)
        if sld_sz is not None:
            try:
                cx = float(sld_sz.attrib["cx"])
                cy = float(sld_sz.attrib["cy"])
                if cx > 0 and cy > 0:
                    size = (thumb_width, max(80, round(thumb_width * (cy / cx))))
            except Exception:
                pass

        master_paths: list[str] = []
        id_lst = pres_root.find("p:sldMasterIdLst", _NS)
        if id_lst is not None:
            for item in id_lst.findall("p:sldMasterId", _NS):
                rid = item.attrib.get(f"{{{_NS['r']}}}id", "")
                if rid in pres_rels and pres_rels[rid][1] in names:
                    master_paths.append(pres_rels[rid][1])

        if not master_paths:
            master_paths = sorted(n for n in names if re.match(r"^ppt/slideMasters/slideMaster\d+\.xml$", n))

        infos: list[SlideMasterInfo] = []
        for idx, m_path in enumerate(master_paths, start=1):
            thumb_path = cache_root / f"master_{_cache_key(src_path, idx)}.png"
            if force_refresh and thumb_path.exists():
                thumb_path.unlink(missing_ok=True)

            if thumb_path.exists():
                # Read only metadata name fast
                m_root = ET.fromstring(zf.read(m_path))
                c_sld = m_root.find("p:cSld", _NS)
                d_name = (c_sld.attrib.get("name", "") if c_sld is not None else "").strip()
                if not d_name:
                    m_rels = _read_rels(zf, m_path)
                    for _rid, (rtype, target) in m_rels.items():
                        if rtype.endswith("/theme") and target in names:
                            d_name, _ = _parse_theme_colors(zf, target)
                            break
                d_name = d_name or f"Master {idx}"
            else:
                d_name = _render_master_thumbnail_fast(zf, m_path, thumb_path, size)
            infos.append(
                SlideMasterInfo(
                    source_path=src_path,
                    design_index=idx,
                    design_name=d_name,
                    thumbnail_path=thumb_path,
                )
            )
        return infos


def _extract_masters_via_com(
    com_files: list[Path],
    cache_root: Path,
    thumb_width: int,
    *,
    force_refresh: bool = False,
) -> list[SlideMasterInfo]:
    """Fallback Slide Master extraction using the shared Warm PowerPoint Worker."""
    if not com_files:
        return []

    def _job(ppt_app) -> list[SlideMasterInfo]:
        results: list[SlideMasterInfo] = []
        for src_path in com_files:
            temp_copy = cache_root / f".__scan_{_cache_key(src_path, 0)}{src_path.suffix}"
            shutil.copy2(src_path, temp_copy)
            pres = None
            try:
                pres = ppt_app.Presentations.Open(
                    str(temp_copy), ReadOnly=False, Untitled=False, WithWindow=False
                )
                w, h = _calc_export_dimensions(pres, thumb_width)
                design_count = pres.Designs.Count

                for d_idx in range(1, design_count + 1):
                    design = pres.Designs(d_idx)
                    d_name = str(design.Name or f"Master {d_idx}")
                    thumb_path = cache_root / f"master_{_cache_key(src_path, d_idx)}.png"
                    if force_refresh and thumb_path.exists():
                        thumb_path.unlink(missing_ok=True)

                    if not thumb_path.exists():
                        master = design.SlideMaster
                        layouts = master.CustomLayouts
                        chosen_layout = layouts(1)
                        for l_idx in range(1, layouts.Count + 1):
                            cand = layouts(l_idx)
                            if "blank" in str(cand.Name).lower() or "trống" in str(cand.Name).lower():
                                chosen_layout = cand
                                break

                        temp_slide = pres.Slides.AddSlide(pres.Slides.Count + 1, chosen_layout)
                        try:
                            temp_slide.FollowMasterBackground = -1
                            for s_idx in range(1, temp_slide.Shapes.Count + 1):
                                shp = temp_slide.Shapes(s_idx)
                                if shp.Type == 14:
                                    shp.Visible = 0
                            temp_slide.Export(str(thumb_path), "PNG", w, h)
                        finally:
                            try:
                                temp_slide.Delete()
                            except Exception:
                                pass

                    results.append(
                        SlideMasterInfo(
                            source_path=src_path,
                            design_index=d_idx,
                            design_name=d_name,
                            thumbnail_path=thumb_path,
                        )
                    )

                pres.Saved = -1
                pres.Close()
                pres = None
            finally:
                if pres is not None:
                    try:
                        pres.Saved = -1
                        pres.Close()
                    except Exception:
                        pass
                temp_copy.unlink(missing_ok=True)
        return results

    return run_in_ppt_worker(_job)


def extract_slide_masters(
    file_paths: Iterable[str | Path],
    cache_dir: str | Path,
    *,
    thumb_width: int = 320,
    force_refresh: bool = False,
) -> list[SlideMasterInfo]:
    """Scan presentations and export PNG thumbnails for every Slide Master.

    Uses fast ZIP/XML + Pillow rendering for .pptx/.potx and the shared PowerPoint
    worker only for legacy .ppt files or invalid OOXML packages.
    """
    cache_root = Path(cache_dir)
    cache_root.mkdir(parents=True, exist_ok=True)

    unique_files: list[Path] = []
    seen_paths: set[Path] = set()
    allowed = _ZIP_EXTS | {".ppt"}
    for raw in file_paths:
        p = Path(raw).resolve()
        if p in seen_paths or not p.exists() or not p.is_file():
            continue
        if p.suffix.lower() not in allowed:
            continue
        seen_paths.add(p)
        unique_files.append(p)

    if not unique_files:
        return []

    results: list[SlideMasterInfo] = []
    com_fallback: list[Path] = []

    for src_path in unique_files:
        if src_path.suffix.lower() in _ZIP_EXTS:
            try:
                results.extend(
                    _extract_masters_fast_zip(
                        src_path, cache_root, thumb_width, force_refresh=force_refresh
                    )
                )
                continue
            except Exception:
                pass
        com_fallback.append(src_path)

    if com_fallback:
        results.extend(
            _extract_masters_via_com(
                com_fallback, cache_root, thumb_width, force_refresh=force_refresh
            )
        )

    return results


def _first_slide_cache_path(source_path: Path, cache_root: Path, width: int) -> Path:
    stat = source_path.stat()
    cache_data = f"slide1-v2|{source_path.resolve()}|{stat.st_mtime_ns}|{stat.st_size}|{width}"
    cache_key = hashlib.sha1(cache_data.encode("utf-8")).hexdigest()[:20]
    return cache_root / f"first_slide_{cache_key}.png"


def _first_slide_background_cache_path(source_path: Path, cache_root: Path) -> Path:
    preview_path = _first_slide_cache_path(source_path, cache_root, 1920)
    return preview_path.with_name(f"{preview_path.stem}_background.png")


def _clear_shape_text(shape) -> None:
    """Recursively clear text inside regular shapes, grouped shapes, and tables."""
    try:
        if getattr(shape, "Type", None) == 6:  # msoGroup
            group_items = shape.GroupItems
            for index in range(1, group_items.Count + 1):
                _clear_shape_text(group_items(index))
            return
    except Exception:
        pass

    try:
        if getattr(shape, "HasTable", False):
            table = shape.Table
            for row_idx in range(1, table.Rows.Count + 1):
                for col_idx in range(1, table.Columns.Count + 1):
                    try:
                        cell_shape = table.Cell(row_idx, col_idx).Shape
                        if cell_shape.HasTextFrame and cell_shape.TextFrame.HasText:
                            cell_shape.TextFrame.TextRange.Text = ""
                    except Exception:
                        continue
            return
    except Exception:
        pass

    try:
        if getattr(shape, "HasTextFrame", False) and shape.TextFrame.HasText:
            shape.TextFrame.TextRange.Text = ""
    except Exception:
        pass


def _clear_slide_text_shapes(slide) -> None:
    """Remove text content from slide 1 while retaining its background and artwork."""
    for index in range(1, slide.Shapes.Count + 1):
        try:
            _clear_shape_text(slide.Shapes(index))
        except Exception:
            continue


def render_first_slide_previews(
    file_paths: Iterable[str | Path],
    cache_dir: str | Path,
    *,
    width: int = 320,
    progress_callback: Callable[[int, int, str], None] | None = None,
) -> list[FirstSlidePreview]:
    """Render slide 1 from each file with PowerPoint and cache images by file version."""
    cache_root = Path(cache_dir)
    cache_root.mkdir(parents=True, exist_ok=True)

    sources = [Path(raw).resolve() for raw in file_paths]
    unique_sources = list(dict.fromkeys(path for path in sources if path.is_file()))
    outputs: dict[Path, FirstSlidePreview] = {}
    uncached: list[tuple[Path, Path]] = []

    for source in unique_sources:
        try:
            cache_path = _first_slide_cache_path(source, cache_root, width)
        except OSError as exc:
            outputs[source] = FirstSlidePreview(source, None, str(exc))
            continue
        background_path = _first_slide_background_cache_path(source, cache_root)
        if (cache_path.is_file() and _is_valid_png(cache_path)
                and background_path.is_file() and _is_valid_png(background_path)):
            outputs[source] = FirstSlidePreview(source, cache_path, background_path=background_path)
        else:
            cache_path.unlink(missing_ok=True)
            background_path.unlink(missing_ok=True)
            uncached.append((source, cache_path))

    total = len(unique_sources)
    done = len(outputs)
    if progress_callback:
        progress_callback(done, total, f"Đang chuẩn bị preview slide đầu ({done}/{total})...")

    if uncached:
        def _job(ppt_app) -> dict[Path, FirstSlidePreview]:
            rendered: dict[Path, FirstSlidePreview] = {}
            for index, (source, cache_path) in enumerate(uncached, start=1):
                pres = None
                temp_copy = cache_root / f".__first_slide_{source.stem}_{hashlib.sha1(str(source).encode()).hexdigest()[:8]}{source.suffix}"
                background_path = _first_slide_background_cache_path(source, cache_root)
                try:
                    shutil.copy2(source, temp_copy)
                    pres = ppt_app.Presentations.Open(
                        str(temp_copy), ReadOnly=False, Untitled=False, WithWindow=False
                    )
                    if pres.Slides.Count < 1:
                        raise ValueError("File PowerPoint không có slide.")
                    image_width, image_height = _calc_export_dimensions(pres, width)
                    pres.Slides(1).Export(str(cache_path), "PNG", image_width, image_height)
                    if not _is_valid_png(cache_path):
                        raise OSError("PowerPoint không tạo được ảnh preview hợp lệ.")
                    try:
                        bg_width, bg_height = _calc_export_dimensions(pres, 1920)
                        _clear_slide_text_shapes(pres.Slides(1))
                        pres.Slides(1).Export(str(background_path), "PNG", bg_width, bg_height)
                        if not _is_valid_png(background_path):
                            background_path = None
                    except Exception:
                        background_path = None
                    if background_path is None:
                        _first_slide_background_cache_path(source, cache_root).unlink(missing_ok=True)
                    rendered[source] = FirstSlidePreview(
                        source, cache_path, background_path=background_path
                    )
                except Exception as exc:
                    cache_path.unlink(missing_ok=True)
                    background_path.unlink(missing_ok=True)
                    rendered[source] = FirstSlidePreview(source, None, str(exc))
                finally:
                    if pres is not None:
                        try:
                            pres.Close()
                        except Exception:
                            pass
                    try:
                        temp_copy.unlink(missing_ok=True)
                    except OSError:
                        pass
                if progress_callback:
                    progress_callback(
                        done + index,
                        total,
                        f"Đang tạo preview slide đầu ({done + index}/{total})...",
                    )
            return rendered

        try:
            outputs.update(run_in_ppt_worker(_job))
        except Exception as exc:
            for source, cache_path in uncached:
                cache_path.unlink(missing_ok=True)
                outputs[source] = FirstSlidePreview(source, None, str(exc))

    return [
        outputs.get(source, FirstSlidePreview(source, None, "Không đọc được file PowerPoint."))
        for source in sources
    ]


def _numeric_sort_key(path: Path) -> tuple[int, str]:
    m = re.search(r"(\d+)", path.stem)
    return (int(m.group(1)) if m else 0, path.name)


def render_presentation_previews(
    pptx_path: str | Path,
    output_dir: str | Path,
    *,
    width: int = 720,
    force_refresh: bool = False,
    progress_callback: Callable[[int, int, str], None] | None = None,
) -> list[Path]:
    """Export every slide of a PowerPoint presentation to PNG images with disk caching."""
    src = Path(pptx_path).resolve()
    if not src.exists() or not src.is_file():
        raise FileNotFoundError(f"Không tìm thấy file: {src}")

    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    stat = src.stat()
    meta_file = out_dir / ".preview_meta.json"
    current_meta = {
        "cache_version": 2,
        "path": str(src),
        "mtime_ns": stat.st_mtime_ns,
        "size": stat.st_size,
        "width": width,
    }

    if not force_refresh and meta_file.exists():
        try:
            saved_meta = json.loads(meta_file.read_text(encoding="utf-8"))
            if all(saved_meta.get(key) == value for key, value in current_meta.items()):
                cached = sorted(out_dir.glob("slide_*.png"), key=_numeric_sort_key)
                expected_count = saved_meta.get("slide_count")
                valid_cache = isinstance(expected_count, int) and len(cached) == expected_count
                if valid_cache:
                    valid_cache = all(
                        path.name == f"slide_{idx:03d}.png" and _is_valid_png(path)
                        for idx, path in enumerate(cached, start=1)
                    )
                if valid_cache:
                    if progress_callback:
                        progress_callback(len(cached), len(cached), f"Đã nạp nhanh {len(cached)} trang từ cache.")
                    return cached
        except Exception:
            pass

    for old_png in out_dir.glob("slide_*.png"):
        old_png.unlink(missing_ok=True)

    raw_dir = out_dir / "_raw_export"
    if raw_dir.exists():
        shutil.rmtree(raw_dir, ignore_errors=True)
    raw_dir.mkdir(parents=True, exist_ok=True)

    def _job(ppt_app) -> list[Path]:
        pres = None
        exported: list[Path] = []
        try:
            pres = ppt_app.Presentations.Open(str(src), ReadOnly=True, Untitled=False, WithWindow=False)
            total = pres.Slides.Count
            w, h = _calc_export_dimensions(pres, width)

            if total > 0:
                if progress_callback:
                    progress_callback(0, total, f"Đang xuất nhanh preview {total} trang...")

                # Batch export all slides in one native COM call
                pres.Export(str(raw_dir), "PNG", w, h)
                raw_pngs = sorted(raw_dir.glob("*.png"), key=_numeric_sort_key)

                if len(raw_pngs) == total:
                    for idx, raw_p in enumerate(raw_pngs, start=1):
                        dest_p = out_dir / f"slide_{idx:03d}.png"
                        shutil.move(str(raw_p), str(dest_p))
                        exported.append(dest_p)
                else:
                    # Fallback per-slide export if batch count didn't match
                    for idx in range(1, total + 1):
                        if progress_callback:
                            progress_callback(idx - 1, total, f"Đang tạo preview trang {idx}/{total}...")
                        dest_p = out_dir / f"slide_{idx:03d}.png"
                        pres.Slides(idx).Export(str(dest_p), "PNG", w, h)
                        exported.append(dest_p)

                if progress_callback:
                    progress_callback(total, total, f"Đã tạo preview {total} trang.")

            pres.Close()
            pres = None
        finally:
            if pres is not None:
                try:
                    pres.Close()
                except Exception:
                    pass
            shutil.rmtree(raw_dir, ignore_errors=True)
        return exported

    exported = run_in_ppt_worker(_job)
    meta_file.write_text(
        json.dumps({**current_meta, "slide_count": len(exported)}), encoding="utf-8"
    )
    return exported


def _is_valid_png(path: Path) -> bool:
    """Return whether a cached preview exists and is a readable PNG image."""
    try:
        with Image.open(path) as image:
            image.verify()
        return True
    except (OSError, ValueError):
        return False
