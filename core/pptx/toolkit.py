# -*- coding: utf-8 -*-
"""
core.pptx.toolkit — Post-Production PowerPoint Toolkit (v5.1.0).

Provides everyday enterprise PowerPoint operations using pure `python-pptx` & `Pillow`:
1. inspect_pptx_tokens / patch_pptx_template: Discover & fill `{{KEY}}` (with filters
   like `:vn_words`, `:vnd`, `:date_vn`) and `{{IMAGE:key}}` placeholders across text frames,
   tables, grouped shapes, and speaker notes without breaking run formatting (PPTX_INV_09).
2. batch_mail_merge_pptx: Generate multiple `.pptx` decks from Excel/CSV/JSON datasets into a `.zip`.
3. compress_pptx_images: Shrink embedded `ppt/media/*` images in-place preserving `.rels` integrity.
4. merge_pptx_files / split_pptx_slides: Concatenate presentations or extract slide subsets.
5. extract_pptx_notes_and_text: Export slide content & speaker notes into Markdown (`.md`) or Word (`.docx`).
"""

from __future__ import annotations

import copy
import io
import os
import re
import shutil
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple, Union

from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn

from .writer import safe_save_pptx

_TOKEN_PATTERN = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _iter_all_shapes(shapes: Any):
    """Recursively yield all shapes including children inside GroupShape containers."""
    for shp in shapes:
        yield shp
        if hasattr(shp, "shapes"):
            yield from _iter_all_shapes(shp.shapes)


def _iter_all_shapes_with_ancestors(shapes: Any, ancestors: Tuple[Any, ...] = ()):
    """Yield `(shape, ancestor_groups)` pairs so child coordinates can map to slide space."""
    for shp in shapes:
        yield shp, ancestors
        if hasattr(shp, "shapes"):
            yield from _iter_all_shapes_with_ancestors(shp.shapes, ancestors + (shp,))


def _iter_slide_text_paragraphs(slide: Any):
    """Yield `(paragraph, shape, ancestors)` across slide shapes, tables, and notes."""
    for shp, ancestors in _iter_all_shapes_with_ancestors(slide.shapes):
        if getattr(shp, "has_text_frame", False) and shp.text_frame is not None:
            for p in shp.text_frame.paragraphs:
                yield p, shp, ancestors
        if getattr(shp, "has_table", False) and shp.table is not None:
            for row in shp.table.rows:
                for cell in row.cells:
                    for p in cell.text_frame.paragraphs:
                        yield p, shp, ancestors
    if getattr(slide, "has_notes_slide", False):
        notes_tf = getattr(slide.notes_slide, "notes_text_frame", None)
        if notes_tf is not None:
            for p in notes_tf.paragraphs:
                yield p, None, ()


def _extract_group_xfrm_emu(grp: Any) -> Optional[Tuple[float, float, float, float, float, float, float, float]]:
    """Read `(off_x, off_y, ext_cx, ext_cy, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy)` from `<p:grpSpPr>`."""
    try:
        grp_sp_pr = grp._element.find(qn("p:grpSpPr"))
        if grp_sp_pr is None:
            return None
        xfrm = grp_sp_pr.find(qn("a:xfrm"))
        if xfrm is None:
            return None
        off = xfrm.find(qn("a:off"))
        ext = xfrm.find(qn("a:ext"))
        ch_off = xfrm.find(qn("a:chOff"))
        ch_ext = xfrm.find(qn("a:chExt"))
        if off is None or ext is None:
            return None
        off_x = float(off.get("x", 0))
        off_y = float(off.get("y", 0))
        ext_cx = float(ext.get("cx", 0))
        ext_cy = float(ext.get("cy", 0))
        ch_off_x = float(ch_off.get("x", off_x)) if ch_off is not None else off_x
        ch_off_y = float(ch_off.get("y", off_y)) if ch_off is not None else off_y
        ch_ext_cx = float(ch_ext.get("cx", ext_cx)) if ch_ext is not None else ext_cx
        ch_ext_cy = float(ch_ext.get("cy", ext_cy)) if ch_ext is not None else ext_cy
        return (off_x, off_y, ext_cx, ext_cy, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy)
    except Exception:
        return None


def _resolve_shape_slide_box(
    shp: Any, ancestors: Tuple[Any, ...], slide: Any
) -> Optional[Tuple[int, int, int, int]]:
    """Resolve slide-space `(left, top, width, height)` in EMUs, inheriting placeholders & group transforms."""
    left, top, box_w, box_h = shp.left, shp.top, shp.width, shp.height
    if (left is None or top is None or box_w is None or box_h is None) and getattr(shp, "is_placeholder", False):
        try:
            ph_idx = shp.placeholder_format.idx
            for lph in slide.slide_layout.placeholders:
                if lph.placeholder_format.idx == ph_idx:
                    left = lph.left if left is None else left
                    top = lph.top if top is None else top
                    box_w = lph.width if box_w is None else box_w
                    box_h = lph.height if box_h is None else box_h
                    break
        except Exception:
            pass
    if left is None or top is None or box_w is None or box_h is None:
        return None
    fx, fy, fw, fh = float(left), float(top), float(box_w), float(box_h)
    for grp in reversed(ancestors):
        vals = _extract_group_xfrm_emu(grp)
        if vals is None:
            continue
        off_x, off_y, ext_cx, ext_cy, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy = vals
        sx = (ext_cx / ch_ext_cx) if ch_ext_cx > 0 else 1.0
        sy = (ext_cy / ch_ext_cy) if ch_ext_cy > 0 else 1.0
        fx = off_x + (fx - ch_off_x) * sx
        fy = off_y + (fy - ch_off_y) * sy
        fw = fw * sx
        fh = fh * sy
    if fw <= 0 or fh <= 0:
        return None
    return int(round(fx)), int(round(fy)), int(round(fw)), int(round(fh))


def inspect_pptx_tokens(pptx_path: str) -> Dict[str, Any]:
    """Scan a `.pptx` template for `{{KEY}}`, `{{KEY:filter}}`, and `{{IMAGE:key}}` tokens."""
    src = Path(pptx_path)
    if not src.is_file():
        raise FileNotFoundError(f"PPTX template not found: {pptx_path}")

    prs = Presentation(str(src))
    text_tokens: List[str] = []
    image_tokens: List[str] = []
    seen_text: Set[str] = set()
    seen_img: Set[str] = set()
    raw_tokens: List[str] = []

    for slide in prs.slides:
        for p, _, _ in _iter_slide_text_paragraphs(slide):
            full = "".join(r.text for r in p.runs) or p.text or ""
            for m in _TOKEN_PATTERN.finditer(full):
                raw_expr = m.group(1).strip()
                raw_tokens.append(raw_expr)
                if raw_expr.upper().startswith("IMAGE:"):
                    img_key = raw_expr.split(":", 1)[1].strip()
                    if img_key and img_key not in seen_img:
                        seen_img.add(img_key)
                        image_tokens.append(img_key)
                else:
                    base_key = raw_expr.split(":", 1)[0].strip()
                    if base_key and base_key not in seen_text:
                        seen_text.add(base_key)
                        text_tokens.append(base_key)

    return {
        "ok": True,
        "pptx_path": str(src),
        "slides_count": len(prs.slides),
        "tokens": text_tokens,
        "image_tokens": image_tokens,
        "raw_expressions": list(dict.fromkeys(raw_tokens)),
    }


def _resolve_replacement_value(raw_expr: str, lookup_exact: Dict[str, Any], lookup_lower: Dict[str, Any]) -> Tuple[bool, str]:
    from core.docx.design_system import format_token_value

    if ":" in raw_expr:
        base_key, fmt_spec = raw_expr.split(":", 1)
        base_key = base_key.strip()
        fmt_spec = fmt_spec.strip()
    else:
        base_key = raw_expr.strip()
        fmt_spec = None

    found = False
    val: Any = None
    if base_key in lookup_exact:
        val = lookup_exact[base_key]
        found = True
    elif base_key.lower() in lookup_lower:
        val = lookup_lower[base_key.lower()]
        found = True

    if not found:
        return False, ""
    return True, format_token_value(val, fmt_spec)


def patch_pptx_template(
    template_path: str,
    output_path: str,
    replacements: Dict[str, Any],
    image_replacements: Optional[Dict[str, str]] = None,
) -> Dict[str, Any]:
    """
    Fill `{{KEY}}`, `{{KEY:filter}}`, and `{{IMAGE:key}}` placeholders inside an
    existing `.pptx` template while preserving master layout and run-level formatting.
    """
    src = Path(template_path)
    if not src.is_file():
        raise FileNotFoundError(f"PPTX template not found: {template_path}")

    dst = Path(output_path)
    dst.parent.mkdir(parents=True, exist_ok=True)

    prs = Presentation(str(src))
    lookup_exact = dict(replacements or {})
    lookup_lower = {str(k).strip().lower(): v for k, v in lookup_exact.items()}
    img_map_exact = dict(image_replacements or {})
    img_map_lower = {str(k).strip().lower(): v for k, v in img_map_exact.items()}

    replaced_count = 0
    images_inserted = 0

    for slide in prs.slides:
        pending_pictures: List[Tuple[Tuple[int, int, int, int], str]] = []

        for p, shp, ancestors in _iter_slide_text_paragraphs(slide):
            full = "".join(r.text for r in p.runs) if p.runs else (p.text or "")
            if "{{" not in full:
                continue

            # Detect dedicated image placeholder
            img_match = re.fullmatch(r"\s*\{\{\s*IMAGE\s*:\s*([^{}]+?)\s*\}\}\s*", full, flags=re.IGNORECASE)
            if img_match and shp is not None:
                img_key = img_match.group(1).strip()
                img_path = img_map_exact.get(img_key) or img_map_lower.get(img_key.lower()) or lookup_exact.get(img_key) or lookup_lower.get(img_key.lower())
                if img_path and isinstance(img_path, str) and os.path.isfile(img_path):
                    resolved_box = _resolve_shape_slide_box(shp, ancestors, slide)
                    if resolved_box is not None:
                        pending_pictures.append((resolved_box, img_path))
                        if p.runs:
                            for r in p.runs:
                                r.text = ""
                        else:
                            p.text = ""
                    continue

            changed_here = False

            def _repl(match: re.Match) -> str:
                nonlocal replaced_count, changed_here
                expr = match.group(1).strip()
                if expr.upper().startswith("IMAGE:"):
                    return match.group(0)
                ok_found, formatted = _resolve_replacement_value(expr, lookup_exact, lookup_lower)
                if ok_found:
                    replaced_count += 1
                    changed_here = True
                    return formatted
                return match.group(0)

            new_text = _TOKEN_PATTERN.sub(_repl, full)
            if changed_here:
                if p.runs:
                    p.runs[0].text = new_text
                    for extra_r in p.runs[1:]:
                        extra_r.text = ""
                else:
                    p.text = new_text

        for box, img_path in pending_pictures:
            try:
                left, top, box_w, box_h = box
                with Image.open(img_path) as im:
                    iw, ih = im.size
                if iw > 0 and ih > 0 and box_w > 0 and box_h > 0:
                    ratio_box = box_w / float(box_h)
                    ratio_img = iw / float(ih)
                    if ratio_img >= ratio_box:
                        final_w = int(box_w)
                        final_h = max(1, int(box_w / ratio_img))
                        final_left = int(left)
                        final_top = int(top + (box_h - final_h) / 2)
                    else:
                        final_h = int(box_h)
                        final_w = max(1, int(box_h * ratio_img))
                        final_top = int(top)
                        final_left = int(left + (box_w - final_w) / 2)
                    slide.shapes.add_picture(img_path, final_left, final_top, width=final_w, height=final_h)
                else:
                    slide.shapes.add_picture(img_path, left, top, width=box_w)
                images_inserted += 1
            except Exception:
                continue

    saved = safe_save_pptx(prs, str(dst))
    return {
        "ok": True,
        "output_path": saved,
        "slides_count": len(prs.slides),
        "tokens_replaced": replaced_count,
        "images_inserted": images_inserted,
    }


def batch_mail_merge_pptx(
    template_path: str,
    data_source: Union[str, List[Dict[str, Any]]],
    output_zip: str,
    filename_pattern: str = "slide_{index}",
) -> Dict[str, Any]:
    """Generate a `.zip` of patched `.pptx` files from an Excel/CSV/JSON dataset."""
    from core.docx.mail_merge import read_data_source

    src = Path(template_path)
    if not src.is_file():
        raise FileNotFoundError(f"PPTX template not found: {template_path}")

    records = read_data_source(data_source) if isinstance(data_source, str) else list(data_source)
    if not records:
        raise ValueError("Nguồn dữ liệu trộn Slide đang rỗng.")

    dst_zip = Path(output_zip)
    dst_zip.parent.mkdir(parents=True, exist_ok=True)

    staging = tempfile.mkdtemp(prefix="ag_pptx_merge_")
    generated_files: List[str] = []
    seen_names: Set[str] = set()
    try:
        for idx, rec in enumerate(records, start=1):
            ctx = {"index": f"{idx:03d}", **{str(k): v for k, v in rec.items()}}
            try:
                raw_name = (filename_pattern or "slide_{index}").format(**ctx)
            except Exception:
                raw_name = f"slide_{idx:03d}"
            safe_name = re.sub(r'[\\/*?:"<>|\x00-\x1f]+', "_", str(raw_name)).strip(". ") or f"slide_{idx:03d}"
            if safe_name.lower().endswith(".pptx"):
                safe_stem = safe_name[:-5] or f"slide_{idx:03d}"
            else:
                safe_stem = safe_name
            candidate = f"{safe_stem}.pptx"
            if candidate.lower() in seen_names:
                candidate = f"{safe_stem}_{idx:03d}.pptx"
                suffix = 2
                while candidate.lower() in seen_names:
                    candidate = f"{safe_stem}_{idx:03d}_{suffix}.pptx"
                    suffix += 1
            seen_names.add(candidate.lower())
            out_f = os.path.join(staging, candidate)
            patch_pptx_template(str(src), out_f, replacements=rec)
            generated_files.append(candidate)

        with zipfile.ZipFile(str(dst_zip), "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for fname in generated_files:
                zf.write(os.path.join(staging, fname), arcname=fname)
    finally:
        shutil.rmtree(staging, ignore_errors=True)

    return {
        "ok": True,
        "output_zip": str(dst_zip),
        "generated_count": len(generated_files),
        "files": generated_files,
    }


def compress_pptx_images(
    pptx_path: str,
    output_path: Optional[str] = None,
    max_dimension: int = 1600,
    jpeg_quality: int = 80,
) -> Dict[str, Any]:
    """
    Compress oversized raster images inside `ppt/media/` while preserving exact
    archive paths and `.rels` references so PowerPoint opens without warnings.
    """
    src = Path(pptx_path)
    if not src.is_file():
        raise FileNotFoundError(f"PPTX file not found: {pptx_path}")

    dst = Path(output_path) if output_path else src.with_name(f"{src.stem}_compressed.pptx")
    dst.parent.mkdir(parents=True, exist_ok=True)

    original_bytes = src.stat().st_size
    images_compressed = 0
    images_scanned = 0

    tmp_fd, tmp_zip = tempfile.mkstemp(prefix=".ag_pptx_cmp_", suffix=".pptx", dir=str(dst.parent))
    os.close(tmp_fd)
    try:
        with zipfile.ZipFile(str(src), "r") as zin, zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                low = item.filename.lower()
                if low.startswith("ppt/media/") and low.endswith((".jpg", ".jpeg", ".png")):
                    images_scanned += 1
                    try:
                        with Image.open(io.BytesIO(raw)) as img:
                            w, h = img.size
                            resized = img
                            if max(w, h) > max_dimension and max_dimension >= 320:
                                scale = max_dimension / float(max(w, h))
                                resized = img.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.Resampling.LANCZOS)

                            out_buf = io.BytesIO()
                            if low.endswith((".jpg", ".jpeg")):
                                if resized.mode != "RGB":
                                    resized = resized.convert("RGB")
                                resized.save(out_buf, format="JPEG", quality=max(40, min(95, int(jpeg_quality))), optimize=True)
                            else:
                                resized.save(out_buf, format="PNG", optimize=True, compress_level=9)

                            new_bytes = out_buf.getvalue()
                            if len(new_bytes) < len(raw):
                                raw = new_bytes
                                images_compressed += 1
                    except Exception:
                        pass
                zout.writestr(item, raw)

        shutil.move(tmp_zip, str(dst))
    except Exception:
        if os.path.exists(tmp_zip):
            try:
                os.remove(tmp_zip)
            except OSError:
                pass
        raise

    compressed_bytes = dst.stat().st_size
    saved_pct = round(((original_bytes - compressed_bytes) / float(original_bytes)) * 100.0, 1) if original_bytes > 0 else 0.0

    return {
        "ok": True,
        "output_path": str(dst),
        "images_scanned": images_scanned,
        "images_compressed": images_compressed,
        "original_bytes": original_bytes,
        "compressed_bytes": compressed_bytes,
        "saved_percent": max(0.0, saved_pct),
    }


def merge_pptx_files(
    pptx_paths: Sequence[str],
    output_path: str,
) -> Dict[str, Any]:
    """Merge multiple `.pptx` presentations into a single widescreen deck preserving media."""
    valid_paths = [Path(p) for p in pptx_paths if Path(p).is_file()]
    if len(valid_paths) < 2:
        raise ValueError("Cần ít nhất 2 tệp PowerPoint (.pptx) hợp lệ để gộp.")

    dst = Path(output_path)
    dst.parent.mkdir(parents=True, exist_ok=True)

    master = Presentation(str(valid_paths[0]))
    blank_layout = master.slide_layouts[6] if len(master.slide_layouts) > 6 else master.slide_layouts[-1]
    total_added = 0

    def _remap_element_relationships(el_copy: Any, src_slide: Any, dst_slide: Any) -> bool:
        """Remap `r:*` relationship attributes on cloned XML shapes onto `dst_slide.part`."""
        rel_prefix = f"{{{_R_NS}}}"
        src_rels = src_slide.part.rels
        for node in el_copy.iter():
            for attr_name in list(node.attrib.keys()):
                if not attr_name.startswith(rel_prefix):
                    continue
                old_rid = node.attrib.get(attr_name)
                if not old_rid or old_rid not in src_rels:
                    del node.attrib[attr_name]
                    continue
                rel = src_rels[old_rid]
                rel_type_lower = (rel.reltype or "").lower()
                if rel.is_external:
                    new_rid = dst_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                    node.attrib[attr_name] = new_rid
                elif "/image" in rel_type_lower:
                    blob = rel.target_part.blob
                    _, new_rid = dst_slide.part.get_or_add_image_part(io.BytesIO(blob))
                    node.attrib[attr_name] = new_rid
                elif "/hyperlink" in rel_type_lower:
                    # Drop cross-presentation internal slide hyperlink references cleanly
                    del node.attrib[attr_name]
                else:
                    # Charts / SmartArt / OLE parts cannot be shallow-copied via XML alone
                    return False
        return True

    def _assign_unique_shape_ids(el_copy: Any, next_id_box: List[int]) -> None:
        """Reassign unique `p:cNvPr/@id` values inside cloned shapes to prevent collisions."""
        cnv_tag = qn("p:cNvPr")
        for node in el_copy.iter():
            if node.tag == cnv_tag and "id" in node.attrib:
                node.attrib["id"] = str(next_id_box[0])
                next_id_box[0] += 1

    for sub_path in valid_paths[1:]:
        sub_prs = Presentation(str(sub_path))
        for src_slide in sub_prs.slides:
            new_slide = master.slides.add_slide(blank_layout)
            # Clear inherited layout placeholder shapes so appended slide stays 1:1 with src_slide
            for placeholder_shp in list(new_slide.shapes):
                parent = placeholder_shp._element.getparent()
                if parent is not None:
                    parent.remove(placeholder_shp._element)

            # Copy explicit slide background if defined
            src_bg = src_slide._element.cSld.find(qn("p:bg"))
            if src_bg is not None:
                bg_copy = copy.deepcopy(src_bg)
                if _remap_element_relationships(bg_copy, src_slide, new_slide):
                    old_bg = new_slide._element.cSld.find(qn("p:bg"))
                    if old_bg is not None:
                        new_slide._element.cSld.remove(old_bg)
                    new_slide._element.cSld.insert(0, bg_copy)

            next_id_box = [100]
            for existing in new_slide.shapes:
                try:
                    next_id_box[0] = max(next_id_box[0], int(existing.shape_id) + 1)
                except Exception:
                    pass

            for shp in src_slide.shapes:
                try:
                    el_copy = copy.deepcopy(shp.element)
                    if not _remap_element_relationships(el_copy, src_slide, new_slide):
                        if shp.shape_type == 13:
                            img_blob = shp.image.blob
                            new_slide.shapes.add_picture(
                                io.BytesIO(img_blob), shp.left, shp.top, width=shp.width, height=shp.height
                            )
                        continue
                    _assign_unique_shape_ids(el_copy, next_id_box)
                    new_slide.shapes._spTree.insert_element_before(el_copy, "p:extLst")
                except Exception:
                    continue

            if getattr(src_slide, "has_notes_slide", False):
                src_notes = src_slide.notes_slide.notes_text_frame
                if src_notes and src_notes.text.strip():
                    new_slide.notes_slide.notes_text_frame.text = src_notes.text
            total_added += 1

    saved = safe_save_pptx(master, str(dst))
    return {
        "ok": True,
        "output_path": saved,
        "files_merged": len(valid_paths),
        "slides_count": len(master.slides),
        "slides_appended": total_added,
    }


def _parse_slide_ranges(ranges_str: str, total_slides: int) -> List[int]:
    """Parse 1-based slide ranges like '1-3, 5' into sorted 0-based indices."""
    selected: Set[int] = set()
    for seg in (ranges_str or "").split(","):
        seg = seg.strip()
        if not seg:
            continue
        if "-" in seg:
            parts = seg.split("-", 1)
            if parts[0].strip().isdigit() and parts[1].strip().isdigit():
                s = max(1, int(parts[0].strip()))
                e = min(total_slides, int(parts[1].strip()))
                for p in range(s, e + 1):
                    selected.add(p - 1)
        elif seg.isdigit():
            val = int(seg)
            if 1 <= val <= total_slides:
                selected.add(val - 1)
    return sorted(selected)


def split_pptx_slides(
    pptx_path: str,
    slide_ranges: str,
    output_path: str,
) -> Dict[str, Any]:
    """Extract a subset of slides (e.g. `'1-3, 6'`) into a new `.pptx` keeping original Slide Master."""
    src = Path(pptx_path)
    if not src.is_file():
        raise FileNotFoundError(f"PPTX file not found: {pptx_path}")

    prs = Presentation(str(src))
    total = len(prs.slides)
    keep_indices = set(_parse_slide_ranges(slide_ranges, total))
    if not keep_indices:
        raise ValueError(f"Dải slide '{slide_ranges}' không hợp lệ (tổng số slide: {total}).")

    xml_slides = prs.slides._sldIdLst
    slide_ids = list(xml_slides)
    for idx in range(total - 1, -1, -1):
        if idx not in keep_indices:
            rId = slide_ids[idx].rId
            prs.part.drop_rel(rId)
            xml_slides.remove(slide_ids[idx])

    dst = Path(output_path)
    dst.parent.mkdir(parents=True, exist_ok=True)
    saved = safe_save_pptx(prs, str(dst))
    return {
        "ok": True,
        "output_path": saved,
        "original_slides": total,
        "kept_slides": len(prs.slides),
        "slide_ranges": slide_ranges,
    }


def extract_pptx_notes_and_text(
    pptx_path: str,
    output_path: str,
    target_format: str = "md",
) -> Dict[str, Any]:
    """Extract all slide titles, bullet text, tables, and Speaker Notes into `.md` or `.docx`."""
    src = Path(pptx_path)
    if not src.is_file():
        raise FileNotFoundError(f"PPTX file not found: {pptx_path}")

    prs = Presentation(str(src))
    fmt = (target_format or "md").strip().lower().lstrip(".")
    dst = Path(output_path)
    dst.parent.mkdir(parents=True, exist_ok=True)

    slides_extracted: List[Dict[str, Any]] = []
    md_lines: List[str] = [f"# Nội dung & Kịch bản Thuyết trình: {src.stem}", ""]

    for idx, slide in enumerate(prs.slides, start=1):
        title_text = ""
        if getattr(slide.shapes, "title", None) is not None and slide.shapes.title.text:
            title_text = slide.shapes.title.text.strip()
        heading = title_text or f"Slide {idx}"

        bullets: List[str] = []
        tables_data: List[List[List[str]]] = []

        for shp in _iter_all_shapes(slide.shapes):
            if shp == getattr(slide.shapes, "title", None):
                continue
            if getattr(shp, "has_text_frame", False) and shp.text_frame is not None:
                for p in shp.text_frame.paragraphs:
                    txt = p.text.strip()
                    if txt:
                        bullets.append(txt)
            if getattr(shp, "has_table", False) and shp.table is not None:
                tbl_rows = [
                    [cell.text.strip().replace("\n", " ") for cell in row.cells]
                    for row in shp.table.rows
                ]
                if tbl_rows:
                    tables_data.append(tbl_rows)

        notes_text = ""
        if getattr(slide, "has_notes_slide", False):
            ntf = getattr(slide.notes_slide, "notes_text_frame", None)
            if ntf is not None:
                notes_text = ntf.text.strip()

        slides_extracted.append(
            {"slide": idx, "title": heading, "bullets": bullets, "tables": len(tables_data), "notes": notes_text}
        )

        md_lines.append(f"## Slide {idx}: {heading}")
        md_lines.append("")
        for b in bullets:
            md_lines.append(f"- {b}")
        if bullets:
            md_lines.append("")
        for tbl in tables_data:
            if not tbl:
                continue
            header = tbl[0]
            md_lines.append("| " + " | ".join(header) + " |")
            md_lines.append("| " + " | ".join("---" for _ in header) + " |")
            for r in tbl[1:]:
                padded = r + [""] * max(0, len(header) - len(r))
                md_lines.append("| " + " | ".join(padded[: len(header)]) + " |")
            md_lines.append("")
        if notes_text:
            md_lines.append(f"> **Ghi chú diễn giả (Speaker Notes):** {notes_text}")
            md_lines.append("")

    md_content = "\n".join(md_lines).strip() + "\n"

    if fmt == "docx":
        from core.converter.markdown import markdown_to_docx

        tmp_fd, tmp_md = tempfile.mkstemp(prefix=".ag_pptx_md_", suffix=".md")
        os.close(tmp_fd)
        try:
            with open(tmp_md, "w", encoding="utf-8") as f:
                f.write(md_content)
            ok, out_docx = markdown_to_docx(tmp_md, str(dst), theme="modern_tech", page_size="A4")
            if not ok:
                raise RuntimeError(f"Không thể xuất Word từ PPTX: {out_docx}")
        finally:
            if os.path.exists(tmp_md):
                try:
                    os.remove(tmp_md)
                except OSError:
                    pass
    else:
        with open(str(dst), "w", encoding="utf-8") as f:
            f.write(md_content)

    return {
        "ok": True,
        "output_path": str(dst),
        "format": fmt,
        "slides_count": len(slides_extracted),
        "notes_count": sum(1 for s in slides_extracted if s["notes"]),
    }
