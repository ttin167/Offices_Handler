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

from .writer import safe_save_pptx

_TOKEN_PATTERN = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")


def _iter_all_shapes(shapes: Any):
    """Recursively yield all shapes including children inside GroupShape containers."""
    for shp in shapes:
        yield shp
        if hasattr(shp, "shapes"):
            yield from _iter_all_shapes(shp.shapes)


def _iter_slide_text_paragraphs(slide: Any):
    """Yield every paragraph across slide shapes, tables, and speaker notes."""
    for shp in _iter_all_shapes(slide.shapes):
        if getattr(shp, "has_text_frame", False) and shp.text_frame is not None:
            for p in shp.text_frame.paragraphs:
                yield p, shp
        if getattr(shp, "has_table", False) and shp.table is not None:
            for row in shp.table.rows:
                for cell in row.cells:
                    for p in cell.text_frame.paragraphs:
                        yield p, shp
    if getattr(slide, "has_notes_slide", False):
        notes_tf = getattr(slide.notes_slide, "notes_text_frame", None)
        if notes_tf is not None:
            for p in notes_tf.paragraphs:
                yield p, None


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
        for p, _ in _iter_slide_text_paragraphs(slide):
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
        pending_pictures: List[Tuple[Any, str]] = []

        for p, shp in _iter_slide_text_paragraphs(slide):
            full = "".join(r.text for r in p.runs) if p.runs else (p.text or "")
            if "{{" not in full:
                continue

            # Detect dedicated image placeholder
            img_match = re.fullmatch(r"\s*\{\{\s*IMAGE\s*:\s*([^{}]+?)\s*\}\}\s*", full, flags=re.IGNORECASE)
            if img_match and shp is not None:
                img_key = img_match.group(1).strip()
                img_path = img_map_exact.get(img_key) or img_map_lower.get(img_key.lower()) or lookup_exact.get(img_key) or lookup_lower.get(img_key.lower())
                if img_path and isinstance(img_path, str) and os.path.isfile(img_path):
                    pending_pictures.append((shp, img_path))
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

        for shp, img_path in pending_pictures:
            try:
                left, top, box_w, box_h = shp.left, shp.top, shp.width, shp.height
                with Image.open(img_path) as im:
                    iw, ih = im.size
                if iw > 0 and ih > 0 and box_w > 0 and box_h > 0:
                    ratio_box = box_w / float(box_h)
                    ratio_img = iw / float(ih)
                    if ratio_img >= ratio_box:
                        final_w = int(box_w)
                        final_h = int(box_w / ratio_img)
                        final_left = int(left)
                        final_top = int(top + (box_h - final_h) / 2)
                    else:
                        final_h = int(box_h)
                        final_w = int(box_h * ratio_img)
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
    try:
        for idx, rec in enumerate(records, start=1):
            ctx = {"index": f"{idx:03d}", **{str(k): v for k, v in rec.items()}}
            try:
                raw_name = (filename_pattern or "slide_{index}").format(**ctx)
            except Exception:
                raw_name = f"slide_{idx:03d}"
            safe_name = re.sub(r'[\\/*?:"<>|\x00-\x1f]+', "_", str(raw_name)).strip(". ") or f"slide_{idx:03d}"
            if not safe_name.lower().endswith(".pptx"):
                safe_name += ".pptx"
            out_f = os.path.join(staging, safe_name)
            patch_pptx_template(str(src), out_f, replacements=rec)
            generated_files.append(safe_name)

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

    for sub_path in valid_paths[1:]:
        sub_prs = Presentation(str(sub_path))
        for src_slide in sub_prs.slides:
            new_slide = master.slides.add_slide(blank_layout)
            # Copy images cleanly via add_picture and non-picture shapes via deep XML clone
            for shp in src_slide.shapes:
                if shp.shape_type == 13:  # MSO_SHAPE_TYPE.PICTURE
                    try:
                        img_blob = shp.image.blob
                        new_slide.shapes.add_picture(
                            io.BytesIO(img_blob), shp.left, shp.top, width=shp.width, height=shp.height
                        )
                        continue
                    except Exception:
                        pass
                try:
                    el_copy = copy.deepcopy(shp.element)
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
