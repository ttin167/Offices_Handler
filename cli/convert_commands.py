# -*- coding: utf-8 -*-
"""cli.convert_commands — Domain CLI Subcommand Handlers (v6.0)."""

from __future__ import annotations

import argparse
import glob
import json
import os
import sys
import time
from typing import Any, Dict, List, cast

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

def cmd_pdf_tools(args: argparse.Namespace) -> int:
    try:
        from core.converter.pdf_toolkit import (
            merge_pdfs,
            split_pdf,
            rotate_and_clean_pdf,
            stamp_watermark_pdf,
            compress_pdf,
            redact_sensitive_pdf,
            protect_pdf,
            normalize_and_number_pdf,
            stamp_giap_lai_pdf,
            extract_pdf_tables_to_xlsx,
            reorganize_pdf_pages,
            convert_images_to_pdf,
            export_pdf_to_images_zip,
            sign_pdf_with_stamp,
            flatten_and_sanitize_pdf,
        )
    except (ImportError, ValueError):
        from core.converter.pdf_toolkit import (  # type: ignore
            merge_pdfs,
            split_pdf,
            rotate_and_clean_pdf,
            stamp_watermark_pdf,
            compress_pdf,
            redact_sensitive_pdf,
            protect_pdf,
            normalize_and_number_pdf,
            stamp_giap_lai_pdf,
            extract_pdf_tables_to_xlsx,
            reorganize_pdf_pages,
            convert_images_to_pdf,
            export_pdf_to_images_zip,
            sign_pdf_with_stamp,
            flatten_and_sanitize_pdf,
        )

    action = args.action
    try:
        if action == "merge":
            inputs = args.inputs or ([args.input] if args.input else [])
            if len(inputs) < 2:
                print("[ERROR] 'merge' action requires at least 2 input files (--inputs file1.pdf file2.pdf)", file=sys.stderr)
                return 1
            out = args.output or "merged.pdf"
            saved = merge_pdfs(inputs, out)
            print(f"[OK] Merged {len(inputs)} PDFs into: {saved}")
            return 0

        elif action == "split":
            if not args.input:
                print("[ERROR] 'split' action requires an input file (-i file.pdf)", file=sys.stderr)
                return 1
            out_dir = args.output or "./split_output"
            files = split_pdf(args.input, out_dir, page_ranges=args.ranges)
            print(f"[OK] Split into {len(files)} files in: {out_dir}")
            return 0

        elif action in ("rotate", "clean"):
            if not args.input:
                print(f"[ERROR] '{action}' requires an input file (-i file.pdf)", file=sys.stderr)
                return 1
            out = args.output or args.input
            res = rotate_and_clean_pdf(
                args.input,
                out,
                rotation=getattr(args, "angle", 0) if action == "rotate" else 0,
                remove_blank=getattr(args, "remove_blank", False) or action == "clean",
            )
            print(f"[OK] Processed PDF: {res}")
            return 0

        elif action == "watermark":
            if not args.input:
                print("[ERROR] 'watermark' requires an input file (-i file.pdf)", file=sys.stderr)
                return 1
            out = args.output or args.input
            text = getattr(args, "text", "BẢN QUYỀN")
            saved = stamp_watermark_pdf(args.input, out, watermark_text=text, opacity=getattr(args, "opacity", 0.25))
            print(f"[OK] Applied watermark to: {saved}")
            return 0

        elif action == "compress":
            if not args.input:
                print("[ERROR] 'compress' requires an input file (-i file.pdf)", file=sys.stderr)
                return 1
            out = args.output or args.input
            res = compress_pdf(args.input, out)
            print(f"[OK] Compressed PDF ({res['reduction_pct']}% reduction): {res['output_path']}")
            return 0

        elif action == "redact":
            if not args.input:
                print("[ERROR] 'redact' requires an input file (-i file.pdf)", file=sys.stderr)
                return 1
            out = args.output or os.path.splitext(args.input)[0] + "_redacted.pdf"
            pats = [p.strip() for p in args.patterns.split(",")] if getattr(args, "patterns", None) else None
            trms = [t.strip() for t in args.terms.split(",")] if getattr(args, "terms", None) else None
            res = redact_sensitive_pdf(args.input, out, patterns=pats, custom_terms=trms)
            print(f"[OK] Redacted sensitive data ({res['total_redactions']} redactions on {res['pages_affected_count']} pages): {res['output_path']}")
            return 0

        elif action == "protect":
            if not args.input:
                print("[ERROR] 'protect' requires an input file (-i file.pdf)", file=sys.stderr)
                return 1
            out = args.output or os.path.splitext(args.input)[0] + "_protected.pdf"
            u_pwd = getattr(args, "user_pwd", None)
            o_pwd = getattr(args, "owner_pwd", None)
            allow_print = not getattr(args, "no_print", False)
            allow_copy = getattr(args, "allow_copy", False)
            allow_modify = getattr(args, "allow_modify", False)
            res = protect_pdf(
                args.input,
                out,
                user_password=u_pwd,
                owner_password=o_pwd,
                allow_print=allow_print,
                allow_copy=allow_copy,
                allow_modify=allow_modify,
            )
            print(f"[OK] Protected PDF with AES-256 encryption: {res['output_path']}")
            return 0

        elif action in ("normalize-a4", "normalize_a4"):
            if not args.input:
                print("[ERROR] 'normalize-a4' requires an input file (-i file.pdf)", file=sys.stderr)
                return 1
            out = args.output or os.path.splitext(args.input)[0] + "_a4.pdf"
            res = normalize_and_number_pdf(
                args.input,
                out,
                orientation=getattr(args, "orientation", "auto"),
                bates_prefix=getattr(args, "bates_prefix", None),
            )
            print(f"[OK] Normalized PDF pages to standard A4 (total {res['total_pages']} pages): {res['output_path']}")
            return 0

        elif action in ("giap-lai", "giap_lai"):
            if not args.input:
                print("[ERROR] 'giap-lai' requires an input file (-i file.pdf)", file=sys.stderr)
                return 1
            stamp_file = getattr(args, "stamp", None)
            if not stamp_file or not os.path.isfile(stamp_file):
                print(f"[ERROR] 'giap-lai' requires a valid stamp image (--stamp image.png)", file=sys.stderr)
                return 1
            out = args.output or os.path.splitext(args.input)[0] + "_giap_lai.pdf"
            res = stamp_giap_lai_pdf(
                args.input,
                out,
                stamp_file,
                side=getattr(args, "side", "right"),
            )
            print(f"[OK] Applied Giáp Lai stamp across {res['stamp_slices']} pages: {res['output_path']}")
            return 0

        elif action in ("extract-tables", "extract_tables"):
            if not args.input:
                print("[ERROR] 'extract-tables' requires an input file (-i file.pdf)", file=sys.stderr)
                return 1
            out = args.output or os.path.splitext(args.input)[0] + "_tables.xlsx"
            res = extract_pdf_tables_to_xlsx(args.input, out)
            print(f"[OK] Extracted {res['tables_extracted']} tables ({res['total_rows']} rows) to Excel: {res['output_path']}")
            return 0

        elif action in ("images-to-pdf", "images_to_pdf", "img2pdf"):
            inputs = args.inputs or ([args.input] if args.input else [])
            if not inputs:
                print("[ERROR] 'images-to-pdf' requires at least one image input (--inputs img1.png img2.jpg)", file=sys.stderr)
                return 1
            out = args.output or "output_images.pdf"
            res = convert_images_to_pdf(
                inputs,
                out,
                page_size=getattr(args, "page_size", "A4"),
                orientation=getattr(args, "orientation", "auto"),
                margin_pt=float(getattr(args, "margin", 36.0)),
            )
            print(f"[OK] Converted {res['total_images']} images into PDF ({res['total_pages']} pages): {res['output_path']}")
            return 0

        elif action in ("export-images-zip", "export_images_zip", "to-images", "pdf2img"):
            if not args.input:
                print("[ERROR] 'export-images-zip' requires an input file (-i file.pdf)", file=sys.stderr)
                return 1
            out = args.output or os.path.splitext(args.input)[0] + "_images.zip"
            res = export_pdf_to_images_zip(
                args.input,
                out,
                dpi=int(getattr(args, "dpi", 300)),
                img_format=getattr(args, "format", "png"),
            )
            print(f"[OK] Exported {res['total_pages']} pages ({res['dpi']} DPI) to ZIP: {res['output_zip']}")
            return 0

        elif action in ("sign", "sign-pdf", "sign_pdf"):
            if not args.input:
                print("[ERROR] 'sign' requires an input file (-i file.pdf)", file=sys.stderr)
                return 1
            stamp_file = getattr(args, "stamp", None) or getattr(args, "signature", None)
            if not stamp_file or not os.path.isfile(stamp_file):
                print("[ERROR] 'sign' requires a valid signature image (--stamp/--signature img.png)", file=sys.stderr)
                return 1
            out = args.output or os.path.splitext(args.input)[0] + "_signed.pdf"
            page_num = int(getattr(args, "page", 1))
            x_pct = float(getattr(args, "x_pct", 0.65))
            y_pct = float(getattr(args, "y_pct", 0.75))
            w_pct = float(getattr(args, "w_pct", 0.25))
            h_pct = float(getattr(args, "h_pct", 0.15))
            res = sign_pdf_with_stamp(
                args.input,
                out,
                [{"page": page_num, "image_path": stamp_file, "x_pct": x_pct, "y_pct": y_pct, "w_pct": w_pct, "h_pct": h_pct}],
            )
            print(f"[OK] Applied signature/stamp to page {page_num}: {res['output_path']}")
            return 0

        elif action in ("flatten", "sanitize", "flatten-sanitize"):
            if not args.input:
                print("[ERROR] 'flatten' requires an input file (-i file.pdf)", file=sys.stderr)
                return 1
            out = args.output or os.path.splitext(args.input)[0] + "_flattened.pdf"
            strict = getattr(args, "strict", False)
            res = flatten_and_sanitize_pdf(
                args.input,
                out,
                flatten_vector=True,
                strict_raster=strict,
                sanitize_metadata=True,
            )
            print(f"[OK] Flattened & sanitized PDF (mode: {res['mode']}): {res['output_path']}")
            return 0

        elif action == "reorganize":
            if not args.input:
                print("[ERROR] 'reorganize' requires an input file (-i file.pdf)", file=sys.stderr)
                return 1
            out = args.output or os.path.splitext(args.input)[0] + "_reorganized.pdf"
            plan_str = getattr(args, "plan", None)
            if plan_str:
                import json
                try:
                    plan = json.loads(plan_str)
                except Exception:
                    # Parse simple list like 1,3,2 or 1:90,2:0
                    plan: List[Dict[str, Any]] = []
                    for seg in plan_str.split(","):
                        seg = seg.strip()
                        if not seg:
                            continue
                        if seg.lower() == "blank":
                            plan.append({"is_blank": True})
                        elif ":" in seg:
                            p, r = seg.split(":", 1)
                            plan.append({"page": int(p), "rotation": int(r)})
                        else:
                            plan.append({"page": int(seg), "rotation": 0})
            else:
                print("[ERROR] 'reorganize' requires a plan (--plan '1,3,blank,2' or JSON)", file=sys.stderr)
                return 1

            res = reorganize_pdf_pages(args.input, out, plan)
            print(f"[OK] Reorganized PDF ({res['output_pages']} output pages): {res['output_path']}")
            return 0

        else:
            print(f"[ERROR] Unknown action: {action}", file=sys.stderr)
            return 1
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

def cmd_ocr_scan(args: argparse.Namespace) -> int:
    try:
        from core.converter.ocr_pipeline import VietnameseOcrPipeline
    except (ImportError, ValueError):
        from core.converter.ocr_pipeline import VietnameseOcrPipeline  # type: ignore

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] Input file not found: {src}", file=sys.stderr)
        return 1

    pipeline = VietnameseOcrPipeline(
        lang=args.lang,
        filter_red_stamp=not args.no_red_stamp,
        deskew=not args.no_deskew,
    )
    t0 = time.time()
    try:
        res = pipeline.process_document(src, output_path=args.output)
        elapsed = time.time() - t0
        res["elapsed_seconds"] = round(elapsed, 2)
        summary = {k: v for k, v in res.items() if k != "pages"}
        print(json.dumps(summary, indent=2, ensure_ascii=False))
        return 0
    except Exception as exc:
        print(f"[ERROR] OCR pipeline failed: {exc}", file=sys.stderr)
        return 2

def cmd_image_enhance(args: argparse.Namespace) -> int:
    from core.converter.image_enhancer import enhance_document_or_photo

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] Input file not found: {src}", file=sys.stderr)
        return 1

    try:
        res = enhance_document_or_photo(
            input_path=src,
            output_path=args.output,
            mode=args.mode,
            scale=args.scale,
            auto_crop_perspective=not args.no_auto_crop,
            deblur_strength=args.deblur,
            add_film_grain=not args.no_grain,
            filter_red_stamp=bool(args.filter_red_stamp),
            output_format=args.format,
        )
        if getattr(args, "json", False):
            print(json.dumps(res, indent=2, ensure_ascii=False))
        else:
            print(
                f"[OK] Enhanced ({res['mode']} {res['scale']}x) -> {res['output_path']} "
                f"({res['width']}x{res['height']} @ {res['dpi']} DPI, perspective={res['perspective_applied']})"
            )
        return 0
    except Exception as exc:
        print(f"[ERROR] image-enhance failed: {exc}", file=sys.stderr)
        return 2

def cmd_md_toc(args: argparse.Namespace) -> int:
    md_path = os.path.abspath(args.file)
    if not os.path.isfile(md_path):
        print(f"[ERROR] Markdown file not found: {md_path}", file=sys.stderr)
        return 1

    try:
        from core.converter.markdown import generate_markdown_toc, update_markdown_toc_in_file
    except (ImportError, ValueError):
        from core.converter.markdown import generate_markdown_toc, update_markdown_toc_in_file  # type: ignore

    with open(md_path, "r", encoding="utf-8") as f:
        content = f.read()

    max_lvl = getattr(args, "max_level", 3) or 3
    min_lvl = getattr(args, "min_level", 2) or 2
    toc_text = generate_markdown_toc(content, min_level=min_lvl, max_level=max_lvl)

    if getattr(args, "check", False):
        print("[INFO] Generated Table of Contents preview:")
        print(toc_text)
        return 0

    if getattr(args, "in_place", False):
        ok = update_markdown_toc_in_file(md_path, max_level=max_lvl)
        if ok:
            print(f"[OK] Successfully updated interactive Table of Contents in: {md_path}")
            return 0
        else:
            print(f"[ERROR] Could not update TOC in: {md_path}", file=sys.stderr)
            return 1

    if getattr(args, "output", None):
        out_path = os.path.abspath(args.output)
        with open(out_path, "w", encoding="utf-8") as f:
            f.write(toc_text)
        print(f"[OK] Table of Contents written to: {out_path}")
        return 0

    print(toc_text)
    return 0

def cmd_convert(args: argparse.Namespace) -> int:
    try:
        from core.converter.engine import convert_universal
    except (ImportError, ValueError):
        from core.converter.engine import convert_universal  # type: ignore

    source_path = os.path.abspath(args.input)
    if not os.path.isfile(source_path):
        print(f"[ERROR] Source file not found: {source_path}", file=sys.stderr)
        return 1

    target_path = getattr(args, "output", None)
    if not target_path:
        t_ext = f".{args.target}" if getattr(args, "target", None) else ".docx"
        target_path = os.path.splitext(source_path)[0] + t_ext
    else:
        target_path = os.path.abspath(target_path)

    ok, out_p, elapsed = convert_universal(
        source_path,
        target_path,
        style_path=getattr(args, "style", None),
        page_range=getattr(args, "pages", None),
        deck_scope=getattr(args, "scope", "auto"),
    )
    if ok:
        print(f"[OK] Conversion completed in {elapsed:.2f}s: {out_p}")
        return 0
    else:
        print(f"[ERROR] Conversion failed: {out_p}", file=sys.stderr)
        return 2

def cmd_doctor(args: argparse.Namespace) -> int:
    try:
        from core.env_doctor import run_doctor, format_doctor_report
    except (ImportError, ValueError):
        from core.env_doctor import run_doctor, format_doctor_report  # type: ignore

    report = run_doctor()
    if getattr(args, "json", False):
        print(json.dumps(report, indent=2, ensure_ascii=False))
    else:
        print(format_doctor_report(report))
    return 0 if report.get("status") == "healthy" else 1

def cmd_validate_project(args: argparse.Namespace) -> int:
    from tools.validate_project import format_validation_report, validate_project

    try:
        report = validate_project(
            workspace_root=BASE_DIR,
            quick=bool(getattr(args, "quick", False)),
            e2e=bool(getattr(args, "e2e", False)),
            fail_fast=bool(getattr(args, "fail_fast", False)),
            strict_env=bool(getattr(args, "strict_env", False)),
            gates_filter=getattr(args, "gate", None),
            timeout=int(getattr(args, "timeout", 300)),
        )
    except ValueError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    if getattr(args, "json", False):
        print(json.dumps(report.to_dict(), ensure_ascii=False, indent=2))
    else:
        print(format_validation_report(report))
    return report.exit_code
