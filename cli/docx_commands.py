# -*- coding: utf-8 -*-
"""cli.docx_commands — Domain CLI Subcommand Handlers (v6.0)."""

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

def _flatten_body(body: list[dict]) -> dict[int, dict]:
    """Return {element_index: element} mapping."""
    return {el.get("element_index", i): el for i, el in enumerate(body)}

def cmd_docx_read(args: argparse.Namespace) -> int:
    try:
        from core.docx.reader import read_docx_to_json
    except (ImportError, ValueError):
        from core.docx.reader import read_docx_to_json

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] File not found: {src}", file=sys.stderr)
        return 1

    t0 = time.time()
    try:
        result = read_docx_to_json(src, output_path=args.output)
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    elapsed = time.time() - t0
    if args.output:
        print(f"[OK] Snapshot written to: {result}  ({elapsed:.2f}s)")
    else:
        print(result)
    return 0

def cmd_docx_write(args: argparse.Namespace) -> int:
    try:
        from core.docx.writer import write_docx_from_json_file
    except (ImportError, ValueError):
        from core.docx.writer import write_docx_from_json_file

    json_path = os.path.abspath(args.snapshot)
    if not os.path.isfile(json_path):
        print(f"[ERROR] Snapshot not found: {json_path}", file=sys.stderr)
        return 1

    template_path = os.path.abspath(args.template) if args.template else None
    if template_path and not os.path.isfile(template_path):
        print(f"[ERROR] Template DOCX not found: {template_path}", file=sys.stderr)
        return 1

    output_path = args.output or os.path.splitext(json_path)[0] + "_written.docx"
    output_path = os.path.abspath(output_path)

    t0 = time.time()
    try:
        result = write_docx_from_json_file(
            json_path,
            output_path,
            template_path,
            theme=getattr(args, "theme", None),
            cover_page=getattr(args, "cover_page", False),
        )
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    elapsed = time.time() - t0
    print(f"[OK] DOCX written to: {result}  ({elapsed:.2f}s)")
    return 0

def cmd_docx_inject(args: argparse.Namespace) -> int:
    try:
        from core.docx.writer import inject_content_into_docx
    except (ImportError, ValueError):
        from core.docx.writer import inject_content_into_docx

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] Source DOCX not found: {src}", file=sys.stderr)
        return 1

    spec_path = os.path.abspath(args.spec)
    if not os.path.isfile(spec_path):
        print(f"[ERROR] Injection spec JSON not found: {spec_path}", file=sys.stderr)
        return 1

    with open(spec_path, "r", encoding="utf-8") as f:
        spec = json.load(f)

    out_path = os.path.abspath(args.output) if args.output else src

    t0 = time.time()
    try:
        result = inject_content_into_docx(src, spec, out_path)
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    elapsed = time.time() - t0
    print(f"[OK] Content injected into: {result}  ({elapsed:.2f}s)")
    return 0

def cmd_docx_patch(args: argparse.Namespace) -> int:
    try:
        try:
            from core.docx.writer import patch_docx_template
        except (ImportError, ValueError):
            from core.docx.writer import patch_docx_template
    except (ImportError, ValueError):
        from core.docx.writer import patch_docx_template  # type: ignore

    template_path = os.path.abspath(args.template)
    if not os.path.isfile(template_path):
        print(f"[ERROR] Template DOCX not found: {template_path}", file=sys.stderr)
        return 1

    patch_path = os.path.abspath(args.patch)
    if not os.path.isfile(patch_path):
        print(f"[ERROR] Patch JSON spec not found: {patch_path}", file=sys.stderr)
        return 1

    with open(patch_path, "r", encoding="utf-8") as f:
        patch_spec = json.load(f)

    text_rep = patch_spec.get("text_replacements") or patch_spec.get("texts") or {}
    block_rep = patch_spec.get("block_replacements") or patch_spec.get("blocks") or {}

    out_path = os.path.abspath(args.output) if args.output else os.path.splitext(template_path)[0] + "_patched.docx"

    t0 = time.time()
    try:
        result = patch_docx_template(template_path, out_path, text_rep, block_rep)
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    elapsed = time.time() - t0
    print(f"[OK] Patched DOCX written to: {result}  ({elapsed:.2f}s)")
    return 0

def cmd_docx_page_numbers(args: argparse.Namespace) -> int:
    import docx
    try:
        try:
            from core.docx.advanced_engine import inject_dynamic_page_numbers, safe_save_docx
        except (ImportError, ValueError):
            from core.docx.advanced_engine import inject_dynamic_page_numbers, safe_save_docx
    except (ImportError, ValueError):
        from core.docx.advanced_engine import inject_dynamic_page_numbers, safe_save_docx  # type: ignore

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] Source DOCX not found: {src}", file=sys.stderr)
        return 1

    out_path = os.path.abspath(args.output) if args.output else src
    try:
        doc = docx.Document(src)
        inject_dynamic_page_numbers(doc, font_name=args.font, font_size_pt=args.size)
        saved = safe_save_docx(doc, out_path)
        print(f"[OK] Dynamic page numbers injected into: {saved}")
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

def cmd_docx_caption_fix(args: argparse.Namespace) -> int:
    import docx
    try:
        try:
            from core.docx.advanced_engine import format_figure_captions, safe_save_docx
        except (ImportError, ValueError):
            from core.docx.advanced_engine import format_figure_captions, safe_save_docx
    except (ImportError, ValueError):
        from core.docx.advanced_engine import format_figure_captions, safe_save_docx  # type: ignore

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] Source DOCX not found: {src}", file=sys.stderr)
        return 1

    out_path = os.path.abspath(args.output) if args.output else src
    try:
        doc = docx.Document(src)
        count = format_figure_captions(doc, font_name=args.font, font_size_pt=args.size)
        saved = safe_save_docx(doc, out_path)
        print(f"[OK] Standardized {count} captions in: {saved}")
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

def cmd_docx_sanitize_icons(args: argparse.Namespace) -> int:
    import docx
    try:
        try:
            from core.docx.advanced_engine import sanitize_emojis_and_symbols, safe_save_docx
        except (ImportError, ValueError):
            from core.docx.advanced_engine import sanitize_emojis_and_symbols, safe_save_docx
    except (ImportError, ValueError):
        from core.docx.advanced_engine import sanitize_emojis_and_symbols, safe_save_docx  # type: ignore

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] Source DOCX not found: {src}", file=sys.stderr)
        return 1

    out_path = os.path.abspath(args.output) if args.output else src
    try:
        doc = docx.Document(src)
        count = sanitize_emojis_and_symbols(doc)
        saved = safe_save_docx(doc, out_path)
        print(f"[OK] Sanitized {count} elements (emojis/icons) in: {saved}")
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

def cmd_docx_sanitize_vietnamese(args: argparse.Namespace) -> int:
    import docx
    try:
        from core.docx.advanced_engine import sanitize_vietnamese_typography, safe_save_docx
    except (ImportError, ValueError):
        from core.docx.advanced_engine import sanitize_vietnamese_typography, safe_save_docx  # type: ignore

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] Source DOCX not found: {src}", file=sys.stderr)
        return 1

    out_path = os.path.abspath(args.output) if args.output else src
    try:
        doc = docx.Document(src)
        count = sanitize_vietnamese_typography(doc)
        saved = safe_save_docx(doc, out_path)
        print(f"[OK] Sanitized {count} text runs (Vietnamese NFC, spacing, En-dash) in: {saved}")
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

def cmd_docx_apply_preset(args: argparse.Namespace) -> int:
    import docx
    try:
        from core.docx.presets import apply_preset_to_document, build_administrative_header
        from core.docx.advanced_engine import safe_save_docx
    except (ImportError, ValueError):
        from core.docx.presets import apply_preset_to_document, build_administrative_header  # type: ignore
        from core.docx.advanced_engine import safe_save_docx  # type: ignore

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] Source DOCX not found: {src}", file=sys.stderr)
        return 1

    out_path = os.path.abspath(args.output) if args.output else src
    try:
        doc = docx.Document(src)
        apply_preset_to_document(doc, preset=args.preset)
        if getattr(args, "add_header", False):
            build_administrative_header(
                doc,
                agency_parent=getattr(args, "agency_parent", "BỘ THÔNG TIN VÀ TRUYỀN THÔNG"),
                agency_name=getattr(args, "agency_name", "CỤC CÔNG NGHỆ THÔNG TIN"),
                document_no=getattr(args, "doc_no", "Số: 01/QĐ-CNTT"),
                location_date=getattr(args, "date", "Hà Nội, ngày 18 tháng 10 năm 2026"),
                insert_at_top=True,
            )
        saved = safe_save_docx(doc, out_path)
        print(f"[OK] Applied preset '{args.preset}' to: {saved}")
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

def cmd_docx_mail_merge(args: argparse.Namespace) -> int:
    try:
        from core.docx.mail_merge import execute_mail_merge, inspect_template_tokens
    except (ImportError, ValueError):
        from core.docx.mail_merge import execute_mail_merge, inspect_template_tokens  # type: ignore

    template_path = args.template
    if not os.path.isfile(template_path):
        print(f"[ERROR] Template file not found: {template_path}", file=sys.stderr)
        return 1

    if args.inspect:
        tokens = inspect_template_tokens(template_path)
        print(json.dumps({"template": template_path, "tokens": tokens}, indent=2, ensure_ascii=False))
        return 0

    if not args.data:
        print("[ERROR] --data <file.xlsx|data.json> is required unless --inspect is specified", file=sys.stderr)
        return 1

    out_dir = args.output or "./mail_merge_output"
    res = execute_mail_merge(
        template_path=template_path,
        data_source=args.data,
        output_dir=out_dir,
        filename_pattern=args.pattern,
        zip_output=args.zip,
    )
    print(json.dumps(res, indent=2, ensure_ascii=False))
    return 0 if res.get("success") else 1

def cmd_docx_diff(args: argparse.Namespace) -> int:
    param_a = getattr(args, "doc_a", None) or getattr(args, "before", None)
    param_b = getattr(args, "doc_b", None) or getattr(args, "after", None)

    if not param_a or not param_b:
        print("[ERROR] Both original (doc_a/before) and revised (doc_b/after) file paths are required.", file=sys.stderr)
        return 1

    doc_a = os.path.abspath(param_a)
    doc_b = os.path.abspath(param_b)
    if not os.path.isfile(doc_a):
        print(f"[ERROR] Original file not found: {doc_a}", file=sys.stderr)
        return 1
    if not os.path.isfile(doc_b):
        print(f"[ERROR] Revised file not found: {doc_b}", file=sys.stderr)
        return 1

    ext_a = os.path.splitext(doc_a)[1].lower()
    ext_b = os.path.splitext(doc_b)[1].lower()

    # JSON snapshot diff mode
    if ext_a == ".json" and ext_b == ".json":
        import difflib
        with open(doc_a, "r", encoding="utf-8") as f:
            snap_a = json.load(f)
        with open(doc_b, "r", encoding="utf-8") as f:
            snap_b = json.load(f)
        lines_a = json.dumps(snap_a, indent=2, ensure_ascii=False).splitlines()
        lines_b = json.dumps(snap_b, indent=2, ensure_ascii=False).splitlines()
        diff = list(difflib.unified_diff(lines_a, lines_b, fromfile=doc_a, tofile=doc_b, lineterm=""))
        out_content = "\n".join(diff)
        if args.output:
            with open(args.output, "w", encoding="utf-8") as f:
                f.write(out_content)
            print(f"[OK] Diff written to: {args.output}")
        else:
            print(out_content)
        return 0

    # DOCX Redline Diff mode
    try:
        from core.docx.diff_engine import compare_docx_documents
    except (ImportError, ValueError):
        from core.docx.diff_engine import compare_docx_documents  # type: ignore

    out_path = args.output or os.path.splitext(doc_b)[0] + "_redline.docx"
    author = getattr(args, "author", "AI Reviewer") or "AI Reviewer"

    t0 = time.time()
    try:
        res = compare_docx_documents(doc_a, doc_b, out_path, author=author)
        elapsed = time.time() - t0
        res["elapsed_seconds"] = round(elapsed, 2)
        print(json.dumps(res, indent=2, ensure_ascii=False))
        return 0
    except Exception as exc:
        print(f"[ERROR] Redline diff failed: {exc}", file=sys.stderr)
        return 2

def cmd_docx_translate(args: argparse.Namespace) -> int:
    import docx
    try:
        try:
            from core.docx.advanced_engine import translate_vn_to_en_protected, safe_save_docx
        except (ImportError, ValueError):
            from core.docx.advanced_engine import translate_vn_to_en_protected, safe_save_docx
    except (ImportError, ValueError):
        from core.docx.advanced_engine import translate_vn_to_en_protected, safe_save_docx  # type: ignore

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] Source DOCX not found: {src}", file=sys.stderr)
        return 1

    out_path = os.path.abspath(args.output) if args.output else src
    try:
        doc = docx.Document(src)
        translated_count = 0
        for p in doc.paragraphs:
            old_t = p.text
            new_t = translate_vn_to_en_protected(old_t)
            if new_t != old_t:
                p.text = new_t
                translated_count += 1
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        old_t = p.text
                        new_t = translate_vn_to_en_protected(old_t)
                        if new_t != old_t:
                            p.text = new_t
                            translated_count += 1
        saved = safe_save_docx(doc, out_path)
        print(f"[OK] Translated {translated_count} blocks in: {saved}")
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

def cmd_docx_tokens(args: argparse.Namespace) -> int:
    try:
        from core.docx.mail_merge import inspect_template_tokens
    except (ImportError, ValueError):
        try:
            from mail_merge import inspect_template_tokens  # type: ignore
        except (ImportError, ValueError):
            from core.docx.writer import inspect_template_tokens  # type: ignore

    src = os.path.abspath(args.template)
    if not os.path.isfile(src):
        print(f"[ERROR] Word template file not found: {src}", file=sys.stderr)
        return 1

    try:
        res = inspect_template_tokens(src)
        if getattr(args, "json", False):
            print(json.dumps(res, indent=2, ensure_ascii=False))
        else:
            print(f"Template: {os.path.basename(src)}")
            print(f"Total Placeholders: {res.get('total_placeholders', 0)}")
            vars_ = res.get("variables", [])
            if vars_:
                print(f"Variables ({len(vars_)}):")
                for v in vars_:
                    print(f"  - {{{{ {v} }}}}")
            conds = res.get("conditionals", [])
            if conds:
                print(f"Conditionals ({len(conds)}):")
                for c in conds:
                    print(f"  - {c}")
            blocks = res.get("blocks", [])
            if blocks:
                print(f"Blocks ({len(blocks)}):")
                for b in blocks:
                    print(f"  - {b}")
        return 0
    except Exception as exc:
        print(f"[ERROR] Failed to inspect docx tokens: {exc}", file=sys.stderr)
        return 2

def cmd_docx_replace(args: argparse.Namespace) -> int:
    try:
        from core.docx.writer import patch_docx_template
    except (ImportError, ValueError):
        from core.docx.writer import patch_docx_template  # type: ignore

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] Word document not found: {src}", file=sys.stderr)
        return 1

    out_path = os.path.abspath(args.output) if args.output else src

    raw_data = args.data
    replacements: dict = {}
    if os.path.isfile(raw_data):
        with open(raw_data, "r", encoding="utf-8") as f:
            replacements = json.load(f)
    else:
        try:
            replacements = json.loads(raw_data)
        except Exception:
            print(f"[ERROR] --data must be a valid JSON string or path to a JSON file", file=sys.stderr)
            return 1

    if not isinstance(replacements, dict):
        print(f"[ERROR] Replacements data must be a JSON object (dictionary)", file=sys.stderr)
        return 1

    # Normalize token keys: support both "KEY" and "{{KEY}}"
    normalized_rep: dict[str, str] = {}
    for k, v in replacements.items():
        k_str = str(k).strip()
        v_str = str(v)
        normalized_rep[k_str] = v_str
        if not k_str.startswith("{{") and not k_str.endswith("}}"):
            normalized_rep[f"{{{{{k_str}}}}}"] = v_str

    try:
        res_path = patch_docx_template(src, out_path, text_replacements=normalized_rep)
        print(f"[OK] Replaced {len(replacements)} token(s) in -> {res_path}")
        return 0
    except Exception as exc:
        print(f"[ERROR] Failed to replace docx text: {exc}", file=sys.stderr)
        return 2
