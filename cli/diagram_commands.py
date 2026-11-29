# -*- coding: utf-8 -*-
"""cli.diagram_commands — Domain CLI Subcommand Handlers (v6.0)."""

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

def cmd_mermaid_render(args: argparse.Namespace) -> int:
    try:
        try:
            from core.diagrams.legacy.mermaid import render_mermaid_to_png
        except (ImportError, ValueError):
            from core.diagrams.legacy.mermaid import render_mermaid_to_png
    except (ImportError, ValueError):
        from core.diagrams.legacy.mermaid import render_mermaid_to_png  # type: ignore

    spec_path = os.path.abspath(args.spec)
    if not os.path.isfile(spec_path):
        print(f"[ERROR] Mermaid spec JSON not found: {spec_path}", file=sys.stderr)
        return 1

    with open(spec_path, "r", encoding="utf-8") as f:
        spec = json.load(f)

    # CLI flag overrides
    if args.output:
        spec["output_path"] = args.output
    if args.inject:
        spec["inject_into"] = args.inject
    if args.theme:
        spec["theme_preset"] = args.theme
    if args.scale:
        spec["scale"] = args.scale

    base_dir = os.path.dirname(spec_path)
    t0 = time.time()
    try:
        result = render_mermaid_to_png(spec, base_dir=base_dir)
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    elapsed = time.time() - t0
    png_path = result["png_path"]
    w_cm = result["width_cm"]
    h_cm = result["height_cm"]
    w_px, h_px = result["dimensions_px"]
    f_size = result["file_size_bytes"]

    print(f"[OK] Diagram rendered: {png_path}  ({elapsed:.2f}s)")
    print(f"     Resolution: {w_px}x{h_px}px | Doc Layout: {w_cm}cm x {h_cm}cm | Size: {f_size} bytes")

    if result.get("injected"):
        print(f"[OK] Injected into DOCX: {result.get('docx_path')}")

    return 0

def cmd_plantuml_render(args: argparse.Namespace) -> int:
    try:
        try:
            from core.diagrams.legacy.plantuml import render_plantuml_to_png
        except (ImportError, ValueError):
            from core.diagrams.legacy.plantuml import render_plantuml_to_png
    except (ImportError, ValueError):
        from core.diagrams.legacy.plantuml import render_plantuml_to_png  # type: ignore

    spec_path = os.path.abspath(args.spec)
    if not os.path.isfile(spec_path):
        print(f"[ERROR] PlantUML spec JSON not found: {spec_path}", file=sys.stderr)
        return 1

    with open(spec_path, "r", encoding="utf-8") as f:
        spec = json.load(f)

    if args.output:
        spec["output_path"] = args.output
    if args.inject:
        spec["inject_into"] = args.inject
    if args.dpi:
        spec["dpi"] = args.dpi

    base_dir = os.path.dirname(spec_path)
    t0 = time.time()
    try:
        result = render_plantuml_to_png(spec, base_dir=base_dir)
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    elapsed = time.time() - t0
    png_path = result["png_path"]
    w_cm = result["width_cm"]
    h_cm = result["height_cm"]
    w_px, h_px = result["dimensions_px"]
    f_size = result["file_size_bytes"]

    print(f"[OK] PlantUML diagram rendered: {png_path}  ({elapsed:.2f}s)")
    print(f"     Resolution: {w_px}x{h_px}px | Doc Layout: {w_cm}cm x {h_cm}cm | Size: {f_size} bytes")

    if result.get("injected"):
        print(f"[OK] Injected into DOCX: {result.get('docx_path')}")

    return 0

def cmd_diagram_render(args: argparse.Namespace) -> int:
    spec_path = os.path.abspath(args.spec)
    if not os.path.isfile(spec_path):
        print(f"[ERROR] Spec file not found: {spec_path}", file=sys.stderr)
        return 1

    with open(spec_path, "r", encoding="utf-8") as f:
        spec = json.load(f)

    if args.output:
        spec["output_path"] = args.output
    if args.inject:
        spec["inject_into"] = args.inject

    engine = str(spec.get("engine", "mxgraph")).strip().lower()
    base_dir = os.path.dirname(spec_path)
    out_png = args.output or spec.get("output_path") or os.path.splitext(spec_path)[0] + ".png"
    out_png = os.path.abspath(out_png)
    spec["output_path"] = out_png

    t0 = time.time()
    try:
        if engine in ("mxgraph", "drawio"):
            try:
                from core.diagrams.mxgraph import render_diagram
            except (ImportError, ValueError):
                from core.diagrams.mxgraph import render_diagram  # type: ignore
            if args.scale is not None:
                spec["scale"] = args.scale
            result = render_diagram(spec, base_dir=base_dir)
        elif engine == "canvas":
            try:
                from core.diagrams.legacy.canvas import PrecisionDiagram
            except (ImportError, ValueError):
                from core.diagrams.legacy.canvas import PrecisionDiagram  # type: ignore
            scale = args.scale if args.scale is not None else spec.get("scale", 3)
            diag = PrecisionDiagram.from_spec(spec, base_dir=base_dir)
            result = diag.render_to_png(out_png, scale=scale)
        elif engine == "mermaid":
            try:
                from core.diagrams.legacy.mermaid import render_mermaid_to_png
            except (ImportError, ValueError):
                from core.diagrams.legacy.mermaid import render_mermaid_to_png  # type: ignore
            result = render_mermaid_to_png(spec, base_dir=base_dir)
        elif engine == "plantuml":
            try:
                from core.diagrams.legacy.plantuml import render_plantuml_to_png
            except (ImportError, ValueError):
                from core.diagrams.legacy.plantuml import render_plantuml_to_png  # type: ignore
            result = render_plantuml_to_png(spec, base_dir=base_dir)
        else:
            raise ValueError(f"Unknown diagram engine: '{engine}'. Supported: 'mxgraph', 'drawio', 'canvas', 'mermaid', 'plantuml'")
    except Exception as exc:
        print(f"[ERROR] Diagram rendering failed ({engine}): {exc}", file=sys.stderr)
        return 2

    elapsed = time.time() - t0
    w_px, h_px = result["dimensions_px"]
    f_size = result["file_size_bytes"]
    print(f"[OK] {engine.upper()} diagram rendered: {result['png_path']}  ({elapsed:.2f}s)")
    print(f"     Resolution: {w_px}x{h_px}px | Size: {f_size} bytes")

    # Windows Trap 4: Sau khi render ra result["png_path"] thành công:
    # Auto-inject vào Word nếu spec có inject_into và chưa được inject
    docx_target = spec.get("inject_into")
    if docx_target and not result.get("injected"):
        if not os.path.isabs(docx_target) and base_dir:
            docx_target = os.path.abspath(os.path.join(base_dir, docx_target))
        if os.path.exists(docx_target):
            try:
                from core.docx.writer import inject_diagram_into_docx
            except (ImportError, ValueError):
                from core.docx.writer import inject_diagram_into_docx  # type: ignore
            inject_diagram_into_docx(
                docx_path=docx_target,
                png_path=result["png_path"],
                heading=spec.get("target_heading"),
                placeholder=spec.get("placeholder"),
                caption=spec.get("caption_template") or spec.get("caption"),
                width_cm=spec.get("width_cm", 14.0),
                max_height_cm=spec.get("max_height_cm", 20.0),
            )
            print(f"[OK] Injected diagram into {docx_target}")
        else:
            print(f"[WARN] Target DOCX for injection not found: {docx_target}")
    elif result.get("injected"):
        print(f"[OK] Injected diagram into {docx_target}")

    return 0

def cmd_spec_render(args: argparse.Namespace) -> int:
    try:
        from core.diagrams.legacy.canvas import PrecisionDiagram
    except (ImportError, ValueError):
        from core.diagrams.legacy.canvas import PrecisionDiagram

    spec_path = os.path.abspath(args.spec)
    if not os.path.isfile(spec_path):
        print(f"[ERROR] Spec file not found: {spec_path}", file=sys.stderr)
        return 1

    with open(spec_path, "r", encoding="utf-8") as f:
        spec_dict = json.load(f)

    out_png = args.output or spec_dict.get("output_path") or os.path.splitext(spec_path)[0] + ".png"
    out_png = os.path.abspath(out_png)
    scale = args.scale if args.scale is not None else spec_dict.get("scale", 3)

    t0 = time.time()
    try:
        diag = PrecisionDiagram.from_spec(spec_dict)
        res = diag.render_to_png(out_png, scale=scale)
    except Exception as exc:
        print(f"[ERROR] Precision diagram rendering failed: {exc}", file=sys.stderr)
        return 2

    elapsed = time.time() - t0
    w_px, h_px = res["dimensions_px"]
    f_size = res["file_size_bytes"]
    ar = res["aspect_ratio"]

    print(f"[OK] Precision Diagram rendered: {res['png_path']}  ({elapsed:.2f}s)")
    print(f"     Resolution: {w_px}x{h_px}px | Aspect Ratio: {ar}:1 | Size: {f_size} bytes | Scale: {scale}x")
    return 0

def cmd_diagram_editor(args: argparse.Namespace) -> int:
    try:
        try:
            from core.diagrams.editor import DiagramEditorApp
        except (ImportError, ValueError):
            from diagram_editor import DiagramEditorApp
    except (ImportError, ValueError):
        from diagram_editor import DiagramEditorApp  # type: ignore
    app = DiagramEditorApp(spec_path=args.spec)
    app.run()
    return 0

def cmd_pptx_create(args: argparse.Namespace) -> int:
    try:
        from core.pptx.writer import write_pptx_from_spec
    except (ImportError, ValueError):
        from core.pptx.writer import write_pptx_from_spec  # type: ignore

    spec_raw = getattr(args, "spec_opt", None) or getattr(args, "spec", None)
    if not spec_raw:
        print("[ERROR] No slide spec JSON provided. Use --spec <file.json> or positional argument.", file=sys.stderr)
        return 1

    spec_path = os.path.abspath(spec_raw)
    if not os.path.isfile(spec_path):
        print(f"[ERROR] Slide spec JSON not found: {spec_path}", file=sys.stderr)
        return 1

    with open(spec_path, "r", encoding="utf-8") as f:
        spec = json.load(f)

    out_path = args.output or spec.get("output_path") or os.path.splitext(spec_path)[0] + ".pptx"
    out_path = os.path.abspath(out_path)

    tpl = args.template or spec.get("template")
    tpl_path = os.path.abspath(tpl) if tpl else None

    try:
        result = write_pptx_from_spec(
            spec=spec,
            output_path=out_path,
            theme_name=args.theme or spec.get("theme", "thesis_blue"),
            template_path=tpl_path,
        )
        print(f"[OK] PowerPoint presentation created: {result}")
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

def cmd_pptx_from_md(args: argparse.Namespace) -> int:
    try:
        try:
            from core.pptx.engine import compile_markdown_file_to_pptx
        except (ImportError, ValueError):
            from core.pptx.engine import compile_markdown_file_to_pptx
    except (ImportError, ValueError):
        from core.pptx.engine import compile_markdown_file_to_pptx  # type: ignore

    md_path = os.path.abspath(args.file)
    if not os.path.isfile(md_path):
        print(f"[ERROR] Markdown file not found: {md_path}", file=sys.stderr)
        return 1

    out_path = args.output or os.path.splitext(md_path)[0] + ".pptx"
    out_path = os.path.abspath(out_path)

    try:
        result = compile_markdown_file_to_pptx(
            md_file_path=md_path,
            output_pptx_path=out_path,
            theme_name=args.theme,
            template_path=os.path.abspath(args.template) if args.template else None,
        )
        print(f"[OK] Compiled Markdown slide deck to: {result}")
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

def cmd_docx_to_pptx(args: argparse.Namespace) -> int:
    try:
        try:
            from core.pptx.docx_to_pptx import convert_docx_to_pptx
        except (ImportError, ValueError):
            from core.pptx.docx_to_pptx import convert_docx_to_pptx
    except (ImportError, ValueError):
        from core.pptx.docx_to_pptx import convert_docx_to_pptx  # type: ignore

    docx_path = os.path.abspath(args.file)
    if not os.path.isfile(docx_path):
        print(f"[ERROR] Source DOCX not found: {docx_path}", file=sys.stderr)
        return 1

    try:
        pptx_res, spec_res = convert_docx_to_pptx(
            docx_path=docx_path,
            output_pptx=args.output,
            spec_out=args.spec_out,
            theme=args.theme,
            template_path=os.path.abspath(args.template) if args.template else None,
            deck_scope=getattr(args, "scope", "auto"),
        )
        print(f"[OK] Successfully synthesized presentation: {pptx_res}")
        return 0
    except Exception as exc:
        print(f"[ERROR] Failed to convert DOCX to PPTX: {exc}", file=sys.stderr)
        return 2

def cmd_pdf_to_pptx(args: argparse.Namespace) -> int:
    try:
        try:
            from core.pptx.docx_to_pptx import convert_pdf_to_pptx
        except (ImportError, ValueError):
            from core.pptx.docx_to_pptx import convert_pdf_to_pptx
    except (ImportError, ValueError):
        from core.pptx.docx_to_pptx import convert_pdf_to_pptx  # type: ignore

    pdf_path = os.path.abspath(args.file)
    if not os.path.isfile(pdf_path):
        print(f"[ERROR] Source PDF not found: {pdf_path}", file=sys.stderr)
        return 1

    try:
        pptx_res, spec_res = convert_pdf_to_pptx(
            pdf_path=pdf_path,
            output_pptx=args.output,
            spec_out=args.spec_out,
            theme=args.theme,
            template_path=os.path.abspath(args.template) if args.template else None,
            page_range=getattr(args, "pages", None),
            deck_scope=getattr(args, "scope", "auto"),
        )

        print(f"[OK] Successfully synthesized presentation from PDF: {pptx_res}")
        return 0
    except Exception as exc:
        print(f"[ERROR] Failed to convert PDF to PPTX: {exc}", file=sys.stderr)
        return 2

def cmd_pptx_insert_diagram(args: argparse.Namespace) -> int:
    try:
        try:
            from core.pptx.engine import insert_diagram_into_pptx
        except (ImportError, ValueError):
            from core.pptx.engine import insert_diagram_into_pptx
    except (ImportError, ValueError):
        from core.pptx.engine import insert_diagram_into_pptx  # type: ignore

    pptx_path = os.path.abspath(args.file)
    img_path = os.path.abspath(args.image)
    if not os.path.isfile(pptx_path):
        print(f"[ERROR] Target PPTX not found: {pptx_path}", file=sys.stderr)
        return 1
    if not os.path.isfile(img_path):
        print(f"[ERROR] Diagram image not found: {img_path}", file=sys.stderr)
        return 1

    out_path = os.path.abspath(args.output) if args.output else pptx_path

    try:
        result = insert_diagram_into_pptx(
            pptx_path=pptx_path,
            image_path=img_path,
            slide_index=args.slide,
            title=args.title,
            caption=args.caption,
            output_path=out_path,
            theme_name=args.theme,
        )
        print(f"[OK] Diagram successfully inserted into: {result}")
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

def cmd_pptx_inspect(args: argparse.Namespace) -> int:
    try:
        try:
            from core.pptx.reader import read_pptx_to_json, read_pptx
        except (ImportError, ValueError):
            from core.pptx.reader import read_pptx_to_json, read_pptx
    except (ImportError, ValueError):
        from core.pptx.reader import read_pptx_to_json, read_pptx  # type: ignore

    pptx_path = os.path.abspath(args.file)
    if not os.path.isfile(pptx_path):
        print(f"[ERROR] PPTX not found: {pptx_path}", file=sys.stderr)
        return 1

    try:
        if args.output:
            out_json = read_pptx_to_json(pptx_path, args.output)
            print(f"[OK] Presentation AST written to: {out_json}")
        else:
            ast = read_pptx(pptx_path)
            print(json.dumps(ast, indent=2, ensure_ascii=False))
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

def cmd_pptx_preview(args: argparse.Namespace) -> int:
    """Exports PowerPoint presentation slides to high-res PNG previews."""
    import tempfile
    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] Presentation file not found: {src}", file=sys.stderr)
        return 1

    out_dir = os.path.abspath(args.output_dir or os.path.join(os.path.dirname(src), "preview_slides"))
    os.makedirs(out_dir, exist_ok=True)

    slides_arg = getattr(args, "slides", "all") or "all"
    slides_arg = slides_arg.strip()
    dpi = getattr(args, "dpi", 150) or 150
    t0 = time.time()

    exported_files = []

    # 1. Native Windows PowerPoint COM automation (Pixel-perfect 1920x1080)
    if sys.platform == "win32":
        try:
            import win32com.client
            powerpoint = win32com.client.Dispatch("PowerPoint.Application")
            deck = powerpoint.Presentations.Open(src, WithWindow=False)
            total = deck.Slides.Count

            if slides_arg.lower() == "all":
                target_indices = list(range(1, total + 1))
            else:
                target_indices = [int(x.strip()) for x in slides_arg.split(",") if x.strip().isdigit()]

            for s_idx in target_indices:
                if 1 <= s_idx <= total:
                    out_png = os.path.join(out_dir, f"slide_{s_idx:02d}_preview.png")
                    deck.Slides(s_idx).Export(out_png, "PNG", 1920, 1080)
                    exported_files.append(out_png)

            deck.Close()
            powerpoint.Quit()
        except Exception as com_err:
            print(f"[WARN] PowerPoint COM export unavailable or encountered an error: {com_err}", file=sys.stderr)

    # 2. Headless LibreOffice / PyMuPDF fallback
    if not exported_files:
        try:
            import subprocess, pymupdf
            temp_pdf_dir = tempfile.mkdtemp()
            subprocess.run(
                ["soffice", "--headless", "--convert-to", "pdf", src, "--outdir", temp_pdf_dir],
                check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=60
            )
            pdf_name = os.path.splitext(os.path.basename(src))[0] + ".pdf"
            temp_pdf = os.path.join(temp_pdf_dir, pdf_name)
            if os.path.isfile(temp_pdf):
                doc = pymupdf.open(temp_pdf)
                total = len(doc)
                if slides_arg.lower() == "all":
                    target_indices = list(range(1, total + 1))
                else:
                    target_indices = [int(x.strip()) for x in slides_arg.split(",") if x.strip().isdigit()]

                for s_idx in target_indices:
                    if 1 <= s_idx <= total:
                        page = doc[s_idx - 1]
                        pix = page.get_pixmap(dpi=dpi)
                        out_png = os.path.join(out_dir, f"slide_{s_idx:02d}_preview.png")
                        pix.save(out_png)
                        exported_files.append(out_png)
                doc.close()
        except Exception as fb_err:
            print(f"[WARN] Headless fallback failed: {fb_err}", file=sys.stderr)

    elapsed = time.time() - t0
    if exported_files:
        print(f"[OK] Exported {len(exported_files)} slide previews to: {out_dir}  ({elapsed:.2f}s)")
        for f in exported_files[:5]:
            print(f"     - {os.path.basename(f)}")
        if len(exported_files) > 5:
            print(f"     ... and {len(exported_files) - 5} more.")
        return 0
    else:
        print("[ERROR] Could not export previews. Ensure Microsoft PowerPoint (Windows) or LibreOffice is installed.", file=sys.stderr)
        return 2

def cmd_felo_generate(args: argparse.Namespace) -> int:
    skill_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".agents", "skills", "felo-slides", "scripts")
    if not os.path.isdir(skill_dir):
        skill_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "skills", "felo-slides", "scripts")

    adapter_path = os.path.join(skill_dir, "felo_adapter.py")
    if not os.path.isfile(adapter_path):
        print(f"[ERROR] Felo adapter not found at: {adapter_path}", file=sys.stderr)
        return 1

    sys.path.insert(0, skill_dir)
    try:
        import felo_adapter  # type: ignore
        res = felo_adapter.run_felo_ppt_task(
            query=args.query,
            file_path=args.file,
            theme_id=args.theme,
            task_id=args.task_id,
        )
        print("\n=== FELO PRESENTATION GENERATION RESULT ===")
        print(json.dumps(res, indent=2, ensure_ascii=False))
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2
