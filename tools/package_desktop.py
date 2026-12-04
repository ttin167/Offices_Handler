#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tools/package_desktop.py — Portable Desktop Application Packager (v6.0).

Packages Antigravity Pure Office Studio into a clean, self-contained Portable
release folder under `deliverables/AntigravityOfficeStudio-Portable-v<ver>/`
containing:
  - Compiled Vite frontend bundle (`dist/`)
  - Modular Python engine & runtime (`core/`, `server/`, `cli/`, `ui/`, entrypoints)
  - 1-click launchers (`Launch_Antigravity_Studio.bat`, `launch_studio.sh`)
  - Optional `.zip` distribution archive (`--zip`)

Supports `--dry-run` and `--json` for fast CI & pytest verification without
requiring remote Python downloads.
"""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import shutil
import sys
from typing import Any, Dict, List

if sys.platform == "win32":
    try:
        if hasattr(sys.stdout, "reconfigure"):
            getattr(sys.stdout, "reconfigure")(encoding="utf-8", errors="replace")
    except Exception:
        pass

BASE_DIR = Path(__file__).resolve().parent.parent

RUNTIME_DIRS = ("core", "server", "cli", "ui", "dist", "assets")
RUNTIME_FILES = (
    "main.py",
    "ai_tools_cli.py",
    "web_api_server.py",
    "mcp_server.py",
    "requirements.txt",
    "VERSION",
    "README.md",
    "ARCHITECTURE.md",
)
SKIP_PATTERNS = shutil.ignore_patterns(
    "__pycache__",
    "*.pyc",
    "*.pyo",
    ".pytest_cache",
    "*.db",
    "*.db-wal",
    "*.db-shm",
    ".web_uploads",
    ".web_outputs",
)


def read_app_version(root: Path = BASE_DIR) -> str:
    ver_file = root / "VERSION"
    if ver_file.is_file():
        return ver_file.read_text(encoding="utf-8").strip() or "6.0.0"
    pkg_file = root / "package.json"
    if pkg_file.is_file():
        try:
            data = json.loads(pkg_file.read_text(encoding="utf-8"))
            return str(data.get("version") or "6.0.0")
        except Exception:
            pass
    return "6.0.0"


def _write_launchers(bundle_dir: Path, version: str) -> List[str]:
    bat_content = (
        "@echo off\r\n"
        f"title Antigravity Pure Office Studio v{version}\r\n"
        "cd /d \"%~dp0\"\r\n"
        "if exist \"python\\python.exe\" (\r\n"
        "  \"python\\python.exe\" main.py\r\n"
        ") else (\r\n"
        "  python main.py\r\n"
        ")\r\n"
    )
    sh_content = (
        "#!/usr/bin/env bash\n"
        "set -euo pipefail\n"
        "cd \"$(dirname \"$0\")\"\n"
        "python3 main.py\n"
    )
    bat_path = bundle_dir / "Launch_Antigravity_Studio.bat"
    sh_path = bundle_dir / "launch_studio.sh"
    bat_path.write_text(bat_content, encoding="utf-8")
    sh_path.write_text(sh_content, encoding="utf-8")
    return [bat_path.name, sh_path.name]


def build_portable_package(
    *,
    root: Path = BASE_DIR,
    output_root: Path | None = None,
    make_zip: bool = False,
    dry_run: bool = False,
) -> Dict[str, Any]:
    version = read_app_version(root)
    target_parent = output_root or (root / "deliverables")
    bundle_name = f"AntigravityOfficeStudio-Portable-v{version}"
    bundle_dir = target_parent / bundle_name

    included_dirs = [d for d in RUNTIME_DIRS if (root / d).is_dir()]
    included_files = [f for f in RUNTIME_FILES if (root / f).is_file()]
    dist_ready = (root / "dist" / "index.html").is_file()

    if dry_run:
        return {
            "success": True,
            "mode": "dry_run",
            "version": version,
            "bundle_name": bundle_name,
            "bundle_dir": str(bundle_dir),
            "dist_ready": dist_ready,
            "included_dirs": included_dirs,
            "included_files": included_files,
            "zip_requested": make_zip,
        }

    if bundle_dir.exists():
        shutil.rmtree(bundle_dir)
    bundle_dir.mkdir(parents=True, exist_ok=True)

    for rel_dir in included_dirs:
        src_dir = root / rel_dir
        dst_dir = bundle_dir / rel_dir
        shutil.copytree(src_dir, dst_dir, ignore=SKIP_PATTERNS)

    for rel_file in included_files:
        shutil.copy2(root / rel_file, bundle_dir / rel_file)

    launchers = _write_launchers(bundle_dir, version)

    zip_path_str: str | None = None
    if make_zip:
        archive = shutil.make_archive(
            str(target_parent / bundle_name),
            "zip",
            root_dir=str(target_parent),
            base_dir=bundle_name,
        )
        zip_path_str = archive

    return {
        "success": True,
        "mode": "built",
        "version": version,
        "bundle_name": bundle_name,
        "bundle_dir": str(bundle_dir),
        "dist_ready": dist_ready,
        "included_dirs": included_dirs,
        "included_files": included_files,
        "launchers": launchers,
        "zip_path": zip_path_str,
    }


def main(argv: List[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Package Antigravity Pure Office Studio Portable Desktop Bundle")
    parser.add_argument("--out", default=None, help="Output directory (defaults to deliverables/)")
    parser.add_argument("--zip", action="store_true", help="Also generate a .zip archive alongside the folder")
    parser.add_argument("--dry-run", action="store_true", help="Validate bundle layout without copying files")
    parser.add_argument("--json", action="store_true", help="Print JSON summary")
    args = parser.parse_args(argv)

    out_path = Path(args.out).resolve() if args.out else None
    result = build_portable_package(
        root=BASE_DIR,
        output_root=out_path,
        make_zip=args.zip,
        dry_run=args.dry_run,
    )
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(f"Portable package ({result['mode']}): {result['bundle_dir']}")
        print(f"Included dirs: {', '.join(result['included_dirs'])}")
        if result.get("zip_path"):
            print(f"Archive: {result['zip_path']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
