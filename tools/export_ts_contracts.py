#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tools/export_ts_contracts.py — Synchronizes `core/contracts.py` -> `src/types/api.ts`.

Usage:
  python tools/export_ts_contracts.py          # Write updated `src/types/api.ts`
  python tools/export_ts_contracts.py --check  # Verify zero schema drift (exit 0 if clean, 1 if drifted)
"""

from __future__ import annotations

import argparse
import os
from pathlib import Path
import sys

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from core.contracts import AUTO_GEN_HEADER, render_typescript_contracts
from core.utils.runtime import configure_utf8_stdio


def get_target_ts_path(workspace_root: str = BASE_DIR) -> Path:
    return Path(workspace_root) / "src" / "types" / "api.ts"


def check_contracts_sync(workspace_root: str = BASE_DIR) -> tuple[bool, str]:
    target = get_target_ts_path(workspace_root)
    expected = render_typescript_contracts().replace("\r\n", "\n")
    if not target.is_file():
        return False, f"Missing target TypeScript contracts file: {target}"
    actual = target.read_text(encoding="utf-8").replace("\r\n", "\n")
    if not actual.startswith(AUTO_GEN_HEADER):
        return False, f"{target.as_posix()} is missing header '{AUTO_GEN_HEADER}'."
    if actual != expected:
        return (
            False,
            f"TypeScript contract drift detected in {target.as_posix()}. Run `python tools/export_ts_contracts.py`.",
        )
    return True, "Python <-> TypeScript contracts are 100% synchronized."


def write_contracts(workspace_root: str = BASE_DIR) -> Path:
    target = get_target_ts_path(workspace_root)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(render_typescript_contracts(), encoding="utf-8", newline="\n")
    return target


def main(argv: list[str] | None = None) -> int:
    configure_utf8_stdio()
    parser = argparse.ArgumentParser(description="Export Python contracts to TypeScript interfaces")
    parser.add_argument("--check", action="store_true", help="Check whether src/types/api.ts matches core/contracts.py")
    args = parser.parse_args(argv)

    if args.check:
        ok, msg = check_contracts_sync(BASE_DIR)
        if ok:
            print(f"[OK] {msg}")
            return 0
        print(f"[FAIL] {msg}", file=sys.stderr)
        return 1

    out_path = write_contracts(BASE_DIR)
    print(f"[OK] Exported TypeScript contracts -> {out_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
