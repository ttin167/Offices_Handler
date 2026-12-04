#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tools/validate_project.py — Unified Project Validation & Quality Gate Runner.

Aggregates all repository health, architecture, build, and test gates into one
deterministic CLI command (`python tools/validate_project.py` / `ai_tools_cli.py validate-project`):
  1. python_static : AST syntax scan, core/ layer-isolation audit, smoke imports, optional pyright/ruff
  2. env_doctor    : EnvironmentDoctor dependency & runtime checks (critical=FAIL, degraded=WARN)
  3. version_sync  : ERR_VER_001 via tools/bump_version.py --check
  4. docs_sync     : ERR_DOC_SYNC_001 via tools/sync_core_docs.py --check
  5. frontend      : TypeScript typecheck (`npm run typecheck`) + Vite build (`npm run build`)
  6. pytest        : Automated backend & integration suite (`python -m pytest`)
  7. playwright_e2e: Optional browser E2E suite (`npm run test:e2e`, enabled with `--e2e`)
"""

from __future__ import annotations

import argparse
import ast
from dataclasses import asdict, dataclass, field
import importlib.util
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import time
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

if sys.platform == "win32":
    try:
        if hasattr(sys.stdout, "reconfigure"):
            getattr(sys.stdout, "reconfigure")(encoding="utf-8", errors="replace")
        if hasattr(sys.stderr, "reconfigure"):
            getattr(sys.stderr, "reconfigure")(encoding="utf-8", errors="replace")
    except Exception:
        pass

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

DEFAULT_PYTHON_SCAN_DIRS: Tuple[str, ...] = ("core", "server", "cli", "ui", "tools", "tests")
DEFAULT_ROOT_ENTRYPOINTS: Tuple[str, ...] = (
    "__init__.py",
    "main.py",
    "ai_tools_cli.py",
    "web_api_server.py",
    "mcp_server.py",
    "spec_diagram_engine.py",
    "diagram_editor.py",
)
SKIP_DIR_NAMES: frozenset[str] = frozenset({
    ".git",
    ".svn",
    "node_modules",
    ".venv",
    "venv",
    "env",
    "dist",
    "__pycache__",
    ".pytest_cache",
    "legacy_engines",
    "scratch",
    "deliverables",
    "test-results",
    ".web_uploads",
    ".web_outputs",
    ".web_templates",
})
FORBIDDEN_CORE_IMPORTS: frozenset[str] = frozenset({"server", "cli", "ui"})
SMOKE_IMPORT_MODULES: Tuple[str, ...] = (
    "core.env_doctor",
    "core.converter.engine",
    "server.app",
    "server.mcp_server",
    "cli.ai_tools",
    "ui.webview_launcher",
)
ALL_GATES: Tuple[str, ...] = (
    "python_static",
    "env_doctor",
    "version_sync",
    "docs_sync",
    "frontend",
    "pytest",
    "playwright_e2e",
)


@dataclass
class GateResult:
    """Structured outcome for a single project validation gate."""

    name: str
    status: str  # PASS | WARN | FAIL | SKIP
    elapsed_sec: float
    summary: str
    details: List[str] = field(default_factory=list)
    output: str = ""
    command: Optional[str] = None
    exit_code: Optional[int] = None


@dataclass
class ValidationReport:
    """Aggregated validation report across all selected project gates."""

    workspace_root: str
    mode: str
    overall_status: str  # PASS | WARN | FAIL
    exit_code: int
    elapsed_sec: float
    passed_count: int
    warned_count: int
    failed_count: int
    skipped_count: int
    gates: List[GateResult] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        """Serialize validation report into JSON-compatible dictionary."""
        return {
            "workspace_root": self.workspace_root,
            "mode": self.mode,
            "overall_status": self.overall_status,
            "exit_code": self.exit_code,
            "elapsed_sec": self.elapsed_sec,
            "summary": {
                "passed": self.passed_count,
                "warned": self.warned_count,
                "failed": self.failed_count,
                "skipped": self.skipped_count,
                "total": len(self.gates),
            },
            "gates": [asdict(g) for g in self.gates],
        }


def _trim_output(text: str, max_lines: int = 80, max_chars: int = 6000) -> str:
    """Trim verbose tool stdout/stderr while preserving trailing failure details."""
    clean = (text or "").strip()
    if not clean:
        return ""
    lines = clean.splitlines()
    if len(lines) > max_lines:
        lines = lines[:15] + [f"... ({len(lines) - max_lines} lines omitted) ..."] + lines[-(max_lines - 15):]
    joined = "\n".join(lines)
    if len(joined) > max_chars:
        return joined[:1200] + "\n... (truncated) ...\n" + joined[-(max_chars - 1200):]
    return joined


def _resolve_npm_executable() -> Optional[str]:
    """Resolve npm executable safely across Windows and POSIX without shell=True."""
    if sys.platform == "win32":
        return shutil.which("npm.cmd") or shutil.which("npm")
    return shutil.which("npm")


def _run_subprocess(
    cmd: Sequence[str],
    cwd: str,
    timeout: int,
    extra_env: Optional[Dict[str, str]] = None,
) -> Tuple[int, str, bool]:
    """Execute a command safely and return (exit_code, combined_output, timed_out)."""
    env = os.environ.copy()
    env.setdefault("PYTHONIOENCODING", "utf-8")
    env.setdefault("PYTHONUTF8", "1")
    if extra_env:
        env.update(extra_env)

    try:
        proc = subprocess.run(
            list(cmd),
            cwd=cwd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            env=env,
        )
        combined = "\n".join(part for part in (proc.stdout, proc.stderr) if part and part.strip())
        return proc.returncode, combined.strip(), False
    except subprocess.TimeoutExpired as exc:
        out_parts = []
        for chunk in (exc.stdout, exc.stderr):
            if isinstance(chunk, bytes):
                out_parts.append(chunk.decode("utf-8", errors="replace"))
            elif isinstance(chunk, str) and chunk.strip():
                out_parts.append(chunk)
        return 124, ("\n".join(out_parts) + f"\n[TIMEOUT] Exceeded {timeout}s limit.").strip(), True
    except OSError as exc:
        return 127, f"[OS_ERROR] Failed to launch {' '.join(cmd)}: {exc}", False


def collect_python_files(workspace_root: str) -> List[Path]:
    """Collect project Python source files from canonical directories and root entrypoints."""
    root_path = Path(workspace_root)
    files: List[Path] = []

    for entry in DEFAULT_ROOT_ENTRYPOINTS:
        fp = root_path / entry
        if fp.is_file():
            files.append(fp)

    for rel_dir in DEFAULT_PYTHON_SCAN_DIRS:
        base_dir = root_path / rel_dir
        if not base_dir.is_dir():
            continue
        for current_root, dirs, filenames in os.walk(base_dir):
            dirs[:] = sorted(d for d in dirs if d not in SKIP_DIR_NAMES)
            for name in sorted(filenames):
                if name.endswith(".py"):
                    files.append(Path(current_root) / name)

    return files


def _is_type_checking_guard(node: ast.If) -> bool:
    """Return True if an ast.If node checks TYPE_CHECKING."""
    test = node.test
    if isinstance(test, ast.Name) and test.id == "TYPE_CHECKING":
        return True
    if isinstance(test, ast.Attribute) and test.attr == "TYPE_CHECKING":
        return True
    return False


def _find_forbidden_core_imports(tree: ast.AST, rel_path: str) -> List[str]:
    """Inspect AST for runtime imports of server/, cli/, or ui/ inside core/."""
    violations: List[str] = []

    def _visit(node: ast.AST, in_type_checking: bool) -> None:
        if isinstance(node, ast.If):
            guard = in_type_checking or _is_type_checking_guard(node)
            for stmt in node.body:
                _visit(stmt, guard)
            for stmt in node.orelse:
                _visit(stmt, in_type_checking)
            return

        if not in_type_checking:
            if isinstance(node, ast.Import):
                for alias in node.names:
                    top_pkg = alias.name.split(".", 1)[0]
                    if top_pkg in FORBIDDEN_CORE_IMPORTS:
                        violations.append(f"{rel_path}:{node.lineno} imports '{alias.name}'")
            elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
                top_pkg = node.module.split(".", 1)[0]
                if top_pkg in FORBIDDEN_CORE_IMPORTS:
                    violations.append(f"{rel_path}:{node.lineno} imports from '{node.module}'")

        for child in ast.iter_child_nodes(node):
            if not isinstance(child, ast.If):
                _visit(child, in_type_checking)

    _visit(tree, False)
    return violations


def audit_python_ast_and_layers(workspace_root: str) -> Dict[str, Any]:
    """Parse all project Python files and verify syntax + ARCHITECTURE.md core/ layer isolation."""
    root_path = Path(workspace_root).resolve()
    py_files = collect_python_files(workspace_root)
    syntax_errors: List[str] = []
    layer_violations: List[str] = []

    for fp in py_files:
        try:
            rel_path = fp.resolve().relative_to(root_path).as_posix()
        except ValueError:
            rel_path = str(fp)

        try:
            source = fp.read_text(encoding="utf-8-sig")
            tree = ast.parse(source, filename=rel_path)
        except SyntaxError as exc:
            syntax_errors.append(f"{rel_path}:{exc.lineno or 0}: {exc.msg}")
            continue
        except (OSError, UnicodeDecodeError) as exc:
            syntax_errors.append(f"{rel_path}: {exc}")
            continue

        if rel_path.startswith("core/"):
            layer_violations.extend(_find_forbidden_core_imports(tree, rel_path))

    return {
        "files_scanned": len(py_files),
        "syntax_errors": syntax_errors,
        "layer_violations": layer_violations,
    }


def _run_optional_python_linter(workspace_root: str, timeout: int) -> Tuple[List[str], List[str]]:
    """Run pyright or ruff automatically if installed in the environment."""
    notes: List[str] = []
    failures: List[str] = []

    pyright_bin = shutil.which("pyright")
    if pyright_bin:
        rc, out, _ = _run_subprocess([pyright_bin], cwd=workspace_root, timeout=timeout)
        if rc == 0:
            notes.append("pyright: passed (0 errors)")
        else:
            failures.append(f"pyright failed (exit {rc}):\n{_trim_output(out, max_lines=30)}")
    else:
        notes.append("pyright: not installed (skipped)")

    ruff_bin = shutil.which("ruff")
    if ruff_bin:
        rc, out, _ = _run_subprocess([ruff_bin, "check", "."], cwd=workspace_root, timeout=timeout)
        if rc == 0:
            notes.append("ruff: passed (0 issues)")
        else:
            failures.append(f"ruff check failed (exit {rc}):\n{_trim_output(out, max_lines=30)}")
    else:
        notes.append("ruff: not installed (skipped)")

    return notes, failures


_INTERNAL_PARITY_SCRIPT = r"""
import ast, importlib, inspect, pathlib, sys
sys.path.insert(0, ".")
errors = []
for root_dir in ("core", "server", "cli", "ui", "tools"):
    rpath = pathlib.Path(root_dir)
    if not rpath.is_dir():
        continue
    for p in sorted(rpath.rglob("*.py")):
        tree = ast.parse(p.read_text(encoding="utf-8-sig", errors="ignore"))
        def visit_imp(node, in_try=False):
            if isinstance(node, ast.Try):
                has_imp_h = any(
                    h.type is None or (isinstance(h.type, ast.Name) and h.type.id in ("ImportError", "ModuleNotFoundError", "Exception"))
                    or (isinstance(h.type, ast.Tuple) and any(isinstance(e, ast.Name) and e.id in ("ImportError", "ModuleNotFoundError", "Exception") for e in h.type.elts))
                    for h in node.handlers
                )
                for b in node.body: visit_imp(b, in_try or has_imp_h)
                for h in node.handlers: visit_imp(h, in_try)
                for o in node.orelse: visit_imp(o, in_try)
                for f in node.finalbody: visit_imp(f, in_try)
                return
            if not in_try and isinstance(node, ast.ImportFrom) and node.module:
                tmod = node.module
                if node.level > 0:
                    parts = list(p.parts[:-1])
                    up = node.level - 1
                    base = parts[: len(parts) - up] if up < len(parts) else []
                    tmod = ".".join(base + ([node.module] if node.module else []))
                if tmod.split(".")[0] in ("core", "server", "cli", "ui", "tools"):
                    try:
                        mod = importlib.import_module(tmod)
                        for al in node.names:
                            if al.name != "*" and not hasattr(mod, al.name):
                                errors.append(f"BAD_ATTR {p.as_posix()}:{node.lineno} -> {tmod}.{al.name}")
                    except Exception as exc:
                        errors.append(f"BAD_MOD {p.as_posix()}:{node.lineno} -> {tmod}: {exc}")
            for ch in ast.iter_child_nodes(node):
                if not isinstance(ch, ast.Try):
                    visit_imp(ch, in_try)
        visit_imp(tree, False)

        # Verify keyword arguments against resolved internal function signatures
        def scan_calls(stmts, scope_map):
            lmap = dict(scope_map)
            for node in stmts:
                if isinstance(node, ast.ImportFrom) and node.module and node.level == 0 and node.module.startswith(("core.", "server.", "cli.", "ui.")):
                    try:
                        mod = importlib.import_module(node.module)
                        for al in node.names:
                            obj = getattr(mod, al.name, None)
                            if obj is not None:
                                lmap[al.asname or al.name] = (f"{node.module}.{al.name}", obj)
                    except Exception:
                        pass
                elif isinstance(node, ast.FunctionDef): scan_calls(node.body, lmap)
                elif isinstance(node, ast.If):
                    scan_calls(node.body, lmap); scan_calls(node.orelse, lmap)
                elif isinstance(node, ast.Try):
                    scan_calls(node.body, lmap); scan_calls(node.orelse, lmap); scan_calls(node.finalbody, lmap)
                    for h in node.handlers: scan_calls(h.body, lmap)
                elif isinstance(node, ast.With): scan_calls(node.body, lmap)
                for sub in ast.walk(node):
                    if isinstance(sub, ast.Call) and isinstance(sub.func, ast.Name) and sub.func.id in lmap:
                        fn_name, fn_obj = lmap[sub.func.id]
                        if callable(fn_obj) and not inspect.isclass(fn_obj):
                            try:
                                sig = inspect.signature(fn_obj)
                            except (TypeError, ValueError):
                                continue
                            has_vk = any(prm.kind == inspect.Parameter.VAR_KEYWORD for prm in sig.parameters.values())
                            if not has_vk:
                                valid_kw = {n for n, prm in sig.parameters.items() if prm.kind in (inspect.Parameter.POSITIONAL_OR_KEYWORD, inspect.Parameter.KEYWORD_ONLY)}
                                for kw in sub.keywords:
                                    if kw.arg is not None and kw.arg not in valid_kw:
                                        errors.append(f"BAD_KWARG {p.as_posix()}:{sub.lineno} -> {fn_name}(..., {kw.arg}=...)")
        scan_calls(tree.body, {})

for e in sorted(set(errors)):
    print(e)
sys.exit(1 if errors else 0)
"""


def _audit_internal_imports_and_signatures(workspace_root: str, timeout: int) -> Tuple[int, str]:
    """Run internal lazy-import and kwarg-signature parity audit inside isolated subprocess."""
    if not os.path.isdir(os.path.join(workspace_root, "core")) or not os.path.isdir(os.path.join(workspace_root, "server")):
        return 0, "skipped (synthetic workspace)"
    return _run_subprocess(
        [sys.executable, "-c", _INTERNAL_PARITY_SCRIPT],
        cwd=workspace_root,
        timeout=min(timeout, 60),
        extra_env={"PYTHONPATH": workspace_root},
    )[:2]


def gate_python_static(workspace_root: str, timeout: int = 120) -> GateResult:
    """Gate 1: Python AST syntax check, core/ layer isolation, internal import/kwarg parity, smoke imports, optional linters."""
    t0 = time.time()
    ast_audit = audit_python_ast_and_layers(workspace_root)
    syntax_errors: List[str] = ast_audit["syntax_errors"]
    layer_violations: List[str] = ast_audit["layer_violations"]

    smoke_code = "; ".join(f"import {mod}" for mod in SMOKE_IMPORT_MODULES)
    smoke_rc, smoke_out, _ = _run_subprocess(
        [sys.executable, "-c", smoke_code],
        cwd=workspace_root,
        timeout=min(timeout, 60),
        extra_env={"PYTHONPATH": workspace_root},
    )
    parity_rc, parity_out = _audit_internal_imports_and_signatures(workspace_root, timeout=timeout)
    linter_notes, linter_failures = _run_optional_python_linter(workspace_root, timeout=timeout)

    details: List[str] = [f"Scanned {ast_audit['files_scanned']} Python file(s) via AST."]
    details.extend(f"[SYNTAX] {err}" for err in syntax_errors)
    details.extend(f"[LAYER] {err}" for err in layer_violations)
    if smoke_rc != 0:
        details.append(f"[IMPORT] Smoke import failed (exit {smoke_rc}): {_trim_output(smoke_out, max_lines=20)}")
    else:
        details.append(f"Smoke imports passed ({len(SMOKE_IMPORT_MODULES)} entry modules).")
    if parity_rc != 0:
        details.append(f"[PARITY] Internal import/kwarg mismatch:\n{_trim_output(parity_out, max_lines=20)}")
    else:
        details.append("Internal import & kwarg-signature parity passed.")
    details.extend(linter_notes)
    details.extend(linter_failures)

    has_failure = bool(syntax_errors or layer_violations or smoke_rc != 0 or parity_rc != 0 or linter_failures)
    elapsed = round(time.time() - t0, 3)

    if has_failure:
        summary = (
            f"Python static check failed: {len(syntax_errors)} syntax, "
            f"{len(layer_violations)} layer, smoke_rc={smoke_rc}"
        )
        return GateResult(
            name="python_static",
            status="FAIL",
            elapsed_sec=elapsed,
            summary=summary,
            details=details,
            output=_trim_output(smoke_out),
            exit_code=1,
        )

    return GateResult(
        name="python_static",
        status="PASS",
        elapsed_sec=elapsed,
        summary=f"AST syntax & core/ layer isolation passed ({ast_audit['files_scanned']} files)",
        details=details,
        exit_code=0,
    )


def gate_env_doctor(workspace_root: str, strict_env: bool = False) -> GateResult:
    """Gate 2: EnvironmentDoctor diagnostics (critical=FAIL, degraded=WARN unless strict_env)."""
    t0 = time.time()
    try:
        from core.env_doctor import EnvironmentDoctor
        report = EnvironmentDoctor(workspace_root=workspace_root).run_diagnostics()
    except Exception as exc:
        return GateResult(
            name="env_doctor",
            status="FAIL",
            elapsed_sec=round(time.time() - t0, 3),
            summary=f"EnvironmentDoctor crashed: {exc}",
            details=[str(exc)],
            exit_code=1,
        )

    raw_status = str(report.get("status", "critical"))
    issues = list(report.get("issues") or [])
    recommendations = list(report.get("recommendations") or [])
    details = [f"status={raw_status}"] + issues + [f"Tip: {r}" for r in recommendations]

    if raw_status == "critical":
        status = "FAIL"
        exit_code = 1
    elif raw_status == "degraded":
        status = "FAIL" if strict_env else "WARN"
        exit_code = 1 if strict_env else 0
    else:
        status = "PASS"
        exit_code = 0

    summary = f"Environment status: {raw_status.upper()} ({len(issues)} issue(s))"
    return GateResult(
        name="env_doctor",
        status=status,
        elapsed_sec=round(time.time() - t0, 3),
        summary=summary,
        details=details,
        exit_code=exit_code,
    )


def _run_subprocess_gate(
    name: str,
    cmd: Sequence[str],
    workspace_root: str,
    timeout: int,
    pass_summary: str,
    fail_summary: str,
) -> GateResult:
    """Execute a CLI command as a validation gate and wrap output into GateResult."""
    t0 = time.time()
    cmd_str = " ".join(cmd)
    rc, output, timed_out = _run_subprocess(cmd, cwd=workspace_root, timeout=timeout)
    elapsed = round(time.time() - t0, 3)

    if rc == 0:
        return GateResult(
            name=name,
            status="PASS",
            elapsed_sec=elapsed,
            summary=pass_summary,
            output=_trim_output(output),
            command=cmd_str,
            exit_code=0,
        )

    reason = f"{fail_summary} (timed out after {timeout}s)" if timed_out else f"{fail_summary} (exit {rc})"
    trimmed = _trim_output(output)
    details = [line for line in trimmed.splitlines() if line.strip()][-10:] if trimmed else [reason]
    return GateResult(
        name=name,
        status="FAIL",
        elapsed_sec=elapsed,
        summary=reason,
        details=details,
        output=trimmed,
        command=cmd_str,
        exit_code=rc,
    )


def gate_version_sync(workspace_root: str, timeout: int = 60) -> GateResult:
    """Gate 3: Audit ERR_VER_001 version & root rules consistency."""
    return _run_subprocess_gate(
        name="version_sync",
        cmd=[sys.executable, "tools/bump_version.py", "--check"],
        workspace_root=workspace_root,
        timeout=timeout,
        pass_summary="Version & root rules consistency passed (ERR_VER_001)",
        fail_summary="Version / root rules desync detected (ERR_VER_001)",
    )


def gate_docs_sync(workspace_root: str, timeout: int = 60) -> GateResult:
    """Gate 4: Audit ERR_DOC_SYNC_001 Core Docs Triad timestamps & semantic parity."""
    return _run_subprocess_gate(
        name="docs_sync",
        cmd=[sys.executable, "tools/sync_core_docs.py", "--check"],
        workspace_root=workspace_root,
        timeout=timeout,
        pass_summary="Core Docs Triad & semantic parity passed (ERR_DOC_SYNC_001)",
        fail_summary="Core Docs Triad out of sync or semantic mismatch (ERR_DOC_SYNC_001)",
    )


def gate_frontend(workspace_root: str, quick: bool = False, timeout: int = 300) -> GateResult:
    """Gate 5: TypeScript `tsc --noEmit` and Vite production build (skipped in quick mode)."""
    t0 = time.time()
    npm_bin = _resolve_npm_executable()
    if not npm_bin:
        return GateResult(
            name="frontend",
            status="FAIL",
            elapsed_sec=round(time.time() - t0, 3),
            summary="npm executable not found in PATH",
            details=["Install Node.js / npm to run frontend typecheck and build."],
            exit_code=127,
        )

    details: List[str] = []
    outputs: List[str] = []

    contracts_script = os.path.join(workspace_root, "tools", "export_ts_contracts.py")
    if os.path.isfile(contracts_script):
        ct_rc, ct_out, _ = _run_subprocess(
            [sys.executable, contracts_script, "--check"],
            cwd=workspace_root,
            timeout=min(timeout, 30),
        )
        if ct_out:
            outputs.append(f"[contracts]\n{ct_out}")
        if ct_rc != 0:
            trimmed = _trim_output("\n\n".join(outputs))
            return GateResult(
                name="frontend",
                status="FAIL",
                elapsed_sec=round(time.time() - t0, 3),
                summary=f"Python <-> TypeScript contract drift (exit {ct_rc})",
                details=[line for line in trimmed.splitlines() if line.strip()][-10:],
                output=trimmed,
                command=f"{sys.executable} tools/export_ts_contracts.py --check",
                exit_code=ct_rc,
            )
        details.append("tools/export_ts_contracts.py --check: passed")

    tc_rc, tc_out, tc_timeout = _run_subprocess([npm_bin, "run", "typecheck"], cwd=workspace_root, timeout=timeout)
    if tc_out:
        outputs.append(f"[typecheck]\n{tc_out}")
    if tc_rc != 0:
        reason = f"TypeScript typecheck failed ({'timeout' if tc_timeout else f'exit {tc_rc}'})"
        trimmed = _trim_output("\n\n".join(outputs))
        return GateResult(
            name="frontend",
            status="FAIL",
            elapsed_sec=round(time.time() - t0, 3),
            summary=reason,
            details=[line for line in trimmed.splitlines() if line.strip()][-10:],
            output=trimmed,
            command=f"{npm_bin} run typecheck",
            exit_code=tc_rc,
        )
    details.append("npm run typecheck (tsc --noEmit): passed")

    if not quick:
        unit_rc, unit_out, unit_timeout = _run_subprocess([npm_bin, "run", "test:unit"], cwd=workspace_root, timeout=timeout)
        if unit_out:
            outputs.append(f"[test:unit]\n{unit_out}")
        if unit_rc != 0:
            reason = f"Frontend unit tests failed ({'timeout' if unit_timeout else f'exit {unit_rc}'})"
            trimmed = _trim_output("\n\n".join(outputs))
            return GateResult(
                name="frontend",
                status="FAIL",
                elapsed_sec=round(time.time() - t0, 3),
                summary=reason,
                details=[line for line in trimmed.splitlines() if line.strip()][-10:],
                output=trimmed,
                command=f"{npm_bin} run test:unit",
                exit_code=unit_rc,
            )
        details.append("npm run test:unit (vitest run): passed")

    if quick:
        details.append("npm run build (vite build): skipped (--quick)")
        return GateResult(
            name="frontend",
            status="PASS",
            elapsed_sec=round(time.time() - t0, 3),
            summary="Frontend typecheck passed (vite build skipped in --quick)",
            details=details,
            output=_trim_output("\n\n".join(outputs)),
            command=f"{npm_bin} run typecheck",
            exit_code=0,
        )

    bd_rc, bd_out, bd_timeout = _run_subprocess([npm_bin, "run", "build"], cwd=workspace_root, timeout=timeout)
    if bd_out:
        outputs.append(f"[build]\n{bd_out}")
    if bd_rc != 0:
        reason = f"Vite production build failed ({'timeout' if bd_timeout else f'exit {bd_rc}'})"
        trimmed = _trim_output("\n\n".join(outputs))
        return GateResult(
            name="frontend",
            status="FAIL",
            elapsed_sec=round(time.time() - t0, 3),
            summary=reason,
            details=[line for line in trimmed.splitlines() if line.strip()][-10:],
            output=trimmed,
            command=f"{npm_bin} run build",
            exit_code=bd_rc,
        )
    details.append("npm run build (vite build): passed")

    return GateResult(
        name="frontend",
        status="PASS",
        elapsed_sec=round(time.time() - t0, 3),
        summary="Frontend typecheck (tsc --noEmit) & vite build passed",
        details=details,
        output=_trim_output("\n\n".join(outputs)),
        command=f"{npm_bin} run typecheck && {npm_bin} run build",
        exit_code=0,
    )


def gate_pytest(workspace_root: str, quick: bool = False, timeout: int = 300) -> GateResult:
    """Gate 6: Full automated pytest suite (skipped in quick mode)."""
    if quick:
        return GateResult(
            name="pytest",
            status="SKIP",
            elapsed_sec=0.0,
            summary="Skipped in --quick mode",
        )

    if importlib.util.find_spec("pytest") is None:
        return GateResult(
            name="pytest",
            status="FAIL",
            elapsed_sec=0.0,
            summary="pytest is not installed in active Python environment",
            exit_code=127,
        )

    return _run_subprocess_gate(
        name="pytest",
        cmd=[sys.executable, "-m", "pytest", "-q", "--tb=short"],
        workspace_root=workspace_root,
        timeout=timeout,
        pass_summary="All pytest test suites passed",
        fail_summary="Pytest test suite failed",
    )


def gate_playwright_e2e(workspace_root: str, run_e2e: bool = False, timeout: int = 300) -> GateResult:
    """Gate 7 (Optional): Playwright browser E2E suite on Microsoft Edge."""
    if not run_e2e:
        return GateResult(
            name="playwright_e2e",
            status="SKIP",
            elapsed_sec=0.0,
            summary="Skipped (pass --e2e to run browser E2E tests)",
        )

    npm_bin = _resolve_npm_executable()
    if not npm_bin:
        return GateResult(
            name="playwright_e2e",
            status="FAIL",
            elapsed_sec=0.0,
            summary="npm executable not found in PATH",
            exit_code=127,
        )

    return _run_subprocess_gate(
        name="playwright_e2e",
        cmd=[npm_bin, "run", "test:e2e"],
        workspace_root=workspace_root,
        timeout=timeout,
        pass_summary="Playwright browser E2E suite passed",
        fail_summary="Playwright browser E2E suite failed",
    )


def validate_project(
    workspace_root: Optional[str] = None,
    quick: bool = False,
    e2e: bool = False,
    fail_fast: bool = False,
    strict_env: bool = False,
    gates_filter: Optional[Sequence[str]] = None,
    timeout: int = 300,
) -> ValidationReport:
    """Run enabled project validation gates and return consolidated report."""
    root = os.path.abspath(workspace_root or BASE_DIR)
    t0 = time.time()

    selected: Optional[set[str]] = None
    if gates_filter:
        selected = {item.strip() for raw in gates_filter for item in raw.split(",") if item.strip()}
        unknown = sorted(selected - set(ALL_GATES))
        if unknown:
            raise ValueError(f"Unknown gate(s): {', '.join(unknown)}. Valid gates: {', '.join(ALL_GATES)}")

    gate_runners: List[Tuple[str, Callable[[], GateResult]]] = [
        ("python_static", lambda: gate_python_static(root, timeout=min(timeout, 120))),
        ("env_doctor", lambda: gate_env_doctor(root, strict_env=strict_env)),
        ("version_sync", lambda: gate_version_sync(root, timeout=min(timeout, 60))),
        ("docs_sync", lambda: gate_docs_sync(root, timeout=min(timeout, 60))),
        ("frontend", lambda: gate_frontend(root, quick=quick, timeout=timeout)),
        ("pytest", lambda: gate_pytest(root, quick=quick, timeout=timeout)),
        ("playwright_e2e", lambda: gate_playwright_e2e(root, run_e2e=e2e, timeout=timeout)),
    ]

    results: List[GateResult] = []
    aborted = False

    for gate_name, runner in gate_runners:
        if selected is not None and gate_name not in selected:
            continue
        if aborted:
            results.append(GateResult(
                name=gate_name,
                status="SKIP",
                elapsed_sec=0.0,
                summary="Skipped due to --fail-fast after prior failure",
            ))
            continue

        # Explicit --gate playwright_e2e should execute it even if --e2e flag wasn't duplicated
        if gate_name == "playwright_e2e" and selected is not None and "playwright_e2e" in selected and not e2e:
            res = gate_playwright_e2e(root, run_e2e=True, timeout=timeout)
        else:
            res = runner()

        results.append(res)
        if fail_fast and res.status == "FAIL":
            aborted = True

    passed_count = sum(1 for r in results if r.status == "PASS")
    warned_count = sum(1 for r in results if r.status == "WARN")
    failed_count = sum(1 for r in results if r.status == "FAIL")
    skipped_count = sum(1 for r in results if r.status == "SKIP")

    overall_status = "FAIL" if failed_count > 0 else ("WARN" if warned_count > 0 else "PASS")
    exit_code = 1 if failed_count > 0 else 0
    mode = "quick" if quick else ("full+e2e" if e2e else "standard")

    return ValidationReport(
        workspace_root=root,
        mode=mode,
        overall_status=overall_status,
        exit_code=exit_code,
        elapsed_sec=round(time.time() - t0, 3),
        passed_count=passed_count,
        warned_count=warned_count,
        failed_count=failed_count,
        skipped_count=skipped_count,
        gates=results,
    )


def format_validation_report(report: ValidationReport) -> str:
    """Format ValidationReport into a structured terminal summary."""
    lines: List[str] = [
        "",
        "=" * 78,
        f" ANTIGRAVITY PROJECT VALIDATOR — [{report.overall_status}] (mode={report.mode}, {report.elapsed_sec:.2f}s)",
        "=" * 78,
        f"Workspace : {report.workspace_root}",
        (
            f"Summary   : {report.passed_count} PASS | {report.warned_count} WARN | "
            f"{report.failed_count} FAIL | {report.skipped_count} SKIP"
        ),
        "-" * 78,
    ]

    for gate in report.gates:
        lines.append(f"[{gate.status:4s}] {gate.name:16s} ({gate.elapsed_sec:6.2f}s) — {gate.summary}")
        if gate.status in ("FAIL", "WARN"):
            for detail in gate.details[:12]:
                lines.append(f"       -> {detail}")
            if gate.output and gate.status == "FAIL":
                out_lines = gate.output.splitlines()
                tail = out_lines[-15:] if len(out_lines) > 15 else out_lines
                for ol in tail:
                    lines.append(f"       | {ol}")

    lines.append("=" * 78)
    lines.append("")
    return "\n".join(lines)


def build_arg_parser() -> argparse.ArgumentParser:
    """Build argument parser for standalone tools/validate_project.py invocation."""
    parser = argparse.ArgumentParser(
        description="Unified Project Validation & Quality Gate Runner for antigravity-doc-handler"
    )
    parser.add_argument("--quick", action="store_true", help="Fast check: skip vite build, pytest, and E2E")
    parser.add_argument("--e2e", action="store_true", help="Include Playwright browser E2E suite")
    parser.add_argument("--fail-fast", action="store_true", help="Stop immediately on first failing gate")
    parser.add_argument("--strict-env", action="store_true", help="Treat env_doctor degraded warnings as FAIL")
    parser.add_argument(
        "--gate",
        action="append",
        default=None,
        help=f"Run specific gate(s) only (comma-separated or repeatable): {', '.join(ALL_GATES)}",
    )
    parser.add_argument("--timeout", type=int, default=300, help="Per-gate command timeout in seconds (default: 300)")
    parser.add_argument("--json", action="store_true", help="Output machine-readable JSON report")
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    """CLI entrypoint for project validation."""
    parser = build_arg_parser()
    args = parser.parse_args(list(argv) if argv is not None else None)
    try:
        report = validate_project(
            workspace_root=BASE_DIR,
            quick=bool(args.quick),
            e2e=bool(args.e2e),
            fail_fast=bool(args.fail_fast),
            strict_env=bool(args.strict_env),
            gates_filter=args.gate,
            timeout=int(args.timeout),
        )
    except ValueError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    if args.json:
        print(json.dumps(report.to_dict(), ensure_ascii=False, indent=2))
    else:
        print(format_validation_report(report))
    return report.exit_code


if __name__ == "__main__":
    sys.exit(main())
