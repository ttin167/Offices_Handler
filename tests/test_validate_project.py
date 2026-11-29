"""
tests/test_validate_project.py — Unit Tests for Unified Project Validator (tools/validate_project.py).
"""

from __future__ import annotations

import json
import os
import shutil
import tempfile
import unittest
from unittest import mock

from cli.ai_tools import build_parser
from tools.validate_project import (
    GateResult,
    audit_python_ast_and_layers,
    format_validation_report,
    gate_env_doctor,
    main as validate_main,
    validate_project,
)


class TestValidateProject(unittest.TestCase):
    """Unit tests covering AST/layer audits, gate orchestration, CLI flags, and JSON output."""

    def setUp(self) -> None:
        self.tmp_dir = tempfile.mkdtemp(prefix="test_validate_proj_")

    def tearDown(self) -> None:
        if os.path.isdir(self.tmp_dir):
            shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def _write(self, rel_path: str, content: str) -> str:
        abs_path = os.path.join(self.tmp_dir, rel_path)
        os.makedirs(os.path.dirname(abs_path), exist_ok=True)
        with open(abs_path, "w", encoding="utf-8") as f:
            f.write(content)
        return abs_path

    def test_01_ast_syntax_and_layer_isolation_clean(self) -> None:
        self._write("core/__init__.py", "")
        self._write("core/sample.py", "import os\nfrom core import __init__\nx: int = 1\n")
        self._write("server/app.py", "from core import sample\n")
        self._write("cli/ai_tools.py", "from server import app\n")

        res = audit_python_ast_and_layers(self.tmp_dir)
        self.assertEqual(res["files_scanned"], 4)
        self.assertEqual(res["syntax_errors"], [])
        self.assertEqual(res["layer_violations"], [])

    def test_02_ast_detects_syntax_error(self) -> None:
        self._write("core/broken.py", "def bad(:\n    pass\n")

        res = audit_python_ast_and_layers(self.tmp_dir)
        self.assertEqual(len(res["syntax_errors"]), 1)
        self.assertIn("core/broken.py", res["syntax_errors"][0])

    def test_03_ast_detects_core_layer_violation_and_allows_type_checking(self) -> None:
        self._write("core/bad_import.py", "import server.app\nfrom cli.ai_tools import main\n")
        self._write(
            "core/typed_only.py",
            "from typing import TYPE_CHECKING\nif TYPE_CHECKING:\n    from server import app\n",
        )

        res = audit_python_ast_and_layers(self.tmp_dir)
        self.assertEqual(res["syntax_errors"], [])
        self.assertEqual(len(res["layer_violations"]), 2)
        joined = "\n".join(res["layer_violations"])
        self.assertIn("core/bad_import.py:1", joined)
        self.assertIn("core/bad_import.py:2", joined)
        self.assertNotIn("typed_only.py", joined)

    def test_04_gate_env_doctor_mapping(self) -> None:
        with mock.patch("core.env_doctor.EnvironmentDoctor.run_diagnostics") as mock_diag:
            mock_diag.return_value = {"status": "healthy", "issues": [], "recommendations": []}
            res_ok = gate_env_doctor(self.tmp_dir, strict_env=False)
            self.assertEqual(res_ok.status, "PASS")
            self.assertEqual(res_ok.exit_code, 0)

            mock_diag.return_value = {
                "status": "degraded",
                "issues": ["LibreOffice missing"],
                "recommendations": ["Install LibreOffice"],
            }
            res_warn = gate_env_doctor(self.tmp_dir, strict_env=False)
            self.assertEqual(res_warn.status, "WARN")
            self.assertEqual(res_warn.exit_code, 0)

            res_strict = gate_env_doctor(self.tmp_dir, strict_env=True)
            self.assertEqual(res_strict.status, "FAIL")
            self.assertEqual(res_strict.exit_code, 1)

            mock_diag.return_value = {
                "status": "critical",
                "issues": ["Missing required Python package: openpyxl"],
                "recommendations": [],
            }
            res_crit = gate_env_doctor(self.tmp_dir, strict_env=False)
            self.assertEqual(res_crit.status, "FAIL")
            self.assertEqual(res_crit.exit_code, 1)

    def test_05_validate_project_modes_and_gate_filter(self) -> None:
        def _ok(name: str) -> GateResult:
            return GateResult(name=name, status="PASS", elapsed_sec=0.01, summary=f"{name} ok", exit_code=0)

        with (
            mock.patch("tools.validate_project.gate_python_static", return_value=_ok("python_static")),
            mock.patch("tools.validate_project.gate_env_doctor", return_value=_ok("env_doctor")),
            mock.patch("tools.validate_project.gate_version_sync", return_value=_ok("version_sync")),
            mock.patch("tools.validate_project.gate_docs_sync", return_value=_ok("docs_sync")),
            mock.patch("tools.validate_project.gate_frontend", return_value=_ok("frontend")) as m_fe,
            mock.patch("tools.validate_project.gate_pytest", return_value=_ok("pytest")) as m_pt,
            mock.patch(
                "tools.validate_project.gate_playwright_e2e",
                return_value=GateResult(name="playwright_e2e", status="SKIP", elapsed_sec=0.0, summary="skip"),
            ) as m_e2e,
        ):
            report_std = validate_project(workspace_root=self.tmp_dir, quick=False, e2e=False)
            self.assertEqual(report_std.overall_status, "PASS")
            self.assertEqual(report_std.exit_code, 0)
            self.assertEqual(report_std.mode, "standard")
            self.assertEqual(len(report_std.gates), 7)
            m_fe.assert_called_with(os.path.abspath(self.tmp_dir), quick=False, timeout=300)
            m_pt.assert_called_with(os.path.abspath(self.tmp_dir), quick=False, timeout=300)
            m_e2e.assert_called_with(os.path.abspath(self.tmp_dir), run_e2e=False, timeout=300)

            report_quick = validate_project(workspace_root=self.tmp_dir, quick=True, e2e=False)
            self.assertEqual(report_quick.mode, "quick")
            m_fe.assert_called_with(os.path.abspath(self.tmp_dir), quick=True, timeout=300)
            m_pt.assert_called_with(os.path.abspath(self.tmp_dir), quick=True, timeout=300)

            report_filtered = validate_project(
                workspace_root=self.tmp_dir, gates_filter=["python_static,frontend"]
            )
            self.assertEqual([g.name for g in report_filtered.gates], ["python_static", "frontend"])

            with self.assertRaises(ValueError):
                validate_project(workspace_root=self.tmp_dir, gates_filter=["nonexistent_gate"])

    def test_06_fail_fast_vs_collect_all_failures(self) -> None:
        fail_gate = GateResult(
            name="python_static",
            status="FAIL",
            elapsed_sec=0.1,
            summary="syntax err",
            details=["[SYNTAX] bad.py:1"],
            exit_code=1,
        )
        ok_env = GateResult(name="env_doctor", status="PASS", elapsed_sec=0.01, summary="ok", exit_code=0)

        with (
            mock.patch("tools.validate_project.gate_python_static", return_value=fail_gate),
            mock.patch("tools.validate_project.gate_env_doctor", return_value=ok_env) as m_env,
            mock.patch("tools.validate_project.gate_version_sync", return_value=ok_env),
            mock.patch("tools.validate_project.gate_docs_sync", return_value=ok_env),
            mock.patch("tools.validate_project.gate_frontend", return_value=ok_env),
            mock.patch("tools.validate_project.gate_pytest", return_value=ok_env),
            mock.patch("tools.validate_project.gate_playwright_e2e", return_value=ok_env),
        ):
            report_all = validate_project(workspace_root=self.tmp_dir, fail_fast=False)
            self.assertEqual(report_all.exit_code, 1)
            self.assertEqual(report_all.failed_count, 1)
            self.assertEqual(report_all.skipped_count, 0)
            self.assertTrue(m_env.called)

            m_env.reset_mock()
            report_ff = validate_project(workspace_root=self.tmp_dir, fail_fast=True)
            self.assertEqual(report_ff.exit_code, 1)
            self.assertEqual(report_ff.failed_count, 1)
            self.assertEqual(report_ff.skipped_count, 6)
            self.assertFalse(m_env.called)

    def test_07_cli_json_and_terminal_formatting(self) -> None:
        ok_gate = GateResult(name="version_sync", status="PASS", elapsed_sec=0.05, summary="ok", exit_code=0)
        with mock.patch("tools.validate_project.gate_version_sync", return_value=ok_gate):
            from io import StringIO
            buf = StringIO()
            with mock.patch("sys.stdout", buf):
                rc = validate_main(["--gate", "version_sync", "--json"])
            self.assertEqual(rc, 0)
            payload = json.loads(buf.getvalue())
            self.assertEqual(payload["overall_status"], "PASS")
            self.assertEqual(payload["summary"]["passed"], 1)
            self.assertEqual(payload["gates"][0]["name"], "version_sync")

        with mock.patch("tools.validate_project.gate_version_sync", return_value=ok_gate):
            rep = validate_project(workspace_root=self.tmp_dir, gates_filter=["version_sync"])
            text = format_validation_report(rep)
            self.assertIn("ANTIGRAVITY PROJECT VALIDATOR", text)
            self.assertIn("version_sync", text)

    def test_08_ai_tools_cli_parser_registers_validate_project(self) -> None:
        parser = build_parser()
        args = parser.parse_args(
            ["validate-project", "--quick", "--e2e", "--fail-fast", "--strict-env", "--json", "--gate", "frontend"]
        )
        self.assertEqual(args.command, "validate-project")
        self.assertTrue(args.quick)
        self.assertTrue(args.e2e)
        self.assertTrue(args.fail_fast)
        self.assertTrue(args.strict_env)
        self.assertTrue(args.json)
        self.assertEqual(args.gate, ["frontend"])


if __name__ == "__main__":
    unittest.main()
