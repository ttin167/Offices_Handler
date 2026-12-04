# -*- coding: utf-8 -*-
"""
Batch 2 Verification Tests (Phase 4 & 5):
- Zero-dependency SQLite VectorEmbeddingStore & RRF Hybrid Fusion
- UniversalRAGEngine FTS5 + Vector hybrid search & clean FTS5 fallback when Ollama is offline
- CopilotOrchestrator.stream_chat SSE events & executable Action Cards
- Server endpoint `/api/copilot/chat/stream` SSE streaming
"""

from __future__ import annotations

import json
import unittest
from pathlib import Path
from unittest.mock import patch

from core.copilot.copilot_provider import (
    CopilotOrchestrator,
    LocalOllamaProvider,
    infer_action_cards,
)
from core.copilot.universal_rag import DocumentChunk, UniversalRAGEngine
from core.copilot.vector_store import (
    VectorEmbeddingStore,
    cosine_similarity,
    pack_vector,
    rrf_merge,
    unpack_vector,
)


class _FakeEmbedClient:
    """Deterministic local embedding stub mimicking Ollama `/api/embeddings`."""

    def __init__(self, mapping: dict[str, list[float]] | None = None, fail: bool = False) -> None:
        self.mapping = mapping or {}
        self.fail = fail

    def embed_text(self, text: str):
        if self.fail:
            return None
        low = text.lower()
        for key, vec in self.mapping.items():
            if key in low:
                return vec
        return [0.1, 0.2, 0.7]


class TestBatch2CopilotAndRag(unittest.TestCase):
    def test_vector_pack_unpack_and_cosine(self) -> None:
        vec = [0.25, -0.5, 0.75, 1.0]
        blob = pack_vector(vec)
        restored = unpack_vector(blob)
        self.assertEqual(len(restored), 4)
        for a, b in zip(vec, restored):
            self.assertAlmostEqual(a, b, places=5)
        self.assertAlmostEqual(cosine_similarity([1.0, 0.0], [1.0, 0.0]), 1.0, places=5)
        self.assertAlmostEqual(cosine_similarity([1.0, 0.0], [0.0, 1.0]), 0.0, places=5)
        self.assertEqual(cosine_similarity([], [1.0]), 0.0)

    def test_rrf_merge_combines_channels(self) -> None:
        fts = [
            {"doc_id": "d1", "chunk_index": 0, "content": "alpha"},
            {"doc_id": "d2", "chunk_index": 0, "content": "beta"},
        ]
        vec = [
            {"doc_id": "d2", "chunk_index": 0, "content": "beta", "vector_similarity": 0.91},
            {"doc_id": "d3", "chunk_index": 0, "content": "gamma", "vector_similarity": 0.88},
        ]
        merged = rrf_merge(fts, vec, top_k=3)
        self.assertEqual(merged[0]["doc_id"], "d2")
        self.assertEqual(merged[0]["retrieval_channels"], ["fts5", "vector"])
        self.assertGreater(merged[0]["rrf_score"], merged[1]["rrf_score"])

    def test_universal_rag_hybrid_and_offline_fallback(self) -> None:
        import tempfile

        with tempfile.TemporaryDirectory() as tmpdir:
            db_path = Path(tmpdir) / "rag_test.db"
            rag = UniversalRAGEngine(db_path=str(db_path))

            # Inject deterministic fake embedding client
            rag.vector_store.embed_client = _FakeEmbedClient(
                mapping={
                    "ngân sách": [0.95, 0.05, 0.0],
                    "bảo mật": [0.05, 0.95, 0.0],
                }
            )
            chunks = [
                DocumentChunk(
                    doc_id="doc_budget",
                    filename="budget_2026.xlsx",
                    file_type="xlsx",
                    section_title="Sheet1",
                    chunk_index=0,
                    content="Báo cáo dự toán ngân sách quý 1 năm 2026.",
                ),
                DocumentChunk(
                    doc_id="doc_sec",
                    filename="policy.docx",
                    file_type="docx",
                    section_title="Security",
                    chunk_index=0,
                    content="Quy trình tường lửa kiểm định tài liệu trước khi gửi.",
                ),
            ]
            indexed = rag.index_chunks(chunks, embed_vectors=True)
            self.assertEqual(indexed, 2)
            stats = rag.get_stats()
            self.assertEqual(stats["total_vectors"], 2)

            # Query with a phrase sharing meaning via stub vector even if exact token differs
            hits_hybrid = rag.search("ngân sách", top_k=2, mode="hybrid")
            self.assertGreaterEqual(len(hits_hybrid), 1)
            self.assertEqual(hits_hybrid[0]["doc_id"], "doc_budget")

            # Offline embedding fallback -> pure FTS5 without crashing
            rag.vector_store.embed_client = _FakeEmbedClient(fail=True)
            hits_fallback = rag.search("tường lửa", top_k=2, mode="hybrid")
            self.assertEqual(len(hits_fallback), 1)
            self.assertEqual(hits_fallback[0]["doc_id"], "doc_sec")

            # Cascade delete cleans vectors too
            rag.delete_document("doc_budget")
            self.assertEqual(rag.get_stats()["total_vectors"], 1)

    def test_infer_action_cards_includes_execute_tool(self) -> None:
        cards = infer_action_cards(
            "Dọn sạch metadata bảo mật trước khi gửi và kiểm tra công thức excel",
            context_chunks=[{"doc_id": "d1", "filename": "report.xlsx"}],
        )
        exec_cards = [c for c in cards if c.command_type == "execute_tool"]
        ids = {c.action_id for c in exec_cards}
        self.assertIn("act_exec_clean_before_send", ids)
        self.assertIn("act_exec_xlsx_eval", ids)

    def test_copilot_stream_chat_offline_fallback(self) -> None:
        orch = CopilotOrchestrator(
            local_provider=LocalOllamaProvider(base_url="http://127.0.0.1:59999/v1", timeout=0.2)
        )
        events = list(
            orch.stream_chat(
                "Kiểm tra công thức excel",
                context_chunks=[
                    {
                        "doc_id": "x1",
                        "filename": "kpi.xlsx",
                        "section_title": "Summary",
                        "content": "=SUM(B2:B10)",
                    }
                ],
                mode="local",
            )
        )
        types = [e["type"] for e in events]
        self.assertEqual(types[0], "meta")
        self.assertIn("delta", types)
        self.assertEqual(types[-1], "done")
        self.assertTrue(events[-1]["fallback_used"])
        joined_text = "".join(e["text"] for e in events if e["type"] == "delta")
        self.assertIn("kpi.xlsx", joined_text)

    def test_copilot_stream_route_sse(self) -> None:
        import http.client
        import threading
        from http.server import ThreadingHTTPServer

        import server.app as server_app

        prev_tok = server_app.EPHEMERAL_SESSION_TOKEN
        token = server_app.init_ephemeral_session_token()
        server = ThreadingHTTPServer(("127.0.0.1", 0), server_app.OfficeApiHandler)
        port = server.server_address[1]
        t = threading.Thread(target=server.serve_forever, daemon=True)
        t.start()
        try:
            conn = http.client.HTTPConnection("127.0.0.1", port, timeout=5)
            body = json.dumps({"prompt": "Tóm tắt công thức Excel", "mode": "local"}).encode("utf-8")
            headers = {"Content-Type": "application/json"}
            if token:
                headers["X-Session-Token"] = token
            conn.request("POST", "/api/copilot/chat/stream", body=body, headers=headers)
            resp = conn.getresponse()
            raw = resp.read().decode("utf-8")
            self.assertEqual(resp.status, 200)
            self.assertIn("text/event-stream", resp.getheader("Content-Type") or "")
            self.assertIn("data: ", raw)
            self.assertIn('"type": "meta"', raw)
            self.assertIn('"type": "done"', raw)
        finally:
            server_app.EPHEMERAL_SESSION_TOKEN = prev_tok
            server.shutdown()
            server.server_close()

    def test_docx_diff_returns_side_by_side_blocks(self) -> None:
        import tempfile
        from docx import Document
        from core.docx.diff_engine import compare_docx_documents

        with tempfile.TemporaryDirectory() as tmpdir:
            p1 = Path(tmpdir) / "v1.docx"
            p2 = Path(tmpdir) / "v2.docx"
            out = Path(tmpdir) / "diff.docx"
            d1 = Document()
            d1.add_paragraph("Điều 1: Phạm vi áp dụng chung.")
            d1.add_paragraph("Mức phí cũ là 100 đồng.")
            d1.save(str(p1))
            d2 = Document()
            d2.add_paragraph("Điều 1: Phạm vi áp dụng chung.")
            d2.add_paragraph("Mức phí mới là 250 đồng.")
            d2.save(str(p2))

            res = compare_docx_documents(str(p1), str(p2), str(out))
            self.assertTrue(out.is_file())
            self.assertIn("side_by_side", res)
            kinds = [b["kind"] for b in res["side_by_side"]]
            self.assertIn("equal", kinds)
            self.assertIn("replace", kinds)
            rep = next(b for b in res["side_by_side"] if b["kind"] == "replace")
            self.assertTrue(any(c["op"] == "insert" and "250" in c["text"] for c in rep["chunks"]))

    def test_main_entry_routes_webview_default_and_legacy_tk(self) -> None:
        import io
        import main as app_main

        with patch.object(app_main.sys, "argv", ["main.py"]):
            with patch("ui.webview_launcher.launch_native_web_studio", return_value={"success": True}) as mock_web:
                rc = app_main.main()
                self.assertEqual(rc, 0)
                mock_web.assert_called_once()

        stderr_buf = io.StringIO()
        with patch.object(app_main.sys, "argv", ["main.py", "--legacy-tk"]), patch.object(app_main.sys, "stderr", stderr_buf):
            with patch("ui.desktop_app.launch_gui") as mock_tk:
                rc = app_main.main()
                self.assertEqual(rc, 0)
                mock_tk.assert_called_once()
        self.assertIn("DEPRECATED", stderr_buf.getvalue())

    def test_package_desktop_dry_run_and_stage(self) -> None:
        import tempfile
        from tools.package_desktop import build_portable_package

        dry = build_portable_package(dry_run=True)
        self.assertTrue(dry["success"])
        self.assertIn("core", dry["included_dirs"])
        self.assertIn("main.py", dry["included_files"])

        with tempfile.TemporaryDirectory() as tmpdir:
            res = build_portable_package(output_root=Path(tmpdir), make_zip=False, dry_run=False)
            bdir = Path(res["bundle_dir"])
            self.assertTrue((bdir / "Launch_Antigravity_Studio.bat").is_file())
            self.assertTrue((bdir / "main.py").is_file())

    def test_upload_post_drain_and_dev_token(self) -> None:
        import http.client
        import os
        import threading
        from http.server import ThreadingHTTPServer
        import server.app as server_app

        prev_env = os.environ.get("ANTIGRAVITY_DEV_TOKEN")
        prev_tok = server_app.EPHEMERAL_SESSION_TOKEN
        try:
            os.environ["ANTIGRAVITY_DEV_TOKEN"] = "dev_test_token_123456"
            tok = server_app.init_ephemeral_session_token(force_new=False)
            self.assertEqual(tok, "dev_test_token_123456")

            srv = ThreadingHTTPServer(("127.0.0.1", 0), server_app.OfficeApiHandler)
            port = srv.server_address[1]
            th = threading.Thread(target=srv.serve_forever, daemon=True)
            th.start()
            try:
                # 1. Unauthorized multipart upload must return clean 401 JSON without TCP ECONNRESET
                boundary = "----AgBoundary123"
                mp_body = (
                    f"--{boundary}\r\n"
                    'Content-Disposition: form-data; name="file"; filename="hello.txt"\r\n'
                    "Content-Type: text/plain\r\n\r\n"
                    + ("A" * 8192)
                    + f"\r\n--{boundary}--\r\n"
                ).encode("utf-8")
                conn = http.client.HTTPConnection("127.0.0.1", port, timeout=5)
                conn.request(
                    "POST",
                    "/api/upload",
                    body=mp_body,
                    headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
                )
                resp = conn.getresponse()
                raw = resp.read().decode("utf-8")
                self.assertEqual(resp.status, 401)
                self.assertIn("Unauthorized", raw)
                conn.close()

                # 2. Authorized upload with dev token succeeds with HTTP 200
                conn2 = http.client.HTTPConnection("127.0.0.1", port, timeout=5)
                conn2.request(
                    "POST",
                    "/api/upload",
                    body=mp_body,
                    headers={
                        "Content-Type": f"multipart/form-data; boundary={boundary}",
                        "X-Session-Token": "dev_test_token_123456",
                    },
                )
                resp2 = conn2.getresponse()
                data2 = json.loads(resp2.read().decode("utf-8"))
                self.assertEqual(resp2.status, 200)
                self.assertTrue(data2["success"])
                conn2.close()
                uploaded_p = data2.get("file_path")
                if uploaded_p and os.path.isfile(uploaded_p):
                    os.remove(uploaded_p)
            finally:
                srv.shutdown()
                srv.server_close()
        finally:
            if prev_env is None:
                os.environ.pop("ANTIGRAVITY_DEV_TOKEN", None)
            else:
                os.environ["ANTIGRAVITY_DEV_TOKEN"] = prev_env
            server_app.EPHEMERAL_SESSION_TOKEN = prev_tok

    def test_pipeline_docx_sanitize_and_preset_steps(self) -> None:
        import tempfile
        from docx import Document
        from core.pipeline.engine import run_pipeline

        with tempfile.TemporaryDirectory() as tmpdir:
            src = Path(tmpdir) / "raw.docx"
            out = Path(tmpdir) / "polished.docx"
            doc = Document()
            doc.add_paragraph("Kính gửi : Ông Nguyễn Văn A , từ 2020-2026 .")
            doc.save(str(src))

            res = run_pipeline(
                str(src),
                {
                    "name": "DOCX NĐ30 Pipeline",
                    "steps": [
                        {"action": "docx_sanitize_vietnamese", "params": {}},
                        {"action": "docx_apply_preset", "params": {"preset": "nd30", "add_header": True}},
                    ],
                },
                output_path=str(out),
                work_dir=tmpdir,
            )
            self.assertTrue(res["success"])
            self.assertTrue(out.is_file())
            self.assertEqual(res["steps_executed"], 2)

    def test_all_remaining_pipeline_actions_and_render_route(self) -> None:
        import tempfile
        import fitz
        import openpyxl
        from pptx import Presentation
        from docx import Document
        from core.pipeline.engine import run_pipeline
        from server.routes.visual_routes import _render_diagram_to_file

        with tempfile.TemporaryDirectory() as tmpdir:
            tp = Path(tmpdir)
            # 1. Word clean_revisions, qa_audit, doc_security_sanitize, doc_redact_pii, clean_before_send
            d_path = tp / "sample.docx"
            doc = Document()
            doc.add_paragraph("Email: admin@example.com - SĐT: 0912345678")
            doc.save(str(d_path))
            res_doc = run_pipeline(
                str(d_path),
                {
                    "steps": [
                        {"action": "docx_clean_revisions"},
                        {"action": "doc_redact_pii"},
                        {"action": "doc_security_sanitize"},
                        {"action": "qa_audit"},
                        {"action": "clean_before_send"},
                    ]
                },
                output_path=str(tp / "doc_out.docx"),
                work_dir=tmpdir,
            )
            self.assertTrue(res_doc["success"])
            self.assertTrue((tp / "doc_out.docx").is_file())

            # 2. PDF watermark, dynamic_stamp, crypto_sign, flatten, pdfa
            p_path = tp / "sample.pdf"
            pdf = fitz.open()
            pg = pdf.new_page()
            pg.insert_text((72, 72), "Antigravity PDF Pipeline Test")
            pdf.save(str(p_path))
            pdf.close()
            res_pdf = run_pipeline(
                str(p_path),
                {
                    "steps": [
                        {"action": "pdf_watermark", "params": {"text": "TEST"}},
                        {"action": "pdf_dynamic_stamp", "params": {"preset": "DA_THANH_TOAN"}},
                        {"action": "pdf_flatten"},
                        {"action": "pdf_to_pdfa"},
                        {"action": "pdf_crypto_sign", "params": {"signer_name": "Tester"}},
                    ]
                },
                output_path=str(tp / "pdf_out.pdf"),
                work_dir=tmpdir,
            )
            self.assertTrue(res_pdf["success"])
            self.assertTrue((tp / "pdf_out.pdf").is_file())

            # 3. Excel unmerge_fill & xlsx_to_brief + PPTX compress
            x_path = tp / "sample.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws["A1"] = "Mục"
            ws["B1"] = "Giá trị"
            ws["A2"] = "Doanh thu"
            ws["B2"] = 1000
            wb.save(str(x_path))
            res_xlsx = run_pipeline(
                str(x_path),
                {
                    "steps": [
                        {"action": "xlsx_unmerge_fill"},
                        {"action": "xlsx_to_brief", "params": {"target_format": "docx"}},
                    ]
                },
                output_path=str(tp / "brief.docx"),
                work_dir=tmpdir,
            )
            self.assertTrue(res_xlsx["success"])
            self.assertTrue((tp / "brief.docx").is_file())

            pp_path = tp / "sample.pptx"
            prs = Presentation()
            prs.slides.add_slide(prs.slide_layouts[0])
            prs.save(str(pp_path))
            res_pp = run_pipeline(
                str(pp_path),
                {"steps": [{"action": "pptx_compress", "params": {"max_dimension": "1200", "jpeg_quality": "80"}}]},
                output_path=str(tp / "pp_out.pptx"),
                work_dir=tmpdir,
            )
            self.assertTrue(res_pp["success"])
            self.assertTrue((tp / "pp_out.pptx").is_file())

            # 4. _render_diagram_to_file calls render_diagram_code_to_png with valid output_png kwarg
            fake_out = tp / "diag.png"
            with patch("core.diagrams.bridge.render_diagram_code_to_png", return_value={"png_path": str(fake_out)}) as mock_render:
                _render_diagram_to_file("json", {"nodes": []}, str(fake_out), scale=2)
                mock_render.assert_called_once()
                self.assertEqual(mock_render.call_args.kwargs.get("output_png"), str(fake_out))


if __name__ == "__main__":
    unittest.main()
