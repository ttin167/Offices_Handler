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


if __name__ == "__main__":
    unittest.main()
