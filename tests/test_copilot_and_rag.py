# -*- coding: utf-8 -*-
"""
Tests for Phase 4: Universal RAG (SQLite FTS5 Semantic Chunking) & Hybrid AI Copilot Provider.
"""

from __future__ import annotations

import os
import tempfile
from typing import Any, Dict

import fitz
import openpyxl
import pytest
from docx import Document

pytest.importorskip("core.copilot")

from core.copilot.copilot_provider import (
    CopilotOrchestrator,
    GoogleGeminiProvider,
    LocalOllamaProvider,
    infer_action_cards,
)
from core.copilot.universal_rag import UniversalRAGEngine
from server.routes.base import Router


def test_universal_rag_multi_format_indexing_and_search() -> None:
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmpdir:
        db_path = os.path.join(tmpdir, "rag_test.db")
        rag = UniversalRAGEngine(db_path=db_path)

        try:
            # 1. Index a DOCX document
            docx_path = os.path.join(tmpdir, "Quy_Che_Luong.docx")
            doc = Document()
            doc.add_heading("Quy Chế Lương Thưởng 3P", level=1)
            doc.add_paragraph("Mức phụ cấp ăn trưa tối đa là 730.000 VNĐ/tháng được miễn thuế TNCN.")
            doc.save(docx_path)
            r_docx = rag.index_file(docx_path)
            assert r_docx["success"] is True
            assert r_docx["chunks_indexed"] >= 1

            # 2. Index an XLSX workbook
            xlsx_path = os.path.join(tmpdir, "Bang_Cong.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "TongHop"
            ws.append(["MaNV", "HoTen", "PhuCapDocHai"])
            ws.append(["NV001", "Nguyen Van An", "Chế độ độc hại ca đêm 30%"])
            wb.save(xlsx_path)
            wb.close()
            r_xlsx = rag.index_file(xlsx_path)
            assert r_xlsx["success"] is True
            assert r_xlsx["chunks_indexed"] >= 1

            # 3. Index a PDF file
            pdf_path = os.path.join(tmpdir, "Huong_Dan_In.pdf")
            pdf = fitz.open()
            page = pdf.new_page()
            page.insert_text((72, 72), "Chế độ bình trang Booklet Creep Shingling bù trượt gáy sách.")
            pdf.save(pdf_path)
            pdf.close()
            r_pdf = rag.index_file(pdf_path)
            assert r_pdf["success"] is True
            assert r_pdf["chunks_indexed"] >= 1

            # 4. Search with unaccented Vietnamese (unicode61 remove_diacritics 2)
            hits_lunch = rag.search("phu cap an trua mien thue")
            assert len(hits_lunch) >= 1
            assert hits_lunch[0]["filename"] == "Quy_Che_Luong.docx"

            hits_booklet = rag.search("booklet creep shingling", file_type="pdf")
            assert len(hits_booklet) >= 1
            assert hits_booklet[0]["file_type"] == "pdf"

            stats = rag.get_stats()
            assert stats["total_documents"] == 3
            assert stats["total_chunks"] >= 3
        finally:
            rag.close()


def test_copilot_hybrid_orchestrator_and_action_cards() -> None:
    orch = CopilotOrchestrator(
        default_mode="hybrid",
        local_provider=LocalOllamaProvider(base_url="http://127.0.0.1:59999/v1", timeout=0.3),
        cloud_provider=GoogleGeminiProvider(api_key="", timeout=0.3),
    )

    chunks = [
        {
            "doc_id": "DOC-001",
            "filename": "Huong_Dan_Excel_Pivot.md",
            "section_title": "Mục 5: Tổng hợp Pivot & Chuẩn hóa bảng lương",
            "content": "Sử dụng Excel Power Suite để chuẩn hóa họ tên, SĐT/CCCD và xuất Pivot Chart tự động.",
        }
    ]

    resp = orch.chat(
        prompt="Hướng dẫn làm sạch dữ liệu bảng lương Excel, tạo Pivot và trộn thư Word",
        context_chunks=chunks,
        mode="local",
    )
    assert resp.success is True
    assert resp.fallback_used is True
    assert "Huong_Dan_Excel_Pivot.md" in resp.answer
    assert len(resp.action_cards) >= 1
    assert any(c.command_type == "switch_tab" for c in resp.action_cards)
    card_tabs = {c.payload.get("tab") for c in resp.action_cards}
    assert "ba" not in card_tabs
    assert "wireframe" not in card_tabs
    assert "law" not in card_tabs
    tool_ids = {c.payload.get("tool_id") for c in resp.action_cards}
    assert {"excel-power", "word-mail-merge"}.issubset(tool_ids)

    print_cards = infer_action_cards("in ấn tài liệu booklet grayscale")
    assert any(c.command_type == "open_modal" and c.payload.get("modal") == "print" for c in print_cards)
    formula_cards = infer_action_cards("hướng dẫn công thức excel")
    assert any("57 công thức" in c.description for c in formula_cards)

    # Test cloud provider routing in hybrid mode with large context
    cloud_prov = GoogleGeminiProvider(api_key="dummy-key-test", timeout=0.2)
    orch_cloud = CopilotOrchestrator(default_mode="hybrid", cloud_provider=cloud_prov)
    selected = orch_cloud.get_provider(mode="hybrid", context_length=25000)
    assert selected.provider_name == "cloud_gemini"


def test_copilot_routes_registered_and_dispatch() -> None:
    router = Router.get_instance()
    assert ("GET", "/api/copilot/status") in router._exact_routes
    assert ("POST", "/api/copilot/index") in router._exact_routes
    assert ("POST", "/api/copilot/search") in router._exact_routes
    assert ("POST", "/api/copilot/chat") in router._exact_routes

    class DummyHandler:
        def __init__(self, body_dict: Dict[str, Any]) -> None:
            self._body = body_dict
            self.response_data: Any = None
            self.status_code: int = 200

        def _read_body_json(self) -> Dict[str, Any]:
            return self._body

        def _send_json(self, data: Any, status: int = 200) -> None:
            self.response_data = data
            self.status_code = status

    h = DummyHandler({"prompt": "Hướng dẫn trộn thư mail merge hàng loạt"})
    dispatched = router.dispatch(h, "POST", "/api/copilot/chat")
    assert dispatched is True
    assert h.status_code == 200
    assert h.response_data["success"] is True
    assert len(h.response_data["action_cards"]) >= 1


def test_google_gemini_provider_headers_parts_thought_and_error_masking() -> None:
    import io
    import json
    from unittest.mock import patch
    from core.copilot.copilot_provider import GoogleGeminiProvider

    secret = "AIza-SECRET-KEY-999"
    captured_requests = []

    class _FakeResp:
        def __init__(self, payload: dict) -> None:
            self._data = json.dumps(payload).encode("utf-8")

        def read(self) -> bytes:
            return self._data

        def __enter__(self):
            return self

        def __exit__(self, *args) -> None:
            return None

    def _mock_success(req, timeout=15.0):
        captured_requests.append(req)
        return _FakeResp(
            {
                "candidates": [
                    {
                        "content": {
                            "parts": [
                                {"text": "internal thought", "thought": True},
                                {"text": "Phần 1 "},
                                {"text": "Phần 2"},
                            ]
                        }
                    }
                ]
            }
        )

    provider = GoogleGeminiProvider(api_key=secret, model="gemini/custom model")
    with patch("urllib.request.urlopen", side_effect=_mock_success):
        resp = provider.generate_response("Xin chào", context_chunks=[])

    assert resp.fallback_used is False
    assert resp.answer == "Phần 1 Phần 2"
    req = captured_requests[0]
    assert req.get_header("X-goog-api-key") == secret
    assert secret not in req.full_url
    assert "?key=" not in req.full_url

    # Null content -> safe fallback with fallback_used=True
    with patch(
        "urllib.request.urlopen",
        side_effect=lambda req, timeout=15.0: _FakeResp({"candidates": [{"content": None}]}),
    ):
        resp_empty = provider.generate_response("Xin chào", context_chunks=[])
    assert resp_empty.fallback_used is True

    # Error exception must mask secret API key
    with patch(
        "urllib.request.urlopen",
        side_effect=RuntimeError(f"Request failed for ?key={secret}"),
    ):
        resp_err = provider.generate_response("Xin chào", context_chunks=[])
    assert resp_err.fallback_used is True
    assert resp_err.error is not None
    assert secret not in resp_err.error
    assert "***" in resp_err.error


def test_local_ollama_provider_base_url_generate_and_partial_stream() -> None:
    import json
    from unittest.mock import patch
    from core.copilot.copilot_provider import LocalOllamaProvider, synthesize_offline_answer
    from core.copilot.vector_store import OllamaEmbeddingClient

    for raw_url in (
        "http://localhost:11434",
        "http://localhost:11434/",
        "http://localhost:11434/v1",
        "http://localhost:11434/v1/",
    ):
        assert LocalOllamaProvider(base_url=raw_url).base_url == "http://localhost:11434/v1"
        assert OllamaEmbeddingClient(base_url=raw_url).base_url == "http://localhost:11434"

    assert synthesize_offline_answer(None, [])  # type: ignore[arg-type]

    class _FakeGenerateResp:
        def read(self) -> bytes:
            return json.dumps({"choices": [{"message": None}]}).encode("utf-8")

        def __enter__(self):
            return self

        def __exit__(self, *args) -> None:
            return None

    ollama = LocalOllamaProvider(base_url="http://127.0.0.1:11434/")
    with patch("urllib.request.urlopen", return_value=_FakeGenerateResp()):
        gen_resp = ollama.generate_response("Tóm tắt", context_chunks=[])
    assert gen_resp.fallback_used is True

    # Mid-stream failure AFTER token emitted must emit error + done(fallback_used=False)
    class _PartialStreamResp:
        def __init__(self) -> None:
            self._calls = 0

        def __iter__(self):
            return self

        def __next__(self) -> bytes:
            self._calls += 1
            if self._calls == 1:
                line = json.dumps({"choices": [{"delta": {"content": "Xin "}}]}).encode("utf-8")
                return b"data: " + line + b"\n"
            raise ConnectionResetError("stream dropped mid-flight")

        def __enter__(self):
            return self

        def __exit__(self, *args) -> None:
            return None

    with patch("urllib.request.urlopen", return_value=_PartialStreamResp()):
        events = list(ollama.stream_response("Test stream", context_chunks=[]))
    delta_events = [ev for ev in events if ev.get("type") == "delta"]
    assert len(delta_events) == 1
    assert delta_events[0]["text"] == "Xin "
    assert any(ev.get("type") == "error" for ev in events)
    done_ev = [ev for ev in events if ev.get("type") == "done"][-1]
    assert done_ev["fallback_used"] is False

    # Failure BEFORE first token -> offline synthesis fallback_used=True
    with patch("urllib.request.urlopen", side_effect=ConnectionRefusedError("offline")):
        early_events = list(ollama.stream_response("Test offline", context_chunks=[]))
    assert early_events[-1]["type"] == "done"
    assert early_events[-1]["fallback_used"] is True


def test_universal_rag_reindex_vectors_chunking_fts_query_and_errors(tmp_path) -> None:
    import json
    import sqlite3
    from unittest.mock import patch
    import pytest
    from core.copilot.universal_rag import DocumentChunk, UniversalRAGEngine

    class _StubEmbed:
        def __init__(self, vec=None) -> None:
            self.vec = vec

        def embed_text(self, text: str):
            return self.vec

    db_path = tmp_path / "rag_unit.db"
    rag = UniversalRAGEngine(db_path=str(db_path))

    # 1. Index doc with vector embedding
    rag.vector_store.embed_client = _StubEmbed([1.0, 0.0, 0.0])
    chunks_v1 = [
        DocumentChunk(
            doc_id="d1",
            filename="contract.md",
            file_type="md",
            section_title="Intro",
            chunk_index=0,
            content="Điều khoản hợp đồng lao động năm 2026.",
        )
    ]
    assert rag.index_chunks(chunks_v1, embed_vectors=True, doc_id="d1") == 1
    assert rag.vector_store.count_vectors() == 1

    # 2. Re-index when Ollama offline (embed returns None) -> must keep old vector
    rag.vector_store.embed_client = _StubEmbed(None)
    assert rag.index_chunks(chunks_v1, embed_vectors=True, doc_id="d1") == 1
    assert rag.vector_store.count_vectors() == 1

    # 3. Re-index with embed_vectors=False -> must clean stale vectors
    assert rag.index_chunks(chunks_v1, embed_vectors=False, doc_id="d1") == 1
    assert rag.vector_store.count_vectors() == 0

    # 4. Re-index with empty chunks + doc_id -> deletes doc from FTS + vector store
    assert rag.index_chunks([], embed_vectors=False, doc_id="d1") == 0
    assert rag.search("hợp đồng", top_k=5) == []

    # 5. split_text_Into_chunks validation & clamping
    with pytest.raises(ValueError):
        UniversalRAGEngine.split_text_Into_chunks("abc", "d2", "a.txt", "txt", max_chars=0)
    clamped = UniversalRAGEngine.split_text_Into_chunks(
        "A" * 25, "d2", "a.txt", "txt", max_chars=10, overlap=50
    )
    assert len(clamped) >= 3

    # 6. _build_fts_query preserves English "the" and filters accented VN stop words
    fts_q = UniversalRAGEngine._build_fts_query("Nội dung của the contract và báo cáo")
    assert '"the"' in fts_q
    assert '"contract"' in fts_q
    assert '"của"' not in fts_q
    assert '"và"' not in fts_q

    # 7. search top_k <= 0 & CSV/JSON ingestion
    csv_file = tmp_path / "sample.csv"
    csv_file.write_text("col_a,col_b\nngân sách,2026\n", encoding="utf-8")
    json_file = tmp_path / "sample.json"
    json_file.write_text(json.dumps({"project": "Antigravity"}, ensure_ascii=False), encoding="utf-8")
    assert rag.index_file(str(csv_file))["chunks_indexed"] >= 1
    assert rag.index_file(str(json_file))["chunks_indexed"] >= 1
    assert rag.search("Antigravity", top_k=0) == []

    hybrid_hits = rag.search("Antigravity", top_k=3, mode="hybrid")
    assert len(hybrid_hits) >= 1

    # 8. Genuine SQLite error inside _search_fts_only outside FTS5 syntax must not be swallowed
    class _BrokenConn:
        def cursor(self):
            return self

        def execute(self, *args, **kwargs):
            raise sqlite3.OperationalError("database disk image is malformed")

        def close(self) -> None:
            return None

    with patch.object(rag, "_get_connection", return_value=_BrokenConn()):
        with pytest.raises(sqlite3.OperationalError):
            rag.search("Antigravity", top_k=3, mode="fts5")


