# -*- coding: utf-8 -*-
"""
core.copilot.vector_store — Zero-Dependency SQLite Vector Embedding Store & RRF Hybrid Fusion (v6.0).

Uses:
- Ollama `/api/embeddings` (`nomic-embed-text` / `OLLAMA_EMBED_MODEL`) when reachable.
- IEEE-754 `float32` compact BLOB storage via Python stdlib `array('f')` inside SQLite WAL.
- Reciprocal Rank Fusion (`rrf_merge`) combining SQLite FTS5 BM25 + Semantic Cosine Similarity.
- Clean automatic fallback to FTS5 BM25 when Ollama is offline or unconfigured (0 new pip packages).
"""

from __future__ import annotations

import array
import json
import math
import os
import sqlite3
import threading
import time
import urllib.request
from typing import Any, Dict, List, Optional, Sequence

_VEC_SCHEMA_LOCK = threading.RLock()


def pack_vector(vec: Sequence[float]) -> bytes:
    """Serialize float sequence into compact little-endian float32 bytes."""
    arr = array.array("f", (float(x) for x in vec))
    return arr.tobytes()


def unpack_vector(blob: bytes) -> List[float]:
    """Deserialize compact float32 bytes back into Python float list."""
    if not blob:
        return []
    arr = array.array("f")
    arr.frombytes(blob)
    return list(arr)


def cosine_similarity(vec_a: Sequence[float], vec_b: Sequence[float]) -> float:
    """Pure-Python cosine similarity in [−1.0, 1.0] (returns 0.0 on norm 0 / length mismatch)."""
    if not vec_a or not vec_b or len(vec_a) != len(vec_b):
        return 0.0
    dot = 0.0
    norm_a = 0.0
    norm_b = 0.0
    for a, b in zip(vec_a, vec_b):
        dot += a * b
        norm_a += a * a
        norm_b += b * b
    if norm_a <= 0.0 or norm_b <= 0.0:
        return 0.0
    return dot / (math.sqrt(norm_a) * math.sqrt(norm_b))


def rrf_merge(
    fts_hits: List[Dict[str, Any]],
    vector_hits: List[Dict[str, Any]],
    *,
    k: int = 60,
    top_k: int = 5,
) -> List[Dict[str, Any]]:
    """
    Merge FTS5 BM25 results and dense Vector similarity results using
    Reciprocal Rank Fusion: score = sum(1 / (k + rank_i)).
    """
    fused: Dict[str, Dict[str, Any]] = {}
    scores: Dict[str, float] = {}

    def _key_for(item: Dict[str, Any]) -> str:
        return f"{item.get('doc_id', '')}::{item.get('chunk_index', 0)}"

    for rank, hit in enumerate(fts_hits, start=1):
        key = _key_for(hit)
        entry = fused.setdefault(key, dict(hit))
        scores[key] = scores.get(key, 0.0) + (1.0 / (k + rank))
        entry["retrieval_channels"] = sorted(set(entry.get("retrieval_channels", []) + ["fts5"]))

    for rank, hit in enumerate(vector_hits, start=1):
        key = _key_for(hit)
        entry = fused.setdefault(key, dict(hit))
        scores[key] = scores.get(key, 0.0) + (1.0 / (k + rank))
        if "vector_similarity" in hit:
            entry["vector_similarity"] = hit["vector_similarity"]
        entry["retrieval_channels"] = sorted(set(entry.get("retrieval_channels", []) + ["vector"]))

    ranked = sorted(fused.items(), key=lambda kv: scores.get(kv[0], 0.0), reverse=True)
    out: List[Dict[str, Any]] = []
    for key, item in ranked[:top_k]:
        merged = dict(item)
        merged["rrf_score"] = round(scores[key], 6)
        out.append(merged)
    return out


class OllamaEmbeddingClient:
    """Lightweight stdlib HTTP client for Ollama `/api/embeddings`."""

    def __init__(
        self,
        base_url: Optional[str] = None,
        model: Optional[str] = None,
        timeout: float = 2.0,
    ) -> None:
        raw_url = (base_url or os.environ.get("OLLAMA_BASE_URL") or "http://localhost:11434").strip().rstrip("/")
        if raw_url.endswith("/v1"):
            raw_url = raw_url[:-3]
        self.base_url = raw_url.rstrip("/")
        self.model = (model or os.environ.get("OLLAMA_EMBED_MODEL") or "nomic-embed-text").strip()
        self.timeout = timeout

    def embed_text(self, text: str) -> Optional[List[float]]:
        """Compute embedding vector via Ollama; returns None cleanly if offline or unsupported."""
        clean_text = (text or "").strip()
        if not clean_text:
            return None
        endpoint = f"{self.base_url}/api/embeddings"
        payload = json.dumps({"model": self.model, "prompt": clean_text[:6000]}).encode("utf-8")
        req = urllib.request.Request(
            endpoint,
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                emb = data.get("embedding")
                if isinstance(emb, list) and emb:
                    return [float(x) for x in emb]
                return None
        except Exception:
            return None


class VectorEmbeddingStore:
    """SQLite-backed vector store co-located inside `universal_rag_fts.db`."""

    def __init__(
        self,
        db_path: str,
        embed_client: Optional[OllamaEmbeddingClient] = None,
    ) -> None:
        self.db_path = os.path.abspath(db_path)
        self.embed_client = embed_client or OllamaEmbeddingClient()
        self._ensure_schema()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=10.0)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA busy_timeout = 5000;")
        return conn

    def _ensure_schema(self) -> None:
        parent = os.path.dirname(self.db_path)
        if parent:
            os.makedirs(parent, exist_ok=True)
        with _VEC_SCHEMA_LOCK:
            conn = self._connect()
            try:
                conn.execute("PRAGMA journal_mode = WAL;")
                conn.execute(
                    """
                    CREATE TABLE IF NOT EXISTS universal_rag_vectors (
                        chunk_key TEXT PRIMARY KEY,
                        doc_id TEXT NOT NULL,
                        filename TEXT,
                        file_type TEXT,
                        section_title TEXT,
                        chunk_index INTEGER NOT NULL,
                        content TEXT,
                        dim INTEGER NOT NULL,
                        embedding_blob BLOB NOT NULL,
                        updated_at REAL NOT NULL
                    );
                    """
                )
                conn.execute(
                    "CREATE INDEX IF NOT EXISTS idx_rag_vec_doc ON universal_rag_vectors(doc_id);"
                )
                conn.commit()
            finally:
                conn.close()

    def upsert_embedding(
        self,
        *,
        doc_id: str,
        filename: str,
        file_type: str,
        section_title: str,
        chunk_index: int,
        content: str,
        embedding: Sequence[float],
    ) -> None:
        chunk_key = f"{doc_id}::{chunk_index}"
        blob = pack_vector(embedding)
        conn = self._connect()
        try:
            conn.execute(
                """
                INSERT OR REPLACE INTO universal_rag_vectors
                (chunk_key, doc_id, filename, file_type, section_title, chunk_index, content, dim, embedding_blob, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?);
                """,
                (
                    chunk_key,
                    doc_id,
                    filename,
                    file_type,
                    section_title,
                    int(chunk_index),
                    content,
                    len(embedding),
                    blob,
                    time.time(),
                ),
            )
            conn.commit()
        finally:
            conn.close()

    def count_vectors(self) -> int:
        conn = self._connect()
        try:
            row = conn.execute("SELECT COUNT(*) AS cnt FROM universal_rag_vectors;").fetchone()
            return int(row["cnt"] if row else 0)
        finally:
            conn.close()

    def search_by_vector(
        self,
        query_vec: Sequence[float],
        *,
        top_k: int = 5,
        file_type: Optional[str] = None,
        min_similarity: float = 0.05,
    ) -> List[Dict[str, Any]]:
        if not query_vec:
            return []
        target_dim = len(query_vec)
        conn = self._connect()
        try:
            if file_type:
                rows = conn.execute(
                    "SELECT * FROM universal_rag_vectors WHERE dim = ? AND file_type = ?;",
                    (target_dim, file_type.lower().lstrip(".")),
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM universal_rag_vectors WHERE dim = ?;",
                    (target_dim,),
                ).fetchall()
        finally:
            conn.close()

        scored: List[Dict[str, Any]] = []
        for r in rows:
            vec = unpack_vector(r["embedding_blob"])
            sim = cosine_similarity(query_vec, vec)
            if sim >= min_similarity:
                content = str(r["content"] or "")
                scored.append(
                    {
                        "doc_id": r["doc_id"],
                        "filename": r["filename"],
                        "file_type": r["file_type"],
                        "section_title": r["section_title"],
                        "chunk_index": r["chunk_index"],
                        "content": content,
                        "snippet": content[:220] + ("..." if len(content) > 220 else ""),
                        "score": round(sim, 4),
                        "vector_similarity": round(sim, 4),
                    }
                )
        scored.sort(key=lambda item: item["vector_similarity"], reverse=True)
        return scored[:top_k]

    def delete_document(self, doc_id: str) -> None:
        conn = self._connect()
        try:
            conn.execute("DELETE FROM universal_rag_vectors WHERE doc_id = ?;", (doc_id,))
            conn.commit()
        finally:
            conn.close()

    def clear_all(self) -> None:
        conn = self._connect()
        try:
            conn.execute("DELETE FROM universal_rag_vectors;")
            conn.commit()
        finally:
            conn.close()
