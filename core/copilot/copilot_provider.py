# -*- coding: utf-8 -*-
"""
core.copilot.copilot_provider — Polymorphic Hybrid LLM Connector for Antigravity Office Suite.

Supports two primary channels via BaseCopilotProvider:
1. LocalOllamaProvider (Default for air-gapped / enterprise privacy):
   Connects to OpenAI-compatible local endpoint (http://localhost:11434/v1/chat/completions)
   running Qwen 2.5 Coder / Llama 3.2.
2. GoogleGeminiProvider (High-Context Cloud Connector):
   Connects to Google Gemini API (1M-2M context window) for large PDF/Word/Excel analysis.
3. Deterministic RAG Fallback:
   When offline or when no LLM daemon/API key is active, synthesizes grounded responses
   and Action Cards directly from retrieved FTS5 context chunks.
"""

from __future__ import annotations

import abc
import json
import os
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import asdict, dataclass, field
from typing import Any, Dict, Iterator, List, Optional


@dataclass
class CopilotActionCard:
    """Represents an executable UI Action Card suggested by the AI Copilot."""

    action_id: str
    title: str
    description: str
    command_type: str  # e.g. 'open_modal', 'switch_tab', 'open_viewer'
    payload: Dict[str, Any] = field(default_factory=dict)
    badge: str = "AI Action"

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class CopilotResponse:
    """Structured response returned by any Copilot provider."""

    success: bool
    provider: str
    model: str
    answer: str
    action_cards: List[CopilotActionCard] = field(default_factory=list)
    citations: List[Dict[str, Any]] = field(default_factory=list)
    latency_ms: float = 0.0
    fallback_used: bool = False
    error: Optional[str] = None

    def to_dict(self) -> Dict[str, Any]:
        return {
            "success": self.success,
            "provider": self.provider,
            "model": self.model,
            "answer": self.answer,
            "action_cards": [c.to_dict() for c in self.action_cards],
            "citations": self.citations,
            "latency_ms": round(self.latency_ms, 2),
            "fallback_used": self.fallback_used,
            "error": self.error,
        }


SYSTEM_COPILOT_PROMPT = (
    "Bạn là Antigravity AI Copilot — Trợ lý chuyên gia Tin học Văn phòng cho Antigravity Office Suite. "
    "Bạn hỗ trợ người dùng chuẩn hóa Word theo Nghị định 30/2020/NĐ-CP, biên tập văn phong & hành văn tiếng Việt "
    "(Hành chính, Học thuật, Doanh nghiệp, Pháp lý, Kỹ thuật) & trộn thư Mail Merge ({{SoTien:vn_words}}), "
    "xử lý dữ liệu Excel (làm sạch tên/SĐT/CCCD, khử trùng lặp, Pivot + biểu đồ, nối file XLOOKUP, 57 công thức & AST Evaluator), "
    "xử lý PDF Pro (17 công cụ: ghép/tách, nén, đóng dấu giáp lai, ký số PAdES/PKCS#7, PDF/A-2b), "
    "tổng hợp PowerPoint 16:9 và chế bản in ấn công nghiệp (Vector Grayscale, Booklet Creep). "
    "Hãy trả lời ngắn gọn, chính xác, trích dẫn nguồn từ ngữ cảnh được cung cấp."
)


def infer_action_cards(prompt: str, context_chunks: Optional[List[Dict[str, Any]]] = None) -> List[CopilotActionCard]:
    """Infers contextual Web Studio Action Cards from pure Office IT user intent keywords."""
    q = (prompt or "").lower()
    cards: List[CopilotActionCard] = []

    if any(k in q for k in ("in ấn", "in tài liệu", "print", "booklet", "grayscale", "khay giấy")):
        cards.append(
            CopilotActionCard(
                action_id="act_print_studio",
                title="Mở Trạm In Ấn Công Nghiệp (Print Studio)",
                description="Cấu hình Vector Grayscale (/DeviceGray), bù trượt gáy sách Booklet Creep và chọn khay nạp giấy DEVMODE.",
                command_type="open_modal",
                payload={"target": "modal-print", "modal": "print"},
                badge="Print Engine",
            )
        )

    if any(k in q for k in ("trộn thư", "mail merge", "ánh xạ", "hợp đồng hàng loạt", "vn_words", "đọc tiền")):
        cards.append(
            CopilotActionCard(
                action_id="act_mail_merge",
                title="Ánh Xạ Trường & Trộn Thư (Batch Mail Merge)",
                description="Nối biến {{token}}, {{SoTien:vn_words}} từ mẫu Word với dữ liệu Excel/CSV/JSON hàng loạt.",
                command_type="switch_tab",
                payload={"tab": "documents", "subtab": "mailmerge", "tool_id": "word-mail-merge"},
                badge="Mail Merge",
            )
        )

    if any(k in q for k in ("văn phong", "hành văn", "diễn đạt", "câu chữ", "chỉnh văn", "viết lại văn", "writing style")):
        cards.append(
            CopilotActionCard(
                action_id="act_writing_style",
                title="Chuẩn hóa Văn phong & Hành văn (Word Studio)",
                description="Phân tích và biên tập câu chữ theo 5 ngữ vực chuẩn (Hành chính NĐ30, Học thuật, Doanh nghiệp, Pháp lý, Kỹ thuật).",
                command_type="switch_tab",
                payload={"tab": "documents", "subtab": "wordstudio", "tool_id": "word-polish"},
                badge="Văn phong",
            )
        )

    if any(k in q for k in ("nghị định 30", "nđ30", "văn bản hành chính", "quốc hiệu", "ghép word", "tách word", "watermark word", "số trang word")):
        is_merge_split = any(k in q for k in ("ghép word", "tách word", "watermark word"))
        word_tool = "word-merge-split" if is_merge_split else "word-polish"
        word_subtab = "wordmergesplit" if is_merge_split else "wordstudio"
        cards.append(
            CopilotActionCard(
                action_id="act_word_studio",
                title="Mở Word Hành Chính NĐ 30/2020 & Tiện Ích",
                description="Chuẩn hóa thể thức Nghị định 30/2020/NĐ-CP, ghép/tách văn bản Word, đánh số trang X/Y và đóng dấu Watermark.",
                command_type="switch_tab",
                payload={"tab": "documents", "subtab": word_subtab, "tool_id": word_tool},
                badge="Word NĐ30",
            )
        )

    if any(k in q for k in ("pdf", "giáp lai", "ký số", "pdf/a", "nén pdf", "ghép pdf", "tách pdf", "flatten")):
        cards.append(
            CopilotActionCard(
                action_id="act_pdf_pro",
                title="Mở PDF Pro Studio (17 Công Cụ)",
                description="Ghép/tách trang, nén PDF, đóng dấu giáp lai, ký số PKCS#7/PAdES, chuyển Ảnh ↔ PDF và chuẩn PDF/A-2b.",
                command_type="switch_tab",
                payload={"tab": "documents", "subtab": "pdftools", "tool_id": "pdf-pro"},
                badge="PDF Pro 17",
            )
        )

    if any(k in q for k in ("xlookup", "pivot", "làm sạch", "trùng lặp", "tách cột", "gộp cột", "nối file", "power tool")):
        cards.append(
            CopilotActionCard(
                action_id="act_xlsx_power",
                title="Mở Excel Power Data Suite & Pivot/XLOOKUP",
                description="Chuẩn hóa Tên/SĐT/CCCD VN, khử trùng lặp, tách/gộp cột, Pivot Chart tự động và nối file XLOOKUP không cần code.",
                command_type="switch_tab",
                payload={"tab": "spreadsheet", "subtab": "powertools", "tool_id": "excel-power"},
                badge="Excel Power",
            )
        )

    if any(k in q for k in ("theo dõi công việc", "daily report", "task_tracking", "project_tracking", "tiến độ")):
        cards.append(
            CopilotActionCard(
                action_id="act_xlsx_tracker",
                title="Mở Sổ Theo Dõi Công Việc & Báo Cáo Ngày",
                description="Quản lý danh mục đầu việc Excel và đồng bộ tự động Daily Report (project_tracking.xlsx / task_tracking.xlsx).",
                command_type="switch_tab",
                payload={"tab": "spreadsheet", "subtab": "tracker", "tool_id": "excel-tracker"},
                badge="Work Tracker",
            )
        )

    if any(k in q for k in ("công thức", "excel", "xlsx", "bảng tính", "sumif", "12 cổng", "ast")):
        is_qa = "12 cổng" in q and "công thức" not in q
        cards.append(
            CopilotActionCard(
                action_id="act_spreadsheet_studio",
                title="Mở Spreadsheet Studio & 57 Công Thức Excel",
                description="Kiểm định 12 cổng chất lượng, tính toán công thức AST ngoại tuyến và tra cứu 57 công thức thực chiến.",
                command_type="switch_tab",
                payload={
                    "tab": "spreadsheet",
                    "subtab": "qa" if is_qa else "validator",
                    "tool_id": "qa-security" if is_qa else "excel-formulas",
                },
                badge="Excel Studio",
            )
        )

    if any(k in q for k in ("ocr", "scan", "chữ ký ảnh", "nhận dạng")):
        cards.append(
            CopilotActionCard(
                action_id="act_ocr_vn",
                title="Mở OCR Tiếng Việt & Phục Hồi Bản Scan",
                description="Khử dấu đỏ HSV, cân nghiêng và trích xuất văn bản tiếng Việt sang Word/Markdown.",
                command_type="switch_tab",
                payload={"tab": "documents", "subtab": "ocr", "tool_id": "ocr-vietnamese"},
                badge="OCR Việt",
            )
        )

    if any(k in q for k in ("làm nét ảnh", "tăng nét", "nâng độ phân giải", "phẳng ảnh", "phục chế ảnh", "enhance photo", "4x")):
        cards.append(
            CopilotActionCard(
                action_id="act_scan_enhance",
                title="Mở Làm Phẳng & Tăng Nét Ảnh (4x)",
                description="Tự động bắt 4 góc nắn phẳng ảnh chụp, khử nhòe quang học Richardson-Lucy không ghép mặt giả & xuất 300 DPI.",
                command_type="switch_tab",
                payload={"tab": "documents", "subtab": "scanenhance", "tool_id": "scan-enhance"},
                badge="Photo 4x",
            )
        )

    if any(k in q for k in ("chuyển đổi", "convert", "word sang pdf", "pdf sang word", "email", ".eml", ".msg", "outlook")):
        cards.append(
            CopilotActionCard(
                action_id="act_convert",
                title="Mở Bộ Chuyển Đổi Tài Liệu Đa Năng & Email",
                description="Chuyển đổi qua lại PDF ↔ Word ↔ Markdown/HTML, Excel .XLSB và Email (.EML / .MSG + tách đính kèm ZIP).",
                command_type="switch_tab",
                payload={"tab": "documents", "subtab": "email" if any(m in q for m in ("email", ".eml", ".msg", "outlook")) else "convert", "tool_id": "convert-universal"},
                badge="Converter",
            )
        )

    if any(k in q for k in ("slide", "pptx", "powerpoint", "thuyết trình")):
        cards.append(
            CopilotActionCard(
                action_id="act_pptx",
                title="Mở Trình Tạo Slide 16:9 (Presentation Studio)",
                description="Chuyển đổi đề cương Word/Markdown thành slide 16:9 giữ nguyên tỉ lệ hình ảnh.",
                command_type="switch_tab",
                payload={"tab": "visual", "subtab": "pptx", "tool_id": "presentation-studio"},
                badge="Slide 16:9",
            )
        )

    if any(k in q for k in ("xem trước", "preview", "viewer", "đọc file", "mở file")):
        first_file = None
        if context_chunks:
            for c in context_chunks:
                if c.get("filename"):
                    first_file = c.get("filename")
                    break
        cards.append(
            CopilotActionCard(
                action_id="act_doc_viewer",
                title="Mở Trình Xem Tài Liệu Trực Tiếp (In-Browser Viewer)",
                description="Xem trước DOCX, XLSX, PDF ngay trên trình duyệt với hiệu ứng G3 Shimmer Skeleton.",
                command_type="open_viewer",
                payload={"filename": first_file or "", "tool_id": "convert-universal"},
                badge="Viewer G3",
            )
        )

    if any(k in q for k in ("làm sạch trước khi gửi", "clean before send", "kiểm toán an ninh", "rủi ro", "bảo mật", "pii", "macro")):
        cards.append(
            CopilotActionCard(
                action_id="act_exec_clean_before_send",
                title="Thực thi ngay: Làm sạch trước khi gửi (Clean Before Send)",
                description="Chạy tức thì kiểm định & tẩy rửa macro, metadata, comments trên tệp hiện tại.",
                command_type="execute_tool",
                payload={"endpoint": "/api/security/clean-before-send", "tool_id": "qa-security"},
                badge="Chạy 1-Click",
            )
        )

    if any(k in q for k in ("kiểm tra công thức", "tính lại excel", "ast eval", "lỗi công thức", "evaluate")):
        cards.append(
            CopilotActionCard(
                action_id="act_exec_xlsx_eval",
                title="Thực thi ngay: Tính & Nạp Cached Values (<v>) Excel",
                description="Đánh giá công thức AST ngoại tuyến và ghi giá trị tính toán vào file .xlsx hiện tại.",
                command_type="execute_tool",
                payload={"endpoint": "/api/xlsx/eval", "tool_id": "excel-power"},
                badge="Chạy 1-Click",
            )
        )

    if not cards:
        cards.append(
            CopilotActionCard(
                action_id="act_qa_audit",
                title="Chạy Kiểm Toán Tài Liệu 13 Cổng (Unified QA Audit)",
                description="Kiểm tra toàn diện cấu trúc OpenXML, bảng biểu, công thức Excel và bảo mật tài liệu.",
                command_type="switch_tab",
                payload={"tab": "documents", "subtab": "qa", "tool_id": "qa-security"},
                badge="QA Audit",
            )
        )

    return cards


def synthesize_offline_answer(prompt: str, context_chunks: Optional[List[Dict[str, Any]]] = None) -> str:
    """Synthesizes a deterministic, grounded answer from FTS5 RAG chunks when LLM is offline."""
    clean_prompt = (prompt or "").strip()
    chunks = context_chunks or []
    if not chunks:
        return (
            "Đã tiếp nhận yêu cầu: **\"" + clean_prompt + "\"**.\n\n"
            "Hiện tại hệ thống đang hoạt động ở chế độ **Local-First Offline**. "
            "Bạn có thể nạp tài liệu Word, Excel hoặc PDF lên để lập chỉ mục vào **Universal RAG (SQLite FTS5)** "
            "hoặc kích hoạt trực tiếp các công cụ Tin học Văn phòng thông qua **Thẻ Hành Động (Action Cards)** bên dưới."
        )

    lines = [
        f"Dưới đây là kết quả phân tích từ **{len(chunks)} phân đoạn tài liệu** khớp nhất trong kho tri thức cục bộ (Universal FTS5 RAG):\n"
    ]
    for idx, ch in enumerate(chunks[:4], start=1):
        fname = ch.get("filename") or ch.get("doc_id") or f"Tài liệu #{idx}"
        sec = ch.get("section_title") or "Nội dung chính"
        snippet = (ch.get("snippet") or ch.get("content") or "").strip()
        if len(snippet) > 320:
            snippet = snippet[:320].rstrip() + "..."
        lines.append(f"{idx}. **[{fname} — {sec}]**: {snippet}")

    lines.append("\nBạn có thể chọn các **Thẻ Hành Động (Action Cards)** bên dưới để mở nhanh công cụ văn phòng tương ứng.")
    return "\n".join(lines)


class BaseCopilotProvider(abc.ABC):
    """Abstract base interface for all AI Copilot LLM connectors."""

    provider_name: str = "base"

    @abc.abstractmethod
    def generate_response(
        self,
        prompt: str,
        context_chunks: Optional[List[Dict[str, Any]]] = None,
        system_prompt: Optional[str] = None,
    ) -> CopilotResponse:
        """Generates a response with optional RAG context and Action Cards."""

    @abc.abstractmethod
    def health_check(self) -> Dict[str, Any]:
        """Checks connectivity and readiness of the underlying LLM endpoint."""


class LocalOllamaProvider(BaseCopilotProvider):
    """
    Local Offline LLM Provider connecting to an OpenAI-compatible local server (Ollama / vLLM).
    Ensures 100% document privacy on the workstation.
    """

    provider_name = "local_ollama"

    def __init__(
        self,
        base_url: Optional[str] = None,
        model: Optional[str] = None,
        timeout: float = 8.0,
    ) -> None:
        raw_url = (
            base_url
            or os.environ.get("OLLAMA_BASE_URL")
            or "http://localhost:11434/v1"
        ).strip().rstrip("/")
        self.base_url = raw_url if raw_url.endswith("/v1") else f"{raw_url}/v1"
        self.model = model or os.environ.get("OLLAMA_MODEL") or "qwen2.5-coder:7b"
        self.timeout = timeout

    def health_check(self) -> Dict[str, Any]:
        models_url = f"{self.base_url}/models"
        req = urllib.request.Request(models_url, method="GET")
        try:
            with urllib.request.urlopen(req, timeout=1.5) as resp:
                status = resp.getcode()
                return {
                    "online": status == 200,
                    "provider": self.provider_name,
                    "base_url": self.base_url,
                    "model": self.model,
                }
        except Exception as exc:
            return {
                "online": False,
                "provider": self.provider_name,
                "base_url": self.base_url,
                "model": self.model,
                "fallback_ready": True,
                "detail": str(exc),
            }

    def stream_response(
        self,
        prompt: str,
        context_chunks: Optional[List[Dict[str, Any]]] = None,
        system_prompt: Optional[str] = None,
    ) -> Iterator[Dict[str, Any]]:
        """Stream response events (`meta`, `delta`, `done`) with live Ollama SSE or offline fallback."""
        t0 = time.perf_counter()
        chunks = context_chunks or []
        action_cards = [c.to_dict() for c in infer_action_cards(prompt, chunks)]
        citations = [
            {
                "doc_id": c.get("doc_id", ""),
                "filename": c.get("filename", ""),
                "section_title": c.get("section_title", ""),
            }
            for c in chunks[:5]
        ]
        yield {
            "type": "meta",
            "provider": self.provider_name,
            "model": self.model,
            "action_cards": action_cards,
            "citations": citations,
        }

        context_text = "\n\n".join(
            f"[{c.get('filename', 'Doc')} - {c.get('section_title', '')}]: {c.get('content', '')}"
            for c in chunks[:5]
        )
        user_content = prompt if not context_text else f"Ngữ cảnh tài liệu:\n{context_text}\n\nCâu hỏi: {prompt}"
        payload = {
            "model": self.model,
            "messages": [
                {"role": "system", "content": system_prompt or SYSTEM_COPILOT_PROMPT},
                {"role": "user", "content": user_content},
            ],
            "temperature": 0.2,
            "stream": True,
        }
        req = urllib.request.Request(
            f"{self.base_url}/chat/completions",
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        emitted_any = False
        try:
            with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                for raw_line in resp:
                    line = raw_line.decode("utf-8", errors="ignore").strip()
                    if not line or not line.startswith("data:"):
                        continue
                    data_str = line[5:].strip()
                    if data_str == "[DONE]":
                        break
                    try:
                        parsed = json.loads(data_str)
                        delta = parsed.get("choices", [{}])[0].get("delta", {}).get("content", "")
                        if delta:
                            emitted_any = True
                            yield {"type": "delta", "text": delta}
                    except Exception:
                        continue
            if not emitted_any:
                fallback = synthesize_offline_answer(prompt, chunks)
                for word_chunk in [fallback[i : i + 64] for i in range(0, len(fallback), 64)]:
                    yield {"type": "delta", "text": word_chunk}
            yield {
                "type": "done",
                "provider": self.provider_name,
                "model": self.model,
                "fallback_used": not emitted_any,
                "latency_ms": round((time.perf_counter() - t0) * 1000.0, 2),
            }
        except Exception as exc:
            if not emitted_any:
                fallback = synthesize_offline_answer(prompt, chunks)
                for chunk_txt in [fallback[i : i + 64] for i in range(0, len(fallback), 64)]:
                    yield {"type": "delta", "text": chunk_txt}
                yield {
                    "type": "done",
                    "provider": self.provider_name,
                    "model": f"{self.model} (Offline RAG Synthesis)",
                    "fallback_used": True,
                    "error": str(exc),
                    "latency_ms": round((time.perf_counter() - t0) * 1000.0, 2),
                }
            else:
                yield {"type": "error", "error": str(exc)}
                yield {
                    "type": "done",
                    "provider": self.provider_name,
                    "model": self.model,
                    "fallback_used": False,
                    "error": str(exc),
                    "latency_ms": round((time.perf_counter() - t0) * 1000.0, 2),
                }

    def generate_response(
        self,
        prompt: str,
        context_chunks: Optional[List[Dict[str, Any]]] = None,
        system_prompt: Optional[str] = None,
    ) -> CopilotResponse:
        t0 = time.perf_counter()
        chunks = context_chunks or []
        action_cards = infer_action_cards(prompt, chunks)
        citations = [
            {
                "doc_id": c.get("doc_id", ""),
                "filename": c.get("filename", ""),
                "section_title": c.get("section_title", ""),
            }
            for c in chunks[:5]
        ]

        context_text = "\n\n".join(
            f"[{c.get('filename', 'Doc')} - {c.get('section_title', '')}]: {c.get('content', '')}"
            for c in chunks[:5]
        )
        user_content = prompt if not context_text else f"Ngữ cảnh tài liệu:\n{context_text}\n\nCâu hỏi: {prompt}"

        payload = {
            "model": self.model,
            "messages": [
                {"role": "system", "content": system_prompt or SYSTEM_COPILOT_PROMPT},
                {"role": "user", "content": user_content},
            ],
            "temperature": 0.2,
            "stream": False,
        }

        chat_url = f"{self.base_url}/chat/completions"
        data_bytes = json.dumps(payload).encode("utf-8")
        req = urllib.request.Request(
            chat_url,
            data=data_bytes,
            headers={"Content-Type": "application/json"},
            method="POST",
        )

        try:
            with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                raw = resp.read().decode("utf-8")
                parsed = json.loads(raw)
                choices = parsed.get("candidates") if False else (parsed.get("choices") or [])
                first_msg = (choices[0].get("message") or {}) if choices and isinstance(choices[0], dict) else {}
                answer = str(first_msg.get("content") or "")
                used_fallback = False
                if not answer:
                    answer = synthesize_offline_answer(prompt, chunks)
                    used_fallback = True
                elapsed = (time.perf_counter() - t0) * 1000.0
                return CopilotResponse(
                    success=True,
                    provider=self.provider_name,
                    model=f"{self.model} (Offline RAG Synthesis)" if used_fallback else self.model,
                    answer=answer,
                    action_cards=action_cards,
                    citations=citations,
                    latency_ms=elapsed,
                    fallback_used=used_fallback,
                )
        except Exception as exc:
            elapsed = (time.perf_counter() - t0) * 1000.0
            fallback_ans = synthesize_offline_answer(prompt, chunks)
            return CopilotResponse(
                success=True,
                provider=self.provider_name,
                model=f"{self.model} (Offline RAG Synthesis)",
                answer=fallback_ans,
                action_cards=action_cards,
                citations=citations,
                latency_ms=elapsed,
                fallback_used=True,
                error=str(exc),
            )


class GoogleGeminiProvider(BaseCopilotProvider):
    """
    Cloud High-Context LLM Provider using Google Gemini API (1M-2M token window)
    for analyzing large Word/Excel/PDF office documents.
    """

    provider_name = "cloud_gemini"

    def __init__(
        self,
        api_key: Optional[str] = None,
        model: Optional[str] = None,
        timeout: float = 15.0,
    ) -> None:
        self.api_key = (
            api_key
            or os.environ.get("GEMINI_API_KEY")
            or os.environ.get("GOOGLE_API_KEY")
            or ""
        ).strip()
        self.model = model or os.environ.get("GEMINI_MODEL") or "gemini-2.5-flash"
        self.timeout = timeout

    def health_check(self) -> Dict[str, Any]:
        has_key = bool(self.api_key)
        return {
            "online": has_key,
            "provider": self.provider_name,
            "model": self.model,
            "api_key_configured": has_key,
            "fallback_ready": True,
        }

    def generate_response(
        self,
        prompt: str,
        context_chunks: Optional[List[Dict[str, Any]]] = None,
        system_prompt: Optional[str] = None,
    ) -> CopilotResponse:
        t0 = time.perf_counter()
        chunks = context_chunks or []
        action_cards = infer_action_cards(prompt, chunks)
        citations = [
            {
                "doc_id": c.get("doc_id", ""),
                "filename": c.get("filename", ""),
                "section_title": c.get("section_title", ""),
            }
            for c in chunks[:8]
        ]

        if not self.api_key:
            elapsed = (time.perf_counter() - t0) * 1000.0
            return CopilotResponse(
                success=True,
                provider=self.provider_name,
                model=f"{self.model} (Offline RAG Synthesis)",
                answer=synthesize_offline_answer(prompt, chunks),
                action_cards=action_cards,
                citations=citations,
                latency_ms=elapsed,
                fallback_used=True,
                error="GEMINI_API_KEY is not configured; used local RAG synthesis.",
            )

        context_text = "\n\n".join(
            f"[{c.get('filename', 'Doc')} - {c.get('section_title', '')}]: {c.get('content', '')}"
            for c in chunks[:8]
        )
        full_prompt = (
            f"{system_prompt or SYSTEM_COPILOT_PROMPT}\n\n"
            f"Ngữ cảnh tài liệu:\n{context_text}\n\n"
            f"Yêu cầu của người dùng: {prompt}"
        )

        safe_model = urllib.parse.quote(str(self.model or "gemini-2.5-flash"), safe="")
        endpoint = (
            f"https://generativelanguage.googleapis.com/v1beta/models/"
            f"{safe_model}:generateContent"
        )
        payload = {
            "contents": [{"parts": [{"text": full_prompt}]}],
            "generationConfig": {"temperature": 0.2},
        }
        req = urllib.request.Request(
            endpoint,
            data=json.dumps(payload).encode("utf-8"),
            headers={
                "Content-Type": "application/json",
                "x-goog-api-key": self.api_key,
            },
            method="POST",
        )

        try:
            with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                raw = resp.read().decode("utf-8")
                parsed = json.loads(raw)
                candidates = parsed.get("candidates") or []
                first_cand = candidates[0] if candidates and isinstance(candidates[0], dict) else {}
                content_obj = first_cand.get("content") or {}
                parts = content_obj.get("parts") or [] if isinstance(content_obj, dict) else []
                visible_texts = [
                    str(part.get("text"))
                    for part in parts
                    if isinstance(part, dict) and not part.get("thought") and part.get("text")
                ]
                answer = "".join(visible_texts).strip()
                used_fallback = False
                if not answer:
                    answer = synthesize_offline_answer(prompt, chunks)
                    used_fallback = True
                elapsed = (time.perf_counter() - t0) * 1000.0
                return CopilotResponse(
                    success=True,
                    provider=self.provider_name,
                    model=f"{self.model} (Offline RAG Synthesis)" if used_fallback else self.model,
                    answer=answer,
                    action_cards=action_cards,
                    citations=citations,
                    latency_ms=elapsed,
                    fallback_used=used_fallback,
                )
        except Exception as exc:
            elapsed = (time.perf_counter() - t0) * 1000.0
            err_msg = str(exc)
            if self.api_key and self.api_key in err_msg:
                err_msg = err_msg.replace(self.api_key, "***")
            return CopilotResponse(
                success=True,
                provider=self.provider_name,
                model=f"{self.model} (Offline RAG Synthesis)",
                answer=synthesize_offline_answer(prompt, chunks),
                action_cards=action_cards,
                citations=citations,
                latency_ms=elapsed,
                fallback_used=True,
                error=err_msg,
            )


class CopilotOrchestrator:
    """
    Polymorphic adapter selector supporting 'local', 'cloud', and 'hybrid' modes.
    """

    def __init__(
        self,
        default_mode: Optional[str] = None,
        local_provider: Optional[LocalOllamaProvider] = None,
        cloud_provider: Optional[GoogleGeminiProvider] = None,
    ) -> None:
        self.default_mode = (
            default_mode
            or os.environ.get("COPILOT_PROVIDER")
            or "local"
        ).lower()
        self.local_provider = local_provider or LocalOllamaProvider()
        self.cloud_provider = cloud_provider or GoogleGeminiProvider()

    def get_provider(self, mode: Optional[str] = None, context_length: int = 0) -> BaseCopilotProvider:
        target = (mode or self.default_mode).lower()
        if target in ("cloud", "gemini", "cloud_gemini"):
            return self.cloud_provider
        if target == "hybrid":
            # Route large contexts (> 16,000 chars) to Gemini Cloud if API key is present
            if context_length > 16000 and self.cloud_provider.api_key:
                return self.cloud_provider
            return self.local_provider
        return self.local_provider

    def chat(
        self,
        prompt: str,
        context_chunks: Optional[List[Dict[str, Any]]] = None,
        mode: Optional[str] = None,
        system_prompt: Optional[str] = None,
    ) -> CopilotResponse:
        chunks = context_chunks or []
        total_chars = sum(len(str(c.get("content", ""))) for c in chunks) + len(prompt or "")
        provider = self.get_provider(mode=mode, context_length=total_chars)
        return provider.generate_response(
            prompt=prompt,
            context_chunks=chunks,
            system_prompt=system_prompt,
        )

    def stream_chat(
        self,
        prompt: str,
        context_chunks: Optional[List[Dict[str, Any]]] = None,
        mode: Optional[str] = None,
        system_prompt: Optional[str] = None,
    ) -> Iterator[Dict[str, Any]]:
        """Yield SSE token/meta/done events via Ollama stream or deterministic offline fallback."""
        chunks = context_chunks or []
        total_chars = sum(len(str(c.get("content", ""))) for c in chunks) + len(prompt or "")
        provider = self.get_provider(mode=mode, context_length=total_chars)
        if hasattr(provider, "stream_response"):
            yield from provider.stream_response(
                prompt=prompt,
                context_chunks=chunks,
                system_prompt=system_prompt,
            )
            return

        resp = provider.generate_response(prompt=prompt, context_chunks=chunks, system_prompt=system_prompt)
        yield {
            "type": "meta",
            "provider": resp.provider,
            "model": resp.model,
            "action_cards": [c.to_dict() for c in resp.action_cards],
            "citations": resp.citations,
        }
        for i in range(0, len(resp.answer), 64):
            yield {"type": "delta", "text": resp.answer[i : i + 64]}
        yield {
            "type": "done",
            "provider": resp.provider,
            "model": resp.model,
            "fallback_used": resp.fallback_used,
            "latency_ms": round(resp.latency_ms, 2),
        }

    def rewrite_style(
        self,
        text: str,
        style_id: str = "hanh_chinh",
        mode: Optional[str] = None,
        refine_mode: str = "safe",
        use_ai: bool = True,
        document_type: Optional[str] = None,
        instructions: Optional[str] = None,
        context_chunks: Optional[List[Dict[str, Any]]] = None,
    ) -> Dict[str, Any]:
        """Rewrite prose in a target writing style using Hybrid AI with deterministic offline fallback."""
        from core.writing_style import rewrite_with_style

        res = rewrite_with_style(
            text=text,
            style_id=style_id,
            mode=refine_mode,
            use_ai=use_ai,
            copilot_mode=mode or self.default_mode,
            document_type=document_type,
            instructions=instructions,
            context_chunks=context_chunks,
        )
        return res.to_dict()

    def status(self) -> Dict[str, Any]:
        return {
            "default_mode": self.default_mode,
            "local": self.local_provider.health_check(),
            "cloud": self.cloud_provider.health_check(),
        }

