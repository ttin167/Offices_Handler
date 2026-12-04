# -*- coding: utf-8 -*-
"""
server.mcp.prompts — MCP v2 Reusable Office Prompt Templates (`prompts/list`, `prompts/get`).
"""

from __future__ import annotations

from typing import Any, Dict, List, Optional

PROMPT_CATALOG: Dict[str, Dict[str, Any]] = {
    "nd30_official_document": {
        "name": "nd30_official_document",
        "description": "Chuẩn hóa văn bản hành chính tiếng Việt theo Nghị định 30/2020/NĐ-CP và kiểm tra QA.",
        "arguments": [
            {"name": "file_path", "description": "Đường dẫn tới tệp .docx cần chuẩn hóa", "required": True},
            {"name": "doc_type", "description": "Loại văn bản (Công văn, Quyết định, Báo cáo, Tờ trình)", "required": False},
        ],
        "template": (
            "Hãy kiểm tra và chuẩn hóa tài liệu Word '{file_path}' (loại: {doc_type}) theo Nghị định 30/2020/NĐ-CP:\n"
            "1. Gọi `doc_writing_style` với `action='analyze'` và `style='hanh_chinh'` để rà soát hành văn.\n"
            "2. Gọi `docx_polish` với `preset='nd30'`, bật `hide_first_page_number=true`.\n"
            "3. Gọi `doc_clean_before_send` trước khi bàn giao để bảo đảm sạch revisions & metadata."
        ),
    },
    "excel_reconcile_audit": {
        "name": "excel_reconcile_audit",
        "description": "Đối soát 2 bảng tính Excel theo khóa chính, xử lý ô gộp và kiểm định công thức AST.",
        "arguments": [
            {"name": "left_path", "description": "Bảng tính thứ nhất (.xlsx)", "required": True},
            {"name": "right_path", "description": "Bảng tính thứ hai (.xlsx)", "required": True},
            {"name": "key_column", "description": "Tên cột khóa đối soát (vd: MaNV, SoHD)", "required": False},
        ],
        "template": (
            "Thực hiện quy trình đối soát 2 bảng tính '{left_path}' và '{right_path}' theo cột '{key_column}':\n"
            "1. Chuẩn hóa bảng nguồn nếu có merged cells bằng `xlsx_unmerge_and_fill`.\n"
            "2. Chạy `xlsx_reconcile_key` và `xlsx_diff_visual` để xuất báo cáo sai lệch.\n"
            "3. Chạy `xlsx_evaluate_formulas` để đảm bảo toàn bộ thẻ <v> được tính sẵn chính xác."
        ),
    },
    "security_clean_before_send": {
        "name": "security_clean_before_send",
        "description": "Kiểm định bảo mật Cloudflare CDR, bóc tách macro/DDE/PII và làm sạch tài liệu 1-click.",
        "arguments": [
            {"name": "file_path", "description": "Tệp văn phòng cần kiểm định trước khi gửi", "required": True},
        ],
        "template": (
            "Kiểm định an ninh toàn diện cho tệp '{file_path}':\n"
            "1. Gọi `doc_security_audit` với `sanitize=false` để phát hiện `ERR_SEC_001`..`ERR_SEC_007`.\n"
            "2. Nếu có rủi ro, thực thi `doc_clean_before_send` để tạo bản phát hành sạch gửi đối tác."
        ),
    },
    "pdf_legal_sign_flow": {
        "name": "pdf_legal_sign_flow",
        "description": "Chuẩn hóa PDF/A-2b, đóng dấu giáp lai đa trang và ký số PKCS#7 / USB Token.",
        "arguments": [
            {"name": "pdf_path", "description": "Đường dẫn tệp PDF cần hoàn thiện pháp lý", "required": True},
        ],
        "template": (
            "Hoàn thiện bộ hồ sơ PDF pháp lý cho '{pdf_path}':\n"
            "1. Kiểm tra chứng thư Windows Store qua `pdf_list_win_certs` (nếu dùng USB Token).\n"
            "2. Đóng dấu giáp lai qua `pdf_quick_tools` (`action='giap-lai'`), sau đó ký số qua `pdf_crypto_sign_and_pdfa`.\n"
            "3. Xác minh lại tính toàn vẹn ByteRange bằng `pdf_verify_signature`."
        ),
    },
}


def list_prompts() -> List[Dict[str, Any]]:
    return [
        {
            "name": spec["name"],
            "description": spec["description"],
            "arguments": spec["arguments"],
        }
        for spec in PROMPT_CATALOG.values()
    ]


def get_prompt(name: str, arguments: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    spec = PROMPT_CATALOG.get(name)
    if spec is None:
        raise ValueError(f"Unknown MCP prompt: '{name}'")
    args = arguments or {}
    safe_ctx = {
        "file_path": args.get("file_path", "<file_path>"),
        "doc_type": args.get("doc_type", "Công văn hành chính"),
        "left_path": args.get("left_path", "<left.xlsx>"),
        "right_path": args.get("right_path", "<right.xlsx>"),
        "key_column": args.get("key_column", "MaNV"),
        "pdf_path": args.get("pdf_path", "<document.pdf>"),
    }
    text = spec["template"].format(**safe_ctx)
    return {
        "description": spec["description"],
        "messages": [
            {
                "role": "user",
                "content": {"type": "text", "text": text},
            }
        ],
    }
