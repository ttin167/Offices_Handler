# -*- coding: utf-8 -*-
"""
core.contracts — Single Source of Truth for Cross-Layer Typed Contracts (v6.0.0).

Defines:
1. Python `TypedDict` contracts shared across `core/`, `server/`, `cli/`, and `mcp`.
2. Lightweight zero-dependency runtime contract validator (`validate_payload_against_schema`)
   used by `server.schema_validator`.
3. Canonical TypeScript interface specifications exported deterministically to
   `src/types/api.ts` via `tools/export_ts_contracts.py`.

Strictly Layer 3 (`core/`): zero imports from `server/`, `cli/`, or `ui/`.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Dict, List, Literal, Optional, Sequence, Tuple, TypedDict


# ---------------------------------------------------------------------------
# 1. Python TypedDict Contracts
# ---------------------------------------------------------------------------


class ApiResponseBase(TypedDict, total=False):
    success: bool
    error: str
    message: str


class UploadedFileItem(TypedDict, total=False):
    file_path: str
    filename: str
    size: int
    preview_url: str


class UploadResponse(ApiResponseBase, total=False):
    filepath: str
    file_path: str
    filename: str
    output_file: str
    size: int
    preview_url: str
    files: List[UploadedFileItem]
    first_file: Optional[UploadedFileItem]


JobStatusLiteral = Literal["pending", "running", "completed", "failed", "cancelled"]


class JobSubmitResponse(ApiResponseBase, total=False):
    job_id: str
    status: str
    stream_url: str
    status_url: str


class JobStatusResponse(ApiResponseBase, total=False):
    job_id: str
    action: str
    status: JobStatusLiteral
    progress: float
    message: str
    result: Dict[str, Any]


class HealthResponse(TypedDict, total=False):
    status: str
    service: str
    version: str
    local_only: bool
    host: str
    timestamp: int


class SessionPurgeResponse(ApiResponseBase, total=False):
    removed_files: int
    bytes_freed: int
    mb_freed: float
    history_cleared: bool
    details: List[str]


class HistoryItem(TypedDict, total=False):
    id: int
    action: str
    tool: str
    filename: str
    output_name: str
    output_path: str
    file_size: int
    created_at: str
    timestamp: str
    status: str


class DocxRun(TypedDict, total=False):
    text: str
    bold: Optional[bool]
    italic: Optional[bool]
    underline: Optional[bool]
    strike: Optional[bool]
    font_name: Optional[str]
    color: Optional[str]
    font_color: Optional[str]
    font_size_pt: Optional[float]
    font_size: Optional[float]


class DocxSection(TypedDict, total=False):
    section_index: int
    page_width_cm: Optional[float]
    page_height_cm: Optional[float]
    margin_top_cm: Optional[float]
    margin_bottom_cm: Optional[float]
    margin_left_cm: Optional[float]
    margin_right_cm: Optional[float]
    header_text: str
    footer_text: str


class DocxTableCell(TypedDict, total=False):
    row: int
    col: int
    colspan: int
    rowspan: int
    shading: Optional[str]
    fill_color: Optional[str]
    is_header: bool
    vertical_alignment: str
    text: str
    paragraphs: List[Dict[str, Any]]


class DocxBodyElement(TypedDict, total=False):
    type: str
    style_name: str
    alignment: str
    runs: List[DocxRun]
    has_header: bool
    rows: Any
    cols: int
    cells: List[List[DocxTableCell]]
    image_name: str
    alt_text: str
    width_cm: Optional[float]
    height_cm: Optional[float]
    data_uri: str


class DocxSnapshot(TypedDict, total=False):
    default_font: str
    default_size_pt: float
    sections: List[DocxSection]
    body: List[DocxBodyElement]
    stats: Dict[str, Any]


class XlsxCellFormat(TypedDict, total=False):
    font_name: Optional[str]
    font_size: Optional[float]
    bold: bool
    italic: bool
    underline: bool
    font_color: Optional[str]
    fill_color: Optional[str]
    number_format: Optional[str]


class XlsxCellData(TypedDict, total=False):
    address: str
    column_number: int
    value: Any
    formatted_value: str
    formula: Optional[str]
    data_type: str
    format: XlsxCellFormat
    merged: bool
    bold: bool
    italic: bool
    font_color: Optional[str]
    fill_color: Optional[str]
    alignment: str


class XlsxRowData(TypedDict, total=False):
    row_number: int
    cells: List[XlsxCellData]


class XlsxPaginationMeta(TypedDict, total=False):
    total_rows: int
    total_cols: int
    row_offset: int
    row_limit: Optional[int]
    max_cols: Optional[int]
    returned_rows: int
    has_more: bool


class XlsxSheetSnapshot(TypedDict, total=False):
    name: str
    sheet_name: str
    used_range: str
    merged_cells: List[str]
    stats: Dict[str, int]
    pagination: XlsxPaginationMeta
    cells: List[XlsxCellData]
    rows: List[XlsxRowData]


class XlsxSnapshot(TypedDict, total=False):
    source_file: str
    snapshot_version: str
    engine_used: str
    streaming_mode: bool
    pagination: Optional[XlsxPaginationMeta]
    sheets: List[XlsxSheetSnapshot]


class CopilotActionCardContract(TypedDict, total=False):
    action_id: str
    title: str
    description: str
    command_type: str
    payload: Dict[str, Any]
    badge: str


class RagDocumentItem(TypedDict, total=False):
    doc_id: str
    filename: str
    file_type: str
    chunk_count: int
    indexed_at: float


class RagSearchChunk(TypedDict, total=False):
    doc_id: str
    filename: str
    file_type: str
    section_title: str
    chunk_index: int
    content: str
    snippet: str
    score: float


# ---------------------------------------------------------------------------
# 2. Zero-Dependency Lightweight Request/Response Schema Validator
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class FieldRule:
    name: str
    expected_types: Tuple[type, ...]
    required: bool = False
    non_empty_str: bool = False
    choices: Optional[Tuple[Any, ...]] = None


def validate_payload_fields(
    payload: Any,
    rules: Sequence[FieldRule],
) -> Tuple[bool, Optional[str]]:
    """
    Validate an incoming JSON payload dictionary against lightweight `FieldRule` specs.
    Returns `(True, None)` when valid, or `(False, error_message)` on first violation.
    """
    if not isinstance(payload, dict):
        return False, "Invalid JSON payload: expected an object."

    for rule in rules:
        if rule.name not in payload or payload[rule.name] is None:
            if rule.required:
                return False, f"Missing required field: '{rule.name}'."
            continue

        val = payload[rule.name]
        # Guard: bool is a subclass of int in Python
        if isinstance(val, bool) and bool not in rule.expected_types:
            return False, f"Invalid type for '{rule.name}': expected {[t.__name__ for t in rule.expected_types]}, got bool."
        if not isinstance(val, rule.expected_types):
            return (
                False,
                f"Invalid type for '{rule.name}': expected {[t.__name__ for t in rule.expected_types]}, got {type(val).__name__}.",
            )
        if rule.non_empty_str and isinstance(val, str) and not val.strip():
            return False, f"Field '{rule.name}' must not be empty."
        if rule.choices is not None and val not in rule.choices:
            return False, f"Invalid value for '{rule.name}': must be one of {list(rule.choices)}."

    return True, None


# ---------------------------------------------------------------------------
# 3. Canonical TypeScript Contract Definitions (Source for src/types/api.ts)
# ---------------------------------------------------------------------------

AUTO_GEN_HEADER = "// AUTO-GENERATED FROM core/contracts.py - DO NOT EDIT MANUALLY"


@dataclass(frozen=True)
class TsInterfaceSpec:
    name: str
    fields: Tuple[Tuple[str, str, bool], ...]  # (field_name, ts_type, optional)
    extends: Optional[str] = None
    index_signature: Optional[str] = None


TS_CONTRACT_SPECS: Tuple[TsInterfaceSpec, ...] = (
    TsInterfaceSpec(
        name="ApiResponseBase",
        fields=(
            ("success", "boolean", True),
            ("error", "string", True),
            ("message", "string", True),
        ),
    ),
    TsInterfaceSpec(
        name="UploadedFileItem",
        fields=(
            ("file_path", "string", False),
            ("filename", "string", False),
            ("size", "number", False),
            ("preview_url", "string", True),
        ),
    ),
    TsInterfaceSpec(
        name="UploadResponse",
        extends="ApiResponseBase",
        fields=(
            ("filepath", "string", True),
            ("file_path", "string", True),
            ("filename", "string", True),
            ("output_file", "string", True),
            ("size", "number", True),
            ("preview_url", "string", True),
            ("files", "UploadedFileItem[]", True),
            ("first_file", "UploadedFileItem | null", True),
        ),
    ),
    TsInterfaceSpec(
        name="JobSubmitResponse",
        extends="ApiResponseBase",
        fields=(
            ("job_id", "string", False),
            ("status", "string", False),
            ("stream_url", "string", False),
            ("status_url", "string", False),
        ),
    ),
    TsInterfaceSpec(
        name="JobStatusResponse",
        extends="ApiResponseBase",
        fields=(
            ("job_id", "string", False),
            ("action", "string", True),
            ("status", "'pending' | 'running' | 'completed' | 'failed' | 'cancelled'", False),
            ("progress", "number", True),
            ("message", "string", True),
            ("result", "Record<string, unknown>", True),
        ),
    ),
    TsInterfaceSpec(
        name="HealthResponse",
        fields=(
            ("status", "string", False),
            ("service", "string", False),
            ("version", "string", False),
            ("local_only", "boolean", True),
            ("host", "string", True),
            ("timestamp", "number", False),
        ),
    ),
    TsInterfaceSpec(
        name="SystemVitals",
        fields=(
            ("platform", "string", True),
            ("python_version", "string", True),
            ("cpu_count", "number", True),
            ("memory_percent", "number", True),
            ("memory_available_gb", "number", True),
            ("disk_free_gb", "number", True),
            ("disk_total_gb", "number", True),
        ),
        index_signature="[key: string]: unknown;",
    ),
    TsInterfaceSpec(
        name="DoctorCheckItem",
        fields=(
            ("name", "string", True),
            ("component", "string", True),
            ("status", "'ok' | 'warn' | 'error' | 'missing' | string", False),
            ("version", "string", True),
            ("detail", "string", True),
            ("path", "string", True),
        ),
    ),
    TsInterfaceSpec(
        name="DoctorReport",
        fields=(
            ("version", "string", True),
            ("overall_status", "string", True),
            ("score", "number", True),
            ("checks", "DoctorCheckItem[] | Record<string, DoctorCheckItem>", True),
            ("summary", "Record<string, unknown>", True),
        ),
        index_signature="[key: string]: unknown;",
    ),
    TsInterfaceSpec(
        name="MaintenanceReport",
        fields=(
            ("timestamp", "string", True),
            ("execution_time_sec", "number", True),
            ("dry_run", "boolean", True),
            ("lock_files_removed", "number", True),
            ("temp_files_removed", "number", True),
            ("pycache_dirs_removed", "number", True),
            ("pycache_files_removed", "number", True),
            ("test_cache_dirs_removed", "number", True),
            ("total_bytes_freed", "number", True),
            ("errors", "string[]", True),
        ),
        index_signature="[key: string]: unknown;",
    ),
    TsInterfaceSpec(
        name="SessionPurgeResponse",
        extends="ApiResponseBase",
        fields=(
            ("removed_files", "number", False),
            ("bytes_freed", "number", False),
            ("mb_freed", "number", False),
            ("history_cleared", "boolean", False),
            ("details", "string[]", False),
        ),
    ),
    TsInterfaceSpec(
        name="HistoryItem",
        fields=(
            ("id", "number", False),
            ("action", "string", True),
            ("tool", "string", True),
            ("filename", "string", True),
            ("output_name", "string", True),
            ("output_path", "string", True),
            ("file_size", "number", True),
            ("created_at", "string", True),
            ("timestamp", "string", True),
            ("status", "string", True),
        ),
    ),
    TsInterfaceSpec(
        name="DocxRun",
        fields=(
            ("text", "string", True),
            ("bold", "boolean | null", True),
            ("italic", "boolean | null", True),
            ("underline", "boolean | null", True),
            ("strike", "boolean | null", True),
            ("font_name", "string | null", True),
            ("color", "string | null", True),
            ("font_color", "string | null", True),
            ("font_size_pt", "number | null", True),
            ("font_size", "number | null", True),
        ),
    ),
    TsInterfaceSpec(
        name="DocxSection",
        fields=(
            ("section_index", "number", True),
            ("page_width_cm", "number | null", True),
            ("page_height_cm", "number | null", True),
            ("margin_top_cm", "number | null", True),
            ("margin_bottom_cm", "number | null", True),
            ("margin_left_cm", "number | null", True),
            ("margin_right_cm", "number | null", True),
            ("header_text", "string", True),
            ("footer_text", "string", True),
        ),
    ),
    TsInterfaceSpec(
        name="DocxTableCell",
        fields=(
            ("row", "number", True),
            ("col", "number", True),
            ("colspan", "number", True),
            ("rowspan", "number", True),
            ("shading", "string | null", True),
            ("fill_color", "string | null", True),
            ("is_header", "boolean", True),
            ("vertical_alignment", "string", True),
            ("text", "string", True),
            ("paragraphs", "Array<{ text?: string; runs?: DocxRun[] }>", True),
        ),
    ),
    TsInterfaceSpec(
        name="DocxBodyElement",
        fields=(
            ("type", "'paragraph' | 'table' | 'image' | string", True),
            ("style_name", "string", True),
            ("alignment", "string", True),
            ("runs", "DocxRun[]", True),
            ("has_header", "boolean", True),
            ("rows", "number | Array<{ cells?: DocxTableCell[] }>", True),
            ("cols", "number", True),
            ("cells", "DocxTableCell[][]", True),
            ("image_name", "string", True),
            ("alt_text", "string", True),
            ("width_cm", "number | null", True),
            ("height_cm", "number | null", True),
            ("data_uri", "string", True),
        ),
    ),
    TsInterfaceSpec(
        name="DocxSnapshot",
        fields=(
            ("default_font", "string", True),
            ("default_size_pt", "number", True),
            ("sections", "DocxSection[]", True),
            ("body", "DocxBodyElement[]", True),
            ("stats", "Record<string, unknown>", True),
        ),
    ),
    TsInterfaceSpec(
        name="XlsxCellFormat",
        fields=(
            ("font_name", "string | null", True),
            ("font_size", "number | null", True),
            ("bold", "boolean", True),
            ("italic", "boolean", True),
            ("underline", "boolean", True),
            ("font_color", "string | null", True),
            ("fill_color", "string | null", True),
            ("number_format", "string | null", True),
        ),
    ),
    TsInterfaceSpec(
        name="XlsxCellData",
        fields=(
            ("address", "string", True),
            ("column_number", "number", True),
            ("value", "unknown", True),
            ("formatted_value", "string", True),
            ("formula", "string | null", True),
            ("data_type", "string", True),
            ("format", "XlsxCellFormat", True),
            ("merged", "boolean", True),
            ("bold", "boolean", True),
            ("italic", "boolean", True),
            ("font_color", "string | null", True),
            ("fill_color", "string | null", True),
            ("alignment", "string", True),
        ),
    ),
    TsInterfaceSpec(
        name="XlsxRowData",
        fields=(
            ("row_number", "number", True),
            ("cells", "XlsxCellData[]", True),
        ),
    ),
    TsInterfaceSpec(
        name="XlsxPaginationMeta",
        fields=(
            ("total_rows", "number", False),
            ("total_cols", "number", False),
            ("row_offset", "number", False),
            ("row_limit", "number | null", True),
            ("max_cols", "number | null", True),
            ("returned_rows", "number", False),
            ("has_more", "boolean", False),
        ),
    ),
    TsInterfaceSpec(
        name="XlsxSheetSnapshot",
        fields=(
            ("name", "string", True),
            ("sheet_name", "string", True),
            ("used_range", "string", True),
            ("merged_cells", "string[]", True),
            ("stats", "{\n    max_column?: number;\n    max_row?: number;\n  }", True),
            ("pagination", "XlsxPaginationMeta", True),
            ("cells", "XlsxCellData[]", True),
            ("rows", "XlsxRowData[]", True),
        ),
    ),
    TsInterfaceSpec(
        name="XlsxSnapshot",
        fields=(
            ("source_file", "string", True),
            ("snapshot_version", "string", True),
            ("engine_used", "'openpyxl' | 'xlwings' | string", True),
            ("streaming_mode", "boolean", True),
            ("pagination", "XlsxPaginationMeta | null", True),
            ("sheets", "XlsxSheetSnapshot[]", True),
        ),
    ),
    TsInterfaceSpec(
        name="CopilotActionCard",
        fields=(
            ("action_id", "string", False),
            ("title", "string", False),
            ("description", "string", False),
            ("command_type", "string", False),
            ("payload", "Record<string, unknown>", False),
            ("badge", "string", True),
        ),
    ),
    TsInterfaceSpec(
        name="RagDocumentItem",
        fields=(
            ("doc_id", "string", False),
            ("filename", "string", False),
            ("file_type", "string", True),
            ("chunk_count", "number", True),
            ("indexed_at", "number", True),
        ),
    ),
    TsInterfaceSpec(
        name="RagSearchChunk",
        fields=(
            ("doc_id", "string", False),
            ("filename", "string", False),
            ("file_type", "string", True),
            ("section_title", "string", True),
            ("chunk_index", "number", True),
            ("content", "string", False),
            ("snippet", "string", True),
            ("score", "number", True),
        ),
    ),
    TsInterfaceSpec(
        name="CopilotStatusResponse",
        extends="ApiResponseBase",
        fields=(
            (
                "copilot",
                "{\n"
                "    default_mode: string;\n"
                "    local_only_enforced?: boolean;\n"
                "    local: {\n"
                "      online: boolean;\n"
                "      model?: string;\n"
                "      base_url?: string;\n"
                "      fallback_ready?: boolean;\n"
                "    };\n"
                "    cloud: {\n"
                "      online: boolean;\n"
                "      model?: string;\n"
                "      blocked_by_local_policy?: boolean;\n"
                "    };\n"
                "  }",
                False,
            ),
            (
                "rag",
                "{\n"
                "    total_documents?: number;\n"
                "    total_chunks?: number;\n"
                "    db_path?: string;\n"
                "    recent_documents?: RagDocumentItem[];\n"
                "  }",
                False,
            ),
        ),
    ),
    TsInterfaceSpec(
        name="CopilotChatResponse",
        extends="ApiResponseBase",
        fields=(
            ("provider", "string", False),
            ("model", "string", False),
            ("answer", "string", False),
            ("action_cards", "CopilotActionCard[]", True),
            (
                "citations",
                "Array<{\n    doc_id?: string;\n    filename?: string;\n    section_title?: string;\n  }>",
                True,
            ),
            ("latency_ms", "number", True),
            ("fallback_used", "boolean", True),
        ),
    ),
)


def render_typescript_contracts() -> str:
    """Render deterministic TypeScript content for `src/types/api.ts`."""
    blocks: List[str] = [AUTO_GEN_HEADER, ""]
    for spec in TS_CONTRACT_SPECS:
        ext_clause = f" extends {spec.extends}" if spec.extends else ""
        lines = [f"export interface {spec.name}{ext_clause} {{"]
        for fname, ftype, is_opt in spec.fields:
            opt_mark = "?" if is_opt else ""
            lines.append(f"  {fname}{opt_mark}: {ftype};")
        if spec.index_signature:
            lines.append(f"  {spec.index_signature}")
        lines.append("}")
        blocks.append("\n".join(lines))
    return "\n\n".join(blocks).replace("\n\nexport interface ApiResponseBase", "\nexport interface ApiResponseBase", 1) + "\n"
