# -*- coding: utf-8 -*-
"""
server.schema_validator — Contract-Backed Request Payload Validator (v6.0).

Uses `core.contracts.FieldRule` and `validate_payload_fields` so API endpoint
validation stays synchronized with `core/contracts.py` without external pip libs.
"""

from __future__ import annotations

from typing import Any, Dict, List, Optional, Tuple

from core.contracts import FieldRule, validate_payload_fields

ENDPOINT_SCHEMAS: Dict[Tuple[str, str], List[FieldRule]] = {
    ("POST", "/api/jobs/submit"): [
        FieldRule("action", expected_types=(str,), required=False, non_empty_str=True),
    ],
    ("POST", "/api/copilot/chat"): [
        FieldRule("prompt", expected_types=(str,), required=False, non_empty_str=True),
    ],
    ("POST", "/api/xlsx/set-cell"): [
        FieldRule("cell", expected_types=(str,), required=False, non_empty_str=True),
        FieldRule("coordinate", expected_types=(str,), required=False, non_empty_str=True),
    ],
}


def validate_endpoint_payload(
    method: str,
    path: str,
    payload: Any,
) -> Optional[str]:
    """
    Validate request JSON `payload` against registered `ENDPOINT_SCHEMAS`.
    Returns None when valid or an explicit error string when invalid.
    """
    rules = ENDPOINT_SCHEMAS.get((method.upper(), path))
    if not rules:
        return None
    ok, err = validate_payload_fields(payload, rules)
    return None if ok else err
