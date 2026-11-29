# -*- coding: utf-8 -*-
"""
tests/test_v52_image_enhancer.py — Tests for Perspective Flattening, Optical Deblurring & Image Enhance Integration:
  1. 4-corner quadrilateral detection & homography perspective flattening (document mode)
  2. Neighborhood-clamped Richardson-Lucy optical deblurring (anti-halo guard)
  3. Natural 4x 300 DPI restoration & explicit corners support
  4. Cloud hybrid API key guard + Copilot action card trigger
  5. REST API POST /api/image/enhance, MCP doc_image_enhance, and CLI image-enhance
"""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path
from unittest.mock import MagicMock

import cv2
import numpy as np
from PIL import Image

from cli.ai_tools import build_parser
from core.converter.image_enhancer import (
    deringed_richardson_lucy,
    detect_document_corners,
    enhance_document_or_photo,
)
from core.copilot.copilot_provider import infer_action_cards
from server.mcp_server import handle_rpc_request
from server.routes import Router
from server.routes.base import get_output_dir, get_upload_dir


def _build_tilted_page_image(path: Path) -> None:
    canvas = np.full((360, 480, 3), 45, dtype=np.uint8)
    quad = np.array([[70, 50], [410, 62], [430, 315], [48, 295]], dtype=np.int32)
    cv2.fillConvexPoly(canvas, quad, (238, 238, 238))
    cv2.putText(canvas, "HOP DONG 2026", (125, 165), cv2.FONT_HERSHEY_SIMPLEX, 0.9, (30, 30, 30), 2)
    cv2.line(canvas, (110, 210), (360, 214), (40, 40, 40), 3)
    cv2.imwrite(str(path), canvas)


def test_detect_document_corners_and_document_mode_2x(tmp_path: Path) -> None:
    src = tmp_path / "tilted_doc.png"
    out = tmp_path / "flat_doc_2x.png"
    _build_tilted_page_image(src)

    bgr = cv2.imread(str(src))
    corners, wh = detect_document_corners(bgr)
    assert corners is not None and len(corners) == 4
    assert wh[0] > 300 and wh[1] > 200

    res = enhance_document_or_photo(
        str(src),
        output_path=str(out),
        mode="document",
        scale=2,
        auto_crop_perspective=True,
    )
    assert res["success"] is True
    assert res["perspective_applied"] is True
    assert res["dpi"] == 300
    assert os.path.isfile(out)

    with Image.open(out) as im:
        assert im.size == (res["width"], res["height"])
        dpi = im.info.get("dpi")
        assert dpi is not None and round(dpi[0]) == 300


def test_deringed_richardson_lucy_prevents_halo_overshoot() -> None:
    img = np.full((64, 64), 40, dtype=np.uint8)
    img[:, 32:] = 210
    blurred = cv2.GaussianBlur(img, (5, 5), 0.9)

    deblurred = deringed_richardson_lucy(blurred, sigma=0.68, iterations=4, damping_strength=0.6)
    assert deblurred.dtype == np.uint8
    assert deblurred.shape == blurred.shape

    grad_before = float(np.max(np.abs(np.diff(blurred.astype(np.float32), axis=1))))
    grad_after = float(np.max(np.abs(np.diff(deblurred.astype(np.float32), axis=1))))
    assert grad_after > grad_before
    # De-ringing clamp prevents bright white overshoot above original plateau + margin
    assert int(deblurred.max()) <= int(blurred.max()) + 8
    assert int(deblurred.min()) >= int(blurred.min()) - 8


def test_natural_mode_4x_explicit_corners_and_cloud_guard(tmp_path: Path, monkeypatch) -> None:
    src = tmp_path / "photo.jpg"
    out = tmp_path / "photo_4x.png"
    arr = np.full((120, 160, 3), 180, dtype=np.uint8)
    cv2.circle(arr, (80, 60), 22, (60, 60, 60), -1)
    cv2.imwrite(str(src), arr)

    corners = [[10, 10], [150, 10], [150, 110], [10, 110]]
    res = enhance_document_or_photo(
        str(src),
        output_path=str(out),
        mode="natural",
        scale=4,
        corners=corners,
        add_film_grain=True,
    )
    assert res["success"] is True
    assert res["perspective_applied"] is True
    assert res["width"] == 140 * 4
    assert res["height"] == 100 * 4

    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    try:
        enhance_document_or_photo(str(src), mode="cloud_hybrid", cloud_api_key="")
        assert False, "Expected RuntimeError when GEMINI_API_KEY is missing"
    except RuntimeError as exc:
        assert "GEMINI_API_KEY" in str(exc)


def test_image_enhance_route_mcp_cli_and_copilot(tmp_path: Path, monkeypatch) -> None:
    # 1. Copilot Action Card
    cards = infer_action_cards("Hãy làm nét ảnh và nâng độ phân giải 4x giúp tôi")
    assert any(c.action_id == "act_scan_enhance" for c in cards)

    # 2. REST route validation & happy path (isolated inside tmp_path)
    up_dir = tmp_path / "uploads"
    out_dir = tmp_path / "outputs"
    up_dir.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)
    monkeypatch.setattr("server.routes.base.get_upload_dir", lambda: str(up_dir))
    monkeypatch.setattr("server.routes.base.get_output_dir", lambda: str(out_dir))
    monkeypatch.setattr("server.routes.convert_routes.get_output_dir", lambda: str(out_dir))

    r = Router.get_instance()
    assert ("POST", "/api/image/enhance") in r._exact_routes

    req_bad = MagicMock()
    req_bad._read_body_json = MagicMock(return_value={})
    req_bad._send_json = MagicMock()
    assert r.dispatch(req_bad, "POST", "/api/image/enhance") is True
    assert req_bad._send_json.call_args.kwargs.get("status") == 400

    src_name = f"_test_img_enhance_{os.getpid()}.png"
    src_path = str(up_dir / src_name)
    _build_tilted_page_image(Path(src_path))

    req_ok = MagicMock()
    req_ok._read_body_json = MagicMock(
        return_value={
            "filename": src_name,
            "mode": "natural",
            "scale": 2,
            "auto_crop_perspective": True,
        }
    )
    req_ok._send_json = MagicMock()
    assert r.dispatch(req_ok, "POST", "/api/image/enhance") is True
    payload = req_ok._send_json.call_args.args[0]
    assert payload["success"] is True
    assert payload["download_url"].startswith("/api/download/")
    assert payload["preview_url"].startswith("/api/preview/")
    out_cleanup = payload["output_path"]
    assert os.path.isfile(out_cleanup)

    # 3. MCP tool execution
    mcp_out = str(tmp_path / "mcp_enhanced.png")
    rpc_res = handle_rpc_request(
        {
            "jsonrpc": "2.0",
            "id": 201,
            "method": "tools/call",
            "params": {
                "name": "doc_image_enhance",
                "arguments": {
                    "input_path": src_path,
                    "output_path": mcp_out,
                    "mode": "document",
                    "scale": 2,
                },
            },
        }
    )
    assert rpc_res is not None
    assert rpc_res["result"]["isError"] is False
    rpc_data = json.loads(rpc_res["result"]["content"][0]["text"])
    assert rpc_data["success"] is True
    assert os.path.isfile(mcp_out)

    # 4. CLI parser & execution
    cli_out = str(tmp_path / "cli_enhanced.png")
    parser = build_parser()
    args = parser.parse_args(
        ["image-enhance", src_path, "-o", cli_out, "--mode", "natural", "--scale", "2", "--json"]
    )
    rc = args.func(args)
    assert rc == 0
    assert os.path.isfile(cli_out)
