# -*- coding: utf-8 -*-
"""
core.converter.image_enhancer — Perspective Flattening, Optical Deblurring & Hybrid Image Restoration.

Provides pure-local (OpenCV / Pillow) and optional cloud-hybrid enhancement for:
  1. Vintage & real-life photographs ('natural' mode):
     - Gentle JPEG block cleanup without erasing fine facial details.
     - Neighborhood-clamped Richardson-Lucy optical deblurring (zero white/dark halos).
     - Archival LAB tonal balance + multi-stage Lanczos4 upsampling (1x / 2x / 4x) @ 300 DPI.
     - Subtle organic micro-grain (zero uncanny neural face-pasting).
  2. Mobile-captured documents / receipts / contracts ('document' mode):
     - Automatic 4-corner quadrilateral discovery + homography perspective flattening.
     - Morphological uneven-shadow illumination normalization for clean print-ready contrast.
     - Optional HSV red-stamp preservation or removal (reusing ERR_CONV_005 filter).
  3. Optional Cloud Multimodal Hybrid ('cloud_hybrid' mode):
     - Pre-rectifies and denoises locally first so 100% of cloud resolution focuses on content,
       then optionally invokes Gemini Image API if configured (explicit user opt-in).
"""

from __future__ import annotations

import base64
import io
import json
import os
import time
import urllib.error
import urllib.parse
import urllib.request
from typing import Any, Dict, List, Optional, Sequence, Tuple

from PIL import Image, ImageEnhance, ImageFilter

try:
    import cv2
    import numpy as np

    HAS_CV2 = True
except ImportError:
    cv2 = None  # type: ignore[assignment]
    np = None  # type: ignore[assignment]
    HAS_CV2 = False


VALID_MODES = ("natural", "document", "cloud_hybrid")
VALID_SCALES = (1, 2, 4)


def _order_quad_points(pts: Any) -> Any:
    """Order 4 (x, y) points consistently as [top-left, top-right, bottom-right, bottom-left]."""
    rect = np.zeros((4, 2), dtype=np.float32)
    s = pts.sum(axis=1)
    diff = np.diff(pts, axis=1)
    rect[0] = pts[np.argmin(s)]
    rect[2] = pts[np.argmax(s)]
    rect[1] = pts[np.argmin(diff)]
    rect[3] = pts[np.argmax(diff)]
    return rect


def _quad_target_size(quad: Any) -> Tuple[int, int]:
    """Compute rectified (width, height) from ordered 4-corner coordinates."""
    tl, tr, br, bl = quad
    w_top = float(np.linalg.norm(tr - tl))
    w_bot = float(np.linalg.norm(br - bl))
    h_left = float(np.linalg.norm(bl - tl))
    h_right = float(np.linalg.norm(br - tr))
    width = max(64, int(round(max(w_top, w_bot))))
    height = max(64, int(round(max(h_left, h_right))))
    return width, height


def detect_document_corners(bgr: Any) -> Tuple[Optional[List[List[float]]], Tuple[int, int]]:
    """
    Detect the outer 4-corner quadrilateral of a physical photo or paper document.
    Returns (ordered_corners_4x2_or_None, (rectified_w, rectified_h)).
    """
    if not HAS_CV2 or bgr is None:
        return None, (0, 0)

    h, w = bgr.shape[:2]
    if h < 48 or w < 48:
        return None, (w, h)

    img_area = float(h * w)
    work_scale = min(1.0, 900.0 / float(max(h, w)))
    if work_scale < 1.0:
        small = cv2.resize(
            bgr,
            (max(32, int(round(w * work_scale))), max(32, int(round(h * work_scale)))),
            interpolation=cv2.INTER_AREA,
        )
    else:
        small = bgr

    sh, sw = small.shape[:2]
    small_area = float(sh * sw)
    gray = cv2.cvtColor(small, cv2.COLOR_BGR2GRAY)
    blurred = cv2.GaussianBlur(gray, (5, 5), 0)

    # Combine Canny edge contours and Otsu/adaptive boundary candidates
    edges = cv2.Canny(blurred, 40, 140)
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5))
    closed = cv2.morphologyEx(edges, cv2.MORPH_CLOSE, kernel, iterations=2)

    contours, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    contours = sorted(contours, key=cv2.contourArea, reverse=True)[:8]

    for cnt in contours:
        area = float(cv2.contourArea(cnt))
        if area < small_area * 0.18 or area > small_area * 0.96:
            continue
        peri = cv2.arcLength(cnt, True)
        approx = cv2.approxPolyDP(cnt, 0.025 * peri, True)
        if len(approx) != 4 or not cv2.isContourConvex(approx):
            continue

        pts = approx.reshape(4, 2).astype(np.float32) / float(work_scale)
        ordered = _order_quad_points(pts)
        # Skip near-identical full-frame rectangles (<2% margin all around)
        xs, ys = ordered[:, 0], ordered[:, 1]
        if (
            np.min(xs) < w * 0.015
            and np.max(xs) > w * 0.985
            and np.min(ys) < h * 0.015
            and np.max(ys) > h * 0.985
        ):
            continue

        target_wh = _quad_target_size(ordered)
        if target_wh[0] * target_wh[1] < img_area * 0.16:
            continue
        return [[round(float(x), 2), round(float(y), 2)] for x, y in ordered], target_wh

    return None, (w, h)


def deringed_richardson_lucy(
    lum_u8: Any,
    sigma: float = 0.68,
    iterations: int = 4,
    damping_strength: float = 0.55,
) -> Any:
    """
    Neighborhood-clamped Richardson-Lucy optical deblurring on 8-bit luminance.
    Clamping updates to local 3x3 extrema eliminates bright/dark edge halos.
    """
    if not HAS_CV2 or damping_strength <= 0.0 or iterations <= 0:
        return lum_u8

    strength = max(0.0, min(1.0, float(damping_strength)))
    obs = np.clip(lum_u8.astype(np.float32) / 255.0, 1e-4, 1.0)
    est = obs.copy()

    kernel_3x3 = np.ones((3, 3), dtype=np.uint8)
    local_min = cv2.erode(obs, kernel_3x3)
    local_max = cv2.dilate(obs, kernel_3x3)
    margin = 0.025

    ksize = int(np.ceil(max(0.4, sigma) * 3.0)) * 2 + 1
    k1d = cv2.getGaussianKernel(ksize, max(0.4, sigma))
    psf = (k1d @ k1d.T).astype(np.float32)
    psf /= float(psf.sum())

    gx = cv2.Sobel(obs, cv2.CV_32F, 1, 0, ksize=3)
    gy = cv2.Sobel(obs, cv2.CV_32F, 0, 1, ksize=3)
    grad = np.sqrt(gx * gx + gy * gy)
    edge_weight = np.clip(grad / 0.16, 0.20, 0.90)
    edge_weight = np.where(grad > 0.55, edge_weight * 0.45, edge_weight)

    for _ in range(int(iterations)):
        conv = cv2.filter2D(est, -1, psf, borderType=cv2.BORDER_REFLECT_101)
        ratio = np.clip(obs / np.maximum(conv, 1e-4), 0.80, 1.24)
        corr = cv2.filter2D(ratio, -1, psf, borderType=cv2.BORDER_REFLECT_101)
        est = est + est * (corr - 1.0) * strength * edge_weight
        est = np.clip(
            est,
            np.maximum(0.0, local_min - margin),
            np.minimum(1.0, local_max + margin),
        )

    return np.clip(est * 255.0, 0.0, 255.0).astype(np.uint8)


def _load_source_image(input_path: str) -> Image.Image:
    """Load raster image or first page of a PDF as RGB PIL Image."""
    ext = os.path.splitext(input_path)[1].lower()
    if ext == ".pdf":
        try:
            import pymupdf as fitz  # type: ignore
        except ImportError:
            import fitz  # type: ignore

        doc = fitz.open(input_path)
        try:
            if len(doc) == 0:
                raise ValueError(f"PDF has no pages: {input_path}")
            pix = doc[0].get_pixmap(dpi=200)
            return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        finally:
            doc.close()

    with Image.open(input_path) as im:
        return im.convert("RGB")


def _resolve_perspective_quad(
    bgr: Any,
    auto_crop_perspective: bool,
    corners: Optional[Sequence[Sequence[float]]],
) -> Tuple[Optional[Any], Tuple[int, int]]:
    h, w = bgr.shape[:2]
    if corners is not None:
        if len(corners) != 4:
            raise ValueError("corners must contain exactly 4 [x, y] coordinates.")
        arr = np.array(corners, dtype=np.float32).reshape(4, 2)
        ordered = _order_quad_points(arr)
        return ordered, _quad_target_size(ordered)

    if auto_crop_perspective:
        detected, target_wh = detect_document_corners(bgr)
        if detected is not None:
            return np.array(detected, dtype=np.float32), target_wh

    return None, (w, h)


def _warp_perspective_to_grid(bgr: Any, quad: Any, target_w: int, target_h: int) -> Any:
    dst_quad = np.array(
        [
            [0.0, 0.0],
            [float(target_w - 1), 0.0],
            [float(target_w - 1), float(target_h - 1)],
            [0.0, float(target_h - 1)],
        ],
        dtype=np.float32,
    )
    matrix = cv2.getPerspectiveTransform(quad, dst_quad)
    return cv2.warpPerspective(
        bgr,
        matrix,
        (target_w, target_h),
        flags=cv2.INTER_LANCZOS4,
        borderMode=cv2.BORDER_REPLICATE,
    )


def _apply_document_illumination_clean(bgr: Any, filter_stamp: bool) -> Any:
    """Normalize uneven camera shadows for clean text contrast on photographed papers."""
    if filter_stamp:
        from core.converter.ocr_pipeline import filter_red_stamp

        pil_rgb = Image.fromarray(cv2.cvtColor(bgr, cv2.COLOR_BGR2RGB))
        pil_clean = filter_red_stamp(pil_rgb)
        bgr = cv2.cvtColor(np.array(pil_clean, dtype=np.uint8), cv2.COLOR_RGB2BGR)

    lab = cv2.cvtColor(bgr, cv2.COLOR_BGR2LAB)
    l_ch, a_ch, b_ch = cv2.split(lab)

    # Estimate slow illumination background and divide out uneven shadows
    bg_ksize = max(31, (min(l_ch.shape[:2]) // 10) | 1)
    bg = cv2.GaussianBlur(l_ch, (bg_ksize, bg_ksize), 0)
    norm_l = np.clip((l_ch.astype(np.float32) / np.maximum(bg.astype(np.float32), 16.0)) * 238.0, 0.0, 255.0)
    l_blend = np.clip(0.32 * l_ch.astype(np.float32) + 0.68 * norm_l, 0.0, 255.0).astype(np.uint8)

    clahe = cv2.createCLAHE(clipLimit=1.6, tileGridSize=(8, 8))
    l_final = cv2.addWeighted(l_blend, 0.62, clahe.apply(l_blend), 0.38, 0)
    return cv2.cvtColor(cv2.merge([l_final, a_ch, b_ch]), cv2.COLOR_LAB2BGR)


def _apply_natural_archival_tone(bgr: Any, deblur_strength: float) -> Any:
    """Gentle JPEG cleanup, optical deblurring, and archival LAB tonal balance."""
    denoised = cv2.fastNlMeansDenoisingColored(
        bgr, None, h=2.1, hColor=4.2, templateWindowSize=7, searchWindowSize=21
    )
    lab = cv2.cvtColor(denoised, cv2.COLOR_BGR2LAB)
    l_ch, a_ch, b_ch = cv2.split(lab)

    l_deblur = deringed_richardson_lucy(
        l_ch, sigma=0.68, iterations=4, damping_strength=deblur_strength
    )
    l_f = l_deblur.astype(np.float32)
    p_low, p_high = np.percentile(l_f, [1.0, 99.2])
    denom = max(float(p_high - p_low), 1.0)
    l_stretched = np.clip((l_f - p_low) * (236.0 / denom) + 10.0, 0.0, 255.0)
    l_bal = (0.52 * l_f + 0.48 * l_stretched).astype(np.uint8)

    clahe = cv2.createCLAHE(clipLimit=1.32, tileGridSize=(8, 8))
    l_tonal = cv2.addWeighted(l_bal, 0.60, clahe.apply(l_bal), 0.40, 0)
    a_clean = np.clip(0.84 * a_ch.astype(np.float32) + 0.16 * 128.0, 0, 255).astype(np.uint8)
    b_clean = np.clip(0.86 * b_ch.astype(np.float32) + 0.14 * 129.0, 0, 255).astype(np.uint8)
    return cv2.cvtColor(cv2.merge([l_tonal, a_clean, b_clean]), cv2.COLOR_LAB2BGR)


def _bilateral_clamped_polish(bgr: Any, d: int, sigma_c: float, clamp_val: float, weight: float) -> Any:
    smooth = cv2.bilateralFilter(bgr, d=d, sigmaColor=sigma_c, sigmaSpace=sigma_c)
    diff = np.clip(bgr.astype(np.float32) - smooth.astype(np.float32), -clamp_val, clamp_val)
    diff = np.where(np.abs(diff) < 1.3, diff * 0.2, diff)
    return np.clip(bgr.astype(np.float32) + weight * diff, 0.0, 255.0).astype(np.uint8)


def _upscale_progressive_cv2(
    base_1x: Any,
    quad: Optional[Any],
    base_wh: Tuple[int, int],
    scale: int,
    add_film_grain: bool,
) -> Any:
    base_w, base_h = base_wh
    if scale == 1:
        out = _warp_perspective_to_grid(base_1x, quad, base_w, base_h) if quad is not None else base_1x.copy()
        return _bilateral_clamped_polish(out, d=5, sigma_c=18.0, clamp_val=10.0, weight=0.25)

    # Single-pass perspective warp directly onto 2x grid avoids double resampling blur
    w2, h2 = base_w * 2, base_h * 2
    if quad is not None:
        up_2x = _warp_perspective_to_grid(base_1x, quad, w2, h2)
    else:
        up_2x = cv2.resize(base_1x, (w2, h2), interpolation=cv2.INTER_LANCZOS4)

    up_2x = _bilateral_clamped_polish(up_2x, d=5, sigma_c=22.0, clamp_val=14.0, weight=0.36)
    if scale == 2:
        out_img = up_2x
    else:
        w4, h4 = base_w * 4, base_h * 4
        up_4x = cv2.resize(up_2x, (w4, h4), interpolation=cv2.INTER_LANCZOS4)
        out_img = _bilateral_clamped_polish(up_4x, d=7, sigma_c=16.0, clamp_val=10.0, weight=0.28)

    if add_film_grain:
        rng = np.random.default_rng(42)
        gh, gw = out_img.shape[:2]
        grain = rng.normal(0.0, 1.4, size=(gh, gw, 1)).astype(np.float32)
        grain = cv2.GaussianBlur(grain, (3, 3), sigmaX=0.55)
        out_img = np.clip(out_img.astype(np.float32) + grain[:, :, None], 0.0, 255.0).astype(np.uint8)

    return out_img


def _call_gemini_image_restore(
    pil_pre_clean: Image.Image,
    api_key: str,
    prompt: Optional[str] = None,
    model: str = "gemini-2.5-flash-image",
) -> Image.Image:
    """Invoke Google Gemini multimodal image restoration API on the pre-rectified lossless PNG."""
    buf = io.BytesIO()
    pil_pre_clean.save(buf, format="PNG")
    b64_img = base64.b64encode(buf.getvalue()).decode("ascii")

    user_prompt = prompt or (
        "Restore this photograph cleanly at high resolution while preserving every subject's exact "
        "pose, proportions, lighting, and authentic period aesthetic. Remove compression artifacts, "
        "creases, and paper scratches cohesively across the full frame without altering identities."
    )
    endpoint = (
        f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
        f"?key={urllib.parse.quote(api_key, safe='')}"
    )
    payload = {
        "contents": [
            {
                "parts": [
                    {"text": user_prompt},
                    {"inline_data": {"mime_type": "image/png", "data": b64_img}},
                ]
            }
        ],
        "generationConfig": {"responseModalities": ["IMAGE"]},
    }
    req = urllib.request.Request(
        endpoint,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=90) as resp:
        data = json.loads(resp.read().decode("utf-8"))

    for cand in data.get("candidates", []):
        for part in cand.get("content", {}).get("parts", []):
            inline = part.get("inlineData") or part.get("inline_data")
            if inline and inline.get("data"):
                raw_bytes = base64.b64decode(inline["data"])
                with Image.open(io.BytesIO(raw_bytes)) as restored:
                    return restored.convert("RGB")

    raise RuntimeError("Cloud multimodal response did not contain an image payload.")


def _enhance_pillow_fallback(
    pil_img: Image.Image,
    scale: int,
    deblur_strength: float,
) -> Image.Image:
    """Graceful fallback when OpenCV is unavailable."""
    w, h = pil_img.size
    res = pil_img
    if scale > 1:
        res = res.resize((w * scale, h * scale), Image.Resampling.LANCZOS)
    if deblur_strength > 0:
        pct = int(round(60 + deblur_strength * 90))
        res = res.filter(ImageFilter.UnsharpMask(radius=1.4, percent=pct, threshold=3))
    res = ImageEnhance.Contrast(res).enhance(1.08)
    return res


def _save_pil_output(pil_img: Image.Image, output_path: str, output_format: str, dpi: int) -> None:
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    fmt_clean = output_format.strip().lower().lstrip(".")
    if fmt_clean in ("jpg", "jpeg"):
        pil_img.convert("RGB").save(
            output_path, format="JPEG", quality=95, subsampling=0, dpi=(dpi, dpi)
        )
    else:
        pil_img.convert("RGB").save(
            output_path, format="PNG", compress_level=4, dpi=(dpi, dpi)
        )


def enhance_document_or_photo(
    input_path: str,
    output_path: Optional[str] = None,
    mode: str = "natural",
    scale: int = 2,
    auto_crop_perspective: bool = True,
    corners: Optional[Sequence[Sequence[float]]] = None,
    deblur_strength: float = 0.55,
    add_film_grain: bool = True,
    filter_red_stamp: bool = False,
    output_format: str = "png",
    dpi: int = 300,
    cloud_api_key: Optional[str] = None,
    cloud_prompt: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Enhance and flatten a photographed document or vintage/real photo cleanly at 300 DPI.
    Never applies uncanny neural face-pasting; uses de-ringed optical deblurring + Lanczos4.
    """
    t0 = time.perf_counter()
    if not input_path or not os.path.isfile(input_path):
        raise FileNotFoundError(f"Input image/PDF not found: {input_path}")

    mode_clean = (mode or "natural").strip().lower()
    if mode_clean not in VALID_MODES:
        raise ValueError(f"Unsupported mode '{mode}'. Expected one of {VALID_MODES}.")

    scale_int = int(scale)
    if scale_int not in VALID_SCALES:
        raise ValueError(f"Unsupported scale '{scale}'. Expected one of {VALID_SCALES}.")

    fmt_clean = (output_format or "png").strip().lower().lstrip(".")
    if fmt_clean not in ("png", "jpg", "jpeg"):
        fmt_clean = "png"

    if not output_path:
        stem, _ = os.path.splitext(input_path)
        ext = "jpg" if fmt_clean in ("jpg", "jpeg") else "png"
        output_path = f"{stem}_{mode_clean}_{scale_int}x.{ext}"

    pil_src = _load_source_image(input_path)
    orig_w, orig_h = pil_src.size
    perspective_applied = False
    detected_corners: Optional[List[List[float]]] = None
    cloud_used = False

    if not HAS_CV2:
        if mode_clean == "cloud_hybrid":
            api_key = (cloud_api_key or os.environ.get("GEMINI_API_KEY", "")).strip()
            if not api_key:
                raise RuntimeError(
                    "Chế độ 'cloud_hybrid' yêu cầu GEMINI_API_KEY (chưa được cấu hình)."
                )
            pil_out = _call_gemini_image_restore(pil_src, api_key=api_key, prompt=cloud_prompt)
            cloud_used = True
        else:
            pil_out = _enhance_pillow_fallback(pil_src, scale=scale_int, deblur_strength=deblur_strength)
    else:
        bgr = cv2.cvtColor(np.array(pil_src, dtype=np.uint8), cv2.COLOR_RGB2BGR)
        quad, base_wh = _resolve_perspective_quad(bgr, auto_crop_perspective, corners)
        if quad is not None:
            perspective_applied = True
            detected_corners = [[round(float(x), 2), round(float(y), 2)] for x, y in quad]

        if mode_clean == "cloud_hybrid":
            api_key = (cloud_api_key or os.environ.get("GEMINI_API_KEY", "")).strip()
            if not api_key:
                raise RuntimeError(
                    "Chế độ 'cloud_hybrid' yêu cầu GEMINI_API_KEY (chưa được cấu hình)."
                )
            pre_1x = (
                _warp_perspective_to_grid(bgr, quad, base_wh[0], base_wh[1])
                if quad is not None
                else bgr
            )
            pre_1x = cv2.fastNlMeansDenoisingColored(
                pre_1x, None, h=1.8, hColor=3.8, templateWindowSize=7, searchWindowSize=21
            )
            pil_pre = Image.fromarray(cv2.cvtColor(pre_1x, cv2.COLOR_BGR2RGB))
            pil_out = _call_gemini_image_restore(pil_pre, api_key=api_key, prompt=cloud_prompt)
            cloud_used = True
        elif mode_clean == "document":
            base_1x = _apply_document_illumination_clean(bgr, filter_stamp=filter_red_stamp)
            out_bgr = _upscale_progressive_cv2(
                base_1x, quad, base_wh, scale=scale_int, add_film_grain=False
            )
            pil_out = Image.fromarray(cv2.cvtColor(out_bgr, cv2.COLOR_BGR2RGB))
        else:
            base_1x = _apply_natural_archival_tone(bgr, deblur_strength=deblur_strength)
            out_bgr = _upscale_progressive_cv2(
                base_1x, quad, base_wh, scale=scale_int, add_film_grain=add_film_grain
            )
            pil_out = Image.fromarray(cv2.cvtColor(out_bgr, cv2.COLOR_BGR2RGB))

    _save_pil_output(pil_out, output_path, fmt_clean, dpi=dpi)
    out_w, out_h = pil_out.size
    elapsed = round(time.perf_counter() - t0, 3)

    return {
        "success": True,
        "input_path": os.path.abspath(input_path),
        "output_path": os.path.abspath(output_path),
        "mode": mode_clean,
        "scale": scale_int,
        "input_width": orig_w,
        "input_height": orig_h,
        "width": out_w,
        "height": out_h,
        "dpi": dpi,
        "perspective_applied": perspective_applied,
        "corners": detected_corners,
        "cloud_used": cloud_used,
        "has_cv2": HAS_CV2,
        "elapsed_sec": elapsed,
    }
