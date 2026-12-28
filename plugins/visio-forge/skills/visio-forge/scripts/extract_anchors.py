#!/usr/bin/env python3
"""Extract OCR text anchors (via rapidocr-onnxruntime) and geometric primitive candidates."""

from __future__ import annotations

import argparse
import json
import math
from pathlib import Path
import tempfile
import numpy as np
from PIL import Image
from skimage.measure import label, regionprops


def _rgb_to_hex(rgb) -> str:
    return f"#{int(round(rgb[0])):02X}{int(round(rgb[1])):02X}{int(round(rgb[2])):02X}"


def _luminance(rgb: np.ndarray) -> float:
    return float(0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2])


def _interior_mode_rgb(patch: np.ndarray) -> tuple[np.ndarray, float]:
    """Estimate dominant background color inside a text bbox via 4-bit quantized mode bin."""
    flat = patch.reshape(-1, 3)
    if len(flat) == 0:
        return np.array([255.0, 255.0, 255.0], dtype=np.float32), 0.0
    q = (flat >> 4).astype(np.int32)
    keys = (q[:, 0] << 8) | (q[:, 1] << 4) | q[:, 2]
    uniq, counts = np.unique(keys, return_counts=True)
    best_idx = int(np.argmax(counts))
    mode_key = uniq[best_idx]
    mask = keys == mode_key
    mode_rgb = np.median(flat[mask], axis=0).astype(np.float32)
    mode_frac = float(counts[best_idx] / len(flat))
    return mode_rgb, mode_frac


def _sample_fg_bg(arr: np.ndarray, x: int, y: int, w: int, h: int) -> tuple[str, str]:
    ih, iw = arr.shape[:2]
    x1, y1 = max(0, x), max(0, y)
    x2, y2 = min(iw, x + max(1, w)), min(ih, y + max(1, h))
    patch = arr[y1:y2, x1:x2]
    flat = patch.reshape(-1, 3)
    if len(flat) == 0:
        return "#111111", "#FFFFFF"

    bg_rgb, _mode_frac = _interior_mode_rgb(patch)
    dists = np.linalg.norm(flat.astype(np.float32) - bg_rgb, axis=1)
    top_k = max(1, int(len(flat) * 0.08))
    idx = np.argsort(-dists)[:top_k]
    fg_rgb = np.median(flat[idx], axis=0).astype(np.float32)

    bg_lum = _luminance(bg_rgb)
    fg_lum = _luminance(fg_rgb)

    # Guard against pale/inverted fg sampling on light pastel boxes (e.g. near dark borders)
    if bg_lum > 175.0 and fg_lum > (bg_lum - 25.0):
        lums = 0.299 * flat[:, 0] + 0.587 * flat[:, 1] + 0.114 * flat[:, 2]
        dark_idx = np.argsort(lums)[:top_k]
        cand_fg = np.median(flat[dark_idx], axis=0).astype(np.float32)
        if float(np.linalg.norm(cand_fg - bg_rgb)) >= 45.0:
            fg_rgb = cand_fg
        else:
            fg_rgb = np.array([17.0, 17.0, 17.0], dtype=np.float32)
    elif float(np.linalg.norm(fg_rgb - bg_rgb)) < 45.0:
        fg_rgb = np.array([17.0, 17.0, 17.0] if bg_lum >= 128.0 else [255.0, 255.0, 255.0], dtype=np.float32)

    return _rgb_to_hex(fg_rgb), _rgb_to_hex(bg_rgb)


def _quad_rotation_deg(quad: list[list[float]]) -> float:
    dx = float(quad[1][0]) - float(quad[0][0])
    dy = float(quad[1][1]) - float(quad[0][1])
    ang = math.degrees(math.atan2(dy, dx))
    if abs(ang) < 2.0:
        return 0.0
    return round(ang, 2)


def _extract_shape_candidates(arr: np.ndarray, text_boxes: list[dict]) -> list[dict]:
    ih, iw = arr.shape[:2]
    gray = np.dot(arr[..., :3], [0.299, 0.587, 0.114])
    # Mask out OCR text boxes to find clean filled regions / boxes
    bg_mask = gray > 246
    # Connected components of non-white regions
    fg = ~bg_mask
    for tb in text_boxes:
        bx, by, bw, bh = tb["bbox"]
        x1, y1 = max(0, int(bx) - 1), max(0, int(by) - 1)
        x2, y2 = min(iw, int(bx + bw) + 1), min(ih, int(by + bh) + 1)
        fg[y1:y2, x1:x2] = False

    lbl = label(fg)
    candidates: list[dict] = []
    idx = 0
    for prop in regionprops(lbl):
        minr, minc, maxr, maxc = prop.bbox
        bw = maxc - minc
        bh = maxr - minr
        area = bw * bh
        if area < 400 or area > (iw * ih * 0.85):
            continue
        if bw < 16 or bh < 16:
            continue
        fill_ratio = float(prop.area / max(area, 1))
        if fill_ratio < 0.06:
            continue
        # Sample interior color & border stroke
        ix1 = min(iw - 1, minc + max(2, bw // 5))
        ix2 = max(ix1 + 1, maxc - max(2, bw // 5))
        iy1 = min(ih - 1, minr + max(2, bh // 5))
        iy2 = max(iy1 + 1, maxr - max(2, bh // 5))
        interior = arr[iy1:iy2, ix1:ix2].reshape(-1, 3)
        fill_hex = _rgb_to_hex(np.median(interior, axis=0)) if len(interior) else "#FFFFFF"
        border_pts = np.concatenate(
            [
                arr[minr : min(maxr, minr + 2), minc:maxc].reshape(-1, 3),
                arr[max(minr, maxr - 2) : maxr, minc:maxc].reshape(-1, 3),
            ],
            axis=0,
        )
        stroke_hex = _rgb_to_hex(np.percentile(border_pts, 15, axis=0)) if len(border_pts) else "#000000"
        idx += 1
        candidates.append(
            {
                "id": f"cand_{idx:03d}",
                "bbox": [int(minc), int(minr), int(bw), int(bh)],
                "area_px": int(area),
                "fill_ratio": round(fill_ratio, 3),
                "fill_hex": fill_hex,
                "stroke_hex": stroke_hex,
                "shape_hint": "ellipse" if abs(prop.eccentricity) < 0.35 and abs(bw - bh) < max(bw, bh) * 0.15 else "rect",
            }
        )
    candidates.sort(key=lambda c: -c["area_px"])
    return candidates[:80]


def extract_anchors(image_path: Path, *, min_score: float = 0.5) -> dict:
    from rapidocr_onnxruntime import RapidOCR

    im = Image.open(image_path).convert("RGB")
    w, h = im.size
    arr = np.asarray(im, dtype=np.uint8)

    ocr = RapidOCR()
    scale_up = 2.0 if min(w, h) < 1100 else 1.0
    if scale_up > 1.0:
        with tempfile.TemporaryDirectory(prefix="visio_ocr_") as td:
            up_path = Path(td) / "upscaled.png"
            up_im = im.resize((int(round(w * scale_up)), int(round(h * scale_up))), Image.Resampling.LANCZOS)
            up_im.save(up_path)
            raw_res, _elapsed = ocr(str(up_path))
    else:
        raw_res, _elapsed = ocr(str(image_path.resolve()))
    text_boxes: list[dict] = []
    if raw_res:
        for idx, item in enumerate(raw_res, start=1):
            raw_quad, text, score = item[0], str(item[1]), float(item[2])
            if score < min_score or not text.strip():
                continue
            quad = [[float(p[0]) / scale_up, float(p[1]) / scale_up] for p in raw_quad]
            xs = [float(p[0]) for p in quad]
            ys = [float(p[1]) for p in quad]
            x1, y1 = max(0.0, min(xs)), max(0.0, min(ys))
            x2, y2 = min(float(w), max(xs)), min(float(h), max(ys))
            bw, bh = max(1.0, x2 - x1), max(1.0, y2 - y1)
            rot = _quad_rotation_deg(quad)
            # Estimate height along text baseline normal
            edge_h = math.hypot(float(quad[3][0]) - float(quad[0][0]), float(quad[3][1]) - float(quad[0][1]))
            fg_hex, bg_hex = _sample_fg_bg(arr, int(x1), int(y1), int(bw), int(bh))
            text_boxes.append(
                {
                    "id": f"ocr_{idx:03d}",
                    "text": text,
                    "quad": [[round(float(p[0]), 2), round(float(p[1]), 2)] for p in quad],
                    "bbox": [round(x1, 2), round(y1, 2), round(bw, 2), round(bh, 2)],
                    "rotation_deg": rot,
                    "confidence": round(score, 4),
                    "font_size_px_est": round(max(6.0, edge_h * 0.96), 1),
                    "fg_hex": fg_hex,
                    "bg_hex": bg_hex,
                }
            )

    shape_candidates = _extract_shape_candidates(arr, text_boxes)
    return {
        "ok": True,
        "image": str(image_path.resolve()),
        "source_canvas": {"width": int(w), "height": int(h)},
        "ocr_upscale_factor": scale_up,
        "text_count": len(text_boxes),
        "text_boxes": text_boxes,
        "shape_candidate_count": len(shape_candidates),
        "shape_candidates": shape_candidates,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract OCR text anchors and geometric candidates.")
    parser.add_argument("--image", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--min-score", type=float, default=0.5)
    args = parser.parse_args()

    res = extract_anchors(args.image, min_score=args.min_score)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(res, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(
        json.dumps(
            {
                "ok": True,
                "output": str(args.output.resolve()),
                "text_count": res["text_count"],
                "shape_candidate_count": res["shape_candidate_count"],
            },
            ensure_ascii=False,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
