#!/usr/bin/env python3
"""Pre-analyze an input raster image for dimensions, palette, and recommended route."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import numpy as np
from PIL import Image
from skimage.feature import canny
from skimage.filters import sobel_h, sobel_v
from skimage.measure import label, regionprops


def _rgb_to_hex(rgb: tuple[int, int, int]) -> str:
    return f"#{int(rgb[0]):02X}{int(rgb[1]):02X}{int(rgb[2]):02X}"


def _extract_hybrid_rois(
    mag: np.ndarray,
    hv_mask: np.ndarray,
    w: int,
    h: int,
    grid_cols: int = 6,
    grid_rows: int = 4,
    max_rois: int = 6,
) -> list[list[int]]:
    """Detect localized non-orthogonal / curved / waveform regions using a spatial grid."""
    cell_w = w / grid_cols
    cell_h = h / grid_rows
    flagged = np.zeros((grid_rows, grid_cols), dtype=bool)
    for r in range(grid_rows):
        y0 = int(round(r * cell_h))
        y1 = int(round((r + 1) * cell_h))
        for c in range(grid_cols):
            x0 = int(round(c * cell_w))
            x1 = int(round((c + 1) * cell_w))
            cell_mag = mag[y0:y1, x0:x1]
            strong = cell_mag > 0.08
            strong_density = float(strong.mean()) if strong.size else 0.0
            if strong_density < 0.07:
                continue
            local_hv = float(hv_mask[y0:y1, x0:x1][strong].mean())
            if local_hv < 0.45:
                flagged[r, c] = True

    lbl = label(flagged, connectivity=1)
    rois: list[tuple[int, list[int]]] = []
    canvas_area = float(max(w * h, 1))
    for prop in regionprops(lbl):
        r0, c0, r1, c1 = prop.bbox
        x0 = max(0, int(round(c0 * cell_w)))
        y0 = max(0, int(round(r0 * cell_h)))
        x1 = min(w, int(round(c1 * cell_w)))
        y1 = min(h, int(round(r1 * cell_h)))
        bw, bh = x1 - x0, y1 - y0
        area = bw * bh
        ratio = area / canvas_area
        if ratio < 0.01 or ratio > 0.60:
            continue
        rois.append((area, [x0, y0, bw, bh]))
    rois.sort(key=lambda item: -item[0])
    return [bbox for _a, bbox in rois[:max_rois]]


def probe_image(image_path: Path) -> dict:
    im = Image.open(image_path).convert("RGB")
    w, h = im.size
    arr = np.asarray(im, dtype=np.uint8)

    # Estimate background color from outer 2px border median
    border = np.concatenate(
        [
            arr[:2, :, :].reshape(-1, 3),
            arr[-2:, :, :].reshape(-1, 3),
            arr[:, :2, :].reshape(-1, 3),
            arr[:, -2:, :].reshape(-1, 3),
        ],
        axis=0,
    )
    bg_rgb = tuple(int(v) for v in np.median(border, axis=0))
    bg_hex = _rgb_to_hex(bg_rgb)

    # Measure gradient canvas background across 4 edge strips (top/bottom/left/right 4px)
    strips = [
        np.median(arr[: min(4, h), :, :].reshape(-1, 3), axis=0),
        np.median(arr[max(0, h - 4) :, :, :].reshape(-1, 3), axis=0),
        np.median(arr[:, : min(4, w), :].reshape(-1, 3), axis=0),
        np.median(arr[:, max(0, w - 4) :, :].reshape(-1, 3), axis=0),
    ]
    gradient_bg_score = 0.0
    for i in range(len(strips)):
        for j in range(i + 1, len(strips)):
            d = float(np.linalg.norm(strips[i].astype(np.float32) - strips[j].astype(np.float32)))
            if d > gradient_bg_score:
                gradient_bg_score = d

    # Quantize to 4-bit per channel bins to extract top-12 dominant non-background colors
    flat = arr.reshape(-1, 3)
    dist_bg = np.abs(flat.astype(np.int16) - np.array(bg_rgb, dtype=np.int16)).max(axis=1)
    fg = flat[dist_bg > 18]
    fg_ratio = float(len(fg) / max(len(flat), 1))
    palette: list[dict[str, object]] = []
    if len(fg) > 0:
        q = (fg >> 4).astype(np.int32)
        keys = (q[:, 0] << 8) | (q[:, 1] << 4) | q[:, 2]
        uniq, counts = np.unique(keys, return_counts=True)
        order = np.argsort(-counts)[:12]
        for idx in order:
            mask = keys == uniq[idx]
            med = np.median(fg[mask], axis=0)
            rgb = (int(med[0]), int(med[1]), int(med[2]))
            palette.append(
                {
                    "hex": _rgb_to_hex(rgb),
                    "ratio": round(float(counts[idx] / len(fg)), 4),
                }
            )

    gray = np.dot(arr[..., :3], [0.299, 0.587, 0.114])
    gray_norm = gray / 255.0
    edges = canny(gray_norm, sigma=1.2)
    edge_density = float(edges.mean())

    # Structural orientation & flatness signals
    gx = np.abs(sobel_v(gray_norm))
    gy = np.abs(sobel_h(gray_norm))
    mag = np.hypot(gx, gy)
    strong = mag > 0.08
    ang = np.degrees(np.arctan2(gy, gx)) % 90.0
    hv_mask = (ang < 8.0) | (ang > 82.0)
    hv_edge_ratio = float(hv_mask[strong].mean()) if strong.any() else 0.0

    # Flat-pixel ratio: pixels whose horizontal & vertical neighbor max-channel diff <= 2
    diff_h = np.abs(arr[:, 1:].astype(np.int16) - arr[:, :-1].astype(np.int16)).max(axis=2)
    diff_v = np.abs(arr[1:, :].astype(np.int16) - arr[:-1, :].astype(np.int16)).max(axis=2)
    flat_h = diff_h <= 2
    flat_v = diff_v <= 2
    flat_pixel_ratio = float(((flat_h[:-1, :] & flat_v[:, :-1]).mean()) if (h > 1 and w > 1) else 1.0)

    # Edge-separated flat colored box count
    dist_bg_2d = np.abs(arr.astype(np.int16) - np.array(bg_rgb, dtype=np.int16)).max(axis=2)
    box_mask = (mag < 0.04) & (dist_bg_2d > 12)
    box_lbl = label(box_mask)
    box_region_count = 0
    for prop in regionprops(box_lbl):
        if prop.area < 400 or prop.area > (w * h * 0.6):
            continue
        r0, c0, r1, c1 = prop.bbox
        bw, bh = c1 - c0, r1 - r0
        if bw < 24 or bh < 14:
            continue
        extent = float(prop.area / max(bw * bh, 1))
        if extent >= 0.72 and float(prop.solidity) >= 0.85:
            box_region_count += 1

    hybrid_rois = _extract_hybrid_rois(mag, hv_mask, w, h)
    unique_q = int(len(np.unique((flat[::16] >> 3), axis=0)))

    # Structural route decision: never downgrade clean orthogonal diagrams to trace
    if (flat_pixel_ratio < 0.62 and hv_edge_ratio < 0.35) or (
        hv_edge_ratio < 0.30 and box_region_count < 3 and fg_ratio > 0.55 and gradient_bg_score < 25.0
    ):
        route = "trace"
        route_confidence = "high" if (flat_pixel_ratio < 0.50 and hv_edge_ratio < 0.25) else "medium"
        route_reason = (
            f"Low orthogonal structure (hv_edge_ratio={hv_edge_ratio:.3f}, "
            f"flat_pixel_ratio={flat_pixel_ratio:.3f}, boxes={box_region_count}); "
            "suited for vector tracing."
        )
    elif (
        hv_edge_ratio >= 0.56
        and flat_pixel_ratio >= 0.65
        and len(hybrid_rois) == 0
        and gradient_bg_score < 25.0
    ):
        route = "semantic"
        route_confidence = "high" if (hv_edge_ratio >= 0.60 and flat_pixel_ratio >= 0.80) else "medium"
        route_reason = (
            f"Strong orthogonal geometry (hv_edge_ratio={hv_edge_ratio:.3f}, "
            f"flat_pixel_ratio={flat_pixel_ratio:.3f}, hybrid_rois=0, gradient_bg={gradient_bg_score:.1f}); "
            "native shapes/connectors recommended."
        )
    else:
        route = "hybrid"
        reasons: list[str] = []
        if gradient_bg_score >= 25.0:
            reasons.append(f"gradient_bg={gradient_bg_score:.1f}")
        if hybrid_rois:
            reasons.append(f"hybrid_rois={len(hybrid_rois)}")
        if hv_edge_ratio < 0.56:
            reasons.append(f"hv_edge_ratio={hv_edge_ratio:.3f}")
        if flat_pixel_ratio < 0.75:
            reasons.append(f"flat_pixel_ratio={flat_pixel_ratio:.3f}")
        route_confidence = "high" if (gradient_bg_score >= 25.0 or len(hybrid_rois) >= 1) else "medium"
        route_reason = (
            f"Mixed structured diagram with curved/gradient regions ({', '.join(reasons) or 'mixed signals'}); "
            "keep structure & text native and vectorize irregular ROIs."
        )

    return {
        "ok": True,
        "image": str(image_path.resolve()),
        "width_px": int(w),
        "height_px": int(h),
        "aspect_ratio": round(w / max(h, 1), 6),
        "background_hex": bg_hex,
        "foreground_ratio": round(fg_ratio, 4),
        "edge_density": round(edge_density, 5),
        "quantized_color_bins": unique_q,
        "palette": palette,
        "recommended_route": route,
        "route_confidence": route_confidence,
        "route_reason": route_reason,
        "signals": {
            "hv_edge_ratio": round(hv_edge_ratio, 4),
            "flat_pixel_ratio": round(flat_pixel_ratio, 4),
            "gradient_bg_score": round(gradient_bg_score, 2),
            "box_region_count": int(box_region_count),
            "hybrid_roi_count": int(len(hybrid_rois)),
        },
        "hybrid_rois": hybrid_rois,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Probe raster image metadata and recommended route.")
    parser.add_argument("--image", required=True, type=Path)
    parser.add_argument("--output", type=Path)
    args = parser.parse_args()

    result = probe_image(args.image)
    text = json.dumps(result, ensure_ascii=False, indent=2)
    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(text + "\n", encoding="utf-8")
    print(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
