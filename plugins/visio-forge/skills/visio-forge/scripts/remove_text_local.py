#!/usr/bin/env python3
"""Local zero-cost glyph-level text removal using Otsu/contrast masking + background inpaint.

Supports both text-manifest.json (v1.0/v2.0) and extract_anchors.py output (text_boxes).
Preserves exact canvas dimensions and avoids erasing non-text lines outside glyph strokes.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import numpy as np
from PIL import Image, ImageDraw
from skimage.filters import threshold_otsu
from skimage.morphology import dilation, disk
from skimage.restoration import inpaint_biharmonic


def _collect_entries(meta: dict) -> list[tuple[list[float], list[list[float]] | None]]:
    entries: list[tuple[list[float], list[list[float]] | None]] = []
    for item in meta.get("text_elements", []):
        if item.get("source_bbox") and len(item["source_bbox"]) == 4:
            quad = item.get("quad") if (isinstance(item.get("quad"), list) and len(item["quad"]) == 4) else None
            entries.append(([float(v) for v in item["source_bbox"]], quad))
    if not entries:
        for item in meta.get("text_boxes", []):
            if item.get("bbox") and len(item["bbox"]) == 4:
                quad = item.get("quad") if (isinstance(item.get("quad"), list) and len(item["quad"]) == 4) else None
                entries.append(([float(v) for v in item["bbox"]], quad))
    return entries


def remove_text_local(
    image_path: Path,
    meta: dict,
    output_path: Path,
    *,
    roi: tuple[int, int, int, int] | None = None,
    dilate_px: int = 1,
) -> dict:
    im = Image.open(image_path).convert("RGB")
    arr = np.asarray(im, dtype=np.uint8).copy()
    ih, iw = arr.shape[:2]

    entries = _collect_entries(meta)
    if roi is not None:
        rx, ry, rw, rh = roi
        rx2, ry2 = rx + rw, ry + rh
    else:
        rx, ry, rx2, ry2 = 0, 0, iw, ih

    cleaned_boxes = 0
    masked_pixels_total = 0

    for (bx, by, bw, bh), quad in entries:
        x1 = max(rx, int(np.floor(bx)) - 1)
        y1 = max(ry, int(np.floor(by)) - 1)
        x2 = min(rx2, int(np.ceil(bx + bw)) + 1)
        y2 = min(ry2, int(np.ceil(by + bh)) + 1)
        if x2 - x1 < 3 or y2 - y1 < 3:
            continue

        # Estimate background from interior 4-bit quantized mode bin (never contaminated by outer dark borders)
        patch = arr[y1:y2, x1:x2]
        flat_p = patch.reshape(-1, 3)
        if len(flat_p) == 0:
            continue
        q = (flat_p >> 4).astype(np.int32)
        keys = (q[:, 0] << 8) | (q[:, 1] << 4) | q[:, 2]
        uniq, counts = np.unique(keys, return_counts=True)
        mode_key = uniq[int(np.argmax(counts))]
        bg_med = np.median(flat_p[keys == mode_key], axis=0)

        dist = np.linalg.norm(patch.astype(np.float32) - bg_med.astype(np.float32), axis=2)
        if dist.max() < 15.0:
            continue
        try:
            thr = max(18.0, float(threshold_otsu(dist)) * 0.75)
        except ValueError:
            thr = 25.0
        glyph_mask = dist >= thr
        if quad is not None:
            # Restrict masking strictly to the rotated OCR polygon quad so neighboring graphics stay intact
            poly_img = Image.new("L", (x2 - x1, y2 - y1), 0)
            local_pts = [(float(p[0]) - x1, float(p[1]) - y1) for p in quad]
            ImageDraw.Draw(poly_img).polygon(local_pts, fill=255)
            poly_mask = np.asarray(poly_img, dtype=np.uint8) > 0
            glyph_mask = glyph_mask & poly_mask
        if dilate_px > 0 and glyph_mask.any():
            glyph_mask = dilation(glyph_mask, disk(dilate_px))
            if quad is not None:
                glyph_mask = glyph_mask & poly_mask

        # Avoid wiping huge solid graphic blocks (>65% of bbox)
        if not glyph_mask.any() or float(glyph_mask.mean()) > 0.65:
            continue

        cleaned_boxes += 1
        masked_pixels_total += int(glyph_mask.sum())

        non_glyph = patch[~glyph_mask]
        interior_bg_std = float(np.std(non_glyph, axis=0).mean()) if len(non_glyph) > 0 else 0.0

        if interior_bg_std < 14.0:
            patch[glyph_mask] = np.round(bg_med).astype(np.uint8)
        else:
            # Tight padded local biharmonic inpainting for genuine gradient/textured backgrounds
            pad = 2
            ox1, oy1 = max(0, x1 - pad), max(0, y1 - pad)
            ox2, oy2 = min(iw, x2 + pad), min(ih, y2 + pad)
            outer = arr[oy1:oy2, ox1:ox2]
            full_mask = np.zeros(outer.shape[:2], dtype=bool)
            full_mask[y1 - oy1 : y2 - oy1, x1 - ox1 : x2 - ox1] = glyph_mask
            inpainted = inpaint_biharmonic(outer.astype(np.float64) / 255.0, full_mask, channel_axis=-1)
            arr[oy1:oy2, ox1:ox2][full_mask] = np.clip(np.round(inpainted[full_mask] * 255.0), 0, 255).astype(np.uint8)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    Image.fromarray(arr).save(output_path)
    return {
        "ok": True,
        "output": str(output_path.resolve()),
        "width_px": iw,
        "height_px": ih,
        "cleaned_boxes": cleaned_boxes,
        "masked_pixels": masked_pixels_total,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Remove text glyphs locally from raster image/ROI.")
    parser.add_argument("--image", required=True, type=Path)
    parser.add_argument("--text-manifest", required=True, type=Path, help="text-manifest.json or anchors.json")
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--roi", help="Optional x,y,w,h pixel ROI")
    parser.add_argument("--dilate-px", type=int, default=1)
    args = parser.parse_args()

    roi = tuple(int(v) for v in args.roi.split(",")) if args.roi else None
    meta = json.loads(args.text_manifest.read_text(encoding="utf-8-sig"))
    res = remove_text_local(args.image, meta, args.output, roi=roi, dilate_px=args.dilate_px)
    print(json.dumps(res, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
