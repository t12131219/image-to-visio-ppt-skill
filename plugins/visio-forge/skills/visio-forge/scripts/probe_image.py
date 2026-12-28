#!/usr/bin/env python3
"""Pre-analyze an input raster image for dimensions, palette, and recommended route."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import numpy as np
from PIL import Image
from skimage.feature import canny


def _rgb_to_hex(rgb: tuple[int, int, int]) -> str:
    return f"#{int(rgb[0]):02X}{int(rgb[1]):02X}{int(rgb[2]):02X}"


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
    edges = canny(gray / 255.0, sigma=1.2)
    edge_density = float(edges.mean())

    # Heuristic route recommendation
    # High color diversity / high fg_ratio often signals illustration/3D gradient
    unique_q = int(len(np.unique((flat[::16] >> 3), axis=0)))
    if fg_ratio > 0.65 and unique_q > 120:
        route = "trace"
    elif edge_density > 0.05 or unique_q > 45:
        route = "hybrid"
    else:
        route = "semantic"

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
