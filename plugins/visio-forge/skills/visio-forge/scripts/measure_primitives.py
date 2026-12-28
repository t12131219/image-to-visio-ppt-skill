#!/usr/bin/env python3
"""Snap draft IR shape bounding boxes to image edges and sample exact Hex colors."""

from __future__ import annotations

import argparse
import copy
import json
from pathlib import Path
import numpy as np
from PIL import Image
from skimage.filters import sobel


def _rgb_to_hex(rgb) -> str:
    return f"#{int(round(rgb[0])):02X}{int(round(rgb[1])):02X}{int(round(rgb[2])):02X}"


def _snap_edge_1d(grad: np.ndarray, pos: int, lo: int, hi: int, *, radius: int, axis: str) -> int:
    """Snap a horizontal (axis='y') or vertical (axis='x') edge to max Sobel response."""
    h, w = grad.shape
    if axis == "y":
        y1 = max(0, pos - radius)
        y2 = min(h, pos + radius + 1)
        x1 = max(0, lo)
        x2 = min(w, hi)
        if x2 <= x1 or y2 <= y1:
            return pos
        scores = grad[y1:y2, x1:x2].mean(axis=1)
        cur_idx = pos - y1
        best_idx = int(np.argmax(scores))
        if scores[best_idx] > max(0.03, scores[cur_idx] * 1.15):
            return y1 + best_idx
        return pos
    else:
        x1 = max(0, pos - radius)
        x2 = min(w, pos + radius + 1)
        y1 = max(0, lo)
        y2 = min(h, hi)
        if x2 <= x1 or y2 <= y1:
            return pos
        scores = grad[y1:y2, x1:x2].mean(axis=0)
        cur_idx = pos - x1
        best_idx = int(np.argmax(scores))
        if scores[best_idx] > max(0.03, scores[cur_idx] * 1.15):
            return x1 + best_idx
        return pos


def _sample_colors(arr: np.ndarray, bbox: list[float]) -> tuple[str, str]:
    h, w = arr.shape[:2]
    x, y, bw, bh = (int(round(v)) for v in bbox)
    x1, y1 = max(0, x), max(0, y)
    x2, y2 = min(w, x + max(1, bw)), min(h, y + max(1, bh))
    # Interior region away from border & center text
    px1 = min(w - 1, x1 + max(3, bw // 12))
    py1 = min(h - 1, y1 + max(3, bh // 12))
    px2 = max(px1 + 1, x2 - max(3, bw // 12))
    py2 = max(py1 + 1, y2 - max(3, bh // 12))
    interior = arr[py1:py2, px1:px2].reshape(-1, 3)
    if len(interior) == 0:
        fill_hex = "#FFFFFF"
    else:
        # Exclude dark text-like outliers when region is mostly light
        lum = np.dot(interior, [0.299, 0.587, 0.114])
        p75 = np.percentile(lum, 75)
        if p75 > 180:
            sel = interior[lum > max(120, p75 - 45)]
            fill_rgb = np.median(sel if len(sel) else interior, axis=0)
        else:
            fill_rgb = np.median(interior, axis=0)
        fill_hex = _rgb_to_hex(fill_rgb)

    # Border stroke: darkest 15th percentile along top/bottom edge bands
    bands = []
    if y1 + 3 <= y2 and x2 > x1:
        bands.append(arr[y1 : min(y2, y1 + 3), x1:x2].reshape(-1, 3))
    if y2 - 3 >= y1 and x2 > x1:
        bands.append(arr[max(y1, y2 - 3) : y2, x1:x2].reshape(-1, 3))
    if bands:
        border = np.concatenate(bands, axis=0)
        stroke_hex = _rgb_to_hex(np.percentile(border, 15, axis=0))
    else:
        stroke_hex = "#000000"
    return fill_hex, stroke_hex


def calibrate_ir(
    image_path: Path,
    ir: dict,
    *,
    snap_radius: int = 8,
    sample_colors: bool = False,
) -> dict:
    im = Image.open(image_path).convert("RGB")
    arr = np.asarray(im, dtype=np.uint8)
    gray = np.dot(arr[..., :3], [0.299, 0.587, 0.114]) / 255.0
    grad = sobel(gray)

    out = copy.deepcopy(ir)
    snapped_count = 0
    for el in out.get("elements", []):
        if el.get("kind") not in ("shape", "container") or not el.get("bbox"):
            continue
        if el.get("snap_edges", False) and snap_radius > 0:
            bx, by, bw, bh = (int(round(v)) for v in el["bbox"])
            x1, y1, x2, y2 = bx, by, bx + bw, by + bh
            margin_x = max(4, bw // 6)
            margin_y = max(4, bh // 6)
            nx1 = _snap_edge_1d(grad, x1, y1 + margin_y, y2 - margin_y, radius=snap_radius, axis="x")
            nx2 = _snap_edge_1d(grad, x2, y1 + margin_y, y2 - margin_y, radius=snap_radius, axis="x")
            ny1 = _snap_edge_1d(grad, y1, x1 + margin_x, x2 - margin_x, radius=snap_radius, axis="y")
            ny2 = _snap_edge_1d(grad, y2, x1 + margin_x, x2 - margin_x, radius=snap_radius, axis="y")
            if nx2 - nx1 >= 8 and ny2 - ny1 >= 8:
                el["bbox"] = [nx1, ny1, nx2 - nx1, ny2 - ny1]
                snapped_count += 1
        if sample_colors or el.get("auto_sample_color", False):
            fill_hex, stroke_hex = _sample_colors(arr, el["bbox"])
            style = el.setdefault("style", {})
            if style.get("fill") is not None or el.get("auto_sample_color"):
                style["fill"] = fill_hex
            if style.get("stroke") is not None or el.get("auto_sample_color"):
                style["stroke"] = stroke_hex

    out.setdefault("calibration", {})
    out["calibration"]["snapped_elements"] = snapped_count
    return out


def main() -> int:
    parser = argparse.ArgumentParser(description="Calibrate IR bboxes and sample exact Hex colors.")
    parser.add_argument("--image", required=True, type=Path)
    parser.add_argument("--ir", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--snap-radius", type=int, default=8)
    parser.add_argument("--sample-colors", action="store_true")
    args = parser.parse_args()

    ir = json.loads(args.ir.read_text(encoding="utf-8-sig"))
    out = calibrate_ir(args.image, ir, snap_radius=args.snap_radius, sample_colors=args.sample_colors)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(out, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"ok": True, "output": str(args.output.resolve()), "snapped": out["calibration"]["snapped_elements"]}))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
