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


def detect_structural_lines_and_frames(
    image_path: Path,
    *,
    min_span_frac: float = 0.22,
    dark_thr: int = 120,
) -> dict:
    """Detect horizontal dividers, vertical dividers, and closed rectangular panel frames."""
    arr = np.asarray(Image.open(image_path).convert("RGB"), dtype=np.uint8)
    h, w = arr.shape[:2]
    dark = arr.max(axis=2) < int(dark_thr)
    # Also catch light-gray panel divider lines (neutral low-sat pixels distinctly darker than white)
    sat = arr.max(axis=2) - arr.min(axis=2)
    lum = arr.mean(axis=2)
    line_mask = dark | ((lum < 225) & (sat < 16))

    min_h = max(40, int(w * min_span_frac))
    min_v = max(40, int(h * min_span_frac))

    def _cluster_runs(mask: np.ndarray, axis: str, min_len: int) -> list[list[int]]:
        raw: list[tuple[int, int, int]] = []
        length = mask.shape[0] if axis == "h" else mask.shape[1]
        for idx in range(length):
            vec = mask[idx, :] if axis == "h" else mask[:, idx]
            coords = np.where(vec)[0]
            if coords.size < min_len:
                continue
            splits = np.where(np.diff(coords) > 3)[0] + 1
            for run in np.split(coords, splits):
                if len(run) >= min_len:
                    raw.append((idx, int(run[0]), int(run[-1])))
        # Merge adjacent pixel rows/cols belonging to the same stroke
        merged: list[list[int]] = []
        raw.sort()
        for pos, s, e in raw:
            if merged and abs(pos - merged[-1][0]) <= 3 and min(e, merged[-1][2]) - max(s, merged[-1][1]) >= min_len // 2:
                merged[-1][1] = min(merged[-1][1], s)
                merged[-1][2] = max(merged[-1][2], e)
            else:
                merged.append([pos, s, e])
        return merged

    h_runs = _cluster_runs(line_mask, "h", min_h)
    v_runs = _cluster_runs(line_mask, "v", min_v)

    frames: list[list[int]] = []
    # Match pairs of horizontal & vertical runs forming closed rectangles
    tol = 8
    for i in range(len(h_runs)):
        y0, hx0, hx1 = h_runs[i]
        for j in range(i + 1, len(h_runs)):
            y1, h2x0, h2x1 = h_runs[j]
            if y1 - y0 < 30:
                continue
            if abs(hx0 - h2x0) > tol or abs(hx1 - h2x1) > tol:
                continue
            lx0 = min(hx0, h2x0)
            lx1 = max(hx1, h2x1)
            has_l = any(abs(vx - lx0) <= tol and vy0 <= y0 + tol and vy1 >= y1 - tol for vx, vy0, vy1 in v_runs)
            has_r = any(abs(vx - lx1) <= tol and vy0 <= y0 + tol and vy1 >= y1 - tol for vx, vy0, vy1 in v_runs)
            if has_l and has_r:
                frames.append([int(lx0), int(y0), int(lx1 - lx0), int(y1 - y0)])

    return {
        "width_px": int(w),
        "height_px": int(h),
        "h_lines": [{"y": r[0], "x0": r[1], "x1": r[2]} for r in h_runs],
        "v_lines": [{"x": r[0], "y0": r[1], "y1": r[2]} for r in v_runs],
        "frames": frames,
    }


def trace_curve_roi_centerline(
    image_path: Path,
    roi_bbox: list[int],
    *,
    target_rgb: tuple[int, int, int] | None = None,
    color_tol: float = 65.0,
    axis: str = "x",
    samples: int = 48,
    smooth_sigma: float = 1.0,
    dark_thr: int = 95,
    largest_component_only: bool = True,
) -> list[list[float]]:
    """Trace a curve's true pixel centerline inside `roi_bbox=[x,y,w,h]` in global canvas coordinates."""
    from scipy.ndimage import gaussian_filter1d, label as nd_label, median_filter

    arr = np.asarray(Image.open(image_path).convert("RGB"), dtype=np.uint8)
    ih, iw = arr.shape[:2]
    rx, ry, rw, rh = (int(round(float(v))) for v in roi_bbox)
    x0, y0 = max(0, rx), max(0, ry)
    x1, y1 = min(iw, rx + max(1, rw)), min(ih, ry + max(1, rh))
    sub = arr[y0:y1, x0:x1]
    if sub.size == 0:
        return []

    if target_rgb is not None:
        t_arr = np.array(target_rgb, dtype=np.float32)
        mask = np.linalg.norm(sub.astype(np.float32) - t_arr, axis=2) <= float(color_tol)
    else:
        mask = sub.max(axis=2) < int(dark_thr)

    if largest_component_only and mask.any():
        labeled, num_features = nd_label(mask)
        if num_features > 1:
            sizes = np.bincount(labeled.ravel())
            sizes[0] = 0
            largest_id = int(np.argmax(sizes))
            mask = labeled == largest_id

    pts_pos: list[float] = []
    pts_val: list[float] = []
    if axis == "x":
        for cx in range(mask.shape[1]):
            ys = np.where(mask[:, cx])[0]
            if ys.size > 0:
                pts_pos.append(float(x0 + cx))
                pts_val.append(float(y0 + np.median(ys)))
    else:
        for cy in range(mask.shape[0]):
            xs = np.where(mask[cy, :])[0]
            if xs.size > 0:
                pts_pos.append(float(y0 + cy))
                pts_val.append(float(x0 + np.median(xs)))

    if len(pts_pos) < 2:
        return []

    p_arr = np.array(pts_pos, dtype=np.float64)
    v_arr = np.array(pts_val, dtype=np.float64)
    if len(v_arr) >= 5:
        v_arr = median_filter(v_arr, size=5)
    if smooth_sigma > 0.0 and len(v_arr) >= 5:
        v_arr = gaussian_filter1d(v_arr, sigma=float(smooth_sigma))

    n_out = max(2, min(int(samples), len(p_arr)))
    grid = np.linspace(p_arr[0], p_arr[-1], n_out)
    interp = np.interp(grid, p_arr, v_arr)
    if axis == "x":
        return [[round(float(gx), 2), round(float(gy), 2)] for gx, gy in zip(grid, interp)]
    return [[round(float(gx), 2), round(float(gy), 2)] for gx, gy in zip(interp, grid)]


def measure_text_span_highlight_bbox(
    full_text: str,
    target_substring: str,
    box_bbox: list[float],
    font_family: str,
    font_size_px: float,
    *,
    h_align: str = "center",
    pad_x: float = 2.0,
    pad_y: float = 2.0,
) -> list[float]:
    """Compute exact highlight rectangle [x, y, w, h] for `target_substring` inside `full_text`."""
    import sys
    script_dir = str(Path(__file__).resolve().parent)
    if script_dir not in sys.path:
        sys.path.insert(0, script_dir)
    from normalize_ir import estimate_text_width_px

    bx, by, bw, bh = (float(v) for v in box_bbox)
    idx = full_text.find(target_substring)
    if idx < 0:
        return [round(bx, 2), round(by, 2), round(bw, 2), round(bh, 2)]

    prefix = full_text[:idx]
    w_full = estimate_text_width_px(full_text, font_family, font_size_px, safety_margin=1.0)
    w_pre = estimate_text_width_px(prefix, font_family, font_size_px, safety_margin=1.0) if prefix else 0.0
    w_sub = estimate_text_width_px(target_substring, font_family, font_size_px, safety_margin=1.0)

    al = str(h_align).lower()
    if al in ("left", "start"):
        x_start = bx
    elif al in ("right", "end"):
        x_start = bx + bw - w_full
    else:
        x_start = bx + (bw - w_full) * 0.5

    hx = x_start + w_pre - pad_x
    hw = w_sub + pad_x * 2.0
    hy = by + max(0.0, (bh - font_size_px * 1.18) * 0.5) - pad_y
    hh = min(bh, font_size_px * 1.18 + pad_y * 2.0)
    return [round(hx, 2), round(hy, 2), round(max(4.0, hw), 2), round(max(4.0, hh), 2)]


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
