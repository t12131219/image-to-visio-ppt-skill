#!/usr/bin/env python3
"""Smart overlapping diagram partitioner with zoomed global-ruler tiles and zoomed QA diff panels.

Strategy:
1. Assess complexity (text count, edge density, aspect ratio, tiny text height) to decide whether
   partitioning is needed.
2. Detect clean structural whitespace gutters first (e.g., multi-panel figures with clear gaps).
3. Fall back to an overlapping grid when no clean gutters exist (e.g., portrait tall diagrams or
   dense evolution timelines).
4. Export LANCZOS-upscaled tile PNGs framed by non-occluding outer global pixel coordinate rulers,
   plus per-tile global-coordinate anchor JSONs and a tiles_manifest.json.
5. After compilation, reuse the same manifest to generate zoomed side-by-side QA diff tiles sorted
   from worst SSIM to best.
"""

from __future__ import annotations

import argparse
import json
import math
from pathlib import Path
import sys
from typing import Any

import numpy as np
from PIL import Image, ImageDraw, ImageFont
from skimage.feature import canny
from skimage.metrics import structural_similarity

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))


def _load_font(size: int = 12):
    for cand in ("arial.ttf", "DejaVuSans.ttf", "consola.ttf"):
        try:
            return ImageFont.truetype(cand, size=size)
        except Exception:
            continue
    return ImageFont.load_default()


def _estimate_bg_and_fg_mask(arr: np.ndarray) -> tuple[np.ndarray, np.ndarray]:
    border = np.concatenate(
        [
            arr[:2, :, :].reshape(-1, 3),
            arr[-2:, :, :].reshape(-1, 3),
            arr[:, :2, :].reshape(-1, 3),
            arr[:, -2:, :].reshape(-1, 3),
        ],
        axis=0,
    )
    bg = np.median(border, axis=0)
    fg = np.abs(arr.astype(np.int16) - bg.astype(np.int16)).max(axis=2) > 18
    return bg, fg


def assess_complexity(
    image_path: Path,
    probe_info: dict | None = None,
    anchors: dict | None = None,
) -> dict[str, Any]:
    """Assess whether an image should be partitioned into zoomed overlapping tiles."""
    im = Image.open(image_path).convert("RGB")
    w, h = im.size
    arr = np.asarray(im, dtype=np.uint8)
    aspect_ratio = w / max(h, 1)

    if probe_info and "edge_density" in probe_info:
        edge_density = float(probe_info["edge_density"])
    else:
        gray = np.dot(arr[..., :3], [0.299, 0.587, 0.114]) / 255.0
        edge_density = float(canny(gray, sigma=1.2).mean())

    text_boxes = (anchors or {}).get("text_boxes") or []
    text_count = len(text_boxes)
    min_text_h_px = 0.0
    if text_boxes:
        hs: list[float] = []
        for tb in text_boxes:
            quad = tb.get("quad")
            if isinstance(quad, list) and len(quad) == 4:
                e_top = math.hypot(float(quad[1][0]) - float(quad[0][0]), float(quad[1][1]) - float(quad[0][1]))
                e_side = math.hypot(float(quad[3][0]) - float(quad[0][0]), float(quad[3][1]) - float(quad[0][1]))
                hs.append(min(e_top, e_side))
            elif tb.get("bbox") and len(tb["bbox"]) == 4:
                hs.append(min(float(tb["bbox"][2]), float(tb["bbox"][3])))
        if hs:
            min_text_h_px = float(min(hs))

    reasons: list[str] = []
    if text_count >= 25:
        reasons.append(f"text_count={text_count}>=25")
    if edge_density >= 0.055:
        reasons.append(f"edge_density={edge_density:.4f}>=0.055")
    if aspect_ratio >= 2.2:
        reasons.append(f"aspect_ratio={aspect_ratio:.2f}>=2.2")
    if aspect_ratio <= 0.48:
        reasons.append(f"aspect_ratio={aspect_ratio:.2f}<=0.48")
    if 0.0 < min_text_h_px < 16.0:
        reasons.append(f"min_text_h_px={min_text_h_px:.1f}<16")
    if max(w, h) >= 1800 and text_count >= 15:
        reasons.append(f"high_res_dense({w}x{h}, texts={text_count})")

    return {
        "needs_partition": bool(reasons),
        "width_px": int(w),
        "height_px": int(h),
        "aspect_ratio": round(aspect_ratio, 4),
        "edge_density": round(edge_density, 5),
        "text_count": int(text_count),
        "min_text_h_px": round(min_text_h_px, 2),
        "reasons": reasons,
    }


def _find_gutters(
    profile: np.ndarray,
    length: int,
    *,
    min_gap_frac: float = 0.015,
    margin_lo_frac: float = 0.12,
    margin_hi_frac: float = 0.88,
    min_band_frac: float = 0.18,
    max_bands: int = 4,
    empty_thr: float = 0.008,
) -> list[int]:
    """Find balanced whitespace gutter midpoints splitting a 1D foreground profile."""
    lo = int(length * margin_lo_frac)
    hi = int(length * margin_hi_frac)
    min_gap = max(8, int(length * min_gap_frac))
    min_band = max(40, int(length * min_band_frac))

    empty = profile < empty_thr
    raw_gaps: list[tuple[int, int, int]] = []
    i = lo
    while i < hi:
        if empty[i]:
            j = i
            while j < hi and empty[j]:
                j += 1
            if (j - i) >= min_gap:
                raw_gaps.append((j - i, i, (i + j) // 2))
            i = j
        else:
            i += 1

    if not raw_gaps:
        return []

    # Sort widest first when selecting up to max_bands-1 cuts that keep bands >= min_band
    raw_gaps.sort(key=lambda item: -item[0])
    chosen: list[int] = []
    for _width, _s, mid in raw_gaps:
        if len(chosen) >= (max_bands - 1):
            break
        trial = sorted(chosen + [mid])
        pts = [0] + trial + [length]
        if all((pts[k + 1] - pts[k]) >= min_band for k in range(len(pts) - 1)):
            chosen.append(mid)
    return sorted(chosen)


def _compute_core_tiles(
    arr: np.ndarray,
    *,
    needs_partition: bool,
    force_partition: bool,
    overlap_ratio: float,
) -> tuple[str, list[tuple[int, int, int, int]], float]:
    """Return (strategy, list of core_bbox [x0, y0, x1, y1], effective_overlap_ratio)."""
    h, w = arr.shape[:2]
    if not needs_partition and not force_partition:
        return "single_view", [(0, 0, w, h)], 0.0

    _bg, fg = _estimate_bg_and_fg_mask(arr)
    col_fg = fg.mean(axis=0)
    row_fg = fg.mean(axis=1)

    v_cuts = _find_gutters(
        col_fg,
        w,
        min_gap_frac=0.015,
        margin_lo_frac=0.12,
        margin_hi_frac=0.88,
        min_band_frac=0.18,
        max_bands=4,
    )
    h_cuts = _find_gutters(
        row_fg,
        h,
        min_gap_frac=0.015,
        margin_lo_frac=0.18,
        margin_hi_frac=0.82,
        min_band_frac=0.22,
        max_bands=3,
    )

    n_cols = len(v_cuts) + 1
    n_rows = len(h_cuts) + 1
    if 2 <= (n_cols * n_rows) <= 8:
        xs = [0] + v_cuts + [w]
        ys = [0] + h_cuts + [h]
        cores = [
            (xs[c], ys[r], xs[c + 1], ys[r + 1])
            for r in range(n_rows)
            for c in range(n_cols)
        ]
        return "structural_gutters", cores, overlap_ratio

    # Overlapping grid fallback
    ar = w / max(h, 1)
    eff_ov = overlap_ratio
    if ar >= 2.0:
        cols, rows = 3, 1
    elif (h / max(w, 1)) >= 1.25 and w < 950:
        cols, rows = 1, 2
        eff_ov = max(overlap_ratio, 0.18)
    elif (h / max(w, 1)) >= 1.25:
        cols, rows = 2, 2
    elif w >= 1800 and h >= 1000:
        cols, rows = 3, 2
    else:
        cols, rows = 2, 2

    xs = [int(round(w * c / cols)) for c in range(cols + 1)]
    ys = [int(round(h * r / rows)) for r in range(rows + 1)]
    cores = [
        (xs[c], ys[r], xs[c + 1], ys[r + 1])
        for r in range(rows)
        for c in range(cols)
    ]
    return "overlapping_grid", cores, eff_ov


def _rects_overlap(a: list[int], b: list[int]) -> bool:
    ax1, ay1, aw, ah = a
    bx1, by1, bw, bh = b
    return (ax1 < bx1 + bw) and (ax1 + aw > bx1) and (ay1 < by1 + bh) and (ay1 + ah > by1)


def _render_tile_with_ruler(
    crop: Image.Image,
    bbox_xywh: list[int],
    *,
    zoom_scale: float = 2.0,
    draw_ruler: bool = True,
    max_long_edge: int = 2200,
) -> tuple[Image.Image, float]:
    """Upscale tile crop via LANCZOS and frame with a non-occluding global pixel ruler."""
    x0, y0, cw, ch = bbox_xywh
    long_edge = max(cw, ch, 1)
    eff_scale = max(1.0, float(zoom_scale))
    if long_edge * eff_scale > max_long_edge:
        eff_scale = max(1.0, max_long_edge / long_edge)
    elif long_edge * eff_scale < 900:
        eff_scale = min(max_long_edge / long_edge, max(eff_scale, 1.5))

    rw = max(1, int(round(cw * eff_scale)))
    rh = max(1, int(round(ch * eff_scale)))
    zoomed = crop.resize((rw, rh), Image.Resampling.LANCZOS) if (rw != cw or rh != ch) else crop.copy()
    if not draw_ruler:
        return zoomed, eff_scale

    pad_l, pad_t, pad_r, pad_b = 44, 44, 16, 16
    canvas = Image.new("RGB", (rw + pad_l + pad_r, rh + pad_t + pad_b), (246, 248, 250))
    canvas.paste(zoomed, (pad_l, pad_t))
    draw = ImageDraw.Draw(canvas)
    font = _load_font(11)

    # Outer border frame around content (strictly outside content pixels)
    draw.rectangle([pad_l - 1, pad_t - 1, pad_l + rw, pad_t + rh], outline=(100, 116, 139), width=1)

    # Choose crisp tick interval (50 or 100 px) in global canvas space
    step = 50 if max(cw, ch) <= 950 else 100
    minor = step // 2

    # Top horizontal global X ruler
    x_start = int(math.ceil(x0 / minor) * minor)
    x_end = x0 + cw
    for gx in range(x_start, x_end + 1, minor):
        px = pad_l + int(round((gx - x0) * eff_scale))
        if px < pad_l or px > pad_l + rw:
            continue
        is_major = (gx % step) == 0
        tick_h = 10 if is_major else 5
        draw.line([(px, pad_t - 1), (px, pad_t - 1 - tick_h)], fill=(51, 65, 85), width=1)
        if is_major:
            lbl = str(gx)
            draw.text((px + 2, pad_t - 26), lbl, fill=(30, 41, 59), font=font)

    # Left vertical global Y ruler
    y_start = int(math.ceil(y0 / minor) * minor)
    y_end = y0 + ch
    for gy in range(y_start, y_end + 1, minor):
        py = pad_t + int(round((gy - y0) * eff_scale))
        if py < pad_t or py > pad_t + rh:
            continue
        is_major = (gy % step) == 0
        tick_w = 10 if is_major else 5
        draw.line([(pad_l - 1, py), (pad_l - 1 - tick_w, py)], fill=(51, 65, 85), width=1)
        if is_major:
            lbl = str(gy)
            draw.text((4, py - 6), lbl, fill=(30, 41, 59), font=font)

    return canvas, eff_scale


def partition_diagram(
    image_path: Path,
    output_dir: Path,
    *,
    probe_info: dict | None = None,
    anchors: dict | None = None,
    overlap_ratio: float = 0.15,
    force_partition: bool = False,
    zoom_scale: float = 2.0,
    draw_ruler: bool = True,
) -> dict[str, Any]:
    """Partition image into overlapping zoomed tiles with global rulers and per-tile anchors."""
    image_path = Path(image_path).resolve()
    output_dir = Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    im = Image.open(image_path).convert("RGB")
    w, h = im.size
    arr = np.asarray(im, dtype=np.uint8)

    complexity = assess_complexity(image_path, probe_info=probe_info, anchors=anchors)
    strategy, core_boxes, eff_ov = _compute_core_tiles(
        arr,
        needs_partition=complexity["needs_partition"],
        force_partition=force_partition,
        overlap_ratio=float(overlap_ratio),
    )

    # Expand interior edges by effective overlap ratio
    tiles_meta: list[dict[str, Any]] = []
    for idx, (cx0, cy0, cx1, cy1) in enumerate(core_boxes, start=1):
        cw = max(1, cx1 - cx0)
        ch = max(1, cy1 - cy0)
        pad_x = int(round(cw * eff_ov)) if strategy != "single_view" else 0
        pad_y = int(round(ch * eff_ov)) if strategy != "single_view" else 0

        tx0 = max(0, cx0 - pad_x) if cx0 > 0 else 0
        ty0 = max(0, cy0 - pad_y) if cy0 > 0 else 0
        tx1 = min(w, cx1 + pad_x) if cx1 < w else w
        ty1 = min(h, cy1 + pad_y) if cy1 < h else h
        bbox = [int(tx0), int(ty0), int(tx1 - tx0), int(ty1 - ty0)]
        core_bbox = [int(cx0), int(cy0), int(cw), int(ch)]

        tid = f"tile_{idx:02d}"
        crop = im.crop((tx0, ty0, tx1, ty1))
        tile_img, actual_scale = _render_tile_with_ruler(
            crop,
            bbox,
            zoom_scale=zoom_scale,
            draw_ruler=draw_ruler,
        )
        tile_png = output_dir / f"{tid}.png"
        tile_img.save(tile_png)

        # Subset anchors in GLOBAL coordinates intersecting this tile
        tile_anchors_path: Path | None = None
        if anchors is not None:
            t_texts = [
                tb for tb in anchors.get("text_boxes", [])
                if tb.get("bbox") and len(tb["bbox"]) == 4 and _rects_overlap([int(v) for v in tb["bbox"]], bbox)
            ]
            t_cands = [
                cd for cd in anchors.get("shape_candidates", [])
                if cd.get("bbox") and len(cd["bbox"]) == 4 and _rects_overlap([int(v) for v in cd["bbox"]], bbox)
            ]
            tile_anchors = {
                "tile_id": tid,
                "coordinate_space": "global",
                "tile_bbox": bbox,
                "core_bbox": core_bbox,
                "source_canvas": {"width": int(w), "height": int(h)},
                "text_count": len(t_texts),
                "text_boxes": t_texts,
                "shape_candidate_count": len(t_cands),
                "shape_candidates": t_cands,
            }
            tile_anchors_path = output_dir / f"{tid}_anchors.json"
            tile_anchors_path.write_text(json.dumps(tile_anchors, ensure_ascii=False, indent=2), encoding="utf-8")

        tiles_meta.append(
            {
                "id": tid,
                "bbox": bbox,
                "core_bbox": core_bbox,
                "clipped_edges": {
                    "left": tx0 > 0,
                    "top": ty0 > 0,
                    "right": tx1 < w,
                    "bottom": ty1 < h,
                },
                "zoom_scale": round(actual_scale, 3),
                "image_path": str(tile_png),
                "anchors_path": str(tile_anchors_path) if tile_anchors_path else None,
                "overlaps_with": [],
            }
        )

    # Record pairwise overlap relationships
    for i in range(len(tiles_meta)):
        for j in range(i + 1, len(tiles_meta)):
            if _rects_overlap(tiles_meta[i]["bbox"], tiles_meta[j]["bbox"]):
                tiles_meta[i]["overlaps_with"].append(tiles_meta[j]["id"])
                tiles_meta[j]["overlaps_with"].append(tiles_meta[i]["id"])

    manifest = {
        "ok": True,
        "image": str(image_path),
        "canvas": {"width_px": int(w), "height_px": int(h)},
        "strategy": strategy,
        "overlap_ratio": round(eff_ov, 4),
        "complexity": complexity,
        "tile_count": len(tiles_meta),
        "tiles": tiles_meta,
    }
    manifest_path = output_dir / "tiles_manifest.json"
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest


def render_zoomed_qa_tiles(
    source_png: Path,
    rendered_png: Path,
    tiles_manifest: dict,
    output_dir: Path,
    *,
    pptx_path: Path | None = None,
    zoom_scale: float = 1.5,
) -> dict[str, Any]:
    """Generate zoomed side-by-side (Source | Rendered | Diff) QA strips per tile, worst SSIM first."""
    output_dir = Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    src_im = Image.open(source_png).convert("RGB")
    sw, sh = src_im.size

    if pptx_path is not None:
        from verify_pptx import crop_pptx_content_viewport

        crop_tmp = output_dir / "_pptx_vp_tmp.png"
        try:
            crop_pptx_content_viewport(Path(pptx_path), Path(rendered_png), crop_tmp)
            ren_im = Image.open(crop_tmp).convert("RGB").resize((sw, sh), Image.Resampling.BILINEAR)
        finally:
            crop_tmp.unlink(missing_ok=True)
    else:
        ren_im = Image.open(rendered_png).convert("RGB")
        if ren_im.size != (sw, sh):
            ren_im = ren_im.resize((sw, sh), Image.Resampling.BILINEAR)

    src_arr = np.asarray(src_im, dtype=np.uint8)
    ren_arr = np.asarray(ren_im, dtype=np.uint8)

    items: list[dict[str, Any]] = []
    for t in tiles_manifest.get("tiles", []):
        tid = str(t["id"])
        bx, by, bw, bh = [int(v) for v in t["bbox"]]
        x0, y0 = max(0, bx), max(0, by)
        x1, y1 = min(sw, bx + bw), min(sh, by + bh)
        if x1 - x0 < 8 or y1 - y0 < 8:
            continue

        s_crop = src_arr[y0:y1, x0:x1]
        r_crop = ren_arr[y0:y1, x0:x1]
        s_gray = np.dot(s_crop[..., :3], [0.299, 0.587, 0.114])
        r_gray = np.dot(r_crop[..., :3], [0.299, 0.587, 0.114])
        win = min(7, min(s_gray.shape[0], s_gray.shape[1]))
        if win % 2 == 0:
            win = max(3, win - 1)
        tile_ssim = float(structural_similarity(s_gray, r_gray, data_range=255.0, win_size=win))

        # Amplified RGB diff panel (green background = exact match, red = mismatch)
        abs_diff = np.abs(s_crop.astype(np.int16) - r_crop.astype(np.int16)).max(axis=2)
        diff_vis = np.zeros_like(s_crop)
        diff_vis[..., 1] = 145
        bad = abs_diff > 20
        diff_vis[bad, 0] = np.clip(abs_diff[bad] * 2, 120, 255).astype(np.uint8)
        diff_vis[bad, 1] = 24
        diff_vis[bad, 2] = 24

        tw, th = x1 - x0, y1 - y0
        eff_scale = max(1.0, float(zoom_scale))
        if max(tw, th) * eff_scale > 1200:
            eff_scale = max(1.0, 1200.0 / max(tw, th))
        pw = max(1, int(round(tw * eff_scale)))
        ph = max(1, int(round(th * eff_scale)))

        p_src = Image.fromarray(s_crop).resize((pw, ph), Image.Resampling.LANCZOS)
        p_ren = Image.fromarray(r_crop).resize((pw, ph), Image.Resampling.LANCZOS)
        p_dif = Image.fromarray(diff_vis).resize((pw, ph), Image.Resampling.LANCZOS)

        strip = Image.new("RGB", (pw * 3 + 8, ph + 24), (241, 245, 249))
        strip.paste(p_src, (0, 24))
        strip.paste(p_ren, (pw + 4, 24))
        strip.paste(p_dif, (pw * 2 + 8, 24))
        draw = ImageDraw.Draw(strip)
        font = _load_font(12)
        draw.text((6, 5), f"{tid} Source | bbox={[x0, y0, tw, th]}", fill=(15, 23, 42), font=font)
        draw.text((pw + 10, 5), f"Rendered | SSIM={tile_ssim:.4f}", fill=(15, 23, 42), font=font)
        draw.text((pw * 2 + 14, 5), "Diff (red > 20 RGB)", fill=(15, 23, 42), font=font)

        qa_png = output_dir / f"qa_{tid}.png"
        strip.save(qa_png)
        items.append(
            {
                "tile_id": tid,
                "bbox": [x0, y0, tw, th],
                "ssim": round(tile_ssim, 4),
                "qa_tile_png": str(qa_png),
            }
        )

    items.sort(key=lambda d: d["ssim"])
    summary = {
        "ok": True,
        "source_png": str(Path(source_png).resolve()),
        "rendered_png": str(Path(rendered_png).resolve()),
        "tile_count": len(items),
        "worst_ssim": items[0]["ssim"] if items else None,
        "tiles": items,
    }
    (output_dir / "zoomed_qa_summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return summary


def _find_bsp_split_runs(
    profile: np.ndarray,
    length: int,
    *,
    min_gap_px: int = 8,
    min_band_frac: float = 0.16,
    max_ink_ratio: float = 0.12,
    margin_frac: float = 0.08,
) -> list[tuple[float, int, int, int]]:
    """Find candidate split runs (score, width, start, mid) tolerating sparse bridge crossings."""
    lo = int(length * margin_frac)
    hi = int(length * (1.0 - margin_frac))
    min_band = max(48, int(length * min_band_frac))
    empty = profile <= max_ink_ratio
    runs: list[tuple[float, int, int, int]] = []
    i = lo
    while i < hi:
        if empty[i]:
            j = i
            while j < hi and empty[j]:
                j += 1
            width = j - i
            mid = (i + j) // 2
            if width >= min_gap_px and mid >= min_band and (length - mid) >= min_band:
                mean_ink = float(profile[i:j].mean())
                # Prefer cleaner & wider gutters; mildly reward central balanced splits
                balance = 1.0 - abs(mid / max(length, 1) - 0.5)
                score = (1.0 - mean_ink * 4.0) * math.sqrt(width) * (0.7 + 0.3 * balance)
                runs.append((score, width, i, mid))
            i = j
        else:
            i += 1
    runs.sort(key=lambda r: -r[0])
    return runs


def _find_white_gutter_cuts_in_box(
    arr: np.ndarray,
    box_xywh: list[int],
    *,
    axis: str,
    max_ink_ratio: float = 0.10,
    min_band_frac: float = 0.16,
    min_gap_px: int = 8,
) -> list[int]:
    """Detect clean white/background gutter cuts along `axis` ('x' or 'y') inside a sub-box,
    tolerating sparse bridge arrows crossing the gap.
    """
    x0, y0, bw, bh = box_xywh
    sub = arr[y0 : y0 + bh, x0 : x0 + bw]
    if sub.size == 0:
        return []
    # White canvas background detector (handles both white page gutters and slight JPEG noise)
    non_white = (sub.min(axis=2) < 242)
    profile = non_white.mean(axis=0 if axis == "x" else 1)
    length = bw if axis == "x" else bh
    runs = _find_bsp_split_runs(
        profile,
        length,
        min_gap_px=min_gap_px,
        min_band_frac=min_band_frac,
        max_ink_ratio=max_ink_ratio,
        margin_frac=0.06,
    )
    if not runs:
        return []
    # Pick non-overlapping strong cuts (prefer up to 3 cuts = 4 bands per level)
    min_band = max(48, int(length * min_band_frac))
    chosen: list[int] = []
    for score, width, _s, mid in runs:
        if score < 2.2:
            continue
        trial = sorted(chosen + [mid])
        pts = [0] + trial + [length]
        if all((pts[k + 1] - pts[k]) >= min_band for k in range(len(pts) - 1)):
            chosen.append(mid)
        if len(chosen) >= 3:
            break
    return sorted(chosen)


def _find_divider_line_cut_in_box(
    arr: np.ndarray,
    box_xywh: list[int],
    *,
    min_span_frac: float = 0.34,
) -> tuple[str, int, float] | None:
    """Detect a strong interior white/light divider line inside a colored/gradient panel."""
    x0, y0, bw, bh = box_xywh
    sub = arr[y0 : y0 + bh, x0 : x0 + bw]
    if bw < 220 or bh < 180:
        return None
    # Sample interior margin to avoid outer page edge
    lum = sub.mean(axis=2)
    sat = sub.max(axis=2) - sub.min(axis=2)
    bright_line = (lum > 235) & (sat < 18)
    best: tuple[str, int, float] | None = None
    for axis in ("x", "y"):
        length = bw if axis == "x" else bh
        span_len = bh if axis == "x" else bw
        lo, hi = int(length * 0.22), int(length * 0.78)
        if hi <= lo:
            continue
        frac = bright_line.mean(axis=0 if axis == "x" else 1)
        # Check if panel itself is mostly non-white (so white line stands out!)
        if (lum < 232).mean() < 0.45:
            continue
        seg = frac[lo:hi]
        idx_max = int(np.argmax(seg))
        val = float(seg[idx_max])
        # Verify flanking columns/rows are NOT bright white (true thin divider)
        pos = lo + idx_max
        flank_l = float(frac[max(0, pos - 6)])
        flank_r = float(frac[min(length - 1, pos + 6)])
        if val >= min_span_frac and val - max(flank_l, flank_r) >= 0.25 and span_len >= 160:
            score = val * 10.0
            if best is None or score > best[2]:
                best = (axis, pos, score)
    return best


def _tighten_box_to_content(arr: np.ndarray, box_xywh: list[int], pad: int = 4) -> list[int]:
    x0, y0, bw, bh = box_xywh
    sub = arr[y0 : y0 + bh, x0 : x0 + bw]
    non_white = sub.min(axis=2) < 245
    ys, xs = np.where(non_white)
    if len(xs) < 20:
        return box_xywh
    nx0 = max(x0, x0 + int(xs.min()) - pad)
    ny0 = max(y0, y0 + int(ys.min()) - pad)
    nx1 = min(x0 + bw, x0 + int(xs.max()) + 1 + pad)
    ny1 = min(y0 + bh, y0 + int(ys.max()) + 1 + pad)
    return [nx0, ny0, max(16, nx1 - nx0), max(16, ny1 - ny0)]


def _draw_tree_overview(im: Image.Image, root: dict[str, Any], out_png: Path) -> None:
    """Render an annotated overview PNG showing the proposed semantic BSP hierarchy."""
    overlay = im.convert("RGBA")
    draw_layer = Image.new("RGBA", overlay.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(draw_layer)
    font = _load_font(max(14, int(min(im.size) * 0.015)))
    palette = [
        (37, 99, 235),
        (220, 38, 38),
        (5, 150, 105),
        (124, 58, 237),
        (217, 119, 6),
        (13, 148, 136),
    ]
    leaves: list[dict[str, Any]] = []

    def _collect(node: dict[str, Any], depth: int = 0) -> None:
        ch = node.get("children") or []
        if not ch:
            leaves.append({**node, "_depth": depth})
            return
        bx, by, bw, bh = node["bbox"]
        if depth > 0:
            d.rectangle([bx, by, bx + bw, by + bh], outline=(15, 23, 42, 160), width=2)
        for c in ch:
            _collect(c, depth + 1)

    _collect(root, 0)
    for i, leaf in enumerate(leaves):
        col = palette[i % len(palette)]
        bx, by, bw, bh = leaf["bbox"]
        d.rectangle([bx, by, bx + bw, by + bh], fill=(*col, 24), outline=(*col, 235), width=4)
        tag = f"{leaf['id']} ({leaf.get('label', '')})"
        tw = max(80, len(tag) * 9)
        d.rectangle([bx + 4, by + 4, min(bx + bw - 2, bx + 12 + tw), by + 30], fill=(*col, 215))
        d.text((bx + 8, by + 7), tag, fill=(255, 255, 255, 255), font=font)
    comp = Image.alpha_composite(overlay, draw_layer).convert("RGB")
    comp.save(out_png)


def propose_hierarchical_tree(
    image_path: Path,
    *,
    anchors: dict | None = None,
    pdf_manifest: dict | None = None,
    max_depth: int = 3,
    output_overview_png: Path | None = None,
) -> dict[str, Any]:
    """Build an asymmetric recursive Guillotine/BSP semantic layout tree.

    Unlike uniform grid splitting, each sub-panel is split independently along
    its own gutters (tolerating sparse bridge arrows) and thin interior dividers.
    """
    im = Image.open(image_path).convert("RGB")
    w, h = im.size
    arr = np.asarray(im, dtype=np.uint8)
    min_dim = min(w, h)
    sprites = (pdf_manifest or {}).get("sprites") or []
    pdf_texts = (pdf_manifest or {}).get("texts") or []

    def _annotate_leaf(node: dict[str, Any]) -> None:
        nx, ny, nw, nh = node["bbox"]
        ov_sprites = []
        for sp in sprites:
            sx, sy, sw, sh = sp["bbox_px"]
            cx, cy = sx + sw * 0.5, sy + sh * 0.5
            if nx <= cx <= nx + nw and ny <= cy <= ny + nh:
                ov_sprites.append(sp["id"])
        ov_texts = []
        for t in pdf_texts:
            tx, ty, tw, th = t["bbox_px"]
            cx, cy = tx + tw * 0.5, ty + th * 0.5
            if nx <= cx <= nx + nw and ny <= cy <= ny + nh:
                ov_texts.append(t["id"])
        node["pdf_sprites"] = ov_sprites
        node["pdf_texts"] = ov_texts
        node["strategy"] = "hybrid_grouped" if ov_sprites else "semantic_native"

    def _recurse(node_id: str, box_xywh: list[int], depth: int, label: str) -> dict[str, Any]:
        node: dict[str, Any] = {
            "id": node_id,
            "label": label,
            "bbox": [int(v) for v in box_xywh],
            "depth": depth,
            "children": [],
        }
        if depth >= max_depth:
            _annotate_leaf(node)
            return node
        x0, y0, bw, bh = box_xywh
        if bw < max(200, int(min_dim * 0.22)) or bh < max(160, int(min_dim * 0.18)):
            _annotate_leaf(node)
            return node

        # 1) Try white/background gutter split (tolerating sparse bridge arrows!)
        # For depth 0, prefer vertical column split first if cleaner (e.g., multi-column layouts)
        gx = _find_white_gutter_cuts_in_box(arr, box_xywh, axis="x", max_ink_ratio=0.11, min_band_frac=0.14, min_gap_px=max(8, int(w * 0.005)))
        gy = _find_white_gutter_cuts_in_box(arr, box_xywh, axis="y", max_ink_ratio=0.11, min_band_frac=0.14, min_gap_px=max(6, int(h * 0.004)))
        split_axis: str | None = None
        cuts: list[int] = []
        if gx and not gy:
            split_axis, cuts = "x", gx
        elif gy and not gx:
            split_axis, cuts = "y", gy
        elif gx and gy:
            # Choose the axis whose worst gutter has LOWER ink contamination (cleaner full-span cut!)
            non_w = (arr[y0 : y0 + bh, x0 : x0 + bw].min(axis=2) < 242)
            prof_x = non_w.mean(axis=0)
            prof_y = non_w.mean(axis=1)
            mx = max(float(prof_x[max(0, c - 2) : c + 3].mean()) for c in gx)
            my = max(float(prof_y[max(0, c - 2) : c + 3].mean()) for c in gy)
            if mx <= my + 0.015:
                split_axis, cuts = "x", gx
            else:
                split_axis, cuts = "y", gy

        # 2) Fallback: check interior thin white divider line inside a colored panel
        if split_axis is None and depth >= 1:
            div = _find_divider_line_cut_in_box(arr, box_xywh)
            if div is not None:
                split_axis, pos, _sc = div
                cuts = [pos]

        if split_axis is None or not cuts:
            _annotate_leaf(node)
            return node

        length = bw if split_axis == "x" else bh
        pts = [0] + cuts + [length]
        for idx in range(len(pts) - 1):
            s0, s1 = pts[idx], pts[idx + 1]
            if split_axis == "x":
                cbox = _tighten_box_to_content(arr, [x0 + s0, y0, s1 - s0, bh], pad=2)
                clabel = f"{label}_col{idx + 1}"
            else:
                cbox = _tighten_box_to_content(arr, [x0, y0 + s0, bw, s1 - s0], pad=2)
                clabel = f"{label}_row{idx + 1}"
            node["children"].append(_recurse(f"{node_id}_{idx + 1}", cbox, depth + 1, clabel))
        return node

    root_box = _tighten_box_to_content(arr, [0, 0, w, h], pad=4)
    tree = _recurse("p", root_box, 0, "root")

    if output_overview_png is not None:
        output_overview_png = Path(output_overview_png)
        output_overview_png.parent.mkdir(parents=True, exist_ok=True)
        _draw_tree_overview(im, tree, output_overview_png)

    return {
        "ok": True,
        "strategy": "hierarchical_bsp",
        "source_canvas": {"width_px": w, "height_px": h},
        "root": tree,
        "overview_png": str(output_overview_png) if output_overview_png else None,
    }


def _collect_tree_leaves(node: dict[str, Any]) -> list[dict[str, Any]]:
    ch = node.get("children") or []
    if not ch:
        return [node]
    out: list[dict[str, Any]] = []
    for c in ch:
        out.extend(_collect_tree_leaves(c))
    return out


def export_layout_tree_tiles(
    image_path: Path,
    layout_tree: dict[str, Any],
    output_dir: Path,
    *,
    anchors: dict | None = None,
    pdf_path: Path | None = None,
    base_dpi: int = 250,
    crop_dpi: int = 380,
    zoom_scale: float = 1.5,
    draw_ruler: bool = True,
) -> dict[str, Any]:
    """Export zoomed ruler tiles for every leaf of an Agent-refined semantic layout tree."""
    im = Image.open(image_path).convert("RGB")
    w, h = im.size
    output_dir = Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    root = layout_tree.get("root", layout_tree)
    leaves = _collect_tree_leaves(root)
    text_boxes = (anchors or {}).get("text_boxes") or []

    render_pdf_crop_fn = None
    if pdf_path is not None and Path(pdf_path).exists():
        from pdf_ingest import render_pdf_crop as render_pdf_crop_fn  # noqa: WPS433

    tiles_meta: list[dict[str, Any]] = []
    for i, leaf in enumerate(leaves, start=1):
        tid = str(leaf.get("id") or f"leaf_{i:02d}")
        bx, by, bw, bh = [int(round(float(v))) for v in leaf["bbox"]]
        bx = max(0, min(w - 1, bx))
        by = max(0, min(h - 1, by))
        bw = max(1, min(w - bx, bw))
        bh = max(1, min(h - by, bh))

        if render_pdf_crop_fn is not None:
            raw_crop_png = output_dir / f"_{tid}_raw.png"
            render_pdf_crop_fn(pdf_path, [bx, by, bw, bh], base_dpi=base_dpi, crop_dpi=crop_dpi, out_png=raw_crop_png)
            crop_im = Image.open(raw_crop_png).convert("RGB")
            raw_crop_png.unlink(missing_ok=True)
            eff_zoom = 1.0  # already ultra-sharp from PDF
        else:
            crop_im = im.crop((bx, by, bx + bw, by + bh))
            eff_zoom = zoom_scale

        tile_img, _sc = _render_tile_with_ruler(crop_im, [bx, by, bw, bh], zoom_scale=eff_zoom, draw_ruler=draw_ruler)
        tile_png = output_dir / f"{tid}.png"
        tile_img.save(tile_png)

        tile_anchors = []
        for tb in text_boxes:
            tbb = tb.get("bbox")
            if tbb and len(tbb) == 4:
                tx, ty, tw, th = (float(v) for v in tbb)
                if _rects_overlap([int(tx), int(ty), int(max(1, tw)), int(max(1, th))], [bx, by, bw, bh]):
                    tile_anchors.append(tb)
        anchor_json = output_dir / f"{tid}_anchors.json"
        anchor_json.write_text(
            json.dumps({"tile_id": tid, "bbox": [bx, by, bw, bh], "text_boxes": tile_anchors}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        tiles_meta.append({
            "tile_id": tid,
            "label": leaf.get("label", tid),
            "strategy": leaf.get("strategy", "semantic_native"),
            "bbox": [bx, by, bw, bh],
            "tile_png": str(tile_png),
            "anchors_json": str(anchor_json),
            "text_count": len(tile_anchors),
        })

    manifest = {
        "ok": True,
        "strategy": "layout_tree",
        "source_image": str(Path(image_path).resolve()),
        "source_canvas": {"width_px": w, "height_px": h},
        "complexity": {"needs_partition": len(leaves) > 1},
        "overlap_ratio": 0.0,
        "tile_count": len(tiles_meta),
        "layout_tree": layout_tree,
        "tiles": tiles_meta,
    }
    (output_dir / "tiles_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest


def audit_module_metrics(
    source_png: Path,
    rendered_png: Path,
    modules: list[dict[str, Any]],
    *,
    ssim_threshold: float = 0.75,
    pptx_path: Path | None = None,
) -> dict[str, Any]:
    """Audit per-module SSIM, MAE, and p90 RGB diff so weak components cannot hide behind global averages."""
    src_im = Image.open(source_png).convert("RGB")
    sw, sh = src_im.size
    if pptx_path is not None:
        import tempfile
        from verify_pptx import crop_pptx_content_viewport  # noqa: WPS433

        with tempfile.TemporaryDirectory() as td:
            cropped = Path(td) / "pptx_crop.png"
            crop_pptx_content_viewport(pptx_path, rendered_png, cropped)
            ren_im = Image.open(cropped).convert("RGB")
    else:
        ren_im = Image.open(rendered_png).convert("RGB")

    if ren_im.size != (sw, sh):
        ren_im = ren_im.resize((sw, sh), Image.Resampling.LANCZOS)

    src_arr = np.asarray(src_im, dtype=np.uint8)
    ren_arr = np.asarray(ren_im, dtype=np.uint8)
    results: list[dict[str, Any]] = []
    weak: list[str] = []

    for mod in modules:
        mid = str(mod["id"])
        bx, by, bw, bh = [int(round(float(v))) for v in mod["bbox"]]
        x0 = max(0, min(sw - 1, bx))
        y0 = max(0, min(sh - 1, by))
        x1 = max(x0 + 1, min(sw, bx + bw))
        y1 = max(y0 + 1, min(sh, by + bh))
        sc = src_arr[y0:y1, x0:x1]
        rc = ren_arr[y0:y1, x0:x1]
        win = min(7, sc.shape[0], sc.shape[1])
        if win % 2 == 0:
            win = max(3, win - 1)
        m_ssim = float(structural_similarity(sc, rc, channel_axis=2, data_range=255, win_size=win))
        diff = np.abs(sc.astype(np.float32) - rc.astype(np.float32))
        mae = float(diff.mean())
        p90 = float(np.percentile(diff.max(axis=2), 90))
        is_weak = m_ssim < float(ssim_threshold)
        if is_weak:
            weak.append(mid)
        results.append({
            "id": mid,
            "bbox": [x0, y0, x1 - x0, y1 - y0],
            "ssim": round(m_ssim, 4),
            "mae": round(mae, 2),
            "diff_p90": round(p90, 1),
            "pass": not is_weak,
        })

    min_ssim = min((r["ssim"] for r in results), default=1.0)
    return {
        "ok": len(weak) == 0,
        "threshold": round(float(ssim_threshold), 4),
        "module_count": len(results),
        "min_ssim": round(float(min_ssim), 4),
        "weak_modules": weak,
        "modules": results,
    }


def export_micro_zoom_crops(
    image_path: Path,
    modules: list[dict[str, Any]],
    output_dir: Path,
    *,
    pdf_path: Path | None = None,
    base_dpi: int = 250,
    crop_dpi: int = 480,
    zoom_px: int = 768,
) -> dict[str, Any]:
    """Pre-Build micro-zoom inspection crops (480 DPI direct PDF render or LANCZOS upscale)."""
    im = Image.open(image_path).convert("RGB")
    w, h = im.size
    output_dir = Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    render_pdf_crop_fn = None
    if pdf_path is not None and Path(pdf_path).exists():
        from pdf_ingest import render_pdf_crop as render_pdf_crop_fn  # noqa: WPS433

    items: list[dict[str, Any]] = []
    for mod in modules:
        mid = str(mod["id"])
        bx, by, bw, bh = [int(round(float(v))) for v in mod["bbox"]]
        x0 = max(0, min(w - 1, bx))
        y0 = max(0, min(h - 1, by))
        cw = max(1, min(w - x0, bw))
        ch = max(1, min(h - y0, bh))

        if render_pdf_crop_fn is not None:
            raw_p = output_dir / f"_{mid}_raw.png"
            render_pdf_crop_fn(pdf_path, [x0, y0, cw, ch], base_dpi=base_dpi, crop_dpi=crop_dpi, out_png=raw_p)
            crop = Image.open(raw_p).convert("RGB")
            raw_p.unlink(missing_ok=True)
            mode = f"pdf_{crop_dpi}dpi"
        else:
            crop = im.crop((x0, y0, x0 + cw, y0 + ch))
            mode = "raster_lanczos"

        sc = max(1.0, float(zoom_px) / max(1, max(crop.size)))
        if sc > 1.01:
            crop = crop.resize((max(1, int(round(crop.size[0] * sc))), max(1, int(round(crop.size[1] * sc)))), Image.Resampling.LANCZOS)
        elif max(crop.size) > zoom_px * 1.6:
            ds = (zoom_px * 1.4) / float(max(crop.size))
            crop = crop.resize((max(1, int(round(crop.size[0] * ds))), max(1, int(round(crop.size[1] * ds)))), Image.Resampling.LANCZOS)

        out_png = output_dir / f"pre_{mid}.png"
        crop.save(out_png)
        items.append({
            "id": mid,
            "bbox": [x0, y0, cw, ch],
            "mode": mode,
            "crop_png": str(out_png),
            "size_px": [crop.size[0], crop.size[1]],
        })

    manifest = {"ok": True, "count": len(items), "crops": items}
    (output_dir / "micro_pre_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest


def render_micro_qa_cards(
    source_png: Path,
    rendered_png: Path,
    modules: list[dict[str, Any]],
    output_dir: Path,
    *,
    top_k: int = 6,
    ssim_threshold: float = 0.82,
    zoom_px: int = 640,
    pptx_path: Path | None = None,
    only_ids: list[str] | None = None,
) -> dict[str, Any]:
    """Post-Build 3-panel Microscope QA cards: `Source | Rendered | 3x Amplified Diff`.

    Sorted worst-SSIM-first so corner leaks, puncture holes, double rims, and jagged
    micro-details surface immediately. Pass `only_ids` to force specific modules regardless of `top_k`.
    """
    output_dir = Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    src_im = Image.open(source_png).convert("RGB")
    sw, sh = src_im.size
    if pptx_path is not None:
        import tempfile
        from verify_pptx import crop_pptx_content_viewport  # noqa: WPS433

        with tempfile.TemporaryDirectory() as td:
            cropped = Path(td) / "pptx_crop.png"
            crop_pptx_content_viewport(Path(pptx_path), Path(rendered_png), cropped)
            ren_im = Image.open(cropped).convert("RGB")
    else:
        ren_im = Image.open(rendered_png).convert("RGB")

    if ren_im.size != (sw, sh):
        ren_im = ren_im.resize((sw, sh), Image.Resampling.LANCZOS)

    src_arr = np.asarray(src_im, dtype=np.uint8)
    ren_arr = np.asarray(ren_im, dtype=np.uint8)

    scored: list[dict[str, Any]] = []
    only_set = set(only_ids) if only_ids else None
    for mod in modules:
        mid = str(mod["id"])
        if only_set is not None and mid not in only_set:
            continue
        bx, by, bw, bh = [int(round(float(v))) for v in mod["bbox"]]
        x0 = max(0, min(sw - 1, bx))
        y0 = max(0, min(sh - 1, by))
        x1 = max(x0 + 1, min(sw, bx + bw))
        y1 = max(y0 + 1, min(sh, by + bh))
        sc = src_arr[y0:y1, x0:x1]
        rc = ren_arr[y0:y1, x0:x1]
        win = min(7, sc.shape[0], sc.shape[1])
        if win % 2 == 0:
            win = max(3, win - 1)
        m_ssim = float(structural_similarity(sc, rc, channel_axis=2, data_range=255, win_size=win))
        diff_abs = np.abs(sc.astype(np.int16) - rc.astype(np.int16)).max(axis=2)
        mae = float(np.abs(sc.astype(np.float32) - rc.astype(np.float32)).mean())
        scored.append({
            "id": mid,
            "bbox": [x0, y0, x1 - x0, y1 - y0],
            "ssim": round(m_ssim, 4),
            "mae": round(mae, 2),
            "sc": sc,
            "rc": rc,
            "diff_abs": diff_abs,
        })

    scored.sort(key=lambda d: d["ssim"])
    if only_set is not None:
        selected = scored
    else:
        selected = [d for d in scored if d["ssim"] < ssim_threshold][: max(1, int(top_k))]
        if not selected:
            selected = scored[: max(1, int(top_k))]

    font = _load_font(15)
    cards: list[dict[str, Any]] = []
    for item in selected:
        mid = item["id"]
        sc, rc, diff_abs = item["sc"], item["rc"], item["diff_abs"]
        th, tw = sc.shape[:2]
        scale = max(1.0, min(4.0, float(zoom_px) / max(1, max(tw, th))))
        pw = max(1, int(round(tw * scale)))
        ph = max(1, int(round(th * scale)))

        # 3x amplified diff heatmap (dark green = exact match, yellow/red = discrepancy)
        amp = np.clip(diff_abs.astype(np.float32) * 3.0, 0, 255).astype(np.uint8)
        diff_vis = np.zeros_like(sc)
        diff_vis[..., 0] = amp
        diff_vis[..., 1] = np.clip(180 - amp * 0.7, 16, 180).astype(np.uint8)
        diff_vis[..., 2] = np.where(diff_abs > 16, 18, 48).astype(np.uint8)

        p_src = Image.fromarray(sc).resize((pw, ph), Image.Resampling.LANCZOS)
        p_ren = Image.fromarray(rc).resize((pw, ph), Image.Resampling.LANCZOS)
        p_dif = Image.fromarray(diff_vis).resize((pw, ph), Image.Resampling.NEAREST)

        hdr = 34
        gap = 6
        card = Image.new("RGB", (pw * 3 + gap * 2, ph + hdr), (15, 23, 42))
        card.paste(p_src, (0, hdr))
        card.paste(p_ren, (pw + gap, hdr))
        card.paste(p_dif, (pw * 2 + gap * 2, hdr))
        dr = ImageDraw.Draw(card)
        dr.text((8, 8), f"{mid} | Source ({tw}x{th} -> {scale:.1f}x)", fill=(241, 245, 249), font=font)
        col_s = (134, 239, 172) if item["ssim"] >= ssim_threshold else (252, 165, 165)
        dr.text((pw + gap + 8, 8), f"Rendered | SSIM={item['ssim']:.4f} MAE={item['mae']:.1f}", fill=col_s, font=font)
        dr.text((pw * 2 + gap * 2 + 8, 8), "3x Amplified Diff", fill=(253, 224, 71), font=font)

        card_png = output_dir / f"micro_{mid}.png"
        card.save(card_png)
        cards.append({
            "id": mid,
            "bbox": item["bbox"],
            "ssim": item["ssim"],
            "mae": item["mae"],
            "zoom_scale": round(scale, 2),
            "card_png": str(card_png),
        })

    summary = {
        "ok": True,
        "count": len(cards),
        "threshold": round(float(ssim_threshold), 4),
        "worst_ssim": cards[0]["ssim"] if cards else None,
        "cards": cards,
    }
    (output_dir / "micro_qa_summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return summary


def main() -> int:
    parser = argparse.ArgumentParser(description="Partition a complex diagram into zoomed overlapping ruler tiles or hierarchical semantic tree.")
    parser.add_argument("--image", required=True, type=Path)
    parser.add_argument("--output-dir", required=True, type=Path)
    parser.add_argument("--anchors", type=Path, help="Optional extract_anchors.py JSON")
    parser.add_argument("--probe", type=Path, help="Optional probe_image.py JSON")
    parser.add_argument("--overlap", type=float, default=0.15)
    parser.add_argument("--zoom", type=float, default=2.0)
    parser.add_argument("--force", action="store_true")
    parser.add_argument("--no-ruler", action="store_true")
    parser.add_argument("--propose-tree", action="store_true", help="Run recursive asymmetric BSP tree proposal and render tree_proposal_overview.png")
    parser.add_argument("--layout-tree", type=Path, help="Agent-refined layout_tree.json to crop semantic leaf tiles")
    parser.add_argument("--pdf", type=Path, help="Optional source PDF for ultra-sharp high-DPI leaf crop rendering")
    parser.add_argument("--pdf-manifest", type=Path, help="Optional pdf_ingest.py pdf_manifest.json")
    parser.add_argument("--base-dpi", type=int, default=250)
    parser.add_argument("--crop-dpi", type=int, default=380)
    parser.add_argument("--max-depth", type=int, default=3)
    args = parser.parse_args()

    anchors = json.loads(args.anchors.read_text(encoding="utf-8-sig")) if args.anchors else None
    probe = json.loads(args.probe.read_text(encoding="utf-8-sig")) if args.probe else None
    pdf_manifest = json.loads(args.pdf_manifest.read_text(encoding="utf-8-sig")) if args.pdf_manifest else None

    if args.propose_tree:
        args.output_dir.mkdir(parents=True, exist_ok=True)
        overview = args.output_dir / "tree_proposal_overview.png"
        tree_res = propose_hierarchical_tree(
            args.image,
            anchors=anchors,
            pdf_manifest=pdf_manifest,
            max_depth=args.max_depth,
            output_overview_png=overview,
        )
        out_json = args.output_dir / "layout_tree_proposal.json"
        out_json.write_text(json.dumps(tree_res, ensure_ascii=False, indent=2), encoding="utf-8")
        leaves = _collect_tree_leaves(tree_res["root"])
        print(json.dumps({"ok": True, "strategy": tree_res["strategy"], "leaf_count": len(leaves), "proposal_json": str(out_json), "overview_png": str(overview)}, ensure_ascii=False))
        return 0

    if args.layout_tree:
        lt = json.loads(args.layout_tree.read_text(encoding="utf-8-sig"))
        res = export_layout_tree_tiles(
            args.image,
            lt,
            args.output_dir,
            anchors=anchors,
            pdf_path=args.pdf,
            base_dpi=args.base_dpi,
            crop_dpi=args.crop_dpi,
            zoom_scale=args.zoom,
            draw_ruler=not args.no_ruler,
        )
        print(json.dumps({"ok": res["ok"], "strategy": res["strategy"], "tile_count": res["tile_count"]}, ensure_ascii=False))
        return 0

    res = partition_diagram(
        args.image,
        args.output_dir,
        probe_info=probe,
        anchors=anchors,
        overlap_ratio=args.overlap,
        force_partition=args.force,
        zoom_scale=args.zoom,
        draw_ruler=not args.no_ruler,
    )
    print(
        json.dumps(
            {
                "ok": res["ok"],
                "strategy": res["strategy"],
                "tile_count": res["tile_count"],
                "overlap_ratio": res["overlap_ratio"],
                "needs_partition": res["complexity"]["needs_partition"],
            },
            ensure_ascii=False,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
