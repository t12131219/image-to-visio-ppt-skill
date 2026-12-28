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


def main() -> int:
    parser = argparse.ArgumentParser(description="Partition a complex diagram into zoomed overlapping ruler tiles.")
    parser.add_argument("--image", required=True, type=Path)
    parser.add_argument("--output-dir", required=True, type=Path)
    parser.add_argument("--anchors", type=Path, help="Optional extract_anchors.py JSON")
    parser.add_argument("--probe", type=Path, help="Optional probe_image.py JSON")
    parser.add_argument("--overlap", type=float, default=0.15)
    parser.add_argument("--zoom", type=float, default=2.0)
    parser.add_argument("--force", action="store_true")
    parser.add_argument("--no-ruler", action="store_true")
    args = parser.parse_args()

    anchors = json.loads(args.anchors.read_text(encoding="utf-8-sig")) if args.anchors else None
    probe = json.loads(args.probe.read_text(encoding="utf-8-sig")) if args.probe else None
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
