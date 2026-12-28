#!/usr/bin/env python3
"""Universal pixel-guided visual style calibration (fill, border stroke, dash density).

Parallel to `calibrate_text_scale.py`. Samples the original source image and updates
shape/container/table-cell solid fills and border strokes ONLY when CIEDE2000 delta-E
exceeds `delta_e_threshold` (default 12.0), safely skipping gradients, hatches, backgrounds,
and translucent fills so deliberate styling is never clobbered.
"""

from __future__ import annotations

import argparse
import copy
import json
import math
from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image
from skimage.color import deltaE_ciede2000, rgb2lab


def _hex_to_rgb(hx: str | None) -> tuple[int, int, int] | None:
    if not hx or not isinstance(hx, str):
        return None
    s = hx.strip().lstrip("#")
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    if len(s) != 6:
        return None
    try:
        return (int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))
    except ValueError:
        return None


def _rgb_to_hex(rgb) -> str:
    return f"#{int(round(max(0, min(255, rgb[0])))):02X}{int(round(max(0, min(255, rgb[1])))):02X}{int(round(max(0, min(255, rgb[2])))):02X}"


def _delta_e(c1: tuple[int, int, int], c2: tuple[int, int, int]) -> float:
    a = rgb2lab(np.array([[[c1[0] / 255.0, c1[1] / 255.0, c1[2] / 255.0]]], dtype=np.float64))
    b = rgb2lab(np.array([[[c2[0] / 255.0, c2[1] / 255.0, c2[2] / 255.0]]], dtype=np.float64))
    return float(deltaE_ciede2000(a, b)[0, 0])


def _sample_interior_fill(arr: np.ndarray, bbox: list[float]) -> tuple[int, int, int] | None:
    h, w = arr.shape[:2]
    x, y, bw, bh = (int(round(float(v))) for v in bbox)
    if bw < 10 or bh < 10:
        return None
    pad_x = max(3, int(round(bw * 0.14)))
    pad_y = max(3, int(round(bh * 0.14)))
    x0, y0 = max(0, x + pad_x), max(0, y + pad_y)
    x1, y1 = min(w, x + bw - pad_x), min(h, y + bh - pad_y)
    if x1 <= x0 or y1 <= y0:
        return None
    patch = arr[y0:y1, x0:x1].reshape(-1, 3)
    if len(patch) < 12:
        return None
    lum = np.dot(patch, [0.299, 0.587, 0.114])
    # Exclude dark foreground text glyphs when region is mostly light/pastel
    if float(np.percentile(lum, 70)) > 165.0:
        sel = patch[lum > max(115.0, float(np.percentile(lum, 75)) - 42.0)]
        if len(sel) >= 8:
            patch = sel
    # Quantize to 16-level bins to pick dominant mode rather than contaminated mean
    q = (patch // 16) * 16
    vals, counts = np.unique(q, axis=0, return_counts=True)
    dom = vals[int(np.argmax(counts))]
    in_bin = patch[np.all(q == dom, axis=1)]
    med = np.median(in_bin if len(in_bin) else patch, axis=0)
    return (int(round(med[0])), int(round(med[1])), int(round(med[2])))


def _sample_border_stroke(arr: np.ndarray, bbox: list[float]) -> tuple[int, int, int] | None:
    h, w = arr.shape[:2]
    x, y, bw, bh = (int(round(float(v))) for v in bbox)
    if bw < 8 or bh < 8:
        return None
    x0, y0 = max(0, x), max(0, y)
    x1, y1 = min(w, x + bw), min(h, y + bh)
    if x1 - x0 < 6 or y1 - y0 < 6:
        return None
    bands = [
        arr[y0 : min(y1, y0 + 3), x0:x1].reshape(-1, 3),
        arr[max(y0, y1 - 3) : y1, x0:x1].reshape(-1, 3),
        arr[y0:y1, x0 : min(x1, x0 + 3)].reshape(-1, 3),
        arr[y0:y1, max(x0, x1 - 3) : x1].reshape(-1, 3),
    ]
    border = np.concatenate([b for b in bands if len(b) > 0], axis=0)
    if len(border) < 8:
        return None
    lum = np.dot(border, [0.299, 0.587, 0.114])
    thr = float(np.percentile(lum, 20))
    if thr > 215.0:
        return None
    dark = border[lum <= min(thr + 12.0, 195.0)]
    if len(dark) < 4:
        return None
    med = np.median(dark, axis=0)
    return (int(round(med[0])), int(round(med[1])), int(round(med[2])))


def _estimate_dash_style(arr: np.ndarray, x0: float, y0: float, x1: float, y1: float) -> str | None:
    """Sample a 1D ink profile along a horizontal/vertical segment to classify dash density."""
    h, w = arr.shape[:2]
    dist = math.hypot(x1 - x0, y1 - y0)
    if dist < 24.0:
        return None
    steps = max(24, int(round(dist)))
    ts = np.linspace(0.08, 0.92, steps)
    xs = np.clip(np.rint(x0 + (x1 - x0) * ts).astype(np.int32), 0, w - 1)
    ys = np.clip(np.rint(y0 + (y1 - y0) * ts).astype(np.int32), 0, h - 1)
    # 3px perpendicular strip min luminance so slight 1px offset still hits the stroke
    if abs(x1 - x0) >= abs(y1 - y0):
        lums = np.min(
            [
                np.dot(arr[np.clip(ys + dy, 0, h - 1), xs], [0.299, 0.587, 0.114])
                for dy in (-1, 0, 1)
            ],
            axis=0,
        )
    else:
        lums = np.min(
            [
                np.dot(arr[ys, np.clip(xs + dx, 0, w - 1)], [0.299, 0.587, 0.114])
                for dx in (-1, 0, 1)
            ],
            axis=0,
        )
    ink = lums < 190.0
    if ink.mean() < 0.15 or ink.mean() > 0.92:
        return None
    # Measure median contiguous ink run length
    runs: list[int] = []
    cur = 0
    for val in ink:
        if val:
            cur += 1
        elif cur > 0:
            runs.append(cur)
            cur = 0
    if cur > 0:
        runs.append(cur)
    if len(runs) < 3:
        return None
    med_run = float(np.median(runs)) * (dist * 0.84 / steps)
    if med_run <= 3.2:
        return "dotted"
    if med_run <= 8.5:
        return "short_dash"
    return "dashed"


def calibrate_visual_style(
    image_path: Path,
    ir: dict[str, Any],
    *,
    delta_e_threshold: float = 12.0,
    dry_run: bool = False,
    calibrate_dashes: bool = True,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Compare IR solid fills, strokes, and dashed lines against source image pixels.

    Returns `(updated_ir, report)`. Updates only items whose CIEDE2000 delta-E exceeds
    `delta_e_threshold` (unless `dry_run=True`, which leaves `updated_ir` unmodified).
    """
    arr = np.asarray(Image.open(image_path).convert("RGB"), dtype=np.uint8)
    out = copy.deepcopy(ir)
    changes: list[dict[str, Any]] = []
    skipped = 0

    def _visit_style(el_id: str, bbox: list[float], style: dict[str, Any], qa_role: str) -> None:
        nonlocal skipped
        if qa_role == "background":
            skipped += 1
            return
        # Fill calibration (skip gradients, hatches, translucent fills)
        fill_hex = style.get("fill")
        fill_op = float(style.get("fill_opacity", style.get("opacity", 1.0)))
        if fill_hex and not style.get("fill_gradient") and not style.get("hatch") and fill_op >= 0.95:
            cur_rgb = _hex_to_rgb(fill_hex)
            samp_rgb = _sample_interior_fill(arr, bbox)
            if cur_rgb and samp_rgb:
                de = _delta_e(cur_rgb, samp_rgb)
                if de > delta_e_threshold:
                    new_hex = _rgb_to_hex(samp_rgb)
                    changes.append({"id": el_id, "field": "fill", "from": fill_hex, "to": new_hex, "delta_e": round(de, 2)})
                    if not dry_run:
                        style["fill"] = new_hex

        # Stroke color calibration
        stroke_hex = style.get("stroke")
        sw = float(style.get("stroke_width", 0.0))
        if stroke_hex and sw >= 0.8:
            cur_s = _hex_to_rgb(stroke_hex)
            samp_s = _sample_border_stroke(arr, bbox)
            if cur_s and samp_s:
                de_s = _delta_e(cur_s, samp_s)
                if de_s > delta_e_threshold:
                    new_s = _rgb_to_hex(samp_s)
                    changes.append({"id": el_id, "field": "stroke", "from": stroke_hex, "to": new_s, "delta_e": round(de_s, 2)})
                    if not dry_run:
                        style["stroke"] = new_s

        # Dash density calibration on rectangular dashed borders
        dash = str(style.get("dash", "solid")).lower()
        if calibrate_dashes and dash in ("dashed", "dash", "short_dash", "dotted") and stroke_hex:
            bx, by, bw, bh = (float(v) for v in bbox)
            est = _estimate_dash_style(arr, bx, by, bx + bw, by)
            if est and est != dash and not (dash == "dash" and est == "dashed"):
                changes.append({"id": el_id, "field": "dash", "from": dash, "to": est})
                if not dry_run:
                    style["dash"] = est

    def _walk(els: list[dict[str, Any]]) -> None:
        for el in els:
            kind = str(el.get("kind", ""))
            st = el.get("style") or {}
            if kind in ("shape", "container") and el.get("bbox"):
                _visit_style(str(el.get("id", "?")), el["bbox"], st, str(el.get("qa_role", "")))
            elif kind == "table_grid":
                for cell in el.get("cells") or []:
                    if cell.get("bbox"):
                        _visit_style(str(cell.get("id", "?")), cell["bbox"], cell.get("style") or {}, "node")
            elif kind == "connector" and calibrate_dashes:
                dash = str(st.get("dash", "solid")).lower()
                wps = el.get("waypoints") or []
                if dash in ("dashed", "dash", "short_dash", "dotted") and len(wps) == 2:
                    est = _estimate_dash_style(arr, float(wps[0][0]), float(wps[0][1]), float(wps[1][0]), float(wps[1][1]))
                    if est and est != dash and not (dash == "dash" and est == "dashed"):
                        changes.append({"id": str(el.get("id", "?")), "field": "dash", "from": dash, "to": est})
                        if not dry_run:
                            st["dash"] = est
            elif kind == "group":
                _walk(el.get("children") or [])

    _walk(out.get("elements") or [])
    report = {
        "ok": True,
        "image": str(Path(image_path).resolve()),
        "delta_e_threshold": float(delta_e_threshold),
        "dry_run": bool(dry_run),
        "change_count": len(changes),
        "skipped_count": skipped,
        "changes": changes,
    }
    return out, report


def main() -> int:
    parser = argparse.ArgumentParser(description="Calibrate IR fills, strokes, and dash density against source image.")
    parser.add_argument("--image", required=True, type=Path)
    parser.add_argument("--ir", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--delta-e-threshold", type=float, default=12.0)
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--no-dashes", action="store_true")
    parser.add_argument("--report", type=Path)
    args = parser.parse_args()

    payload = json.loads(args.ir.read_text(encoding="utf-8-sig"))
    # Accept either raw IR dict or combined fixture {"ir": ..., "text_manifest": ...}
    if "ir" in payload and "elements" not in payload:
        updated_ir, rep = calibrate_visual_style(
            args.image, payload["ir"],
            delta_e_threshold=args.delta_e_threshold,
            dry_run=args.dry_run,
            calibrate_dashes=not args.no_dashes,
        )
        out_payload = {**payload, "ir": updated_ir}
    else:
        updated_ir, rep = calibrate_visual_style(
            args.image, payload,
            delta_e_threshold=args.delta_e_threshold,
            dry_run=args.dry_run,
            calibrate_dashes=not args.no_dashes,
        )
        out_payload = updated_ir

    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(out_payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(rep, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"ok": True, "change_count": rep["change_count"], "dry_run": rep["dry_run"]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
