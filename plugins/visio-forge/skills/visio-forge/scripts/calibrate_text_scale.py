#!/usr/bin/env python3
"""Two-stage per-element text-scale calibration & dual-format rendered ratio audit.

Stage 1 (`pre`):
  Measures tight ink width/height of each text_element inside the source image and compares
  against the true Windows TrueType rendered ink bbox of its multi-run rich text (preserving
  relative font sizes across runs, subscripts, superscripts, bold/italic, and multi-line text).
  Applies an independent per-element proportional scale factor `k` with strict overflow caps
  for `shape_interior` bindings.

Stage 2 (`audit`):
  Compares actual rendered text ink width/height in BOTH Visio (`preview_vsdx.png`) and
  PowerPoint (`preview_pptx.png`, cropped to content viewport) against the source image.
  Applies a conservative damped proportional refinement to the shared `text-manifest.json`
  for any element outside `±tol`, ready for a <5s `--text-only-rebuild`.
"""

from __future__ import annotations

import argparse
import copy
import json
import math
from pathlib import Path
import sys
from typing import Any

import numpy as np
from PIL import Image, ImageDraw, ImageFont
from skimage.filters import threshold_otsu

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

WIN_FONTS_DIR = Path(r"C:\Windows\Fonts")

FONT_MAP: dict[tuple[str, bool, bool], list[str]] = {
    ("arial", False, False): ["arial.ttf"],
    ("arial", True, False): ["arialbd.ttf", "arial.ttf"],
    ("arial", False, True): ["ariali.ttf", "arial.ttf"],
    ("arial", True, True): ["arialbi.ttf", "arialbd.ttf", "arial.ttf"],
    ("times new roman", False, False): ["times.ttf"],
    ("times new roman", True, False): ["timesbd.ttf", "times.ttf"],
    ("times new roman", False, True): ["timesi.ttf", "times.ttf"],
    ("times new roman", True, True): ["timesbi.ttf", "timesbd.ttf", "times.ttf"],
    ("cambria math", False, False): ["cambria.ttc", "times.ttf"],
    ("cambria math", True, False): ["cambriab.ttf", "cambria.ttc", "timesbd.ttf"],
    ("cambria math", False, True): ["cambriai.ttf", "cambria.ttc", "timesi.ttf"],
    ("cambria math", True, True): ["cambriaz.ttf", "cambria.ttc", "timesbi.ttf"],
    ("calibri", False, False): ["calibri.ttf", "arial.ttf"],
    ("calibri", True, False): ["calibrib.ttf", "arialbd.ttf"],
    ("calibri", False, True): ["calibrii.ttf", "ariali.ttf"],
    ("calibri", True, True): ["calibriz.ttf", "arialbi.ttf"],
    ("microsoft yahei", False, False): ["msyh.ttc", "simsun.ttc", "arial.ttf"],
    ("microsoft yahei", True, False): ["msyhbd.ttc", "msyh.ttc", "arialbd.ttf"],
    ("simsun", False, False): ["simsun.ttc", "msyh.ttc", "arial.ttf"],
}

_FONT_CACHE: dict[tuple[str, int], ImageFont.FreeTypeFont | ImageFont.ImageFont] = {}


def _resolve_pil_font(family: str, size_px: float, bold: bool = False, italic: bool = False):
    px = max(6, int(round(size_px)))
    fam = (family or "Arial").strip().lower()
    cands = FONT_MAP.get((fam, bool(bold), bool(italic)))
    if not cands:
        cands = FONT_MAP.get((fam, False, False), ["arial.ttf"])
    for fname in cands:
        fpath = WIN_FONTS_DIR / fname
        key = (str(fpath), px)
        if key in _FONT_CACHE:
            return _FONT_CACHE[key]
        if fpath.exists():
            try:
                f = ImageFont.truetype(str(fpath), size=px)
                _FONT_CACHE[key] = f
                return f
            except Exception:
                continue
        # Try bare font name lookup
        try:
            f = ImageFont.truetype(fname, size=px)
            _FONT_CACHE[(fname, px)] = f
            return f
        except Exception:
            continue
    return ImageFont.load_default()


def _split_runs_into_lines(runs: list[dict]) -> list[list[dict]]:
    lines: list[list[dict]] = [[]]
    for run in runs:
        txt = str(run.get("text", ""))
        parts = txt.split("\n")
        for idx, part in enumerate(parts):
            if idx > 0:
                lines.append([])
            if part:
                nr = dict(run)
                nr["text"] = part
                lines[-1].append(nr)
    return [ln for ln in lines if ln] or [[]]


def measure_runs_ink_size(
    runs: list[dict],
    line_height: float = 1.12,
    scale: float = 1.0,
) -> tuple[float, float]:
    """Render multi-run rich text onto a scratch canvas and return tight ink (width_px, height_px)."""
    if not runs:
        return 0.0, 0.0
    lines = _split_runs_into_lines(runs)
    base_fs = max(float(r.get("font_size_px", 12.0)) for r in runs) * scale
    if base_fs < 2.0:
        return 0.0, 0.0

    # Render at 2x supersampling for sub-pixel accuracy on small labels
    ss = 2.0 if base_fs < 32.0 else 1.0
    max_chars = max(sum(len(str(r.get("text", ""))) for r in ln) for ln in lines)
    cw = max(128, int(math.ceil(max_chars * base_fs * ss * 1.15 + base_fs * ss * 4)))
    line_step = base_fs * float(line_height or 1.12) * ss
    ch = max(128, int(math.ceil(len(lines) * line_step + base_fs * ss * 4)))
    cw = min(cw, 4096)
    ch = min(ch, 2048)

    canvas = Image.new("L", (cw, ch), 255)
    draw = ImageDraw.Draw(canvas)
    start_x = base_fs * ss * 1.5
    baseline_y = base_fs * ss * 1.8

    for li, ln_runs in enumerate(lines):
        cx = start_x
        ly = baseline_y + li * line_step
        for run in ln_runs:
            txt = str(run.get("text", ""))
            if not txt:
                continue
            r_fs = max(4.0, float(run.get("font_size_px", base_fs / max(scale, 1e-6))) * scale * ss)
            fam = str(run.get("font_family", "Arial"))
            bold = bool(run.get("bold", False))
            italic = bool(run.get("italic", False))
            script = str(run.get("script", "normal")).lower()
            font = _resolve_pil_font(fam, r_fs, bold=bold, italic=italic)
            y_off = 0.0
            if script == "sub":
                y_off = base_fs * ss * 0.22
            elif script == "sup":
                y_off = -base_fs * ss * 0.24
            draw.text((cx, ly + y_off), txt, fill=0, font=font, anchor="ls")
            try:
                adv = float(draw.textlength(txt, font=font))
            except Exception:
                bb = draw.textbbox((0, 0), txt, font=font)
                adv = float(bb[2] - bb[0])
            cx += adv

    arr = np.asarray(canvas, dtype=np.uint8)
    ys, xs = np.where(arr < 200)
    if len(xs) == 0:
        return 0.0, 0.0
    ink_w = float((xs.max() - xs.min() + 1) / ss)
    ink_h = float((ys.max() - ys.min() + 1) / ss)
    return ink_w, ink_h


def _crop_text_patch(arr: np.ndarray, t_item: dict) -> np.ndarray | None:
    sb = t_item.get("source_bbox")
    if not sb or len(sb) != 4:
        return None
    ih, iw = arr.shape[:2]
    bx, by, bw, bh = [float(v) for v in sb]
    rot = float(t_item.get("rotation_deg", 0.0) or 0.0)
    binding = t_item.get("binding") or {}
    is_interior = binding.get("mode") == "shape_interior"

    if abs(rot) > 15.0:
        # Extract rotated screen-aligned region and de-rotate so baseline is horizontal
        cx, cy = bx + bw * 0.5, by + bh * 0.5
        rad = math.radians(rot)
        c_abs, s_abs = abs(math.cos(rad)), abs(math.sin(rad))
        scr_w = c_abs * bw + s_abs * bh
        scr_h = s_abs * bw + c_abs * bh
        x0 = max(0, int(math.floor(cx - scr_w * 0.5)))
        y0 = max(0, int(math.floor(cy - scr_h * 0.5)))
        x1 = min(iw, int(math.ceil(cx + scr_w * 0.5)))
        y1 = min(ih, int(math.ceil(cy + scr_h * 0.5)))
        if x1 - x0 < 6 or y1 - y0 < 6:
            return None
        sub = Image.fromarray(arr[y0:y1, x0:x1])
        # Undo clockwise `rot` by rotating +rot in PIL (CCW)
        derot = sub.rotate(rot, resample=Image.Resampling.BILINEAR, expand=True, fillcolor=(255, 255, 255))
        darr = np.asarray(derot, dtype=np.uint8)
        dh, dw = darr.shape[:2]
        pad = 2 if not is_interior else max(3, min(5, int(min(bw, bh) * 0.10)))
        cx0 = max(0, int(round((dw - bw) * 0.5 + pad)))
        cy0 = max(0, int(round((dh - bh) * 0.5 + pad)))
        cx1 = min(dw, int(round((dw + bw) * 0.5 - pad)))
        cy1 = min(dh, int(round((dh + bh) * 0.5 - pad)))
        if cx1 - cx0 < 4 or cy1 - cy0 < 4:
            return darr
        return darr[cy0:cy1, cx0:cx1]

    pad = max(3, min(6, int(min(bw, bh) * 0.12))) if is_interior else 0
    x0 = max(0, int(math.floor(bx + pad)))
    y0 = max(0, int(math.floor(by + pad)))
    x1 = min(iw, int(math.ceil(bx + bw - pad)))
    y1 = min(ih, int(math.ceil(by + bh - pad)))
    if x1 - x0 < 5 or y1 - y0 < 5:
        return None
    return arr[y0:y1, x0:x1]


def measure_patch_ink(arr: np.ndarray, t_item: dict) -> tuple[float, float, bool]:
    """Measure tight text ink (width_px, height_px, valid) inside an image patch."""
    patch = _crop_text_patch(arr, t_item)
    if patch is None or patch.size == 0:
        return 0.0, 0.0, False
    flat = patch.reshape(-1, 3)
    if len(flat) < 20:
        return 0.0, 0.0, False

    # Interior 4-bit quantized mode bin for background color
    q = (flat >> 4).astype(np.int32)
    keys = (q[:, 0] << 8) | (q[:, 1] << 4) | q[:, 2]
    uniq, counts = np.unique(keys, return_counts=True)
    mode_key = uniq[int(np.argmax(counts))]
    bg_rgb = np.median(flat[keys == mode_key], axis=0).astype(np.float32)

    dist = np.linalg.norm(patch.astype(np.float32) - bg_rgb, axis=2)
    if float(dist.max()) < 30.0:
        return 0.0, 0.0, False
    try:
        thr = max(28.0, float(threshold_otsu(dist)) * 0.70)
    except ValueError:
        thr = 40.0
    mask = dist >= thr

    # Strip full-edge border lines (>75% row/col occupancy) left inside tight boxes
    ph, pw = mask.shape
    row_occ = mask.mean(axis=1)
    col_occ = mask.mean(axis=0)
    while ph > 4 and (row_occ[0] > 0.75 or row_occ[-1] > 0.75):
        if row_occ[0] > 0.75:
            mask = mask[1:, :]
        if mask.shape[0] > 4 and mask.mean(axis=1)[-1] > 0.75:
            mask = mask[:-1, :]
        ph = mask.shape[0]
        row_occ = mask.mean(axis=1)
    while pw > 4 and (col_occ[0] > 0.75 or col_occ[-1] > 0.75):
        if col_occ[0] > 0.75:
            mask = mask[:, 1:]
        if mask.shape[1] > 4 and mask.mean(axis=0)[-1] > 0.75:
            mask = mask[:, :-1]
        pw = mask.shape[1]
        col_occ = mask.mean(axis=0)

    frac = float(mask.mean()) if mask.size else 0.0
    if frac < 0.015 or frac > 0.65:
        return 0.0, 0.0, False
    ys, xs = np.where(mask)
    if len(xs) == 0:
        return 0.0, 0.0, False
    ink_w = float(xs.max() - xs.min() + 1)
    ink_h = float(ys.max() - ys.min() + 1)
    if ink_w < 4.0 or ink_h < 4.0:
        return 0.0, 0.0, False
    return ink_w, ink_h, True


def _apply_overflow_cap(k: float, cur_w: float, cur_h: float, t_item: dict) -> float:
    """Enforce hard interior box overflow caps (ink + em line-box) so calibrated text never wraps or clips."""
    binding = t_item.get("binding") or {}
    sb = t_item.get("source_bbox")
    if binding.get("mode") != "shape_interior" or not sb or len(sb) != 4:
        return k
    bw, bh = float(sb[2]), float(sb[3])
    pad = max(3.0, min(6.0, min(bw, bh) * 0.12))
    avail_w = max(8.0, bw - 2.0 * pad)
    avail_h = max(8.0, bh - 2.0 * pad)
    cap_w = (avail_w * 0.86) / max(cur_w, 1e-6)
    cap_h = (avail_h * 0.78) / max(cur_h, 1e-6)
    runs = t_item.get("runs") or []
    if runs:
        max_fs = max(float(r.get("font_size_px", 12.0)) for r in runs)
        n_lines = max(1, len(_plain_text(runs).splitlines()))
        lh = max(1.0, float(t_item.get("line_height", 1.12) or 1.12))
        cap_em = (avail_h * 0.94) / max(max_fs * n_lines * lh * 0.95, 1e-6)
        return min(k, cap_w, cap_h, cap_em)
    return min(k, cap_w, cap_h)


def _scale_runs_inplace(runs: list[dict], k: float) -> None:
    """Scale every run proportionally by `k`, preserving exact multi-run & sub/sup ratios."""
    for run in runs:
        old_fs = float(run.get("font_size_px", 12.0))
        run["font_size_px"] = round(max(6.0, old_fs * k), 2)


def _plain_text(runs: list[dict]) -> str:
    return "".join(str(r.get("text", "")) for r in runs)


def calibrate_text_manifest(
    source_png: Path,
    text_manifest: dict,
    *,
    min_scale: float = 0.92,
    max_scale: float = 1.42,
) -> tuple[dict, dict[str, Any]]:
    """Stage 1: Independent per-element 1:1 ink calibration against the source raster."""
    src_arr = np.asarray(Image.open(source_png).convert("RGB"), dtype=np.uint8)
    out_tm = copy.deepcopy(text_manifest)

    details: list[dict[str, Any]] = []
    factors: list[float] = []
    adjusted = 0

    for t_item in out_tm.get("text_elements", []):
        tid = str(t_item.get("id", ""))
        runs = t_item.get("runs") or []
        txt = _plain_text(runs).strip()
        if not runs or not txt:
            continue
        lh = float(t_item.get("line_height", 1.12) or 1.12)
        src_w, src_h, ok = measure_patch_ink(src_arr, t_item)
        cur_w, cur_h = measure_runs_ink_size(runs, line_height=lh, scale=1.0)
        if not ok or cur_w < 3.0 or cur_h < 3.0:
            details.append({"id": tid, "text": txt, "skipped": True, "reason": "insufficient_ink"})
            continue

        k_h = src_h / cur_h
        k_w = src_w / cur_w
        # Guard wild divergence caused by stray glyph/dot/border inside crop
        if max(k_h, k_w) / max(min(k_h, k_w), 1e-6) > 1.85:
            # Prefer height ratio when width includes wide punctuation/spacing or vice versa
            k_raw = min(k_h, k_w) if len(txt) > 4 else k_h
        elif len(txt) <= 4:
            k_raw = 0.65 * k_h + 0.35 * k_w
        else:
            k_raw = 0.50 * k_h + 0.50 * k_w

        k = max(float(min_scale), min(float(max_scale), k_raw))
        k_capped = _apply_overflow_cap(k, cur_w, cur_h, t_item)
        # Enforce hard overflow cap and keep scales within [min_scale, max_scale] where room allows
        k_final = min(k_capped, float(max_scale))
        if (t_item.get("binding") or {}).get("mode") != "shape_interior":
            k_final = max(float(min_scale), k_final)
        elif k_capped >= float(min_scale):
            k_final = max(float(min_scale), k_final)
        if cur_w <= 1.0 or cur_h <= 1.0:
            k_final = 1.0
        old_fs0 = float(runs[0].get("font_size_px", 12.0))
        changed = abs(k_final - 1.0) >= 0.03
        if changed:
            _scale_runs_inplace(runs, k_final)
            adjusted += 1
        factors.append(k_final)
        details.append(
            {
                "id": tid,
                "text": txt,
                "skipped": False,
                "src_ink": [round(src_w, 1), round(src_h, 1)],
                "cur_ink": [round(cur_w, 1), round(cur_h, 1)],
                "k_h": round(k_h, 3),
                "k_w": round(k_w, 3),
                "scale_applied": round(k_final, 3),
                "overflow_capped": k_capped < k - 1e-3,
                "fs0_before": round(old_fs0, 2),
                "fs0_after": round(float(runs[0].get("font_size_px", 12.0)), 2),
            }
        )

    report = {
        "stage": "pre",
        "source_png": str(Path(source_png).resolve()),
        "total_elements": len(out_tm.get("text_elements", [])),
        "calibrated_count": len(factors),
        "adjusted_count": adjusted,
        "median_scale": round(float(np.median(factors)), 3) if factors else 1.0,
        "elements": details,
    }
    return out_tm, report


def _load_preview_aligned(path: Path, target_size: tuple[int, int], pptx_path: Path | None = None) -> np.ndarray:
    if pptx_path is not None:
        from verify_pptx import crop_pptx_content_viewport

        tmp = path.parent / "_ts_pptx_crop_tmp.png"
        try:
            crop_pptx_content_viewport(Path(pptx_path), Path(path), tmp)
            im = Image.open(tmp).convert("RGB")
        finally:
            tmp.unlink(missing_ok=True)
    else:
        im = Image.open(path).convert("RGB")
    if im.size != target_size:
        im = im.resize(target_size, Image.Resampling.BILINEAR)
    return np.asarray(im, dtype=np.uint8)


def audit_and_refine_rendered_text(
    source_png: Path,
    vsdx_preview_png: Path | None,
    pptx_path: Path | None,
    pptx_preview_png: Path | None,
    text_manifest: dict,
    *,
    tol: float = 0.08,
    min_corr: float = 0.92,
    max_corr: float = 1.18,
) -> tuple[dict, dict[str, Any]]:
    """Stage 2: Dual-format rendered text ink audit and damped proportional refinement."""
    src_im = Image.open(source_png).convert("RGB")
    target_size = src_im.size
    src_arr = np.asarray(src_im, dtype=np.uint8)
    v_arr = _load_preview_aligned(vsdx_preview_png, target_size) if vsdx_preview_png else None
    p_arr = _load_preview_aligned(pptx_preview_png, target_size, pptx_path=pptx_path) if pptx_preview_png else None

    out_tm = copy.deepcopy(text_manifest)
    v_hr, v_wr, p_hr, p_wr = [], [], [], []
    details: list[dict[str, Any]] = []
    adjusted = 0

    for t_item in out_tm.get("text_elements", []):
        tid = str(t_item.get("id", ""))
        runs = t_item.get("runs") or []
        txt = _plain_text(runs).strip()
        if not runs or not txt:
            continue
        sh_w, sh_h, s_ok = measure_patch_ink(src_arr, t_item)
        if not s_ok:
            details.append({"id": tid, "text": txt, "skipped": True})
            continue

        ratios_h: list[float] = []
        ratios_w: list[float] = []
        entry: dict[str, Any] = {"id": tid, "text": txt, "src_ink": [round(sh_w, 1), round(sh_h, 1)]}

        if v_arr is not None:
            vw, vh, vok = measure_patch_ink(v_arr, t_item)
            if vok:
                rh, rw = vh / sh_h, vw / sh_w
                entry["vsdx_ink"] = [round(vw, 1), round(vh, 1)]
                entry["vsdx_ratio"] = [round(rw, 3), round(rh, 3)]
                if 0.4 <= rh <= 2.2:
                    v_hr.append(rh)
                    ratios_h.append(rh)
                if 0.4 <= rw <= 2.2:
                    v_wr.append(rw)
                    ratios_w.append(rw)

        if p_arr is not None:
            pw, ph, pok = measure_patch_ink(p_arr, t_item)
            if pok:
                rh, rw = ph / sh_h, pw / sh_w
                entry["pptx_ink"] = [round(pw, 1), round(ph, 1)]
                entry["pptx_ratio"] = [round(rw, 3), round(rh, 3)]
                if 0.4 <= rh <= 2.2:
                    p_hr.append(rh)
                    ratios_h.append(rh)
                if 0.4 <= rw <= 2.2:
                    p_wr.append(rw)
                    ratios_w.append(rw)

        if not ratios_h and not ratios_w:
            entry["skipped"] = True
            details.append(entry)
            continue

        avg_h = float(np.median(ratios_h)) if ratios_h else 1.0
        avg_w = float(np.median(ratios_w)) if ratios_w else 1.0
        if len(txt) <= 4:
            avg_ratio = 0.65 * avg_h + 0.35 * avg_w
        else:
            avg_ratio = 0.50 * avg_h + 0.50 * avg_w

        corr = 1.0
        if abs(avg_ratio - 1.0) > tol:
            # Conservative damped correction toward 1.0
            raw_corr = 1.0 / max(avg_ratio, 0.25)
            damped = 1.0 + 0.85 * (raw_corr - 1.0)
            corr = max(float(min_corr), min(float(max_corr), damped))
            # Respect interior overflow cap using current estimated rendered size
            cur_w, cur_h = measure_runs_ink_size(runs, line_height=float(t_item.get("line_height", 1.12) or 1.12), scale=1.0)
            corr = min(corr, _apply_overflow_cap(corr, max(cur_w, 1.0), max(cur_h, 1.0), t_item))
            if abs(corr - 1.0) >= 0.03:
                _scale_runs_inplace(runs, corr)
                adjusted += 1
            else:
                corr = 1.0

        entry["combined_ratio"] = round(avg_ratio, 3)
        entry["corr_applied"] = round(corr, 3)
        details.append(entry)

    report = {
        "stage": "audit",
        "source_png": str(Path(source_png).resolve()),
        "median_h_ratio_vsdx": round(float(np.median(v_hr)), 3) if v_hr else None,
        "median_w_ratio_vsdx": round(float(np.median(v_wr)), 3) if v_wr else None,
        "median_h_ratio_pptx": round(float(np.median(p_hr)), 3) if p_hr else None,
        "median_w_ratio_pptx": round(float(np.median(p_wr)), 3) if p_wr else None,
        "adjusted_count": adjusted,
        "elements": details,
    }
    return out_tm, report


def main() -> int:
    parser = argparse.ArgumentParser(description="Two-stage per-element text-scale calibration & dual-format audit.")
    parser.add_argument("--stage", choices=["pre", "audit"], required=True)
    parser.add_argument("--source", required=True, type=Path)
    parser.add_argument("--manifest", required=True, type=Path)
    parser.add_argument("--out-manifest", required=True, type=Path)
    parser.add_argument("--report", type=Path)
    parser.add_argument("--vsdx-preview", type=Path)
    parser.add_argument("--pptx", type=Path)
    parser.add_argument("--pptx-preview", type=Path)
    parser.add_argument("--tol", type=float, default=0.08)
    args = parser.parse_args()

    tm = json.loads(args.manifest.read_text(encoding="utf-8-sig"))
    if args.stage == "pre":
        out_tm, rep = calibrate_text_manifest(args.source, tm)
    else:
        out_tm, rep = audit_and_refine_rendered_text(
            args.source,
            args.vsdx_preview,
            args.pptx,
            args.pptx_preview,
            tm,
            tol=args.tol,
        )

    args.out_manifest.parent.mkdir(parents=True, exist_ok=True)
    args.out_manifest.write_text(json.dumps(out_tm, ensure_ascii=False, indent=2), encoding="utf-8")
    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(rep, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({k: v for k, v in rep.items() if k != "elements"}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
