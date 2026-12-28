#!/usr/bin/env python3
"""L2 static OPC/no-bitmap/whitelist gate + L3 Visio COM render + L4 visual diff metrics."""

from __future__ import annotations

import argparse
import json
import math
from pathlib import Path
import re
import sys
import zipfile

from lxml import etree
import numpy as np
from PIL import Image, ImageDraw
from scipy import ndimage
from skimage.color import deltaE_ciede2000, rgb2lab
from skimage.feature import canny
from skimage.metrics import structural_similarity

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))


VISIO_NS = "http://schemas.microsoft.com/office/visio/2012/main"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
NS = {"v": VISIO_NS, "r": REL_NS, "ct": CT_NS}

REQUIRED_PARTS = {
    "[Content_Types].xml",
    "_rels/.rels",
    "visio/document.xml",
    "visio/pages/pages.xml",
    "visio/pages/page1.xml",
}
RASTER_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
SCI_NOTATION_RE = re.compile(r"(?<![A-Za-z0-9_])[-+]?\d+(?:\.\d+)?[eE][-+]?\d+(?![A-Za-z0-9_])")
NONFINITE_RE = re.compile(r"(?<![A-Za-z_])(?:nan|[-+]?inf(?:inity)?)(?![A-Za-z_])", re.I)


def _cell_val(elem: etree._Element, name: str) -> str | None:
    node = elem.find(f"v:Cell[@N='{name}']", namespaces=NS)
    if node is not None:
        return node.get("V")
    return None


def _user_val(elem: etree._Element, row_name: str) -> str | None:
    node = elem.find(f"v:Section[@N='User']/v:Row[@N='{row_name}']/v:Cell[@N='Value']", namespaces=NS)
    if node is not None:
        return node.get("V")
    return None


def _normalize_text(text: str) -> str:
    return re.sub(r"\s+", "", str(text or "")).lower()


def _extract_manifest_texts(manifest: dict | None) -> list[str]:
    if not manifest:
        return []
    out: list[str] = []
    for item in manifest.get("text_elements", []):
        if "runs" in item:
            t = "".join(str(r.get("text", "")) for r in item["runs"])
        else:
            t = str(item.get("content", ""))
        nt = _normalize_text(t)
        if nt:
            out.append(nt)
    return out


def _rels_target_path(rels_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    base = Path(rels_part).parent
    if base.name == "_rels":
        base = base.parent
    combined = (base / target).as_posix()
    # Normalize ../ segments
    parts: list[str] = []
    for seg in combined.split("/"):
        if seg in ("", "."):
            continue
        if seg == "..":
            if parts:
                parts.pop()
        else:
            parts.append(seg)
    return "/".join(parts)


def audit_vsdx_static(
    vsdx_path: Path,
    *,
    text_manifest: dict | None = None,
    max_aux_area_ratio: float = 0.35,
) -> dict:
    """Run L2 static OPC, schema, no-bitmap smuggling, whitelist, whiteboard, and text recall checks."""
    errors: list[str] = []
    warnings: list[str] = []

    if not vsdx_path.is_file():
        return {"status": "FAIL", "errors": [f"File not found: {vsdx_path}"], "warnings": []}

    try:
        zf = zipfile.ZipFile(vsdx_path, "r")
    except Exception as exc:
        return {"status": "FAIL", "errors": [f"Invalid ZIP/VSDX: {exc}"], "warnings": []}

    with zf:
        bad = zf.testzip()
        if bad is not None:
            errors.append(f"Corrupt ZIP entry: {bad}")
        names = set(zf.namelist())
        missing = sorted(REQUIRED_PARTS - names)
        if missing:
            errors.append(f"Missing required OPC parts: {missing}")

        # Check raster media files inside visio/media/
        for name in sorted(names):
            low = name.lower()
            if low.startswith("visio/media/") and Path(low).suffix in RASTER_EXTENSIONS:
                errors.append(f"RASTER_SMUGGLING: forbidden raster media in package: {name}")

        # Check .rels closure
        for rel_name in sorted(n for n in names if n.endswith(".rels")):
            try:
                rel_root = etree.fromstring(zf.read(rel_name))
            except Exception as exc:
                errors.append(f"Invalid XML in {rel_name}: {exc}")
                continue
            for rel in rel_root.findall("r:Relationship", namespaces=NS):
                if rel.get("TargetMode") == "External":
                    continue
                target = rel.get("Target", "")
                resolved = _rels_target_path(rel_name, target)
                if resolved and resolved not in names:
                    errors.append(f"Broken relationship in {rel_name}: {target} -> {resolved}")

        if "visio/pages/page1.xml" not in names:
            return {"status": "FAIL", "errors": errors, "warnings": warnings}

        try:
            page_root = etree.fromstring(zf.read("visio/pages/page1.xml"))
        except Exception as exc:
            return {"status": "FAIL", "errors": [f"Invalid page1.xml: {exc}"], "warnings": warnings}

        if etree.QName(page_root.tag).namespace != VISIO_NS:
            errors.append(f"Unexpected page1.xml namespace: {etree.QName(page_root.tag).namespace}")

        # Page dimensions
        page_w = 10.0
        page_h = 7.5
        src_w = None
        src_h = None
        profile = "fidelity_first"
        if "visio/pages/pages.xml" in names:
            pages_root = etree.fromstring(zf.read("visio/pages/pages.xml"))
            ps = pages_root.find(".//v:Page/v:PageSheet", namespaces=NS)
            if ps is not None:
                pw_s = _cell_val(ps, "PageWidth")
                ph_s = _cell_val(ps, "PageHeight")
                if pw_s and ph_s:
                    page_w, page_h = float(pw_s), float(ph_s)
                sw_s = _user_val(ps, "SourceWidthPx")
                sh_s = _user_val(ps, "SourceHeightPx")
                if sw_s and sh_s:
                    src_w, src_h = float(sw_s), float(sh_s)
                pr_s = _user_val(ps, "QA_Profile")
                if pr_s:
                    profile = pr_s

        if src_w and src_h and page_w > 0 and page_h > 0:
            ar_err = abs((page_w / page_h) - (src_w / src_h)) / (src_w / src_h)
            if ar_err > 0.005:
                errors.append(f"Aspect ratio mismatch: {ar_err*100:.2f}% (>0.5%)")

        page_area = max(page_w * page_h, 1e-6)
        seen_ids: set[str] = set()
        top_shapes_node = page_root.find("v:Shapes", namespaces=NS)
        top_shapes = list(top_shapes_node.findall("v:Shape", namespaces=NS)) if top_shapes_node is not None else []
        all_shapes = list(page_root.findall(".//v:Shape", namespaces=NS))
        out_of_bounds_area = 0.0
        collected_texts: list[str] = []
        aux_count = 0
        shape_count = len(all_shapes)

        for shape in all_shapes:
            sid = shape.get("ID")
            if not sid:
                errors.append("Shape missing ID attribute")
            elif sid in seen_ids:
                errors.append(f"Duplicate Shape ID: {sid}")
            else:
                seen_ids.add(sid)

            origin = _user_val(shape, "QA_Origin") or ""
            is_aux_whitelisted = origin == "office_aux_vector"

            # Check numeric hygiene on Cells inside shape
            for cell in shape.findall(".//v:Cell", namespaces=NS):
                cname = cell.get("N", "")
                val = cell.get("V")
                form = cell.get("F")
                if val is not None:
                    if NONFINITE_RE.search(val):
                        errors.append(f"Non-finite cell V in Shape {sid}.{cname}: {val!r}")
                    is_color = val.startswith("#") or "Color" in cname or cname in ("FillForegnd", "FillBkgnd", "ShdwForegnd")
                    if not is_color and SCI_NOTATION_RE.search(val) and cname not in ("Value", "Prompt"):
                        errors.append(f"Scientific notation in Shape {sid}.{cname} V={val!r}")
                if form is not None and SCI_NOTATION_RE.search(form) and not form.startswith('"'):
                    errors.append(f"Scientific notation in Shape {sid}.{cname} F={form!r}")

            # Check dimensions
            is_1d = _cell_val(shape, "ObjType") == "2" or shape.find("v:Cell[@N='BeginX']", namespaces=NS) is not None
            w_s = _cell_val(shape, "Width")
            h_s = _cell_val(shape, "Height")
            w_val = float(w_s) if w_s is not None else 0.0
            h_val = float(h_s) if h_s is not None else 0.0
            if not is_1d and shape.get("Type") != "Foreign":
                if w_val <= 0 or h_val <= 0:
                    # Group shapes could have computed bounds, still require > 0
                    errors.append(f"Shape {sid} has non-positive 2D size: W={w_val}, H={h_val}")

            # Check ForeignData / Bitmap smuggling + whitelist
            foreign = shape.find("v:ForeignData", namespaces=NS)
            is_foreign_shape = shape.get("Type") == "Foreign" or foreign is not None
            if is_foreign_shape:
                ftype = (foreign.get("ForeignType", "") if foreign is not None else "").lower()
                if "bitmap" in ftype or "dib" in ftype:
                    errors.append(f"RASTER_SMUGGLING: Shape {sid} has Bitmap ForeignData ({ftype})")
                elif not is_aux_whitelisted:
                    errors.append(
                        f"UNWHITELISTED_FOREIGN: Shape {sid} has ForeignData ({ftype}) without User.QA_Origin=office_aux_vector"
                    )
                else:
                    aux_count += 1
                    area_ratio = abs(w_val * h_val) / page_area
                    if area_ratio > max_aux_area_ratio:
                        errors.append(
                            f"AUX_TOO_LARGE: Shape {sid} office_aux_vector area ratio {area_ratio:.2f} > {max_aux_area_ratio}"
                        )
            elif is_aux_whitelisted:
                aux_count += 1

            # Check character/paragraph ref closure inside <Text>
            text_el = shape.find("v:Text", namespaces=NS)
            if text_el is not None:
                raw_txt = "".join(text_el.itertext())
                if raw_txt:
                    collected_texts.append(raw_txt)
                char_rows = {
                    r.get("IX") for r in shape.findall("v:Section[@N='Character']/v:Row", namespaces=NS)
                }
                para_rows = {
                    r.get("IX") for r in shape.findall("v:Section[@N='Paragraph']/v:Row", namespaces=NS)
                }
                for cp in text_el.findall(".//v:cp", namespaces=NS):
                    ix = cp.get("IX")
                    if ix is not None and char_rows and ix not in char_rows:
                        errors.append(f"Shape {sid} <cp IX='{ix}'> missing Character row")
                for pp in text_el.findall(".//v:pp", namespaces=NS):
                    ix = pp.get("IX")
                    if ix is not None and para_rows and ix not in para_rows:
                        errors.append(f"Shape {sid} <pp IX='{ix}'> missing Paragraph row")

            # Also count LaTeX metadata for office_aux_vector recall in fidelity_first
            if is_aux_whitelisted and profile == "fidelity_first":
                latex = _user_val(shape, "LaTeX")
                if latex:
                    collected_texts.append(latex)

            # Check degenerate zero-length 1D connectors
            if is_1d:
                bx_s = _cell_val(shape, "BeginX")
                by_s = _cell_val(shape, "BeginY")
                ex_s = _cell_val(shape, "EndX")
                ey_s = _cell_val(shape, "EndY")
                if bx_s and by_s and ex_s and ey_s:
                    if abs(float(ex_s) - float(bx_s)) < 1e-6 and abs(float(ey_s) - float(by_s)) < 1e-6:
                        geom_rows = shape.findall("v:Section[@N='Geometry']/v:Row", namespaces=NS)
                        if len(geom_rows) <= 2:
                            errors.append(f"BROKEN_CONNECTOR: Degenerate zero-length connector Shape {sid}")

        # Check <Connects> closure against all Shape IDs
        for conn in page_root.findall("v:Connects/v:Connect", namespaces=NS):
            from_s = conn.get("FromSheet")
            to_s = conn.get("ToSheet")
            if not from_s or from_s not in seen_ids or not to_s or to_s not in seen_ids:
                errors.append(
                    f"BROKEN_CONNECTOR: Connect FromSheet={from_s!r} ToSheet={to_s!r} references missing Shape ID"
                )

        # Top-level checks: out-of-bounds & static whiteboard guard
        total_top = max(len(top_shapes), 1)
        for idx, shape in enumerate(top_shapes):
            px_s = _cell_val(shape, "PinX")
            py_s = _cell_val(shape, "PinY")
            w_s = _cell_val(shape, "Width")
            h_s = _cell_val(shape, "Height")
            if px_s and py_s and w_s and h_s:
                px, py, w, h = float(px_s), float(py_s), abs(float(w_s)), abs(float(h_s))
                left, right = px - w / 2.0, px + w / 2.0
                bottom, top = py - h / 2.0, py + h / 2.0
                in_l, in_r = max(0.0, left), min(page_w, right)
                in_b, in_t = max(0.0, bottom), min(page_h, top)
                inside = max(0.0, in_r - in_l) * max(0.0, in_t - in_b)
                area = w * h
                out_of_bounds_area += max(0.0, area - inside)

                # Static whiteboard guard: opaque white >80% page area NOT in first 25% of top shapes
                # Skip Group containers (they hold nested shapes without an opaque whiteboard fill)
                if shape.get("Type") != "Group":
                    fill_pat = _cell_val(shape, "FillPattern")
                    fill_fg = (_cell_val(shape, "FillForegnd") or "").upper()
                    fill_tr = float(_cell_val(shape, "FillForegndTrans") or 0.0)
                    is_opaque_white = (fill_pat in ("1", None)) and (fill_fg in ("#FFFFFF", "1")) and fill_tr < 0.05
                    if is_opaque_white and (area / page_area) > 0.80 and idx > max(1, int(total_top * 0.25)):
                        errors.append(
                            f"STATIC_WHITEBOARD_RISK: Shape {shape.get('ID')} opaque white ({area/page_area:.1%}) at z-pos {idx}/{total_top}"
                        )

        oob_ratio = out_of_bounds_area / page_area
        if oob_ratio > 0.02 and all_shapes:
            errors.append(f"Out-of-bounds area ratio {oob_ratio:.2%} > 2%")

        # Text recall
        expected_texts = _extract_manifest_texts(text_manifest)
        text_recall = 1.0
        if expected_texts:
            haystack = _normalize_text(" ".join(collected_texts))
            hits = sum(1 for item in expected_texts if item in haystack)
            text_recall = hits / len(expected_texts)
            if text_recall < 0.98:
                missing_items = [item for item in expected_texts if item not in haystack][:5]
                errors.append(f"Text recall {text_recall:.2%} < 98% (missing sample: {missing_items})")

    group_count = sum(1 for sh in all_shapes if sh.get("Type") == "Group")
    return {
        "status": "PASS" if not errors else "FAIL",
        "file": str(vsdx_path.resolve()),
        "shape_count": shape_count,
        "group_count": group_count,
        "aux_vector_count": aux_count,
        "page_size_in": [round(page_w, 6), round(page_h, 6)],
        "oob_area_ratio": round(oob_ratio, 6),
        "text_recall": round(text_recall, 4),
        "errors": errors,
        "warnings": warnings,
    }


def compute_visual_metrics(
    source_png: Path,
    rendered_png: Path,
    *,
    diff_panel_path: Path | None = None,
) -> dict:
    """Compute L4 visual fidelity metrics between source raster and Visio preview PNG."""
    src_img = Image.open(source_png).convert("RGB")
    ren_img = Image.open(rendered_png).convert("RGB")
    w, h = src_img.size
    if ren_img.size != (w, h):
        ren_img = ren_img.resize((w, h), Image.Resampling.BICUBIC)

    src_arr = np.asarray(src_img, dtype=np.uint8)
    ren_arr = np.asarray(ren_img, dtype=np.uint8)

    # SSIM (raw 7x7 + 1.5px Gaussian-tolerant SSIM for native font hinting differences)
    ssim_val = float(structural_similarity(src_arr, ren_arr, channel_axis=2, data_range=255))
    src_blur = ndimage.gaussian_filter(src_arr.astype(np.float32), sigma=(1.5, 1.5, 0))
    ren_blur = ndimage.gaussian_filter(ren_arr.astype(np.float32), sigma=(1.5, 1.5, 0))
    gauss15_ssim_val = float(structural_similarity(src_blur, ren_blur, channel_axis=2, data_range=255))

    # Foreground masks (luminance < 245)
    src_gray = np.dot(src_arr[..., :3], [0.299, 0.587, 0.114])
    ren_gray = np.dot(ren_arr[..., :3], [0.299, 0.587, 0.114])
    src_fg = src_gray < 245
    ren_fg = ren_gray < 245

    def bbox_of(mask: np.ndarray) -> tuple[int, int, int, int] | None:
        ys, xs = np.where(mask)
        if xs.size == 0:
            return None
        return int(xs.min()), int(ys.min()), int(xs.max()) + 1, int(ys.max()) + 1

    def rect_iou(a, b) -> float:
        if a is None and b is None:
            return 1.0
        if a is None or b is None:
            return 0.0
        ix1, iy1 = max(a[0], b[0]), max(a[1], b[1])
        ix2, iy2 = min(a[2], b[2]), min(a[3], b[3])
        inter = max(0, ix2 - ix1) * max(0, iy2 - iy1)
        union = (a[2] - a[0]) * (a[3] - a[1]) + (b[2] - b[0]) * (b[3] - b[1]) - inter
        return inter / union if union > 0 else 0.0

    fg_bbox_iou = float(rect_iou(bbox_of(src_fg), bbox_of(ren_fg)))

    # Edge F1 & bidirectional Chamfer normalized to 1000px width
    scale_norm = 1000.0 / max(w, 1)
    src_edge = canny(src_gray / 255.0, sigma=1.2)
    ren_edge = canny(ren_gray / 255.0, sigma=1.2)
    if src_edge.any() and ren_edge.any():
        dist_to_ren = ndimage.distance_transform_edt(~ren_edge)
        dist_to_src = ndimage.distance_transform_edt(~src_edge)
        tol = max(1.5, 2.0 / scale_norm)
        precision = float((dist_to_src[ren_edge] <= tol).mean())
        recall = float((dist_to_ren[src_edge] <= tol).mean())
        edge_f1 = (2 * precision * recall / (precision + recall)) if (precision + recall) > 0 else 0.0
        chamfer = float(0.5 * (dist_to_ren[src_edge].mean() + dist_to_src[ren_edge].mean()) * scale_norm)
    else:
        edge_f1 = 1.0 if (not src_edge.any() and not ren_edge.any()) else 0.0
        chamfer = 0.0 if edge_f1 == 1.0 else 999.0

    # Color deltaE2000 on foreground intersection
    inter_fg = src_fg & ren_fg
    if inter_fg.any():
        src_lab = rgb2lab(src_arr[inter_fg].reshape(-1, 1, 3) / 255.0).reshape(-1, 3)
        ren_lab = rgb2lab(ren_arr[inter_fg].reshape(-1, 1, 3) / 255.0).reshape(-1, 3)
        de = deltaE_ciede2000(src_lab, ren_lab)
        de_median = float(np.median(de))
        de_p90 = float(np.percentile(de, 90))
    else:
        de_median, de_p90 = 0.0, 0.0

    # Ink recall (3px dilation)
    src_fg_dil = ndimage.binary_dilation(src_fg, iterations=3)
    ren_fg_dil = ndimage.binary_dilation(ren_fg, iterations=3)
    ink_recall = float((src_fg & ren_fg_dil).sum() / max(int(src_fg.sum()), 1))

    # 8x8 grid whiteboard hole / overfill guard
    white_hole_cells: list[list[int]] = []
    overfill_cells: list[list[int]] = []
    gh, gw = max(1, h // 8), max(1, w // 8)
    for r in range(8):
        for c in range(8):
            y1, y2 = r * gh, h if r == 7 else (r + 1) * gh
            x1, x2 = c * gw, w if c == 7 else (c + 1) * gw
            sf = float(src_fg[y1:y2, x1:x2].mean())
            rf = float(ren_fg[y1:y2, x1:x2].mean())
            if sf > 0.15 and rf < 0.03:
                white_hole_cells.append([r, c])
            if (rf - sf) > 0.40:
                overfill_cells.append([r, c])

    if diff_panel_path is not None:
        diff = np.abs(src_arr.astype(np.int16) - ren_arr.astype(np.int16)).mean(axis=2)
        heat = np.zeros_like(src_arr)
        heat[..., 0] = np.clip(diff * 3.0, 0, 255).astype(np.uint8)
        heat[..., 1] = np.clip(255 - diff * 2.0, 0, 180).astype(np.uint8)
        heat[..., 2] = 60
        panel = Image.new("RGB", (w * 3, h), (255, 255, 255))
        panel.paste(src_img, (0, 0))
        panel.paste(ren_img, (w, 0))
        panel.paste(Image.fromarray(heat), (w * 2, 0))
        draw = ImageDraw.Draw(panel)
        for r, c in white_hole_cells + overfill_cells:
            x1, y1 = c * gw, r * gh
            x2, y2 = (w if c == 7 else (c + 1) * gw), (h if r == 7 else (r + 1) * gh)
            draw.rectangle([w * 2 + x1, y1, w * 2 + x2, y2], outline=(255, 0, 0), width=4)
        diff_panel_path.parent.mkdir(parents=True, exist_ok=True)
        panel.save(diff_panel_path)

    l4_warnings: list[str] = []
    if ssim_val < 0.78:
        l4_warnings.append(f"LOW_SSIM: {ssim_val:.4f} < 0.78")
    if edge_f1 < 0.75:
        l4_warnings.append(f"LOW_EDGE_F1: {edge_f1:.4f} < 0.75")
    if de_median > 8.0:
        l4_warnings.append(f"HIGH_DELTA_E: {de_median:.2f} > 8.0")
    if white_hole_cells:
        l4_warnings.append(f"WHITE_HOLES: {len(white_hole_cells)} cells")
    if overfill_cells:
        l4_warnings.append(f"OVERFILL: {len(overfill_cells)} cells")

    return {
        "ssim": round(ssim_val, 4),
        "gauss15_ssim": round(gauss15_ssim_val, 4),
        "fg_bbox_iou": round(fg_bbox_iou, 4),
        "edge_f1": round(edge_f1, 4),
        "chamfer_px_1000w": round(chamfer, 3),
        "delta_e_median": round(de_median, 3),
        "delta_e_p90": round(de_p90, 3),
        "ink_recall": round(ink_recall, 4),
        "white_hole_cells": white_hole_cells,
        "overfill_cells": overfill_cells,
        "l4_warnings": l4_warnings,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify .vsdx via L2 static gate + L3 COM render + L4 visual diff.")
    parser.add_argument("--vsdx", required=True, type=Path)
    parser.add_argument("--source", type=Path, help="Original source image for L4 visual comparison")
    parser.add_argument("--manifest", type=Path, help="Optional text-manifest.json for recall check")
    parser.add_argument("--output-dir", type=Path, help="Directory for preview.png, qa_report.json, qa_diff_panel.png")
    parser.add_argument("--static-only", action="store_true")
    args = parser.parse_args()

    manifest = json.loads(args.manifest.read_text(encoding="utf-8-sig")) if args.manifest else None
    static_res = audit_vsdx_static(args.vsdx, text_manifest=manifest)
    report: dict = {"static": static_res, "render": None, "visual": None}

    if not args.static_only and static_res["status"] == "PASS":
        from render_vsdx_preview import render_preview

        out_dir = args.output_dir or args.vsdx.parent
        out_dir.mkdir(parents=True, exist_ok=True)
        preview_png = out_dir / "preview.png"
        dom_json = out_dir / "visio_dom_snapshot.json"
        render_res = render_preview(args.vsdx, preview_png, dom_json=dom_json)
        report["render"] = {k: v for k, v in render_res.items() if k != "shapes"}
        if args.source and args.source.is_file():
            report["visual"] = compute_visual_metrics(
                args.source,
                preview_png,
                diff_panel_path=out_dir / "qa_diff_panel.png",
            )

    if args.output_dir:
        args.output_dir.mkdir(parents=True, exist_ok=True)
        (args.output_dir / "qa_report.json").write_text(
            json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if static_res["status"] == "PASS" else 1


if __name__ == "__main__":
    raise SystemExit(main())
