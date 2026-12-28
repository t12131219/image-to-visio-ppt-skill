#!/usr/bin/env python3
"""L2 static gate, L3/L4 visual verification, viewport cropper, and cross-format parity for .pptx."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import re
import sys
import tempfile
import zipfile

from lxml import etree
from PIL import Image

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from verify_vsdx import (
    RASTER_EXTENSIONS,
    _extract_manifest_texts,
    _normalize_text,
    _rels_target_path,
    compute_visual_metrics,
)

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CP_CUST_NS = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"

REQUIRED_PPTX_PARTS = {
    "[Content_Types].xml",
    "_rels/.rels",
    "ppt/presentation.xml",
    "ppt/slides/slide1.xml",
}

NONFINITE_RE = re.compile(r"\b(?:NaN|Infinity|-Infinity|inf|-inf)\b", re.IGNORECASE)
SCI_RE = re.compile(r"(?<![A-Za-z0-9_])[-+]?\d+(?:\.\d+)?[eE][-+]?\d+")

SPPR_ORDER = [
    "xfrm",
    "custGeom",
    "prstGeom",
    "noFill",
    "solidFill",
    "gradFill",
    "blipFill",
    "pattFill",
    "grpFill",
    "ln",
    "effectLst",
    "effectDag",
    "scene3d",
    "sp3d",
    "extLst",
]
LN_ORDER = [
    "noFill",
    "solidFill",
    "gradFill",
    "pattFill",
    "prstDash",
    "custDash",
    "round",
    "bevel",
    "miter",
    "headEnd",
    "tailEnd",
    "extLst",
]


def _read_custom_props(zf: zipfile.ZipFile) -> dict[str, str]:
    out: dict[str, str] = {}
    if "docProps/custom.xml" not in zf.namelist():
        return out
    try:
        root = etree.fromstring(zf.read("docProps/custom.xml"))
        for prop in root.findall(f"{{{CP_CUST_NS}}}property"):
            k = prop.get("name")
            if k and len(prop) > 0 and prop[0].text is not None:
                out[k] = prop[0].text
    except Exception:
        pass
    return out


def _parse_descr(descr: str | None) -> dict:
    if not descr:
        return {}
    try:
        obj = json.loads(descr)
        return obj if isinstance(obj, dict) else {}
    except Exception:
        return {}


def _check_child_order(elem: etree._Element, order: list[str], label: str, errors: list[str]) -> None:
    rank = {name: i for i, name in enumerate(order)}
    last_r = -1
    last_name = ""
    for ch in elem:
        lname = etree.QName(ch.tag).localname
        r = rank.get(lname)
        if r is None:
            continue
        if r < last_r:
            errors.append(f"XSD_ORDER: {label} has <{lname}> after <{last_name}>")
        else:
            last_r = r
            last_name = lname


def audit_pptx_static(
    pptx_path: Path,
    *,
    text_manifest: dict | None = None,
    max_aux_area_ratio: float = 0.35,
) -> dict:
    """Run L2 static OPC, DrawingML XSD order, zero-bitmap smuggling, whitelist, whiteboard, and text recall checks."""
    errors: list[str] = []
    warnings: list[str] = []

    if not pptx_path.is_file():
        return {"status": "FAIL", "errors": [f"File not found: {pptx_path}"], "warnings": []}

    try:
        zf = zipfile.ZipFile(pptx_path, "r")
    except Exception as exc:
        return {"status": "FAIL", "errors": [f"Invalid ZIP/PPTX: {exc}"], "warnings": []}

    with zf:
        bad = zf.testzip()
        if bad is not None:
            errors.append(f"Corrupt ZIP entry: {bad}")
        names = set(zf.namelist())
        missing = sorted(REQUIRED_PPTX_PARTS - names)
        if missing:
            errors.append(f"Missing required OPC parts: {missing}")

        # Relationship closure
        for rel_name in sorted(n for n in names if n.endswith(".rels")):
            try:
                rel_root = etree.fromstring(zf.read(rel_name))
            except Exception as exc:
                errors.append(f"Invalid XML in {rel_name}: {exc}")
                continue
            for rel in rel_root.findall(f"{{{REL_PKG_NS}}}Relationship"):
                if rel.get("TargetMode") == "External":
                    continue
                target = rel.get("Target", "")
                resolved = _rels_target_path(rel_name, target)
                if resolved and resolved not in names:
                    errors.append(f"Broken relationship in {rel_name}: {target} -> {resolved}")

        if "ppt/slides/slide1.xml" not in names or "ppt/presentation.xml" not in names:
            return {"status": "FAIL", "errors": errors, "warnings": warnings}

        try:
            pres_root = etree.fromstring(zf.read("ppt/presentation.xml"))
            slide_root = etree.fromstring(zf.read("ppt/slides/slide1.xml"))
        except Exception as exc:
            return {"status": "FAIL", "errors": [f"Invalid XML: {exc}"], "warnings": warnings}

        props = _read_custom_props(zf)
        profile = props.get("QA_Profile", "fidelity_first")

        sld_sz = pres_root.find(f"{{{P_NS}}}sldSz")
        slide_w = int(sld_sz.get("cx", "12192000")) if sld_sz is not None else 12192000
        slide_h = int(sld_sz.get("cy", "6858000")) if sld_sz is not None else 6858000
        slide_area = max(slide_w * slide_h, 1)

        content_x = int(props.get("ContentX_EMU", "0"))
        content_y = int(props.get("ContentY_EMU", "0"))
        content_w = int(props.get("ContentW_EMU", str(slide_w)))
        content_h = int(props.get("ContentH_EMU", str(slide_h)))
        content_area = max(content_w * content_h, 1)

        src_w_s = props.get("SourceWidthPx")
        src_h_s = props.get("SourceHeightPx")
        if src_w_s and src_h_s and content_w > 0 and content_h > 0:
            sw, sh = float(src_w_s), float(src_h_s)
            ar_err = abs((content_w / content_h) - (sw / sh)) / (sw / sh)
            if ar_err > 0.005:
                errors.append(f"Content viewport aspect ratio mismatch: {ar_err*100:.2f}% (>0.5%)")

        sp_tree = slide_root.find(f".//{{{P_NS}}}spTree")
        if sp_tree is None:
            errors.append("slide1.xml missing <p:spTree>")
            return {"status": "FAIL", "errors": errors, "warnings": warnings}

        # Check raster media in ppt/media/ (ban unless paired with svgBlip)
        svg_blip_rids = {
            el.get(f"{{{R_NS}}}embed")
            for el in slide_root.findall(f".//{{{ASVG_NS}}}svgBlip")
            if el.get(f"{{{R_NS}}}embed")
        }
        has_svg_blip = bool(svg_blip_rids)
        for name in sorted(names):
            low = name.lower()
            if low.startswith("ppt/media/") and Path(low).suffix in RASTER_EXTENSIONS:
                if not has_svg_blip:
                    errors.append(f"RASTER_SMUGGLING: forbidden raster media in package: {name}")

        seen_ids: set[int] = set()
        aux_count = 0
        collected_texts: list[str] = []
        top_children = [
            ch
            for ch in sp_tree
            if etree.QName(ch.tag).localname in ("sp", "cxnSp", "grpSp", "pic", "graphicFrame")
        ]
        all_nodes = [
            el
            for el in sp_tree.iter()
            if etree.QName(el.tag).localname in ("sp", "cxnSp", "grpSp", "pic", "graphicFrame")
        ]
        # Skip root spTree nvGrpSpPr id=1
        for el in all_nodes:
            tag = etree.QName(el.tag).localname
            cnv = el.find(f".//{{{P_NS}}}cNvPr")
            if cnv is None:
                continue
            sid_s = cnv.get("id")
            if not sid_s or not sid_s.isdigit():
                errors.append(f"Shape <{tag}> missing numeric cNvPr id: {sid_s!r}")
                continue
            sid = int(sid_s)
            if sid < 2:
                errors.append(f"Shape <{tag}> uses reserved id={sid} (must be >= 2)")
            elif sid in seen_ids:
                errors.append(f"Duplicate cNvPr id={sid}")
            else:
                seen_ids.add(sid)

            meta = _parse_descr(cnv.get("descr"))
            origin = str(meta.get("qa_origin", ""))
            is_aux_whitelisted = origin == "office_aux_vector"
            if is_aux_whitelisted:
                aux_count += 1
                if profile == "fidelity_first" and meta.get("latex"):
                    collected_texts.append(str(meta["latex"]))

            sp_pr = el.find(f"{{{P_NS}}}spPr")
            if sp_pr is not None:
                _check_child_order(sp_pr, SPPR_ORDER, f"Shape {sid} <p:spPr>", errors)
                ln = sp_pr.find(f"{{{A_NS}}}ln")
                if ln is not None:
                    _check_child_order(ln, LN_ORDER, f"Shape {sid} <a:ln>", errors)

                xfrm = sp_pr.find(f"{{{A_NS}}}xfrm")
                cx_val, cy_val = 0, 0
                if xfrm is not None:
                    ext = xfrm.find(f"{{{A_NS}}}ext")
                    off = xfrm.find(f"{{{A_NS}}}off")
                    for node_nm, node in (("off", off), ("ext", ext)):
                        if node is not None:
                            for ak, av in node.attrib.items():
                                if NONFINITE_RE.search(av) or SCI_RE.search(av):
                                    errors.append(f"Invalid numeric {node_nm}.{ak}={av!r} in Shape {sid}")
                                elif node_nm == "ext":
                                    iv = int(av)
                                    if iv < 0:
                                        errors.append(f"Negative <a:ext {ak}={iv}> in Shape {sid}")
                                    if ak == "cx":
                                        cx_val = iv
                                    elif ak == "cy":
                                        cy_val = iv
                    if tag == "sp" and (cx_val <= 0 or cy_val <= 0):
                        # Open horizontal/vertical line encoded as custGeom allows 0 along thin axis
                        is_open_cust = sp_pr.find(f"{{{A_NS}}}custGeom") is not None and sp_pr.find(f"{{{A_NS}}}noFill") is not None
                        if not is_open_cust:
                            errors.append(f"Shape {sid} has non-positive 2D size: cx={cx_val}, cy={cy_val}")

                # Check compound path split on traced_vector
                if origin == "traced_vector":
                    paths = sp_pr.findall(f"{{{A_NS}}}custGeom/{{{A_NS}}}pathLst/{{{A_NS}}}path")
                    if len(paths) > 1:
                        errors.append(f"COMPOUND_PATH_SPLIT_RISK: Shape {sid} has {len(paths)} <a:path> elements")

            # Zero bitmap smuggling / whitelist for <p:pic>
            if tag == "pic":
                if not is_aux_whitelisted:
                    errors.append(f"RASTER_SMUGGLING: Unwhitelisted <p:pic> Shape {sid} without qa_origin=office_aux_vector")
                else:
                    area_ratio = (cx_val * cy_val) / max(content_area, 1) if (cx_val and cy_val) else 0.0
                    if area_ratio > max_aux_area_ratio:
                        errors.append(f"AUX_TOO_LARGE: Shape {sid} office_aux_vector area ratio {area_ratio:.2f} > {max_aux_area_ratio}")

            # Collect text runs (a:t and m:t)
            for tnode in el.findall(f".//{{{A_NS}}}t"):
                if tnode.text:
                    collected_texts.append(tnode.text)
            for mnode in el.findall(f".//{{{M_NS}}}t"):
                if mnode.text:
                    collected_texts.append(mnode.text)

        # Check connector closure (<a:stCxn>/<a:endCxn>)
        for cxn in sp_tree.findall(f".//{{{P_NS}}}cxnSp"):
            cnv = cxn.find(f"{{{P_NS}}}nvCxnSpPr/{{{P_NS}}}cNvPr")
            cid = cnv.get("id", "?") if cnv is not None else "?"
            for attr_tag in ("stCxn", "endCxn"):
                ref = cxn.find(f"{{{P_NS}}}nvCxnSpPr/{{{P_NS}}}cNvCxnSpPr/{{{A_NS}}}{attr_tag}")
                if ref is not None:
                    ref_id = ref.get("id", "")
                    if not ref_id.isdigit() or int(ref_id) not in seen_ids:
                        errors.append(f"BROKEN_CONNECTOR: cxnSp {cid} {attr_tag} references missing shape id={ref_id!r}")

        # Top-level out-of-bounds & whiteboard guard
        oob_area = 0.0
        total_top = max(len(top_children), 1)
        for idx, ch in enumerate(top_children):
            sp_pr = ch.find(f"{{{P_NS}}}spPr")
            xfrm = sp_pr.find(f"{{{A_NS}}}xfrm") if sp_pr is not None else None
            if xfrm is None:
                continue
            off = xfrm.find(f"{{{A_NS}}}off")
            ext = xfrm.find(f"{{{A_NS}}}ext")
            if off is None or ext is None:
                continue
            x, y = int(off.get("x", "0")), int(off.get("y", "0"))
            cx, cy = int(ext.get("cx", "0")), int(ext.get("cy", "0"))
            in_l, in_r = max(0, x), min(slide_w, x + cx)
            in_t, in_b = max(0, y), min(slide_h, y + cy)
            inside = max(0, in_r - in_l) * max(0, in_b - in_t)
            area = cx * cy
            oob_area += max(0, area - inside)

            if etree.QName(ch.tag).localname == "sp":
                srgb = sp_pr.find(f"{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
                if srgb is not None and (srgb.get("val") or "").upper() == "FFFFFF":
                    alpha_el = srgb.find(f"{{{A_NS}}}alpha")
                    op = int(alpha_el.get("val", "100000")) / 100000.0 if alpha_el is not None else 1.0
                    if op >= 0.95 and (area / content_area) > 0.80 and idx > max(1, int(total_top * 0.25)):
                        cnv = ch.find(f".//{{{P_NS}}}cNvPr")
                        sid = cnv.get("id", "?") if cnv is not None else "?"
                        errors.append(
                            f"STATIC_WHITEBOARD_RISK: Shape {sid} opaque white ({area/content_area:.1%}) at z-pos {idx}/{total_top}"
                        )

        oob_ratio = oob_area / slide_area
        if oob_ratio > 0.02 and top_children:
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

    group_count = sum(1 for el in all_nodes if etree.QName(el.tag).localname == "grpSp")
    return {
        "status": "PASS" if not errors else "FAIL",
        "file": str(pptx_path.resolve()),
        "shape_count": len(seen_ids),
        "group_count": group_count,
        "aux_vector_count": aux_count,
        "slide_size_emu": [slide_w, slide_h],
        "content_viewport_emu": [content_x, content_y, content_w, content_h],
        "oob_area_ratio": round(oob_ratio, 6),
        "text_recall": round(text_recall, 4),
        "errors": errors,
        "warnings": warnings,
    }


def crop_pptx_content_viewport(pptx_path: Path, preview_png: Path, cropped_png: Path) -> Path:
    """Crop full-slide PPTX preview PNG strictly to docProps/custom.xml ContentX/Y/W/H_EMU."""
    with zipfile.ZipFile(pptx_path, "r") as zf:
        pres_root = etree.fromstring(zf.read("ppt/presentation.xml"))
        sld_sz = pres_root.find(f"{{{P_NS}}}sldSz")
        slide_w = int(sld_sz.get("cx", "12192000")) if sld_sz is not None else 12192000
        slide_h = int(sld_sz.get("cy", "6858000")) if sld_sz is not None else 6858000
        props = _read_custom_props(zf)
        cx = int(props.get("ContentX_EMU", "0"))
        cy = int(props.get("ContentY_EMU", "0"))
        cw = int(props.get("ContentW_EMU", str(slide_w)))
        ch = int(props.get("ContentH_EMU", str(slide_h)))

    im = Image.open(preview_png).convert("RGB")
    iw, ih = im.size
    if cx == 0 and cy == 0 and cw == slide_w and ch == slide_h:
        cropped_png.parent.mkdir(parents=True, exist_ok=True)
        im.save(cropped_png)
        return cropped_png

    x1 = max(0, int(round((cx / slide_w) * iw)))
    y1 = max(0, int(round((cy / slide_h) * ih)))
    x2 = min(iw, int(round(((cx + cw) / slide_w) * iw)))
    y2 = min(ih, int(round(((cy + ch) / slide_h) * ih)))
    cropped_png.parent.mkdir(parents=True, exist_ok=True)
    im.crop((x1, y1, max(x1 + 1, x2), max(y1 + 1, y2))).save(cropped_png)
    return cropped_png


def compute_pptx_visual_metrics(
    source_png: Path,
    pptx_path: Path,
    preview_png: Path,
    *,
    diff_panel_path: Path | None = None,
) -> dict:
    with tempfile.TemporaryDirectory(prefix="pptx_crop_") as td:
        cropped = Path(td) / "viewport.png"
        crop_pptx_content_viewport(pptx_path, preview_png, cropped)
        return compute_visual_metrics(source_png, cropped, diff_panel_path=diff_panel_path)


def compute_cross_format_parity(
    vsdx_preview_png: Path,
    pptx_path: Path,
    pptx_preview_png: Path,
) -> dict:
    """Compare Visio preview vs content-viewport-cropped PowerPoint preview from the same IR."""
    with tempfile.TemporaryDirectory(prefix="pptx_parity_") as td:
        cropped = Path(td) / "viewport.png"
        crop_pptx_content_viewport(pptx_path, pptx_preview_png, cropped)
        m = compute_visual_metrics(vsdx_preview_png, cropped)
        return {
            "parity_ssim": m["ssim"],
            "parity_gauss15_ssim": m["gauss15_ssim"],
            "parity_fg_bbox_iou": m["fg_bbox_iou"],
            "parity_edge_f1": m["edge_f1"],
            "parity_delta_e_median": m["delta_e_median"],
            "parity_white_hole_cells": m["white_hole_cells"],
            "parity_overfill_cells": m["overfill_cells"],
        }


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify .pptx static gate and visual fidelity.")
    parser.add_argument("--pptx", required=True, type=Path)
    parser.add_argument("--source-image", type=Path)
    parser.add_argument("--preview-png", type=Path)
    parser.add_argument("--text-manifest", type=Path)
    parser.add_argument("--diff-panel", type=Path)
    parser.add_argument("--report", type=Path)
    args = parser.parse_args()

    tm = json.loads(args.text_manifest.read_text(encoding="utf-8-sig")) if args.text_manifest else None
    static = audit_pptx_static(args.pptx, text_manifest=tm)
    out: dict = {"static": static}
    if args.source_image and args.preview_png:
        out["visual"] = compute_pptx_visual_metrics(
            args.source_image, args.pptx, args.preview_png, diff_panel_path=args.diff_panel
        )
    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(out, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps(out, ensure_ascii=False))
    return 0 if static["status"] == "PASS" else 1


if __name__ == "__main__":
    raise SystemExit(main())
