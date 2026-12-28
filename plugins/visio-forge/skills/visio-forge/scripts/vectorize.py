#!/usr/bin/env python3
"""Pluggable local-first vectorization adapter (VectorizerAdapter).

Supported backends:
- local_skimage_contours: zero-extra-dep simplified contours (ideal for curves/ribbons in hybrid mode)
- local_vtracer: free Rust spline tracer (ideal for illustrations/3D gradients/trace mode)
- direct_svg: validate & pass through existing SVG (no <image> allowed)
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass, field
import json
import math
import os
from pathlib import Path
import re
import sys
import tempfile
from typing import Any

from fontTools.pens.qu2cuPen import Qu2CuPen
from fontTools.pens.recordingPen import RecordingPen
from fontTools.svgLib.path import parse_path
from lxml import etree
import numpy as np
from PIL import Image
from skimage.measure import approximate_polygon, find_contours

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from normalize_ir import estimate_text_width_px, fmt_num, normalize_hex_color


SVG_NS = "http://www.w3.org/2000/svg"
NSMAP = {None: SVG_NS}


@dataclass
class VectorizeOptions:
    roi_bbox: tuple[int, int, int, int] | None = None
    color_levels: int = 8
    simplify_tolerance_px: float = 1.5
    filter_speckle: int = 8
    max_paths: int = 2000
    hierarchical: str = "stacked"
    color_precision: int = 8
    layer_difference: int = 16
    corner_threshold: int = 60
    length_threshold: float = 4.0
    no_truncate: bool = False


@dataclass
class VectorizeResult:
    svg_path: Path
    backend_name: str
    path_count: int
    warnings: list[str] = field(default_factory=list)
    cost_credits: float = 0.0


def _rgb_hex(rgb) -> str:
    return f"#{int(round(rgb[0])):02X}{int(round(rgb[1])):02X}{int(round(rgb[2])):02X}"


def _parse_style_dict(style_str: str | None) -> dict[str, str]:
    out: dict[str, str] = {}
    if not style_str:
        return out
    for part in style_str.split(";"):
        if ":" in part:
            k, v = part.split(":", 1)
            out[k.strip().lower()] = v.strip()
    return out


def _crop_if_roi(image_path: Path, roi: tuple[int, int, int, int] | None, tmp_dir: Path) -> tuple[Path, int, int, int, int]:
    im = Image.open(image_path).convert("RGB")
    iw, ih = im.size
    if roi is None:
        return image_path, iw, ih, 0, 0
    rx, ry, rw, rh = roi
    x1, y1 = max(0, rx), max(0, ry)
    x2, y2 = min(iw, rx + rw), min(ih, ry + rh)
    crop = im.crop((x1, y1, x2, y2))
    crop_path = tmp_dir / "roi_crop.png"
    crop.save(crop_path)
    return crop_path, iw, ih, x1, y1


def _vectorize_skimage_contours(image_path: Path, output_svg: Path, opts: VectorizeOptions) -> VectorizeResult:
    with tempfile.TemporaryDirectory(prefix="visio_skvec_") as td:
        src_path, full_w, full_h, ox, oy = _crop_if_roi(image_path, opts.roi_bbox, Path(td))
        arr = np.asarray(Image.open(src_path).convert("RGB"), dtype=np.uint8)
        bg = np.median(
            np.concatenate([arr[:2, :].reshape(-1, 3), arr[-2:, :].reshape(-1, 3)], axis=0),
            axis=0,
        )
        dist_bg = np.linalg.norm(arr.astype(np.float32) - bg.astype(np.float32), axis=2)
        fg_mask = dist_bg > 22.0

        root = etree.Element(
            f"{{{SVG_NS}}}svg",
            {"viewBox": f"0 0 {full_w} {full_h}", "width": str(full_w), "height": str(full_h)},
            nsmap=NSMAP,
        )
        path_count = 0
        warnings: list[str] = []

        if fg_mask.any():
            # Quantize foreground colors into coarse buckets
            fg_rgb = arr[fg_mask]
            q_step = max(24, int(256 / max(2, opts.color_levels)))
            q_fg = (fg_rgb // q_step) * q_step
            uniq, counts = np.unique(q_fg, axis=0, return_counts=True)
            order = np.argsort(-counts)[: opts.color_levels]
            q_full = (arr // q_step) * q_step

            for idx in order:
                if path_count >= opts.max_paths:
                    warnings.append(f"Reached max_paths={opts.max_paths}; truncated remaining contours")
                    break
                key_rgb = uniq[idx]
                layer_mask = fg_mask & np.all(q_full == key_rgb, axis=2)
                if int(layer_mask.sum()) < max(12, opts.filter_speckle * 2):
                    continue
                fill_hex = _rgb_hex(np.median(arr[layer_mask], axis=0))
                padded = np.pad(layer_mask.astype(np.float32), 1, mode="constant", constant_values=0.0)
                contours = find_contours(padded, 0.5)
                for cnt in contours:
                    if len(cnt) < 4:
                        continue
                    simp = approximate_polygon(cnt - 1.0, tolerance=opts.simplify_tolerance_px)
                    if len(simp) < 3:
                        continue
                    if path_count >= opts.max_paths:
                        break
                    # cnt coordinates are (row=y, col=x)
                    pts = [(float(p[1]) + ox, float(p[0]) + oy) for p in simp]
                    closed = math.hypot(pts[0][0] - pts[-1][0], pts[0][1] - pts[-1][1]) < 3.0
                    if closed and len(pts) > 3:
                        pts = pts[:-1]
                    d = f"M {fmt_num(pts[0][0])} {fmt_num(pts[0][1])} " + " ".join(
                        f"L {fmt_num(x)} {fmt_num(y)}" for x, y in pts[1:]
                    )
                    if closed:
                        d += " Z"
                    el = etree.SubElement(
                        root,
                        f"{{{SVG_NS}}}path",
                        {
                            "id": f"sk_{path_count:04d}",
                            "d": d,
                            "fill": fill_hex if closed else "none",
                            "stroke": "none" if closed else fill_hex,
                            "stroke-width": "1.5" if not closed else "0",
                        },
                    )
                    _ = el
                    path_count += 1

        output_svg.parent.mkdir(parents=True, exist_ok=True)
        output_svg.write_bytes(etree.tostring(root, xml_declaration=True, encoding="UTF-8", pretty_print=True))
        return VectorizeResult(
            svg_path=output_svg.resolve(),
            backend_name="local_skimage_contours",
            path_count=path_count,
            warnings=warnings,
        )


def _vectorize_vtracer(image_path: Path, output_svg: Path, opts: VectorizeOptions) -> VectorizeResult:
    import vtracer

    with tempfile.TemporaryDirectory(prefix="visio_vt_") as td:
        td_path = Path(td)
        src_path, full_w, full_h, ox, oy = _crop_if_roi(image_path, opts.roi_bbox, td_path)
        raw_svg = td_path / "vt_raw.svg"
        cfg = vtracer.Config(
            clustering="color-cluster",
            hierarchical=str(opts.hierarchical or "stacked"),
            mode="spline",
            filter_speckle=int(opts.filter_speckle),
            color_precision=int(opts.color_precision),
            layer_difference=int(opts.layer_difference),
            corner_threshold=int(opts.corner_threshold),
            length_threshold=float(opts.length_threshold),
            max_iterations=10,
            splice_threshold=45,
            path_precision=3,
        )
        vtracer.convert_file(
            str(src_path.resolve()),
            str(raw_svg.resolve()),
            config=cfg,
        )
        raw_root = etree.fromstring(raw_svg.read_bytes())
        out_root = etree.Element(
            f"{{{SVG_NS}}}svg",
            {"viewBox": f"0 0 {full_w} {full_h}", "width": str(full_w), "height": str(full_h)},
            nsmap=NSMAP,
        )
        parent = out_root
        if ox != 0 or oy != 0:
            parent = etree.SubElement(out_root, f"{{{SVG_NS}}}g", {"transform": f"translate({ox},{oy})"})

        warnings: list[str] = []
        path_count = 0
        for node in raw_root.iter():
            local = etree.QName(node.tag).localname
            if local != "path":
                continue
            d = node.get("d", "").strip()
            if not d:
                continue
            if not opts.no_truncate and path_count >= opts.max_paths:
                warnings.append(f"Reached max_paths={opts.max_paths}; truncated vtracer paths")
                break
            attrs = {"id": f"vt_{path_count:04d}", "d": d}
            for k in ("fill", "stroke", "stroke-width", "opacity", "fill-opacity", "stroke-opacity", "transform"):
                if node.get(k) is not None:
                    attrs[k] = node.get(k)
            st = _parse_style_dict(node.get("style"))
            for k in ("fill", "stroke", "stroke-width", "opacity"):
                if k in st and k not in attrs:
                    attrs[k] = st[k]
            etree.SubElement(parent, f"{{{SVG_NS}}}path", attrs)
            path_count += 1

        output_svg.parent.mkdir(parents=True, exist_ok=True)
        output_svg.write_bytes(etree.tostring(out_root, xml_declaration=True, encoding="UTF-8", pretty_print=True))
        return VectorizeResult(
            svg_path=output_svg.resolve(),
            backend_name="local_vtracer",
            path_count=path_count,
            warnings=warnings,
        )


def _vectorize_direct_svg(input_svg: Path, output_svg: Path, opts: VectorizeOptions) -> VectorizeResult:
    _ = opts
    root = etree.fromstring(input_svg.read_bytes())
    if etree.QName(root.tag).localname != "svg":
        raise ValueError("direct_svg input root is not <svg>")
    if root.xpath("//*[local-name()='image']"):
        raise ValueError("direct_svg rejects SVGs containing raster <image> nodes")
    path_count = len(root.xpath("//*[local-name()='path' or local-name()='rect' or local-name()='circle' or local-name()='ellipse' or local-name()='polygon']"))
    output_svg.parent.mkdir(parents=True, exist_ok=True)
    if input_svg.resolve() != output_svg.resolve():
        output_svg.write_bytes(input_svg.read_bytes())
    return VectorizeResult(svg_path=output_svg.resolve(), backend_name="direct_svg", path_count=path_count)


def vectorize(
    input_path: Path,
    output_svg: Path,
    *,
    backend: str = "local_skimage_contours",
    opts: VectorizeOptions | None = None,
) -> VectorizeResult:
    opts = opts or VectorizeOptions()
    if backend == "local_skimage_contours":
        return _vectorize_skimage_contours(input_path, output_svg, opts)
    if backend == "local_vtracer":
        return _vectorize_vtracer(input_path, output_svg, opts)
    if backend == "direct_svg":
        return _vectorize_direct_svg(input_path, output_svg, opts)
    if backend == "xiaomiao_api":
        if not os.environ.get("XIAOMIAO_API_KEY"):
            raise RuntimeError(
                "xiaomiao_api backend requires XIAOMIAO_API_KEY; "
                "use local_vtracer or local_skimage_contours for zero-cost local vectorization."
            )
        raise NotImplementedError("xiaomiao_api cloud adapter is reserved for explicit user opt-in deployment.")
    raise ValueError(f"Unsupported backend: {backend!r}")


def build_trace_ir(
    image_path: Path,
    anchors: dict,
    *,
    backend: str = "local_vtracer",
    max_paths: int = 800,
    filter_speckle: int = 10,
    work_dir: Path | None = None,
) -> tuple[dict, dict]:
    """Run automated local trace pipeline: remove_text_local -> vectorize -> freeform IR + native text manifest."""
    from remove_text_local import remove_text_local

    im = Image.open(image_path).convert("RGB")
    iw, ih = im.size
    owns_tmp = work_dir is None
    if owns_tmp:
        td_ctx = tempfile.TemporaryDirectory(prefix="visio_trace_")
        wd = Path(td_ctx.name)
    else:
        td_ctx = None
        wd = Path(work_dir)
        wd.mkdir(parents=True, exist_ok=True)

    try:
        cleaned_png = wd / f"{image_path.stem}_clean.png"
        traced_svg = wd / f"{image_path.stem}_traced.svg"
        remove_text_local(image_path, anchors, cleaned_png, dilate_px=1)
        eff_speckle = min(int(filter_speckle), max(3, int(round(min(iw, ih) / 140.0))))
        vec_res = vectorize(
            cleaned_png,
            traced_svg,
            backend=backend,
            opts=VectorizeOptions(filter_speckle=eff_speckle, max_paths=max_paths),
        )
        freeform_elems = svg_to_ir_freeform_elements(
            vec_res.svg_path,
            layer="layer-curves",
            z_base=50,
            origin="traced_vector",
            max_elements=max_paths,
        )
        # Snap 1-LSB vtracer cluster-mean near-white fills (>=243 per channel) to pure #FFFFFF
        for el in freeform_elems:
            st = el.get("style") or {}
            fl = st.get("fill")
            if st.get("stroke") is None and isinstance(fl, str) and len(fl) == 7 and fl.startswith("#"):
                r, g, b = int(fl[1:3], 16), int(fl[3:5], 16), int(fl[5:7], 16)
                if r >= 243 and g >= 243 and b >= 243:
                    st["fill"] = "#FFFFFF"
    finally:
        if td_ctx is not None:
            td_ctx.cleanup()

    text_elements: list[dict[str, Any]] = []
    for idx, tb in enumerate(anchors.get("text_boxes", []), start=1):
        txt = str(tb.get("text", "")).strip()
        bbox = tb.get("bbox")
        if not txt or not bbox or len(bbox) != 4:
            continue
        bx, by, bw, bh = [float(v) for v in bbox]
        rot = float(tb.get("rotation_deg") or 0.0)
        quad = tb.get("quad")
        long_edge = max(bw, bh)
        if isinstance(quad, list) and len(quad) == 4:
            e_top = math.hypot(float(quad[1][0]) - float(quad[0][0]), float(quad[1][1]) - float(quad[0][1]))
            e_side = math.hypot(float(quad[3][0]) - float(quad[0][0]), float(quad[3][1]) - float(quad[0][1]))
            # RapidOCR sometimes orders vertical/rotated quads so edge_h is word length; use shorter edge as text height
            short_edge = min(e_top, e_side)
            long_edge = max(e_top, e_side)
            if e_side > e_top * 1.35 and len(txt) >= 3:
                cx, cy = bx + bw * 0.5, by + bh * 0.5
                bw, bh = long_edge, short_edge
                bx, by = cx - bw * 0.5, cy - bh * 0.5
                rot = -90.0 if abs(rot) < 15.0 else rot
            fs_px = max(10, min(42, int(round(short_edge * 0.96))))
        else:
            fs_px = max(10, min(42, int(round(float(tb.get("font_size_px_est") or (min(bw, bh) * 0.72))))))
        # Constrain font size horizontally so OCR text never overflows box bounds
        est_w = estimate_text_width_px(txt, "Arial", float(fs_px), safety_margin=1.04)
        if est_w > long_edge * 1.06 and long_edge > 4.0:
            fs_px = max(8, int(round(fs_px * (long_edge * 1.06) / est_w)))
        fg_raw = str(tb.get("fg_hex") or "#111111")
        try:
            fg_hex = normalize_hex_color(fg_raw)
        except ValueError:
            fg_hex = "#111111"
        text_elements.append(
            {
                "id": f"t_ocr_{idx:03d}",
                "binding": {"mode": "standalone"},
                "source_bbox": [round(bx, 2), round(by, 2), round(bw, 2), round(bh, 2)],
                "anchor": {"h_align": "center", "v_align": "middle"},
                "rotation_deg": rot,
                "line_height": 1.1,
                "z_index": 400 + idx,
                "runs": [
                    {
                        "text": txt,
                        "font_family": "Arial",
                        "font_size_px": fs_px,
                        "fill": fg_hex,
                        "bold": False,
                        "italic": False,
                        "script": "normal",
                    }
                ],
            }
        )

    ir = {
        "schema_version": "1.0",
        "mode": "trace",
        "canvas": {"width_px": int(iw), "height_px": int(ih)},
        "elements": freeform_elems,
    }
    text_manifest = {
        "schema_version": "2.0",
        "source_canvas": {"width": int(iw), "height": int(ih)},
        "text_elements": text_elements,
    }
    return ir, text_manifest


_TRANSLATE_RE = re.compile(r"translate\(\s*([-+0-9.eE]+)(?:[\s,]+([-+0-9.eE]+))?\s*\)")


def svg_to_ir_freeform_elements(
    svg_path: Path,
    *,
    layer: str = "layer-curves",
    z_base: int = 100,
    origin: str = "roi_freeform",
    max_elements: int = 1000,
) -> list[dict[str, Any]]:
    """Parse SVG <path> nodes (with optional group translate) into IR freeform_path elements."""
    root = etree.fromstring(svg_path.read_bytes())
    if root.xpath("//*[local-name()='image']"):
        raise ValueError("Cannot convert SVG containing raster <image> nodes")

    elements: list[dict[str, Any]] = []

    def walk(node: etree._Element, tx: float, ty: float) -> None:
        if len(elements) >= max_elements:
            return
        local_tx, local_ty = tx, ty
        tr = node.get("transform") or ""
        m = _TRANSLATE_RE.search(tr)
        if m:
            local_tx += float(m.group(1))
            local_ty += float(m.group(2) or 0.0)
        tag = etree.QName(node.tag).localname
        if tag == "path":
            d = node.get("d", "").strip()
            if not d:
                return
            rec = RecordingPen()
            cu_pen = Qu2CuPen(rec, max_err=1.0, all_cubic=True)
            parse_path(d, cu_pen)
            subpaths: list[dict[str, Any]] = []
            cur_pts: list[dict[str, list[float]]] = []
            for op, args in rec.value:
                if op == "moveTo":
                    if len(cur_pts) >= 2:
                        subpaths.append({"closed": False, "points": cur_pts})
                    x, y = float(args[0][0]) + local_tx, float(args[0][1]) + local_ty
                    cur_pts = [{"a": [x, y], "l": [x, y], "r": [x, y]}]
                elif op == "lineTo":
                    x, y = float(args[0][0]) + local_tx, float(args[0][1]) + local_ty
                    cur_pts.append({"a": [x, y], "l": [x, y], "r": [x, y]})
                elif op == "curveTo" and cur_pts:
                    c1x, c1y = float(args[0][0]) + local_tx, float(args[0][1]) + local_ty
                    c2x, c2y = float(args[1][0]) + local_tx, float(args[1][1]) + local_ty
                    x3, y3 = float(args[2][0]) + local_tx, float(args[2][1]) + local_ty
                    cur_pts[-1]["r"] = [c1x, c1y]
                    cur_pts.append({"a": [x3, y3], "l": [c2x, c2y], "r": [x3, y3]})
                elif op == "closePath":
                    if len(cur_pts) >= 2:
                        # Drop duplicate closing anchor if identical to start
                        if math.hypot(cur_pts[-1]["a"][0] - cur_pts[0]["a"][0], cur_pts[-1]["a"][1] - cur_pts[0]["a"][1]) < 1e-3 and len(cur_pts) > 2:
                            cur_pts[0]["l"] = cur_pts[-1]["l"]
                            cur_pts.pop()
                        subpaths.append({"closed": True, "points": cur_pts})
                    cur_pts = []
            if len(cur_pts) >= 2:
                subpaths.append({"closed": False, "points": cur_pts})
            if not subpaths:
                return

            st = _parse_style_dict(node.get("style"))
            raw_fill = node.get("fill") or st.get("fill") or "#000000"
            raw_stroke = node.get("stroke") or st.get("stroke") or "none"
            try:
                fill = normalize_hex_color(raw_fill, allow_none=True)
            except ValueError:
                fill = None
            try:
                stroke = normalize_hex_color(raw_stroke, allow_none=True)
            except ValueError:
                stroke = None
            idx = len(elements)
            elements.append(
                {
                    "id": str(node.get("id") or f"vec_{idx:04d}"),
                    "kind": "freeform_path",
                    "qa_role": "curve",
                    "origin": origin,
                    "layer": layer,
                    "z_index": z_base + idx,
                    "style": {
                        "fill": fill,
                        "stroke": stroke,
                        "stroke_width": float(node.get("stroke-width") or st.get("stroke-width") or (0 if stroke is None else 1.5)),
                        "opacity": float(node.get("opacity") or st.get("opacity") or 1.0),
                    },
                    "subpaths": subpaths,
                }
            )
            return
        for child in node:
            walk(child, local_tx, local_ty)

    walk(root, 0.0, 0.0)
    return elements


def main() -> int:
    parser = argparse.ArgumentParser(description="Vectorize raster image or ROI using local-first adapters.")
    parser.add_argument("--image", required=True, type=Path)
    parser.add_argument("--output-svg", type=Path)
    parser.add_argument(
        "--backend",
        choices=["local_skimage_contours", "local_vtracer", "direct_svg", "xiaomiao_api"],
        default="local_skimage_contours",
    )
    parser.add_argument("--roi", help="Optional x,y,w,h pixel ROI")
    parser.add_argument("--max-paths", type=int, default=2000)
    parser.add_argument("--filter-speckle", type=int, default=8)
    parser.add_argument("--output-ir-elements", type=Path)
    parser.add_argument("--build-trace-ir", type=Path, help="Output combined {ir, text_manifest} JSON for trace mode")
    parser.add_argument("--anchors", type=Path, help="extract_anchors.py JSON (required for --build-trace-ir)")
    args = parser.parse_args()

    if args.build_trace_ir:
        if not args.anchors:
            parser.error("--anchors is required with --build-trace-ir")
        anchors = json.loads(args.anchors.read_text(encoding="utf-8-sig"))
        ir, tm = build_trace_ir(
            args.image,
            anchors,
            backend=args.backend,
            max_paths=args.max_paths,
            filter_speckle=args.filter_speckle,
        )
        args.build_trace_ir.parent.mkdir(parents=True, exist_ok=True)
        args.build_trace_ir.write_text(
            json.dumps({"ir": ir, "text_manifest": tm}, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        print(
            json.dumps(
                {
                    "ok": True,
                    "backend": args.backend,
                    "trace_ir": str(args.build_trace_ir.resolve()),
                    "freeform_count": len(ir["elements"]),
                    "text_count": len(tm["text_elements"]),
                },
                ensure_ascii=False,
            )
        )
        return 0

    if not args.output_svg:
        parser.error("--output-svg is required unless --build-trace-ir is specified")
    roi = tuple(int(v) for v in args.roi.split(",")) if args.roi else None
    opts = VectorizeOptions(roi_bbox=roi, max_paths=args.max_paths, filter_speckle=args.filter_speckle)
    res = vectorize(args.image, args.output_svg, backend=args.backend, opts=opts)
    out = {
        "ok": True,
        "backend": res.backend_name,
        "svg_path": str(res.svg_path),
        "path_count": res.path_count,
        "cost_credits": res.cost_credits,
        "warnings": res.warnings,
    }
    if args.output_ir_elements:
        elems = svg_to_ir_freeform_elements(res.svg_path)
        args.output_ir_elements.parent.mkdir(parents=True, exist_ok=True)
        args.output_ir_elements.write_text(json.dumps(elems, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        out["ir_elements_count"] = len(elems)
    print(json.dumps(out, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
