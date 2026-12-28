#!/usr/bin/env python3
"""Render normalized Hybrid Diagram IR v1.0 + Text Manifest v2.0 to a clean Master SVG."""

from __future__ import annotations

import argparse
import html
import json
import math
from pathlib import Path
import sys

from lxml import etree

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from normalize_ir import fmt_num, normalize_ir


SVG_NS = "http://www.w3.org/2000/svg"
NSMAP = {None: SVG_NS}

DASH_ARRAY = {
    "solid": None,
    "dashed": "8,5",
    "dash": "8,5",
    "dotted": "2,4",
    "dot": "2,4",
    "dashdot": "8,4,2,4",
    "dash_dot": "8,4,2,4",
    "long_dash": "14,5",
    "short_dash": "4,3",
}


def _svg_el(tag: str, attrib: dict[str, str] | None = None, text: str | None = None) -> etree._Element:
    el = etree.Element(f"{{{SVG_NS}}}{tag}", attrib or {})
    if text is not None:
        el.text = text
    return el


def _ensure_marker(defs: etree._Element, cache: dict[str, str], kind: str, color: str) -> str:
    key = f"{kind}_{color.lstrip('#')}"
    if key in cache:
        return cache[key]
    mid = f"m_{key}"
    marker = _svg_el(
        "marker",
        {
            "id": mid,
            "viewBox": "0 0 10 10",
            "refX": "9",
            "refY": "5",
            "markerWidth": "7",
            "markerHeight": "7",
            "orient": "auto-start-reverse",
        },
    )
    if "circle" in kind or kind == "dot":
        marker.append(_svg_el("circle", {"cx": "5", "cy": "5", "r": "3.5", "fill": color}))
    elif "open" in kind:
        marker.append(_svg_el("path", {"d": "M 0 1 L 9 5 L 0 9 z", "fill": "#FFFFFF", "stroke": color, "stroke-width": "1.2"}))
    else:
        marker.append(_svg_el("path", {"d": "M 0 1 L 9 5 L 0 9 z", "fill": color}))
    defs.append(marker)
    cache[key] = f"url(#{mid})"
    return cache[key]


def _style_attrs(style: dict, defs: etree._Element, markers: dict[str, str]) -> dict[str, str]:
    attrs: dict[str, str] = {}
    opacity = float(style.get("opacity", 1.0))
    fill = style.get("fill")
    attrs["fill"] = str(fill) if fill else "none"
    if fill and float(style.get("fill_opacity", opacity)) < 0.999:
        attrs["fill-opacity"] = fmt_num(float(style.get("fill_opacity", opacity)))
    stroke = style.get("stroke")
    sw = float(style.get("stroke_width", 0.0 if stroke is None else 1.5))
    if stroke and sw > 0 and style.get("dash") != "none":
        attrs["stroke"] = str(stroke)
        attrs["stroke-width"] = fmt_num(sw)
        if float(style.get("stroke_opacity", opacity)) < 0.999:
            attrs["stroke-opacity"] = fmt_num(float(style.get("stroke_opacity", opacity)))
        dash = style.get("dash", "solid")
        da = DASH_ARRAY.get(str(dash).lower())
        if da:
            attrs["stroke-dasharray"] = da
        if style.get("end_arrow") and str(style["end_arrow"]).lower() != "none":
            attrs["marker-end"] = _ensure_marker(defs, markers, str(style["end_arrow"]).lower(), str(stroke))
        if style.get("begin_arrow") and str(style["begin_arrow"]).lower() != "none":
            attrs["marker-start"] = _ensure_marker(defs, markers, str(style["begin_arrow"]).lower(), str(stroke))
    else:
        attrs["stroke"] = "none"
    return attrs


def _subpaths_to_d(subpaths: list[dict]) -> str:
    cmds: list[str] = []
    for sp in subpaths:
        pts = sp.get("points") or []
        if len(pts) < 2:
            continue
        cmds.append(f"M {fmt_num(pts[0]['a'][0])} {fmt_num(pts[0]['a'][1])}")
        for i in range(1, len(pts)):
            p0, p1 = pts[i - 1], pts[i]
            r0 = p0.get("r", p0["a"])
            l1 = p1.get("l", p1["a"])
            if abs(r0[0] - p0["a"][0]) < 1e-4 and abs(r0[1] - p0["a"][1]) < 1e-4 and abs(l1[0] - p1["a"][0]) < 1e-4 and abs(l1[1] - p1["a"][1]) < 1e-4:
                cmds.append(f"L {fmt_num(p1['a'][0])} {fmt_num(p1['a'][1])}")
            else:
                cmds.append(
                    f"C {fmt_num(r0[0])} {fmt_num(r0[1])} {fmt_num(l1[0])} {fmt_num(l1[1])} {fmt_num(p1['a'][0])} {fmt_num(p1['a'][1])}"
                )
        if sp.get("closed"):
            cmds.append("Z")
    return " ".join(cmds)


def _add_text_node(parent: etree._Element, t_item: dict, bbox: list[float] | None = None) -> None:
    runs = t_item.get("runs") or []
    if not runs:
        return
    if bbox is None and t_item.get("source_bbox"):
        bbox = t_item["source_bbox"]
    if bbox:
        bx, by, bw, bh = (float(v) for v in bbox)
        cx, cy = bx + bw * 0.5, by + bh * 0.5
    else:
        anc = t_item.get("anchor") or {}
        cx, cy = float(anc.get("x", 0)), float(anc.get("y", 0))
    anc = t_item.get("anchor") or {}
    h_align = str(anc.get("h_align", "center")).lower()
    t_anchor = {"left": "start", "start": "start", "right": "end", "end": "end"}.get(h_align, "middle")
    tx = cx
    if bbox and t_anchor == "start":
        tx = float(bbox[0]) + 4
    elif bbox and t_anchor == "end":
        tx = float(bbox[0]) + float(bbox[2]) - 4
    max_fs = max(float(r.get("font_size_px", 12)) for r in runs)
    ty = cy + max_fs * 0.35

    attrs = {
        "id": str(t_item["id"]),
        "x": fmt_num(tx),
        "y": fmt_num(ty),
        "text-anchor": t_anchor,
    }
    rot = float(t_item.get("rotation_deg", 0.0))
    if abs(rot) > 1e-4:
        attrs["transform"] = f"rotate({fmt_num(rot)} {fmt_num(cx)} {fmt_num(cy)})"
    text_el = _svg_el("text", attrs)
    for r in runs:
        t_attrs = {
            "font-family": str(r.get("font_family", "Arial")),
            "font-size": fmt_num(float(r.get("font_size_px", 12))),
            "fill": str(r.get("fill", "#000000")),
        }
        if r.get("bold"):
            t_attrs["font-weight"] = "bold"
        if r.get("italic"):
            t_attrs["font-style"] = "italic"
        decors = []
        if r.get("underline"):
            decors.append("underline")
        if r.get("strikethrough"):
            decors.append("line-through")
        if decors:
            t_attrs["text-decoration"] = " ".join(decors)
        sc = str(r.get("script", "normal")).lower()
        if sc == "sup":
            t_attrs["baseline-shift"] = "super"
            t_attrs["font-size"] = fmt_num(float(r.get("font_size_px", 12)) * 0.72)
        elif sc == "sub":
            t_attrs["baseline-shift"] = "sub"
            t_attrs["font-size"] = fmt_num(float(r.get("font_size_px", 12)) * 0.72)
        tspan = _svg_el("tspan", t_attrs, str(r.get("text", "")))
        text_el.append(tspan)
    parent.append(text_el)


def build_master_svg(ir: dict, text_manifest: dict | None = None) -> etree._Element:
    norm = normalize_ir(ir, text_manifest)
    w = float(norm["canvas"]["width_px"])
    h = float(norm["canvas"]["height_px"])
    root = etree.Element(
        f"{{{SVG_NS}}}svg",
        {"viewBox": f"0 0 {fmt_num(w)} {fmt_num(h)}", "width": fmt_num(w), "height": fmt_num(h)},
        nsmap=NSMAP,
    )
    defs = _svg_el("defs")
    root.append(defs)
    marker_cache: dict[str, str] = {}

    norm_tm = norm.get("normalized_text_manifest")
    texts_by_id = {}
    standalone_texts = []
    if norm_tm:
        for item in norm_tm.get("text_elements", []):
            texts_by_id[str(item["id"])] = item
            if str((item.get("binding") or {}).get("mode", "standalone")) != "shape_interior":
                standalone_texts.append(item)

    layer_groups: dict[str, etree._Element] = {}
    for layer in norm.get("layers") or []:
        g = _svg_el("g", {"id": str(layer["id"])})
        layer_groups[str(layer["id"])] = g
        root.append(g)

    def get_group(lid: str | None) -> etree._Element:
        key = str(lid or "layer-default")
        if key not in layer_groups:
            g = _svg_el("g", {"id": key})
            layer_groups[key] = g
            root.append(g)
        return layer_groups[key]

    elem_bbox: dict[str, list[float]] = {
        str(el["id"]): list(el["bbox"]) for el in norm["elements"] if el.get("bbox")
    }

    for el in norm["elements"]:
        kind = el["kind"]
        eid = str(el["id"])
        g = get_group(el.get("layer"))
        style = el.get("style") or {}
        s_attrs = _style_attrs(style, defs, marker_cache)
        rot = float(el.get("rotation_deg", 0.0))

        if kind in ("shape", "container"):
            bx, by, bw, bh = (float(v) for v in el["bbox"])
            cx, cy = bx + bw * 0.5, by + bh * 0.5
            stype = el.get("shape_type", "rect")
            node = None
            if stype in ("rect", "round_rect"):
                attrs = {"id": eid, "x": fmt_num(bx), "y": fmt_num(by), "width": fmt_num(bw), "height": fmt_num(bh), **s_attrs}
                if stype == "round_rect":
                    r = min(float(el.get("corner_radius", 8.0)), min(bw, bh) * 0.45)
                    attrs["rx"] = fmt_num(r)
                    attrs["ry"] = fmt_num(r)
                node = _svg_el("rect", attrs)
            elif stype == "ellipse":
                node = _svg_el("ellipse", {"id": eid, "cx": fmt_num(cx), "cy": fmt_num(cy), "rx": fmt_num(bw * 0.5), "ry": fmt_num(bh * 0.5), **s_attrs})
            elif stype == "chevron":
                t = min(float(el.get("tip_depth_px", 18.0)), bw * 0.45)
                pts = f"{bx},{by} {bx+bw-t},{by} {bx+bw},{cy} {bx+bw-t},{by+bh} {bx},{by+bh} {bx+t},{cy}"
                node = _svg_el("polygon", {"id": eid, "points": pts, **s_attrs})
            elif stype == "block_arrow":
                hw = float(el.get("head_ratio", 0.35)) * bw
                sr = float(el.get("shaft_ratio", 0.5)) * bh
                y1, y2 = cy - sr * 0.5, cy + sr * 0.5
                pts = f"{bx},{y1} {bx+bw-hw},{y1} {bx+bw-hw},{by} {bx+bw},{cy} {bx+bw-hw},{by+bh} {bx+bw-hw},{y2} {bx},{y2}"
                node = _svg_el("polygon", {"id": eid, "points": pts, **s_attrs})
            elif stype == "brace_curly":
                ori = str(el.get("orientation", "top"))
                k, r = 0.552285, 0.25
                def mp(u: float, v: float) -> str:
                    if ori == "bottom":
                        return f"{fmt_num(bx + u*bw)} {fmt_num(by + v*bh)}"
                    if ori == "left":
                        return f"{fmt_num(bx + v*bw)} {fmt_num(by + u*bh)}"
                    if ori == "right":
                        return f"{fmt_num(bx + (1-v)*bw)} {fmt_num(by + u*bh)}"
                    return f"{fmt_num(bx + u*bw)} {fmt_num(by + (1-v)*bh)}"
                d = (
                    f"M {mp(0,0)} C {mp(0,0.5*k)} {mp(0.5*r*(1-k),0.5)} {mp(0.5*r,0.5)} "
                    f"C {mp(0.5-0.5*r*(1-k),0.5)} {mp(0.5,0.5+0.5*k)} {mp(0.5,1)} "
                    f"C {mp(0.5,0.5+0.5*k)} {mp(0.5+0.5*r*(1-k),0.5)} {mp(1-0.5*r,0.5)} "
                    f"C {mp(1-0.5*r*(1-k),0.5)} {mp(1,0.5*k)} {mp(1,0)}"
                )
                s_attrs["fill"] = "none"
                node = _svg_el("path", {"id": eid, "d": d, **s_attrs})
            if node is not None:
                if abs(rot) > 1e-4:
                    node.set("transform", f"rotate({fmt_num(rot)} {fmt_num(cx)} {fmt_num(cy)})")
                g.append(node)
            t_ref = el.get("text_ref")
            if t_ref and str(t_ref) in texts_by_id:
                _add_text_node(g, texts_by_id[str(t_ref)], bbox=el["bbox"])

        elif kind == "table_grid":
            tg = _svg_el("g", {"id": eid})
            for cell in el.get("cells", []):
                cbx, cby, cbw, cbh = (float(v) for v in cell["bbox"])
                cs = _style_attrs(cell.get("style") or style, defs, marker_cache)
                tg.append(_svg_el("rect", {"id": str(cell["id"]), "x": fmt_num(cbx), "y": fmt_num(cby), "width": fmt_num(cbw), "height": fmt_num(cbh), **cs}))
                if cell.get("text_ref") and str(cell["text_ref"]) in texts_by_id:
                    _add_text_node(tg, texts_by_id[str(cell["text_ref"])], bbox=cell["bbox"])
            g.append(tg)

        elif kind == "freeform_path":
            d = _subpaths_to_d(el["subpaths"])
            attrs = {"id": eid, "d": d, "fill-rule": "evenodd", **s_attrs}
            if abs(rot) > 1e-4 and el.get("bbox"):
                bx, by, bw, bh = el["bbox"]
                attrs["transform"] = f"rotate({fmt_num(rot)} {fmt_num(bx+bw/2)} {fmt_num(by+bh/2)})"
            g.append(_svg_el("path", attrs))

        elif kind == "connector":
            pts = el.get("waypoints") or []
            if len(pts) >= 2:
                s_attrs["fill"] = "none"
                if str(el.get("routing", "orthogonal")).lower() == "curved" and len(pts) == 2:
                    x0, y0 = float(pts[0][0]), float(pts[0][1])
                    x1, y1 = float(pts[1][0]), float(pts[1][1])
                    mx = (x0 + x1) * 0.5
                    d = f"M {fmt_num(x0)} {fmt_num(y0)} C {fmt_num(mx)} {fmt_num(y0)} {fmt_num(mx)} {fmt_num(y1)} {fmt_num(x1)} {fmt_num(y1)}"
                else:
                    d = "M " + " L ".join(f"{fmt_num(p[0])} {fmt_num(p[1])}" for p in pts)
                g.append(_svg_el("path", {"id": eid, "d": d, **s_attrs}))

    ann_g = get_group("layer-annotations")
    for t_item in standalone_texts:
        bs = t_item.get("box_style") or {}
        if bs.get("fill") and t_item.get("source_bbox"):
            bx, by, bw, bh = (float(v) for v in t_item["source_bbox"])
            ann_g.append(_svg_el("rect", {"x": fmt_num(bx), "y": fmt_num(by), "width": fmt_num(bw), "height": fmt_num(bh), "fill": str(bs["fill"]), "stroke": "none"}))
        _add_text_node(ann_g, t_item)

    _ = html
    _ = elem_bbox
    _ = math
    return root


def main() -> int:
    parser = argparse.ArgumentParser(description="Render Hybrid Diagram IR v1.0 to standalone Master SVG.")
    parser.add_argument("--ir", required=True, type=Path)
    parser.add_argument("--text-manifest", type=Path)
    parser.add_argument("--output-svg", required=True, type=Path)
    args = parser.parse_args()

    ir = json.loads(args.ir.read_text(encoding="utf-8-sig"))
    tm = json.loads(args.text_manifest.read_text(encoding="utf-8-sig")) if args.text_manifest else None
    root = build_master_svg(ir, tm)
    args.output_svg.parent.mkdir(parents=True, exist_ok=True)
    args.output_svg.write_bytes(etree.tostring(root, xml_declaration=True, encoding="UTF-8", pretty_print=True))
    print(json.dumps({"ok": True, "output_svg": str(args.output_svg.resolve())}))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
