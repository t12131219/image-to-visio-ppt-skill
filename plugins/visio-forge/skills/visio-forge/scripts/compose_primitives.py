#!/usr/bin/env python3
"""Developer-tool style boolean geometry, reusable scientific component builders,
and chroma-key RGBA sprite vectorization for visio-forge v2.

Produces canonical Diagram IR v1.0 elements and nested `kind: "group"` containers
so users can select, drag, copy, ungroup, and reuse individual scientific modules
(beakers, syringes, hydrogel cubes, phospholipid bilayers, nanoparticles, polymer
networks, scales, colonic crypts, organic sprites) in both Visio and PowerPoint.
"""

from __future__ import annotations

import math
import sys
import tempfile
from pathlib import Path
from typing import Any

import cv2
import numpy as np
from PIL import Image
from shapely.affinity import rotate as shp_rotate
from shapely.geometry import LineString, MultiPolygon, Polygon, box as shp_box
from shapely.ops import polygonize, unary_union

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from vectorize import VectorizeOptions, svg_to_ir_freeform_elements, vectorize  # noqa: E402


# ---------------------------------------------------------------------------
# Low-level IR helpers
# ---------------------------------------------------------------------------

def _poly_subpath(pts: list[tuple[float, float]], closed: bool = True) -> list[dict[str, Any]]:
    return [
        {
            "closed": closed,
            "points": [
                {"a": [round(float(x), 3), round(float(y), 3)], "l": [round(float(x), 3), round(float(y), 3)], "r": [round(float(x), 3), round(float(y), 3)]}
                for x, y in pts
            ],
        }
    ]


def _bezier_open_subpath(points: list[dict[str, list[float]]], closed: bool = False) -> list[dict[str, Any]]:
    return [{"closed": closed, "points": points}]


def _element_bbox(el: dict[str, Any]) -> tuple[float, float, float, float] | None:
    kind = str(el.get("kind", ""))
    if kind == "group":
        b = el.get("bbox")
        if b and len(b) == 4 and float(b[2]) > 0 and float(b[3]) > 0:
            x, y, w, h = (float(v) for v in b)
            return (x, y, x + w, y + h)
        return _children_union_bbox(el.get("children") or [])
    if kind in ("shape", "table_grid", "aux_vector") and el.get("bbox") and len(el["bbox"]) == 4:
        x, y, w, h = (float(v) for v in el["bbox"])
        return (x, y, x + w, y + h)
    if kind == "connector":
        pts = el.get("waypoints") or []
        if pts:
            xs = [float(p[0]) for p in pts]
            ys = [float(p[1]) for p in pts]
            return (min(xs), min(ys), max(xs), max(ys))
        b = el.get("bbox")
        if b and len(b) == 4:
            x, y, w, h = (float(v) for v in b)
            return (x, y, x + w, y + h)
    if kind == "freeform_path":
        xs: list[float] = []
        ys: list[float] = []
        for sp in el.get("subpaths") or []:
            for p in sp.get("points") or []:
                if "a" in p:
                    xs.append(float(p["a"][0]))
                    ys.append(float(p["a"][1]))
        if xs and ys:
            return (min(xs), min(ys), max(xs), max(ys))
    return None


def _children_union_bbox(children: list[dict[str, Any]]) -> tuple[float, float, float, float] | None:
    boxes = [b for ch in children if (b := _element_bbox(ch)) is not None]
    if not boxes:
        return None
    return (min(b[0] for b in boxes), min(b[1] for b in boxes), max(b[2] for b in boxes), max(b[3] for b in boxes))


def make_group(
    group_id: str,
    name: str,
    children: list[dict[str, Any]],
    *,
    bbox: list[float] | None = None,
    z_index: int = 100,
    qa_role: str = "component",
    origin: str = "semantic_native",
    layer: str = "layer-shapes",
) -> dict[str, Any]:
    """Wrap child IR elements into a canonical reusable `kind: 'group'` container."""
    if bbox is None:
        ub = _children_union_bbox(children)
        if ub is None:
            bbox = [0.0, 0.0, 1.0, 1.0]
        else:
            bbox = [round(ub[0], 2), round(ub[1], 2), round(max(1.0, ub[2] - ub[0]), 2), round(max(1.0, ub[3] - ub[1]), 2)]
    return {
        "id": group_id,
        "name": name,
        "kind": "group",
        "qa_role": qa_role,
        "origin": origin,
        "layer": layer,
        "z_index": int(z_index),
        "bbox": [round(float(v), 2) for v in bbox],
        "children": children,
    }


def _mk_shape(
    sid: str,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    shape_type: str = "rect",
    fill: str | None = None,
    fill_opacity: float = 1.0,
    fill_gradient: dict[str, Any] | None = None,
    stroke: str | None = None,
    stroke_width: float = 0.0,
    dash: str = "solid",
    rotation_deg: float = 0.0,
    corner_radius_px: float = 0.0,
    z_index: int = 1,
    qa_role: str = "node",
    origin: str = "semantic_native",
) -> dict[str, Any]:
    st: dict[str, Any] = {
        "fill": None if fill_gradient else fill,
        "fill_opacity": round(float(fill_opacity), 4),
        "stroke": stroke,
        "stroke_width": round(float(stroke_width), 3),
        "dash": dash,
    }
    if fill_gradient:
        st["fill_gradient"] = fill_gradient
    el: dict[str, Any] = {
        "id": sid,
        "kind": "shape",
        "shape_type": shape_type,
        "qa_role": qa_role,
        "origin": origin,
        "layer": "layer-shapes",
        "z_index": int(z_index),
        "bbox": [round(float(x), 2), round(float(y), 2), round(max(0.5, float(w)), 2), round(max(0.5, float(h)), 2)],
        "rotation_deg": round(float(rotation_deg), 3),
        "style": st,
    }
    if corner_radius_px > 0:
        el["corner_radius_px"] = round(float(corner_radius_px), 2)
    return el


def _mk_path(
    pid: str,
    subpaths: list[dict[str, Any]],
    *,
    fill: str | None = None,
    fill_opacity: float = 1.0,
    fill_gradient: dict[str, Any] | None = None,
    stroke: str | None = None,
    stroke_width: float = 0.0,
    dash: str = "solid",
    z_index: int = 1,
    qa_role: str = "node",
    origin: str = "semantic_native",
) -> dict[str, Any]:
    st: dict[str, Any] = {
        "fill": None if fill_gradient else fill,
        "fill_opacity": round(float(fill_opacity), 4),
        "stroke": stroke,
        "stroke_width": round(float(stroke_width), 3),
        "dash": dash,
    }
    if fill_gradient:
        st["fill_gradient"] = fill_gradient
    return {
        "id": pid,
        "kind": "freeform_path",
        "qa_role": qa_role,
        "origin": origin,
        "layer": "layer-shapes",
        "z_index": int(z_index),
        "style": st,
        "subpaths": subpaths,
    }


def _mk_conn(
    cid: str,
    pts: list[tuple[float, float]],
    *,
    stroke: str = "#111111",
    stroke_width: float = 1.5,
    dash: str = "solid",
    begin_arrow: str = "none",
    end_arrow: str = "none",
    z_index: int = 1,
) -> dict[str, Any]:
    return {
        "id": cid,
        "kind": "connector",
        "qa_role": "connector",
        "origin": "semantic_native",
        "layer": "layer-shapes",
        "z_index": int(z_index),
        "routing": "straight",
        "waypoints": [[round(float(p[0]), 2), round(float(p[1]), 2)] for p in pts],
        "style": {
            "fill": None,
            "stroke": stroke,
            "stroke_width": round(float(stroke_width), 3),
            "dash": dash,
            "begin_arrow": begin_arrow,
            "end_arrow": end_arrow,
        },
    }


# ---------------------------------------------------------------------------
# Developer-Tool Boolean Shape Operations (Shapely)
# ---------------------------------------------------------------------------

def primitive_to_geom(spec: dict[str, Any], curve_segments: int = 32) -> Polygon:
    """Convert a primitive shape descriptor dict into a Shapely Polygon."""
    stype = str(spec.get("type", "rect")).lower()
    rot = float(spec.get("rotation_deg", 0.0) or 0.0)
    if stype == "rect":
        x, y, w, h = (float(v) for v in spec["bbox"])
        g: Polygon = shp_box(x, y, x + w, y + h)
    elif stype in ("round_rect", "capsule"):
        x, y, w, h = (float(v) for v in spec["bbox"])
        r = float(spec.get("radius", min(w, h) * (0.5 if stype == "capsule" else 0.18)))
        r = max(0.0, min(r, min(w, h) * 0.5 - 1e-4))
        inner = shp_box(x + r, y + r, x + w - r, y + h - r)
        g = inner.buffer(r, quad_segs=max(8, curve_segments // 4))
    elif stype == "ellipse":
        if "bbox" in spec:
            x, y, w, h = (float(v) for v in spec["bbox"])
            cx, cy, rx, ry = x + w * 0.5, y + h * 0.5, w * 0.5, h * 0.5
        else:
            cx, cy = float(spec["cx"]), float(spec["cy"])
            rx, ry = float(spec.get("rx", spec.get("r", 10.0))), float(spec.get("ry", spec.get("r", 10.0)))
        pts = [
            (cx + rx * math.cos(2.0 * math.pi * i / curve_segments), cy + ry * math.sin(2.0 * math.pi * i / curve_segments))
            for i in range(curve_segments)
        ]
        g = Polygon(pts)
    elif stype == "ring":
        cx, cy = float(spec["cx"]), float(spec["cy"])
        r_out, r_in = float(spec["r_outer"]), float(spec["r_inner"])
        outer = [(cx + r_out * math.cos(2.0 * math.pi * i / curve_segments), cy + r_out * math.sin(2.0 * math.pi * i / curve_segments)) for i in range(curve_segments)]
        inner = [(cx + r_in * math.cos(2.0 * math.pi * i / curve_segments), cy + r_in * math.sin(2.0 * math.pi * i / curve_segments)) for i in range(curve_segments)]
        g = Polygon(outer, [inner])
    elif stype == "polygon":
        g = Polygon([(float(p[0]), float(p[1])) for p in spec["points"]])
    else:
        raise ValueError(f"Unsupported primitive type: {stype!r}")

    if abs(rot) > 1e-4:
        c = g.centroid
        g = shp_rotate(g, rot, origin=(c.x, c.y))
    return g.buffer(0) if not g.is_valid else g


def _geom_to_subpaths(poly: Polygon, simplify_tol: float = 0.0) -> list[dict[str, Any]]:
    p = poly.simplify(simplify_tol, preserve_topology=True) if simplify_tol > 0 else poly
    if p.is_empty or p.area < 1e-3:
        return []
    if isinstance(p, MultiPolygon):
        out: list[dict[str, Any]] = []
        for sub in p.geoms:
            out.extend(_geom_to_subpaths(sub, 0.0))
        return out
    subpaths: list[dict[str, Any]] = []
    ext_coords = list(p.exterior.coords)[:-1]
    if len(ext_coords) >= 3:
        subpaths.append(_poly_subpath([(c[0], c[1]) for c in ext_coords], closed=True)[0])
    for hole in p.interiors:
        h_coords = list(hole.coords)[:-1]
        if len(h_coords) >= 3:
            subpaths.append(_poly_subpath([(c[0], c[1]) for c in h_coords], closed=True)[0])
    return subpaths


def _extract_polygons(geom) -> list[Polygon]:
    if geom.is_empty:
        return []
    if isinstance(geom, Polygon):
        return [geom] if geom.area > 1e-3 else []
    if isinstance(geom, MultiPolygon):
        return [p for p in geom.geoms if p.area > 1e-3]
    if hasattr(geom, "geoms"):
        out: list[Polygon] = []
        for g in geom.geoms:
            out.extend(_extract_polygons(g))
        return out
    return []


def boolean_op(
    op: str,
    geoms: list[Polygon],
    *,
    id_prefix: str,
    style: dict[str, Any],
    z_index: int = 100,
    origin: str = "semantic_native",
    simplify_tol: float = 0.25,
) -> list[dict[str, Any]]:
    """Run PowerPoint/Visio-style boolean operation and emit canonical freeform_path IR elements.

    Supported ops: "union", "subtract", "intersect", "combine" (XOR), "fragment".
    """
    if not geoms:
        return []
    op_l = op.strip().lower()
    clean = [g.buffer(0) if not g.is_valid else g for g in geoms]

    if op_l == "union":
        res = unary_union(clean)
        polys = _extract_polygons(res)
    elif op_l == "subtract":
        res = clean[0]
        for other in clean[1:]:
            res = res.difference(other)
        polys = _extract_polygons(res)
    elif op_l == "intersect":
        res = clean[0]
        for other in clean[1:]:
            res = res.intersection(other)
        polys = _extract_polygons(res)
    elif op_l == "combine":
        res = clean[0]
        for other in clean[1:]:
            res = res.symmetric_difference(other)
        polys = _extract_polygons(res)
    elif op_l == "fragment":
        lines = []
        for g in clean:
            lines.append(LineString(g.exterior.coords))
            for ring in g.interiors:
                lines.append(LineString(ring.coords))
        merged = unary_union(lines)
        polys = [p for p in polygonize(merged) if p.area > 1e-2]
    else:
        raise ValueError(f"Unsupported boolean op: {op!r}")

    out: list[dict[str, Any]] = []
    for idx, poly in enumerate(polys):
        sps = _geom_to_subpaths(poly, simplify_tol=simplify_tol)
        if not sps:
            continue
        out.append({
            "id": f"{id_prefix}_{idx:02d}",
            "kind": "freeform_path",
            "qa_role": "node",
            "origin": origin,
            "layer": "layer-shapes",
            "z_index": int(z_index) + idx,
            "style": dict(style),
            "subpaths": sps,
        })
    return out


# ---------------------------------------------------------------------------
# Reusable Parametric Scientific Component Builders
# ---------------------------------------------------------------------------

def build_block_arrow_element(
    el_id: str,
    bbox: list[float],
    direction: str = "right",
    *,
    fill_gradient: dict[str, Any] | None = None,
    fill: str | None = "#3A67AB",
    stroke: str = "#1A2C56",
    stroke_width: float = 1.6,
    head_frac: float = 0.40,
    shaft_frac: float = 0.50,
    z_index: int = 200,
) -> dict[str, Any]:
    x0, y0, w, h = (float(v) for v in bbox)
    x1, y1 = x0 + w, y0 + h
    if direction == "right":
        hx = x1 - w * head_frac
        sy0 = y0 + h * (0.5 - shaft_frac * 0.5)
        sy1 = y0 + h * (0.5 + shaft_frac * 0.5)
        pts = [(x0, sy0), (hx, sy0), (hx, y0), (x1, (y0 + y1) * 0.5), (hx, y1), (hx, sy1), (x0, sy1)]
    elif direction == "down":
        hy = y1 - h * head_frac
        sx0 = x0 + w * (0.5 - shaft_frac * 0.5)
        sx1 = x0 + w * (0.5 + shaft_frac * 0.5)
        pts = [(sx0, y0), (sx1, y0), (sx1, hy), (x1, hy), ((x0 + x1) * 0.5, y1), (x0, hy), (sx0, hy)]
    elif direction == "left":
        hx = x0 + w * head_frac
        sy0 = y0 + h * (0.5 - shaft_frac * 0.5)
        sy1 = y0 + h * (0.5 + shaft_frac * 0.5)
        pts = [(x1, sy0), (hx, sy0), (hx, y0), (x0, (y0 + y1) * 0.5), (hx, y1), (hx, sy1), (x1, sy1)]
    else:
        raise ValueError(f"Unsupported direction: {direction!r}")
    return _mk_path(
        el_id,
        _poly_subpath(pts, closed=True),
        fill=fill,
        fill_gradient=fill_gradient,
        stroke=stroke,
        stroke_width=stroke_width,
        z_index=z_index,
    )


def build_anp_cluster_group(
    group_id: str,
    bbox: list[float],
    *,
    z_index: int = 100,
    particles: list[tuple[float, float, float]] | None = None,
) -> dict[str, Any]:
    """Parametric glossy green ginseng-derived nanoparticles (ANPs) with golden core dots."""
    x, y, w, h = (float(v) for v in bbox)
    # Normalized (cx, cy, r_frac) inside bbox
    specs = particles or [
        (0.28, 0.42, 0.21),
        (0.65, 0.16, 0.14),
        (0.74, 0.48, 0.10),
        (0.19, 0.81, 0.14),
        (0.49, 0.78, 0.11),
        (0.83, 0.81, 0.15),
    ]
    ch: list[dict[str, Any]] = []
    min_dim = min(w, h)
    for i, (cx_f, cy_f, rf) in enumerate(specs):
        r = min_dim * rf
        cx, cy = x + w * cx_f, y + h * cy_f
        # Use centered radial gradient (cx=0.5, cy=0.5) so Visio & PPTX match with zero snapping warnings,
        # layered with an offset soft specular highlight ellipse for glossy 3D depth.
        ch.append(_mk_shape(
            f"{group_id}_p{i}",
            cx - r, cy - r, r * 2, r * 2,
            shape_type="ellipse",
            fill_gradient={
                "kind": "radial",
                "cx": 0.5, "cy": 0.5,
                "stops": [
                    {"offset": 0.0, "color": "#8DF4B7", "opacity": 1.0},
                    {"offset": 0.58, "color": "#2BC38A", "opacity": 1.0},
                    {"offset": 1.0, "color": "#117B63", "opacity": 1.0},
                ],
            },
            stroke="#0F6C57",
            stroke_width=max(0.8, r * 0.055),
            z_index=z_index + i * 5,
        ))
        # Soft glossy highlight
        hr = r * 0.38
        ch.append(_mk_shape(
            f"{group_id}_h{i}",
            cx - r * 0.52, cy - r * 0.55, hr * 1.35, hr * 0.82,
            shape_type="ellipse",
            fill="#DCFFF0",
            fill_opacity=0.68,
            z_index=z_index + i * 5 + 1,
        ))
        # Golden inner inclusions
        for j, (dx, dy) in enumerate([(-0.28, -0.15), (0.32, -0.22), (0.05, 0.32), (-0.30, 0.25), (0.35, 0.22)]):
            if r < 14 and j >= 3:
                continue
            dr = max(1.8, r * 0.13)
            ch.append(_mk_shape(
                f"{group_id}_g{i}_{j}",
                cx + dx * r - dr, cy + dy * r - dr, dr * 2, dr * 2,
                shape_type="ellipse",
                fill="#FFD24C",
                stroke="#C98A12",
                stroke_width=0.45,
                z_index=z_index + i * 5 + 2,
            ))
    return make_group(group_id, "ANPs Cluster", ch, bbox=bbox, z_index=z_index)


def build_polymer_network_group(
    group_id: str,
    bbox: list[float],
    *,
    z_index: int = 100,
    strand_color: str = "#6B9CC4",
    strand_stroke: str = "#2C5982",
) -> dict[str, Any]:
    """Parametric HA-Cys polymer chains with disulfide crosslink connectors."""
    x, y, w, h = (float(v) for v in bbox)
    sw = max(2.2, min(w, h) * 0.038)
    ch: list[dict[str, Any]] = []

    def _wave_strand(sid: str, pts_norm: list[tuple[float, float]], idx: int):
        pts = []
        for k, (px_f, py_f) in enumerate(pts_norm):
            ax, ay = x + px_f * w, y + py_f * h
            if k == 0:
                nx, ny = x + pts_norm[k + 1][0] * w, y + pts_norm[k + 1][1] * h
                dx, dy = (nx - ax) * 0.32, (ny - ay) * 0.32
                pts.append({"a": [round(ax, 2), round(ay, 2)], "l": [round(ax, 2), round(ay, 2)], "r": [round(ax + dx, 2), round(ay + dy, 2)]})
            elif k == len(pts_norm) - 1:
                px0, py0 = x + pts_norm[k - 1][0] * w, y + pts_norm[k - 1][1] * h
                dx, dy = (ax - px0) * 0.32, (ay - py0) * 0.32
                pts.append({"a": [round(ax, 2), round(ay, 2)], "l": [round(ax - dx, 2), round(ay - dy, 2)], "r": [round(ax, 2), round(ay, 2)]})
            else:
                px0, py0 = x + pts_norm[k - 1][0] * w, y + pts_norm[k - 1][1] * h
                nx, ny = x + pts_norm[k + 1][0] * w, y + pts_norm[k + 1][1] * h
                dx, dy = (nx - px0) * 0.22, (ny - py0) * 0.22
                pts.append({"a": [round(ax, 2), round(ay, 2)], "l": [round(ax - dx, 2), round(ay - dy, 2)], "r": [round(ax + dx, 2), round(ay + dy, 2)]})
        # Outer dark edge + inner light polymer ribbon
        ch.append(_mk_path(f"{sid}_o", _bezier_open_subpath(pts, False), fill=None, stroke=strand_stroke, stroke_width=sw + 1.8, z_index=z_index + idx * 2))
        ch.append(_mk_path(f"{sid}_i", _bezier_open_subpath(pts, False), fill=None, stroke=strand_color, stroke_width=sw, z_index=z_index + idx * 2 + 1))

    # 2 horizontal undulating strands + 2 vertical undulating strands matching HA-Cys lattice
    _wave_strand(f"{group_id}_h1", [(0.01, 0.35), (0.28, 0.24), (0.64, 0.33), (0.99, 0.27)], 0)
    _wave_strand(f"{group_id}_h2", [(0.02, 0.77), (0.33, 0.63), (0.68, 0.71), (0.98, 0.65)], 1)
    _wave_strand(f"{group_id}_v1", [(0.23, 0.02), (0.28, 0.35), (0.22, 0.67), (0.27, 0.98)], 2)
    _wave_strand(f"{group_id}_v2", [(0.79, 0.02), (0.72, 0.36), (0.78, 0.67), (0.71, 0.98)], 3)

    # Slightly tilted disulfide stub arms flanking the 3 S–S positions
    for i, (x0, y0, x1, y1) in enumerate([
        (0.28, 0.22, 0.36, 0.14), (0.64, 0.16, 0.74, 0.21),
        (0.29, 0.52, 0.38, 0.48), (0.63, 0.47, 0.73, 0.44),
        (0.26, 0.80, 0.35, 0.83), (0.61, 0.89, 0.73, 0.83),
    ]):
        ch.append(_mk_conn(f"{group_id}_arm{i}", [(x + x0 * w, y + y0 * h), (x + x1 * w, y + y1 * h)], stroke="#263B52", stroke_width=max(1.2, sw * 0.42), z_index=z_index + 12 + i))
    return make_group(group_id, "HA-Cys Polymer Network", ch, bbox=bbox, z_index=z_index)


def curve_frame_at(
    curve_fn,
    t: float,
    *,
    dt: float = 1e-3,
) -> tuple[float, float, float, float]:
    """Return `(x, y, tangent_deg, normal_deg)` along a parametric curve `curve_fn(t) -> (x, y)`."""
    t_c = max(0.0, min(1.0, float(t)))
    x, y = curve_fn(t_c)
    t_lo = max(0.0, t_c - dt)
    t_hi = min(1.0, t_c + dt)
    if t_hi <= t_lo:
        return (float(x), float(y), 0.0, 90.0)
    x0, y0 = curve_fn(t_lo)
    x1, y1 = curve_fn(t_hi)
    dx, dy = float(x1 - x0), float(y1 - y0)
    t_deg = math.degrees(math.atan2(dy, dx))
    n_deg = math.degrees(math.atan2(dx, -dy))  # perpendicular normal (rotate +90 deg in screen Y-down)
    return (float(x), float(y), float(t_deg), float(n_deg))


def build_dialysis_beaker_group(
    group_id: str,
    bbox: list[float],
    *,
    variant: str = "free",
    z_index: int = 100,
) -> dict[str, Any]:
    """Reusable parametric dialysis beaker with open-top U-shaped glass wall flush
    with the elliptical rim equator (zero double top-edge), boolean glass glint,
    curved cinched dialysis bag ties, and slender proportional diffusion arrows.
    """
    x, y, w, h = (float(v) for v in bbox)
    ch: list[dict[str, Any]] = []
    rim_y = y + h * 0.02
    rim_h = h * 0.072
    rim_cy = rim_y + rim_h * 0.50
    liq_top = y + h * 0.21
    bot_y = y + h * 0.965
    bx0, bx1 = x + w * 0.06, x + w * 0.94
    bw = bx1 - bx0
    rad = bw * 0.14
    flare = bw * 0.035

    def _u_wall_pts(inset: float = 0.0, top_y: float | None = None, top_flare: float = 0.0) -> list[tuple[float, float]]:
        lx0 = bx0 + inset
        lx1 = bx1 - inset
        ty = rim_cy if top_y is None else top_y
        rr = max(2.0, rad - inset * 0.7)
        pts: list[tuple[float, float]] = [(lx0 - top_flare, ty)]
        if top_flare > 0.2:
            pts.append((lx0 - top_flare * 0.2, ty + rim_h * 0.42))
            pts.append((lx0, ty + rim_h * 0.85))
        pts.append((lx0, bot_y - inset - rr))
        # Bottom-left quarter arc
        for k in range(1, 7):
            ang = math.pi - (math.pi * 0.5) * (k / 6.0)
            pts.append((lx0 + rr + math.cos(ang) * rr, bot_y - inset - rr + math.sin(ang) * rr))
        # Bottom-right quarter arc
        for k in range(0, 7):
            ang = (math.pi * 0.5) - (math.pi * 0.5) * (k / 6.0)
            pts.append((lx1 - rr + math.cos(ang) * rr, bot_y - inset - rr + math.sin(ang) * rr))
        if top_flare > 0.2:
            pts.append((lx1, ty + rim_h * 0.85))
            pts.append((lx1 + top_flare * 0.2, ty + rim_h * 0.42))
        pts.append((lx1 + top_flare, ty))
        return pts

    # 1) Glass wall interior translucent fill (NO stroke on top edge!)
    u_outer = _u_wall_pts(inset=0.0, top_y=rim_cy, top_flare=flare)
    ch.append(_mk_path(
        f"{group_id}_glass_fill",
        _poly_subpath(u_outer, closed=True),
        fill_gradient={"kind": "linear", "angle_deg": 0.0, "stops": [
            {"offset": 0.0, "color": "#E5F3FC", "opacity": 0.90},
            {"offset": 0.5, "color": "#F3FAFE", "opacity": 0.80},
            {"offset": 1.0, "color": "#CFE6F6", "opacity": 0.90},
        ]},
        stroke=None,
        stroke_width=0.0,
        z_index=z_index,
    ))

    # 2) Liquid interior fill (U-shaped with NO top stroke) + crisp meniscus ellipse
    u_liq = _u_wall_pts(inset=bw * 0.025, top_y=liq_top, top_flare=0.0)
    liq_h = bot_y - liq_top - bw * 0.025
    ch.append(_mk_path(
        f"{group_id}_liquid",
        _poly_subpath(u_liq, closed=True),
        fill_gradient={"kind": "linear", "angle_deg": 90.0, "stops": [
            {"offset": 0.0, "color": "#CBE8F8", "opacity": 0.78},
            {"offset": 1.0, "color": "#9ACAE8", "opacity": 0.84},
        ]},
        stroke=None,
        stroke_width=0.0,
        z_index=z_index + 2,
    ))
    ch.append(_mk_shape(
        f"{group_id}_meniscus",
        bx0 + bw * 0.025, liq_top - rim_h * 0.34, bw * 0.95, rim_h * 0.68,
        shape_type="ellipse",
        fill="#E3F4FC",
        stroke="#7BAAC9",
        stroke_width=0.9,
        z_index=z_index + 3,
    ))

    # 3) Dialysis bag with soft curved cinched hourglass ties
    bag_cx = x + w * 0.50
    bag_w = bw * 0.34
    bag_top = y + h * 0.27
    bag_bot = y + h * 0.80
    neck_w = bag_w * 0.14
    flare_w = bag_w * 0.34
    tie_top_y = y + h * 0.155
    tie_bot_y = y + h * 0.885

    def _curved_tie(tid: str, y_neck: float, y_end: float) -> dict[str, Any]:
        mid_y = y_neck + (y_end - y_neck) * 0.58
        pts = [
            {"a": [round(bag_cx - neck_w, 2), round(y_neck, 2)], "l": [round(bag_cx - neck_w, 2), round(y_neck, 2)], "r": [round(bag_cx - neck_w * 1.15, 2), round(mid_y, 2)]},
            {"a": [round(bag_cx - flare_w, 2), round(y_end, 2)], "l": [round(bag_cx - flare_w * 0.72, 2), round(y_end + (y_neck - y_end) * 0.18, 2)], "r": [round(bag_cx - flare_w * 0.3, 2), round(y_end - (y_end - y_neck) * 0.08, 2)]},
            {"a": [round(bag_cx, 2), round(y_end - (y_end - y_neck) * 0.06, 2)], "l": [round(bag_cx - flare_w * 0.45, 2), round(y_end - (y_end - y_neck) * 0.07, 2)], "r": [round(bag_cx + flare_w * 0.45, 2), round(y_end - (y_end - y_neck) * 0.07, 2)]},
            {"a": [round(bag_cx + flare_w, 2), round(y_end, 2)], "l": [round(bag_cx + flare_w * 0.3, 2), round(y_end - (y_end - y_neck) * 0.08, 2)], "r": [round(bag_cx + flare_w * 0.72, 2), round(y_end + (y_neck - y_end) * 0.18, 2)]},
            {"a": [round(bag_cx + neck_w, 2), round(y_neck, 2)], "l": [round(bag_cx + neck_w * 1.15, 2), round(mid_y, 2)], "r": [round(bag_cx + neck_w, 2), round(y_neck, 2)]},
        ]
        return _mk_path(tid, _bezier_open_subpath(pts, closed=True), fill="#DCEAF2", fill_opacity=0.80, stroke="#5D7487", stroke_width=0.95, z_index=z_index + 5)

    ch.append(_curved_tie(f"{group_id}_tie_top", bag_top + 2.0, tie_top_y))
    ch.append(_curved_tie(f"{group_id}_tie_bot", bag_bot - 2.0, tie_bot_y))
    ch.append(_mk_shape(
        f"{group_id}_bag",
        bag_cx - bag_w * 0.5, bag_top, bag_w, bag_bot - bag_top,
        shape_type="round_rect",
        fill="#B6DDF0" if variant == "free" else "#CFE9F0",
        fill_opacity=0.85,
        stroke="#36536C",
        stroke_width=1.1,
        dash="dash",
        corner_radius_px=bag_w * 0.44,
        z_index=z_index + 6,
    ))
    # Soft rounded cinched knot ties
    for ki, ky in enumerate([bag_top + 1.5, bag_bot - 1.5]):
        ch.append(_mk_shape(
            f"{group_id}_knot{ki}",
            bag_cx - bag_w * 0.18, ky - 2.2, bag_w * 0.36, 4.4,
            shape_type="round_rect", fill="#5E6E7D", stroke="#3B4956", stroke_width=0.5, corner_radius_px=2.2, z_index=z_index + 8,
        ))

    # Internal particles / hydrogel mesh
    rng_pts_free = [
        (-0.22, 0.12), (0.18, 0.10), (0.0, 0.20), (-0.28, 0.28), (0.25, 0.27),
        (-0.08, 0.36), (0.14, 0.40), (-0.25, 0.48), (0.02, 0.52), (0.28, 0.50),
        (-0.18, 0.62), (0.16, 0.64), (0.0, 0.72), (-0.26, 0.78), (0.22, 0.80),
        (-0.06, 0.86), (0.10, 0.90),
    ]
    pr = max(2.2, w * 0.019)
    bag_h = bag_bot - bag_top
    if variant == "free":
        for i, (fx, fy) in enumerate(rng_pts_free):
            ch.append(_mk_shape(
                f"{group_id}_in{i}",
                bag_cx + fx * bag_w - pr, bag_top + fy * bag_h - pr, pr * 2, pr * 2,
                shape_type="ellipse", fill="#198FC2", stroke="#0B5477", stroke_width=0.55, z_index=z_index + 10,
            ))
        out_pts = [
            (0.18, 0.34), (0.22, 0.44), (0.16, 0.56), (0.24, 0.68), (0.20, 0.77),
            (0.82, 0.36), (0.78, 0.47), (0.84, 0.59), (0.77, 0.70), (0.80, 0.79),
            (0.28, 0.40), (0.72, 0.41), (0.27, 0.64), (0.73, 0.63), (0.31, 0.82), (0.69, 0.82),
        ]
        for i, (ox, oy) in enumerate(out_pts):
            ch.append(_mk_shape(
                f"{group_id}_out{i}",
                x + ox * w - pr, y + oy * h - pr, pr * 2, pr * 2,
                shape_type="ellipse", fill="#1B99CE", stroke="#0C5D82", stroke_width=0.5, z_index=z_index + 11,
            ))
        arr_dash = "solid"
        arr_w = max(1.1, w * 0.0085)
        arr_col = "#24303B"
    else:
        ch.append(_mk_conn(f"{group_id}_net1", [(bag_cx - bag_w * 0.38, bag_top + bag_h * 0.18), (bag_cx + bag_w * 0.35, bag_top + bag_h * 0.42), (bag_cx - bag_w * 0.32, bag_top + bag_h * 0.78)], stroke="#4E95A8", stroke_width=1.8, z_index=z_index + 9))
        ch.append(_mk_conn(f"{group_id}_net2", [(bag_cx + bag_w * 0.35, bag_top + bag_h * 0.22), (bag_cx - bag_w * 0.34, bag_top + bag_h * 0.55), (bag_cx + bag_w * 0.36, bag_top + bag_h * 0.82)], stroke="#4E95A8", stroke_width=1.8, z_index=z_index + 9))
        for i, (fx, fy) in enumerate([(-0.18, 0.22), (0.20, 0.28), (-0.05, 0.42), (0.18, 0.55), (-0.22, 0.62), (0.08, 0.76)]):
            gr = pr * 1.4
            ch.append(_mk_shape(
                f"{group_id}_hn{i}",
                bag_cx + fx * bag_w - gr, bag_top + fy * bag_h - gr, gr * 2, gr * 2,
                shape_type="ellipse", fill="#2BB88B", stroke="#126D54", stroke_width=0.65, z_index=z_index + 10,
            ))
        for i, (ox, oy) in enumerate([(0.23, 0.55), (0.76, 0.51), (0.27, 0.74), (0.75, 0.71)]):
            ch.append(_mk_shape(
                f"{group_id}_out{i}",
                x + ox * w - pr, y + oy * h - pr, pr * 2, pr * 2,
                shape_type="ellipse", fill="#1B99CE", stroke="#0C5D82", stroke_width=0.5, z_index=z_index + 11,
            ))
        arr_dash = "dash"
        arr_w = max(0.95, w * 0.0072)
        arr_col = "#364655"

    # Delicate radiating diffusion arrows with explicit proportional sharp arrowheads
    # (avoids Visio's oversized default EndArrowSize=2 triangle on short dashed shafts)
    mid_y = y + h * 0.53
    head_len = max(4.5, w * 0.042)
    head_hw = max(2.2, w * 0.019)
    for i, (dx0, dy0, dx1, dy1) in enumerate([
        (-0.18, -0.15, -0.35, -0.22),
        (-0.19, -0.05, -0.37, -0.07),
        (-0.19,  0.06, -0.37,  0.08),
        (-0.17,  0.16, -0.33,  0.23),
        ( 0.18, -0.15,  0.35, -0.22),
        ( 0.19, -0.05,  0.37, -0.07),
        ( 0.19,  0.06,  0.37,  0.08),
        ( 0.17,  0.16,  0.33,  0.23),
    ]):
        p0x, p0y = bag_cx + dx0 * w, mid_y + dy0 * h
        p1x, p1y = bag_cx + dx1 * w, mid_y + dy1 * h
        vx, vy = p1x - p0x, p1y - p0y
        vlen = max(1e-3, math.hypot(vx, vy))
        ux, uy = vx / vlen, vy / vlen
        nx, ny = -uy, ux
        base_x, base_y = p1x - ux * head_len, p1y - uy * head_len
        ch.append(_mk_conn(
            f"{group_id}_arr{i}",
            [(p0x, p0y), (base_x + ux * 1.0, base_y + uy * 1.0)],
            stroke=arr_col, stroke_width=arr_w, dash=arr_dash, end_arrow="none", z_index=z_index + 14,
        ))
        ch.append(_mk_path(
            f"{group_id}_arhd{i}",
            _poly_subpath([(p1x, p1y), (base_x + nx * head_hw, base_y + ny * head_hw), (base_x - nx * head_hw, base_y - ny * head_hw)], closed=True),
            fill=arr_col, stroke=None, stroke_width=0.0, z_index=z_index + 15,
        ))

    # Clipped vertical glass specular highlight via boolean subtract
    strip = primitive_to_geom({"type": "round_rect", "bbox": [bx0 + bw * 0.05, liq_top + 4, bw * 0.09, liq_h - 14], "radius": 4})
    cut = primitive_to_geom({"type": "ellipse", "bbox": [bx0 + bw * 0.09, liq_top + 2, bw * 0.12, liq_h - 10]})
    ch.extend(boolean_op("subtract", [strip, cut], id_prefix=f"{group_id}_glint", style={"fill": "#FFFFFF", "fill_opacity": 0.52, "stroke": None, "stroke_width": 0.0}, z_index=z_index + 18))

    # 4) Open-top U-shaped glass wall stroke ending cleanly at top elliptical rim equator
    wall_sw = max(1.3, w * 0.0095)
    ch.append(_mk_path(
        f"{group_id}_glass_wall",
        _poly_subpath(u_outer, closed=False),
        fill=None,
        stroke="#4B667D",
        stroke_width=wall_sw,
        z_index=z_index + 19,
    ))

    # 5) Crisp top elliptical rim meeting the U-wall flare endpoints flush (ZERO double top-edge!)
    ch.append(_mk_shape(
        f"{group_id}_rim",
        bx0 - flare, rim_y, bw + flare * 2.0, rim_h,
        shape_type="ellipse",
        fill="#EAF4FA",
        fill_opacity=0.22,
        stroke="#4B667D",
        stroke_width=wall_sw,
        z_index=z_index + 20,
    ))
    return make_group(group_id, f"Dialysis Beaker ({variant})", ch, bbox=bbox, z_index=z_index)


def build_syringe_group(group_id: str, bbox: list[float], *, z_index: int = 100) -> dict[str, Any]:
    """Reusable parametric tilted syringe with collinear barrel/plunger/stopper/hub,
    graduation ticks, gel chamber mesh, needle, and shear-thinning fluid stream.
    """
    x, y, w, h = (float(v) for v in bbox)
    ch: list[dict[str, Any]] = []
    # Exact collinear barrel axis from flange top-left to hub bottom-right
    ax0, ay0 = x + 0.14 * w, y + 0.18 * h
    ax1, ay1 = x + 0.64 * w, y + 0.64 * h
    dx, dy = ax1 - ax0, ay1 - ay0
    axis_len = math.hypot(dx, dy)
    ux, uy = dx / axis_len, dy / axis_len
    ang = math.degrees(math.atan2(dy, dx))
    bh = min(w, h) * 0.155

    def _seg_at(sid: str, s_start: float, s_end: float, half_thick: float, **kwargs) -> dict[str, Any]:
        sc = 0.5 * (s_start + s_end)
        slen = (s_end - s_start) * axis_len
        cx = ax0 + ux * sc * axis_len
        cy = ay0 + uy * sc * axis_len
        th = half_thick * 2.0
        return _mk_shape(sid, cx - slen * 0.5, cy - th * 0.5, slen, th, rotation_deg=ang, **kwargs)

    # Plunger thumb flange & rod
    ch.append(_seg_at(f"{group_id}_flange", -0.02, 0.04, bh * 0.72, shape_type="round_rect", fill="#DCE6EE", stroke="#4E6170", stroke_width=1.4, corner_radius_px=5, z_index=z_index))
    ch.append(_seg_at(f"{group_id}_rod", 0.04, 0.42, bh * 0.22, shape_type="rect", fill="#EAF1F6", stroke="#5B6E7D", stroke_width=1.2, z_index=z_index + 1))
    # Rear finger grips
    ch.append(_seg_at(f"{group_id}_grip", 0.27, 0.31, bh * 0.90, shape_type="round_rect", fill="#DCE6EE", stroke="#4E6170", stroke_width=1.3, corner_radius_px=4, z_index=z_index + 2))
    # Main cylindrical barrel
    ch.append(_seg_at(f"{group_id}_barrel", 0.30, 0.86, bh * 0.50, shape_type="round_rect", fill_gradient={"kind": "linear", "angle_deg": ang + 90.0, "stops": [
        {"offset": 0.0, "color": "#FFFFFF", "opacity": 0.90},
        {"offset": 0.48, "color": "#DCF0FA", "opacity": 0.84},
        {"offset": 1.0, "color": "#B3CDE0", "opacity": 0.90},
    ]}, stroke="#465969", stroke_width=1.8, corner_radius_px=4, z_index=z_index + 3))
    # Gel chamber inside front half of barrel
    ch.append(_seg_at(f"{group_id}_gel", 0.56, 0.84, bh * 0.43, shape_type="rect", fill="#9AD0EB", fill_opacity=0.82, stroke="#467FA3", stroke_width=0.9, z_index=z_index + 4))
    # Rubber stopper piston
    ch.append(_seg_at(f"{group_id}_stop", 0.48, 0.56, bh * 0.46, shape_type="rect", fill="#5E6A73", stroke="#2C353D", stroke_width=1.2, z_index=z_index + 5))
    # Tiny graduation ticks along barrel
    nx, ny = -uy, ux
    for t_frac in (0.38, 0.44, 0.62, 0.68, 0.74, 0.80):
        tx = ax0 + ux * t_frac * axis_len + nx * (bh * 0.14)
        ty = ay0 + uy * t_frac * axis_len + ny * (bh * 0.14)
        ch.append(_mk_conn(f"{group_id}_tk{t_frac:.2f}", [(tx, ty), (tx + nx * bh * 0.28, ty + ny * bh * 0.28)], stroke="#455B6D", stroke_width=1.1, z_index=z_index + 6))
    # Nozzle cone & teal Luer hub
    ch.append(_seg_at(f"{group_id}_nozzle", 0.86, 0.93, bh * 0.28, shape_type="rect", fill="#D6E6F2", stroke="#465969", stroke_width=1.2, z_index=z_index + 7))
    ch.append(_seg_at(f"{group_id}_hub", 0.93, 1.07, bh * 0.34, shape_type="round_rect", fill="#5EC9AD", stroke="#267363", stroke_width=1.4, corner_radius_px=4, z_index=z_index + 8))
    # Needle tip -> curved shear-thinning fluid stream
    hub_tip = (ax0 + ux * 1.07 * axis_len, ay0 + uy * 1.07 * axis_len)
    needle_end = (x + 0.83 * w, y + 0.78 * h)
    ch.append(_mk_conn(f"{group_id}_needle", [hub_tip, (x + 0.77 * w, y + 0.73 * h), needle_end], stroke="#7D8C98", stroke_width=4.2, z_index=z_index + 9))
    stream_pts = [
        {"a": [round(needle_end[0], 2), round(needle_end[1], 2)], "l": [round(needle_end[0], 2), round(needle_end[1], 2)], "r": [round(x + 0.91 * w, 2), round(y + 0.83 * h, 2)]},
        {"a": [round(x + 0.93 * w, 2), round(y + 0.96 * h, 2)], "l": [round(x + 0.92 * w, 2), round(y + 0.89 * h, 2)], "r": [round(x + 0.93 * w, 2), round(y + 0.96 * h, 2)]},
    ]
    ch.append(_mk_path(f"{group_id}_stream_o", _bezier_open_subpath(stream_pts), fill=None, stroke="#4A89B8", stroke_width=7.5, z_index=z_index + 10))
    ch.append(_mk_path(f"{group_id}_stream_i", _bezier_open_subpath(stream_pts), fill=None, stroke="#D2EEFC", stroke_width=4.0, z_index=z_index + 11))
    return make_group(group_id, "Syringe (Shear-Thinning)", ch, bbox=bbox, z_index=z_index)


def build_hydrogel_cube_group(group_id: str, bbox: list[float], *, degraded: bool = False, z_index: int = 100) -> dict[str, Any]:
    """Reusable 3D isometric porous hydrogel cube with cutaway window & embedded green ANPs."""
    x, y, w, h = (float(v) for v in bbox)
    cx, cy = x + w * 0.50, y + h * 0.50
    rw, rh = w * 0.43, h * 0.43
    # Isometric vertices
    top = (cx, cy - rh)
    tl = (cx - rw, cy - rh * 0.48)
    tr = (cx + rw, cy - rh * 0.48)
    mid = (cx, cy + rh * 0.04)
    bl = (cx - rw, cy + rh * 0.50)
    br = (cx + rw, cy + rh * 0.50)
    bot = (cx, cy + rh)

    ch: list[dict[str, Any]] = []
    # Top, left, right faces
    ch.append(_mk_path(f"{group_id}_top", _poly_subpath([top, tr, mid, tl]), fill="#DDF1FB", stroke="#528AA8", stroke_width=1.4, z_index=z_index))
    ch.append(_mk_path(f"{group_id}_left", _poly_subpath([tl, mid, bot, bl]), fill="#BFE2F2", stroke="#528AA8", stroke_width=1.4, z_index=z_index + 1))
    ch.append(_mk_path(f"{group_id}_right", _poly_subpath([tr, br, bot, mid]), fill="#9ACCE6", stroke="#437896", stroke_width=1.4, z_index=z_index + 2))

    # Inner porous cavity window using subtle translucent inset
    cav_pts = [
        (cx - rw * 0.44, cy - rh * 0.30),
        (cx + rw * 0.44, cy - rh * 0.30),
        (cx + rw * 0.44, cy + rh * 0.42),
        (cx - rw * 0.44, cy + rh * 0.42),
    ]
    ch.append(_mk_path(f"{group_id}_cavity", _poly_subpath(cav_pts), fill="#7AB3CF", fill_opacity=0.62, stroke="#376F8D", stroke_width=1.1, z_index=z_index + 3))

    # Lattice struts across faces
    for f in (0.33, 0.67):
        ch.append(_mk_conn(f"{group_id}_lt{f:.2f}", [(tl[0] + (top[0] - tl[0]) * f, tl[1] + (top[1] - tl[1]) * f), (mid[0] + (tr[0] - mid[0]) * f, mid[1] + (tr[1] - mid[1]) * f)], stroke="#639FB8", stroke_width=1.0, z_index=z_index + 4))
        ch.append(_mk_conn(f"{group_id}_ll{f:.2f}", [(tl[0] + (mid[0] - tl[0]) * f, tl[1] + (mid[1] - tl[1]) * f), (bl[0] + (bot[0] - bl[0]) * f, bl[1] + (bot[1] - bl[1]) * f)], stroke="#4E8FA8", stroke_width=1.0, z_index=z_index + 4))
        ch.append(_mk_conn(f"{group_id}_lr{f:.2f}", [(mid[0] + (tr[0] - mid[0]) * f, mid[1] + (tr[1] - mid[1]) * f), (bot[0] + (br[0] - bot[0]) * f, bot[1] + (br[1] - bot[1]) * f)], stroke="#427B96", stroke_width=1.0, z_index=z_index + 4))

    # Embedded ANPs (green/gold spheres)
    anp_r = max(3.2, min(w, h) * 0.048)
    spots = [(-0.24, -0.10), (0.04, -0.16), (0.26, -0.02), (-0.16, 0.16), (0.14, 0.18), (-0.02, 0.34), (0.28, 0.30)]
    for i, (sx, sy) in enumerate(spots):
        px, py = cx + sx * rw, cy + sy * rh
        ch.append(_mk_shape(f"{group_id}_a{i}", px - anp_r, py - anp_r, anp_r * 2, anp_r * 2, shape_type="ellipse", fill="#25B889", stroke="#0E6850", stroke_width=0.75, z_index=z_index + 6 + i))
        ch.append(_mk_shape(f"{group_id}_ad{i}", px - anp_r * 0.3, py - anp_r * 0.3, anp_r * 0.55, anp_r * 0.55, shape_type="ellipse", fill="#FFD24C", z_index=z_index + 16 + i))

    if degraded:
        # Cut notch from top-right corner + drifting debris particles
        for j, (dx, dy, dr) in enumerate([(0.52, -0.35, 0.055), (0.64, -0.12, 0.042), (0.48, 0.18, 0.048), (0.34, -0.52, 0.038)]):
            rr = min(w, h) * dr
            ch.append(_mk_shape(f"{group_id}_deb{j}", cx + dx * rw - rr, cy + dy * rh - rr, rr * 2, rr * 2, shape_type="ellipse", fill="#35BE90", stroke="#126E55", stroke_width=0.7, z_index=z_index + 24 + j))

    return make_group(group_id, "Hydrogel Cube" + (" (Degraded)" if degraded else " (Intact)"), ch, bbox=bbox, z_index=z_index)


def build_phospholipid_bilayer_group(
    group_id: str,
    bbox: list[float],
    *,
    z_index: int = 100,
    protein_ts: tuple[float, ...] = (0.075, 0.925),
    protein_clearance: float = 0.055,
) -> dict[str, Any]:
    """Reusable curved phospholipid bilayer with central transport pore and
    curve-normal-aligned flanking channel proteins + lipid exclusion zones.
    """
    x, y, w, h = (float(v) for v in bbox)
    ch: list[dict[str, Any]] = []
    pore_lo, pore_hi = 0.455, 0.545
    n_lip = 52
    head_r = max(2.6, w * 0.0085)
    thick = h * 0.28

    def _arch_fn(t: float) -> tuple[float, float]:
        return (x + t * w, y + h * (0.40 + 0.42 * ((t - 0.5) * 2.0) ** 2))

    for i in range(n_lip):
        t = (i + 0.5) / n_lip
        if pore_lo <= t <= pore_hi:
            continue
        if any(abs(t - pt) < protein_clearance for pt in protein_ts):
            continue
        lx, my, t_deg, n_deg = curve_frame_at(_arch_fn, t)
        t_rad = math.radians(t_deg)
        n_rad = math.radians(n_deg)
        tx_u, ty_u = math.cos(t_rad), math.sin(t_rad)
        nx, ny = math.cos(n_rad), math.sin(n_rad)
        off_t = head_r * 0.36
        ox_top, oy_top = lx - nx * (thick * 0.5), my - ny * (thick * 0.5)
        ox_bot, oy_bot = lx + nx * (thick * 0.5), my + ny * (thick * 0.5)
        # Double hydrophobic tails
        for side in (-1.0, 1.0):
            ch.append(_mk_conn(
                f"{group_id}_tail{i}_{'a' if side < 0 else 'b'}",
                [(ox_top + tx_u * side * off_t, oy_top + ty_u * side * off_t),
                 (ox_bot + tx_u * side * off_t, oy_bot + ty_u * side * off_t)],
                stroke="#647D99", stroke_width=0.85, z_index=z_index + 1,
            ))
        # Outer & inner polar heads
        ch.append(_mk_shape(f"{group_id}_ht{i}", ox_top - head_r, oy_top - head_r, head_r * 2, head_r * 2, shape_type="ellipse", fill="#C6DCEF", stroke="#4C6F94", stroke_width=0.75, z_index=z_index + 2))
        ch.append(_mk_shape(f"{group_id}_hb{i}", ox_bot - head_r, oy_bot - head_r, head_r * 2, head_r * 2, shape_type="ellipse", fill="#C6DCEF", stroke="#4C6F94", stroke_width=0.75, z_index=z_index + 2))

    # Bilateral double-lobed transmembrane channel proteins rotated along curve normal
    for pi, pt in enumerate(protein_ts):
        px, py, t_deg, _n_deg = curve_frame_at(_arch_fn, pt)
        t_rad = math.radians(t_deg)
        tx_u, ty_u = math.cos(t_rad), math.sin(t_rad)
        pw_c = max(9.0, w * 0.022)
        ph_c = thick * 1.62
        lobe_off = pw_c * 0.52
        for lobe_i, side in enumerate((-1.0, 1.0)):
            lcx = px + tx_u * side * lobe_off
            lcy = py + ty_u * side * lobe_off
            ch.append(_mk_shape(
                f"{group_id}_prot{pi}_{lobe_i}",
                lcx - pw_c * 0.48, lcy - ph_c * 0.5, pw_c * 0.96, ph_c,
                shape_type="round_rect",
                fill="#8CC0E5",
                stroke="#3B6E99",
                stroke_width=1.2,
                rotation_deg=t_deg,
                corner_radius_px=pw_c * 0.45,
                z_index=z_index + 5,
            ))

    return make_group(group_id, "Phospholipid Bilayer", ch, bbox=bbox, z_index=z_index)


def build_digital_scale_group(group_id: str, bbox: list[float], *, z_index: int = 100) -> dict[str, Any]:
    """Reusable metallic laboratory weighing scale with pan and LCD readout."""
    x, y, w, h = (float(v) for v in bbox)
    ch = [
        _mk_shape(f"{group_id}_pan", x + w * 0.05, y, w * 0.90, h * 0.24, shape_type="round_rect", fill="#DCE4EC", stroke="#617385", stroke_width=1.3, corner_radius_px=6, z_index=z_index),
        _mk_path(
            f"{group_id}_body",
            _poly_subpath([(x + w * 0.03, y + h * 0.24), (x + w * 0.97, y + h * 0.24), (x + w, y + h * 0.96), (x, y + h * 0.96)]),
            fill_gradient={"kind": "linear", "angle_deg": 90.0, "stops": [
                {"offset": 0.0, "color": "#C9DAEB", "opacity": 1.0},
                {"offset": 1.0, "color": "#9EBAD6", "opacity": 1.0},
            ]},
            stroke="#506A82", stroke_width=1.4, z_index=z_index + 1,
        ),
        _mk_shape(f"{group_id}_lcd", x + w * 0.34, y + h * 0.48, w * 0.32, h * 0.34, shape_type="round_rect", fill="#EAF2F8", stroke="#4C6982", stroke_width=1.2, corner_radius_px=4, z_index=z_index + 2),
    ]
    return make_group(group_id, "Digital Scale", ch, bbox=bbox, z_index=z_index)


def build_colonic_crypt_group(group_id: str, bbox: list[float], *, z_index: int = 100) -> dict[str, Any]:
    """Reusable U-shaped colonic crypt lined with columnar epithelial cells & nuclei."""
    x, y, w, h = (float(v) for v in bbox)
    ch: list[dict[str, Any]] = []
    # Cream lamina propria backing
    ch.append(_mk_shape(f"{group_id}_bg", x, y + h * 0.28, w, h * 0.72, fill="#FAF0E4", z_index=z_index))

    # Build U-curve centerpoints (left top -> bottom curve -> right top)
    pts_curve: list[tuple[float, float]] = []
    for k in range(25):
        t = k / 24.0
        ang = math.pi * (1.0 - t)  # pi -> 0
        cx_u = x + w * 0.50 + math.cos(ang) * (w * 0.34)
        cy_u = y + h * 0.48 + math.sin(ang) * (h * 0.34)
        pts_curve.append((cx_u, cy_u))

    # Pale basement membrane band
    outer_pts = [(x + w * 0.04, y + h * 0.14)] + [(p[0] + (p[0] - (x + w * 0.5)) * 0.24, p[1] + h * 0.08) for p in pts_curve] + [(x + w * 0.96, y + h * 0.14)]
    inner_pts = list(reversed([(p[0] - (p[0] - (x + w * 0.5)) * 0.12, p[1] - h * 0.04) for p in pts_curve]))
    ch.append(_mk_path(f"{group_id}_tissue", _poly_subpath(outer_pts + inner_pts), fill="#F2D7BE", stroke="#D6AF8E", stroke_width=1.2, z_index=z_index + 1))

    # Individual columnar epithelial cells along the U-crypt
    cell_r = max(6.0, min(w, h) * 0.052)
    for i, (px, py) in enumerate(pts_curve):
        if i % 2 == 1 and 2 < i < 22:
            continue
        ch.append(_mk_shape(f"{group_id}_c{i}", px - cell_r, py - cell_r * 1.15, cell_r * 2, cell_r * 2.3, shape_type="round_rect", fill="#B8D8EE", stroke="#5A8EB3", stroke_width=1.0, corner_radius_px=cell_r * 0.45, z_index=z_index + 3 + i))
        nr = cell_r * 0.42
        ch.append(_mk_shape(f"{group_id}_n{i}", px - nr, py + cell_r * 0.15 - nr, nr * 2, nr * 2, shape_type="ellipse", fill="#5E95C2", z_index=z_index + 30 + i))

    return make_group(group_id, "Colonic Crypt", ch, bbox=bbox, z_index=z_index)


# ---------------------------------------------------------------------------
# Tier-3: Clean Chroma-Key RGBA Sprite Vectorizer (Zero Halos / Zero Slabs)
# ---------------------------------------------------------------------------

_SENTINELS = [
    (255, 0, 255),  # magenta
    (0, 255, 0),    # lime
    (0, 255, 255),  # cyan
    (255, 255, 0),  # yellow
]


def _pick_chroma_sentinel(rgb: np.ndarray, alpha: np.ndarray) -> tuple[int, int, int]:
    opaque = rgb[alpha > 40]
    if opaque.size == 0:
        return _SENTINELS[0]
    best = _SENTINELS[0]
    best_min_dist = -1.0
    for cand in _SENTINELS:
        c_arr = np.array(cand, dtype=np.float32)
        d = float(np.linalg.norm(opaque.astype(np.float32) - c_arr, axis=1).min())
        if d > best_min_dist:
            best_min_dist = d
            best = cand
    return best


def _scale_subpaths(subpaths: list[dict[str, Any]], sx: float, sy: float, ox: float, oy: float) -> tuple[list[dict[str, Any]], tuple[float, float, float, float]]:
    min_x = float("inf")
    min_y = float("inf")
    max_x = float("-inf")
    max_y = float("-inf")
    out: list[dict[str, Any]] = []
    for sp in subpaths:
        pts_out = []
        for p in sp.get("points") or []:
            np_pt: dict[str, list[float]] = {}
            for k in ("a", "l", "r"):
                if k in p:
                    gx = float(p[k][0]) * sx + ox
                    gy = float(p[k][1]) * sy + oy
                    np_pt[k] = [round(gx, 3), round(gy, 3)]
                    if k == "a":
                        min_x, max_x = min(min_x, gx), max(max_x, gx)
                        min_y, max_y = min(min_y, gy), max(max_y, gy)
            pts_out.append(np_pt)
        out.append({"closed": bool(sp.get("closed", True)), "points": pts_out})
    if not math.isfinite(min_x):
        return out, (0.0, 0.0, 0.0, 0.0)
    return out, (min_x, min_y, max_x, max_y)


def _subpath_fg_overlap(subpaths_px: list[dict[str, Any]], fg_mask: np.ndarray, samples_per_seg: int = 5) -> float:
    """Compute fraction of a compound Bezier path's even-odd filled area covered by `fg_mask`."""
    h, w = fg_mask.shape[:2]
    polys: list[np.ndarray] = []
    min_x, min_y = w, h
    max_x, max_y = 0, 0
    for sp in subpaths_px:
        pts_d = sp.get("points") or []
        n = len(pts_d)
        if n < 3:
            continue
        sampled: list[tuple[float, float]] = []
        closed = bool(sp.get("closed", True))
        seg_count = n if closed else n - 1
        for i in range(seg_count):
            p0 = pts_d[i]
            p1 = pts_d[(i + 1) % n]
            ax0, ay0 = p0["a"]
            rx0, ry0 = p0.get("r", p0["a"])
            lx1, ly1 = p1.get("l", p1["a"])
            ax1, ay1 = p1["a"]
            is_line = (abs(rx0 - ax0) < 1e-2 and abs(ry0 - ay0) < 1e-2 and abs(lx1 - ax1) < 1e-2 and abs(ly1 - ay1) < 1e-2)
            if is_line:
                sampled.append((ax0, ay0))
            else:
                for k in range(samples_per_seg):
                    t = k / float(samples_per_seg)
                    mt = 1.0 - t
                    bx = mt * mt * mt * ax0 + 3.0 * mt * mt * t * rx0 + 3.0 * mt * t * t * lx1 + t * t * t * ax1
                    by = mt * mt * mt * ay0 + 3.0 * mt * mt * t * ry0 + 3.0 * mt * t * t * ly1 + t * t * t * ay1
                    sampled.append((bx, by))
        if len(sampled) < 3:
            continue
        arr = np.rint(np.array(sampled, dtype=np.float32)).astype(np.int32)
        min_x = min(min_x, int(arr[:, 0].min()))
        min_y = min(min_y, int(arr[:, 1].min()))
        max_x = max(max_x, int(arr[:, 0].max()))
        max_y = max(max_y, int(arr[:, 1].max()))
        polys.append(arr)
    if not polys:
        return 0.0
    x0 = max(0, min_x)
    y0 = max(0, min_y)
    x1 = min(w, max_x + 1)
    y1 = min(h, max_y + 1)
    if x1 <= x0 or y1 <= y0:
        return 0.0
    lw, lh = x1 - x0, y1 - y0
    mask = np.zeros((lh, lw), dtype=np.uint8)
    sub = np.zeros((lh, lw), dtype=np.uint8)
    for poly in polys:
        local = poly - np.array([[x0, y0]], dtype=np.int32)
        sub.fill(0)
        cv2.fillPoly(sub, [local], 1)
        mask ^= sub
    area = int(mask.sum())
    if area == 0:
        return 0.0
    fg_slice = fg_mask[y0:y1, x0:x1]
    return float(fg_slice[mask > 0].mean())


def _erase_glyph_inpaint(
    raw_arr: np.ndarray,
    px0: int,
    py0: int,
    px1: int,
    py1: int,
    *,
    diff_thr: float = 42.0,
) -> None:
    """Erase text glyph strokes inside `[px0:px1, py0:py1]` using luminance/Otsu masking
    + TELEA inpainting so underlying gradients/starburst rays remain intact.
    """
    h, w = raw_arr.shape[:2]
    # Include a small context border for smooth inpaint sampling
    pad = 4
    bx0, by0 = max(0, px0 - pad), max(0, py0 - pad)
    bx1, by1 = min(w, px1 + pad), min(h, py1 + pad)
    roi = raw_arr[by0:by1, bx0:bx1]
    if roi.size == 0:
        return
    roi_rgb = roi[..., :3]
    roi_a = roi[..., 3]
    lum = (0.299 * roi_rgb[..., 0] + 0.587 * roi_rgb[..., 1] + 0.114 * roi_rgb[..., 2]).astype(np.float32)

    # Estimate local background luminance from opaque border pixels of the erase box itself
    ix0, iy0 = px0 - bx0, py0 - by0
    ix1, iy1 = px1 - bx0, py1 - by0
    inner = roi[iy0:iy1, ix0:ix1]
    inner_a = inner[..., 3]
    inner_lum = lum[iy0:iy1, ix0:ix1]
    if inner.size == 0 or not (inner_a > 120).any():
        return
    border_mask = np.zeros(inner_a.shape, dtype=bool)
    bw_r = min(2, max(1, inner_a.shape[0] // 8))
    bw_c = min(2, max(1, inner_a.shape[1] // 8))
    border_mask[:bw_r, :] = True
    border_mask[-bw_r:, :] = True
    border_mask[:, :bw_c] = True
    border_mask[:, -bw_c:] = True
    b_vals = inner_lum[border_mask & (inner_a > 120)]
    if b_vals.size < 4:
        b_vals = inner_lum[inner_a > 120]
    border_lum = float(np.median(b_vals))

    # Build strict glyph-stroke mask inside the target erase box only
    stroke = (inner_a > 120) & (np.abs(inner_lum - border_lum) > diff_thr)
    if not stroke.any():
        return
    local_mask = np.zeros(roi_a.shape, dtype=np.uint8)
    local_mask[iy0:iy1, ix0:ix1][stroke] = 255
    kern = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
    local_mask = cv2.dilate(local_mask, kern, iterations=2)
    # Constrain dilation back to within 2px of target box & opaque foreground
    keep_win = np.zeros(roi_a.shape, dtype=bool)
    keep_win[max(0, iy0 - 2):min(roi_a.shape[0], iy1 + 2), max(0, ix0 - 2):min(roi_a.shape[1], ix1 + 2)] = True
    local_mask[~(keep_win & (roi_a > 120))] = 0
    if not (local_mask > 0).any():
        return
    inpainted = cv2.inpaint(roi_rgb, local_mask, inpaintRadius=3, flags=cv2.INPAINT_TELEA)
    write_m = local_mask > 0
    roi_rgb[write_m] = inpainted[write_m]


def vectorize_rgba_sprite_to_group(
    sprite_png: Path,
    target_bbox_px: list[float],
    group_id: str,
    name: str,
    *,
    z_index: int = 100,
    max_dim: int = 640,
    color_levels: int = 8,
    filter_speckle: int = 4,
    max_paths: int = 240,
    sentinel_tol: float = 58.0,
    alpha_threshold: int = 80,
    trim_alpha: bool = True,
    backdrop_rgb: tuple[int, int, int] | None = None,
    erase_bboxes_px: list[list[float]] | None = None,
    erase_fill_rgb: tuple[int, int, int] | None = None,
    erase_mode: str = "inpaint",
    auto_detail: bool = True,
    hierarchical: str = "cutout",
    color_precision: int = 7,
    layer_difference: int = 16,
    corner_threshold: int = 60,
    length_threshold: float = 4.0,
    min_fg_overlap: float = 0.25,
) -> dict[str, Any]:
    """Vectorize a transparent RGBA sprite PNG into a clean, watertight, hole-free `group`.

    Features:
    - `erase_mode="inpaint"` (default): luminance glyph-stroke mask + TELEA inpainting
      preserves underlying gradients/starbursts (no harsh solid rectangle).
    - `auto_detail=True`: detects high-frequency foreground detail via Canny edge density
      and automatically raises resolution/corner fidelity for crisp fine features.
    - `hierarchical="cutout"` + `no_truncate=True` + upstream iterative path-budget tuning
      eliminates stacked corner slabs and interior puncture holes.
    - Alpha-silhouette overlap guard drops any polygon with `< min_fg_overlap` foreground coverage.
    """
    im = Image.open(sprite_png).convert("RGBA")
    orig_w, orig_h = im.size
    tx, ty, tw, th = (float(v) for v in target_bbox_px)

    # Erase embedded text regions (page coords -> sprite pixel coords) BEFORE cropping/tracing
    if erase_bboxes_px:
        raw_arr = np.asarray(im, dtype=np.uint8).copy()
        for eb in erase_bboxes_px:
            ex, ey, ew, eh = (float(v) for v in eb)
            px0 = max(0, int(math.floor(((ex - tx) / max(tw, 1e-6)) * orig_w)))
            py0 = max(0, int(math.floor(((ey - ty) / max(th, 1e-6)) * orig_h)))
            px1 = min(orig_w, int(math.ceil(((ex + ew - tx) / max(tw, 1e-6)) * orig_w)))
            py1 = min(orig_h, int(math.ceil(((ey + eh - ty) / max(th, 1e-6)) * orig_h)))
            if px1 <= px0 or py1 <= py0:
                continue
            if erase_mode == "inpaint":
                _erase_glyph_inpaint(raw_arr, px0, py0, px1, py1, diff_thr=42.0)
            else:
                if erase_fill_rgb is not None:
                    fill_c = np.array([erase_fill_rgb[0], erase_fill_rgb[1], erase_fill_rgb[2], 255], dtype=np.uint8)
                else:
                    patch = raw_arr[max(0, py0 - 2):min(orig_h, py1 + 2), max(0, px0 - 2):min(orig_w, px1 + 2)]
                    op = patch[patch[..., 3] > 200]
                    if len(op) > 0:
                        med = np.median(op[:, :3], axis=0)
                        fill_c = np.array([int(med[0]), int(med[1]), int(med[2]), 255], dtype=np.uint8)
                    else:
                        fill_c = np.array([255, 255, 255, 255], dtype=np.uint8)
                raw_arr[py0:py1, px0:px1] = fill_c
        im = Image.fromarray(raw_arr, mode="RGBA")

    if trim_alpha:
        alpha_full = np.asarray(im.getchannel("A"), dtype=np.uint8)
        ys, xs = np.where(alpha_full > 20)
        if len(xs) > 0:
            x0, x1 = int(xs.min()), int(xs.max()) + 1
            y0, y1 = int(ys.min()), int(ys.max()) + 1
            im = im.crop((x0, y0, x1, y1))
            tx = tx + (x0 / orig_w) * tw
            ty = ty + (y0 / orig_h) * th
            tw = ((x1 - x0) / orig_w) * tw
            th = ((y1 - y0) / orig_h) * th

    # Automatic high-frequency detail detection inside opaque foreground
    cw, ch_im = im.size
    eff_max_dim = int(max_dim)
    eff_speckle = int(filter_speckle)
    eff_corner = int(corner_threshold)
    eff_length = float(length_threshold)
    target_max_paths = int(max_paths)
    if auto_detail and max(cw, ch_im) > eff_max_dim:
        arr_full = np.asarray(im, dtype=np.uint8)
        fg_full = arr_full[..., 3] >= alpha_threshold
        if fg_full.any():
            # Neutralize transparent background to foreground median so silhouette edge doesn't inflate density
            fg_med = np.median(arr_full[..., :3][fg_full], axis=0).astype(np.uint8)
            flat = arr_full[..., :3].copy()
            flat[~fg_full] = fg_med
            gray_f = cv2.cvtColor(flat, cv2.COLOR_RGB2GRAY)
            edges = cv2.Canny(gray_f, 70, 150) > 0
            edge_density = float(edges[fg_full].mean())
            if edge_density >= 0.08:
                eff_max_dim = min(max(cw, ch_im), 1080)
                eff_speckle = min(eff_speckle, 2)
                eff_corner = 45
                eff_length = 2.5
                target_max_paths = max(target_max_paths, 420)

    if max(cw, ch_im) > eff_max_dim:
        sc = eff_max_dim / float(max(cw, ch_im))
        im = im.resize((max(16, int(round(cw * sc))), max(16, int(round(ch_im * sc)))), Image.Resampling.LANCZOS)

    arr = np.asarray(im, dtype=np.uint8)
    rgb = arr[..., :3].astype(np.float32)
    alpha = arr[..., 3]
    sentinel = _pick_chroma_sentinel(arr[..., :3], alpha)
    sent_arr = np.array(sentinel, dtype=np.float32)

    comp = np.empty((arr.shape[0], arr.shape[1], 3), dtype=np.uint8)
    comp[:] = np.array(sentinel, dtype=np.uint8)
    fg_mask = alpha >= alpha_threshold
    if backdrop_rgb is not None:
        bd = np.array(backdrop_rgb, dtype=np.float32)
        a_f = (alpha.astype(np.float32) / 255.0)[..., None]
        blended = np.clip(np.round(rgb * a_f + bd * (1.0 - a_f)), 0, 255).astype(np.uint8)
        comp[fg_mask] = blended[fg_mask]
    else:
        comp[fg_mask] = arr[..., :3][fg_mask]

    rw, rh = comp.shape[1], comp.shape[0]
    sx = tw / max(1.0, float(rw))
    sy = th / max(1.0, float(rh))

    children: list[dict[str, Any]] = []
    with tempfile.TemporaryDirectory() as td:
        tmp_png = Path(td) / f"{group_id}.png"
        tmp_svg = Path(td) / f"{group_id}.svg"
        Image.fromarray(comp).save(tmp_png)

        cur_speckle = eff_speckle
        cur_layer_diff = int(layer_difference)
        cur_color_prec = int(color_precision)
        use_cutout = (str(hierarchical).lower() == "cutout")
        max_attempts = 3 if use_cutout else 1
        final_kept: list[dict[str, Any]] = []

        for attempt in range(max_attempts):
            vectorize(
                tmp_png,
                tmp_svg,
                backend="local_vtracer",
                opts=VectorizeOptions(
                    color_levels=color_levels,
                    filter_speckle=cur_speckle,
                    max_paths=target_max_paths,
                    simplify_tolerance_px=1.0,
                    hierarchical=hierarchical,
                    color_precision=cur_color_prec,
                    layer_difference=cur_layer_diff,
                    corner_threshold=eff_corner,
                    length_threshold=eff_length,
                    no_truncate=use_cutout,
                ),
            )
            elems = svg_to_ir_freeform_elements(
                tmp_svg,
                layer="layer-curves",
                z_base=z_index,
                origin="roi_freeform",
                max_elements=50000 if use_cutout else target_max_paths,
            )
            kept_list: list[dict[str, Any]] = []
            for el in elems:
                fill = el.get("style", {}).get("fill")
                if not fill:
                    continue
                s_hx = fill.lstrip("#")
                if len(s_hx) != 6:
                    continue
                f_rgb = np.array([int(s_hx[0:2], 16), int(s_hx[2:4], 16), int(s_hx[4:6], 16)], dtype=np.float32)
                # Strip sentinel chroma-key background paths & anti-aliased fringe for all 4 sentinels
                if float(np.linalg.norm(f_rgb - sent_arr)) <= sentinel_tol:
                    continue
                if sentinel == (255, 0, 255) and f_rgb[0] > 180 and f_rgb[2] > 180 and f_rgb[1] < 95:
                    continue
                if sentinel == (0, 255, 0) and f_rgb[1] > 140 and (f_rgb[1] - max(f_rgb[0], f_rgb[2])) > 45:
                    continue
                if sentinel == (0, 255, 255) and min(f_rgb[1], f_rgb[2]) > 150 and (min(f_rgb[1], f_rgb[2]) - f_rgb[0]) > 45:
                    continue
                if sentinel == (255, 255, 0) and min(f_rgb[0], f_rgb[1]) > 150 and (min(f_rgb[0], f_rgb[1]) - f_rgb[2]) > 45:
                    continue
                # Alpha-silhouette overlap guard (prevents corner slabs & empty-space leaks)
                if min_fg_overlap > 0.0:
                    ov = _subpath_fg_overlap(el["subpaths"], fg_mask)
                    if ov < min_fg_overlap:
                        continue
                sps, (bx0, by0, bx1, by1) = _scale_subpaths(el["subpaths"], sx, sy, tx, ty)
                pw, ph = bx1 - bx0, by1 - by0
                if pw < 0.8 and ph < 0.8:
                    continue
                # Strip vtracer full-bbox base slab (only in legacy stacked mode)
                if not use_cutout and pw >= 0.94 * tw and ph >= 0.94 * th:
                    continue
                # Strip any edge-touching backdrop slab created by soft alpha blending near margins
                if backdrop_rgb is not None:
                    bd_arr = np.array(backdrop_rgb, dtype=np.float32)
                    touches_b = bx0 <= tx + 4.0 or by0 <= ty + 4.0 or bx1 >= tx + tw - 4.0 or by1 >= ty + th - 4.0
                    if touches_b and float(np.linalg.norm(f_rgb - bd_arr)) <= 22.0 and (pw * ph) >= 0.015 * (tw * th):
                        continue
                kept_list.append({
                    "id": f"{group_id}_v{len(kept_list):03d}",
                    "kind": "freeform_path",
                    "qa_role": "curve",
                    "origin": "roi_freeform",
                    "layer": "layer-curves",
                    "z_index": z_index + len(kept_list),
                    "style": dict(el.get("style") or {}),
                    "subpaths": sps,
                })
            final_kept = kept_list
            if not use_cutout or len(final_kept) <= target_max_paths or attempt == max_attempts - 1:
                break
            # Gentle upstream iterative budget tuning (NO tail truncation -> zero puncture holes, preserves 3D shading!)
            if len(final_kept) > int(target_max_paths * 1.4):
                cur_speckle += 2
                cur_layer_diff += 6
                cur_color_prec = max(5, cur_color_prec - 1)
            else:
                cur_speckle += 1
                cur_layer_diff += 3

        children = final_kept

    return make_group(
        group_id,
        name,
        children,
        bbox=[tx, ty, tw, th],
        z_index=z_index,
        qa_role="artwork_group",
        origin="roi_freeform",
        layer="layer-curves",
    )


# ---------------------------------------------------------------------------
# Universal Scientific Diagram Primitives (Axes, Right-Angle, Bracket Bus, Waves)
# ---------------------------------------------------------------------------

def build_axis_ticks_elements(
    id_prefix: str,
    origin_xy: tuple[float, float],
    x_len: float,
    y_len: float,
    *,
    x_ticks: list[tuple[float, str]] | None = None,
    y_ticks: list[tuple[float, str]] | None = None,
    stroke: str = "#111827",
    stroke_width: float = 1.4,
    tick_len: float = 4.5,
    x_arrow: bool = False,
    y_arrow: bool = False,
    font_family: str = "Times New Roman",
    font_size_px: float = 13.0,
    z_index: int = 120,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Emit (ir_elements, text_elements) for crisp X/Y axes with optional ticks & labels.

    `x_ticks`: list of `(frac_0_to_1, label_text)` along +X from `origin_xy`.
    `y_ticks`: list of `(frac_0_to_1, label_text)` upward (-Y in screen px) from `origin_xy`.
    """
    ox, oy = float(origin_xy[0]), float(origin_xy[1])
    els: list[dict[str, Any]] = [
        _mk_conn(
            f"{id_prefix}_x", [(ox, oy), (ox + x_len, oy)],
            stroke=stroke, stroke_width=stroke_width,
            end_arrow="triangle" if x_arrow else "none", z_index=z_index,
        ),
        _mk_conn(
            f"{id_prefix}_y", [(ox, oy), (ox, oy - y_len)],
            stroke=stroke, stroke_width=stroke_width,
            end_arrow="triangle" if y_arrow else "none", z_index=z_index,
        ),
    ]
    txts: list[dict[str, Any]] = []
    for i, (frac, lbl) in enumerate(x_ticks or []):
        tx = ox + x_len * float(frac)
        els.append(_mk_conn(f"{id_prefix}_xt{i}", [(tx, oy), (tx, oy + tick_len)], stroke=stroke, stroke_width=max(1.0, stroke_width * 0.8), z_index=z_index + 1))
        if lbl:
            tw = max(18.0, len(lbl) * font_size_px * 0.65 + 4.0)
            txts.append({
                "id": f"{id_prefix}_xl{i}",
                "binding": {"mode": "standalone"},
                "source_bbox": [round(tx - tw * 0.5, 2), round(oy + tick_len + 2.0, 2), round(tw, 2), round(font_size_px * 1.35, 2)],
                "anchor": {"h_align": "center", "v_align": "top"},
                "rotation_deg": 0.0,
                "z_index": z_index + 200 + i,
                "runs": [{"text": lbl, "font_family": font_family, "font_size_px": font_size_px, "fill": stroke, "bold": False, "italic": False, "script": "normal"}],
            })
    for i, (frac, lbl) in enumerate(y_ticks or []):
        ty = oy - y_len * float(frac)
        els.append(_mk_conn(f"{id_prefix}_yt{i}", [(ox - tick_len, ty), (ox, ty)], stroke=stroke, stroke_width=max(1.0, stroke_width * 0.8), z_index=z_index + 1))
        if lbl:
            tw = max(22.0, len(lbl) * font_size_px * 0.65 + 6.0)
            th = font_size_px * 1.3
            txts.append({
                "id": f"{id_prefix}_yl{i}",
                "binding": {"mode": "standalone"},
                "source_bbox": [round(ox - tick_len - 3.0 - tw, 2), round(ty - th * 0.5, 2), round(tw, 2), round(th, 2)],
                "anchor": {"h_align": "right", "v_align": "middle"},
                "rotation_deg": 0.0,
                "z_index": z_index + 250 + i,
                "runs": [{"text": lbl, "font_family": font_family, "font_size_px": font_size_px, "fill": stroke, "bold": False, "italic": False, "script": "normal"}],
            })
    return els, txts


def build_right_angle_marker_element(
    el_id: str,
    corner_xy: tuple[float, float],
    *,
    size: float = 9.0,
    dx_sign: float = -1.0,
    dy_sign: float = -1.0,
    stroke: str = "#334155",
    stroke_width: float = 1.3,
    z_index: int = 160,
) -> dict[str, Any]:
    """Crisp perpendicular corner square (∟) anchored at `corner_xy`."""
    cx, cy = float(corner_xy[0]), float(corner_xy[1])
    sx = size * (1.0 if dx_sign >= 0 else -1.0)
    sy = size * (1.0 if dy_sign >= 0 else -1.0)
    pts = [(cx + sx, cy), (cx + sx, cy + sy), (cx, cy + sy)]
    return _mk_path(el_id, _poly_subpath(pts, closed=False), fill=None, stroke=stroke, stroke_width=stroke_width, z_index=z_index)


def build_bracket_bus_connectors(
    id_prefix: str,
    src_points: list[tuple[float, float]],
    bus_y: float,
    target_xy: tuple[float, float],
    *,
    stroke: str = "#1E293B",
    stroke_width: float = 1.6,
    end_arrow: str = "triangle",
    z_index: int = 150,
) -> list[dict[str, Any]]:
    """Multi-branch converging square-bracket bus combining multiple vertical drops into one arrow."""
    if not src_points:
        return []
    els: list[dict[str, Any]] = []
    xs = [float(p[0]) for p in src_points]
    for i, (px, py) in enumerate(src_points):
        els.append(_mk_conn(f"{id_prefix}_d{i}", [(float(px), float(py)), (float(px), float(bus_y))], stroke=stroke, stroke_width=stroke_width, z_index=z_index))
    if len(xs) >= 2:
        els.append(_mk_conn(f"{id_prefix}_bar", [(min(xs), float(bus_y)), (max(xs), float(bus_y))], stroke=stroke, stroke_width=stroke_width, z_index=z_index + 1))
    els.append(_mk_conn(f"{id_prefix}_out", [(float(target_xy[0]), float(bus_y)), (float(target_xy[0]), float(target_xy[1]))], stroke=stroke, stroke_width=stroke_width, end_arrow=end_arrow, z_index=z_index + 2))
    return els


def build_damped_wave_element(
    el_id: str,
    bbox: list[float],
    *,
    cycles: float = 6.5,
    stroke: str = "#2F855A",
    stroke_width: float = 1.8,
    samples: int = 96,
    z_index: int = 150,
) -> dict[str, Any]:
    """Smooth parametric damped oscillation / wavelet residual curve inside `bbox`."""
    x, y, w, h = (float(v) for v in bbox)
    cy = y + h * 0.5
    amp_max = h * 0.44
    pts: list[tuple[float, float]] = []
    for k in range(max(16, int(samples))):
        t = k / float(max(16, int(samples)) - 1)
        # Gaussian-enveloped sinusoid peaking near center
        env = math.exp(-((t - 0.5) / 0.28) ** 2)
        val = env * math.sin(2.0 * math.pi * cycles * t)
        pts.append((x + t * w, cy - val * amp_max))
    return _mk_path(el_id, _poly_subpath(pts, closed=False), fill=None, stroke=stroke, stroke_width=stroke_width, z_index=z_index, qa_role="curve")


class PlotFrame:
    """Exact linear data-to-pixel coordinate frame for quantitative plots, bars & curves."""

    def __init__(
        self,
        bbox: list[float],
        x_domain: tuple[float, float],
        y_domain: tuple[float, float],
    ) -> None:
        self.x, self.y, self.w, self.h = (float(v) for v in bbox)
        self.x0, self.x1 = float(x_domain[0]), float(x_domain[1])
        self.y0, self.y1 = float(y_domain[0]), float(y_domain[1])

    def px_x(self, vx: float) -> float:
        span = self.x1 - self.x0
        t = 0.0 if abs(span) < 1e-9 else (float(vx) - self.x0) / span
        return self.x + t * self.w

    def px_y(self, vy: float) -> float:
        span = self.y1 - self.y0
        t = 0.0 if abs(span) < 1e-9 else (float(vy) - self.y0) / span
        return (self.y + self.h) - t * self.h

    def pt(self, vx: float, vy: float) -> tuple[float, float]:
        return (round(self.px_x(vx), 2), round(self.px_y(vy), 2))

    def bar_bbox(
        self,
        x_center: float,
        y_val: float,
        bar_width_px: float,
        *,
        y_base: float = 0.0,
    ) -> list[float]:
        cx = self.px_x(x_center)
        yv = self.px_y(y_val)
        yb = self.px_y(y_base)
        top = min(yv, yb)
        bh = max(0.5, abs(yb - yv))
        return [round(cx - bar_width_px * 0.5, 2), round(top, 2), round(bar_width_px, 2), round(bh, 2)]

    def axis_elements_and_ticks(
        self,
        id_prefix: str,
        *,
        closed_box: bool = False,
        x_ticks: list[tuple[float, str]] | None = None,
        y_ticks: list[tuple[float, str]] | None = None,
        stroke: str = "#111827",
        stroke_width: float = 1.4,
        tick_len: float = 4.5,
        x_arrow: bool = False,
        y_arrow: bool = False,
        font_family: str = "Times New Roman",
        font_size_px: float = 12.5,
        z_index: int = 120,
    ) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
        els: list[dict[str, Any]] = []
        txts: list[dict[str, Any]] = []
        if closed_box:
            els.append(_mk_shape(f"{id_prefix}_box", self.x, self.y, self.w, self.h, fill=None, stroke=stroke, stroke_width=stroke_width, z_index=z_index, qa_role="container"))
        else:
            els.append(_mk_conn(f"{id_prefix}_x", [(self.x, self.y + self.h), (self.x + self.w, self.y + self.h)], stroke=stroke, stroke_width=stroke_width, end_arrow="triangle" if x_arrow else "none", z_index=z_index))
            els.append(_mk_conn(f"{id_prefix}_y", [(self.x, self.y + self.h), (self.x, self.y)], stroke=stroke, stroke_width=stroke_width, end_arrow="triangle" if y_arrow else "none", z_index=z_index))

        for i, (vx, lbl) in enumerate(x_ticks or []):
            tx = self.px_x(vx)
            by = self.y + self.h
            els.append(_mk_conn(f"{id_prefix}_xt{i}", [(tx, by), (tx, by + tick_len)], stroke=stroke, stroke_width=max(1.0, stroke_width * 0.8), z_index=z_index + 1))
            if lbl:
                tw = max(18.0, len(lbl) * font_size_px * 0.65 + 4.0)
                txts.append({
                    "id": f"{id_prefix}_xl{i}",
                    "binding": {"mode": "standalone"},
                    "source_bbox": [round(tx - tw * 0.5, 2), round(by + tick_len + 1.5, 2), round(tw, 2), round(font_size_px * 1.35, 2)],
                    "anchor": {"h_align": "center", "v_align": "top"},
                    "rotation_deg": 0.0,
                    "z_index": z_index + 200 + i,
                    "runs": [{"text": lbl, "font_family": font_family, "font_size_px": font_size_px, "fill": stroke, "bold": False, "italic": False, "script": "normal"}],
                })

        for i, (vy, lbl) in enumerate(y_ticks or []):
            ty = self.px_y(vy)
            els.append(_mk_conn(f"{id_prefix}_yt{i}", [(self.x - tick_len, ty), (self.x, ty)], stroke=stroke, stroke_width=max(1.0, stroke_width * 0.8), z_index=z_index + 1))
            if lbl:
                tw = max(22.0, len(lbl) * font_size_px * 0.65 + 6.0)
                th = font_size_px * 1.3
                txts.append({
                    "id": f"{id_prefix}_yl{i}",
                    "binding": {"mode": "standalone"},
                    "source_bbox": [round(self.x - tick_len - 3.0 - tw, 2), round(ty - th * 0.5, 2), round(tw, 2), round(th, 2)],
                    "anchor": {"h_align": "right", "v_align": "middle"},
                    "rotation_deg": 0.0,
                    "z_index": z_index + 250 + i,
                    "runs": [{"text": lbl, "font_family": font_family, "font_size_px": font_size_px, "fill": stroke, "bold": False, "italic": False, "script": "normal"}],
                })
        return els, txts
