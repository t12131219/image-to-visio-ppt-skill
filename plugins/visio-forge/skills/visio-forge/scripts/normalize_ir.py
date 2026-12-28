#!/usr/bin/env python3
"""Deterministic IR & text-manifest normalization layer prior to VSDX compilation.

Handles:
- 6-decimal formatting with ZERO scientific notation and no '-0'
- Finite numeric validation (reject NaN/Inf)
- Schema & QA_Role/Origin validation + connector endpoint checks
- Compound path winding normalization (outer/island CCW > 0, hole CW < 0 in Visio Y-up)
- Gradient clamping, <=10-stop resampling, radial center snapping, broken-ref rejection
- Degenerate bounding box protection (>= 1e-4 in)
- Safe adjacent-opaque-duplicate culling (preserves cross-layer & translucent overlaps)
- Installed Windows font check & fontTools text advance width estimation (+8% margin)
"""

from __future__ import annotations

import argparse
import copy
import json
import math
from pathlib import Path
import platform
import re
from typing import Any


VALID_QA_ROLES = {
    "background",
    "container",
    "node",
    "connector",
    "curve",
    "hatch",
    "text",
    "decoration",
    "component",
    "artwork_group",
}
VALID_ORIGINS = {
    "semantic_native",
    "roi_freeform",
    "traced_vector",
    "office_aux_vector",
}
VALID_KINDS = {
    "container",
    "shape",
    "connector",
    "table_grid",
    "freeform_path",
    "aux_vector",
    "group",
}
VALID_SHAPE_TYPES = {
    "rect",
    "round_rect",
    "ellipse",
    "chevron",
    "block_arrow",
    "brace_curly",
    "axis",
    "error_bar",
}

DEFAULT_FONTS = [
    "Arial",
    "Times New Roman",
    "Calibri",
    "Segoe UI",
    "Cambria Math",
    "Microsoft YaHei",
    "SimSun",
    "Symbol",
]

FONT_FALLBACK_MAP = {
    "helvetica": "Arial",
    "helvetica neue": "Arial",
    "sans-serif": "Arial",
    "serif": "Times New Roman",
    "georgia": "Times New Roman",
    "times": "Times New Roman",
    "dejavu sans": "Arial",
    "dejavu serif": "Times New Roman",
    "liberation sans": "Arial",
    "noto sans cjk sc": "Microsoft YaHei",
    "pingfang sc": "Microsoft YaHei",
    "songti sc": "SimSun",
    "monospace": "Consolas",
    "courier": "Courier New",
}

HEX_RE = re.compile(r"^#([0-9a-fA-F]{3}|[0-9a-fA-F]{6}|[0-9a-fA-F]{8})$")
NAMED_COLORS = {
    "black": "#000000",
    "white": "#FFFFFF",
    "red": "#FF0000",
    "green": "#008000",
    "blue": "#0000FF",
    "gray": "#808080",
    "grey": "#808080",
    "yellow": "#FFFF00",
    "cyan": "#00FFFF",
    "magenta": "#FF00FF",
    "orange": "#FFA500",
    "purple": "#800080",
    "pink": "#FFC0CB",
}

_FONT_FILE_CACHE: dict[str, Path] | None = None
_FONT_METRICS_CACHE: dict[str, tuple[int, dict[int, int], int]] = {}


def fmt_num(value: float | int) -> str:
    """Format finite float to <=6 decimal places without scientific notation or '-0'."""
    v = float(value)
    if not math.isfinite(v):
        raise ValueError(f"Non-finite numeric value: {value!r}")
    if abs(v) < 1e-6:
        return "0"
    rounded = round(v, 6)
    if abs(rounded) < 1e-6:
        return "0"
    text = f"{rounded:.6f}".rstrip("0").rstrip(".")
    if text in ("", "-0"):
        return "0"
    return text


def normalize_hex_color(value: Any, *, allow_none: bool = True) -> str | None:
    if value is None:
        return None if allow_none else "#000000"
    s = str(value).strip()
    if not s or s.lower() == "none":
        return None if allow_none else "#000000"
    if s.lower() in NAMED_COLORS:
        return NAMED_COLORS[s.lower()]
    if HEX_RE.fullmatch(s):
        body = s[1:]
        if len(body) == 3:
            return "#" + "".join(c * 2 for c in body).upper()
        if len(body) == 8:
            return "#" + body[:6].upper()
        return "#" + body.upper()
    m = re.fullmatch(r"rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)", s, re.I)
    if m:
        r, g, b = (max(0, min(255, int(x))) for x in m.groups())
        return f"#{r:02X}{g:02X}{b:02X}"
    raise ValueError(f"Unsupported color value: {value!r}")


def hex_to_rgb(hex_color: str) -> tuple[int, int, int]:
    h = normalize_hex_color(hex_color, allow_none=False) or "#000000"
    return int(h[1:3], 16), int(h[3:5], 16), int(h[5:7], 16)


def rgb_to_hex(rgb: tuple[int, int, int]) -> str:
    r, g, b = (max(0, min(255, int(round(c)))) for c in rgb)
    return f"#{r:02X}{g:02X}{b:02X}"


def _lerp_color(c1: str, c2: str, t: float) -> str:
    r1, g1, b1 = hex_to_rgb(c1)
    r2, g2, b2 = hex_to_rgb(c2)
    return rgb_to_hex((r1 + (r2 - r1) * t, g1 + (g2 - g1) * t, b1 + (b2 - b1) * t))


def _sample_cubic(
    p0: tuple[float, float],
    c1: tuple[float, float],
    c2: tuple[float, float],
    p3: tuple[float, float],
    steps: int = 8,
) -> list[tuple[float, float]]:
    pts: list[tuple[float, float]] = []
    for i in range(1, steps + 1):
        t = i / steps
        mt = 1.0 - t
        x = mt**3 * p0[0] + 3 * mt**2 * t * c1[0] + 3 * mt * t**2 * c2[0] + t**3 * p3[0]
        y = mt**3 * p0[1] + 3 * mt**2 * t * c1[1] + 3 * mt * t**2 * c2[1] + t**3 * p3[1]
        pts.append((x, y))
    return pts


def _is_same_pt(a: tuple[float, float], b: tuple[float, float]) -> bool:
    return abs(a[0] - b[0]) < 1e-6 and abs(a[1] - b[1]) < 1e-6


def subpath_to_polygon(subpath: dict[str, Any], *, cubic_steps: int = 8) -> list[tuple[float, float]]:
    """Sample a subpath with anchor/control points into a dense polygon."""
    raw_pts = subpath.get("points") or []
    if not raw_pts:
        return []
    poly: list[tuple[float, float]] = []
    first = raw_pts[0]
    poly.append((float(first["a"][0]), float(first["a"][1])))
    for i in range(1, len(raw_pts)):
        prev = raw_pts[i - 1]
        curr = raw_pts[i]
        p0 = (float(prev["a"][0]), float(prev["a"][1]))
        r0 = (float(prev.get("r", prev["a"])[0]), float(prev.get("r", prev["a"])[1]))
        l1 = (float(curr.get("l", curr["a"])[0]), float(curr.get("l", curr["a"])[1]))
        p1 = (float(curr["a"][0]), float(curr["a"][1]))
        if _is_same_pt(r0, p0) and _is_same_pt(l1, p1):
            poly.append(p1)
        else:
            poly.extend(_sample_cubic(p0, r0, l1, p1, steps=cubic_steps))
    if subpath.get("closed") and len(raw_pts) >= 2:
        prev = raw_pts[-1]
        curr = raw_pts[0]
        p0 = (float(prev["a"][0]), float(prev["a"][1]))
        r0 = (float(prev.get("r", prev["a"])[0]), float(prev.get("r", prev["a"])[1]))
        l1 = (float(curr.get("l", curr["a"])[0]), float(curr.get("l", curr["a"])[1]))
        p1 = (float(curr["a"][0]), float(curr["a"][1]))
        if not (_is_same_pt(r0, p0) and _is_same_pt(l1, p1)):
            poly.extend(_sample_cubic(p0, r0, l1, p1, steps=cubic_steps))
    return poly


def signed_area(poly: list[tuple[float, float]]) -> float:
    """Shoelace signed area. In Y-up coords: >0 is CCW, <0 is CW."""
    n = len(poly)
    if n < 3:
        return 0.0
    total = 0.0
    for i in range(n):
        x1, y1 = poly[i]
        x2, y2 = poly[(i + 1) % n]
        total += x1 * y2 - x2 * y1
    return 0.5 * total


def point_in_polygon(pt: tuple[float, float], poly: list[tuple[float, float]]) -> bool:
    """Ray-casting point-in-polygon check."""
    x, y = pt
    inside = False
    n = len(poly)
    if n < 3:
        return False
    for i in range(n):
        x1, y1 = poly[i]
        x2, y2 = poly[(i + 1) % n]
        if (y1 > y) != (y2 > y):
            denom = y2 - y1
            if abs(denom) > 1e-12:
                x_int = x1 + (y - y1) * (x2 - x1) / denom
                if x < x_int:
                    inside = not inside
    return inside


def reverse_subpath(subpath: dict[str, Any]) -> dict[str, Any]:
    """Reverse a subpath's point ordering while swapping left/right Bezier handles."""
    pts = subpath.get("points") or []
    rev_pts = []
    for p in reversed(pts):
        a = list(p["a"])
        l_h = list(p.get("l", a))
        r_h = list(p.get("r", a))
        rev_pts.append({"a": a, "l": r_h, "r": l_h})
    out = dict(subpath)
    out["points"] = rev_pts
    return out


def normalize_subpaths_winding(
    subpaths: list[dict[str, Any]],
    *,
    y_down_input: bool = True,
) -> list[dict[str, Any]]:
    """Normalize closed subpath winding for Visio Y-up coordinates.

    Even nesting depth (outer contours, islands) -> CCW (area > 0 in Y-up).
    Odd nesting depth (holes) -> CW (area < 0 in Y-up).
    Open subpaths are preserved untouched.
    """
    result = [copy.deepcopy(sp) for sp in subpaths]
    closed_entries: list[tuple[int, list[tuple[float, float]], float]] = []
    for idx, sp in enumerate(result):
        if not sp.get("closed"):
            continue
        poly = subpath_to_polygon(sp)
        if y_down_input:
            poly = [(x, -y) for x, y in poly]
        area = signed_area(poly)
        if abs(area) > 1e-9:
            closed_entries.append((idx, poly, area))

    if not closed_entries:
        return result

    for idx, poly, area in closed_entries:
        # Pick representative vertex
        rep = poly[0]
        depth = 0
        for other_idx, other_poly, other_area in closed_entries:
            if other_idx == idx:
                continue
            if abs(other_area) <= abs(area):
                continue
            if point_in_polygon(rep, other_poly):
                depth += 1
        want_ccw = (depth % 2) == 0
        is_ccw = area > 0
        if want_ccw != is_ccw:
            result[idx] = reverse_subpath(result[idx])
    return result


def normalize_gradient(gradient: dict[str, Any], warnings: list[str], elem_id: str) -> dict[str, Any]:
    """Validate and normalize linear/radial gradient for Visio's <=10 stop limit."""
    if not isinstance(gradient, dict):
        raise ValueError(f"{elem_id}: gradient must be an object")
    if gradient.get("ref"):
        ref = str(gradient["ref"])
        if not ref.startswith("#") or len(ref) < 2:
            raise ValueError(f"{elem_id}: invalid external/broken gradient reference: {ref!r}")
        if not gradient.get("stops"):
            raise ValueError(f"{elem_id}: unresolved gradient reference {ref!r} has no stops")
    kind = str(gradient.get("kind", "linear")).lower()
    if kind not in ("linear", "radial"):
        raise ValueError(f"{elem_id}: unsupported gradient kind {kind!r}")
    raw_stops = gradient.get("stops")
    if not isinstance(raw_stops, list) or len(raw_stops) < 2:
        raise ValueError(f"{elem_id}: gradient requires at least 2 stops")

    parsed: list[tuple[float, str, float]] = []
    for s in raw_stops:
        off = float(s["offset"])
        if not math.isfinite(off):
            raise ValueError(f"{elem_id}: non-finite gradient offset {off!r}")
        col = normalize_hex_color(s.get("color", "#000000"), allow_none=False) or "#000000"
        op = float(s.get("opacity", 1.0))
        if not math.isfinite(op):
            raise ValueError(f"{elem_id}: non-finite gradient opacity {op!r}")
        parsed.append((off, col, max(0.0, min(1.0, op))))
    parsed.sort(key=lambda item: item[0])

    def sample(pos: float) -> tuple[float, str, float]:
        if pos <= parsed[0][0]:
            return (pos, parsed[0][1], parsed[0][2])
        for (o1, c1, a1), (o2, c2, a2) in zip(parsed, parsed[1:]):
            if o1 <= pos <= o2:
                span = o2 - o1
                t = 0.0 if span < 1e-9 else (pos - o1) / span
                return (pos, _lerp_color(c1, c2, t), a1 + (a2 - a1) * t)
        return (pos, parsed[-1][1], parsed[-1][2])

    clamped: list[tuple[float, str, float]] = [item for item in parsed if 0.0 <= item[0] <= 1.0]
    if not clamped or clamped[0][0] > 0.0:
        clamped.insert(0, sample(0.0))
    if clamped[-1][0] < 1.0:
        clamped.append(sample(1.0))

    # Deduplicate exact same offsets keeping endpoints
    deduped: list[tuple[float, str, float]] = []
    for item in clamped:
        if deduped and abs(deduped[-1][0] - item[0]) < 1e-6:
            deduped[-1] = item
        else:
            deduped.append(item)

    full_stops = [
        {"offset": float(fmt_num(o)), "color": c, "opacity": float(fmt_num(a))}
        for o, c, a in deduped
    ]

    if len(deduped) > 10:
        warnings.append(f"{elem_id}: gradient had {len(deduped)} stops; resampled to 10 (Visio limit)")
        # Preserve endpoints and choose 8 evenly-spaced interior stops by max error/uniformity
        chosen = [deduped[0]]
        interior = deduped[1:-1]
        for k in range(1, 9):
            target = k / 9.0
            best = min(interior, key=lambda item: abs(item[0] - target))
            if abs(best[0] - chosen[-1][0]) > 1e-5:
                chosen.append(best)
        chosen.append(deduped[-1])
        deduped = chosen[:10]

    out: dict[str, Any] = {
        "kind": kind,
        "stops": [
            {"offset": float(fmt_num(o)), "color": c, "opacity": float(fmt_num(a))}
            for o, c, a in deduped
        ],
        "full_stops": full_stops,
    }
    if kind == "linear":
        angle = float(gradient.get("angle_deg", 0.0))
        if not math.isfinite(angle):
            raise ValueError(f"{elem_id}: non-finite gradient angle_deg")
        out["angle_deg"] = float(fmt_num(angle))
    else:
        cx = float(gradient.get("cx", 0.5))
        cy = float(gradient.get("cy", 0.5))
        if not (math.isfinite(cx) and math.isfinite(cy)):
            raise ValueError(f"{elem_id}: non-finite radial gradient center ({cx}, {cy})")
        # Visio radial FillGradientDir presets: 1=TL, 2=TR, 3=Center, 4=BL, 5=BR
        presets = {
            1: (0.0, 0.0),
            2: (1.0, 0.0),
            3: (0.5, 0.5),
            4: (0.0, 1.0),
            5: (1.0, 1.0),
        }
        best_dir = min(presets, key=lambda d: (presets[d][0] - cx) ** 2 + (presets[d][1] - cy) ** 2)
        px, py = presets[best_dir]
        if math.hypot(cx - px, cy - py) > 0.08:
            warnings.append(
                f"{elem_id}: radial gradient center ({cx:.2f}, {cy:.2f}) snapped to Visio preset dir={best_dir} ({px},{py})"
            )
        out["visio_dir"] = best_dir
        out["cx"] = px
        out["cy"] = py
        out["raw_cx"] = float(fmt_num(max(0.0, min(1.0, cx))))
        out["raw_cy"] = float(fmt_num(max(0.0, min(1.0, cy))))
    return out


def discover_windows_fonts() -> dict[str, Path]:
    global _FONT_FILE_CACHE
    if _FONT_FILE_CACHE is not None:
        return _FONT_FILE_CACHE
    mapping: dict[str, Path] = {}
    if platform.system() != "Windows":
        _FONT_FILE_CACHE = mapping
        return mapping
    import winreg

    fonts_dir = Path(r"C:\Windows\Fonts")
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
                idx = 0
                while True:
                    try:
                        name, value, _ = winreg.EnumValue(key, idx)
                        idx += 1
                        p = Path(str(value))
                        if not p.is_absolute():
                            p = fonts_dir / p
                        if p.is_file():
                            clean = re.sub(r"\s*\(.*?\)\s*", "", str(name)).strip().lower()
                            mapping.setdefault(clean, p)
                            # Strip common weight suffixes for lookup
                            base = re.sub(r"\s+(regular|bold|italic|bold italic)$", "", clean)
                            mapping.setdefault(base, p)
                    except OSError:
                        break
        except OSError:
            continue
    _FONT_FILE_CACHE = mapping
    return mapping


def resolve_font_family(font_family: str | None, warnings: list[str] | None = None) -> str:
    raw = str(font_family or "Arial").strip()
    if not raw:
        return "Arial"
    fonts = discover_windows_fonts()
    low = raw.lower()
    if not fonts or low in fonts or any(low == k or low in k for k in fonts):
        return raw
    if low in FONT_FALLBACK_MAP:
        mapped = FONT_FALLBACK_MAP[low]
        if warnings is not None:
            warnings.append(f"font fallback: {raw!r} -> {mapped!r}")
        return mapped
    return raw


def estimate_text_width_px(text: str, font_family: str, font_size_px: float, *, safety_margin: float = 1.08) -> float:
    """Estimate single-line text advance width in px using fontTools metrics when available."""
    if not text:
        return font_size_px * 0.5
    fonts = discover_windows_fonts()
    resolved = resolve_font_family(font_family).lower()
    font_path = fonts.get(resolved)
    if font_path and font_path.suffix.lower() in (".ttf", ".otf"):
        key = str(font_path)
        try:
            if key not in _FONT_METRICS_CACHE:
                from fontTools.ttLib import TTFont

                tt = TTFont(str(font_path), fontNumber=0)
                upm = int(tt["head"].unitsPerEm)
                cmap = tt.getBestCmap() or {}
                hmtx = tt["hmtx"].metrics
                widths: dict[int, int] = {}
                for cp, gname in cmap.items():
                    if gname in hmtx:
                        widths[cp] = int(hmtx[gname][0])
                tt.close()
                _FONT_METRICS_CACHE[key] = (upm, widths, int(upm * 0.55))
            upm, widths, fallback_w = _FONT_METRICS_CACHE[key]
            total = sum(widths.get(ord(ch), fallback_w) for ch in text)
            return (total / upm) * font_size_px * safety_margin
        except Exception:
            pass
    # Heuristic fallback distinguishing CJK vs Latin glyphs
    units = 0.0
    for ch in text:
        if ord(ch) > 0x2E80:
            units += 1.02
        elif ch in "ilI1.,;:!|":
            units += 0.32
        elif ch in "mwMW@":
            units += 0.85
        elif ch.isupper():
            units += 0.68
        else:
            units += 0.54
    return max(units, 0.5) * font_size_px * safety_margin


def _element_signature(el: dict[str, Any]) -> str | None:
    """Return canonical signature for adjacent-opaque duplicate culling, or None if non-cullable."""
    style = el.get("style") or {}
    opacity = float(style.get("opacity", 1.0))
    fill_op = float(style.get("fill_opacity", opacity))
    stroke_op = float(style.get("stroke_opacity", opacity))
    if opacity < 0.999 or fill_op < 0.999 or stroke_op < 0.999:
        return None
    if el.get("kind") in ("connector", "aux_vector", "table_grid"):
        return None
    payload = {
        "layer": el.get("layer"),
        "kind": el.get("kind"),
        "shape_type": el.get("shape_type"),
        "bbox": el.get("bbox"),
        "subpaths": el.get("subpaths"),
        "style": style,
        "rotation_deg": el.get("rotation_deg", 0),
        "text_ref": el.get("text_ref"),
    }
    return json.dumps(payload, sort_keys=True, ensure_ascii=False)


def cull_adjacent_opaque_duplicates(elements: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], int]:
    """Collapse only immediately adjacent identical opaque elements, preserving cross-layer/alpha."""
    out: list[dict[str, Any]] = []
    prev_sig: str | None = None
    removed = 0
    for el in elements:
        sig = _element_signature(el)
        if sig is not None and sig == prev_sig:
            removed += 1
            continue
        out.append(el)
        prev_sig = sig
    return out, removed


def normalize_page_dimensions(
    width_px: float,
    height_px: float,
    *,
    page_width_in: float | None = None,
    page_height_in: float | None = None,
    long_edge_in: float = 10.0,
) -> tuple[float, float, float]:
    """Return (page_w_in, page_h_in, scale_in_per_px) preserving exact aspect ratio."""
    if width_px <= 0 or height_px <= 0:
        raise ValueError(f"Canvas dimensions must be positive: {width_px}x{height_px}")
    if page_width_in and page_height_in:
        scale = min(page_width_in / width_px, page_height_in / height_px)
        return float(page_width_in), float(page_height_in), scale
    if page_width_in:
        scale = page_width_in / width_px
        return float(page_width_in), float(height_px * scale), scale
    if page_height_in:
        scale = page_height_in / height_px
        return float(width_px * scale), float(page_height_in), scale
    if width_px >= height_px:
        scale = long_edge_in / width_px
        return float(long_edge_in), float(height_px * scale), scale
    scale = long_edge_in / height_px
    return float(width_px * scale), float(long_edge_in), scale


def normalize_style(style: dict[str, Any], warnings: list[str], elem_id: str) -> dict[str, Any]:
    out = copy.deepcopy(style or {})
    if "fill" in out:
        out["fill"] = normalize_hex_color(out["fill"], allow_none=True)
    if "stroke" in out:
        out["stroke"] = normalize_hex_color(out["stroke"], allow_none=True)
    for k in ("opacity", "fill_opacity", "stroke_opacity"):
        if k in out and out[k] is not None:
            v = float(out[k])
            if not math.isfinite(v):
                raise ValueError(f"{elem_id}: non-finite {k}")
            out[k] = float(fmt_num(max(0.0, min(1.0, v))))
    if out.get("stroke_width") is not None:
        sw = float(out["stroke_width"])
        if not math.isfinite(sw) or sw < 0:
            raise ValueError(f"{elem_id}: invalid stroke_width {sw}")
        out["stroke_width"] = float(fmt_num(sw))
    if out.get("fill_gradient") is not None:
        out["fill_gradient"] = normalize_gradient(out["fill_gradient"], warnings, elem_id)
    if out.get("hatch") is not None and isinstance(out["hatch"], dict):
        h = dict(out["hatch"])
        if "fg" in h:
            h["fg"] = normalize_hex_color(h["fg"], allow_none=False)
        if "bg" in h:
            h["bg"] = normalize_hex_color(h["bg"], allow_none=True)
        for k in ("fg_opacity", "bg_opacity"):
            if k in h and h[k] is not None:
                h[k] = float(fmt_num(max(0.0, min(1.0, float(h[k])))))
        out["hatch"] = h
    if out.get("shadow") is not None and isinstance(out["shadow"], dict):
        sh = dict(out["shadow"])
        if "color" in sh:
            sh["color"] = normalize_hex_color(sh["color"], allow_none=False)
        out["shadow"] = sh
    return out


MATH_GLYPHS = frozenset("≤≥≈≠⊥⌈⌉⌊⌋⊕⊖⊗∈∉⊂⊃∪∩∞√∑∏∫∂∇✓✗✕")
RAW_UNDERSCORE_SUB_RE = re.compile(r"[A-Za-zΔα-ω]_[A-Za-z0-9]{1,4}\b")


def split_math_glyph_runs(runs: list[dict[str, Any]], math_font: str = "Cambria Math") -> list[dict[str, Any]]:
    """Auto-split math operator glyphs and combining-circumflex pairs (e.g. x̂, v̂) into math_font runs
    so Visio/PowerPoint never fall back to wide CJK glyphs while keeping normal text in its requested font.
    """
    out: list[dict[str, Any]] = []
    for run in runs:
        txt = str(run.get("text", ""))
        if not txt:
            out.append(dict(run))
            continue
        cur_is_math: bool | None = None
        buf: list[str] = []
        i = 0
        n = len(txt)
        while i < n:
            ch = txt[i]
            if i + 1 < n and txt[i + 1] in ("\u0302", "\u0303", "\u0304", "\u0305"):
                token = ch + txt[i + 1]
                tok_math = True
                i += 2
            else:
                token = ch
                tok_math = ch in MATH_GLYPHS
                i += 1
            if cur_is_math is None:
                cur_is_math = tok_math
                buf.append(token)
            elif tok_math == cur_is_math:
                buf.append(token)
            else:
                nr = dict(run)
                nr["text"] = "".join(buf)
                if cur_is_math:
                    nr["font_family"] = math_font
                out.append(nr)
                cur_is_math = tok_math
                buf = [token]
        if buf:
            nr = dict(run)
            nr["text"] = "".join(buf)
            if cur_is_math:
                nr["font_family"] = math_font
            out.append(nr)
    return out


def _seg_intersects_rect(
    x1: float, y1: float, x2: float, y2: float,
    rx0: float, ry0: float, rx1: float, ry1: float,
) -> bool:
    """Return True if segment (x1,y1)-(x2,y2) intersects the interior of rectangle [rx0,ry0,rx1,ry1]."""
    if rx0 < x1 < rx1 and ry0 < y1 < ry1:
        return True
    if rx0 < x2 < rx1 and ry0 < y2 < ry1:
        return True
    dist = math.hypot(x2 - x1, y2 - y1)
    steps = max(2, min(64, int(math.ceil(dist / 3.0))))
    for k in range(1, steps):
        t = k / float(steps)
        px = x1 + (x2 - x1) * t
        py = y1 + (y2 - y1) * t
        if rx0 < px < rx1 and ry0 < py < ry1:
            return True
    return False


def detect_text_connector_collisions(
    elements: list[dict[str, Any]],
    text_elements: list[dict[str, Any]],
) -> list[str]:
    """Detect standalone non-opaque-background text bboxes intersected by connector segments."""
    conns: list[tuple[str, list[tuple[float, float]]]] = []

    def _gather(els: list[dict[str, Any]]) -> None:
        for el in els:
            if el.get("kind") == "connector":
                wps = el.get("waypoints") or []
                if len(wps) >= 2:
                    conns.append((str(el.get("id", "?")), [(float(p[0]), float(p[1])) for p in wps]))
            elif el.get("kind") == "group":
                _gather(el.get("children") or [])

    _gather(elements)
    if not conns:
        return []

    hits: list[str] = []
    for te in text_elements:
        binding = te.get("binding") or {}
        if binding.get("mode", "standalone") != "standalone":
            continue
        if (te.get("box_style") or {}).get("fill"):
            continue
        sb = te.get("source_bbox")
        if not sb or len(sb) != 4:
            continue
        bx, by, bw, bh = (float(v) for v in sb)
        if bw <= 2.0 or bh <= 2.0:
            continue
        rx0, ry0, rx1, ry1 = bx + 1.0, by + 1.0, bx + bw - 1.0, by + bh - 1.0
        if rx1 <= rx0 or ry1 <= ry0:
            continue
        tid = str(te.get("id", "?"))
        for cid, pts in conns:
            for i in range(len(pts) - 1):
                if _seg_intersects_rect(pts[i][0], pts[i][1], pts[i + 1][0], pts[i + 1][1], rx0, ry0, rx1, ry1):
                    hits.append(f"TEXT_CONNECTOR_COLLISION: text={tid} overlaps connector={cid}")
                    break
    return hits


def detect_container_truncated_connectors(elements: list[dict[str, Any]]) -> list[str]:
    """Warn when a connector ends on a dashed container boundary while a node lies directly behind it."""
    containers: list[tuple[str, float, float, float, float]] = []
    nodes: list[tuple[str, float, float, float, float]] = []

    def _gather(els: list[dict[str, Any]]) -> None:
        for el in els:
            b = el.get("bbox")
            if b and len(b) == 4:
                x, y, w, h = (float(v) for v in b)
                if el.get("qa_role") == "container" and str((el.get("style") or {}).get("dash", "solid")).lower() in ("dashed", "dash", "short_dash", "fine_dash"):
                    containers.append((str(el.get("id", "?")), x, y, x + w, y + h))
                elif el.get("qa_role") == "node" and el.get("kind") == "shape":
                    nodes.append((str(el.get("id", "?")), x, y, x + w, y + h))
            if el.get("kind") == "group":
                _gather(el.get("children") or [])

    _gather(elements)
    if not containers or not nodes:
        return []

    warns: list[str] = []

    def _check(els: list[dict[str, Any]]) -> None:
        for el in els:
            if el.get("kind") == "connector":
                wps = el.get("waypoints") or []
                if len(wps) >= 2:
                    p_prev, p_end = wps[-2], wps[-1]
                    ex, ey = float(p_end[0]), float(p_end[1])
                    dx, dy = ex - float(p_prev[0]), ey - float(p_prev[1])
                    dlen = math.hypot(dx, dy)
                    if dlen > 1e-3:
                        ux, uy = dx / dlen, dy / dlen
                        on_cont = any(
                            (abs(ex - cx0) <= 5.0 or abs(ex - cx1) <= 5.0) and cy0 - 3 <= ey <= cy1 + 3
                            or (abs(ey - cy0) <= 5.0 or abs(ey - cy1) <= 5.0) and cx0 - 3 <= ex <= cx1 + 3
                            for _cid, cx0, cy0, cx1, cy1 in containers
                        )
                        if on_cont:
                            for nid, nx0, ny0, nx1, ny1 in nodes:
                                for dist in (10.0, 22.0, 34.0, 44.0):
                                    px, py = ex + ux * dist, ey + uy * dist
                                    if nx0 <= px <= nx1 and ny0 <= py <= ny1:
                                        warns.append(f"CONNECTOR_CONTAINER_TRUNCATION: {el.get('id')} stops near container edge ahead of node {nid}")
                                        break
            elif el.get("kind") == "group":
                _check(el.get("children") or [])

    _check(elements)
    return warns


def _normalize_text_runs_and_math(runs: list[dict[str, Any]], warnings: list[str], tid: str) -> list[dict[str, Any]]:
    math_font = resolve_font_family("Cambria Math", warnings)
    for r in runs:
        t = str(r.get("text", ""))
        if RAW_UNDERSCORE_SUB_RE.search(t):
            warnings.append(f"RAW_UNDERSCORE_SUBSCRIPT: {tid} contains {t!r}; prefer script='sub' runs")
    return split_math_glyph_runs(runs, math_font=math_font)


def normalize_text_manifest(manifest: dict[str, Any] | None, warnings: list[str]) -> dict[str, Any] | None:
    if manifest is None:
        return None
    out = copy.deepcopy(manifest)
    ver = str(out.get("schema_version", "2.0"))
    if ver not in ("1.0", "2.0"):
        raise ValueError(f"Unsupported text manifest schema_version: {ver}")
    canvas = out.get("source_canvas") or {}
    cw = float(canvas.get("width", 0))
    ch = float(canvas.get("height", 0))
    if cw <= 0 or ch <= 0:
        raise ValueError("text-manifest source_canvas width/height must be positive")
    out["source_canvas"] = {"width": float(fmt_num(cw)), "height": float(fmt_num(ch))}

    seen_ids: set[str] = set()
    normalized_items = []
    for raw in out.get("text_elements", []):
        tid = str(raw["id"])
        if tid in seen_ids:
            raise ValueError(f"Duplicate text element id: {tid}")
        seen_ids.add(tid)
        item = copy.deepcopy(raw)
        if ver == "1.0" and "runs" not in item:
            item["runs"] = [
                {
                    "text": str(item.get("content", "")),
                    "font_family": resolve_font_family(item.get("font_family", "Arial"), warnings),
                    "font_size_px": float(item.get("font_size", 12)),
                    "fill": normalize_hex_color(item.get("fill", "#000000"), allow_none=False),
                    "bold": str(item.get("font_weight", "")).lower() in ("bold", "600", "700", "800", "900"),
                    "italic": str(item.get("font_style", "")).lower() == "italic",
                    "underline": False,
                    "strikethrough": False,
                    "script": "normal",
                }
            ]
            item.setdefault(
                "anchor",
                {
                    "x": float(item.get("x", 0)),
                    "y": float(item.get("y", 0)),
                    "coordinate_space": item.get("coordinate_space", "pixels"),
                    "h_align": {"middle": "center", "end": "right"}.get(item.get("text_anchor", "start"), "left"),
                    "v_align": "baseline",
                },
            )
            item.setdefault("rotation_deg", float(item.get("rotation", 0)))
            item.setdefault("binding", {"mode": "standalone", "shape_id": None})
        else:
            runs = []
            for r in item.get("runs", []):
                nr = dict(r)
                nr["text"] = str(nr.get("text", ""))
                nr["font_family"] = resolve_font_family(nr.get("font_family", "Arial"), warnings)
                fs = float(nr.get("font_size_px", 12.0))
                if not math.isfinite(fs) or fs <= 0:
                    raise ValueError(f"{tid}: invalid run font_size_px {fs}")
                nr["font_size_px"] = float(fmt_num(fs))
                nr["fill"] = normalize_hex_color(nr.get("fill", "#000000"), allow_none=False)
                nr["bold"] = bool(nr.get("bold", False))
                nr["italic"] = bool(nr.get("italic", False))
                nr["underline"] = bool(nr.get("underline", False))
                nr["strikethrough"] = bool(nr.get("strikethrough", False))
                script = str(nr.get("script", "normal")).lower()
                if script not in ("normal", "sup", "sub"):
                    raise ValueError(f"{tid}: invalid run script {script!r}")
                nr["script"] = script
                runs.append(nr)
            item["runs"] = _normalize_text_runs_and_math(runs, warnings, tid)
        item["rotation_deg"] = float(fmt_num(float(item.get("rotation_deg", 0.0))))
        if item.get("box_style") and item["box_style"].get("fill"):
            item["box_style"]["fill"] = normalize_hex_color(item["box_style"]["fill"], allow_none=True)
        normalized_items.append(item)
    out["schema_version"] = "2.0"
    out["text_elements"] = normalized_items
    return out


def normalize_ir(
    ir: dict[str, Any],
    text_manifest: dict[str, Any] | None = None,
    *,
    page_width_in: float | None = None,
    page_height_in: float | None = None,
    cull_duplicates: bool = True,
) -> dict[str, Any]:
    """Validate and normalize a Hybrid Diagram IR v1.0 dict."""
    warnings: list[str] = []
    out = copy.deepcopy(ir)
    if str(out.get("schema_version", "1.0")) != "1.0":
        raise ValueError(f"Unsupported IR schema_version: {out.get('schema_version')}")

    canvas = out.get("canvas") or {}
    w_px = float(canvas.get("width_px", 0))
    h_px = float(canvas.get("height_px", 0))
    page_w, page_h, scale = normalize_page_dimensions(
        w_px, h_px, page_width_in=page_width_in, page_height_in=page_height_in
    )
    out["canvas"] = {
        **canvas,
        "width_px": float(fmt_num(w_px)),
        "height_px": float(fmt_num(h_px)),
        "page_width_in": float(fmt_num(page_w)),
        "page_height_in": float(fmt_num(page_h)),
        "scale_in_per_px": float(fmt_num(scale)),
    }

    min_extent_px = 1e-4 / scale
    raw_elements = out.get("elements") or []
    ids: set[str] = set()
    normalized_elements: list[dict[str, Any]] = []

    def _element_extent_px(e: dict[str, Any]) -> tuple[float, float, float, float] | None:
        ek = str(e.get("kind", ""))
        if e.get("bbox") and len(e["bbox"]) == 4 and ek != "freeform_path":
            bx, by, bw, bh = (float(v) for v in e["bbox"])
            return (bx, by, bx + bw, by + bh)
        if ek == "freeform_path":
            xs: list[float] = []
            ys: list[float] = []
            for sp in e.get("subpaths") or []:
                for p in sp.get("points") or []:
                    for hkey in ("a", "l", "r"):
                        if hkey in p:
                            xs.append(float(p[hkey][0]))
                            ys.append(float(p[hkey][1]))
            if xs and ys:
                return (min(xs), min(ys), max(xs), max(ys))
        if ek == "connector":
            pts = e.get("waypoints") or []
            if pts:
                xs = [float(p[0]) for p in pts]
                ys = [float(p[1]) for p in pts]
                return (min(xs), min(ys), max(xs), max(ys))
        if ek == "group":
            boxes = [b for ch in (e.get("children") or []) if (b := _element_extent_px(ch)) is not None]
            if boxes:
                return (min(b[0] for b in boxes), min(b[1] for b in boxes), max(b[2] for b in boxes), max(b[3] for b in boxes))
        return None

    def _normalize_element(raw: dict[str, Any], idx: int) -> dict[str, Any]:
        el = copy.deepcopy(raw)
        eid = str(el.get("id", ""))
        if not eid:
            raise ValueError(f"Element at index {idx} is missing id")
        if eid in ids:
            raise ValueError(f"Duplicate element id: {eid}")
        ids.add(eid)

        kind = str(el.get("kind", ""))
        if kind not in VALID_KINDS:
            raise ValueError(f"{eid}: unsupported kind {kind!r}")
        role = str(el.get("qa_role", "component" if kind == "group" else "node"))
        if role not in VALID_QA_ROLES:
            raise ValueError(f"{eid}: invalid qa_role {role!r}")
        origin = str(el.get("origin", "semantic_native"))
        if origin not in VALID_ORIGINS:
            raise ValueError(f"{eid}: invalid origin {origin!r}")
        el["qa_role"] = role
        el["origin"] = origin
        el["z_index"] = int(el.get("z_index", idx))
        el["rotation_deg"] = float(fmt_num(float(el.get("rotation_deg", 0.0))))
        el["style"] = normalize_style(el.get("style") or {}, warnings, eid)

        if kind in ("shape", "container") and el.get("shape_type"):
            if el["shape_type"] not in VALID_SHAPE_TYPES:
                raise ValueError(f"{eid}: unsupported shape_type {el['shape_type']!r}")

        if "bbox" in el and el["bbox"] is not None:
            bx, by, bw, bh = (float(v) for v in el["bbox"])
            if not all(math.isfinite(v) for v in (bx, by, bw, bh)):
                raise ValueError(f"{eid}: non-finite bbox")
            if kind != "connector":
                if bw < min_extent_px:
                    warnings.append(f"{eid}: degenerate width {bw:.4f}px clamped to {min_extent_px:.4f}px")
                    bw = min_extent_px
                if bh < min_extent_px:
                    warnings.append(f"{eid}: degenerate height {bh:.4f}px clamped to {min_extent_px:.4f}px")
                    bh = min_extent_px
            el["bbox"] = [float(fmt_num(v)) for v in (bx, by, bw, bh)]

        if kind == "freeform_path":
            subpaths = el.get("subpaths") or []
            if not subpaths:
                raise ValueError(f"{eid}: freeform_path requires non-empty subpaths")
            for sp in subpaths:
                for p in sp.get("points", []):
                    for handle in ("a", "l", "r"):
                        if handle in p:
                            px, py = float(p[handle][0]), float(p[handle][1])
                            if not (math.isfinite(px) and math.isfinite(py)):
                                raise ValueError(f"{eid}: non-finite subpath point")
                            p[handle] = [float(fmt_num(px)), float(fmt_num(py))]
            norm_sp = normalize_subpaths_winding(subpaths, y_down_input=True)
            has_closed = any(bool(sp.get("closed")) for sp in norm_sp)
            if not has_closed:
                el["style"]["fill"] = None
                el["style"]["fill_gradient"] = None
                el["no_fill"] = True
            else:
                el["no_fill"] = el["style"].get("fill") is None and el["style"].get("fill_gradient") is None and el["style"].get("hatch") is None
            el["subpaths"] = norm_sp

        if kind == "table_grid":
            for cell in el.get("cells", []):
                cid = str(cell.get("id", ""))
                if not cid:
                    raise ValueError(f"{eid}: table cell missing id")
                if cid in ids:
                    raise ValueError(f"Duplicate element/cell id: {cid}")
                ids.add(cid)
                cbx, cby, cbw, cbh = (float(v) for v in cell["bbox"])
                cell["bbox"] = [float(fmt_num(v)) for v in (cbx, cby, max(cbw, min_extent_px), max(cbh, min_extent_px))]
                cell["style"] = normalize_style(cell.get("style") or {}, warnings, cid)

        if kind == "group":
            raw_children = el.get("children") or []
            norm_children = [_normalize_element(ch, cidx) for cidx, ch in enumerate(raw_children)]
            norm_children.sort(key=lambda item: int(item["z_index"]))
            el["children"] = norm_children
            if not el.get("bbox"):
                ext = _element_extent_px(el)
                if ext is not None:
                    ex0, ey0, ex1, ey1 = ext
                    el["bbox"] = [
                        float(fmt_num(ex0)),
                        float(fmt_num(ey0)),
                        float(fmt_num(max(ex1 - ex0, min_extent_px))),
                        float(fmt_num(max(ey1 - ey0, min_extent_px))),
                    ]
                else:
                    el["bbox"] = [0.0, 0.0, float(fmt_num(min_extent_px)), float(fmt_num(min_extent_px))]
            if "name" not in el or not str(el.get("name", "")).strip():
                el["name"] = eid

        return el

    for idx, raw in enumerate(raw_elements):
        normalized_elements.append(_normalize_element(raw, idx))

    def _validate_connectors(elems: list[dict[str, Any]]) -> None:
        for el in elems:
            if el["kind"] == "connector":
                for side in ("source", "target"):
                    end = el.get(side)
                    if isinstance(end, dict) and end.get("shape_id"):
                        ref_id = str(end["shape_id"])
                        if ref_id not in ids:
                            raise ValueError(f"{el['id']}: connector {side} shape_id {ref_id!r} not found")
            elif el["kind"] == "group":
                _validate_connectors(el.get("children") or [])

    _validate_connectors(normalized_elements)

    # Sort back-to-front by z_index (stable)
    normalized_elements.sort(key=lambda item: int(item["z_index"]))

    culled_count = 0
    if cull_duplicates:
        normalized_elements, culled_count = cull_adjacent_opaque_duplicates(normalized_elements)

    out["elements"] = normalized_elements
    if text_manifest is not None:
        norm_tm = normalize_text_manifest(text_manifest, warnings)
        out["normalized_text_manifest"] = norm_tm
        warnings.extend(detect_text_connector_collisions(normalized_elements, norm_tm.get("text_elements", [])))
    warnings.extend(detect_container_truncated_connectors(normalized_elements))
    out["normalization"] = {
        "culled_duplicates": culled_count,
        "warnings": warnings,
    }
    return out


def main() -> int:
    parser = argparse.ArgumentParser(description="Normalize Hybrid Diagram IR v1.0 for Visio compilation.")
    parser.add_argument("--ir", required=True, type=Path)
    parser.add_argument("--text-manifest", type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--page-width", type=float)
    parser.add_argument("--page-height", type=float)
    parser.add_argument("--no-cull", action="store_true")
    args = parser.parse_args()

    ir = json.loads(args.ir.read_text(encoding="utf-8-sig"))
    tm = json.loads(args.text_manifest.read_text(encoding="utf-8-sig")) if args.text_manifest else None
    result = normalize_ir(
        ir,
        tm,
        page_width_in=args.page_width,
        page_height_in=args.page_height,
        cull_duplicates=not args.no_cull,
    )
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(
        json.dumps(
            {
                "ok": True,
                "output": str(args.output.resolve()),
                "element_count": len(result["elements"]),
                "culled_duplicates": result["normalization"]["culled_duplicates"],
                "warning_count": len(result["normalization"]["warnings"]),
            },
            ensure_ascii=False,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
