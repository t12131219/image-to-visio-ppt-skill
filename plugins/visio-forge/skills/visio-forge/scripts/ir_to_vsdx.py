#!/usr/bin/env python3
"""Native Visio (.vsdx) OOXML compiler from Hybrid Diagram IR v1.0 & Text Manifest v2.0.

Key guarantees (verified against Microsoft Visio Office16):
- Injects into clean seed resources/base_template.vsdx
- Zero Theme Ghosting (LineStyle=0, FillStyle=0, TextStyle=0, QuickStyle*Matrix=0)
- Exact 6-decimal formatting, zero scientific notation
- Single-Shape multi-Geometry compound holes (NoFill=0 on all closed outer/hole contours)
- NURBSTo cubic Beziers matching Office16 DrawNURBS syntax (with PolylineTo fallback)
- Zero-rotation 1D connectors with Static Glue & ConFixedCode=2 (fidelity_first) / 1 (editability_first)
- Native FillPattern hatches, <=10-stop FillGradient, shadows
- Rich text (<cp>/<pp>) with superscript/subscript Pos, Strikethru, rotation, 0pt margins
- Optional Word/PPT vector bridge injection for aux_vector elements
- Fast --text-only-rebuild mode reusing normalized IR cache
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
from pathlib import Path
import re
import sys
import tempfile
import zipfile

from lxml import etree

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from normalize_ir import (
    DEFAULT_FONTS,
    estimate_text_width_px,
    fmt_num,
    hex_to_rgb,
    normalize_ir,
)


VISIO_NS = "http://schemas.microsoft.com/office/visio/2012/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_NS = "http://www.w3.org/XML/1998/namespace"
NS_MAP = {None: VISIO_NS, "r": REL_NS}
NS = {"v": VISIO_NS, "r": REL_NS}

DEFAULT_SEED = SCRIPT_DIR.parent / "resources" / "base_template.vsdx"

DASH_PATTERN_MAP = {
    "none": 0,
    "solid": 1,
    "dashed": 2,
    "dash": 2,
    "dotted": 10,
    "dot": 10,
    "sparse_dot": 3,
    "dashdot": 4,
    "dash_dot": 4,
    "long_dash": 16,
    "short_dash": 9,
    "fine_dash": 23,
}

ARROW_MAP = {
    "none": 0,
    "filled_triangle": 4,
    "triangle": 4,
    "filled_arrow": 13,
    "arrow": 13,
    "standard": 13,
    "stealth": 5,
    "dot": 10,
    "circle": 10,
    "open_triangle": 16,
    "open_circle": 20,
}

HATCH_PATTERN_MAP = {
    "diagonal_up": 2,
    "diagonal_down": 3,
    "diagonal_cross": 5,
    "cross": 4,
    "horizontal": 22,
    "vertical": 23,
    "grid": 5,
    "dots": 17,
}


def _el(tag: str, attrib: dict[str, str] | None = None, text: str | None = None) -> etree._Element:
    node = etree.Element(f"{{{VISIO_NS}}}{tag}", attrib or {})
    if text is not None:
        node.text = text
    return node


def _cell(parent: etree._Element, name: str, value: str, *, formula: str | None = None, unit: str | None = None) -> etree._Element:
    attrs = {"N": name, "V": value}
    if unit:
        attrs["U"] = unit
    if formula is not None:
        attrs["F"] = formula
    c = _el("Cell", attrs)
    parent.append(c)
    return c


def _rgb_formula(hex_color: str) -> str:
    r, g, b = hex_to_rgb(hex_color)
    return f"RGB({r},{g},{b})"


def _add_user_section(parent: etree._Element, entries: dict[str, tuple[str, bool]]) -> None:
    """Attach <Section N='User'>. entries maps row_name -> (value_str, is_string)."""
    if not entries:
        return
    sec = _el("Section", {"N": "User"})
    for name, (val, is_str) in entries.items():
        row = _el("Row", {"N": name})
        if is_str:
            escaped = str(val).replace('"', '""')
            _cell(row, "Value", str(val), formula=f'"{escaped}"', unit="STR")
        else:
            sval = fmt_num(float(val))
            _cell(row, "Value", sval, formula=sval)
        sec.append(row)
    parent.append(sec)


def _new_shape_base(
    shape_id: int,
    name: str,
    pin_x: float,
    pin_y: float,
    width: float,
    height: float,
    *,
    angle_rad: float = 0.0,
    shape_type: str = "Shape",
    layer_ix: int | None = None,
) -> etree._Element:
    shape = _el(
        "Shape",
        {
            "ID": str(shape_id),
            "NameU": name,
            "IsCustomNameU": "1",
            "Name": name,
            "IsCustomName": "1",
            "Type": shape_type,
            "LineStyle": "0",
            "FillStyle": "0",
            "TextStyle": "0",
        },
    )
    _cell(shape, "PinX", fmt_num(pin_x))
    _cell(shape, "PinY", fmt_num(pin_y))
    _cell(shape, "Width", fmt_num(width))
    _cell(shape, "Height", fmt_num(height))
    _cell(shape, "LocPinX", fmt_num(width * 0.5), formula="Width*0.5")
    _cell(shape, "LocPinY", fmt_num(height * 0.5), formula="Height*0.5")
    _cell(shape, "Angle", fmt_num(angle_rad), unit="RAD")
    _cell(shape, "FlipX", "0")
    _cell(shape, "FlipY", "0")
    _cell(shape, "ResizeMode", "0")
    # Kill Office16 QuickStyle theme ghosting
    for q in (
        "QuickStyleFillMatrix",
        "QuickStyleLineMatrix",
        "QuickStyleShadowMatrix",
        "QuickStyleEffectsMatrix",
        "QuickStyleFontMatrix",
    ):
        _cell(shape, q, "0")
    if layer_ix is not None:
        _cell(shape, "LayerMember", str(layer_ix))
    return shape


def _apply_style_cells(shape: etree._Element, style: dict, scale_in_per_px: float, *, force_no_fill: bool = False) -> None:
    opacity = float(style.get("opacity", 1.0))
    fill_hex = style.get("fill")
    fill_op = float(style.get("fill_opacity", opacity))
    grad = style.get("fill_gradient")
    hatch = style.get("hatch")

    if force_no_fill:
        _cell(shape, "FillPattern", "0")
    elif hatch and isinstance(hatch, dict):
        pat_raw = hatch.get("pattern", "diagonal_up")
        pat = int(pat_raw) if isinstance(pat_raw, int) else HATCH_PATTERN_MAP.get(str(pat_raw).lower(), 2)
        fg = hatch.get("fg", "#1464B4")
        bg = hatch.get("bg")
        fg_op = float(hatch.get("fg_opacity", opacity))
        bg_op = float(hatch.get("bg_opacity", 0.0 if bg is None else opacity))
        _cell(shape, "FillPattern", str(pat))
        _cell(shape, "FillForegnd", fg, formula=_rgb_formula(fg))
        _cell(shape, "FillForegndTrans", fmt_num(1.0 - fg_op))
        if bg is not None:
            _cell(shape, "FillBkgnd", bg, formula=_rgb_formula(bg))
            _cell(shape, "FillBkgndTrans", fmt_num(1.0 - bg_op))
        else:
            _cell(shape, "FillBkgnd", "#FFFFFF", formula="RGB(255,255,255)")
            _cell(shape, "FillBkgndTrans", "1")
    elif grad and isinstance(grad, dict):
        stops = grad["stops"]
        _cell(shape, "FillPattern", "1")
        _cell(shape, "FillGradientEnabled", "1")
        _cell(shape, "FillForegnd", stops[0]["color"], formula=_rgb_formula(stops[0]["color"]))
        _cell(shape, "FillBkgnd", stops[-1]["color"], formula=_rgb_formula(stops[-1]["color"]))
        _cell(shape, "FillForegndTrans", fmt_num(1.0 - float(stops[0].get("opacity", 1.0)) * opacity))
        if grad["kind"] == "linear":
            _cell(shape, "FillGradientDir", "0")
            ang_rad = math.radians(float(grad.get("angle_deg", 0.0)))
            _cell(shape, "FillGradientAngle", fmt_num(ang_rad), unit="DEG")
        else:
            _cell(shape, "FillGradientDir", str(int(grad.get("visio_dir", 3))))
        gsec = _el("Section", {"N": "FillGradient"})
        for idx, s in enumerate(stops[:10]):
            row = _el("Row", {"IX": str(idx)})
            _cell(row, "GradientStopColor", s["color"], formula=_rgb_formula(s["color"]))
            _cell(row, "GradientStopColorTrans", fmt_num(1.0 - float(s.get("opacity", 1.0)) * opacity))
            _cell(row, "GradientStopPosition", fmt_num(float(s["offset"])))
            gsec.append(row)
        shape.append(gsec)
    elif fill_hex is not None:
        _cell(shape, "FillPattern", "1")
        _cell(shape, "FillForegnd", fill_hex, formula=_rgb_formula(fill_hex))
        _cell(shape, "FillForegndTrans", fmt_num(1.0 - fill_op))
        _cell(shape, "FillBkgnd", fill_hex, formula=_rgb_formula(fill_hex))
        _cell(shape, "FillBkgndTrans", fmt_num(1.0 - fill_op))
    else:
        _cell(shape, "FillPattern", "0")

    # Stroke
    stroke_hex = style.get("stroke")
    stroke_op = float(style.get("stroke_opacity", opacity))
    stroke_w_px = float(style.get("stroke_width", 0.0 if stroke_hex is None else 1.5))
    dash = style.get("dash", "solid")
    if stroke_hex is not None and stroke_w_px > 0 and dash != "none":
        pat = int(dash) if isinstance(dash, int) else DASH_PATTERN_MAP.get(str(dash).lower(), 1)
        _cell(shape, "LinePattern", str(pat))
        _cell(shape, "LineColor", stroke_hex, formula=_rgb_formula(stroke_hex))
        _cell(shape, "LineColorTrans", fmt_num(1.0 - stroke_op))
        lw_in = max(0.002, stroke_w_px * scale_in_per_px)
        _cell(shape, "LineWeight", fmt_num(lw_in), unit="PT")
    else:
        _cell(shape, "LinePattern", "0")

    # Arrows
    for key, cell_name in (("begin_arrow", "BeginArrow"), ("end_arrow", "EndArrow")):
        arr = style.get(key)
        if arr:
            code = int(arr) if isinstance(arr, int) else ARROW_MAP.get(str(arr).lower(), 0)
            if code:
                _cell(shape, cell_name, str(code))
                sz = int(style.get(f"{key}_size", 2))
                _cell(shape, f"{cell_name}Size", str(max(0, min(6, sz))))

    # Shadow
    shadow = style.get("shadow")
    if shadow and isinstance(shadow, dict):
        _cell(shape, "ShdwPattern", "1")
        sc = shadow.get("color", "#000000")
        _cell(shape, "ShdwForegnd", sc, formula=_rgb_formula(sc))
        _cell(shape, "ShdwForegndTrans", fmt_num(1.0 - float(shadow.get("opacity", 0.25))))
        ox = float(shadow.get("offset_x_px", 3.0)) * scale_in_per_px
        oy = -float(shadow.get("offset_y_px", 3.0)) * scale_in_per_px
        _cell(shape, "ShdwOffsetX", fmt_num(ox), unit="IN")
        _cell(shape, "ShdwOffsetY", fmt_num(oy), unit="IN")
    else:
        _cell(shape, "ShdwPattern", "0")


def _geom_section(ix: int, *, no_fill: bool, no_line: bool = False) -> etree._Element:
    sec = _el("Section", {"N": "Geometry", "IX": str(ix)})
    _cell(sec, "NoFill", "1" if no_fill else "0")
    _cell(sec, "NoLine", "1" if no_line else "0")
    _cell(sec, "NoShow", "0")
    _cell(sec, "NoSnap", "0")
    _cell(sec, "NoQuickDrag", "0")
    return sec


def _row_xy(sec: etree._Element, row_type: str, ix: int, x: float, y: float, w: float, h: float, *, use_formula: bool = True) -> None:
    row = _el("Row", {"T": row_type, "IX": str(ix)})
    fx = f"Width*{fmt_num(x / w)}" if (use_formula and w > 0) else None
    fy = f"Height*{fmt_num(y / h)}" if (use_formula and h > 0) else None
    _cell(row, "X", fmt_num(x), formula=fx)
    _cell(row, "Y", fmt_num(y), formula=fy)
    sec.append(row)


def _row_nurbs(
    sec: etree._Element,
    ix: int,
    c1: tuple[float, float],
    c2: tuple[float, float],
    p3: tuple[float, float],
    w: float,
    h: float,
) -> None:
    """Emit authoritative Office16 cubic Bezier NURBSTo row (verified via DrawNURBS probe)."""
    u1, v1 = c1[0] / w, c1[1] / h
    u2, v2 = c2[0] / w, c2[1] / h
    u3, v3 = p3[0] / w, p3[1] / h
    nurbs_formula = f"NURBS(1,3,0,0,{fmt_num(u1)},{fmt_num(v1)},0,1,{fmt_num(u2)},{fmt_num(v2)},0,1)"
    row = _el("Row", {"T": "NURBSTo", "IX": str(ix)})
    _cell(row, "X", fmt_num(p3[0]), formula=f"Width*{fmt_num(u3)}")
    _cell(row, "Y", fmt_num(p3[1]), formula=f"Height*{fmt_num(v3)}")
    _cell(row, "A", "0")
    _cell(row, "B", "1")
    _cell(row, "C", "0")
    _cell(row, "D", "1")
    _cell(row, "E", nurbs_formula, formula=nurbs_formula, unit="NURBS")
    sec.append(row)


def _sample_cubic_local(
    p0: tuple[float, float],
    c1: tuple[float, float],
    c2: tuple[float, float],
    p3: tuple[float, float],
    tol_in: float = 0.002,
) -> list[tuple[float, float]]:
    # Choose steps conservatively from control polygon length
    poly_len = (
        math.hypot(c1[0] - p0[0], c1[1] - p0[1])
        + math.hypot(c2[0] - c1[0], c2[1] - c1[1])
        + math.hypot(p3[0] - c2[0], p3[1] - c2[1])
    )
    steps = max(4, min(32, int(math.ceil(poly_len / max(tol_in * 10.0, 0.02)))))
    pts = []
    for i in range(1, steps + 1):
        t = i / steps
        mt = 1.0 - t
        pts.append(
            (
                mt**3 * p0[0] + 3 * mt**2 * t * c1[0] + 3 * mt * t**2 * c2[0] + t**3 * p3[0],
                mt**3 * p0[1] + 3 * mt**2 * t * c1[1] + 3 * mt * t**2 * c2[1] + t**3 * p3[1],
            )
        )
    return pts


def _add_rect_geom(shape: etree._Element, w: float, h: float, *, no_fill: bool = False, rounding_in: float = 0.0) -> None:
    if rounding_in > 0:
        _cell(shape, "Rounding", fmt_num(rounding_in), unit="IN")
    sec = _geom_section(0, no_fill=no_fill)
    _row_xy(sec, "MoveTo", 1, 0, 0, w, h)
    _row_xy(sec, "LineTo", 2, w, 0, w, h)
    _row_xy(sec, "LineTo", 3, w, h, w, h)
    _row_xy(sec, "LineTo", 4, 0, h, w, h)
    _row_xy(sec, "LineTo", 5, 0, 0, w, h)
    shape.append(sec)


def _add_polygon_geom(shape: etree._Element, pts_rel: list[tuple[float, float]], w: float, h: float, *, closed: bool = True, no_fill: bool = False) -> None:
    sec = _geom_section(0, no_fill=no_fill or (not closed))
    x0, y0 = pts_rel[0][0] * w, pts_rel[0][1] * h
    _row_xy(sec, "MoveTo", 1, x0, y0, w, h)
    ix = 2
    for rx, ry in pts_rel[1:]:
        _row_xy(sec, "LineTo", ix, rx * w, ry * h, w, h)
        ix += 1
    if closed:
        _row_xy(sec, "LineTo", ix, x0, y0, w, h)
    shape.append(sec)


def _add_ellipse_geom(shape: etree._Element, w: float, h: float, *, no_fill: bool = False) -> None:
    sec = _geom_section(0, no_fill=no_fill)
    row = _el("Row", {"T": "Ellipse", "IX": "1"})
    _cell(row, "X", fmt_num(w * 0.5), formula="Width*0.5")
    _cell(row, "Y", fmt_num(h * 0.5), formula="Height*0.5")
    _cell(row, "A", fmt_num(w), formula="Width*1", unit="DL")
    _cell(row, "B", fmt_num(h * 0.5), formula="Height*0.5", unit="DL")
    _cell(row, "C", fmt_num(w * 0.5), formula="Width*0.5", unit="DL")
    _cell(row, "D", fmt_num(h), formula="Height*1", unit="DL")
    sec.append(row)
    shape.append(sec)


def _add_curly_brace_geom(shape: etree._Element, w: float, h: float, orientation: str = "top") -> None:
    """Open 4-segment symmetric cubic Bezier curly brace (NoFill=1)."""
    k = 0.552285
    # Define in normalized coordinates [0,1]x[0,1] for orientation='top' (tip pointing up y=1)
    def map_pt(u: float, v: float) -> tuple[float, float]:
        if orientation == "bottom":
            return u * w, (1.0 - v) * h
        if orientation == "left":
            return (1.0 - v) * w, u * h
        if orientation == "right":
            return v * w, u * h
        return u * w, v * h

    r = 0.25
    segs = [
        ((0.0, 0.0), (0.0, 0.5 * k), (0.5 * r * (1 - k), 0.5), (r * 0.5, 0.5)),
        ((r * 0.5, 0.5), (0.5 - r * 0.5 * (1 - k), 0.5), (0.5, 0.5 + 0.5 * k), (0.5, 1.0)),
        ((0.5, 1.0), (0.5, 0.5 + 0.5 * k), (0.5 + r * 0.5 * (1 - k), 0.5), (1.0 - r * 0.5, 0.5)),
        ((1.0 - r * 0.5, 0.5), (1.0 - 0.5 * r * (1 - k), 0.5), (1.0, 0.5 * k), (1.0, 0.0)),
    ]
    sec = _geom_section(0, no_fill=True)
    p0 = map_pt(*segs[0][0])
    _row_xy(sec, "MoveTo", 1, p0[0], p0[1], w, h)
    for idx, (_s0, c1, c2, p3) in enumerate(segs, start=2):
        _row_nurbs(sec, idx, map_pt(*c1), map_pt(*c2), map_pt(*p3), w, h)
    shape.append(sec)


def _add_connection_points(shape: etree._Element, width: float, height: float) -> dict[str, tuple[int, float, float]]:
    """Add 4 standard cardinal connection points (left, right, top, bottom).

    Returns map port_name -> (1-based Connection row index, local_x_in, local_y_in).
    """
    ports = [
        ("left", 0.0, 0.5),
        ("right", 1.0, 0.5),
        ("top", 0.5, 1.0),
        ("bottom", 0.5, 0.0),
    ]
    sec = _el("Section", {"N": "Connection"})
    mapping: dict[str, tuple[int, float, float]] = {}
    for ix, (pname, u, v) in enumerate(ports):
        row = _el("Row", {"T": "Connection", "IX": str(ix)})
        lx, ly = width * u, height * v
        _cell(row, "X", fmt_num(lx), formula=f"Width*{fmt_num(u)}")
        _cell(row, "Y", fmt_num(ly), formula=f"Height*{fmt_num(v)}")
        _cell(row, "DirX", "0")
        _cell(row, "DirY", "0")
        _cell(row, "Type", "0")
        _cell(row, "AutoGen", "0")
        _cell(row, "Prompt", "", formula="No Formula")
        sec.append(row)
        mapping[pname] = (ix + 1, lx, ly)
    shape.append(sec)
    return mapping


def _attach_rich_text(shape: etree._Element, text_item: dict, scale_in_per_px: float, *, zero_margins: bool = False, box_w_in: float | None = None, box_h_in: float | None = None) -> None:
    """Populate Character, Paragraph, text block cells, and <Text> with <cp>/<pp> indices."""
    runs = text_item.get("runs") or []
    if not runs:
        return
    if zero_margins:
        for m in ("LeftMargin", "RightMargin", "TopMargin", "BottomMargin"):
            _cell(shape, m, "0", unit="PT")
    anchor = text_item.get("anchor") or {}
    h_align = {"left": "0", "start": "0", "center": "1", "middle": "1", "right": "2", "end": "2"}.get(
        str(anchor.get("h_align", "center")).lower(), "1"
    )
    v_align = {"top": "0", "middle": "1", "center": "1", "bottom": "2"}.get(
        str(anchor.get("v_align", "middle")).lower(), "1"
    )
    _cell(shape, "VerticalAlign", v_align)

    if box_w_in is not None and box_h_in is not None:
        _cell(shape, "TxtPinX", fmt_num(box_w_in * 0.5), formula="Width*0.5")
        _cell(shape, "TxtPinY", fmt_num(box_h_in * 0.5), formula="Height*0.5")
        _cell(shape, "TxtWidth", fmt_num(box_w_in), formula="Width*1")
        _cell(shape, "TxtHeight", fmt_num(box_h_in), formula="Height*1")
        _cell(shape, "TxtLocPinX", fmt_num(box_w_in * 0.5), formula="TxtWidth*0.5")
        _cell(shape, "TxtLocPinY", fmt_num(box_h_in * 0.5), formula="TxtHeight*0.5")
        _cell(shape, "TxtAngle", "0")

    char_sec = _el("Section", {"N": "Character"})
    text_el = _el("Text", {f"{{{XML_NS}}}space": "preserve"})
    para_sec = _el("Section", {"N": "Paragraph"})
    prow = _el("Row", {"IX": "0"})
    _cell(prow, "HorzAlign", h_align)
    lh = float(text_item.get("line_height", 1.15))
    _cell(prow, "SpLine", fmt_num(-lh))
    para_sec.append(prow)

    # First paragraph marker
    text_el.append(_el("pp", {"IX": "0"}))
    last_tail_node = text_el[-1]

    _cjk_re = re.compile(r"[\u3400-\u9FFF\uF900-\uFAFF\u3000-\u303F\uFF00-\uFFEF]")
    for ix, run in enumerate(runs):
        crow = _el("Row", {"IX": str(ix)})
        r_text = str(run.get("text", ""))
        has_cjk = bool(_cjk_re.search(r_text))
        font_name = str(run.get("font_family", "Arial")).replace('"', '""')
        _cell(crow, "Font", font_name, formula=f'FONT("{font_name}")')
        if not has_cjk:
            # Prevent Windows Visio GDI+ from falling back to full-width SimSun for Greek/prime/±/math!
            _cell(crow, "LangID", "1033")
            _cell(crow, "AsianFont", font_name, formula=f'FONT("{font_name}")')
        else:
            _cell(crow, "LangID", "2052")
        fs_pt = max(4.0, float(run.get("font_size_px", 12.0)) * scale_in_per_px * 72.0)
        _cell(crow, "Size", fmt_num(fs_pt / 72.0), unit="PT")
        col = str(run.get("fill", "#000000"))
        _cell(crow, "Color", col, formula=_rgb_formula(col))
        _cell(crow, "ColorTrans", fmt_num(1.0 - float(run.get("opacity", 1.0))))
        style_mask = 0
        if run.get("bold"):
            style_mask |= 1
        if run.get("italic"):
            style_mask |= 2
        if run.get("underline"):
            style_mask |= 4
        _cell(crow, "Style", str(style_mask))
        _cell(crow, "FontScale", "1")  # Required on IX>=1 rows; Visio defaults IX>=1 to 0!
        _cell(crow, "Letterspace", "0", unit="PT")
        _cell(crow, "Strikethru", "1" if run.get("strikethrough") else "0")
        pos_map = {"normal": "0", "sup": "1", "sub": "2"}
        _cell(crow, "Pos", pos_map.get(str(run.get("script", "normal")).lower(), "0"))
        char_sec.append(crow)

        cp = _el("cp", {"IX": str(ix)})
        cp.tail = str(run.get("text", ""))
        text_el.append(cp)
        last_tail_node = cp

    _ = last_tail_node
    shape.append(char_sec)
    shape.append(para_sec)
    shape.append(text_el)


def _update_face_names(doc_root: etree._Element, font_names: list[str]) -> None:
    fn_node = doc_root.find("v:FaceNames", namespaces=NS)
    if fn_node is None:
        fn_node = _el("FaceNames")
        doc_root.insert(0, fn_node)
    existing = {el.get("NameU", "").lower() for el in fn_node.findall("v:FaceName", namespaces=NS)}
    for fname in font_names:
        if fname.lower() not in existing:
            fn_node.append(_el("FaceName", {"NameU": fname}))
            existing.add(fname.lower())


def compile_ir_to_vsdx(
    ir: dict,
    text_manifest: dict | None,
    output_vsdx: Path,
    *,
    profile: str = "fidelity_first",
    seed_vsdx: Path = DEFAULT_SEED,
    page_width_in: float | None = None,
    page_height_in: float | None = None,
    polyline_fallback: bool = False,
    ir_cache_out: Path | None = None,
    word_app=None,
    ppt_app=None,
    visio_app=None,
) -> dict:
    """Compile normalized IR + text manifest v2 into a valid Office16 .vsdx file."""
    if profile not in ("fidelity_first", "editability_first"):
        raise ValueError(f"Unsupported profile: {profile!r}")
    if not seed_vsdx.is_file():
        raise FileNotFoundError(f"Seed template not found: {seed_vsdx}")

    norm = normalize_ir(ir, text_manifest, page_width_in=page_width_in, page_height_in=page_height_in)
    if ir_cache_out is not None:
        ir_cache_out.parent.mkdir(parents=True, exist_ok=True)
        ir_cache_out.write_text(json.dumps(norm, ensure_ascii=False, indent=2), encoding="utf-8")

    canvas = norm["canvas"]
    w_px = float(canvas["width_px"])
    h_px = float(canvas["height_px"])
    page_w = float(canvas["page_width_in"])
    page_h = float(canvas["page_height_in"])
    scale = float(canvas["scale_in_per_px"])

    norm_tm = norm.get("normalized_text_manifest")
    tm_sha = ""
    if norm_tm:
        tm_sha = hashlib.sha256(json.dumps(norm_tm, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()[:16]

    # Index text elements by id and binding
    texts_by_id: dict[str, dict] = {}
    standalone_texts: list[dict] = []
    if norm_tm:
        for item in norm_tm.get("text_elements", []):
            texts_by_id[str(item["id"])] = item
            bmode = str((item.get("binding") or {}).get("mode", "standalone"))
            if bmode != "shape_interior":
                standalone_texts.append(item)

    # Layer index mapping
    layers_list = norm.get("layers") or [
        {"id": "layer-bg", "name": "Background"},
        {"id": "layer-curves", "name": "Curves"},
        {"id": "layer-shapes", "name": "Shapes"},
        {"id": "layer-connectors", "name": "Connectors"},
        {"id": "layer-annotations", "name": "Annotations"},
    ]
    layer_ix_map = {str(l["id"]): idx for idx, l in enumerate(layers_list)}

    with zipfile.ZipFile(seed_vsdx, "r") as zin:
        package_files = {name: zin.read(name) for name in zin.namelist()}

    # Collect fonts used
    fonts_used = list(DEFAULT_FONTS)
    if norm_tm:
        for t in norm_tm.get("text_elements", []):
            for r in t.get("runs", []):
                ff = r.get("font_family")
                if ff and ff not in fonts_used:
                    fonts_used.append(ff)

    # Update document.xml FaceNames
    doc_root = etree.fromstring(package_files["visio/document.xml"])
    _update_face_names(doc_root, fonts_used)
    package_files["visio/document.xml"] = etree.tostring(doc_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    # Build PageSheet helper values
    def _configure_pagesheet(ps: etree._Element) -> None:
        for name, val, unit in (
            ("PageWidth", fmt_num(page_w), "IN"),
            ("PageHeight", fmt_num(page_h), "IN"),
            ("PageScale", "1", "IN"),
            ("DrawingScale", "1", "IN"),
        ):
            existing = ps.find(f"v:Cell[@N='{name}']", namespaces=NS)
            if existing is not None:
                existing.set("V", val)
                existing.set("U", unit)
            else:
                _cell(ps, name, val, unit=unit)
        # Replace/append Layer section
        old_layer = ps.find("v:Section[@N='Layer']", namespaces=NS)
        if old_layer is not None:
            ps.remove(old_layer)
        lsec = _el("Section", {"N": "Layer"})
        for idx, l in enumerate(layers_list):
            row = _el("Row", {"IX": str(idx)})
            _cell(row, "Name", str(l.get("name", l["id"])))
            _cell(row, "NameUniv", str(l["id"]))
            _cell(row, "Color", "255")  # visLayerColorNone: do not override shape colors to black
            _cell(row, "Status", "0")
            _cell(row, "Visible", "1")
            _cell(row, "Print", "1")
            _cell(row, "Active", "0")
            _cell(row, "Lock", "0")
            _cell(row, "Snap", "1")
            _cell(row, "Glue", "1")
            _cell(row, "ColorTrans", "0")
            lsec.append(row)
        ps.append(lsec)
        old_user = ps.find("v:Section[@N='User']", namespaces=NS)
        if old_user is not None:
            ps.remove(old_user)
        _add_user_section(
            ps,
            {
                "SourceWidthPx": (str(w_px), False),
                "SourceHeightPx": (str(h_px), False),
                "ScalePxPerInch": (str(1.0 / scale), False),
                "TextManifestSha256": (tm_sha, True),
                "QA_RouteMode": (str(norm.get("mode", "semantic")), True),
                "QA_Profile": (profile, True),
            },
        )

    pages_root = etree.fromstring(package_files["visio/pages/pages.xml"])
    page_ps = pages_root.find(".//v:Page/v:PageSheet", namespaces=NS)
    if page_ps is not None:
        _configure_pagesheet(page_ps)
    package_files["visio/pages/pages.xml"] = etree.tostring(pages_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    # Build fresh page1.xml
    page_root = etree.Element(f"{{{VISIO_NS}}}PageContents", nsmap=NS_MAP)
    shapes_container = _el("Shapes")
    connects_container = _el("Connects")
    page_root.append(shapes_container)

    next_id = 1
    def alloc_id() -> int:
        nonlocal next_id
        sid = next_id
        next_id += 1
        return sid

    # First pass: emit non-connector shapes & record connection anchors for connectors
    shape_id_map: dict[str, int] = {}
    shape_ports_map: dict[str, dict[str, tuple[int, float, float]]] = {}
    shape_geom_map: dict[str, tuple[float, float, float, float]] = {}  # (pin_x, pin_y, w, h)
    connectors_to_emit: list[dict] = []
    aux_elements: list[dict] = []
    ordered_shapes: list[tuple[int, int, etree._Element]] = []
    emit_seq = 0

    def queue_shape(z_val: int, shape_el: etree._Element) -> None:
        nonlocal emit_seq
        ordered_shapes.append((int(z_val), emit_seq, shape_el))
        emit_seq += 1

    def px_bbox_to_visio(bbox: list[float]) -> tuple[float, float, float, float]:
        bx, by, bw, bh = (float(v) for v in bbox)
        w = max(bw * scale, 1e-4)
        h = max(bh * scale, 1e-4)
        px = (bx + bw * 0.5) * scale
        py = page_h - (by + bh * 0.5) * scale
        return px, py, w, h

    # Determine which shapes are referenced by connectors
    referenced_by_conn: set[str] = set()
    for el in norm["elements"]:
        if el["kind"] == "connector":
            for side in ("source", "target"):
                end = el.get(side)
                if isinstance(end, dict) and end.get("shape_id"):
                    referenced_by_conn.add(str(end["shape_id"]))

    # Pre-index standalone texts attached to a group_id so they move with their parent group
    grouped_standalone_texts: dict[str, list[dict]] = {}
    root_standalone_texts: list[dict] = []
    for _ti in standalone_texts:
        _gid = _ti.get("group_id")
        if _gid:
            grouped_standalone_texts.setdefault(str(_gid), []).append(_ti)
        else:
            root_standalone_texts.append(_ti)

    def _emit_vsdx_standalone_text_into(t_item: dict, parent_shapes: etree._Element, off_x: float = 0.0, off_y: float = 0.0) -> None:
        tid = str(t_item["id"])
        runs = t_item.get("runs") or []
        if not runs:
            return
        full_text = "".join(str(r.get("text", "")) for r in runs)
        lines = full_text.splitlines() or [""]
        max_fs_px = max(float(r.get("font_size_px", 12.0)) for r in runs)
        if len(lines) == 1:
            sum_w = 0.0
            for r in runs:
                rtxt = str(r.get("text", ""))
                rfnt = str(r.get("font_family", "Arial"))
                rfs = float(r.get("font_size_px", max_fs_px))
                sum_w += estimate_text_width_px(rtxt, rfnt, rfs, safety_margin=1.22)
            if len(full_text) <= 12:
                sum_w += 6.0
            est_w_px = max(sum_w, 8.0)
        else:
            primary_font = str(runs[0].get("font_family", "Arial"))
            est_w_px = max(estimate_text_width_px(ln, primary_font, max_fs_px, safety_margin=1.12) for ln in lines)
        est_h_px = max_fs_px * float(t_item.get("line_height", 1.25)) * len(lines)
        rot_deg = float(t_item.get("rotation_deg", 0.0))
        angle_rad = -math.radians(rot_deg)
        src_bbox = t_item.get("source_bbox")
        anchor = t_item.get("anchor") or {}
        if src_bbox and len(src_bbox) == 4:
            sbx, sby, sbw, sbh = (float(v) for v in src_bbox)
            h_al = str(anchor.get("h_align", "left")).lower()
            v_al = str(anchor.get("v_align", "middle")).lower()
            box_w_px = min(max(sbw * 1.04, est_w_px), float(w_px))
            box_h_px = min(max(sbh * 1.04, est_h_px), float(h_px))
            if h_al in ("left", "start"):
                cx_px = sbx + box_w_px * 0.5
            elif h_al in ("right", "end"):
                cx_px = (sbx + sbw) - box_w_px * 0.5
            else:
                cx_px = sbx + sbw * 0.5
            if v_al == "top":
                cy_px = sby + box_h_px * 0.5
            elif v_al == "bottom":
                cy_px = (sby + sbh) - box_h_px * 0.5
            else:
                cy_px = sby + sbh * 0.5
            c_abs = abs(math.cos(angle_rad))
            s_abs = abs(math.sin(angle_rad))
            half_x = 0.5 * (c_abs * box_w_px + s_abs * box_h_px)
            half_y = 0.5 * (s_abs * box_w_px + c_abs * box_h_px)
            if half_x * 2.0 <= float(w_px):
                cx_px = max(half_x, min(float(w_px) - half_x, cx_px))
            if half_y * 2.0 <= float(h_px):
                cy_px = max(half_y, min(float(h_px) - half_y, cy_px))
        else:
            ax = float(anchor.get("x", 0.0))
            ay = float(anchor.get("y", 0.0))
            box_w_px, box_h_px = est_w_px, est_h_px
            h_al = str(anchor.get("h_align", "left")).lower()
            v_al = str(anchor.get("v_align", "baseline")).lower()
            cx_px = (ax + box_w_px * 0.5) if h_al in ("left", "start") else ((ax - box_w_px * 0.5) if h_al in ("right", "end") else ax)
            cy_px = (ay + box_h_px * 0.5) if v_al == "top" else ((ay - box_h_px * 0.5) if v_al == "bottom" else ((ay - max_fs_px * 0.30) if v_al == "baseline" else ay))
        w_in = max(box_w_px * scale, 0.08)
        h_in = max(box_h_px * scale, 0.08)
        px_in = cx_px * scale - off_x
        py_in = (page_h - cy_px * scale) - off_y
        sid = alloc_id()
        text_layer_ix_local = layer_ix_map.get("layer-annotations", len(layers_list) - 1)
        sh = _new_shape_base(sid, tid, px_in, py_in, w_in, h_in, angle_rad=angle_rad, layer_ix=text_layer_ix_local)
        box_fill = (t_item.get("box_style") or {}).get("fill")
        if box_fill:
            _apply_style_cells(sh, {"fill": box_fill, "stroke": None}, scale)
        else:
            _apply_style_cells(sh, {"fill": None, "stroke": None}, scale, force_no_fill=True)
        _add_rect_geom(sh, w_in, h_in, no_fill=box_fill is None, rounding_in=0.0)
        _attach_rich_text(sh, t_item, scale, zero_margins=True, box_w_in=w_in, box_h_in=h_in)
        _add_user_section(sh, {"QA_SourceId": (tid, True), "QA_Role": ("text", True), "QA_Origin": ("semantic_native", True), "QA_ZIndex": (str(int(t_item.get("z_index", 400))), False)})
        parent_shapes.append(sh)

    def _build_vsdx_group_shape(grp_el: dict, parent_left_in: float = 0.0, parent_bottom_in: float = 0.0) -> etree._Element:
        geid = str(grp_el["id"])
        gname = str(grp_el.get("name") or geid)
        grole = str(grp_el.get("qa_role", "component"))
        gorigin = str(grp_el.get("origin", "semantic_native"))
        gz = int(grp_el.get("z_index", 100))
        glayer = layer_ix_map.get(str(grp_el.get("layer", "")), 2)
        g_rot_rad = -math.radians(float(grp_el.get("rotation_deg", 0.0)))
        px, py, w, h = px_bbox_to_visio(grp_el["bbox"])
        g_left = px - w * 0.5
        g_bottom = py - h * 0.5
        gid = alloc_id()
        shape_id_map[geid] = gid
        shape_geom_map[geid] = (px, py, w, h)
        grp_sh = _new_shape_base(gid, gname, px - parent_left_in, py - parent_bottom_in, w, h, angle_rad=g_rot_rad, shape_type="Group", layer_ix=glayer)
        sub_shapes = _el("Shapes")

        for ch in sorted(grp_el.get("children") or [], key=lambda c: int(c.get("z_index", 0))):
            ck = ch["kind"]
            ceid = str(ch["id"])
            crole = str(ch.get("qa_role", "node"))
            corigin = str(ch.get("origin", "semantic_native"))
            cz = int(ch.get("z_index", gz))
            clayer = layer_ix_map.get(str(ch.get("layer", "")), glayer)
            cstyle = ch.get("style") or {}
            c_ang = -math.radians(float(ch.get("rotation_deg", 0.0)))

            if ck == "group":
                sub_shapes.append(_build_vsdx_group_shape(ch, parent_left_in=g_left, parent_bottom_in=g_bottom))
            elif ck in ("shape", "container"):
                cpx, cpy, cw, ch_h = px_bbox_to_visio(ch["bbox"])
                csid = alloc_id()
                shape_id_map[ceid] = csid
                shape_geom_map[ceid] = (cpx, cpy, cw, ch_h)
                csh = _new_shape_base(csid, ceid, cpx - g_left, cpy - g_bottom, cw, ch_h, angle_rad=c_ang, layer_ix=clayer)
                _apply_style_cells(csh, cstyle, scale)
                cstype = ch.get("shape_type", "rect")
                nofill = cstyle.get("fill") is None and cstyle.get("fill_gradient") is None and cstyle.get("hatch") is None
                if cstype == "round_rect":
                    r_px = float(ch.get("corner_radius_px", ch.get("corner_radius", 8.0)))
                    _add_rect_geom(csh, cw, ch_h, no_fill=nofill, rounding_in=min(r_px * scale, min(cw, ch_h) * 0.495))
                elif cstype == "ellipse":
                    _add_ellipse_geom(csh, cw, ch_h, no_fill=nofill)
                else:
                    _add_rect_geom(csh, cw, ch_h, no_fill=nofill)
                t_ref = ch.get("text_ref")
                if t_ref and str(t_ref) in texts_by_id:
                    _attach_rich_text(csh, texts_by_id[str(t_ref)], scale, box_w_in=cw, box_h_in=ch_h)
                _add_user_section(csh, {"QA_SourceId": (ceid, True), "QA_Role": (crole, True), "QA_Origin": (corigin, True), "QA_ZIndex": (str(cz), False)})
                sub_shapes.append(csh)
            elif ck == "freeform_path":
                subpaths = ch.get("subpaths") or []
                all_xy = [
                    (float(p[hk][0]) * scale, page_h - float(p[hk][1]) * scale)
                    for sp in subpaths for p in sp.get("points", []) for hk in ("a", "l", "r") if hk in p
                ]
                if len(all_xy) < 2:
                    continue
                mnx, mxx = min(pt[0] for pt in all_xy), max(pt[0] for pt in all_xy)
                mny, mxy = min(pt[1] for pt in all_xy), max(pt[1] for pt in all_xy)
                cw = max(mxx - mnx, 1e-4)
                ch_h = max(mxy - mny, 1e-4)
                cpx, cpy = mnx + cw * 0.5, mny + ch_h * 0.5
                csid = alloc_id()
                shape_id_map[ceid] = csid
                shape_geom_map[ceid] = (cpx, cpy, cw, ch_h)
                csh = _new_shape_base(csid, ceid, cpx - g_left, cpy - g_bottom, cw, ch_h, angle_rad=c_ang, layer_ix=clayer)
                _apply_style_cells(csh, cstyle, scale, force_no_fill=bool(ch.get("no_fill", False)))
                for sp_ix, sp in enumerate(subpaths):
                    pts = sp.get("points") or []
                    if len(pts) < 2:
                        continue
                    is_closed = bool(sp.get("closed"))
                    sec = _geom_section(sp_ix, no_fill=not is_closed)
                    def _toloc(xy, _mnx=mnx, _mny=mny):
                        return float(xy[0]) * scale - _mnx, (page_h - float(xy[1]) * scale) - _mny
                    pf = _toloc(pts[0]["a"])
                    _row_xy(sec, "MoveTo", 1, pf[0], pf[1], cw, ch_h)
                    rix = 2
                    def _emit_s(prev_p, curr_p, _sec=sec, _cw=cw, _ch=ch_h):
                        nonlocal rix
                        p0 = _toloc(prev_p["a"])
                        r0 = _toloc(prev_p.get("r", prev_p["a"]))
                        l1 = _toloc(curr_p.get("l", curr_p["a"]))
                        p3 = _toloc(curr_p["a"])
                        if math.hypot(r0[0] - p0[0], r0[1] - p0[1]) < 1e-6 and math.hypot(l1[0] - p3[0], l1[1] - p3[1]) < 1e-6:
                            _row_xy(_sec, "LineTo", rix, p3[0], p3[1], _cw, _ch)
                            rix += 1
                        elif polyline_fallback:
                            for qx, qy in _sample_cubic_local(p0, r0, l1, p3):
                                _row_xy(_sec, "LineTo", rix, qx, qy, _cw, _ch)
                                rix += 1
                        else:
                            _row_nurbs(_sec, rix, r0, l1, p3, _cw, _ch)
                            rix += 1
                    for si in range(1, len(pts)):
                        _emit_s(pts[si - 1], pts[si])
                    if is_closed:
                        _emit_s(pts[-1], pts[0])
                    csh.append(sec)
                _add_user_section(csh, {"QA_SourceId": (ceid, True), "QA_Role": (crole, True), "QA_Origin": (corigin, True), "QA_ZIndex": (str(cz), False)})
                sub_shapes.append(csh)
            elif ck == "connector":
                wps = [(float(p[0]), float(p[1])) for p in (ch.get("waypoints") or [])]
                if len(wps) < 2:
                    continue
                bx_in, by_in = wps[0][0] * scale - g_left, (page_h - wps[0][1] * scale) - g_bottom
                ex_in, ey_in = wps[-1][0] * scale - g_left, (page_h - wps[-1][1] * scale) - g_bottom
                cw_c, ch_c = ex_in - bx_in, ey_in - by_in
                cid = alloc_id()
                csh = _el("Shape", {"ID": str(cid), "NameU": ceid, "IsCustomNameU": "1", "Name": ceid, "IsCustomName": "1", "Type": "Shape", "LineStyle": "0", "FillStyle": "0", "TextStyle": "0"})
                _cell(csh, "PinX", fmt_num((bx_in + ex_in) * 0.5), formula="GUARD((BeginX+EndX)/2)")
                _cell(csh, "PinY", fmt_num((by_in + ey_in) * 0.5), formula="GUARD((BeginY+EndY)/2)")
                _cell(csh, "Width", fmt_num(cw_c), formula="GUARD(EndX-BeginX)")
                _cell(csh, "Height", fmt_num(ch_c), formula="GUARD(EndY-BeginY)")
                _cell(csh, "LocPinX", fmt_num(cw_c * 0.5), formula="GUARD(Width*0.5)")
                _cell(csh, "LocPinY", fmt_num(ch_c * 0.5), formula="GUARD(Height*0.5)")
                _cell(csh, "Angle", "0", formula="GUARD(0DA)")
                _cell(csh, "FlipX", "0", formula="GUARD(FALSE)")
                _cell(csh, "FlipY", "0", formula="GUARD(FALSE)")
                _cell(csh, "ResizeMode", "0")
                _cell(csh, "LayerMember", str(clayer))
                _cell(csh, "BeginX", fmt_num(bx_in))
                _cell(csh, "BeginY", fmt_num(by_in))
                _cell(csh, "EndX", fmt_num(ex_in))
                _cell(csh, "EndY", fmt_num(ey_in))
                _cell(csh, "ObjType", "2")
                _apply_style_cells(csh, cstyle, scale, force_no_fill=True)
                sec = _geom_section(0, no_fill=True)
                _row_xy(sec, "MoveTo", 1, 0.0, 0.0, 0.0, 0.0, use_formula=False)
                rix = 2
                for wpx, wpy in wps[1:-1]:
                    _row_xy(sec, "LineTo", rix, (wpx * scale - g_left) - bx_in, ((page_h - wpy * scale) - g_bottom) - by_in, 0.0, 0.0, use_formula=False)
                    rix += 1
                _row_xy(sec, "LineTo", rix, cw_c, ch_c, 0.0, 0.0, use_formula=False)
                csh.append(sec)
                _add_user_section(csh, {"QA_SourceId": (ceid, True), "QA_Role": (crole, True), "QA_Origin": (corigin, True), "QA_ZIndex": (str(cz), False)})
                sub_shapes.append(csh)

        # Attach any standalone texts whose group_id == geid
        for ti in sorted(grouped_standalone_texts.get(geid, []), key=lambda x: int(x.get("z_index", 400))):
            _emit_vsdx_standalone_text_into(ti, sub_shapes, off_x=g_left, off_y=g_bottom)

        grp_sh.append(sub_shapes)
        _add_user_section(grp_sh, {"QA_SourceId": (geid, True), "QA_Role": (grole, True), "QA_Origin": (gorigin, True), "QA_ZIndex": (str(gz), False)})
        return grp_sh

    for el in norm["elements"]:
        kind = el["kind"]
        eid = str(el["id"])
        role = el["qa_role"]
        origin = el["origin"]
        z_idx = int(el["z_index"])
        layer_ix = layer_ix_map.get(str(el.get("layer", "")), 2)
        style = el.get("style") or {}
        rot_deg = float(el.get("rotation_deg", 0.0))
        angle_rad = -math.radians(rot_deg)

        if kind == "group":
            queue_shape(z_idx, _build_vsdx_group_shape(el, 0.0, 0.0))
            continue
        if kind == "connector":
            connectors_to_emit.append(el)
            continue
        if kind == "aux_vector":
            aux_elements.append(el)
            continue

        if kind in ("shape", "container"):
            px, py, w, h = px_bbox_to_visio(el["bbox"])
            sid = alloc_id()
            shape_id_map[eid] = sid
            shape_geom_map[eid] = (px, py, w, h)
            sh = _new_shape_base(sid, eid, px, py, w, h, angle_rad=angle_rad, layer_ix=layer_ix)
            if eid in referenced_by_conn:
                _cell(sh, "ObjType", "1")
                shape_ports_map[eid] = _add_connection_points(sh, w, h)
            _apply_style_cells(sh, style, scale)

            stype = el.get("shape_type", "rect")
            if stype == "rect":
                _add_rect_geom(sh, w, h, no_fill=style.get("fill") is None and style.get("fill_gradient") is None and style.get("hatch") is None)
            elif stype == "round_rect":
                r_px = float(el.get("corner_radius_px", el.get("corner_radius", 8.0)))
                r_in = min(r_px * scale, min(w, h) * 0.495)
                _add_rect_geom(sh, w, h, no_fill=style.get("fill") is None and style.get("fill_gradient") is None and style.get("hatch") is None, rounding_in=r_in)
            elif stype == "ellipse":
                _add_ellipse_geom(sh, w, h, no_fill=style.get("fill") is None and style.get("fill_gradient") is None and style.get("hatch") is None)
            elif stype == "chevron":
                tip_in = min(float(el.get("tip_depth_px", 18.0)) * scale, w * 0.45)
                t = tip_in / w
                pts = [(0, 0), (1 - t, 0), (1, 0.5), (1 - t, 1), (0, 1), (t, 0.5)]
                _add_polygon_geom(sh, pts, w, h, closed=True)
            elif stype == "block_arrow":
                hw = float(el.get("head_ratio", 0.35))
                sw_r = float(el.get("shaft_ratio", 0.5))
                y_lo, y_hi = (1 - sw_r) / 2, (1 + sw_r) / 2
                pts = [(0, y_lo), (1 - hw, y_lo), (1 - hw, 0), (1, 0.5), (1 - hw, 1), (1 - hw, y_hi), (0, y_hi)]
                _add_polygon_geom(sh, pts, w, h, closed=True)
            elif stype == "brace_curly":
                _add_curly_brace_geom(sh, w, h, orientation=str(el.get("orientation", "top")))
            elif stype in ("axis", "error_bar"):
                pts_norm = el.get("points")
                if pts_norm and len(pts_norm) >= 2:
                    bx, by, bw, bh = el["bbox"]
                    pts_rel = [((float(p[0]) - bx) / max(bw, 1e-6), 1.0 - (float(p[1]) - by) / max(bh, 1e-6)) for p in pts_norm]
                    _add_polygon_geom(sh, pts_rel, w, h, closed=False, no_fill=True)
                else:
                    _add_polygon_geom(sh, [(0, 0.5), (1, 0.5)], w, h, closed=False, no_fill=True)

            text_ref = el.get("text_ref")
            if text_ref and str(text_ref) in texts_by_id:
                _attach_rich_text(sh, texts_by_id[str(text_ref)], scale, box_w_in=w, box_h_in=h)

            _add_user_section(
                sh,
                {
                    "QA_SourceId": (eid, True),
                    "QA_Role": (role, True),
                    "QA_Origin": (origin, True),
                    "QA_ZIndex": (str(z_idx), False),
                },
            )
            queue_shape(z_idx, sh)

        elif kind == "table_grid":
            px, py, w, h = px_bbox_to_visio(el["bbox"])
            gid = alloc_id()
            shape_id_map[eid] = gid
            grp = _new_shape_base(gid, eid, px, py, w, h, angle_rad=angle_rad, shape_type="Group", layer_ix=layer_ix)
            sub_shapes = _el("Shapes")
            g_left = px - w * 0.5
            g_bottom = py - h * 0.5
            for cell in el.get("cells", []):
                c_px, c_py, c_w, c_h = px_bbox_to_visio(cell["bbox"])
                cid = str(cell["id"])
                csid = alloc_id()
                shape_id_map[cid] = csid
                # Group child PinX/PinY are relative to parent group bottom-left
                csh = _new_shape_base(csid, cid, c_px - g_left, c_py - g_bottom, c_w, c_h)
                _apply_style_cells(csh, cell.get("style") or style, scale)
                _add_rect_geom(csh, c_w, c_h)
                t_ref = cell.get("text_ref")
                if t_ref and str(t_ref) in texts_by_id:
                    _attach_rich_text(csh, texts_by_id[str(t_ref)], scale, zero_margins=True, box_w_in=c_w, box_h_in=c_h)
                _add_user_section(
                    csh,
                    {
                        "QA_SourceId": (cid, True),
                        "QA_Role": ("node", True),
                        "QA_Origin": (origin, True),
                        "QA_ZIndex": (str(z_idx), False),
                    },
                )
                sub_shapes.append(csh)
            grp.append(sub_shapes)
            _add_user_section(
                grp,
                {
                    "QA_SourceId": (eid, True),
                    "QA_Role": (role, True),
                    "QA_Origin": (origin, True),
                    "QA_ZIndex": (str(z_idx), False),
                },
            )
            queue_shape(z_idx, grp)

        elif kind == "freeform_path":
            subpaths = el["subpaths"]
            all_xy: list[tuple[float, float]] = []
            for sp in subpaths:
                for p in sp.get("points", []):
                    for hkey in ("a", "l", "r"):
                        if hkey in p:
                            all_xy.append((float(p[hkey][0]) * scale, page_h - float(p[hkey][1]) * scale))
            min_x = min(pt[0] for pt in all_xy)
            max_x = max(pt[0] for pt in all_xy)
            min_y = min(pt[1] for pt in all_xy)
            max_y = max(pt[1] for pt in all_xy)
            w = max(max_x - min_x, 1e-4)
            h = max(max_y - min_y, 1e-4)
            px = min_x + w * 0.5
            py = min_y + h * 0.5

            sid = alloc_id()
            shape_id_map[eid] = sid
            shape_geom_map[eid] = (px, py, w, h)
            sh = _new_shape_base(sid, eid, px, py, w, h, angle_rad=angle_rad, layer_ix=layer_ix)
            is_open_only = bool(el.get("no_fill", False))
            _apply_style_cells(sh, style, scale, force_no_fill=is_open_only)

            for sp_ix, sp in enumerate(subpaths):
                pts = sp.get("points") or []
                if len(pts) < 2:
                    continue
                is_closed = bool(sp.get("closed"))
                # CRITICAL Visio compound hole rule: ALL closed outer AND hole contours MUST have NoFill=0!
                sec = _geom_section(sp_ix, no_fill=not is_closed)

                def to_local(xy) -> tuple[float, float]:
                    vx = float(xy[0]) * scale - min_x
                    vy = (page_h - float(xy[1]) * scale) - min_y
                    return vx, vy

                p_first = to_local(pts[0]["a"])
                _row_xy(sec, "MoveTo", 1, p_first[0], p_first[1], w, h)
                row_ix = 2

                def emit_seg(prev_p: dict, curr_p: dict) -> None:
                    nonlocal row_ix
                    p0 = to_local(prev_p["a"])
                    r0 = to_local(prev_p.get("r", prev_p["a"]))
                    l1 = to_local(curr_p.get("l", curr_p["a"]))
                    p3 = to_local(curr_p["a"])
                    is_line = math.hypot(r0[0] - p0[0], r0[1] - p0[1]) < 1e-6 and math.hypot(l1[0] - p3[0], l1[1] - p3[1]) < 1e-6
                    if is_line:
                        _row_xy(sec, "LineTo", row_ix, p3[0], p3[1], w, h)
                        row_ix += 1
                    elif polyline_fallback:
                        for qx, qy in _sample_cubic_local(p0, r0, l1, p3):
                            _row_xy(sec, "LineTo", row_ix, qx, qy, w, h)
                            row_ix += 1
                    else:
                        _row_nurbs(sec, row_ix, r0, l1, p3, w, h)
                        row_ix += 1

                for i in range(1, len(pts)):
                    emit_seg(pts[i - 1], pts[i])
                if is_closed:
                    emit_seg(pts[-1], pts[0])
                sh.append(sec)

            _add_user_section(
                sh,
                {
                    "QA_SourceId": (eid, True),
                    "QA_Role": (role, True),
                    "QA_Origin": (origin, True),
                    "QA_ZIndex": (str(z_idx), False),
                },
            )
            queue_shape(z_idx, sh)

    # Second pass: emit 1D connectors with zero-rotation paradigm & Static Glue
    for el in connectors_to_emit:
        eid = str(el["id"])
        role = el["qa_role"]
        origin = el["origin"]
        z_idx = int(el["z_index"])
        layer_ix = layer_ix_map.get(str(el.get("layer", "")), 3)
        style = el.get("style") or {}

        waypoints_px = [(float(p[0]), float(p[1])) for p in (el.get("waypoints") or [])]
        src_ref = el.get("source") if isinstance(el.get("source"), dict) else {}
        tgt_ref = el.get("target") if isinstance(el.get("target"), dict) else {}

        def resolve_end(end_ref: dict, fallback_pt: tuple[float, float] | None):
            sh_id_str = end_ref.get("shape_id")
            if sh_id_str and str(sh_id_str) in shape_id_map:
                vis_sid = shape_id_map[str(sh_id_str)]
                port_name = str(end_ref.get("port", "right")).lower()
                ports = shape_ports_map.get(str(sh_id_str), {})
                px_s, py_s, w_s, h_s = shape_geom_map[str(sh_id_str)]
                if port_name in ports:
                    conn_ix, lx, ly = ports[port_name]
                    vx = (px_s - w_s * 0.5) + lx
                    vy = (py_s - h_s * 0.5) + ly
                    return vx, vy, vis_sid, conn_ix
            if fallback_pt is not None:
                return fallback_pt[0] * scale, page_h - fallback_pt[1] * scale, None, None
            return 0.0, 0.0, None, None

        bx, by, src_vis_id, src_conn_ix = resolve_end(src_ref, waypoints_px[0] if waypoints_px else None)
        ex, ey, tgt_vis_id, tgt_conn_ix = resolve_end(tgt_ref, waypoints_px[-1] if waypoints_px else None)

        cw = ex - bx
        ch = ey - by
        cpx = (bx + ex) * 0.5
        cpy = (by + ey) * 0.5
        cid = alloc_id()

        sh = _el(
            "Shape",
            {
                "ID": str(cid),
                "NameU": eid,
                "IsCustomNameU": "1",
                "Name": eid,
                "IsCustomName": "1",
                "Type": "Shape",
                "LineStyle": "0",
                "FillStyle": "0",
                "TextStyle": "0",
            },
        )
        _cell(sh, "PinX", fmt_num(cpx), formula="GUARD((BeginX+EndX)/2)")
        _cell(sh, "PinY", fmt_num(cpy), formula="GUARD((BeginY+EndY)/2)")
        _cell(sh, "Width", fmt_num(cw), formula="GUARD(EndX-BeginX)")
        _cell(sh, "Height", fmt_num(ch), formula="GUARD(EndY-BeginY)")
        _cell(sh, "LocPinX", fmt_num(cw * 0.5), formula="GUARD(Width*0.5)")
        _cell(sh, "LocPinY", fmt_num(ch * 0.5), formula="GUARD(Height*0.5)")
        _cell(sh, "Angle", "0", formula="GUARD(0DA)")
        _cell(sh, "FlipX", "0", formula="GUARD(FALSE)")
        _cell(sh, "FlipY", "0", formula="GUARD(FALSE)")
        _cell(sh, "ResizeMode", "0")
        _cell(sh, "LayerMember", str(layer_ix))

        if src_vis_id is not None and src_conn_ix is not None:
            f_begin = f"PAR(PNT(Sheet.{src_vis_id}!Connections.X{src_conn_ix},Sheet.{src_vis_id}!Connections.Y{src_conn_ix}))"
            _cell(sh, "BeginX", fmt_num(bx), formula=f_begin)
            _cell(sh, "BeginY", fmt_num(by), formula=f_begin)
            _cell(sh, "BegTrigger", "2", formula=f"_XFTRIGGER(Sheet.{src_vis_id}!EventXFMod)")
            connects_container.append(
                _el(
                    "Connect",
                    {
                        "FromSheet": str(cid),
                        "FromCell": "BeginX",
                        "FromPart": "9",
                        "ToSheet": str(src_vis_id),
                        "ToCell": f"Connections.X{src_conn_ix}",
                        "ToPart": str(99 + src_conn_ix),
                    },
                )
            )
        else:
            _cell(sh, "BeginX", fmt_num(bx))
            _cell(sh, "BeginY", fmt_num(by))

        if tgt_vis_id is not None and tgt_conn_ix is not None:
            f_end = f"PAR(PNT(Sheet.{tgt_vis_id}!Connections.X{tgt_conn_ix},Sheet.{tgt_vis_id}!Connections.Y{tgt_conn_ix}))"
            _cell(sh, "EndX", fmt_num(ex), formula=f_end)
            _cell(sh, "EndY", fmt_num(ey), formula=f_end)
            _cell(sh, "EndTrigger", "2", formula=f"_XFTRIGGER(Sheet.{tgt_vis_id}!EventXFMod)")
            connects_container.append(
                _el(
                    "Connect",
                    {
                        "FromSheet": str(cid),
                        "FromCell": "EndX",
                        "FromPart": "12",
                        "ToSheet": str(tgt_vis_id),
                        "ToCell": f"Connections.X{tgt_conn_ix}",
                        "ToPart": str(99 + tgt_conn_ix),
                    },
                )
            )
        else:
            _cell(sh, "EndX", fmt_num(ex))
            _cell(sh, "EndY", fmt_num(ey))

        _cell(sh, "ObjType", "2")
        for q in (
            "QuickStyleFillMatrix",
            "QuickStyleLineMatrix",
            "QuickStyleShadowMatrix",
            "QuickStyleEffectsMatrix",
            "QuickStyleFontMatrix",
        ):
            _cell(sh, q, "0")
        routing = str(el.get("routing", "orthogonal")).lower()
        _cell(sh, "ShapeRouteStyle", "1" if routing == "orthogonal" else "16")
        _cell(sh, "ConLineRouteExt", "1")
        # Dual-profile ConFixedCode: 2=RerouteNever (fidelity_first default), 1=RerouteAsNeeded (editability_first)
        if profile == "editability_first" and not el.get("lock_waypoints", False):
            fixed_code = "1"
        else:
            fixed_code = "2"
        _cell(sh, "ConFixedCode", fixed_code)

        _apply_style_cells(sh, style, scale, force_no_fill=True)

        # Write exact unrotated Geometry1 relative to (bx, by)
        sec = _geom_section(0, no_fill=True)
        _row_xy(sec, "MoveTo", 1, 0.0, 0.0, 0.0, 0.0, use_formula=False)
        rix = 2
        if routing == "curved":
            ctrl = el.get("control_points")
            if ctrl and len(ctrl) == 2:
                c1 = (float(ctrl[0][0]) * scale - bx, (page_h - float(ctrl[0][1]) * scale) - by)
                c2 = (float(ctrl[1][0]) * scale - bx, (page_h - float(ctrl[1][1]) * scale) - by)
                if abs(cw) > 1e-4 and abs(ch) > 1e-4 and not polyline_fallback:
                    _row_nurbs(sec, rix, c1, c2, (cw, ch), cw, ch)
                else:
                    # Horizontal/vertical curved arch (cw==0 or ch==0): avoid NURBS 0-division
                    # and align arrows cleanly along curve end-tangents
                    for qx, qy in _sample_cubic_local((0.0, 0.0), c1, c2, (cw, ch), tol_in=0.001):
                        _row_xy(sec, "LineTo", rix, qx, qy, 0.0, 0.0, use_formula=False)
                        rix += 1
            elif abs(cw) > 1e-4 and abs(ch) > 1e-4 and not polyline_fallback:
                c1 = (cw * 0.5, 0.0)
                c2 = (cw * 0.5, ch)
                _row_nurbs(sec, rix, c1, c2, (cw, ch), cw, ch)
            elif abs(cw) > 1e-4 and abs(ch) > 1e-4:
                for qx, qy in _sample_cubic_local((0.0, 0.0), (cw * 0.5, 0.0), (cw * 0.5, ch), (cw, ch)):
                    _row_xy(sec, "LineTo", rix, qx, qy, 0.0, 0.0, use_formula=False)
                    rix += 1
            else:
                _row_xy(sec, "LineTo", rix, cw, ch, 0.0, 0.0, use_formula=False)
        else:
            interior: list[tuple[float, float]] = []
            if len(waypoints_px) >= 3:
                interior = waypoints_px[1:-1]
            elif routing == "orthogonal" and abs(cw) > 1e-4 and abs(ch) > 1e-4:
                # Auto-insert crisp orthogonal L/Z bend so glued connectors stay orthogonal on open
                mx = bx + cw * 0.5
                interior = [(mx / scale, (page_h - by) / scale), (mx / scale, (page_h - (by + ch)) / scale)]
            for wpx, wpy in interior:
                wx = wpx * scale - bx
                wy = (page_h - wpy * scale) - by
                _row_xy(sec, "LineTo", rix, wx, wy, 0.0, 0.0, use_formula=False)
                rix += 1
            _row_xy(sec, "LineTo", rix, cw, ch, 0.0, 0.0, use_formula=False)
        sh.append(sec)

        _add_user_section(
            sh,
            {
                "QA_SourceId": (eid, True),
                "QA_Role": (role, True),
                "QA_Origin": (origin, True),
                "QA_ZIndex": (str(z_idx), False),
            },
        )
        queue_shape(z_idx, sh)

    # Flush shapes and connectors in strict unified z_index order (matching PPTX)
    ordered_shapes.sort(key=lambda item: (item[0], item[1]))
    for _zv, _seq, shape_el in ordered_shapes:
        shapes_container.append(shape_el)

    # Third pass: emit standalone & edge_label rich text boxes
    text_layer_ix = layer_ix_map.get("layer-annotations", len(layers_list) - 1)
    for t_item in sorted(root_standalone_texts, key=lambda x: int(x.get("z_index", 400))):
        tid = str(t_item["id"])
        runs = t_item.get("runs") or []
        if not runs:
            continue
        full_text = "".join(str(r.get("text", "")) for r in runs)
        lines = full_text.splitlines() or [""]
        max_fs_px = max(float(r.get("font_size_px", 12.0)) for r in runs)
        if len(lines) == 1:
            sum_w = 0.0
            for r in runs:
                rtxt = str(r.get("text", ""))
                rfnt = str(r.get("font_family", "Arial"))
                rfs = float(r.get("font_size_px", max_fs_px))
                sum_w += estimate_text_width_px(rtxt, rfnt, rfs, safety_margin=1.22)
            if len(full_text) <= 12:
                sum_w += 6.0
            est_w_px = max(sum_w, 8.0)
        else:
            primary_font = str(runs[0].get("font_family", "Arial"))
            est_w_px = max(estimate_text_width_px(ln, primary_font, max_fs_px, safety_margin=1.12) for ln in lines)
        est_h_px = max_fs_px * float(t_item.get("line_height", 1.25)) * len(lines)

        rot_deg = float(t_item.get("rotation_deg", 0.0))
        angle_rad = -math.radians(rot_deg)
        src_bbox = t_item.get("source_bbox")
        anchor = t_item.get("anchor") or {}
        if src_bbox and len(src_bbox) == 4:
            sbx, sby, sbw, sbh = (float(v) for v in src_bbox)
            h_al = str(anchor.get("h_align", "left")).lower()
            v_al = str(anchor.get("v_align", "middle")).lower()
            box_w_px = min(max(sbw * 1.04, est_w_px), float(w_px))
            box_h_px = min(max(sbh * 1.04, est_h_px), float(h_px))
            if h_al in ("left", "start"):
                cx_px = sbx + box_w_px * 0.5
            elif h_al in ("right", "end"):
                cx_px = (sbx + sbw) - box_w_px * 0.5
            else:
                cx_px = sbx + sbw * 0.5
            if v_al == "top":
                cy_px = sby + box_h_px * 0.5
            elif v_al == "bottom":
                cy_px = (sby + sbh) - box_h_px * 0.5
            else:
                cy_px = sby + sbh * 0.5
            # Clamp standalone text box using its ROTATED half-extents so 90° labels are not shifted
            c_abs = abs(math.cos(angle_rad))
            s_abs = abs(math.sin(angle_rad))
            half_x = 0.5 * (c_abs * box_w_px + s_abs * box_h_px)
            half_y = 0.5 * (s_abs * box_w_px + c_abs * box_h_px)
            if half_x * 2.0 <= float(w_px):
                cx_px = max(half_x, min(float(w_px) - half_x, cx_px))
            if half_y * 2.0 <= float(h_px):
                cy_px = max(half_y, min(float(h_px) - half_y, cy_px))
        else:
            ax = float(anchor.get("x", 0.0))
            ay = float(anchor.get("y", 0.0))
            box_w_px = est_w_px
            box_h_px = est_h_px
            h_al = str(anchor.get("h_align", "left")).lower()
            v_al = str(anchor.get("v_align", "baseline")).lower()
            if h_al in ("left", "start"):
                cx_px = ax + box_w_px * 0.5
            elif h_al in ("right", "end"):
                cx_px = ax - box_w_px * 0.5
            else:
                cx_px = ax
            if v_al == "top":
                cy_px = ay + box_h_px * 0.5
            elif v_al == "bottom":
                cy_px = ay - box_h_px * 0.5
            elif v_al == "baseline":
                cy_px = ay - max_fs_px * 0.30
            else:
                cy_px = ay

        w_in = max(box_w_px * scale, 0.08)
        h_in = max(box_h_px * scale, 0.08)
        px_in = cx_px * scale
        py_in = page_h - cy_px * scale

        sid = alloc_id()
        sh = _new_shape_base(sid, tid, px_in, py_in, w_in, h_in, angle_rad=angle_rad, layer_ix=text_layer_ix)
        box_fill = (t_item.get("box_style") or {}).get("fill")
        if box_fill:
            _apply_style_cells(sh, {"fill": box_fill, "stroke": None}, scale)
        else:
            _apply_style_cells(sh, {"fill": None, "stroke": None}, scale, force_no_fill=True)
        _add_rect_geom(sh, w_in, h_in, no_fill=box_fill is None, rounding_in=0.0)
        _attach_rich_text(sh, t_item, scale, zero_margins=True, box_w_in=w_in, box_h_in=h_in)
        _add_user_section(
            sh,
            {
                "QA_SourceId": (tid, True),
                "QA_Role": ("text", True),
                "QA_Origin": ("semantic_native", True),
                "QA_ZIndex": (str(int(t_item.get("z_index", 400))), False),
            },
        )
        shapes_container.append(sh)

    if len(connects_container):
        page_root.append(connects_container)

    package_files["visio/pages/page1.xml"] = etree.tostring(page_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    # Atomic write
    output_vsdx = output_vsdx.resolve()
    output_vsdx.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{output_vsdx.stem}-", suffix=".vsdx", dir=output_vsdx.parent)
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for name, data in package_files.items():
                zout.writestr(name, data)
        # Re-open check
        with zipfile.ZipFile(tmp_path, "r") as zcheck:
            if zcheck.testzip() is not None:
                raise RuntimeError("Generated .vsdx failed ZIP integrity check")
        os.replace(tmp_path, output_vsdx)
    finally:
        if tmp_path.exists():
            tmp_path.unlink()

    aux_summary = {"imported": 0}
    if aux_elements:
        from office_aux_bridge import inject_aux_vectors

        aux_summary = inject_aux_vectors(
            output_vsdx,
            aux_elements,
            page_width_in=page_w,
            page_height_in=page_h,
            scale_in_per_px=scale,
            word_app=word_app,
            ppt_app=ppt_app,
            visio_app=visio_app,
        )

    return {
        "ok": True,
        "output_vsdx": str(output_vsdx),
        "profile": profile,
        "page_size_in": [page_w, page_h],
        "shape_count": next_id - 1,
        "connector_count": len(connectors_to_emit),
        "aux_vector_imported": aux_summary["imported"],
        "warnings": norm["normalization"]["warnings"],
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Compile Hybrid Diagram IR v1.0 to native Visio .vsdx.")
    parser.add_argument("--ir", type=Path, help="Path to diagram-ir.json")
    parser.add_argument("--ir-cache", type=Path, help="Normalized IR cache path for fast --text-only-rebuild")
    parser.add_argument("--text-manifest", type=Path, help="Path to text-manifest.json (v1.0 or v2.0)")
    parser.add_argument("--output-vsdx", required=True, type=Path)
    parser.add_argument("--profile", choices=["fidelity_first", "editability_first"], default="fidelity_first")
    parser.add_argument("--page-width", type=float)
    parser.add_argument("--page-height", type=float)
    parser.add_argument("--polyline-fallback", action="store_true")
    parser.add_argument("--text-only-rebuild", action="store_true")
    args = parser.parse_args()

    if args.text_only_rebuild:
        if not args.ir_cache or not args.ir_cache.is_file():
            parser.error("--text-only-rebuild requires an existing --ir-cache")
        ir_data = json.loads(args.ir_cache.read_text(encoding="utf-8-sig"))
    else:
        if not args.ir or not args.ir.is_file():
            parser.error("--ir is required")
        ir_data = json.loads(args.ir.read_text(encoding="utf-8-sig"))

    tm_data = json.loads(args.text_manifest.read_text(encoding="utf-8-sig")) if args.text_manifest else None
    res = compile_ir_to_vsdx(
        ir_data,
        tm_data,
        args.output_vsdx,
        profile=args.profile,
        page_width_in=args.page_width,
        page_height_in=args.page_height,
        polyline_fallback=args.polyline_fallback,
        ir_cache_out=args.ir_cache if not args.text_only_rebuild else None,
    )
    print(json.dumps(res, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
