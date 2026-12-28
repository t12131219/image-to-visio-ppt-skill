#!/usr/bin/env python3
"""Native PowerPoint (.pptx) DrawingML OOXML compiler from Hybrid Diagram IR v1.0 & Text Manifest v2.0.

Zero new dependencies: pure lxml + zipfile on top of Office16 resources/base_template.pptx.
Key guarantees:
- Strict DrawingML XSD child element ordering (zero Office16 repair dialogs)
- Exact integer EMU coordinates (1 in = 914400 EMU, 1 pt = 12700 EMU)
- Default --slide-preset auto_standard (landscape -> 16:9, portrait -> A4 portrait, 0.3in safe margin)
  with ContentX/Y/W/H_EMU recorded in docProps/custom.xml for exact L2/L4 viewport cropping
- Single-<p:sp> single-<a:path> multi-subpath compound holes (non-zero winding)
- Native <p:cxnSp> connectors with <a:stCxn>/<a:endCxn> glue (rect 0/1/2/3, ellipse 0/2/4/6)
  and locked <a:custGeom> open polylines for dense >4-waypoint paths in fidelity_first
- Full multi-stop <a:gradFill> (supports >10 stops + exact raw_cx/raw_cy radial fillToRect)
- Native <a:pattFill> hatches, <a:outerShdw> shadows, <a:prstDash>, <a:headEnd>/<a:tailEnd>
- Rich text (<p:txBody>) with zero margins, <a:noAutofit/>, baseline sup/sub, strike, latin+ea+cs
- Native editable OMML equations (<a14:m><m:oMathPara>) via Word COM with EMF fallback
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
    fmt_num,
    hex_to_rgb,
    normalize_ir,
)

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
CP_CUST_NS = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"

DEFAULT_SEED = SCRIPT_DIR.parent / "resources" / "base_template.pptx"

EMU_PER_IN = 914400
EMU_PER_PT = 12700
DEFAULT_MARGIN_EMU = int(round(0.3 * EMU_PER_IN))
CUSTOM_PROP_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
CUSTOM_PROP_CT = "application/vnd.openxmlformats-officedocument.custom-properties+xml"
IMAGE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

SLIDE_PRESETS: dict[str, tuple[int, int]] = {
    "16x9": (12192000, 6858000),        # 13.333 x 7.5 in
    "a4_portrait": (7560000, 10692000), # 8.268 x 11.693 in
    "4x3": (9144000, 6858000),          # 10.0 x 7.5 in
}

DASH_PRST_MAP = {
    "none": None,
    "solid": "solid",
    "dashed": "dash",
    "dash": "dash",
    "dotted": "sysDot",
    "dot": "sysDot",
    "dashdot": "dashDot",
    "dash_dot": "dashDot",
    "long_dash": "lgDash",
    "short_dash": "sysDash",
    "fine_dash": "sysDash",
}

ARROW_PRST_MAP = {
    "none": None,
    "filled_triangle": "triangle",
    "triangle": "triangle",
    "filled_arrow": "stealth",
    "arrow": "stealth",
    "standard": "stealth",
    "stealth": "stealth",
    "dot": "oval",
    "circle": "oval",
    "open_triangle": "arrow",
    "open_circle": "oval",
}

HATCH_PRST_MAP = {
    "diagonal_up": "ltUpDiag",
    "diagonal_down": "ltDnDiag",
    "diagonal_cross": "diagCross",
    "cross": "smGrid",
    "grid": "smGrid",
    "horizontal": "horz",
    "vertical": "vert",
    "dots": "pct20",
    "2": "ltUpDiag",
    "3": "ltDnDiag",
    "4": "smGrid",
    "5": "diagCross",
    "17": "pct20",
    "22": "horz",
    "23": "vert",
    "30": "ltUpDiag",
}

RECT_PORT_IDX = {"top": 0, "left": 1, "bottom": 2, "right": 3}
ELLIPSE_PORT_IDX = {"top": 0, "left": 2, "bottom": 4, "right": 6}


def _p(tag: str, attrib: dict[str, str] | None = None) -> etree._Element:
    return etree.Element(f"{{{P_NS}}}{tag}", attrib or {})


def _a(tag: str, attrib: dict[str, str] | None = None) -> etree._Element:
    return etree.Element(f"{{{A_NS}}}{tag}", attrib or {})


def _srgb_hex(hex_color: str) -> str:
    r, g, b = hex_to_rgb(hex_color)
    return f"{r:02X}{g:02X}{b:02X}"


def _alpha_val(opacity: float) -> int:
    return max(0, min(100000, int(round(opacity * 100000.0))))


def deg_to_rot(deg: float) -> int:
    """Convert clockwise degrees to DrawingML 1/60000 deg integer in [0, 21600000)."""
    return int(round((float(deg) % 360.0) * 60000.0)) % 21600000


def compute_slide_viewport(
    w_px: float,
    h_px: float,
    slide_preset: str = "auto_standard",
    *,
    margin_in: float = 0.3,
) -> dict[str, int | float | str]:
    """Compute slide size and centered aspect-preserving content viewport in integer EMUs."""
    if w_px <= 0 or h_px <= 0:
        raise ValueError(f"Invalid canvas size: {w_px}x{h_px}")
    preset = str(slide_preset).lower()
    if preset == "auto_standard":
        resolved = "16x9" if w_px >= h_px else "a4_portrait"
    elif preset in ("16x9", "a4_portrait", "4x3", "match_image"):
        resolved = preset
    else:
        raise ValueError(f"Unsupported slide_preset: {slide_preset!r}")

    if resolved == "match_image":
        long_emu = 10 * EMU_PER_IN
        if w_px >= h_px:
            slide_w = long_emu
            slide_h = max(1, int(round(long_emu * (h_px / w_px))))
        else:
            slide_h = long_emu
            slide_w = max(1, int(round(long_emu * (w_px / h_px))))
        scale_emu_per_px = slide_w / float(w_px)
        return {
            "preset": preset,
            "resolved_preset": resolved,
            "slide_w_emu": int(slide_w),
            "slide_h_emu": int(slide_h),
            "content_x_emu": 0,
            "content_y_emu": 0,
            "content_w_emu": int(slide_w),
            "content_h_emu": int(slide_h),
            "scale_emu_per_px": float(scale_emu_per_px),
            "scale_in_per_px": float(scale_emu_per_px / EMU_PER_IN),
        }

    slide_w, slide_h = SLIDE_PRESETS[resolved]
    margin = int(round(max(0.0, margin_in) * EMU_PER_IN))
    avail_w = max(1, slide_w - 2 * margin)
    avail_h = max(1, slide_h - 2 * margin)
    scale_emu_per_px = min(avail_w / float(w_px), avail_h / float(h_px))
    content_w = max(1, int(round(w_px * scale_emu_per_px)))
    content_h = max(1, int(round(h_px * scale_emu_per_px)))
    content_x = int(round((slide_w - content_w) * 0.5))
    content_y = int(round((slide_h - content_h) * 0.5))
    return {
        "preset": preset,
        "resolved_preset": resolved,
        "slide_w_emu": int(slide_w),
        "slide_h_emu": int(slide_h),
        "content_x_emu": int(content_x),
        "content_y_emu": int(content_y),
        "content_w_emu": int(content_w),
        "content_h_emu": int(content_h),
        "scale_emu_per_px": float(scale_emu_per_px),
        "scale_in_per_px": float(scale_emu_per_px / EMU_PER_IN),
    }


def _color_el(hex_color: str, opacity: float = 1.0) -> etree._Element:
    clr = _a("srgbClr", {"val": _srgb_hex(hex_color)})
    av = _alpha_val(opacity)
    if av < 100000:
        clr.append(_a("alpha", {"val": str(av)}))
    return clr


def _solid_fill(hex_color: str, opacity: float = 1.0) -> etree._Element:
    sf = _a("solidFill")
    sf.append(_color_el(hex_color, opacity))
    return sf


def _append_fill_el(sp_pr: etree._Element, style: dict, *, force_no_fill: bool = False) -> None:
    opacity = float(style.get("opacity", 1.0))
    fill_hex = style.get("fill")
    fill_op = float(style.get("fill_opacity", opacity))
    grad = style.get("fill_gradient")
    hatch = style.get("hatch")

    if force_no_fill:
        sp_pr.append(_a("noFill"))
    elif hatch and isinstance(hatch, dict):
        pat_key = str(hatch.get("pattern", "diagonal_up")).lower()
        prst = HATCH_PRST_MAP.get(pat_key, "ltUpDiag")
        fg = hatch.get("fg", "#1464B4")
        bg = hatch.get("bg")
        fg_op = float(hatch.get("fg_opacity", opacity))
        bg_op = float(hatch.get("bg_opacity", 0.0 if bg is None else opacity))
        pf = _a("pattFill", {"prst": prst})
        fg_el = _a("fgClr")
        fg_el.append(_color_el(fg, fg_op))
        bg_el = _a("bgClr")
        bg_el.append(_color_el(bg if bg is not None else "#FFFFFF", bg_op if bg is not None else 0.0))
        pf.append(fg_el)
        pf.append(bg_el)
        sp_pr.append(pf)
    elif grad and isinstance(grad, dict):
        stops = grad.get("full_stops") or grad["stops"]
        gf = _a("gradFill", {"rotWithShape": "1"})
        gs_lst = _a("gsLst")
        for s in stops:
            pos = max(0, min(100000, int(round(float(s["offset"]) * 100000.0))))
            gs = _a("gs", {"pos": str(pos)})
            gs.append(_color_el(s["color"], float(s.get("opacity", 1.0)) * opacity))
            gs_lst.append(gs)
        gf.append(gs_lst)
        if grad.get("kind") == "linear":
            ang = deg_to_rot(float(grad.get("angle_deg", 0.0)))
            gf.append(_a("lin", {"ang": str(ang), "scaled": "0"}))
        else:
            cx = float(grad.get("raw_cx", grad.get("cx", 0.5)))
            cy = float(grad.get("raw_cy", grad.get("cy", 0.5)))
            cx = max(0.0, min(1.0, cx))
            cy = max(0.0, min(1.0, cy))
            path_el = _a("path", {"path": "circle"})
            path_el.append(
                _a(
                    "fillToRect",
                    {
                        "l": str(int(round(cx * 100000))),
                        "t": str(int(round(cy * 100000))),
                        "r": str(int(round((1.0 - cx) * 100000))),
                        "b": str(int(round((1.0 - cy) * 100000))),
                    },
                )
            )
            gf.append(path_el)
        sp_pr.append(gf)
    elif fill_hex is not None:
        sp_pr.append(_solid_fill(fill_hex, fill_op))
    else:
        sp_pr.append(_a("noFill"))


def _append_ln_el(sp_pr: etree._Element, style: dict, scale_emu_per_px: float) -> None:
    opacity = float(style.get("opacity", 1.0))
    stroke_hex = style.get("stroke")
    stroke_op = float(style.get("stroke_opacity", opacity))
    stroke_w_px = float(style.get("stroke_width", 0.0 if stroke_hex is None else 1.5))
    dash_raw = str(style.get("dash", "solid")).lower()
    prst_dash = DASH_PRST_MAP.get(dash_raw, "solid")

    if stroke_hex is None or stroke_w_px <= 0 or prst_dash is None:
        ln = _a("ln")
        ln.append(_a("noFill"))
        sp_pr.append(ln)
        return

    w_emu = max(3175, int(round(stroke_w_px * scale_emu_per_px)))
    ln = _a("ln", {"w": str(w_emu), "cap": "flat", "cmpd": "sng", "algn": "ctr"})
    # Strict XSD order: fill -> prstDash -> join -> headEnd -> tailEnd
    ln.append(_solid_fill(stroke_hex, stroke_op))
    if prst_dash != "solid":
        ln.append(_a("prstDash", {"val": prst_dash}))
    ln.append(_a("round"))

    for key, tag in (("begin_arrow", "headEnd"), ("end_arrow", "tailEnd")):
        arr = style.get(key)
        if arr:
            atype = ARROW_PRST_MAP.get(str(arr).lower())
            if atype:
                sz = int(style.get(f"{key}_size", 2))
                w_sz = "sm" if sz <= 1 else ("lg" if sz >= 4 else "med")
                ln.append(_a(tag, {"type": atype, "w": w_sz, "len": w_sz}))
    sp_pr.append(ln)


def _append_effects_el(sp_pr: etree._Element, style: dict, scale_emu_per_px: float) -> None:
    shadow = style.get("shadow")
    if not (shadow and isinstance(shadow, dict)):
        return
    eff = _a("effectLst")
    ox = float(shadow.get("offset_x_px", 3.0))
    oy = float(shadow.get("offset_y_px", 3.0))
    blur_px = float(shadow.get("blur_px", 4.0))
    dist_emu = max(0, int(round(math.hypot(ox, oy) * scale_emu_per_px)))
    blur_emu = max(0, int(round(blur_px * scale_emu_per_px)))
    dir_deg = math.degrees(math.atan2(oy, ox))
    shdw = _a(
        "outerShdw",
        {
            "blurRad": str(blur_emu),
            "dist": str(dist_emu),
            "dir": str(deg_to_rot(dir_deg)),
            "algn": "ctr",
            "rotWithShape": "0",
        },
    )
    shdw.append(_color_el(shadow.get("color", "#000000"), float(shadow.get("opacity", 0.25))))
    eff.append(shdw)
    sp_pr.append(eff)


def _xfrm_el(
    x: int,
    y: int,
    cx: int,
    cy: int,
    *,
    rot: int = 0,
    flip_h: bool = False,
    flip_v: bool = False,
) -> etree._Element:
    attrib: dict[str, str] = {}
    if rot:
        attrib["rot"] = str(int(rot))
    if flip_h:
        attrib["flipH"] = "1"
    if flip_v:
        attrib["flipV"] = "1"
    xfrm = _a("xfrm", attrib)
    xfrm.append(_a("off", {"x": str(int(x)), "y": str(int(y))}))
    xfrm.append(_a("ext", {"cx": str(max(0, int(cx))), "cy": str(max(0, int(cy)))}))
    return xfrm


def _cnvpr_el(sid: int, name: str, meta: dict) -> etree._Element:
    descr = json.dumps(meta, ensure_ascii=False, separators=(",", ":"))
    return _p("cNvPr", {"id": str(sid), "name": str(name), "descr": descr})


def _sample_cubic(
    p0: tuple[float, float],
    c1: tuple[float, float],
    c2: tuple[float, float],
    p3: tuple[float, float],
    steps: int = 12,
) -> list[tuple[float, float]]:
    out = []
    for i in range(1, steps + 1):
        t = i / steps
        mt = 1.0 - t
        out.append(
            (
                mt**3 * p0[0] + 3 * mt**2 * t * c1[0] + 3 * mt * t**2 * c2[0] + t**3 * p3[0],
                mt**3 * p0[1] + 3 * mt**2 * t * c1[1] + 3 * mt * t**2 * c2[1] + t**3 * p3[1],
            )
        )
    return out


def _cust_geom_el(*path_els: etree._Element) -> etree._Element:
    cg = _a("custGeom")
    cg.append(_a("avLst"))
    cg.append(_a("gdLst"))
    cg.append(_a("ahLst"))
    cg.append(_a("cxnLst"))
    cg.append(_a("rect", {"l": "l", "t": "t", "r": "r", "b": "b"}))
    pl = _a("pathLst")
    for p in path_els:
        pl.append(p)
    cg.append(pl)
    return cg


def _build_curly_brace_path(orientation: str = "top", coord: int = 100000) -> etree._Element:
    """Open 4-segment symmetric cubic Bezier curly brace matching ir_to_vsdx.py."""
    k = 0.552285
    r = 0.25

    def mp(u: float, v: float) -> tuple[int, int]:
        # In Y-down coordinates, 'top' tip points UP (y=0)
        if orientation == "bottom":
            return int(round(u * coord)), int(round(v * coord))
        if orientation == "left":
            return int(round((1.0 - v) * coord)), int(round(u * coord))
        if orientation == "right":
            return int(round(v * coord)), int(round(u * coord))
        return int(round(u * coord)), int(round((1.0 - v) * coord))

    segs = [
        ((0.0, 0.0), (0.0, 0.5 * k), (0.5 * r * (1 - k), 0.5), (r * 0.5, 0.5)),
        ((r * 0.5, 0.5), (0.5 - r * 0.5 * (1 - k), 0.5), (0.5, 0.5 + 0.5 * k), (0.5, 1.0)),
        ((0.5, 1.0), (0.5, 0.5 + 0.5 * k), (0.5 + r * 0.5 * (1 - k), 0.5), (1.0 - r * 0.5, 0.5)),
        ((1.0 - r * 0.5, 0.5), (1.0 - 0.5 * r * (1 - k), 0.5), (1.0, 0.5 * k), (1.0, 0.0)),
    ]
    path_el = _a("path", {"w": str(coord), "h": str(coord), "fill": "none"})
    mv = _a("moveTo")
    sx, sy = mp(*segs[0][0])
    mv.append(_a("pt", {"x": str(sx), "y": str(sy)}))
    path_el.append(mv)
    for _p0, c1, c2, p3 in segs:
        cb = _a("cubicBezTo")
        for u, v in (c1, c2, p3):
            px, py = mp(u, v)
            cb.append(_a("pt", {"x": str(px), "y": str(py)}))
        path_el.append(cb)
    return path_el


def _build_tx_body(
    text_item: dict,
    scale_emu_per_px: float,
    *,
    is_interior: bool,
) -> etree._Element:
    anchor_map = {"top": "t", "middle": "ctr", "center": "ctr", "bottom": "b"}
    algn_map = {"left": "l", "center": "ctr", "right": "r"}
    anchor_cfg = text_item.get("anchor") or {}
    v_align = anchor_map.get(str(anchor_cfg.get("v_align", "middle")).lower(), "ctr")
    h_align = algn_map.get(str(anchor_cfg.get("h_align", "center")).lower(), "ctr")
    wrap_val = "square" if is_interior else "none"

    tx = _p("txBody")
    bp = _a(
        "bodyPr",
        {
            "lIns": "0",
            "tIns": "0",
            "rIns": "0",
            "bIns": "0",
            "anchor": v_align,
            "wrap": wrap_val,
        },
    )
    bp.append(_a("noAutofit"))
    tx.append(bp)
    tx.append(_a("lstStyle"))

    # Split runs across explicit '\n' newlines into <a:p> paragraphs
    paragraphs: list[list[dict]] = [[]]
    for run in text_item.get("runs") or []:
        parts = str(run.get("text", "")).split("\n")
        for pi, part in enumerate(parts):
            if pi > 0:
                paragraphs.append([])
            if part:
                r_copy = dict(run)
                r_copy["text"] = part
                paragraphs[-1].append(r_copy)

    lh_pct = int(round(max(0.8, float(text_item.get("line_height", 1.12))) * 100000))
    for pruns in paragraphs:
        p_el = _a("p")
        ppr = _a("pPr", {"algn": h_align})
        ln_spc = _a("lnSpc")
        ln_spc.append(_a("spcPct", {"val": str(lh_pct)}))
        ppr.append(ln_spc)
        p_el.append(ppr)
        if not pruns:
            p_el.append(_a("endParaRPr", {"lang": "en-US", "sz": "1000"}))
        for run in pruns:
            r_el = _a("r")
            r_txt = str(run.get("text", ""))
            has_cjk = bool(re.search(r"[\u3400-\u9FFF\uF900-\uFAFF\u3000-\u303F\uFF00-\uFFEF]", r_txt))
            fs_pt = max(1.0, float(run.get("font_size_px", 12.0)) * (scale_emu_per_px / EMU_PER_PT))
            rpr_attrib: dict[str, str] = {
                "lang": "zh-CN" if has_cjk else "en-US",
                "sz": str(max(100, int(round(fs_pt * 100.0)))),
            }
            if run.get("bold"):
                rpr_attrib["b"] = "1"
            if run.get("italic"):
                rpr_attrib["i"] = "1"
            if run.get("underline"):
                rpr_attrib["u"] = "sng"
            if run.get("strikethrough"):
                rpr_attrib["strike"] = "sngStrike"
            script = str(run.get("script", "normal")).lower()
            if script == "sup":
                rpr_attrib["baseline"] = "30000"
            elif script == "sub":
                rpr_attrib["baseline"] = "-25000"
            rpr = _a("rPr", rpr_attrib)
            # Strict XSD order: solidFill -> latin -> ea -> cs
            rpr.append(_solid_fill(str(run.get("fill", "#000000")), float(run.get("opacity", 1.0))))
            fname = str(run.get("font_family", "Arial"))
            rpr.append(_a("latin", {"typeface": fname}))
            rpr.append(_a("ea", {"typeface": fname}))
            rpr.append(_a("cs", {"typeface": fname}))
            r_el.append(rpr)
            t_el = _a("t")
            t_el.text = str(run.get("text", ""))
            r_el.append(t_el)
            p_el.append(r_el)
        tx.append(p_el)
    return tx


def _build_empty_tx_body() -> etree._Element:
    tx = _p("txBody")
    tx.append(_a("bodyPr", {"lIns": "0", "tIns": "0", "rIns": "0", "bIns": "0", "anchor": "ctr"}))
    tx.append(_a("lstStyle"))
    p_el = _a("p")
    p_el.append(_a("endParaRPr", {"lang": "zh-CN", "sz": "1000"}))
    tx.append(p_el)
    return tx


def _build_custom_props_xml(props: dict[str, str]) -> bytes:
    root = etree.Element(f"{{{CP_CUST_NS}}}Properties", nsmap={None: CP_CUST_NS, "vt": VT_NS})
    for pid, (k, v) in enumerate(props.items(), start=2):
        prop = etree.SubElement(
            root,
            f"{{{CP_CUST_NS}}}property",
            {"fmtid": "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}", "pid": str(pid), "name": str(k)},
        )
        lp = etree.SubElement(prop, f"{{{VT_NS}}}lpwstr")
        lp.text = str(v)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _register_custom_props(package_files: dict[str, bytes], props: dict[str, str]) -> None:
    package_files["docProps/custom.xml"] = _build_custom_props_xml(props)

    # Ensure Content_Types override
    ct_root = etree.fromstring(package_files["[Content_Types].xml"])
    existing_ct = [el for el in ct_root if el.get("PartName") == "/docProps/custom.xml"]
    if not existing_ct:
        etree.SubElement(
            ct_root,
            f"{{{CT_NS}}}Override",
            {"PartName": "/docProps/custom.xml", "ContentType": CUSTOM_PROP_CT},
        )
        package_files["[Content_Types].xml"] = etree.tostring(
            ct_root, xml_declaration=True, encoding="UTF-8", standalone=True
        )

    # Ensure package _rels/.rels relationship
    rels_root = etree.fromstring(package_files["_rels/.rels"])
    existing_rel = [el for el in rels_root if el.get("Type") == CUSTOM_PROP_REL_TYPE]
    if not existing_rel:
        used_ids = {el.get("Id", "") for el in rels_root}
        idx = 1
        while f"rId{idx}" in used_ids:
            idx += 1
        etree.SubElement(
            rels_root,
            f"{{{REL_PKG_NS}}}Relationship",
            {"Id": f"rId{idx}", "Type": CUSTOM_PROP_REL_TYPE, "Target": "docProps/custom.xml"},
        )
        package_files["_rels/.rels"] = etree.tostring(
            rels_root, xml_declaration=True, encoding="UTF-8", standalone=True
        )


def _ensure_ct_default(package_files: dict[str, bytes], ext: str, content_type: str) -> None:
    ct_root = etree.fromstring(package_files["[Content_Types].xml"])
    for el in ct_root:
        if etree.QName(el.tag).localname == "Default" and (el.get("Extension") or "").lower() == ext.lower():
            return
    ct_root.insert(0, etree.Element(f"{{{CT_NS}}}Default", {"Extension": ext, "ContentType": content_type}))
    package_files["[Content_Types].xml"] = etree.tostring(
        ct_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )


def _add_slide_rel(package_files: dict[str, bytes], rel_type: str, target: str) -> str:
    rels_key = "ppt/slides/_rels/slide1.xml.rels"
    rels_root = etree.fromstring(package_files[rels_key])
    used = {el.get("Id", "") for el in rels_root}
    idx = 1
    while f"rId{idx}" in used:
        idx += 1
    rid = f"rId{idx}"
    etree.SubElement(
        rels_root,
        f"{{{REL_PKG_NS}}}Relationship",
        {"Id": rid, "Type": rel_type, "Target": target},
    )
    package_files[rels_key] = etree.tostring(
        rels_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    return rid


def _make_sp(
    sid: int,
    name: str,
    meta: dict,
    x: int,
    y: int,
    cx: int,
    cy: int,
    geom_el: etree._Element,
    style: dict,
    scale_emu_per_px: float,
    *,
    rot: int = 0,
    flip_h: bool = False,
    flip_v: bool = False,
    force_no_fill: bool = False,
    tx_body: etree._Element | None = None,
) -> etree._Element:
    sp = _p("sp")
    nv = _p("nvSpPr")
    nv.append(_cnvpr_el(sid, name, meta))
    nv.append(_p("cNvSpPr"))
    nv.append(_p("nvPr"))
    sp.append(nv)

    sp_pr = _p("spPr")
    sp_pr.append(_xfrm_el(x, y, cx, cy, rot=rot, flip_h=flip_h, flip_v=flip_v))
    sp_pr.append(geom_el)
    _append_fill_el(sp_pr, style, force_no_fill=force_no_fill)
    _append_ln_el(sp_pr, style, scale_emu_per_px)
    _append_effects_el(sp_pr, style, scale_emu_per_px)
    sp.append(sp_pr)
    sp.append(tx_body if tx_body is not None else _build_empty_tx_body())
    return sp


def _make_omml_sp(
    sid: int,
    name: str,
    meta: dict,
    x: int,
    y: int,
    cx: int,
    cy: int,
    omml_xml: str,
    fallback_text: str,
) -> etree._Element:
    sp = _p("sp")
    nv = _p("nvSpPr")
    nv.append(_cnvpr_el(sid, name, meta))
    nv.append(_p("cNvSpPr", {"txBox": "1"}))
    nv.append(_p("nvPr"))
    sp.append(nv)

    sp_pr = _p("spPr")
    sp_pr.append(_xfrm_el(x, y, cx, cy))
    prst = _a("prstGeom", {"prst": "rect"})
    prst.append(_a("avLst"))
    sp_pr.append(prst)
    sp_pr.append(_a("noFill"))
    ln = _a("ln")
    ln.append(_a("noFill"))
    sp_pr.append(ln)
    sp.append(sp_pr)

    tx = _p("txBody")
    bp = _a("bodyPr", {"lIns": "0", "tIns": "0", "rIns": "0", "bIns": "0", "anchor": "ctr", "wrap": "none"})
    bp.append(_a("noAutofit"))
    tx.append(bp)
    tx.append(_a("lstStyle"))

    p_el = _a("p")
    p_el.append(_a("pPr", {"algn": "ctr"}))
    ac = etree.Element(f"{{{MC_NS}}}AlternateContent", nsmap={"mc": MC_NS, "a14": A14_NS, "m": M_NS})
    choice = etree.SubElement(ac, f"{{{MC_NS}}}Choice", {"Requires": "a14"})
    a14_m = etree.SubElement(choice, f"{{{A14_NS}}}m")
    math_node = etree.fromstring(omml_xml.encode("utf-8"))
    if etree.QName(math_node.tag).localname == "oMath":
        omp = etree.SubElement(a14_m, f"{{{M_NS}}}oMathPara")
        omp.append(math_node)
    else:
        a14_m.append(math_node)
    fb = etree.SubElement(ac, f"{{{MC_NS}}}Fallback")
    r_el = etree.SubElement(fb, f"{{{A_NS}}}r")
    rpr = etree.SubElement(r_el, f"{{{A_NS}}}rPr", {"lang": "en-US", "sz": "1400"})
    rpr.append(_solid_fill("#111111"))
    rpr.append(_a("latin", {"typeface": "Cambria Math"}))
    t_el = etree.SubElement(r_el, f"{{{A_NS}}}t")
    t_el.text = fallback_text
    p_el.append(ac)
    tx.append(p_el)
    sp.append(tx)
    return sp


def _make_native_table(
    sid: int,
    name: str,
    meta: dict,
    el: dict,
    texts_by_id: dict[str, dict],
    px_to_emu_x,
    px_to_emu_y,
    scale_emu_per_px: float,
) -> etree._Element | None:
    cells = el.get("cells") or []
    if not cells:
        return None
    # Group cells into rows by rounded top y coordinate
    rows_dict: dict[int, list[dict]] = {}
    for c in cells:
        ry = int(round(float(c["bbox"][1]) / 4.0))
        rows_dict.setdefault(ry, []).append(c)
    sorted_rows = [sorted(r, key=lambda c: float(c["bbox"][0])) for _, r in sorted(rows_dict.items())]
    col_counts = {len(r) for r in sorted_rows}
    if len(col_counts) != 1:
        return None  # Irregular grid -> fall back to <p:grpSp>
    ncols = next(iter(col_counts))
    if ncols == 0:
        return None

    gx = px_to_emu_x(el["bbox"][0])
    gy = px_to_emu_y(el["bbox"][1])
    gcx = max(1, int(round(float(el["bbox"][2]) * scale_emu_per_px)))
    gcy = max(1, int(round(float(el["bbox"][3]) * scale_emu_per_px)))

    gf = _p("graphicFrame")
    nv = _p("nvGraphicFramePr")
    nv.append(_cnvpr_el(sid, name, meta))
    nv.append(_p("cNvGraphicFramePr"))
    nv.append(_p("nvPr"))
    gf.append(nv)
    gf.append(_xfrm_el(gx, gy, gcx, gcy))

    graphic = _a("graphic")
    gd = _a("graphicData", {"uri": "http://schemas.openxmlformats.org/drawingml/2006/table"})
    tbl = _a("tbl")
    tbl_pr = _a("tblPr", {"firstRow": "0", "bandRow": "0"})
    tbl.append(tbl_pr)
    grid = _a("tblGrid")
    for ci in range(ncols):
        cw = max(1, int(round(float(sorted_rows[0][ci]["bbox"][2]) * scale_emu_per_px)))
        grid.append(_a("gridCol", {"w": str(cw)}))
    tbl.append(grid)

    for row_cells in sorted_rows:
        rh = max(1, int(round(float(row_cells[0]["bbox"][3]) * scale_emu_per_px)))
        tr = _a("tr", {"h": str(rh)})
        for c in row_cells:
            tc = _a("tc")
            t_ref = c.get("text_ref")
            if t_ref and str(t_ref) in texts_by_id:
                tx_body = _build_tx_body(texts_by_id[str(t_ref)], scale_emu_per_px, is_interior=True)
                # Convert p:txBody -> a:txBody inside table cell
                a_tx = _a("txBody")
                for child in tx_body:
                    a_tx.append(child)
                tc.append(a_tx)
            else:
                a_tx = _a("txBody")
                a_tx.append(_a("bodyPr", {"lIns": "0", "tIns": "0", "rIns": "0", "bIns": "0"}))
                a_tx.append(_a("lstStyle"))
                a_tx.append(_a("p"))
                tc.append(a_tx)
            tc_pr = _a("tcPr", {"marL": "0", "marR": "0", "marT": "0", "marB": "0", "anchor": "ctr"})
            st = c.get("style") or el.get("style") or {}
            _append_fill_el(tc_pr, st)
            tc.append(tc_pr)
            tr.append(tc)
        tbl.append(tr)

    gd.append(tbl)
    graphic.append(gd)
    gf.append(graphic)
    return gf


def compile_ir_to_pptx(
    ir: dict,
    text_manifest: dict | None,
    output_pptx: Path,
    *,
    profile: str = "fidelity_first",
    slide_preset: str = "auto_standard",
    native_ppt_table: bool = False,
    seed_pptx: Path = DEFAULT_SEED,
    polyline_fallback: bool = False,
    ir_cache_out: Path | None = None,
    word_app=None,
    ppt_app=None,
) -> dict:
    """Compile normalized IR + text manifest v2 into a valid Office16 .pptx file."""
    if profile not in ("fidelity_first", "editability_first"):
        raise ValueError(f"Unsupported profile: {profile!r}")
    if not seed_pptx.is_file():
        raise FileNotFoundError(f"PPTX seed template not found: {seed_pptx}")

    norm = normalize_ir(ir, text_manifest)
    if ir_cache_out is not None:
        ir_cache_out.parent.mkdir(parents=True, exist_ok=True)
        ir_cache_out.write_text(json.dumps(norm, ensure_ascii=False, indent=2), encoding="utf-8")

    canvas = norm["canvas"]
    w_px = float(canvas["width_px"])
    h_px = float(canvas["height_px"])
    vp = compute_slide_viewport(w_px, h_px, slide_preset=slide_preset)
    slide_w = int(vp["slide_w_emu"])
    slide_h = int(vp["slide_h_emu"])
    cx_off = int(vp["content_x_emu"])
    cy_off = int(vp["content_y_emu"])
    cw_emu = int(vp["content_w_emu"])
    ch_emu = int(vp["content_h_emu"])
    scale = float(vp["scale_emu_per_px"])

    def px_to_x(x: float) -> int:
        return int(round(cx_off + float(x) * scale))

    def px_to_y(y: float) -> int:
        return int(round(cy_off + float(y) * scale))

    def px_len(v: float) -> int:
        return max(1, int(round(float(v) * scale)))

    norm_tm = norm.get("normalized_text_manifest")
    tm_sha = ""
    if norm_tm:
        tm_sha = hashlib.sha256(
            json.dumps(norm_tm, sort_keys=True, ensure_ascii=False).encode("utf-8")
        ).hexdigest()[:16]

    texts_by_id: dict[str, dict] = {}
    standalone_texts: list[dict] = []
    if norm_tm:
        for item in norm_tm.get("text_elements", []):
            texts_by_id[str(item["id"])] = item
            bmode = str((item.get("binding") or {}).get("mode", "standalone"))
            if bmode != "shape_interior":
                standalone_texts.append(item)

    with zipfile.ZipFile(seed_pptx, "r") as zin:
        package_files = {name: zin.read(name) for name in zin.namelist()}

    # Update slide size in ppt/presentation.xml
    pres_root = etree.fromstring(package_files["ppt/presentation.xml"])
    sld_sz = pres_root.find(f"{{{P_NS}}}sldSz")
    if sld_sz is not None:
        sld_sz.set("cx", str(slide_w))
        sld_sz.set("cy", str(slide_h))
        sld_sz.set("type", "custom")
    package_files["ppt/presentation.xml"] = etree.tostring(
        pres_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    # Register DfT metadata in docProps/custom.xml
    _register_custom_props(
        package_files,
        {
            "SourceWidthPx": fmt_num(w_px),
            "SourceHeightPx": fmt_num(h_px),
            "ScalePxPerInch": fmt_num(EMU_PER_IN / max(scale, 1e-9)),
            "TextManifestSha256": tm_sha,
            "QA_RouteMode": str(norm.get("mode", "semantic")),
            "QA_Profile": profile,
            "SlidePreset": str(vp["resolved_preset"]),
            "ContentX_EMU": str(cx_off),
            "ContentY_EMU": str(cy_off),
            "ContentW_EMU": str(cw_emu),
            "ContentH_EMU": str(ch_emu),
        },
    )

    # Prepare slide1 spTree
    slide_root = etree.fromstring(package_files["ppt/slides/slide1.xml"])
    sp_tree = slide_root.find(f".//{{{P_NS}}}spTree")
    assert sp_tree is not None

    next_id = 2  # id=1 reserved for nvGrpSpPr

    def alloc_id() -> int:
        nonlocal next_id
        val = next_id
        next_id += 1
        return val

    shape_id_map: dict[str, int] = {}
    shape_geom_map: dict[str, tuple[int, int, int, int, str]] = {}  # id -> (x, y, cx, cy, shape_type)
    connectors_to_emit: list[dict] = []
    aux_count = 0

    elements_sorted = sorted(norm.get("elements", []), key=lambda e: int(e.get("z_index", 100)))

    # Pre-index standalone texts attached to a group_id so they move with their parent <p:grpSp>
    grouped_standalone_texts: dict[str, list[dict]] = {}
    root_standalone_texts: list[dict] = []
    for _ti in standalone_texts:
        _gid = _ti.get("group_id")
        if _gid:
            grouped_standalone_texts.setdefault(str(_gid), []).append(_ti)
        else:
            root_standalone_texts.append(_ti)

    def _emit_pptx_standalone_text_into(t_item: dict, parent_el: etree._Element) -> None:
        tid = str(t_item["id"])
        bx, by, bw, bh = [float(v) for v in t_item["source_bbox"]]
        rot = deg_to_rot(float(t_item.get("rotation_deg", 0.0)))
        box_style = t_item.get("box_style") or {}
        t_style: dict = {
            "fill": box_style.get("fill"),
            "fill_opacity": float(box_style.get("opacity", 1.0)),
            "stroke": box_style.get("stroke"),
            "stroke_width": float(box_style.get("stroke_width", 0.0)),
        }
        sid = alloc_id()
        tmeta = {"qa_source_id": tid, "qa_role": "text", "qa_origin": "semantic_native", "qa_z_index": int(t_item.get("z_index", 400))}
        geom = _a("prstGeom", {"prst": "rect"})
        geom.append(_a("avLst"))
        parent_el.append(
            _make_sp(
                sid, tid, tmeta,
                px_to_x(bx), px_to_y(by), px_len(bw), px_len(bh),
                geom, t_style, scale, rot=rot,
                force_no_fill=(t_style["fill"] is None),
                tx_body=_build_tx_body(t_item, scale, is_interior=False),
            )
        )

    def _emit_pptx_group(grp_el: dict) -> etree._Element:
        geid = str(grp_el["id"])
        gname = str(grp_el.get("name") or geid)
        grole = str(grp_el.get("qa_role", "component"))
        gorigin = str(grp_el.get("origin", "semantic_native"))
        gz = int(grp_el.get("z_index", 100))
        gmeta = {"qa_source_id": geid, "qa_role": grole, "qa_origin": gorigin, "qa_z_index": gz}
        bx, by, bw, bh = [float(v) for v in grp_el["bbox"]]
        gx, gy, gcx, gcy = px_to_x(bx), px_to_y(by), px_len(bw), px_len(bh)
        gid = alloc_id()
        shape_id_map[geid] = gid
        shape_geom_map[geid] = (gx, gy, gcx, gcy, "rect")

        grp = _p("grpSp")
        nvg = _p("nvGrpSpPr")
        nvg.append(_cnvpr_el(gid, gname, gmeta))
        nvg.append(_p("cNvGrpSpPr"))
        nvg.append(_p("nvPr"))
        grp.append(nvg)
        gsp_pr = _p("grpSpPr")
        gxf = _a("xfrm")
        # off == chOff and ext == chExt keeps all nested slide-global EMUs exact
        gxf.append(_a("off", {"x": str(gx), "y": str(gy)}))
        gxf.append(_a("ext", {"cx": str(gcx), "cy": str(gcy)}))
        gxf.append(_a("chOff", {"x": str(gx), "y": str(gy)}))
        gxf.append(_a("chExt", {"cx": str(gcx), "cy": str(gcy)}))
        gsp_pr.append(gxf)
        grp.append(gsp_pr)

        for ch in sorted(grp_el.get("children") or [], key=lambda c: int(c.get("z_index", 0))):
            ck = ch["kind"]
            ceid = str(ch["id"])
            crole = str(ch.get("qa_role", "node"))
            corigin = str(ch.get("origin", "semantic_native"))
            cz = int(ch.get("z_index", gz))
            crot = deg_to_rot(float(ch.get("rotation_deg", 0.0)))
            cstyle = ch.get("style") or {}
            cmeta = {"qa_source_id": ceid, "qa_role": crole, "qa_origin": corigin, "qa_z_index": cz}
            if ck == "group":
                grp.append(_emit_pptx_group(ch))
            elif ck in ("shape", "container"):
                cbx, cby, cbw, cbh = [float(v) for v in ch["bbox"]]
                csid = alloc_id()
                cstype = str(ch.get("shape_type", "rect")).lower()
                shape_id_map[ceid] = csid
                shape_geom_map[ceid] = (px_to_x(cbx), px_to_y(cby), px_len(cbw), px_len(cbh), cstype)
                if cstype == "round_rect":
                    rad_px = float(ch.get("corner_radius_px", min(cbw, cbh) * 0.12))
                    adj = max(0, min(50000, int(round((rad_px / max(min(cbw, cbh), 1e-4)) * 100000.0))))
                    cgeom = _a("prstGeom", {"prst": "roundRect"})
                    cav = _a("avLst")
                    cav.append(_a("gd", {"name": "adj", "fmla": f"val {adj}"}))
                    cgeom.append(cav)
                elif cstype == "ellipse":
                    cgeom = _a("prstGeom", {"prst": "ellipse"})
                    cgeom.append(_a("avLst"))
                else:
                    cgeom = _a("prstGeom", {"prst": "rect"})
                    cgeom.append(_a("avLst"))
                t_ref = ch.get("text_ref")
                ctx = _build_tx_body(texts_by_id[str(t_ref)], scale, is_interior=True) if (t_ref and str(t_ref) in texts_by_id) else None
                grp.append(_make_sp(csid, ceid, cmeta, px_to_x(cbx), px_to_y(cby), px_len(cbw), px_len(cbh), cgeom, cstyle, scale, rot=crot, tx_body=ctx))
            elif ck == "freeform_path":
                subpaths = ch.get("subpaths") or []
                all_xy = [
                    (px_to_x(p[hk][0]), px_to_y(p[hk][1]))
                    for sp_d in subpaths for p in sp_d.get("points") or [] for hk in ("a", "l", "r") if hk in p
                ]
                if len(all_xy) < 2:
                    continue
                mnx, mxx = min(pt[0] for pt in all_xy), max(pt[0] for pt in all_xy)
                mny, mxy = min(pt[1] for pt in all_xy), max(pt[1] for pt in all_xy)
                cx_e, cy_e = max(1, mxx - mnx), max(1, mxy - mny)
                has_closed = any(bool(sp_d.get("closed")) for sp_d in subpaths)
                is_open_only = bool(ch.get("no_fill", False)) or (not has_closed)
                p_list = []
                for sp_d in subpaths:
                    pts = sp_d.get("points") or []
                    if len(pts) < 2:
                        continue
                    is_cl = bool(sp_d.get("closed"))
                    p_el = _a("path", {"w": str(cx_e), "h": str(cy_e), "fill": "norm" if (is_cl and not is_open_only) else "none"})
                    mv = _a("moveTo")
                    mv.append(_a("pt", {"x": str(px_to_x(pts[0]["a"][0]) - mnx), "y": str(px_to_y(pts[0]["a"][1]) - mny)}))
                    p_el.append(mv)
                    def _emit_seg_p(prev_p, curr_p, _pel=p_el, _mnx=mnx, _mny=mny):
                        p0 = (px_to_x(prev_p["a"][0]) - _mnx, px_to_y(prev_p["a"][1]) - _mny)
                        r0 = (px_to_x(prev_p.get("r", prev_p["a"])[0]) - _mnx, px_to_y(prev_p.get("r", prev_p["a"])[1]) - _mny)
                        l1 = (px_to_x(curr_p.get("l", curr_p["a"])[0]) - _mnx, px_to_y(curr_p.get("l", curr_p["a"])[1]) - _mny)
                        p3 = (px_to_x(curr_p["a"][0]) - _mnx, px_to_y(curr_p["a"][1]) - _mny)
                        if math.hypot(r0[0] - p0[0], r0[1] - p0[1]) < 2 and math.hypot(l1[0] - p3[0], l1[1] - p3[1]) < 2:
                            ln = _a("lnTo")
                            ln.append(_a("pt", {"x": str(p3[0]), "y": str(p3[1])}))
                            _pel.append(ln)
                        else:
                            cb = _a("cubicBezTo")
                            cb.append(_a("pt", {"x": str(r0[0]), "y": str(r0[1])}))
                            cb.append(_a("pt", {"x": str(l1[0]), "y": str(l1[1])}))
                            cb.append(_a("pt", {"x": str(p3[0]), "y": str(p3[1])}))
                            _pel.append(cb)
                    for si in range(1, len(pts)):
                        _emit_seg_p(pts[si - 1], pts[si])
                    if is_cl:
                        _emit_seg_p(pts[-1], pts[0])
                        p_el.append(_a("close"))
                    p_list.append(p_el)
                if not p_list:
                    continue
                csid = alloc_id()
                cgeom = _cust_geom_el(*p_list)
                grp.append(_make_sp(csid, ceid, cmeta, mnx, mny, cx_e, cy_e, cgeom, cstyle, scale, rot=crot, force_no_fill=is_open_only))
            elif ck == "connector":
                wps = [(float(p[0]), float(p[1])) for p in (ch.get("waypoints") or [])]
                if len(wps) < 2:
                    continue
                pts_emu = [(px_to_x(p[0]), px_to_y(p[1])) for p in wps]
                mnx = min(p[0] for p in pts_emu)
                mny = min(p[1] for p in pts_emu)
                cx_e = max(1, max(p[0] for p in pts_emu) - mnx)
                cy_e = max(1, max(p[1] for p in pts_emu) - mny)
                p_el = _a("path", {"w": str(cx_e), "h": str(cy_e), "fill": "none"})
                mv = _a("moveTo")
                mv.append(_a("pt", {"x": str(pts_emu[0][0] - mnx), "y": str(pts_emu[0][1] - mny)}))
                p_el.append(mv)
                for p in pts_emu[1:]:
                    ln = _a("lnTo")
                    ln.append(_a("pt", {"x": str(p[0] - mnx), "y": str(p[1] - mny)}))
                    p_el.append(ln)
                cid = alloc_id()
                grp.append(_make_sp(cid, ceid, cmeta, mnx, mny, cx_e, cy_e, _cust_geom_el(p_el), cstyle, scale, force_no_fill=True))

        for ti in sorted(grouped_standalone_texts.get(geid, []), key=lambda x: int(x.get("z_index", 400))):
            _emit_pptx_standalone_text_into(ti, grp)

        return grp

    with tempfile.TemporaryDirectory(prefix="pptx_aux_") as aux_td:
        aux_dir = Path(aux_td)

        # Pass 1: non-connector shapes (and nested groups)
        for el in elements_sorted:
            kind = el["kind"]
            if kind == "group":
                sp_tree.append(_emit_pptx_group(el))
                continue
            if kind == "connector":
                connectors_to_emit.append(el)
                continue

            eid = str(el["id"])
            role = str(el.get("qa_role", "node"))
            origin = str(el.get("origin", "semantic_native"))
            z_idx = int(el.get("z_index", 100))
            rot = deg_to_rot(float(el.get("rotation_deg", 0.0)))
            style = el.get("style") or {}
            meta = {"qa_source_id": eid, "qa_role": role, "qa_origin": origin, "qa_z_index": z_idx}

            if kind in ("shape", "container"):
                bx, by, bw, bh = [float(v) for v in el["bbox"]]
                x_e, y_e, cx_e, cy_e = px_to_x(bx), px_to_y(by), px_len(bw), px_len(bh)
                stype = str(el.get("shape_type", "rect"))
                force_no_fill = False

                if stype == "rect":
                    geom = _a("prstGeom", {"prst": "rect"})
                    geom.append(_a("avLst"))
                elif stype == "round_rect":
                    geom = _a("prstGeom", {"prst": "roundRect"})
                    av = _a("avLst")
                    rad_px = float(el.get("corner_radius_px", min(bw, bh) * 0.12))
                    adj = max(0, min(50000, int(round((rad_px / max(min(bw, bh), 1e-4)) * 100000.0))))
                    av.append(_a("gd", {"name": "adj", "fmla": f"val {adj}"}))
                    geom.append(av)
                elif stype == "ellipse":
                    geom = _a("prstGeom", {"prst": "ellipse"})
                    geom.append(_a("avLst"))
                elif stype == "chevron":
                    geom = _a("prstGeom", {"prst": "chevron"})
                    av = _a("avLst")
                    tip_px = float(el.get("chevron_depth_px", min(bw, bh) * 0.28))
                    adj = max(0, min(100000, int(round((tip_px / max(min(bw, bh), 1e-4)) * 100000.0))))
                    av.append(_a("gd", {"name": "adj", "fmla": f"val {adj}"}))
                    geom.append(av)
                elif stype == "block_arrow":
                    geom = _a("prstGeom", {"prst": "rightArrow"})
                    geom.append(_a("avLst"))
                elif stype == "brace_curly":
                    orient = str(el.get("orientation", "top")).lower()
                    if profile == "editability_first" and orient in ("left", "right"):
                        geom = _a("prstGeom", {"prst": "leftBrace" if orient == "left" else "rightBrace"})
                        geom.append(_a("avLst"))
                    else:
                        geom = _cust_geom_el(_build_curly_brace_path(orient))
                    force_no_fill = True
                elif stype == "axis":
                    p_el = _a("path", {"w": "100000", "h": "100000", "fill": "none"})
                    mv = _a("moveTo")
                    mv.append(_a("pt", {"x": "0", "y": "0"}))
                    ln1 = _a("lnTo")
                    ln1.append(_a("pt", {"x": "0", "y": "100000"}))
                    ln2 = _a("lnTo")
                    ln2.append(_a("pt", {"x": "100000", "y": "100000"}))
                    p_el.extend([mv, ln1, ln2])
                    geom = _cust_geom_el(p_el)
                    force_no_fill = True
                elif stype == "error_bar":
                    p_el = _a("path", {"w": "100000", "h": "100000", "fill": "none"})
                    for x0, y0, x1, y1 in ((50000, 0, 50000, 100000), (0, 0, 100000, 0), (0, 100000, 100000, 100000)):
                        mv = _a("moveTo")
                        mv.append(_a("pt", {"x": str(x0), "y": str(y0)}))
                        ln = _a("lnTo")
                        ln.append(_a("pt", {"x": str(x1), "y": str(y1)}))
                        p_el.extend([mv, ln])
                    geom = _cust_geom_el(p_el)
                    force_no_fill = True
                else:
                    geom = _a("prstGeom", {"prst": "rect"})
                    geom.append(_a("avLst"))

                t_ref = el.get("text_ref")
                tx_body = None
                if t_ref and str(t_ref) in texts_by_id:
                    tx_body = _build_tx_body(texts_by_id[str(t_ref)], scale, is_interior=True)

                sid = alloc_id()
                shape_id_map[eid] = sid
                shape_geom_map[eid] = (x_e, y_e, cx_e, cy_e, stype)
                sp_tree.append(
                    _make_sp(
                        sid,
                        eid,
                        meta,
                        x_e,
                        y_e,
                        cx_e,
                        cy_e,
                        geom,
                        style,
                        scale,
                        rot=rot,
                        force_no_fill=force_no_fill,
                        tx_body=tx_body,
                    )
                )

            elif kind == "table_grid":
                if native_ppt_table:
                    gid = alloc_id()
                    gf = _make_native_table(gid, eid, meta, el, texts_by_id, px_to_x, px_to_y, scale)
                    if gf is not None:
                        shape_id_map[eid] = gid
                        sp_tree.append(gf)
                        continue
                # Default: <p:grpSp> with individual native <p:sp> cells
                bx, by, bw, bh = [float(v) for v in el["bbox"]]
                gx, gy, gcx, gcy = px_to_x(bx), px_to_y(by), px_len(bw), px_len(bh)
                gid = alloc_id()
                shape_id_map[eid] = gid
                grp = _p("grpSp")
                nvg = _p("nvGrpSpPr")
                nvg.append(_cnvpr_el(gid, eid, meta))
                nvg.append(_p("cNvGrpSpPr"))
                nvg.append(_p("nvPr"))
                grp.append(nvg)
                gsp_pr = _p("grpSpPr")
                gxf = _a("xfrm")
                gxf.append(_a("off", {"x": str(gx), "y": str(gy)}))
                gxf.append(_a("ext", {"cx": str(gcx), "cy": str(gcy)}))
                gxf.append(_a("chOff", {"x": str(gx), "y": str(gy)}))
                gxf.append(_a("chExt", {"cx": str(gcx), "cy": str(gcy)}))
                gsp_pr.append(gxf)
                grp.append(gsp_pr)
                for cell in el.get("cells") or []:
                    cbx, cby, cbw, cbh = [float(v) for v in cell["bbox"]]
                    cid = str(cell["id"])
                    csid = alloc_id()
                    shape_id_map[cid] = csid
                    cmeta = {"qa_source_id": cid, "qa_role": "node", "qa_origin": origin, "qa_z_index": z_idx}
                    cg = _a("prstGeom", {"prst": "rect"})
                    cg.append(_a("avLst"))
                    t_ref = cell.get("text_ref")
                    ctx = _build_tx_body(texts_by_id[str(t_ref)], scale, is_interior=True) if (t_ref and str(t_ref) in texts_by_id) else None
                    grp.append(
                        _make_sp(
                            csid,
                            cid,
                            cmeta,
                            px_to_x(cbx),
                            px_to_y(cby),
                            px_len(cbw),
                            px_len(cbh),
                            cg,
                            cell.get("style") or style,
                            scale,
                            tx_body=ctx,
                        )
                    )
                sp_tree.append(grp)

            elif kind == "freeform_path":
                subpaths = el.get("subpaths") or []
                all_xy: list[tuple[int, int]] = []
                for sp_d in subpaths:
                    for p in sp_d.get("points") or []:
                        for hkey in ("a", "l", "r"):
                            if hkey in p:
                                all_xy.append((px_to_x(p[hkey][0]), px_to_y(p[hkey][1])))
                if len(all_xy) < 2:
                    continue
                min_x = min(pt[0] for pt in all_xy)
                max_x = max(pt[0] for pt in all_xy)
                min_y = min(pt[1] for pt in all_xy)
                max_y = max(pt[1] for pt in all_xy)
                cx_e = max(1, max_x - min_x)
                cy_e = max(1, max_y - min_y)

                has_closed = any(bool(sp_d.get("closed")) for sp_d in subpaths)
                is_open_only = bool(el.get("no_fill", False)) or (not has_closed)
                coord = 100000
                p_attrib = {"w": str(coord), "h": str(coord)}
                if is_open_only:
                    p_attrib["fill"] = "none"
                # CRITICAL compound hole rule: ALL closed subpaths in ONE <a:path> inside ONE <p:sp>!
                path_el = _a("path", p_attrib)

                def to_local(xy) -> tuple[int, int]:
                    lx = int(round(((px_to_x(xy[0]) - min_x) / cx_e) * coord))
                    ly = int(round(((px_to_y(xy[1]) - min_y) / cy_e) * coord))
                    return lx, ly

                for sp_d in subpaths:
                    pts = sp_d.get("points") or []
                    if len(pts) < 2:
                        continue
                    is_closed = bool(sp_d.get("closed"))
                    p0x, p0y = to_local(pts[0]["a"])
                    mv = _a("moveTo")
                    mv.append(_a("pt", {"x": str(p0x), "y": str(p0y)}))
                    path_el.append(mv)

                    def emit_seg(prev_p: dict, curr_p: dict) -> None:
                        p0 = to_local(prev_p["a"])
                        r0 = to_local(prev_p.get("r", prev_p["a"]))
                        l1 = to_local(curr_p.get("l", curr_p["a"]))
                        p3 = to_local(curr_p["a"])
                        is_line = (r0 == p0) and (l1 == p3)
                        if is_line:
                            ln = _a("lnTo")
                            ln.append(_a("pt", {"x": str(p3[0]), "y": str(p3[1])}))
                            path_el.append(ln)
                        elif polyline_fallback:
                            for qx, qy in _sample_cubic(p0, r0, l1, p3, steps=12):
                                ln = _a("lnTo")
                                ln.append(_a("pt", {"x": str(int(round(qx))), "y": str(int(round(qy)))}))
                                path_el.append(ln)
                        else:
                            cb = _a("cubicBezTo")
                            for qx, qy in (r0, l1, p3):
                                cb.append(_a("pt", {"x": str(qx), "y": str(qy)}))
                            path_el.append(cb)

                    for i in range(1, len(pts)):
                        emit_seg(pts[i - 1], pts[i])
                    if is_closed:
                        emit_seg(pts[-1], pts[0])
                        path_el.append(_a("close"))

                sid = alloc_id()
                shape_id_map[eid] = sid
                shape_geom_map[eid] = (min_x, min_y, cx_e, cy_e, "freeform")
                sp_tree.append(
                    _make_sp(
                        sid,
                        eid,
                        meta,
                        min_x,
                        min_y,
                        cx_e,
                        cy_e,
                        _cust_geom_el(path_el),
                        style,
                        scale,
                        rot=rot,
                        force_no_fill=is_open_only,
                    )
                )

            elif kind == "aux_vector":
                from office_aux_bridge import export_omml_equation_emf, export_omml_equation_xml, export_ppt_effect_emf

                bx, by, bw, bh = [float(v) for v in el["bbox"]]
                x_e, y_e, cx_e, cy_e = px_to_x(bx), px_to_y(by), px_len(bw), px_len(bh)
                aux_kind = str(el.get("aux_kind", "omml_equation"))
                latex_src = str(el.get("latex", el.get("linear_math", "")))
                ameta = {
                    "qa_source_id": eid,
                    "qa_role": role,
                    "qa_origin": "office_aux_vector",
                    "qa_z_index": z_idx,
                    "latex": latex_src,
                }
                linear_math = str(el.get("linear_math") or latex_src)
                fs_pt = max(10.0, float(el.get("font_size_pt", 18.0)))
                col_hex = str(el.get("color", "#111111"))

                sid = alloc_id()
                shape_id_map[eid] = sid
                emitted_omml = False
                if aux_kind == "omml_equation":
                    omml_xml = export_omml_equation_xml(
                        linear_math,
                        font_size_pt=fs_pt,
                        color_hex=col_hex,
                        word_app=word_app,
                    )
                    if omml_xml:
                        sp_tree.append(_make_omml_sp(sid, eid, ameta, x_e, y_e, cx_e, cy_e, omml_xml, linear_math))
                        emitted_omml = True
                        aux_count += 1

                if not emitted_omml:
                    emf_path = aux_dir / f"aux_{aux_count + 1:03d}.emf"
                    if aux_kind == "omml_equation":
                        export_omml_equation_emf(
                            linear_math,
                            emf_path,
                            font_size_pt=fs_pt,
                            color_hex=col_hex,
                            word_app=word_app,
                            ppt_app=ppt_app,
                        )
                    else:
                        export_ppt_effect_emf(el.get("ppt_spec") or {}, emf_path, ppt_app=ppt_app)
                    media_name = f"ppt/media/aux_{aux_count + 1:03d}.emf"
                    package_files[media_name] = emf_path.read_bytes()
                    _ensure_ct_default(package_files, "emf", "image/x-emf")
                    rid = _add_slide_rel(package_files, IMAGE_REL_TYPE, f"../media/aux_{aux_count + 1:03d}.emf")
                    pic = _p("pic")
                    nvp = _p("nvPicPr")
                    nvp.append(_cnvpr_el(sid, eid, ameta))
                    c_nv = _p("cNvPicPr")
                    c_nv.append(_a("picLocks", {"noChangeAspect": "1"}))
                    nvp.append(c_nv)
                    nvp.append(_p("nvPr"))
                    pic.append(nvp)
                    bf = _p("blipFill")
                    bf.append(_a("blip", {f"{{{R_NS}}}embed": rid}))
                    stretch = _a("stretch")
                    stretch.append(_a("fillRect"))
                    bf.append(stretch)
                    pic.append(bf)
                    psp = _p("spPr")
                    psp.append(_xfrm_el(x_e, y_e, cx_e, cy_e))
                    prst = _a("prstGeom", {"prst": "rect"})
                    prst.append(_a("avLst"))
                    psp.append(prst)
                    pic.append(psp)
                    sp_tree.append(pic)
                    aux_count += 1

        # Pass 2: 1D Connectors
        for el in connectors_to_emit:
            eid = str(el["id"])
            role = str(el.get("qa_role", "connector"))
            origin = str(el.get("origin", "semantic_native"))
            z_idx = int(el.get("z_index", 250))
            style = el.get("style") or {}
            meta = {"qa_source_id": eid, "qa_role": role, "qa_origin": origin, "qa_z_index": z_idx}

            wps = [(float(p[0]), float(p[1])) for p in (el.get("waypoints") or [])]
            src_ref = el.get("source") if isinstance(el.get("source"), dict) else {}
            tgt_ref = el.get("target") if isinstance(el.get("target"), dict) else {}

            def resolve_port(end_ref: dict, fallback_pt: tuple[float, float] | None):
                sh_key = end_ref.get("shape_id")
                if sh_key and str(sh_key) in shape_id_map and str(sh_key) in shape_geom_map:
                    sid_t = shape_id_map[str(sh_key)]
                    sx, sy, scx, scy, stype = shape_geom_map[str(sh_key)]
                    pname = str(end_ref.get("port", "right")).lower()
                    pt_map = {
                        "top": (sx + scx // 2, sy),
                        "bottom": (sx + scx // 2, sy + scy),
                        "left": (sx, sy + scy // 2),
                        "right": (sx + scx, sy + scy // 2),
                    }
                    pt_xy = pt_map.get(pname, pt_map["right"])
                    idx_tbl = ELLIPSE_PORT_IDX if stype == "ellipse" else RECT_PORT_IDX
                    return pt_xy[0], pt_xy[1], sid_t, idx_tbl.get(pname, 3)
                if fallback_pt is not None:
                    return px_to_x(fallback_pt[0]), px_to_y(fallback_pt[1]), None, None
                return cx_off, cy_off, None, None

            bx, by, src_sid, src_idx = resolve_port(src_ref, wps[0] if wps else None)
            ex, ey, tgt_sid, tgt_idx = resolve_port(tgt_ref, wps[-1] if wps else None)

            routing = str(el.get("routing", "orthogonal")).lower()
            ctrl_pts = el.get("control_points")
            has_ctrl = (routing == "curved" and isinstance(ctrl_pts, list) and len(ctrl_pts) == 2)
            is_glued = (src_sid is not None) or (tgt_sid is not None)
            use_cxn_sp = (not has_ctrl) and ((profile == "editability_first" and is_glued) or (is_glued and len(wps) <= 4 and not el.get("lock_waypoints", False)))
            if len(wps) == 2 and is_glued and routing == "straight":
                use_cxn_sp = True

            cid = alloc_id()
            if use_cxn_sp:
                ox = min(bx, ex)
                oy = min(by, ey)
                ecx = abs(ex - bx)
                ecy = abs(ey - by)
                flip_h = ex < bx
                flip_v = ey < by
                if routing == "curved":
                    prst_name = "curvedConnector3"
                elif routing == "orthogonal" and (ecx > 0 and ecy > 0):
                    prst_name = "bentConnector3"
                else:
                    prst_name = "straightConnector1"

                cxn = _p("cxnSp")
                nvc = _p("nvCxnSpPr")
                nvc.append(_cnvpr_el(cid, eid, meta))
                c_nv_cxn = _p("cNvCxnSpPr")
                if src_sid is not None and src_idx is not None:
                    c_nv_cxn.append(_a("stCxn", {"id": str(src_sid), "idx": str(src_idx)}))
                if tgt_sid is not None and tgt_idx is not None:
                    c_nv_cxn.append(_a("endCxn", {"id": str(tgt_sid), "idx": str(tgt_idx)}))
                nvc.append(c_nv_cxn)
                nvc.append(_p("nvPr"))
                cxn.append(nvc)

                sp_pr = _p("spPr")
                sp_pr.append(_xfrm_el(ox, oy, ecx, ecy, flip_h=flip_h, flip_v=flip_v))
                pg = _a("prstGeom", {"prst": prst_name})
                pg.append(_a("avLst"))
                sp_pr.append(pg)
                sp_pr.append(_a("noFill"))
                _append_ln_el(sp_pr, style, scale)
                cxn.append(sp_pr)
                sp_tree.append(cxn)
            else:
                # Exact locked polyline / curve via <p:sp> + <a:custGeom> (fill="none")
                pts_emu = [(px_to_x(px), px_to_y(py)) for px, py in wps] if len(wps) >= 2 else [(bx, by), (ex, ey)]
                if src_sid is not None:
                    pts_emu[0] = (bx, by)
                if tgt_sid is not None:
                    pts_emu[-1] = (ex, ey)
                ctrl_emu: list[tuple[int, int]] | None = None
                bbox_pts = list(pts_emu)
                if has_ctrl:
                    ctrl_emu = [(px_to_x(ctrl_pts[0][0]), px_to_y(ctrl_pts[0][1])), (px_to_x(ctrl_pts[1][0]), px_to_y(ctrl_pts[1][1]))]
                    bbox_pts.extend(ctrl_emu)
                min_x = min(p[0] for p in bbox_pts)
                max_x = max(p[0] for p in bbox_pts)
                min_y = min(p[1] for p in bbox_pts)
                max_y = max(p[1] for p in bbox_pts)
                ecx = max(0, max_x - min_x)
                ecy = max(0, max_y - min_y)
                pw_c = max(1, ecx)
                ph_c = max(1, ecy)
                coord = 100000
                path_el = _a("path", {"w": str(coord), "h": str(coord), "fill": "none"})

                def pt_loc(xy) -> tuple[int, int]:
                    lx = 0 if ecx == 0 else int(round(((xy[0] - min_x) / pw_c) * coord))
                    ly = 0 if ecy == 0 else int(round(((xy[1] - min_y) / ph_c) * coord))
                    return lx, ly

                p0x, p0y = pt_loc(pts_emu[0])
                mv = _a("moveTo")
                mv.append(_a("pt", {"x": str(p0x), "y": str(p0y)}))
                path_el.append(mv)
                if routing == "curved" and len(pts_emu) == 2 and (has_ctrl or (ecx > 0 and ecy > 0)):
                    if ctrl_emu is not None:
                        c1 = pt_loc(ctrl_emu[0])
                        c2 = pt_loc(ctrl_emu[1])
                    else:
                        c1 = (coord // 2, 0)
                        c2 = (coord // 2, coord)
                    p3 = pt_loc(pts_emu[-1])
                    cb = _a("cubicBezTo")
                    for qx, qy in (c1, c2, p3):
                        cb.append(_a("pt", {"x": str(qx), "y": str(qy)}))
                    path_el.append(cb)
                else:
                    for p in pts_emu[1:]:
                        lx, ly = pt_loc(p)
                        ln = _a("lnTo")
                        ln.append(_a("pt", {"x": str(lx), "y": str(ly)}))
                        path_el.append(ln)

                sp_tree.append(
                    _make_sp(
                        cid,
                        eid,
                        meta,
                        min_x,
                        min_y,
                        ecx,
                        ecy,
                        _cust_geom_el(path_el),
                        style,
                        scale,
                        force_no_fill=True,
                    )
                )

        # Pass 3: standalone & edge_label rich text boxes
        for t_item in sorted(root_standalone_texts, key=lambda x: int(x.get("z_index", 400))):
            tid = str(t_item["id"])
            bx, by, bw, bh = [float(v) for v in t_item["source_bbox"]]
            rot = deg_to_rot(float(t_item.get("rotation_deg", 0.0)))
            box_style = t_item.get("box_style") or {}
            t_style: dict = {
                "fill": box_style.get("fill"),
                "fill_opacity": float(box_style.get("opacity", 1.0)),
                "stroke": box_style.get("stroke"),
                "stroke_width": float(box_style.get("stroke_width", 0.0)),
            }
            sid = alloc_id()
            tmeta = {"qa_source_id": tid, "qa_role": "text", "qa_origin": "semantic_native", "qa_z_index": int(t_item.get("z_index", 400))}
            geom = _a("prstGeom", {"prst": "rect"})
            geom.append(_a("avLst"))
            sp_tree.append(
                _make_sp(
                    sid,
                    tid,
                    tmeta,
                    px_to_x(bx),
                    px_to_y(by),
                    px_len(bw),
                    px_len(bh),
                    geom,
                    t_style,
                    scale,
                    rot=rot,
                    force_no_fill=(t_style["fill"] is None),
                    tx_body=_build_tx_body(t_item, scale, is_interior=False),
                )
            )

    package_files["ppt/slides/slide1.xml"] = etree.tostring(
        slide_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    output_pptx = Path(output_pptx).resolve()
    output_pptx.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = output_pptx.with_suffix(".pptx.tmp")
    try:
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for name, raw in package_files.items():
                zout.writestr(name, raw)
        with zipfile.ZipFile(tmp_path, "r") as zcheck:
            if zcheck.testzip() is not None:
                raise RuntimeError("Generated .pptx failed ZIP integrity check")
        os.replace(tmp_path, output_pptx)
    finally:
        if tmp_path.exists():
            tmp_path.unlink()

    return {
        "ok": True,
        "output_pptx": str(output_pptx),
        "profile": profile,
        "slide_preset": str(vp["resolved_preset"]),
        "slide_size_emu": [slide_w, slide_h],
        "content_viewport_emu": [cx_off, cy_off, cw_emu, ch_emu],
        "shape_count": next_id - 2,
        "connector_count": len(connectors_to_emit),
        "aux_vector_imported": aux_count,
        "warnings": norm["normalization"]["warnings"],
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Compile Hybrid Diagram IR v1.0 to editable PowerPoint .pptx.")
    parser.add_argument("--ir", type=Path, help="Path to diagram-ir.json")
    parser.add_argument("--ir-cache", type=Path, help="Normalized IR cache path for fast --text-only-rebuild")
    parser.add_argument("--text-manifest", type=Path, help="Path to text-manifest.json (v1.0 or v2.0)")
    parser.add_argument("--output-pptx", required=True, type=Path)
    parser.add_argument("--profile", choices=["fidelity_first", "editability_first"], default="fidelity_first")
    parser.add_argument(
        "--slide-preset",
        choices=["auto_standard", "match_image", "16x9", "a4_portrait", "4x3"],
        default="auto_standard",
    )
    parser.add_argument("--native-ppt-table", action="store_true")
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
    res = compile_ir_to_pptx(
        ir_data,
        tm_data,
        args.output_pptx,
        profile=args.profile,
        slide_preset=args.slide_preset,
        native_ppt_table=args.native_ppt_table,
        polyline_fallback=args.polyline_fallback,
        ir_cache_out=args.ir_cache if not args.text_only_rebuild else None,
    )
    print(json.dumps(res, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
