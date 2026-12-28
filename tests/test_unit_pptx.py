"""L1 offline unit tests for PowerPoint (.pptx) DrawingML compiler and static verifier."""

from __future__ import annotations

import math
from pathlib import Path
import sys
import zipfile
from lxml import etree
import pytest

SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from ir_to_pptx import (
    A_NS,
    ELLIPSE_PORT_IDX,
    EMU_PER_IN,
    P_NS,
    RECT_PORT_IDX,
    _build_curly_brace_path,
    compile_ir_to_pptx,
    compute_slide_viewport,
    deg_to_rot,
)
from normalize_ir import normalize_gradient
from verify_pptx import audit_pptx_static


def test_slide_viewport_presets_and_emu_roundtrip():
    # Landscape auto_standard -> 16:9 widescreen with 0.3in safe margins
    vp_l = compute_slide_viewport(1600, 900, "auto_standard")
    assert vp_l["resolved_preset"] == "16x9"
    assert vp_l["slide_w_emu"] == 12192000
    assert vp_l["slide_h_emu"] == 6858000
    assert vp_l["content_x_emu"] > 0 and vp_l["content_y_emu"] > 0
    assert abs((vp_l["content_w_emu"] / vp_l["content_h_emu"]) - (1600 / 900)) < 0.002

    # Portrait auto_standard -> A4 portrait
    vp_p = compute_slide_viewport(600, 1000, "auto_standard")
    assert vp_p["resolved_preset"] == "a4_portrait"
    assert vp_p["slide_w_emu"] == 7560000
    assert vp_p["slide_h_emu"] == 10692000
    assert abs((vp_p["content_w_emu"] / vp_p["content_h_emu"]) - (600 / 1000)) < 0.002

    # match_image -> long edge 10.0 in, zero margin
    vp_m = compute_slide_viewport(1600, 900, "match_image")
    assert vp_m["slide_w_emu"] == 10 * EMU_PER_IN
    assert vp_m["content_x_emu"] == 0 and vp_m["content_y_emu"] == 0
    assert vp_m["content_w_emu"] == vp_m["slide_w_emu"]

    # 4x3 preset
    vp_43 = compute_slide_viewport(1200, 800, "4x3")
    assert vp_43["slide_w_emu"] == 9144000 and vp_43["slide_h_emu"] == 6858000

    # Integer EMU roundtrip accuracy < 0.5 px
    scale = vp_l["scale_emu_per_px"]
    for px in (0, 123.4, 799.5, 1599):
        emu = int(round(vp_l["content_x_emu"] + px * scale))
        back = (emu - vp_l["content_x_emu"]) / scale
        assert abs(back - px) < 0.5


def test_normalize_gradient_preserves_full_stops_and_raw_radial_center():
    warnings: list[str] = []
    stops = [{"offset": i / 13.0, "color": "#FF0000" if i % 2 == 0 else "#0000FF"} for i in range(14)]
    g = normalize_gradient({"kind": "linear", "angle_deg": 30, "stops": stops}, warnings, "g_lin")
    assert len(g["stops"]) <= 10
    assert len(g["full_stops"]) == 14

    w2: list[str] = []
    rg = normalize_gradient(
        {
            "kind": "radial",
            "cx": 0.22,
            "cy": 0.37,
            "stops": [{"offset": 0, "color": "#FFFFFF"}, {"offset": 1, "color": "#000000"}],
        },
        w2,
        "g_rad",
    )
    assert rg["visio_dir"] in (1, 2, 3, 4, 5)
    assert math.isclose(rg["raw_cx"], 0.22, abs_tol=1e-4)
    assert math.isclose(rg["raw_cy"], 0.37, abs_tol=1e-4)


def test_rotation_port_indices_and_drawingml_xml(tmp_path: Path):
    assert deg_to_rot(0) == 0
    assert deg_to_rot(90) == 5400000
    assert deg_to_rot(-90) == 16200000
    assert RECT_PORT_IDX == {"top": 0, "left": 1, "bottom": 2, "right": 3}
    assert ELLIPSE_PORT_IDX == {"top": 0, "left": 2, "bottom": 4, "right": 6}

    ir = {
        "schema_version": "1.0",
        "mode": "hybrid",
        "canvas": {"width_px": 1000, "height_px": 600},
        "elements": [
            {
                "id": "ell_a",
                "kind": "shape",
                "shape_type": "ellipse",
                "qa_role": "node",
                "origin": "semantic_native",
                "z_index": 10,
                "bbox": [600, 300, 120, 80],
                "style": {"fill": "#DCEAF7", "stroke": "#111111", "stroke_width": 2},
            },
            {
                "id": "rect_b",
                "kind": "shape",
                "shape_type": "rect",
                "qa_role": "node",
                "origin": "semantic_native",
                "z_index": 11,
                "bbox": [100, 100, 140, 70],
                "style": {"fill": "#FFFFFF", "stroke": "#333333", "stroke_width": 1.5},
            },
            {
                "id": "conn_rev",
                "kind": "connector",
                "qa_role": "connector",
                "origin": "semantic_native",
                "z_index": 20,
                "routing": "straight",
                "source": {"shape_id": "ell_a", "port": "left"},
                "target": {"shape_id": "rect_b", "port": "right"},
                "waypoints": [[600, 340], [240, 135]],
                "style": {"stroke": "#222222", "stroke_width": 2, "end_arrow": "filled_triangle"},
            },
            {
                "id": "cmp_hole",
                "kind": "freeform_path",
                "qa_role": "curve",
                "origin": "traced_vector",
                "z_index": 30,
                "style": {"fill": "#2266CC", "stroke": None, "stroke_width": 0},
                "subpaths": [
                    {
                        "closed": True,
                        "points": [
                            {"a": [400, 400], "l": [400, 400], "r": [400, 400]},
                            {"a": [500, 400], "l": [500, 400], "r": [500, 400]},
                            {"a": [500, 500], "l": [500, 500], "r": [500, 500]},
                            {"a": [400, 500], "l": [400, 500], "r": [400, 500]},
                        ],
                    },
                    {
                        "closed": True,
                        "points": [
                            {"a": [425, 425], "l": [425, 425], "r": [425, 425]},
                            {"a": [475, 425], "l": [475, 425], "r": [475, 425]},
                            {"a": [475, 475], "l": [475, 475], "r": [475, 475]},
                            {"a": [425, 475], "l": [425, 475], "r": [425, 475]},
                        ],
                    },
                ],
            },
            {
                "id": "open_bez",
                "kind": "freeform_path",
                "qa_role": "curve",
                "origin": "roi_freeform",
                "z_index": 31,
                "style": {"fill": "#000000", "stroke": "#CC3333", "stroke_width": 2},
                "subpaths": [
                    {
                        "closed": False,
                        "points": [
                            {"a": [50, 500], "l": [50, 500], "r": [100, 420]},
                            {"a": [250, 500], "l": [200, 420], "r": [250, 500]},
                        ],
                    }
                ],
            },
        ],
    }
    tm = {
        "schema_version": "2.0",
        "source_canvas": {"width": 1000, "height": 600},
        "text_elements": [
            {
                "id": "t_rich",
                "binding": {"mode": "standalone"},
                "source_bbox": [300, 60, 220, 40],
                "anchor": {"h_align": "left", "v_align": "middle"},
                "rotation_deg": 0,
                "z_index": 400,
                "runs": [
                    {"text": "H", "font_family": "Arial", "font_size_px": 18, "fill": "#111111"},
                    {"text": "2", "font_family": "Arial", "font_size_px": 18, "fill": "#111111", "script": "sub"},
                    {"text": "O ", "font_family": "Arial", "font_size_px": 18, "fill": "#111111"},
                    {"text": "old", "font_family": "Arial", "font_size_px": 18, "fill": "#888888", "strikethrough": True},
                    {"text": " 中文", "font_family": "Microsoft YaHei", "font_size_px": 18, "fill": "#111111"},
                ],
            }
        ],
    }
    pptx = tmp_path / "unit_check.pptx"
    compile_ir_to_pptx(ir, tm, pptx, profile="editability_first", slide_preset="auto_standard")
    static = audit_pptx_static(pptx, text_manifest=tm)
    assert static["status"] == "PASS", static["errors"]
    assert static["text_recall"] == 1.0

    with zipfile.ZipFile(pptx, "r") as zf:
        root = etree.fromstring(zf.read("ppt/slides/slide1.xml"))
    # Reverse connector must set flipH="1" and flipV="1" and use ellipse idx=2, rect idx=3
    cxn = root.find(f".//{{{P_NS}}}cxnSp")
    assert cxn is not None
    xfrm = cxn.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
    assert xfrm.get("flipH") == "1" and xfrm.get("flipV") == "1"
    st_cxn = cxn.find(f".//{{{A_NS}}}stCxn")
    end_cxn = cxn.find(f".//{{{A_NS}}}endCxn")
    assert st_cxn.get("idx") == "2" and end_cxn.get("idx") == "3"

    # Compound hole MUST have exactly 1 <a:path> with 2 <a:moveTo>
    for sp in root.findall(f".//{{{P_NS}}}sp"):
        cnv = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
        if cnv is not None and cnv.get("name") == "cmp_hole":
            paths = sp.findall(f".//{{{A_NS}}}path")
            assert len(paths) == 1
            assert len(paths[0].findall(f"{{{A_NS}}}moveTo")) == 2
        if cnv is not None and cnv.get("name") == "open_bez":
            p_el = sp.find(f".//{{{A_NS}}}path")
            assert p_el.get("fill") == "none"
            assert sp.find(f"{{{P_NS}}}spPr/{{{A_NS}}}noFill") is not None
        if cnv is not None and cnv.get("name") == "t_rich":
            bp = sp.find(f".//{{{A_NS}}}bodyPr")
            assert bp.get("lIns") == "0" and bp.get("tIns") == "0"
            rprs = sp.findall(f".//{{{A_NS}}}rPr")
            assert any(r.get("baseline") == "-25000" for r in rprs)
            assert any(r.get("strike") == "sngStrike" for r in rprs)
            assert all(r.find(f"{{{A_NS}}}ea") is not None and r.find(f"{{{A_NS}}}latin") is not None for r in rprs)


def test_curly_brace_orientations():
    expected_tips = {
        "top": ("50000", "0"),
        "bottom": ("50000", "100000"),
        "left": ("0", "50000"),
        "right": ("100000", "50000"),
    }
    for orient, expected_pt in expected_tips.items():
        path_el = _build_curly_brace_path(orient)
        cubics = path_el.findall(f"{{{A_NS}}}cubicBezTo")
        assert len(cubics) == 4
        mid_pt = cubics[1].findall(f"{{{A_NS}}}pt")[2]
        assert (mid_pt.get("x"), mid_pt.get("y")) == expected_pt, f"{orient}: got {(mid_pt.get('x'), mid_pt.get('y'))}"
