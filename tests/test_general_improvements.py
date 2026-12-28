#!/usr/bin/env python3
"""Unit tests for universal visio-forge upgrades:
1. Horizontal & vertical curved arch connectors (ch==0 / cw==0) in BOTH VSDX & PPTX
2. Auto Cambria Math run splitting for math operators & combining circumflex (x̂, v̂)
3. Single-line anti-wrap padding on tight math labels & wrap="none" in PPTX
4. Text-connector collision warning, raw underscore subscript warning & L4 warnings
5. Universal builders (axes+ticks, right-angle marker, bracket bus, damped wave)
"""

from __future__ import annotations

import sys
import zipfile
from pathlib import Path

from lxml import etree
import numpy as np
from PIL import Image, ImageDraw

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from compose_primitives import (  # noqa: E402
    build_axis_ticks_elements,
    build_bracket_bus_connectors,
    build_damped_wave_element,
    build_right_angle_marker_element,
)
from ir_to_pptx import A_NS, P_NS, compile_ir_to_pptx  # noqa: E402
from ir_to_vsdx import VISIO_NS, compile_ir_to_vsdx  # noqa: E402
from normalize_ir import normalize_ir, split_math_glyph_runs  # noqa: E402
from verify_pptx import audit_pptx_static  # noqa: E402
from verify_vsdx import audit_vsdx_static, compute_visual_metrics  # noqa: E402


def test_horizontal_and_vertical_curved_arches_vsdx_and_pptx(tmp_path: Path) -> None:
    ir = {
        "schema_version": "1.0",
        "mode": "semantic",
        "canvas": {"width_px": 600, "height_px": 300},
        "elements": [
            {
                "id": "h_arch",
                "kind": "connector",
                "qa_role": "connector",
                "origin": "semantic_native",
                "z_index": 20,
                "routing": "curved",
                "waypoints": [[80, 150], [320, 150]],
                "control_points": [[130, 60], [270, 60]],
                "style": {"stroke": "#1E8E3E", "stroke_width": 2.0, "end_arrow": "triangle"},
            },
            {
                "id": "v_arch",
                "kind": "connector",
                "qa_role": "connector",
                "origin": "semantic_native",
                "z_index": 21,
                "routing": "curved",
                "waypoints": [[460, 50], [460, 250]],
                "control_points": [[540, 100], [540, 200]],
                "style": {"stroke": "#1A73E8", "stroke_width": 2.0, "end_arrow": "triangle"},
            },
        ],
    }
    norm = normalize_ir(ir, None)
    v_out = tmp_path / "arches.vsdx"
    p_out = tmp_path / "arches.pptx"
    compile_ir_to_vsdx(norm, None, v_out, profile="fidelity_first")
    compile_ir_to_pptx(norm, None, p_out, profile="fidelity_first", slide_preset="match_image")

    assert audit_vsdx_static(v_out)["status"] == "PASS"
    assert audit_pptx_static(p_out)["status"] == "PASS"

    # Verify VSDX horizontal arch actually bows upward (non-zero Y deviation in Geometry1!)
    with zipfile.ZipFile(v_out, "r") as zf:
        root = etree.fromstring(zf.read("visio/pages/page1.xml"))
    ns = {"v": VISIO_NS}
    h_sh = root.find(".//v:Shape[@NameU='h_arch']", namespaces=ns)
    assert h_sh is not None
    ys = [
        float(c.get("V"))
        for row in h_sh.findall(".//v:Section[@N='Geometry']/v:Row", namespaces=ns)
        for c in row.findall("v:Cell[@N='Y']", namespaces=ns)
    ]
    assert len(ys) >= 5, f"Expected sampled curve rows for h_arch, got {len(ys)}"
    assert max(abs(y) for y in ys) > 0.3, f"h_arch collapsed flat! ys={ys}"

    v_sh = root.find(".//v:Shape[@NameU='v_arch']", namespaces=ns)
    assert v_sh is not None
    xs = [
        float(c.get("V"))
        for row in v_sh.findall(".//v:Section[@N='Geometry']/v:Row", namespaces=ns)
        for c in row.findall("v:Cell[@N='X']", namespaces=ns)
    ]
    assert len(xs) >= 5 and max(abs(x) for x in xs) > 0.3, f"v_arch collapsed flat! xs={xs}"

    # Verify PPTX emits cubicBezTo with enclosing non-zero height/width bbox!
    with zipfile.ZipFile(p_out, "r") as zf:
        sroot = etree.fromstring(zf.read("ppt/slides/slide1.xml"))
    for sp_name, axis_attr in (("h_arch", "cy"), ("v_arch", "cx")):
        matched = [
            sp for sp in sroot.findall(f".//{{{P_NS}}}sp")
            if (cnv := sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")) is not None and cnv.get("name") == sp_name
        ]
        assert len(matched) == 1
        sp = matched[0]
        assert sp.find(f".//{{{A_NS}}}cubicBezTo") is not None, f"{sp_name} missing cubicBezTo in PPTX"
        ext = sp.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm/{{{A_NS}}}ext")
        assert int(ext.get(axis_attr)) > 100000, f"{sp_name} bbox {axis_attr} collapsed!"


def test_math_glyph_auto_split_and_warnings(tmp_path: Path) -> None:
    runs = split_math_glyph_runs(
        [{"text": "|x − x\u0302| ≤ ⌈log", "font_family": "Times New Roman", "font_size_px": 18.0, "fill": "#111111"}],
        math_font="Cambria Math",
    )
    math_runs = [r for r in runs if r["font_family"] == "Cambria Math"]
    math_txt = "".join(r["text"] for r in math_runs)
    assert "≤" in math_txt and "⌈" in math_txt and "x\u0302" in math_txt
    assert any(r["font_family"] == "Times New Roman" and "log" in r["text"] for r in runs)

    # Check raw underscore warning + text-connector collision warning + tight label anti-wrap
    ir = {
        "schema_version": "1.0",
        "mode": "semantic",
        "canvas": {"width_px": 400, "height_px": 200},
        "elements": [
            {
                "id": "conn1",
                "kind": "connector",
                "qa_role": "connector",
                "origin": "semantic_native",
                "z_index": 10,
                "routing": "straight",
                "waypoints": [[20, 100], [380, 100]],
                "style": {"stroke": "#111111", "stroke_width": 1.5},
            }
        ],
    }
    tm = {
        "schema_version": "2.0",
        "source_canvas": {"width": 400, "height": 200},
        "text_elements": [
            {
                "id": "t_bad",
                "binding": {"mode": "standalone"},
                "source_bbox": [120, 88, 120, 24],
                "anchor": {"h_align": "center", "v_align": "middle"},
                "z_index": 20,
                "runs": [{"text": "l_id = 3", "font_family": "Times New Roman", "font_size_px": 16.0, "fill": "#111111"}],
            },
            {
                "id": "t_tight",
                "binding": {"mode": "standalone"},
                "source_bbox": [260, 20, 24, 24],
                "anchor": {"h_align": "left", "v_align": "middle"},
                "z_index": 21,
                "runs": [{"text": "±τ(ε)", "font_family": "Times New Roman", "font_size_px": 18.0, "fill": "#111111"}],
            },
        ],
    }
    norm = normalize_ir(ir, tm)
    warns = norm["normalization"]["warnings"]
    assert any("RAW_UNDERSCORE_SUBSCRIPT" in w for w in warns), warns
    assert any("TEXT_CONNECTOR_COLLISION" in w for w in warns), warns

    v_out = tmp_path / "tight.vsdx"
    p_out = tmp_path / "tight.pptx"
    compile_ir_to_vsdx(norm, norm["normalized_text_manifest"], v_out)
    compile_ir_to_pptx(norm, norm["normalized_text_manifest"], p_out, slide_preset="match_image")

    # Verify Visio expanded t_tight width safely (> source 24px -> > 0.6in on 10in/400px canvas)
    with zipfile.ZipFile(v_out, "r") as zf:
        root = etree.fromstring(zf.read("visio/pages/page1.xml"))
    sh = root.find(f".//{{{VISIO_NS}}}Shape[@NameU='t_tight']")
    w_in = float(sh.find(f"{{{VISIO_NS}}}Cell[@N='Width']").get("V"))
    assert w_in > 24 * (10.0 / 400.0) * 1.4, f"t_tight width too narrow: {w_in}"

    # Verify PPTX sets wrap="none" on standalone text shape t_tight
    with zipfile.ZipFile(p_out, "r") as zf:
        sroot = etree.fromstring(zf.read("ppt/slides/slide1.xml"))
    t_sp = [
        sp for sp in sroot.findall(f".//{{{P_NS}}}sp")
        if (cnv := sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")) is not None and cnv.get("name") == "t_tight"
    ][0]
    bp = t_sp.find(f".//{{{A_NS}}}bodyPr")
    assert bp is not None and bp.get("wrap") == "none"


def test_l4_warnings_and_scientific_helpers(tmp_path: Path) -> None:
    s_p = tmp_path / "s.png"
    r_p = tmp_path / "r.png"
    im_s = Image.new("RGB", (200, 120), (255, 255, 255))
    im_r = im_s.copy()
    ImageDraw.Draw(im_s).rectangle([20, 20, 180, 100], fill=(20, 60, 180))
    ImageDraw.Draw(im_r).rectangle([40, 40, 140, 80], fill=(200, 60, 20))
    im_s.save(s_p)
    im_r.save(r_p)
    m = compute_visual_metrics(s_p, r_p)
    assert "l4_warnings" in m
    assert any("LOW_SSIM" in w or "LOW_EDGE_F1" in w for w in m["l4_warnings"])

    els, txts = build_axis_ticks_elements("ax", (40, 160), 200, 120, x_ticks=[(0.5, "2")], y_ticks=[(1.0, "10")], x_arrow=True, y_arrow=True)
    assert len(els) == 4 and len(txts) == 2
    assert build_right_angle_marker_element("ra", (100, 100))["kind"] == "freeform_path"
    assert len(build_bracket_bus_connectors("bus", [(20, 10), (60, 10)], 40, (40, 80))) == 4
    wave = build_damped_wave_element("wv", [10, 10, 120, 60])
    assert len(wave["subpaths"][0]["points"]) >= 32


def test_langid_asianfont_sysdash_and_truncation_warning(tmp_path: Path) -> None:
    ir = {
        "schema_version": "1.0",
        "mode": "semantic",
        "canvas": {"width_px": 500, "height_px": 250},
        "elements": [
            {
                "id": "dash_cont",
                "kind": "container",
                "shape_type": "rect",
                "qa_role": "container",
                "origin": "semantic_native",
                "z_index": 10,
                "bbox": [180, 40, 260, 170],
                "style": {"fill": None, "stroke": "#333333", "stroke_width": 1.6, "dash": "short_dash"},
            },
            {
                "id": "inner_node",
                "kind": "shape",
                "shape_type": "rect",
                "qa_role": "node",
                "origin": "semantic_native",
                "z_index": 20,
                "bbox": [210, 80, 100, 60],
                "style": {"fill": "#E8F0FE", "stroke": "#1A73E8", "stroke_width": 1.5},
            },
            {
                "id": "trunc_arr",
                "kind": "connector",
                "qa_role": "connector",
                "origin": "semantic_native",
                "z_index": 30,
                "routing": "straight",
                "waypoints": [[60, 110], [180, 110]],
                "style": {"stroke": "#222222", "stroke_width": 1.8, "end_arrow": "triangle"},
            },
        ],
    }
    tm = {
        "schema_version": "2.0",
        "source_canvas": {"width": 500, "height": 250},
        "text_elements": [
            {
                "id": "t_math_en",
                "binding": {"mode": "standalone"},
                "source_bbox": [20, 20, 160, 30],
                "anchor": {"h_align": "left", "v_align": "middle"},
                "z_index": 40,
                "runs": [{"text": "±τ(ε)  ⌈log₂(2ε′+1)⌉  Δ₀", "font_family": "Times New Roman", "font_size_px": 18.0, "fill": "#111111"}],
            },
            {
                "id": "t_cjk",
                "binding": {"mode": "standalone"},
                "source_bbox": [20, 60, 120, 30],
                "anchor": {"h_align": "left", "v_align": "middle"},
                "z_index": 41,
                "runs": [{"text": "中文标题", "font_family": "Microsoft YaHei", "font_size_px": 16.0, "fill": "#111111"}],
            },
        ],
    }
    norm = normalize_ir(ir, tm)
    assert any("CONNECTOR_CONTAINER_TRUNCATION" in w for w in norm["normalization"]["warnings"]), norm["normalization"]["warnings"]

    v_out = tmp_path / "lang_dash.vsdx"
    p_out = tmp_path / "lang_dash.pptx"
    compile_ir_to_vsdx(norm, norm["normalized_text_manifest"], v_out)
    compile_ir_to_pptx(norm, norm["normalized_text_manifest"], p_out, slide_preset="match_image")

    with zipfile.ZipFile(v_out, "r") as zf:
        vroot = etree.fromstring(zf.read("visio/pages/page1.xml"))
    t_en = vroot.find(f".//{{{VISIO_NS}}}Shape[@NameU='t_math_en']")
    lang_en = t_en.find(f".//{{{VISIO_NS}}}Section[@N='Character']/{{{VISIO_NS}}}Row[@IX='0']/{{{VISIO_NS}}}Cell[@N='LangID']")
    asian_en = t_en.find(f".//{{{VISIO_NS}}}Section[@N='Character']/{{{VISIO_NS}}}Row[@IX='0']/{{{VISIO_NS}}}Cell[@N='AsianFont']")
    assert lang_en is not None and lang_en.get("V") == "1033"
    assert asian_en is not None and asian_en.get("V") == "Times New Roman"

    t_zh = vroot.find(f".//{{{VISIO_NS}}}Shape[@NameU='t_cjk']")
    lang_zh = t_zh.find(f".//{{{VISIO_NS}}}Section[@N='Character']/{{{VISIO_NS}}}Row[@IX='0']/{{{VISIO_NS}}}Cell[@N='LangID']")
    assert lang_zh is not None and lang_zh.get("V") == "2052"

    dash_sh = vroot.find(f".//{{{VISIO_NS}}}Shape[@NameU='dash_cont']")
    assert dash_sh.find(f"{{{VISIO_NS}}}Cell[@N='LinePattern']").get("V") == "9"

    with zipfile.ZipFile(p_out, "r") as zf:
        sroot = etree.fromstring(zf.read("ppt/slides/slide1.xml"))
    assert any(el.get("val") == "sysDash" for el in sroot.findall(f".//{{{A_NS}}}prstDash"))
    en_sp = [sp for sp in sroot.findall(f".//{{{P_NS}}}sp") if (c := sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")) is not None and c.get("name") == "t_math_en"][0]
    assert en_sp.find(f".//{{{A_NS}}}rPr").get("lang") == "en-US"


def test_cv_measure_plotframe_and_calibrate_visual_style(tmp_path: Path) -> None:
    from calibrate_visual_style import calibrate_visual_style
    from compose_primitives import PlotFrame
    from measure_primitives import (
        detect_structural_lines_and_frames,
        measure_text_span_highlight_bbox,
        trace_curve_roi_centerline,
    )

    # 1. Synthetic frame + curve + color-mismatch box image
    img_p = tmp_path / "synth.png"
    im = Image.new("RGB", (400, 300), (255, 255, 255))
    dr = ImageDraw.Draw(im)
    dr.rectangle([20, 20, 380, 280], outline=(20, 20, 20), width=2)
    # Pink box (IR will wrongly claim yellow!)
    dr.rectangle([50, 50, 150, 120], fill=(245, 200, 205), outline=(170, 40, 50), width=2)
    # Smooth sine wave ROI
    pts = [(x, 200 + int(round(28 * np.sin((x - 60) / 25.0)))) for x in range(60, 340, 2)]
    dr.line(pts, fill=(30, 60, 190), width=3)
    im.save(img_p)

    struct = detect_structural_lines_and_frames(img_p, min_span_frac=0.5)
    assert len(struct["frames"]) >= 1
    assert struct["frames"][0][2] >= 350

    curve = trace_curve_roi_centerline(img_p, [55, 160, 290, 90], target_rgb=(30, 60, 190), samples=24)
    assert len(curve) >= 16
    ys = [p[1] for p in curve]
    assert max(ys) - min(ys) > 40.0

    hl = measure_text_span_highlight_bbox("8.060499999...33209", "499999...33209", [40, 100, 260, 40], "Times New Roman", 24.0, h_align="left")
    assert hl[0] > 80.0 and hl[2] > 100.0

    pf = PlotFrame([100, 50, 200, 100], (0, 10), (0, 20))
    b10 = pf.bar_bbox(5, 10, 20)
    b15 = pf.bar_bbox(5, 15, 20)
    assert abs(b10[1] - pf.px_y(10)) < 0.1
    assert b15[1] < b10[1]

    # 2. calibrate_visual_style fixes large ΔE (> 12) and skips gradients
    ir = {
        "elements": [
            {"id": "sign_box", "kind": "shape", "qa_role": "node", "bbox": [50, 50, 100, 70], "style": {"fill": "#FFF2B2", "fill_opacity": 1.0, "stroke": "#111111", "stroke_width": 2.0}},
            {"id": "grad_box", "kind": "shape", "qa_role": "node", "bbox": [50, 50, 100, 70], "style": {"fill": "#FFF2B2", "fill_gradient": {"kind": "linear", "angle_deg": 0, "stops": [{"offset": 0, "color": "#FFFFFF"}, {"offset": 1, "color": "#000000"}]}, "stroke": None, "stroke_width": 0.0}},
        ]
    }
    dry_ir, dry_rep = calibrate_visual_style(img_p, ir, dry_run=True)
    assert dry_rep["change_count"] >= 1
    assert dry_ir["elements"][0]["style"]["fill"] == "#FFF2B2"  # unchanged in dry_run!

    upd_ir, rep = calibrate_visual_style(img_p, ir, dry_run=False)
    assert rep["change_count"] >= 1
    new_f = upd_ir["elements"][0]["style"]["fill"]
    assert new_f != "#FFF2B2"  # snapped to pink!
    assert upd_ir["elements"][1]["style"]["fill"] == "#FFF2B2"  # gradient skipped!

