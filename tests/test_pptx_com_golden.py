"""L2 + L3 + L5 real Microsoft PowerPoint Office16 COM verification across all 9 Golden Fixtures."""

from __future__ import annotations

import json
from pathlib import Path
import shutil
import sys
import time
import numpy as np
from PIL import Image
import pytest
from skimage.color import deltaE_ciede2000, rgb2lab
from skimage.metrics import structural_similarity

SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from ir_to_pptx import compile_ir_to_pptx
from render_pptx_preview import export_pptx_with_session
from verify_pptx import audit_pptx_static, crop_pptx_content_viewport


def _load(name: str):
    return json.loads((FIXTURES_DIR / name).read_text(encoding="utf-8"))


def _delta_e(rgb1: tuple[int, int, int], rgb2: tuple[int, int, int]) -> float:
    l1 = rgb2lab(np.array([[rgb1]], dtype=np.float64) / 255.0)
    l2 = rgb2lab(np.array([[rgb2]], dtype=np.float64) / 255.0)
    return float(deltaE_ciede2000(l1, l2)[0, 0])


def test_pptx_golden_01_compound_holes_and_single_shape_move(ppt_session, tmp_path: Path):
    app, _ = ppt_session
    ir = _load("golden_01_compound_holes.json")
    pptx = tmp_path / "g01.pptx"
    compile_ir_to_pptx(ir, None, pptx, slide_preset="match_image")
    st = audit_pptx_static(pptx)
    assert st["status"] == "PASS", st["errors"]

    png = tmp_path / "g01.png"
    snap = export_pptx_with_session(app, pptx, png)
    assert snap["top_level_shape_count"] == 2
    img = np.asarray(Image.open(png).convert("RGB"), dtype=np.int32)
    # Outer ring blue at (130, 250)
    assert img[250, 130, 2] > img[250, 130, 0] + 40 and img[250, 130, 0] < 100, f"Outer ring not blue: {img[250, 130]}"
    # Hole must stay white at (190, 250)
    assert img[250, 190].mean() > 245, f"Hole filled solid: {img[250, 190]}"
    # Island inside hole must be blue again at (250, 250)
    assert img[250, 250, 2] > img[250, 250, 0] + 40 and img[250, 250, 0] < 100, f"Island not blue: {img[250, 250]}"
    # Gradient ring colored at (590, 250) & hole white at (700, 250)
    assert (img[250, 590].max() - img[250, 590].min()) > 40, f"Gradient ring not colored: {img[250, 590]}"
    assert img[250, 700].mean() > 245, f"Gradient hole filled solid: {img[250, 700]}"

    # L5 editability: move compound shape on temp copy & confirm single shape moves cleanly
    copy_path = tmp_path / "g01_edit.pptx"
    shutil.copy2(pptx, copy_path)
    pres = app.Presentations.Open(str(copy_path), 0, 0, 0)  # ReadWrite, WithWindow=0
    try:
        sh = pres.Slides.Item(1).Shapes.Item(1)
        old_left = float(sh.Left)
        sh.Left = old_left + 36.0
        assert abs(float(sh.Left) - (old_left + 36.0)) < 0.5
        pres.Save()
    finally:
        pres.Close()


def test_pptx_golden_02_bezier_and_polyline_consistency(ppt_session, tmp_path: Path):
    app, _ = ppt_session
    ir = _load("golden_02_nurbs_bezier.json")
    p_bez = tmp_path / "g02_bez.pptx"
    p_poly = tmp_path / "g02_poly.pptx"
    compile_ir_to_pptx(ir, None, p_bez, slide_preset="match_image", polyline_fallback=False)
    compile_ir_to_pptx(ir, None, p_poly, slide_preset="match_image", polyline_fallback=True)
    assert audit_pptx_static(p_bez)["status"] == "PASS"

    png_bez = tmp_path / "g02_bez.png"
    png_poly = tmp_path / "g02_poly.png"
    export_pptx_with_session(app, p_bez, png_bez)
    export_pptx_with_session(app, p_poly, png_poly)
    a = np.asarray(Image.open(png_bez).convert("RGB"))
    b = np.asarray(Image.open(png_poly).convert("RGB"))
    ssim = float(structural_similarity(a, b, channel_axis=2, data_range=255))
    assert ssim > 0.97, f"cubicBezTo vs polyline_fallback diverged (SSIM={ssim:.4f})"


def test_pptx_golden_03_connectors_dual_profile_glue_and_recolor(ppt_session, tmp_path: Path):
    app, _ = ppt_session
    ir = _load("golden_03_connectors.json")

    p_fid = tmp_path / "g03_fid.pptx"
    compile_ir_to_pptx(ir, None, p_fid, profile="fidelity_first", slide_preset="match_image")
    assert audit_pptx_static(p_fid)["status"] == "PASS"
    export_pptx_with_session(app, p_fid, tmp_path / "g03_fid.png")

    p_edit = tmp_path / "g03_edit.pptx"
    compile_ir_to_pptx(ir, None, p_edit, profile="editability_first", slide_preset="match_image")
    assert audit_pptx_static(p_edit)["status"] == "PASS"

    pres = app.Presentations.Open(str(p_edit), 0, 0, 0)
    try:
        slide = pres.Slides.Item(1)
        node_a = slide.Shapes.Item("node_a")
        conn = slide.Shapes.Item("conn_ab")
        assert bool(conn.Connector) is True
        assert bool(conn.ConnectorFormat.BeginConnected) is True
        old_cl, old_ct = float(conn.Left), float(conn.Top)
        node_a.Left = float(node_a.Left) + 36.0
        node_a.Top = float(node_a.Top) + 28.8
        new_cl, new_ct = float(conn.Left), float(conn.Top)
        assert abs(new_cl - old_cl) > 5.0 or abs(new_ct - old_ct) > 5.0, (
            f"cxnSp failed to follow moved node_a: ({old_cl},{old_ct}) -> ({new_cl},{new_ct})"
        )
        # Recolor node_a to BGR magenta (0x8000FF == RGB 255, 0, 128)
        node_a.Fill.ForeColor.RGB = 0x8000FF
        pres.Save()
    finally:
        pres.Close()

    recolor_png = tmp_path / "g03_recolor.png"
    export_pptx_with_session(app, p_edit, recolor_png)
    arr = np.asarray(Image.open(recolor_png).convert("RGB"))
    magenta_mask = (arr[..., 0] > 220) & (arr[..., 1] < 40) & (arr[..., 2] > 100) & (arr[..., 2] < 160)
    assert int(magenta_mask.sum()) > 500, "Recoloring node_a did not show magenta pixels in PowerPoint export"


def test_pptx_golden_04_rich_text_and_edit_roundtrip(ppt_session, tmp_path: Path):
    app, _ = ppt_session
    data = _load("golden_04_rich_text.json")
    pptx = tmp_path / "g04.pptx"
    compile_ir_to_pptx(data["ir"], data["text_manifest"], pptx, slide_preset="match_image")
    st = audit_pptx_static(pptx, text_manifest=data["text_manifest"])
    assert st["status"] == "PASS", st["errors"]

    snap = export_pptx_with_session(app, pptx, tmp_path / "g04.png")
    texts = " ".join(s["text"] for s in snap["shapes"])
    for expected in ("H2O", "deprecated", "科研图表", "Components", "Feasible Cone"):
        assert expected in texts, f"Missing text {expected!r} in PPTX DOM: {texts!r}"

    # L5 edit TextFrame2 in place & verify save/reopen
    pres = app.Presentations.Open(str(pptx), 0, 0, 0)
    try:
        sh = pres.Slides.Item(1).Shapes.Item("t_slant")
        sh.TextFrame2.TextRange.Text = "QA_EDIT_OK"
        pres.Save()
    finally:
        pres.Close()

    snap2 = export_pptx_with_session(app, pptx, tmp_path / "g04_edit.png")
    assert any("QA_EDIT_OK" in s["text"] for s in snap2["shapes"])


def test_pptx_golden_05_roundrect_curved_hatch_shadow(ppt_session, tmp_path: Path):
    app, _ = ppt_session
    ir = _load("golden_05_hatch_shadow.json")
    pptx = tmp_path / "g05.pptx"
    compile_ir_to_pptx(ir, None, pptx, slide_preset="match_image")
    assert audit_pptx_static(pptx)["status"] == "PASS"
    png = tmp_path / "g05.png"
    snap = export_pptx_with_session(app, pptx, png)
    assert snap["top_level_shape_count"] == 2
    img = np.asarray(Image.open(png).convert("RGB"), dtype=np.int32)
    rect_crop = img[180:320, 140:380]
    assert (rect_crop.mean(axis=2) < 252).mean() > 0.5
    assert (rect_crop[..., 0] - rect_crop[..., 2]).mean() > 10, "Rounded rect cream fill missing"
    hatch_crop = img[260:380, 620:780]
    assert (hatch_crop[..., 2] - hatch_crop[..., 0]).max() > 40, "Curved blue hatch fill missing"


def test_pptx_golden_06_1000_elements_stress_perf(ppt_session, tmp_path: Path):
    app, _ = ppt_session
    elements = []
    for i in range(1000):
        col = i % 40
        row = i // 40
        elements.append(
            {
                "id": f"s_{i:04d}",
                "kind": "shape",
                "shape_type": "rect",
                "qa_role": "node",
                "origin": "semantic_native",
                "z_index": i,
                "bbox": [20 + col * 24, 20 + row * 22, 18, 16],
                "style": {
                    "fill": f"#{(i * 37) % 200 + 30:02X}{(i * 73) % 200 + 30:02X}C0",
                    "stroke": "#333333",
                    "stroke_width": 0.5,
                },
            }
        )
    ir = {"schema_version": "1.0", "mode": "semantic", "canvas": {"width_px": 1000, "height_px": 600}, "elements": elements}
    pptx = tmp_path / "g06_stress.pptx"
    compile_ir_to_pptx(ir, None, pptx, slide_preset="match_image")
    assert audit_pptx_static(pptx)["status"] == "PASS"
    t0 = time.monotonic()
    snap = export_pptx_with_session(app, pptx, tmp_path / "g06_stress.png")
    elapsed = time.monotonic() - t0
    assert snap["top_level_shape_count"] == 1000
    assert elapsed < 15.0, f"1000-element PPTX open+export took {elapsed:.2f}s (>15s)"


def test_pptx_golden_07_degenerate_geometry_guard(ppt_session, tmp_path: Path):
    app, _ = ppt_session
    ir = _load("golden_07_degenerate.json")
    pptx = tmp_path / "g07.pptx"
    compile_ir_to_pptx(ir, None, pptx, slide_preset="match_image")
    assert audit_pptx_static(pptx)["status"] == "PASS"
    png = tmp_path / "g07.png"
    snap = export_pptx_with_session(app, pptx, png)
    assert snap["top_level_shape_count"] == 4
    img = np.asarray(Image.open(png).convert("RGB"))
    assert img[390, 585].mean() > 248, f"Open Bezier curve accidentally filled: {img[390, 585]}"


def test_pptx_golden_08_theme_ghosting_and_alpha_stacking(ppt_session, tmp_path: Path):
    app, _ = ppt_session
    ir = _load("golden_08_theme_alpha.json")
    pptx = tmp_path / "g08.pptx"
    compile_ir_to_pptx(ir, None, pptx, slide_preset="match_image")
    assert audit_pptx_static(pptx)["status"] == "PASS"
    png = tmp_path / "g08.png"
    export_pptx_with_session(app, pptx, png)
    img = np.asarray(Image.open(png).convert("RGB"))

    white_px = tuple(int(v) for v in img[170, 190])
    assert _delta_e(white_px, (255, 255, 255)) < 2.0, f"Theme ghosting on white box: {white_px}"

    red_px = tuple(int(v) for v in img[150, 440])
    assert _delta_e(red_px, (255, 128, 128)) < 3.0, f"Alpha red mismatch: {red_px}"

    overlap_px = tuple(int(v) for v in img[270, 560])
    assert overlap_px[2] > overlap_px[0] and overlap_px[0] > overlap_px[1], f"Alpha overlap wrong: {overlap_px}"


def test_pptx_golden_09_omml_equation_bridge(ppt_session, tmp_path: Path):
    app, _ = ppt_session
    data = _load("golden_09_office_aux_equation.json")
    pptx = tmp_path / "g09.pptx"
    res = compile_ir_to_pptx(
        data["ir"],
        data["text_manifest"],
        pptx,
        profile="fidelity_first",
        slide_preset="match_image",
        ppt_app=app,
    )
    assert res["aux_vector_imported"] == 1

    st = audit_pptx_static(pptx, text_manifest=data["text_manifest"])
    assert st["status"] == "PASS", st["errors"]
    assert st["aux_vector_count"] == 1

    png_1x = tmp_path / "g09_1x.png"
    png_3x = tmp_path / "g09_3x.png"
    snap = export_pptx_with_session(app, pptx, png_1x)
    export_pptx_with_session(app, pptx, png_3x, zoom_scale=3.0)
    aux_shapes = [s for s in snap["shapes"] if s.get("qa_origin") == "office_aux_vector"]
    assert len(aux_shapes) == 1
    assert aux_shapes[0]["latex"] == "a = \\frac{b + c}{d}"

    img1 = np.asarray(Image.open(png_1x).convert("RGB"))
    img3 = np.asarray(Image.open(png_3x).convert("RGB"))
    crop1 = img1[210:350, 260:740]
    crop3 = img3[630:1050, 780:2220]
    assert (crop1.mean(axis=2) < 200).sum() > 30, "Equation did not render visible ink"
    gx = np.abs(np.diff(crop3.mean(axis=2), axis=1))
    assert gx.max() > 80


def test_pptx_auto_standard_viewport_crop_landscape_and_portrait(ppt_session, tmp_path: Path):
    app, _ = ppt_session
    # Landscape 16:9
    ir_l = _load("golden_08_theme_alpha.json")
    pptx_l = tmp_path / "auto_land.pptx"
    res_l = compile_ir_to_pptx(ir_l, None, pptx_l, slide_preset="auto_standard")
    assert res_l["slide_preset"] == "16x9"
    assert audit_pptx_static(pptx_l)["status"] == "PASS"
    png_l = tmp_path / "auto_land.png"
    export_pptx_with_session(app, pptx_l, png_l)
    cropped_l = crop_pptx_content_viewport(pptx_l, png_l, tmp_path / "auto_land_crop.png")
    with Image.open(cropped_l) as im:
        w, h = im.size
        assert abs((w / h) - (ir_l["canvas"]["width_px"] / ir_l["canvas"]["height_px"])) < 0.02

    # Portrait A4
    ir_p = {
        "schema_version": "1.0",
        "mode": "semantic",
        "canvas": {"width_px": 600, "height_px": 1000},
        "elements": [
            {
                "id": "p_box",
                "kind": "shape",
                "shape_type": "rect",
                "qa_role": "node",
                "origin": "semantic_native",
                "z_index": 1,
                "bbox": [50, 50, 500, 900],
                "style": {"fill": "#DCEAF7", "stroke": "#111111", "stroke_width": 2},
            }
        ],
    }
    pptx_p = tmp_path / "auto_port.pptx"
    res_p = compile_ir_to_pptx(ir_p, None, pptx_p, slide_preset="auto_standard")
    assert res_p["slide_preset"] == "a4_portrait"
    assert audit_pptx_static(pptx_p)["status"] == "PASS"
    png_p = tmp_path / "auto_port.png"
    export_pptx_with_session(app, pptx_p, png_p)
    cropped_p = crop_pptx_content_viewport(pptx_p, png_p, tmp_path / "auto_port_crop.png")
    with Image.open(cropped_p) as im:
        w, h = im.size
        assert abs((w / h) - 0.6) < 0.02
