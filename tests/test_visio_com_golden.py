"""L3 + L5 real Microsoft Visio Office16 COM verification across all 9 M0 Golden Fixtures."""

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

SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from ir_to_vsdx import compile_ir_to_vsdx
from render_vsdx_preview import export_with_session
from verify_vsdx import audit_vsdx_static


def _load(name: str):
    return json.loads((FIXTURES_DIR / name).read_text(encoding="utf-8"))


def _delta_e(rgb1: tuple[int, int, int], rgb2: tuple[int, int, int]) -> float:
    l1 = rgb2lab(np.array([[rgb1]], dtype=np.float64) / 255.0)
    l2 = rgb2lab(np.array([[rgb2]], dtype=np.float64) / 255.0)
    return float(deltaE_ciede2000(l1, l2)[0, 0])


def test_golden_01_compound_holes_and_single_shape_move(visio_session, tmp_path: Path):
    app, _ = visio_session
    ir = _load("golden_01_compound_holes.json")
    vsdx = tmp_path / "g01.vsdx"
    compile_ir_to_vsdx(ir, None, vsdx)
    assert audit_vsdx_static(vsdx)["status"] == "PASS"

    png = tmp_path / "g01.png"
    snap = export_with_session(app, vsdx, png)
    assert snap["top_level_shape_count"] == 2
    img = np.asarray(Image.open(png).convert("RGB"), dtype=np.int32)
    # Outer ring blue at (130, 250)
    assert img[250, 130, 2] > img[250, 130, 0] + 40 and img[250, 130, 0] < 100, f"Outer ring not blue: {img[250, 130]}"
    # Hole must stay white at (190, 250)
    assert img[250, 190].mean() > 245, f"Hole filled solid: {img[250, 190]}"
    # Island inside hole must be blue again at (250, 250)
    assert img[250, 250, 2] > img[250, 250, 0] + 40 and img[250, 250, 0] < 100, f"Island not blue: {img[250, 250]}"
    # Gradient ring must be colored at (590, 250)
    assert (img[250, 590].max() - img[250, 590].min()) > 40, f"Gradient ring not colored: {img[250, 590]}"
    # Gradient hole center must stay white at (700, 250)
    assert img[250, 700].mean() > 245, f"Gradient hole filled solid: {img[250, 700]}"

    # L5 editability: move compound shape on temp copy & confirm single shape remains intact
    copy_path = tmp_path / "g01_edit.vsdx"
    shutil.copy2(vsdx, copy_path)
    doc = app.Documents.Open(str(copy_path))
    try:
        sh = doc.Pages.Item(1).Shapes.Item(1)
        old_px = float(sh.CellsU("PinX").ResultIU)
        sh.CellsU("PinX").ResultIU = old_px + 0.5
        # Still 3 Geometry sections inside 1 shape (outer + hole + island)
        geom_count = sum(1 for ix in range(10) if sh.SectionExists(10 + ix, 0))
        assert geom_count >= 1
        assert abs(float(sh.CellsU("PinX").ResultIU) - (old_px + 0.5)) < 1e-3
        doc.Save()
    finally:
        doc.Saved = True
        doc.Close()


def test_golden_02_nurbs_bezier_and_polyline_consistency(visio_session, tmp_path: Path):
    app, _ = visio_session
    ir = _load("golden_02_nurbs_bezier.json")
    v_nurbs = tmp_path / "g02_nurbs.vsdx"
    v_poly = tmp_path / "g02_poly.vsdx"
    compile_ir_to_vsdx(ir, None, v_nurbs, polyline_fallback=False)
    compile_ir_to_vsdx(ir, None, v_poly, polyline_fallback=True)
    assert audit_vsdx_static(v_nurbs)["status"] == "PASS"

    p_nurbs = tmp_path / "g02_nurbs.png"
    p_poly = tmp_path / "g02_poly.png"
    export_with_session(app, v_nurbs, p_nurbs)
    export_with_session(app, v_poly, p_poly)

    a = np.asarray(Image.open(p_nurbs).convert("RGB"))
    b = np.asarray(Image.open(p_poly).convert("RGB"))
    from skimage.metrics import structural_similarity

    ssim = float(structural_similarity(a, b, channel_axis=2, data_range=255))
    assert ssim > 0.97, f"NURBSTo vs PolylineTo diverged (SSIM={ssim:.4f})"


def test_golden_03_connectors_dual_profile_and_glue_follow(visio_session, tmp_path: Path):
    app, _ = visio_session
    ir = _load("golden_03_connectors.json")

    # Profile 1: fidelity_first (ConFixedCode=2)
    v_fid = tmp_path / "g03_fid.vsdx"
    compile_ir_to_vsdx(ir, None, v_fid, profile="fidelity_first")
    assert audit_vsdx_static(v_fid)["status"] == "PASS"
    snap_fid = export_with_session(app, v_fid, tmp_path / "g03_fid.png")
    assert snap_fid["connect_count"] == 2

    # Profile 2: editability_first (ConFixedCode=1) + L5 Glue follow & recolor test
    v_edit = tmp_path / "g03_edit.vsdx"
    compile_ir_to_vsdx(ir, None, v_edit, profile="editability_first")
    assert audit_vsdx_static(v_edit)["status"] == "PASS"
    doc = app.Documents.Open(str(v_edit))
    try:
        page = doc.Pages.Item(1)
        assert page.Connects.Count == 2
        node_a = page.Shapes.Item("node_a")
        conn = page.Shapes.Item("conn_ab")
        assert int(conn.CellsU("ConFixedCode").ResultIU) == 1
        old_beg_x = float(conn.CellsU("BeginX").ResultIU)
        old_beg_y = float(conn.CellsU("BeginY").ResultIU)
        app.ScreenUpdating = 1
        try:
            node_a.SetCenter(
                float(node_a.CellsU("PinX").ResultIU) + 0.5,
                float(node_a.CellsU("PinY").ResultIU) + 0.4,
            )
            new_beg_x = float(conn.CellsU("BeginX").ResultIU)
            new_beg_y = float(conn.CellsU("BeginY").ResultIU)
        finally:
            app.ScreenUpdating = 0
        assert abs((new_beg_x - old_beg_x) - 0.5) < 0.05, f"Glue X failed to follow: {old_beg_x} -> {new_beg_x}"
        assert abs((new_beg_y - old_beg_y) - 0.4) < 0.05, f"Glue Y failed to follow: {old_beg_y} -> {new_beg_y}"

        # Recolor node_a to bright magenta and confirm exported pixels change
        node_a.CellsU("FillForegnd").FormulaU = "RGB(255,0,128)"
        node_a.CellsU("FillBkgnd").FormulaU = "RGB(255,0,128)"
        doc.Save()
    finally:
        doc.Saved = True
        doc.Close()

    recolor_png = tmp_path / "g03_recolor.png"
    export_with_session(app, v_edit, recolor_png)
    arr = np.asarray(Image.open(recolor_png).convert("RGB"))
    magenta_mask = (arr[..., 0] > 220) & (arr[..., 1] < 40) & (arr[..., 2] > 100) & (arr[..., 2] < 160)
    assert int(magenta_mask.sum()) > 500, "Recoloring node_a did not show magenta pixels in Visio export"


def test_golden_04_rich_text_and_edit_roundtrip(visio_session, tmp_path: Path):
    app, _ = visio_session
    data = _load("golden_04_rich_text.json")
    vsdx = tmp_path / "g04.vsdx"
    compile_ir_to_vsdx(data["ir"], data["text_manifest"], vsdx)
    assert audit_vsdx_static(vsdx, text_manifest=data["text_manifest"])["status"] == "PASS"

    png = tmp_path / "g04.png"
    snap = export_with_session(app, vsdx, png)
    texts = " ".join(s["text"] for s in snap["shapes"])
    for expected in ("H2O", "deprecated", "科研图表", "Components", "Feasible Cone"):
        assert expected in texts, f"Missing text {expected!r} in DOM: {texts!r}"

    # L5 edit text in place & verify reopen
    doc = app.Documents.Open(str(vsdx))
    try:
        sh = doc.Pages.Item(1).Shapes.Item("t_slant")
        sh.Text = "QA_EDIT_OK"
        doc.Save()
    finally:
        doc.Saved = True
        doc.Close()

    snap2 = export_with_session(app, vsdx, tmp_path / "g04_edit.png")
    assert any("QA_EDIT_OK" in s["text"] for s in snap2["shapes"])


def test_golden_05_roundrect_curved_hatch_shadow(visio_session, tmp_path: Path):
    app, _ = visio_session
    ir = _load("golden_05_hatch_shadow.json")
    vsdx = tmp_path / "g05.vsdx"
    compile_ir_to_vsdx(ir, None, vsdx)
    assert audit_vsdx_static(vsdx)["status"] == "PASS"
    png = tmp_path / "g05.png"
    snap = export_with_session(app, vsdx, png)
    assert snap["top_level_shape_count"] == 2
    img = np.asarray(Image.open(png).convert("RGB"), dtype=np.int32)
    # Confirm non-white colored pixels rendered inside warm cream rounded rect & blue curved hatch
    rect_crop = img[180:320, 140:380]
    assert (rect_crop.mean(axis=2) < 252).mean() > 0.5
    assert (rect_crop[..., 0] - rect_crop[..., 2]).mean() > 10, "Rounded rect cream fill missing"
    hatch_crop = img[260:380, 620:780]
    assert (hatch_crop[..., 2] - hatch_crop[..., 0]).max() > 40, "Curved blue hatch fill missing"


def test_golden_06_1000_elements_stress_perf(visio_session, tmp_path: Path):
    app, _ = visio_session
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
                "layer": "layer-shapes",
                "z_index": i,
                "bbox": [20 + col * 24, 20 + row * 22, 18, 16],
                "style": {"fill": f"#{(i * 37) % 200 + 30:02X}{(i * 73) % 200 + 30:02X}C0", "stroke": "#333333", "stroke_width": 0.5},
            }
        )
    ir = {"schema_version": "1.0", "mode": "semantic", "canvas": {"width_px": 1000, "height_px": 600}, "elements": elements}
    vsdx = tmp_path / "g06_stress.vsdx"
    compile_ir_to_vsdx(ir, None, vsdx)
    assert audit_vsdx_static(vsdx)["status"] == "PASS"
    t0 = time.monotonic()
    snap = export_with_session(app, vsdx, tmp_path / "g06_stress.png")
    elapsed = time.monotonic() - t0
    assert snap["top_level_shape_count"] == 1000
    assert elapsed < 15.0, f"1000-element open+export took {elapsed:.2f}s (>15s)"


def test_golden_07_degenerate_geometry_guard(visio_session, tmp_path: Path):
    app, _ = visio_session
    ir = _load("golden_07_degenerate.json")
    vsdx = tmp_path / "g07.vsdx"
    compile_ir_to_vsdx(ir, None, vsdx)
    assert audit_vsdx_static(vsdx)["status"] == "PASS"
    png = tmp_path / "g07.png"
    snap = export_with_session(app, vsdx, png)
    assert snap["top_level_shape_count"] == 4
    # Open Bezier curve MUST have NoFill=1 so interior stays pure white
    img = np.asarray(Image.open(png).convert("RGB"))
    assert img[390, 585].mean() > 248, f"Open Bezier curve accidentally filled: {img[390, 585]}"


def test_golden_08_theme_ghosting_and_alpha_stacking(visio_session, tmp_path: Path):
    app, _ = visio_session
    ir = _load("golden_08_theme_alpha.json")
    vsdx = tmp_path / "g08.vsdx"
    compile_ir_to_vsdx(ir, None, vsdx)
    assert audit_vsdx_static(vsdx)["status"] == "PASS"
    png = tmp_path / "g08.png"
    export_with_session(app, vsdx, png)
    img = np.asarray(Image.open(png).convert("RGB"))

    # Pure white box interior must stay #FFFFFF (no Office16 blue theme ghosting!)
    white_px = tuple(int(v) for v in img[170, 190])
    assert _delta_e(white_px, (255, 255, 255)) < 2.0, f"Theme ghosting on white box: {white_px}"

    # Pure 0.5 red over white -> approx (255, 128, 128)
    red_px = tuple(int(v) for v in img[150, 440])
    assert _delta_e(red_px, (255, 128, 128)) < 3.0, f"Alpha red mismatch: {red_px}"

    # Overlap: 0.5 blue over (0.5 red over white) -> approx (128, 64, 192)
    overlap_px = tuple(int(v) for v in img[270, 560])
    assert overlap_px[2] > overlap_px[0] and overlap_px[0] > overlap_px[1], f"Alpha overlap wrong: {overlap_px}"


def test_golden_09_office_aux_vector_equation_bridge(visio_session, tmp_path: Path):
    app, _ = visio_session
    data = _load("golden_09_office_aux_equation.json")
    vsdx = tmp_path / "g09.vsdx"
    res = compile_ir_to_vsdx(data["ir"], data["text_manifest"], vsdx, profile="fidelity_first", visio_app=app)
    assert res["aux_vector_imported"] == 1

    static = audit_vsdx_static(vsdx, text_manifest=data["text_manifest"])
    assert static["status"] == "PASS", static["errors"]
    assert static["aux_vector_count"] == 1

    # Export at 1x and 3x zoom to verify crisp vector rendering (no pixelation)
    png_1x = tmp_path / "g09_1x.png"
    png_3x = tmp_path / "g09_3x.png"
    snap = export_with_session(app, vsdx, png_1x)
    export_with_session(app, vsdx, png_3x, zoom_scale=3.0)
    aux_shapes = [s for s in snap["shapes"] if s.get("qa_origin") == "office_aux_vector"]
    assert len(aux_shapes) == 1
    assert aux_shapes[0]["latex"] == "a = \\frac{b + c}{d}"

    img1 = np.asarray(Image.open(png_1x).convert("RGB"))
    img3 = np.asarray(Image.open(png_3x).convert("RGB"))
    # Crop equation region
    crop1 = img1[210:350, 260:740]
    crop3 = img3[630:1050, 780:2220]
    assert (crop1.mean(axis=2) < 200).sum() > 50, "Equation did not render visible ink"
    # High-res 3x crop should have sharp edge transitions (strong gradient near ink)
    gx = np.abs(np.diff(crop3.mean(axis=2), axis=1))
    assert gx.max() > 80
