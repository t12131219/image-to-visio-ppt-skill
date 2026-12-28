"""M2 tests: remove_text_local, vectorize backends (skimage + vtracer), Core 4 E2E, and dual-profile 1D Glue."""

from __future__ import annotations

import json
from pathlib import Path
import shutil
import sys
from lxml import etree
import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"
PICTURES_DIR = REPO_ROOT / "Pictures"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from ir_to_vsdx import compile_ir_to_vsdx
from remove_text_local import remove_text_local
from render_vsdx_preview import export_with_session
from vectorize import VectorizeOptions, svg_to_ir_freeform_elements, vectorize
from verify_vsdx import audit_vsdx_static, compute_visual_metrics


def test_remove_text_local_and_vectorize_backends(tmp_path: Path):
    src = PICTURES_DIR / "fig_06_point_selection_mechanism.png"
    data = json.loads((FIXTURES_DIR / "core_04_fig_06.json").read_text(encoding="utf-8"))

    # Local glyph-level text removal on subplot (a) ROI
    cleaned = tmp_path / "fig06_clean.png"
    r_clean = remove_text_local(src, data["text_manifest"], cleaned, roi=(60, 58, 600, 246))
    assert r_clean["ok"] is True
    assert cleaned.is_file()
    assert r_clean["width_px"] == 1344 and r_clean["height_px"] == 756

    opts = VectorizeOptions(roi_bbox=(1040, 470, 260, 135), simplify_tolerance_px=1.5, max_paths=500)
    # 1) local_skimage_contours
    sk_svg = tmp_path / "swab_sk.svg"
    res_sk = vectorize(cleaned, sk_svg, backend="local_skimage_contours", opts=opts)
    assert res_sk.path_count >= 1
    assert res_sk.cost_credits == 0.0
    sk_root = etree.fromstring(sk_svg.read_bytes())
    assert len(sk_root.xpath("//*[local-name()='image']")) == 0

    # 2) local_vtracer
    vt_svg = tmp_path / "swab_vt.svg"
    res_vt = vectorize(cleaned, vt_svg, backend="local_vtracer", opts=opts)
    assert res_vt.path_count >= 1
    assert res_vt.cost_credits == 0.0
    vt_root = etree.fromstring(vt_svg.read_bytes())
    assert len(vt_root.xpath("//*[local-name()='image']")) == 0

    # Convert traced SVG into IR freeform_path elements
    elems = svg_to_ir_freeform_elements(vt_svg, origin="roi_freeform", max_elements=50)
    assert len(elems) >= 1
    assert elems[0]["kind"] == "freeform_path"
    assert elems[0]["origin"] == "roi_freeform"
    assert len(elems[0]["subpaths"]) >= 1


@pytest.mark.parametrize(
    ("fixture_name", "image_name", "edit_shape_id", "min_edge_f1", "min_ssim", "min_ink_recall"),
    [
        ("core_01_fig_arch_01.json", "fig_arch_01_tscb_macro_architecture.png", "c3_met", 0.84, 0.68, 0.82),
        ("core_02_snipaste_16_45_14.json", "Snipaste_2026-12-28_16-45-14.png", "c_final", 0.50, 0.65, 0.92),
        ("core_03_snipaste_16_44_50.json", "Snipaste_2026-12-28_16-44-50.png", "lb1_box", 0.62, 0.78, 0.55),
        ("core_04_fig_06.json", "fig_06_point_selection_mechanism.png", "bot_hdr", 0.63, 0.74, 0.62),
    ],
)
def test_m2_core_e2e_visio(
    visio_session,
    tmp_path: Path,
    fixture_name: str,
    image_name: str,
    edit_shape_id: str,
    min_edge_f1: float,
    min_ssim: float,
    min_ink_recall: float,
):
    app, _ = visio_session
    data = json.loads((FIXTURES_DIR / fixture_name).read_text(encoding="utf-8"))
    vsdx = tmp_path / f"{Path(fixture_name).stem}.vsdx"
    compile_ir_to_vsdx(data["ir"], data["text_manifest"], vsdx, profile="fidelity_first")

    # L2 static gate
    static = audit_vsdx_static(vsdx, text_manifest=data["text_manifest"])
    assert static["status"] == "PASS", static["errors"]
    assert static["text_recall"] >= 0.98

    # L3 headless Visio COM render
    png = tmp_path / f"{Path(fixture_name).stem}.preview.png"
    snap = export_with_session(app, vsdx, png)
    assert snap["top_level_shape_count"] >= 15

    # L4 visual fidelity & whiteboard guard
    metrics = compute_visual_metrics(PICTURES_DIR / image_name, png)
    assert metrics["fg_bbox_iou"] >= 0.92, metrics
    assert metrics["edge_f1"] >= min_edge_f1, metrics
    assert metrics["ssim"] >= min_ssim, metrics
    assert metrics["ink_recall"] >= min_ink_recall, metrics
    assert metrics["white_hole_cells"] == [], metrics
    assert metrics["overfill_cells"] == [], metrics

    # L5 editability check on temp copy
    copy_path = tmp_path / f"{Path(fixture_name).stem}_edit.vsdx"
    shutil.copy2(vsdx, copy_path)
    doc = app.Documents.Open(str(copy_path))
    try:
        sh = doc.Pages.Item(1).Shapes.Item(edit_shape_id)
        old_x = float(sh.CellsU("PinX").ResultIU)
        old_y = float(sh.CellsU("PinY").ResultIU)
        sh.SetCenter(old_x + 0.2, old_y + 0.15)
        assert abs(float(sh.CellsU("PinX").ResultIU) - (old_x + 0.2)) < 0.03
        doc.Save()
    finally:
        doc.Saved = True
        doc.Close()


def test_m2_dual_profile_glue_follow_on_orthogonal_diagram(visio_session, tmp_path: Path):
    """Verify ConFixedCode=2 in fidelity_first and >=85% live 1D Glue follow in editability_first."""
    app, _ = visio_session
    data = json.loads((FIXTURES_DIR / "core_02_snipaste_16_45_14.json").read_text(encoding="utf-8"))

    # 1) fidelity_first -> ConFixedCode=2
    v_fid = tmp_path / "c02_fid.vsdx"
    compile_ir_to_vsdx(data["ir"], data["text_manifest"], v_fid, profile="fidelity_first")
    assert audit_vsdx_static(v_fid)["status"] == "PASS"
    doc_f = app.Documents.Open(str(v_fid))
    try:
        conn = doc_f.Pages.Item(1).Shapes.Item("conn_c_pred_conf")
        assert int(conn.CellsU("ConFixedCode").ResultIU) == 2
    finally:
        doc_f.Saved = True
        doc_f.Close()

    # 2) editability_first -> ConFixedCode=1 + >=85% Glue follow when moving nodes
    v_edit = tmp_path / "c02_edit.vsdx"
    compile_ir_to_vsdx(data["ir"], data["text_manifest"], v_edit, profile="editability_first")
    assert audit_vsdx_static(v_edit)["status"] == "PASS"
    doc_e = app.Documents.Open(str(v_edit))
    try:
        page = doc_e.Pages.Item(1)
        assert page.Connects.Count >= 30
        app.ScreenUpdating = 1
        try:
            # Test moving 6 key nodes with many attached connectors
            test_nodes = ["c_confirm", "c_restore", "c_pred_mech", "e_confirm", "m_freq", "m_real"]
            total_checked = 0
            total_followed = 0
            for nid in test_nodes:
                node = page.Shapes.Item(nid)
                attached = []
                for ci in range(1, page.Connects.Count + 1):
                    c = page.Connects.Item(ci)
                    if c.ToSheet.NameU == nid:
                        fsh = c.FromSheet
                        fcell = c.FromCell.Name
                        attached.append((fsh, fcell, float(fsh.CellsU(fcell).ResultIU)))
                old_px = float(node.CellsU("PinX").ResultIU)
                old_py = float(node.CellsU("PinY").ResultIU)
                dx, dy = 0.25, 0.20
                node.SetCenter(old_px + dx, old_py + dy)
                for fsh, fcell, old_val in attached:
                    total_checked += 1
                    new_val = float(fsh.CellsU(fcell).ResultIU)
                    expected = old_val + (dx if fcell.endswith("X") else dy)
                    if abs(new_val - expected) < 0.05:
                        total_followed += 1
                # Restore node position before next node check
                node.SetCenter(old_px, old_py)
            assert total_checked >= 10
            follow_rate = total_followed / total_checked
            assert follow_rate >= 0.85, f"Glue follow rate {follow_rate:.2%} < 85% ({total_followed}/{total_checked})"
        finally:
            app.ScreenUpdating = 0
    finally:
        doc_e.Saved = True
        doc_e.Close()
