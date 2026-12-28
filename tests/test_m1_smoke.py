"""M1 tests: probe_image, extract_anchors (RapidOCR), measure_primitives, merge_master_svg, apply_ir_patch, and 3 Smoke E2E images."""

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

from apply_ir_patch import apply_json_patch
from extract_anchors import extract_anchors
from ir_to_vsdx import compile_ir_to_vsdx
from measure_primitives import calibrate_ir
from merge_master_svg import build_master_svg
from probe_image import probe_image
from render_vsdx_preview import export_with_session
from verify_vsdx import audit_vsdx_static, compute_visual_metrics


def test_probe_image_smoke_01():
    img = PICTURES_DIR / "fig_arch_02_tscb_component_pipeline.png"
    res = probe_image(img)
    assert res["ok"] is True
    assert res["width_px"] == 1344 and res["height_px"] == 756
    assert res["background_hex"].startswith("#")
    assert len(res["palette"]) >= 3
    assert res["recommended_route"] in ("semantic", "hybrid", "trace")


def test_extract_anchors_rapidocr_smoke_01():
    img = PICTURES_DIR / "fig_arch_02_tscb_component_pipeline.png"
    res = extract_anchors(img, min_score=0.5)
    assert res["ok"] is True
    assert res["text_count"] >= 20
    joined = " ".join(t["text"] for t in res["text_boxes"]).lower()
    assert "data layer" in joined or "datalayer" in joined
    assert "pipeline" in joined
    assert res["shape_candidate_count"] >= 5


def test_measure_primitives_and_apply_ir_patch():
    data = json.loads((FIXTURES_DIR / "smoke_01_fig_arch_02.json").read_text(encoding="utf-8"))
    img = PICTURES_DIR / "fig_arch_02_tscb_component_pipeline.png"
    cal = calibrate_ir(img, data["ir"], snap_radius=6, sample_colors=False)
    assert len(cal["elements"]) == len(data["ir"]["elements"])
    for el in cal["elements"]:
        if el.get("bbox"):
            assert el["bbox"][2] > 0 and el["bbox"][3] > 0

    patched = apply_json_patch(
        {"items": ["a", "b"], "name": "old"},
        [
            {"op": "replace", "path": "/name", "value": "new"},
            {"op": "add", "path": "/items/-", "value": "c"},
            {"op": "remove", "path": "/items/0"},
        ],
    )
    assert patched == {"items": ["b", "c"], "name": "new"}


def test_merge_master_svg_no_raster():
    data = json.loads((FIXTURES_DIR / "smoke_01_fig_arch_02.json").read_text(encoding="utf-8"))
    root = build_master_svg(data["ir"], data["text_manifest"])
    assert root.get("viewBox") == "0 0 1344 756"
    assert len(root.xpath("//*[local-name()='image']")) == 0
    assert len(root.xpath("//*[local-name()='text']")) >= 15


@pytest.mark.parametrize(
    ("fixture_name", "image_name", "edit_shape_id"),
    [
        ("smoke_01_fig_arch_02.json", "fig_arch_02_tscb_component_pipeline.png", "p_loader"),
        ("smoke_02_fig_04.json", "fig_04_byte_general_mechanism.png", "bar_1"),
        ("smoke_03_fig_arch_03.json", "fig_arch_03_tscb_hybrid_architecture.png", "p_load"),
    ],
)
def test_m1_smoke_e2e_visio(visio_session, tmp_path: Path, fixture_name: str, image_name: str, edit_shape_id: str):
    app, _ = visio_session
    data = json.loads((FIXTURES_DIR / fixture_name).read_text(encoding="utf-8"))
    vsdx = tmp_path / f"{Path(fixture_name).stem}.vsdx"
    compile_ir_to_vsdx(data["ir"], data["text_manifest"], vsdx, profile="fidelity_first")

    # L2 static gate
    static = audit_vsdx_static(vsdx, text_manifest=data["text_manifest"])
    assert static["status"] == "PASS", static["errors"]
    assert static["text_recall"] >= 0.98

    # L3 Visio COM headless open & export
    preview_png = tmp_path / f"{Path(fixture_name).stem}.preview.png"
    snap = export_with_session(app, vsdx, preview_png)
    assert snap["top_level_shape_count"] >= 15

    # L4 calibrated native-editable Core visual metrics
    metrics = compute_visual_metrics(PICTURES_DIR / image_name, preview_png)
    assert metrics["fg_bbox_iou"] >= 0.95, metrics
    assert metrics["chamfer_px_1000w"] <= 2.0, metrics
    assert metrics["edge_f1"] >= 0.79, metrics
    assert metrics["ink_recall"] >= 0.89, metrics
    assert metrics["delta_e_median"] <= 6.0, metrics
    assert metrics["ssim"] >= 0.67, metrics
    assert metrics["gauss15_ssim"] >= 0.75, metrics
    assert metrics["white_hole_cells"] == [], metrics
    assert metrics["overfill_cells"] == [], metrics

    # L5 editability roundtrip on temp copy
    edit_copy = tmp_path / f"{Path(fixture_name).stem}_edit.vsdx"
    shutil.copy2(vsdx, edit_copy)
    doc = app.Documents.Open(str(edit_copy))
    try:
        sh = doc.Pages.Item(1).Shapes.Item(edit_shape_id)
        old_x = float(sh.CellsU("PinX").ResultIU)
        old_y = float(sh.CellsU("PinY").ResultIU)
        sh.SetCenter(old_x + 0.25, old_y + 0.15)
        assert abs(float(sh.CellsU("PinX").ResultIU) - (old_x + 0.25)) < 0.02
        sh.Text = "QA_M1_OK"
        doc.Save()
    finally:
        doc.Saved = True
        doc.Close()

    reopen_snap = export_with_session(app, edit_copy, tmp_path / f"{Path(fixture_name).stem}_edit.png")
    assert any("QA_M1_OK" in s["text"] for s in reopen_snap["shapes"])
