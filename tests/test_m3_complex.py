"""M3 tests: Complex Tier 3 (9 images), automated local_vtracer trace mode (2 images), hatch/strikethrough/xiaomiao guard."""

from __future__ import annotations

import json
from pathlib import Path
import shutil
import sys
import time
import zipfile
from lxml import etree
import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"
PICTURES_DIR = REPO_ROOT / "Pictures"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from extract_anchors import extract_anchors
from ir_to_vsdx import compile_ir_to_vsdx
from render_vsdx_preview import export_with_session
from vectorize import build_trace_ir, vectorize
from verify_vsdx import audit_vsdx_static, compute_visual_metrics


COMPLEX_CASES = [
    ("complex_01_fig_01.json", "fig_01_piecewise_mechanism.png", "seg_hdr", 0.50, 0.72, 0.75),
    ("complex_02_fig_02.json", "fig_02_predictive_mechanism.png", "ct_root", 0.62, 0.63, 0.60),
    ("complex_03_fig_03.json", "fig_03_transform_mechanism.png", "st_exp", 0.64, 0.68, 0.66),
    ("complex_04_fig_05.json", "fig_05_numeric_coding_mechanism.png", "b_dict", 0.66, 0.71, 0.82),
    ("complex_05_fig_07.json", "fig_07_symbol_dictionary_mechanism.png", "bit_exact_pill", 0.77, 0.74, 0.78),
    ("complex_06_snipaste_16_44_30.json", "Snipaste_2026-12-28_16-44-30.png", "box_5b", 0.66, 0.62, 0.88),
    ("complex_07_snipaste_16_44_40.json", "Snipaste_2026-12-28_16-44-40.png", "b_l1", 0.54, 0.59, 0.58),
    ("complex_08_snipaste_16_45_00.json", "Snipaste_2026-12-28_16-45-00.png", "f_c1", 0.65, 0.65, 0.65),
    ("complex_09_snipaste_16_54_46.json", "Snipaste_2026-12-28_16-54-46.png", "leg_bg", 0.75, 0.60, 0.90),
]


@pytest.mark.parametrize(
    ("fixture_name", "image_name", "edit_shape_id", "min_edge_f1", "min_ssim", "min_ink_recall"),
    COMPLEX_CASES,
)
def test_m3_complex_e2e_visio(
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
    assert static["text_recall"] >= 0.96

    # L3 headless Visio COM render (< 15s budget)
    png = tmp_path / f"{Path(fixture_name).stem}.preview.png"
    t0 = time.perf_counter()
    snap = export_with_session(app, vsdx, png)
    elapsed = time.perf_counter() - t0
    assert elapsed < 15.0, f"{fixture_name} open+export took {elapsed:.2f}s >= 15.0s"
    assert snap["top_level_shape_count"] >= 50

    # L4 visual fidelity & whiteboard guard
    metrics = compute_visual_metrics(PICTURES_DIR / image_name, png)
    assert metrics["fg_bbox_iou"] >= 0.85, metrics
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


@pytest.mark.parametrize(
    ("image_name", "min_edge_f1", "min_ssim", "min_ink_recall"),
    [
        ("Snipaste_2026-12-28_17-15-10.png", 0.88, 0.82, 0.92),
        ("Snipaste_2026-12-28_17-18-34.png", 0.85, 0.80, 0.88),
    ],
)
def test_m3_trace_mode_vtracer_e2e(
    visio_session,
    tmp_path: Path,
    image_name: str,
    min_edge_f1: float,
    min_ssim: float,
    min_ink_recall: float,
):
    app, _ = visio_session
    img_path = PICTURES_DIR / image_name
    anchors = extract_anchors(img_path, min_score=0.45)
    assert anchors["text_count"] >= 10

    ir, tm = build_trace_ir(
        img_path,
        anchors,
        backend="local_vtracer",
        max_paths=600,
        filter_speckle=10,
        work_dir=tmp_path / "trace_work",
    )
    assert ir["mode"] == "trace"
    assert len(ir["elements"]) >= 20
    assert len(tm["text_elements"]) >= 10

    vsdx = tmp_path / f"trace_{Path(image_name).stem}.vsdx"
    compile_ir_to_vsdx(ir, tm, vsdx, profile="fidelity_first")

    # L2 static gate (zero raster <image> / zero bitmap smuggling)
    static = audit_vsdx_static(vsdx, text_manifest=tm)
    assert static["status"] == "PASS", static["errors"]
    assert static["text_recall"] >= 0.96

    # L3 Visio COM render (< 15s budget)
    png = tmp_path / f"trace_{Path(image_name).stem}.preview.png"
    t0 = time.perf_counter()
    snap = export_with_session(app, vsdx, png)
    elapsed = time.perf_counter() - t0
    assert elapsed < 15.0, f"{image_name} trace open+export took {elapsed:.2f}s >= 15.0s"
    assert snap["top_level_shape_count"] >= 30

    # L4 visual fidelity
    metrics = compute_visual_metrics(img_path, png)
    assert metrics["fg_bbox_iou"] >= 0.85, metrics
    assert metrics["edge_f1"] >= min_edge_f1, metrics
    assert metrics["ssim"] >= min_ssim, metrics
    assert metrics["ink_recall"] >= min_ink_recall, metrics
    assert metrics["white_hole_cells"] == [], metrics
    assert metrics["overfill_cells"] == [], metrics

    # L5 edit check on a native OCR text shape
    edit_id = tm["text_elements"][0]["id"]
    copy_path = tmp_path / f"trace_{Path(image_name).stem}_edit.vsdx"
    shutil.copy2(vsdx, copy_path)
    doc = app.Documents.Open(str(copy_path))
    try:
        sh = doc.Pages.Item(1).Shapes.Item(edit_id)
        old_x = float(sh.CellsU("PinX").ResultIU)
        old_y = float(sh.CellsU("PinY").ResultIU)
        sh.SetCenter(old_x + 0.15, old_y + 0.1)
        assert abs(float(sh.CellsU("PinX").ResultIU) - (old_x + 0.15)) < 0.03
        doc.Save()
    finally:
        doc.Saved = True
        doc.Close()


def test_m3_hatch_strikethrough_and_xiaomiao_guard(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    # 1) Verify FillPattern="2" (diagonal_up) in complex_05_fig_07 and complex_08_snipaste_16_45_00
    for fx_name in ("complex_05_fig_07.json", "complex_08_snipaste_16_45_00.json"):
        data = json.loads((FIXTURES_DIR / fx_name).read_text(encoding="utf-8"))
        out_v = tmp_path / f"{Path(fx_name).stem}.vsdx"
        compile_ir_to_vsdx(data["ir"], data["text_manifest"], out_v, profile="fidelity_first")
        with zipfile.ZipFile(out_v, "r") as z:
            root = etree.fromstring(z.read("visio/pages/page1.xml"))
            pats = root.xpath("//*[local-name()='Cell'][@N='FillPattern' and @V='2']")
            assert len(pats) >= 1, f"Expected FillPattern='2' in {fx_name}"

    # 2) Verify Strikethru="1" in complex_02_fig_02
    data2 = json.loads((FIXTURES_DIR / "complex_02_fig_02.json").read_text(encoding="utf-8"))
    out_v2 = tmp_path / "complex_02_fig_02.vsdx"
    compile_ir_to_vsdx(data2["ir"], data2["text_manifest"], out_v2, profile="fidelity_first")
    with zipfile.ZipFile(out_v2, "r") as z:
        root = etree.fromstring(z.read("visio/pages/page1.xml"))
        st = root.xpath("//*[local-name()='Cell'][@N='Strikethru' and @V='1']")
        assert len(st) >= 1, "Expected Strikethru='1' in complex_02_fig_02"

    # 3) Verify xiaomiao_api raises clear RuntimeError when XIAOMIAO_API_KEY is unset
    monkeypatch.delenv("XIAOMIAO_API_KEY", raising=False)
    with pytest.raises(RuntimeError, match="XIAOMIAO_API_KEY"):
        vectorize(
            PICTURES_DIR / "fig_07_symbol_dictionary_mechanism.png",
            tmp_path / "unused.svg",
            backend="xiaomiao_api",
        )
