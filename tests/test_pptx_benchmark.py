"""M6 tests: Full 16 benchmark + 2 live vtracer trace PPTX regression, cross-format parity, and editability_first glue."""

from __future__ import annotations

import json
from pathlib import Path
import shutil
import sys
import time
import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"
PICTURES_DIR = REPO_ROOT / "Pictures"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from extract_anchors import extract_anchors
from ir_to_pptx import compile_ir_to_pptx
from ir_to_vsdx import compile_ir_to_vsdx
from render_pptx_preview import export_pptx_with_session
from render_vsdx_preview import export_with_session
from vectorize import build_trace_ir
from verify_pptx import (
    audit_pptx_static,
    compute_cross_format_parity,
    compute_pptx_visual_metrics,
)

BENCHMARK_CASES = [
    ("smoke_01_fig_arch_02.json", "fig_arch_02_tscb_component_pipeline.png", "p_loader", 0.84, 0.74, 0.88),
    ("smoke_02_fig_04.json", "fig_04_byte_general_mechanism.png", "bar_1", 0.82, 0.70, 0.88),
    ("smoke_03_fig_arch_03.json", "fig_arch_03_tscb_hybrid_architecture.png", "p_load", 0.79, 0.64, 0.88),
    ("core_01_fig_arch_01.json", "fig_arch_01_tscb_macro_architecture.png", "c3_met", 0.84, 0.68, 0.82),
    ("core_02_snipaste_16_45_14.json", "Snipaste_2026-12-28_16-45-14.png", "c_final", 0.52, 0.63, 0.92),
    ("core_03_snipaste_16_44_50.json", "Snipaste_2026-12-28_16-44-50.png", "lb1_box", 0.64, 0.76, 0.58),
    ("core_04_fig_06.json", "fig_06_point_selection_mechanism.png", "bot_hdr", 0.62, 0.73, 0.64),
    ("complex_01_fig_01.json", "fig_01_piecewise_mechanism.png", "seg_hdr", 0.53, 0.70, 0.75),
    ("complex_02_fig_02.json", "fig_02_predictive_mechanism.png", "ct_root", 0.63, 0.62, 0.60),
    ("complex_03_fig_03.json", "fig_03_transform_mechanism.png", "st_exp", 0.65, 0.68, 0.68),
    ("complex_04_fig_05.json", "fig_05_numeric_coding_mechanism.png", "b_dict", 0.67, 0.71, 0.84),
    ("complex_05_fig_07.json", "fig_07_symbol_dictionary_mechanism.png", "bit_exact_pill", 0.77, 0.74, 0.78),
    ("complex_06_snipaste_16_44_30.json", "Snipaste_2026-12-28_16-44-30.png", "box_5b", 0.70, 0.62, 0.90),
    ("complex_07_snipaste_16_44_40.json", "Snipaste_2026-12-28_16-44-40.png", "b_l1", 0.55, 0.58, 0.62),
    ("complex_08_snipaste_16_45_00.json", "Snipaste_2026-12-28_16-45-00.png", "f_c1", 0.65, 0.65, 0.70),
    ("complex_09_snipaste_16_54_46.json", "Snipaste_2026-12-28_16-54-46.png", "leg_bg", 0.76, 0.60, 0.92),
]


@pytest.mark.parametrize(
    ("fixture_name", "image_name", "edit_shape_id", "min_edge_f1", "min_ssim", "min_ink_recall"),
    BENCHMARK_CASES,
)
def test_m6_pptx_16_benchmark_and_cross_format_parity(
    visio_session,
    ppt_session,
    tmp_path: Path,
    fixture_name: str,
    image_name: str,
    edit_shape_id: str,
    min_edge_f1: float,
    min_ssim: float,
    min_ink_recall: float,
):
    vapp, _ = visio_session
    papp, _ = ppt_session
    stem = Path(fixture_name).stem
    data = json.loads((FIXTURES_DIR / fixture_name).read_text(encoding="utf-8"))

    vsdx = tmp_path / f"{stem}.vsdx"
    pptx = tmp_path / f"{stem}.pptx"
    compile_ir_to_vsdx(data["ir"], data["text_manifest"], vsdx, profile="fidelity_first")
    compile_ir_to_pptx(data["ir"], data["text_manifest"], pptx, profile="fidelity_first", slide_preset="auto_standard")

    # L2 static gate
    static = audit_pptx_static(pptx, text_manifest=data["text_manifest"])
    assert static["status"] == "PASS", static["errors"]
    assert static["text_recall"] >= 0.96

    # L3 headless Office COM renders (< 15s budget for PPTX)
    vpng = tmp_path / f"{stem}.vsdx.png"
    ppng = tmp_path / f"{stem}.pptx.png"
    export_with_session(vapp, vsdx, vpng)
    t0 = time.perf_counter()
    snap_p = export_pptx_with_session(papp, pptx, ppng)
    elapsed = time.perf_counter() - t0
    assert elapsed < 15.0, f"{fixture_name} PPTX open+export took {elapsed:.2f}s >= 15.0s"
    assert snap_p["top_level_shape_count"] >= 10

    # L4 visual fidelity against source PNG (auto_standard cropped to content viewport)
    metrics = compute_pptx_visual_metrics(PICTURES_DIR / image_name, pptx, ppng)
    assert metrics["fg_bbox_iou"] >= 0.85, metrics
    assert metrics["edge_f1"] >= min_edge_f1, metrics
    assert metrics["ssim"] >= min_ssim, metrics
    assert metrics["ink_recall"] >= min_ink_recall, metrics
    assert metrics["white_hole_cells"] == [], metrics
    assert metrics["overfill_cells"] == [], metrics

    # Cross-format parity (Visio preview vs cropped PPTX preview from the same IR)
    parity = compute_cross_format_parity(vpng, pptx, ppng)
    assert parity["parity_fg_bbox_iou"] >= 0.94, parity
    assert parity["parity_gauss15_ssim"] >= 0.83, parity
    assert parity["parity_white_hole_cells"] == [], parity
    assert parity["parity_overfill_cells"] == [], parity

    # L5 editability check on temp copy
    copy_path = tmp_path / f"{stem}_edit.pptx"
    shutil.copy2(pptx, copy_path)
    pres = papp.Presentations.Open(str(copy_path), 0, 0, 0)
    try:
        sh = pres.Slides.Item(1).Shapes.Item(edit_shape_id)
        old_l, old_t = float(sh.Left), float(sh.Top)
        sh.Left = old_l + 14.4
        sh.Top = old_t + 10.8
        assert abs(float(sh.Left) - (old_l + 14.4)) < 0.5
        assert abs(float(sh.Top) - (old_t + 10.8)) < 0.5
        pres.Save()
    finally:
        pres.Close()


@pytest.mark.parametrize(
    ("image_name", "min_edge_f1", "min_ssim", "min_ink_recall"),
    [
        ("Snipaste_2026-12-28_17-15-10.png", 0.88, 0.82, 0.92),
        ("Snipaste_2026-12-28_17-18-34.png", 0.85, 0.80, 0.88),
    ],
)
def test_m6_pptx_trace_mode_vtracer_and_parity(
    visio_session,
    ppt_session,
    tmp_path: Path,
    image_name: str,
    min_edge_f1: float,
    min_ssim: float,
    min_ink_recall: float,
):
    vapp, _ = visio_session
    papp, _ = ppt_session
    img_path = PICTURES_DIR / image_name
    stem = Path(image_name).stem
    anchors = extract_anchors(img_path, min_score=0.45)
    ir, tm = build_trace_ir(
        img_path,
        anchors,
        backend="local_vtracer",
        max_paths=600,
        filter_speckle=10,
        work_dir=tmp_path / "trace_work",
    )

    vsdx = tmp_path / f"trace_{stem}.vsdx"
    pptx = tmp_path / f"trace_{stem}.pptx"
    compile_ir_to_vsdx(ir, tm, vsdx, profile="fidelity_first")
    compile_ir_to_pptx(ir, tm, pptx, profile="fidelity_first", slide_preset="auto_standard")

    static = audit_pptx_static(pptx, text_manifest=tm)
    assert static["status"] == "PASS", static["errors"]
    assert static["text_recall"] >= 0.96

    vpng = tmp_path / f"trace_{stem}.vsdx.png"
    ppng = tmp_path / f"trace_{stem}.pptx.png"
    export_with_session(vapp, vsdx, vpng)
    t0 = time.perf_counter()
    export_pptx_with_session(papp, pptx, ppng)
    elapsed = time.perf_counter() - t0
    assert elapsed < 15.0

    metrics = compute_pptx_visual_metrics(img_path, pptx, ppng)
    assert metrics["fg_bbox_iou"] >= 0.85, metrics
    assert metrics["edge_f1"] >= min_edge_f1, metrics
    assert metrics["ssim"] >= min_ssim, metrics
    assert metrics["ink_recall"] >= min_ink_recall, metrics
    assert metrics["white_hole_cells"] == [], metrics
    assert metrics["overfill_cells"] == [], metrics

    parity = compute_cross_format_parity(vpng, pptx, ppng)
    assert parity["parity_fg_bbox_iou"] >= 0.94, parity
    assert parity["parity_gauss15_ssim"] >= 0.85, parity
    assert parity["parity_delta_e_median"] <= 4.0, parity
    assert parity["parity_white_hole_cells"] == [], parity
    assert parity["parity_overfill_cells"] == [], parity

    # L5 edit check on a native OCR text shape
    edit_id = tm["text_elements"][0]["id"]
    copy_path = tmp_path / f"trace_{stem}_edit.pptx"
    shutil.copy2(pptx, copy_path)
    pres = papp.Presentations.Open(str(copy_path), 0, 0, 0)
    try:
        sh = pres.Slides.Item(1).Shapes.Item(edit_id)
        old_l = float(sh.Left)
        sh.Left = old_l + 10.0
        assert abs(float(sh.Left) - (old_l + 10.0)) < 0.5
        pres.Save()
    finally:
        pres.Close()


def test_m6_pptx_editability_first_glue_follow(ppt_session, tmp_path: Path):
    """Verify >=85% live <p:cxnSp> glue follow rate in PowerPoint COM editability_first mode."""
    papp, _ = ppt_session
    c02 = json.loads((FIXTURES_DIR / "core_02_snipaste_16_45_14.json").read_text(encoding="utf-8"))
    pptx = tmp_path / "core_02_edit.pptx"
    compile_ir_to_pptx(c02["ir"], c02["text_manifest"], pptx, profile="editability_first", slide_preset="auto_standard")
    assert audit_pptx_static(pptx)["status"] == "PASS"

    pres = papp.Presentations.Open(str(pptx), 0, 0, 0)
    try:
        slide = pres.Slides.Item(1)
        test_nodes = ["c_confirm", "c_restore", "c_pred_mech", "e_confirm", "m_freq", "m_real"]
        total = 0
        followed = 0
        for nid in test_nodes:
            node = slide.Shapes.Item(nid)
            attached = []
            for i in range(1, slide.Shapes.Count + 1):
                sh = slide.Shapes.Item(i)
                try:
                    if not bool(sh.Connector):
                        continue
                    cf = sh.ConnectorFormat
                    if (cf.BeginConnected and cf.BeginConnectedShape.Name == nid) or (
                        cf.EndConnected and cf.EndConnectedShape.Name == nid
                    ):
                        attached.append((sh, float(sh.Left), float(sh.Top), float(sh.Width), float(sh.Height)))
                except Exception:
                    continue
            old_l, old_t = float(node.Left), float(node.Top)
            node.Left = old_l + 24.0
            node.Top = old_t + 18.0
            for sh, ol, ot, ow, oh in attached:
                total += 1
                if (
                    abs(float(sh.Left) - ol) > 1.0
                    or abs(float(sh.Top) - ot) > 1.0
                    or abs(float(sh.Width) - ow) > 1.0
                    or abs(float(sh.Height) - oh) > 1.0
                ):
                    followed += 1
            node.Left = old_l
            node.Top = old_t
        assert total >= 10
        assert (followed / total) >= 0.85, f"PPTX glue follow rate {followed}/{total} < 85%"
    finally:
        pres.Close()
