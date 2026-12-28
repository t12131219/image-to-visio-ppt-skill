#!/usr/bin/env python3
"""Tests for visio-forge v2:
1. pdf_ingest.py (vectors, shadings, native texts, RGBA sprites, high-DPI crop)
2. compose_primitives.py (boolean ops, parametric scientific groups, chroma-key RGBA sprite vectorizer)
3. Native nested `kind: "group"` compilation & static/COM verification in VSDX & PPTX
4. Recursive asymmetric BSP tree proposal & --layout-tree semantic leaf cropping
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw
import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from compose_primitives import (  # noqa: E402
    boolean_op,
    build_anp_cluster_group,
    build_colonic_crypt_group,
    build_dialysis_beaker_group,
    build_digital_scale_group,
    build_hydrogel_cube_group,
    build_phospholipid_bilayer_group,
    build_polymer_network_group,
    build_syringe_group,
    curve_frame_at,
    make_group,
    primitive_to_geom,
    vectorize_rgba_sprite_to_group,
)
from ir_to_pptx import compile_ir_to_pptx  # noqa: E402
from ir_to_vsdx import compile_ir_to_vsdx  # noqa: E402
from normalize_ir import normalize_ir  # noqa: E402
from partition_diagram import (  # noqa: E402
    audit_module_metrics,
    export_layout_tree_tiles,
    export_micro_zoom_crops,
    propose_hierarchical_tree,
    render_micro_qa_cards,
)
from pdf_ingest import ingest_pdf, render_pdf_crop  # noqa: E402
from verify_pptx import audit_pptx_static  # noqa: E402
from verify_vsdx import audit_vsdx_static  # noqa: E402


GA_PDF = REPO_ROOT / "Pictures" / "Graphical abstract.pdf"


@pytest.mark.skipif(not GA_PDF.exists(), reason="Graphical abstract.pdf not present")
def test_pdf_ingest_graphical_abstract(tmp_path: Path) -> None:
    manifest = ingest_pdf(GA_PDF, tmp_path / "pdf_out", render_dpi=150)
    assert manifest["canvas"]["width_px"] > 1000
    assert manifest["canvas"]["height_px"] > 700
    assert manifest["summary"]["drawing_count"] > 10
    assert manifest["summary"]["text_line_count"] >= 20
    assert manifest["summary"]["sprite_placement_count"] >= 20
    assert Path(manifest["page_render_png"]).exists()

    # Verify extracted sprites have real transparency & trimmed_bbox_px
    transparent = [s for s in manifest["sprites"] if s["has_transparency"]]
    assert len(transparent) >= 15
    assert Path(transparent[0]["file"]).exists()
    assert "trimmed_bbox_px" in transparent[0] and len(transparent[0]["trimmed_bbox_px"]) == 4
    assert "bbox_outer_px" in manifest["drawings"][0] and len(manifest["drawings"][0]["bbox_outer_px"]) == 4

    # Verify high-DPI direct PDF crop
    crop_out = tmp_path / "crop_hi.png"
    render_pdf_crop(GA_PDF, [0, 0, 400, 300], base_dpi=150, crop_dpi=300, out_png=crop_out)
    with Image.open(crop_out) as im:
        assert im.size[0] >= 780 and im.size[1] >= 580


def test_compose_primitives_booleans_and_builders(tmp_path: Path) -> None:
    r1 = primitive_to_geom({"type": "rect", "bbox": [10, 10, 100, 100]})
    c1 = primitive_to_geom({"type": "ellipse", "cx": 60, "cy": 60, "r": 25})
    st = {"fill": "#3A67AB", "stroke": "#111111", "stroke_width": 1.0}

    assert len(boolean_op("union", [r1, c1], id_prefix="u", style=st)) == 1
    sub = boolean_op("subtract", [r1, c1], id_prefix="s", style=st)
    assert len(sub) == 1
    assert len(sub[0]["subpaths"]) == 2  # outer rect + inner circular hole
    assert len(boolean_op("intersect", [r1, c1], id_prefix="i", style=st)) == 1
    comb = boolean_op("combine", [r1, c1], id_prefix="x", style=st)
    assert len(comb) == 1 and len(comb[0]["subpaths"]) == 2
    frags = boolean_op("fragment", [r1, c1], id_prefix="f", style=st)
    assert len(frags) >= 2

    # All parametric builders emit canonical group containers with children
    groups = [
        build_anp_cluster_group("g_anp", [20, 20, 120, 120]),
        build_polymer_network_group("g_poly", [160, 20, 140, 120]),
        build_dialysis_beaker_group("g_bf", [320, 20, 160, 200], variant="free"),
        build_dialysis_beaker_group("g_bh", [500, 20, 160, 200], variant="hydrogel"),
        build_syringe_group("g_syr", [20, 240, 260, 150]),
        build_hydrogel_cube_group("g_cub", [300, 240, 140, 140], degraded=False),
        build_hydrogel_cube_group("g_cub_d", [460, 240, 140, 140], degraded=True),
        build_phospholipid_bilayer_group("g_mem", [20, 420, 400, 160]),
        build_digital_scale_group("g_sc", [440, 440, 180, 90]),
        build_colonic_crypt_group("g_cr", [640, 240, 220, 240]),
    ]
    for g in groups:
        assert g["kind"] == "group"
        assert len(g["children"]) >= 3

    # Chroma-key RGBA sprite vectorizer strips magenta sentinel cleanly
    sp_png = tmp_path / "sprite_rgba.png"
    im = Image.new("RGBA", (120, 120), (0, 0, 0, 0))
    dr = ImageDraw.Draw(im)
    dr.ellipse([20, 20, 100, 100], fill=(45, 160, 110, 255))
    dr.ellipse([45, 45, 75, 75], fill=(255, 210, 80, 255))
    im.save(sp_png)
    sg = vectorize_rgba_sprite_to_group(
        sp_png, [10, 10, 120, 120], "g_sp", "Test Sprite",
        backdrop_rgb=(240, 240, 240),
        erase_bboxes_px=[[50, 50, 20, 20]],
        erase_fill_rgb=(255, 255, 255),
    )
    assert sg["kind"] == "group"
    assert len(sg["children"]) >= 1
    for ch in sg["children"]:
        f = (ch.get("style", {}).get("fill") or "").upper()
        assert f != "#FF00FF"

    # Per-module SSIM gate flags weak modules cleanly
    src_m = tmp_path / "src_m.png"
    ren_m = tmp_path / "ren_m.png"
    im_s = Image.new("RGB", (200, 100), (240, 240, 240))
    im_r = im_s.copy()
    ImageDraw.Draw(im_s).rectangle([10, 10, 90, 90], fill=(30, 80, 180))
    ImageDraw.Draw(im_r).rectangle([10, 10, 90, 90], fill=(30, 80, 180))
    ImageDraw.Draw(im_s).rectangle([110, 10, 190, 90], fill=(220, 40, 40))
    im_s.save(src_m)
    im_r.save(ren_m)
    gate = audit_module_metrics(src_m, ren_m, [{"id": "good", "bbox": [0, 0, 100, 100]}, {"id": "bad", "bbox": [100, 0, 100, 100]}], ssim_threshold=0.80)
    assert gate["ok"] is False
    assert gate["weak_modules"] == ["bad"]


def test_nested_groups_vsdx_and_pptx(tmp_path: Path) -> None:
    beaker = build_dialysis_beaker_group("grp_beaker", [80, 80, 180, 230], variant="free", z_index=30)
    scale_g = build_digital_scale_group("grp_scale", [320, 180, 200, 100], z_index=40)
    panel = make_group("grp_panel1", "Panel 1", [beaker, scale_g], z_index=20)

    ir = {
        "schema_version": "1.0",
        "mode": "semantic",
        "canvas": {"width_px": 800, "height_px": 400},
        "elements": [
            {"id": "bg", "kind": "shape", "shape_type": "rect", "qa_role": "background", "origin": "semantic_native", "z_index": 1, "bbox": [0, 0, 800, 400], "style": {"fill": "#F5F8FC", "stroke": None, "stroke_width": 0}},
            panel,
        ],
    }
    tm = {
        "schema_version": "2.0",
        "source_canvas": {"width": 800, "height": 400},
        "text_elements": [
            {
                "id": "t_lbl",
                "group_id": "grp_panel1",
                "binding": {"mode": "standalone"},
                "source_bbox": [95, 320, 150, 32],
                "anchor": {"h_align": "center", "v_align": "middle"},
                "rotation_deg": 0.0,
                "z_index": 100,
                "runs": [{"text": "Free ANPs", "font_family": "Arial", "font_size_px": 20.0, "fill": "#111111", "bold": True, "italic": False, "script": "normal"}],
            }
        ],
    }

    norm = normalize_ir(ir, tm)
    vsdx_out = tmp_path / "grouped.vsdx"
    pptx_out = tmp_path / "grouped.pptx"
    compile_ir_to_vsdx(norm, norm["normalized_text_manifest"], vsdx_out, profile="fidelity_first")
    compile_ir_to_pptx(norm, norm["normalized_text_manifest"], pptx_out, profile="fidelity_first", slide_preset="16x9")

    vs = audit_vsdx_static(vsdx_out, text_manifest=norm["normalized_text_manifest"])
    assert vs["status"] == "PASS", vs["errors"]
    assert vs["group_count"] >= 3
    assert vs["text_recall"] == 1.0
    assert vs["oob_area_ratio"] <= 0.01

    ps = audit_pptx_static(pptx_out, text_manifest=norm["normalized_text_manifest"])
    assert ps["status"] == "PASS", ps["errors"]
    assert ps["group_count"] >= 3
    assert ps["text_recall"] == 1.0
    assert ps["oob_area_ratio"] == 0.0


def test_hierarchical_bsp_and_layout_tree(tmp_path: Path) -> None:
    # Build synthetic asymmetric 4-panel layout: left stacked (P1, P2) + right 2 full columns (P3, P4)
    im = Image.new("RGB", (1200, 800), (255, 255, 255))
    dr = ImageDraw.Draw(im)
    dr.rectangle([20, 20, 700, 390], fill=(120, 160, 200))  # P1
    dr.rectangle([20, 415, 700, 780], fill=(210, 130, 130))  # P2
    dr.rectangle([725, 20, 955, 780], fill=(225, 238, 250))  # P3
    dr.rectangle([975, 20, 1180, 780], fill=(225, 238, 250))  # P4
    # Sparse bridge arrows crossing white gutters
    dr.rectangle([695, 190, 732, 208], fill=(40, 70, 140))
    dr.rectangle([695, 590, 732, 608], fill=(180, 50, 50))
    dr.rectangle([340, 386, 362, 422], fill=(40, 70, 140))
    img_path = tmp_path / "asym_4panel.png"
    im.save(img_path)

    overview = tmp_path / "overview.png"
    res = propose_hierarchical_tree(img_path, max_depth=2, output_overview_png=overview)
    assert res["strategy"] == "hierarchical_bsp"
    assert overview.exists()
    # Root should split into 3 vertical columns (left stacked column + P3 + P4)
    root_children = res["root"]["children"]
    assert len(root_children) == 3
    # First column must split vertically into P1 + P2; P3/P4 stay full-height leaves
    assert len(root_children[0]["children"]) == 2
    assert len(root_children[1]["children"]) == 0
    assert len(root_children[2]["children"]) == 0

    # Export semantic leaf tiles from the tree
    tiles = export_layout_tree_tiles(img_path, res, tmp_path / "tree_tiles")
    assert tiles["strategy"] == "layout_tree"
    assert tiles["tile_count"] == 4
    for t in tiles["tiles"]:
        assert Path(t["tile_png"]).exists()


def test_cutout_watertight_inpaint_and_builders(tmp_path: Path) -> None:
    # 1. Cutout sprite with concave/hollow silhouette + corner transparency -> zero corner leak & zero interior hole
    sp_path = tmp_path / "concave_sprite.png"
    im = Image.new("RGBA", (200, 200), (0, 0, 0, 0))
    dr = ImageDraw.Draw(im)
    # Diamond-like irregular foreground leaving 4 large transparent corners
    dr.polygon([(100, 14), (186, 100), (100, 186), (14, 100)], fill=(120, 185, 225, 255))
    dr.ellipse([58, 58, 142, 142], fill=(40, 175, 130, 255))
    dr.ellipse([82, 82, 118, 118], fill=(245, 210, 90, 255))
    im.save(sp_path)

    grp = vectorize_rgba_sprite_to_group(
        sp_path, [0, 0, 200, 200], "grp_cut", "Cutout Diamond",
        hierarchical="cutout", min_fg_overlap=0.25, backdrop_rgb=(200, 110, 110),
    )
    assert grp["kind"] == "group"
    assert len(grp["children"]) >= 2
    # None of the kept paths should be a full-bbox rectangular slab covering empty corners
    for ch in grp["children"]:
        xs = [p["a"][0] for sp in ch["subpaths"] for p in sp["points"]]
        ys = [p["a"][1] for sp in ch["subpaths"] for p in sp["points"]]
        pw = max(xs) - min(xs)
        ph = max(ys) - min(ys)
        assert not (pw > 195 and ph > 195), f"Unexpected full-bbox corner-leaking path: {pw}x{ph}"

    # 2. Glyph-stroke inpaint preserves underlying pink/red gradient starburst (NO solid white box!)
    burst_path = tmp_path / "burst.png"
    b_arr = np.zeros((160, 160, 4), dtype=np.uint8)
    # Smooth pink horizontal gradient background
    for x in range(160):
        b_arr[:, x, 0] = 248
        b_arr[:, x, 1] = int(170 + 60 * (x / 159.0))
        b_arr[:, x, 2] = int(175 + 55 * (x / 159.0))
        b_arr[:, x, 3] = 255
    b_im = Image.fromarray(b_arr, mode="RGBA")
    b_dr = ImageDraw.Draw(b_im)
    # Draw crisp dark text stroke in the center
    b_dr.rectangle([62, 68, 68, 94], fill=(15, 15, 20, 255))
    b_dr.rectangle([62, 78, 86, 84], fill=(15, 15, 20, 255))
    b_dr.rectangle([80, 68, 86, 94], fill=(15, 15, 20, 255))
    b_im.save(burst_path)

    grp_b = vectorize_rgba_sprite_to_group(
        burst_path, [0, 0, 160, 160], "grp_burst", "Burst Inpaint",
        erase_bboxes_px=[[56, 62, 38, 38]], erase_mode="inpaint",
    )
    fills = [(ch.get("style", {}).get("fill") or "").upper() for ch in grp_b["children"]]
    assert "#FFFFFF" not in fills, f"Inpaint painted a solid white box: {fills}"
    assert len(grp_b["children"]) >= 1

    # 3. curve_frame_at + rotated bilayer proteins & lipid exclusion zone
    _, _, t_deg, n_deg = curve_frame_at(lambda t: (t * 100.0, 50.0 + 20.0 * ((t - 0.5) * 2.0) ** 2), 0.1)
    assert t_deg < -10.0
    assert abs((n_deg - t_deg) % 360.0 - 90.0) < 1e-2 or abs((t_deg - n_deg) % 360.0 - 90.0) < 1e-2

    mem = build_phospholipid_bilayer_group("grp_mem2", [0, 0, 500, 140], protein_ts=(0.08, 0.92), protein_clearance=0.055)
    prots = [c for c in mem["children"] if "_prot" in c["id"]]
    assert len(prots) == 4
    assert abs(prots[0]["rotation_deg"]) > 5.0
    assert prots[0]["rotation_deg"] * prots[2]["rotation_deg"] < 0.0  # opposite tilt left vs right!

    # 4. Dialysis beaker has open-top U-wall (closed=False) flush with rim
    bkr = build_dialysis_beaker_group("grp_bkr2", [0, 0, 220, 320], variant="hydrogel")
    wall = [c for c in bkr["children"] if c["id"].endswith("_glass_wall")][0]
    assert wall["subpaths"][0]["closed"] is False


def test_micro_zoom_crops_and_qa_cards(tmp_path: Path) -> None:
    src_p = tmp_path / "src.png"
    ren_p = tmp_path / "ren.png"
    im_s = Image.new("RGB", (300, 200), (235, 240, 248))
    im_r = im_s.copy()
    ImageDraw.Draw(im_s).rectangle([20, 20, 110, 110], fill=(40, 120, 200))
    ImageDraw.Draw(im_r).rectangle([20, 20, 110, 110], fill=(40, 120, 200))
    ImageDraw.Draw(im_s).rectangle([160, 40, 260, 140], fill=(210, 60, 60))
    ImageDraw.Draw(im_r).rectangle([160, 40, 260, 140], fill=(60, 210, 90))
    im_s.save(src_p)
    im_r.save(ren_p)

    mods = [
        {"id": "mod_ok", "bbox": [10, 10, 110, 110]},
        {"id": "mod_bad", "bbox": [150, 30, 120, 120]},
    ]
    pre = export_micro_zoom_crops(src_p, mods, tmp_path / "pre", zoom_px=480)
    assert pre["ok"] is True and pre["count"] == 2
    assert Path(pre["crops"][0]["crop_png"]).exists()

    qa = render_micro_qa_cards(src_p, ren_p, mods, tmp_path / "qa", top_k=1, ssim_threshold=0.90, zoom_px=480)
    assert qa["ok"] is True and qa["count"] == 1
    assert qa["cards"][0]["id"] == "mod_bad"
    assert Path(qa["cards"][0]["card_png"]).exists()
    with Image.open(qa["cards"][0]["card_png"]) as cim:
        # 3-panel horizontal card must be much wider than tall
        assert cim.size[0] > cim.size[1] * 2
