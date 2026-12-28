"""Regression tests for systemic visio-forge pipeline upgrades:
1. Structural auto-router (probe_image.py)
2. Interior mode fg/bg color estimation & border-safe text removal (extract_anchors.py, remove_text_local.py)
3. Anchor-aware standalone text bounds (oob=0) & unified z_index interleaving (ir_to_vsdx.py)
"""

from __future__ import annotations

from pathlib import Path
import sys
import zipfile
from lxml import etree
import numpy as np
from PIL import Image, ImageDraw

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
PICTURES_DIR = REPO_ROOT / "Pictures"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from extract_anchors import _sample_fg_bg
from ir_to_vsdx import VISIO_NS, compile_ir_to_vsdx
from probe_image import probe_image
from remove_text_local import remove_text_local
from verify_vsdx import audit_vsdx_static


def _lum(hex_color: str) -> float:
    r = int(hex_color[1:3], 16)
    g = int(hex_color[3:5], 16)
    b = int(hex_color[5:7], 16)
    return 0.299 * r + 0.587 * g + 0.114 * b


def _make_narrow_bordered_box_img(tmp_path: Path) -> tuple[Path, list[int]]:
    im = Image.new("RGB", (220, 100), (255, 255, 255))
    draw = ImageDraw.Draw(im)
    # Narrow pastel box with thick 4px black border
    draw.rectangle([40, 28, 180, 62], fill=(243, 245, 200), outline=(0, 0, 0), width=4)
    # Simulate crisp dark text strokes tightly inside the narrow box
    for tx in (54, 68, 82, 98, 114, 130, 146, 160):
        draw.rectangle([tx, 37, tx + 5, 53], fill=(20, 20, 20))
    out = tmp_path / "narrow_box.png"
    im.save(out)
    # Text bbox closely hugs the inner text right next to the 4px black borders
    return out, [46, 33, 128, 24]


def test_probe_image_auto_routing_all_21_pictures(tmp_path: Path):
    expected_semantic = {
        "fig_arch_01_tscb_macro_architecture.png",
        "fig_arch_02_tscb_component_pipeline.png",
        "Snipaste_2026-12-28_16-45-14.png",
        "Snipaste_2026-12-28_17-17-42.png",
        "Snipaste_2026-12-28_17-17-58.png",
    }
    expected_hybrid = {
        "fig_06_point_selection_mechanism.png",
        "Snipaste_2026-12-28_16-54-46.png",
    }
    for img_path in sorted(PICTURES_DIR.glob("*.png")):
        res = probe_image(img_path)
        assert "signals" in res
        assert res["route_confidence"] in ("high", "medium")
        assert isinstance(res["route_reason"], str) and res["route_reason"]
        assert isinstance(res["hybrid_rois"], list)
        # No diagram in Pictures/ should ever be downgraded to raw trace
        assert res["recommended_route"] != "trace", (img_path.name, res["signals"])
        if img_path.name in expected_semantic:
            assert res["recommended_route"] == "semantic", (img_path.name, res)
        if img_path.name in expected_hybrid:
            assert res["recommended_route"] == "hybrid", (img_path.name, res)
    assert probe_image(PICTURES_DIR / "Snipaste_2026-12-28_17-15-18.png")["recommended_route"] in ("semantic", "hybrid")

    # Synthetic continuous-tone shaded diagonal artwork MUST classify as trace
    yy, xx = np.mgrid[0:240, 0:320]
    r = np.clip(127 + 100 * np.sin((xx * 0.04) + (yy * 0.03)), 0, 255)
    g = np.clip(127 + 100 * np.cos((xx * 0.03) - (yy * 0.05)), 0, 255)
    b = np.clip(127 + 100 * np.sin((xx * 0.02) - (yy * 0.04)), 0, 255)
    art = np.stack([r, g, b], axis=-1).astype(np.uint8)
    art_path = tmp_path / "shaded_art.png"
    Image.fromarray(art).save(art_path)
    art_res = probe_image(art_path)
    assert art_res["recommended_route"] == "trace", art_res


def test_extract_anchors_interior_fg_bg_narrow_bordered_box(tmp_path: Path):
    img_path, bbox = _make_narrow_bordered_box_img(tmp_path)
    arr = np.asarray(Image.open(img_path).convert("RGB"), dtype=np.uint8)
    fg_hex, bg_hex = _sample_fg_bg(arr, *bbox)
    assert _lum(fg_hex) < 60.0, f"Expected dark fg ink, got fg={fg_hex} bg={bg_hex}"
    assert _lum(bg_hex) > 200.0, f"Expected light pastel bg, got fg={fg_hex} bg={bg_hex}"


def test_remove_text_local_preserves_narrow_box_border(tmp_path: Path):
    img_path, bbox = _make_narrow_bordered_box_img(tmp_path)
    out_path = tmp_path / "cleaned.png"
    meta = {"text_boxes": [{"bbox": bbox}]}
    res = remove_text_local(img_path, meta, out_path, dilate_px=1)
    assert res["ok"] is True and res["cleaned_boxes"] == 1

    cleaned = np.asarray(Image.open(out_path).convert("RGB"), dtype=np.uint8)
    # 4px black border on top/bottom must stay dark (lum < 40)
    top_border = cleaned[28:32, 44:176]
    bot_border = cleaned[59:63, 44:176]
    top_lum = float((0.299 * top_border[..., 0] + 0.587 * top_border[..., 1] + 0.114 * top_border[..., 2]).mean())
    bot_lum = float((0.299 * bot_border[..., 0] + 0.587 * bot_border[..., 1] + 0.114 * bot_border[..., 2]).mean())
    assert top_lum < 40.0 and bot_lum < 40.0, f"Border damaged: top={top_lum}, bot={bot_lum}"

    # Interior text area must be cleanly filled with pastel #F3F5C8
    interior = cleaned[35:55, 50:170]
    diff = float(np.abs(interior.astype(np.float32) - np.array([243.0, 245.0, 200.0])).mean())
    assert diff < 8.0, f"Interior not cleanly filled: mean_diff={diff}"


def test_vsdx_left_aligned_text_oob_zero_and_z_order_interleave(tmp_path: Path):
    ir = {
        "schema_version": "1.0",
        "mode": "semantic",
        "canvas": {"width_px": 600, "height_px": 300},
        "elements": [
            {
                "id": "back_conn",
                "kind": "connector",
                "qa_role": "connector",
                "origin": "semantic_native",
                "z_index": 50,
                "routing": "straight",
                "waypoints": [[80, 150], [320, 150]],
                "style": {"stroke": "#999999", "stroke_width": 2.0},
            },
            {
                "id": "fg_shape",
                "kind": "shape",
                "shape_type": "round_rect",
                "qa_role": "node",
                "origin": "semantic_native",
                "z_index": 120,
                "bbox": [160, 110, 120, 80],
                "style": {"fill": "#DCEAF7", "stroke": "#111111", "stroke_width": 2.0},
            },
            {
                "id": "other_shape",
                "kind": "shape",
                "shape_type": "rect",
                "qa_role": "node",
                "origin": "semantic_native",
                "z_index": 130,
                "bbox": [380, 110, 120, 80],
                "style": {"fill": "#FEF9C1", "stroke": "#111111", "stroke_width": 2.0},
            },
            {
                "id": "front_conn",
                "kind": "connector",
                "qa_role": "connector",
                "origin": "semantic_native",
                "z_index": 220,
                "routing": "straight",
                "source": {"shape_id": "fg_shape", "port": "right"},
                "target": {"shape_id": "other_shape", "port": "left"},
                "waypoints": [[280, 150], [380, 150]],
                "style": {"stroke": "#111111", "stroke_width": 2.0, "end_arrow": "filled_triangle"},
            },
        ],
    }
    tm = {
        "schema_version": "2.0",
        "source_canvas": {"width": 600, "height": 300},
        "text_elements": [
            {
                "id": "t_left_edge",
                "binding": {"mode": "standalone"},
                "source_bbox": [10, 16, 180, 32],
                "anchor": {"h_align": "left", "v_align": "middle"},
                "rotation_deg": 0.0,
                "z_index": 420,
                "runs": [{"text": "Scaled Dot-Product Attention Title", "font_family": "Times New Roman", "font_size_px": 28}],
            }
        ],
    }
    vsdx = tmp_path / "zorder_oob.vsdx"
    compile_ir_to_vsdx(ir, tm, vsdx, profile="fidelity_first")
    static = audit_vsdx_static(vsdx, text_manifest=tm)
    assert static["status"] == "PASS", static["errors"]
    assert static["oob_area_ratio"] == 0.0, static

    with zipfile.ZipFile(vsdx, "r") as zf:
        root = etree.fromstring(zf.read("visio/pages/page1.xml"))
    names = [el.get("NameU") for el in root.findall(f"{{{VISIO_NS}}}Shapes/{{{VISIO_NS}}}Shape")]
    assert names.index("back_conn") < names.index("fg_shape") < names.index("front_conn"), names
    connects = root.findall(f"{{{VISIO_NS}}}Connects/{{{VISIO_NS}}}Connect")
    assert len(connects) == 2, f"Expected 2 glue connects, got {len(connects)}"
