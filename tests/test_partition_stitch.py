"""Unit & integration tests for partition_diagram.py and stitch_tiles_ir.py."""

from __future__ import annotations

import json
from pathlib import Path
import sys
import numpy as np
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
PICTURES_DIR = REPO_ROOT / "Pictures"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from partition_diagram import partition_diagram, render_zoomed_qa_tiles
from stitch_tiles_ir import stitch_tiles_ir


def test_partition_diagram_structural_grid_and_single_view(tmp_path: Path):
    # 17-15-18: 4 panels separated by 3 clear vertical gutters -> structural_gutters (4 tiles)
    m_1518 = partition_diagram(PICTURES_DIR / "Snipaste_2026-12-28_17-15-18.png", tmp_path / "p_1518")
    assert m_1518["strategy"] == "structural_gutters", m_1518
    assert m_1518["tile_count"] == 4, m_1518
    for t in m_1518["tiles"]:
        assert Path(t["image_path"]).exists()
        # Overlapping tiles must neighbor at least 1 other tile
        assert len(t["overlaps_with"]) >= 1

    # 17-17-58: tall portrait without wide internal gutters -> overlapping_grid (1x2 = 2 tiles)
    m_1758 = partition_diagram(PICTURES_DIR / "Snipaste_2026-12-28_17-17-58.png", tmp_path / "p_1758")
    assert m_1758["strategy"] == "overlapping_grid", m_1758
    assert m_1758["tile_count"] == 2, m_1758
    assert m_1758["tiles"][0]["overlaps_with"] == ["tile_02"]

    # 16-54-46: dense timeline with no whitespace gutters -> overlapping_grid (2x2 = 4 tiles)
    m_5446 = partition_diagram(PICTURES_DIR / "Snipaste_2026-12-28_16-54-46.png", tmp_path / "p_5446")
    assert m_5446["strategy"] == "overlapping_grid", m_5446
    assert m_5446["tile_count"] == 4, m_5446

    # 17-17-42: sparse simple diagram -> needs_partition=False, single_view
    m_1742 = partition_diagram(PICTURES_DIR / "Snipaste_2026-12-28_17-17-42.png", tmp_path / "p_1742")
    assert m_1742["complexity"]["needs_partition"] is False, m_1742["complexity"]
    assert m_1742["strategy"] == "single_view"
    assert m_1742["tile_count"] == 1


def test_stitch_tiles_ir_dedup_and_connector_fusion():
    t1 = {
        "id": "tile_01",
        "bbox": [0, 0, 600, 400],
        "clipped_edges": {"left": False, "top": False, "right": True, "bottom": False},
    }
    t2 = {
        "id": "tile_02",
        "bbox": [400, 0, 600, 400],
        "clipped_edges": {"left": True, "top": False, "right": False, "bottom": False},
    }

    ir1 = {
        "schema_version": "1.0",
        "mode": "semantic",
        "canvas": {"width_px": 1000, "height_px": 400},
        "elements": [
            {"id": "left_box", "kind": "shape", "shape_type": "round_rect", "qa_role": "node", "bbox": [60, 140, 120, 60], "style": {"fill": "#DDEEFF", "stroke": "#111111"}},
            # Near tile_01 right edge -> smaller interior margin (should lose to tile_02 copy)
            {"id": "mid_box_t1", "kind": "shape", "shape_type": "round_rect", "qa_role": "node", "bbox": [460, 140, 120, 60], "style": {"fill": "#FFEECC", "stroke": "#111111"}},
            # Half connector ending inside overlap zone [400..600]
            {
                "id": "conn_left",
                "kind": "connector",
                "qa_role": "connector",
                "routing": "orthogonal",
                "source": {"shape_id": "left_box", "port": "right"},
                "waypoints": [[180, 170], [430, 170], [510, 170]],
                "style": {"stroke": "#111111", "stroke_width": 2.0, "dash": "solid"},
            },
        ],
    }
    tm1 = {
        "schema_version": "2.0",
        "source_canvas": {"width": 1000, "height": 400},
        "text_elements": [
            {"id": "t_mid_1", "binding": {"mode": "shape_interior", "shape_id": "mid_box_t1"}, "source_bbox": [460, 140, 120, 60], "runs": [{"text": "Middle"}]},
            {"id": "t_ov_1", "binding": {"mode": "standalone"}, "source_bbox": [490, 60, 100, 24], "runs": [{"text": "Shared Label"}]},
        ],
    }

    ir2 = {
        "schema_version": "1.0",
        "mode": "semantic",
        "canvas": {"width_px": 1000, "height_px": 400},
        "elements": [
            # Same middle box slightly further from tile_02 left edge (margin 60 vs 20)
            {"id": "mid_box_t2", "kind": "shape", "shape_type": "round_rect", "qa_role": "node", "bbox": [460, 140, 120, 60], "style": {"fill": "#FFEECC", "stroke": "#111111"}},
            {"id": "right_box", "kind": "shape", "shape_type": "round_rect", "qa_role": "node", "bbox": [780, 140, 120, 60], "style": {"fill": "#EEFFEE", "stroke": "#111111"}},
            # Second half of cross-partition connector
            {
                "id": "conn_right",
                "kind": "connector",
                "qa_role": "connector",
                "routing": "orthogonal",
                "target": {"shape_id": "right_box", "port": "left"},
                "waypoints": [[505, 170], [650, 170], [780, 170]],
                "style": {"stroke": "#111111", "stroke_width": 2.0, "dash": "solid", "end_arrow": "filled_triangle"},
            },
        ],
    }
    tm2 = {
        "schema_version": "2.0",
        "source_canvas": {"width": 1000, "height": 400},
        "text_elements": [
            {"id": "t_mid_2", "binding": {"mode": "shape_interior", "shape_id": "mid_box_t2"}, "source_bbox": [460, 140, 120, 60], "runs": [{"text": "Middle"}]},
            {"id": "t_ov_2", "binding": {"mode": "standalone"}, "source_bbox": [492, 60, 98, 24], "runs": [{"text": "Shared Label"}]},
        ],
    }

    m_ir, m_tm, rep = stitch_tiles_ir([(t1, ir1, tm1), (t2, ir2, tm2)], 1000, 400)
    assert rep["shapes_deduped"] == 1 and rep["shapes_out"] == 3, rep
    assert rep["id_remap"].get("mid_box_t1") == "mid_box_t2", rep
    assert rep["texts_deduped"] == 2 and rep["texts_out"] == 2, rep
    assert rep["connectors_fused"] == 1 and rep["connectors_out"] == 1, rep
    conn = [e for e in m_ir["elements"] if e["kind"] == "connector"][0]
    assert conn["source"]["shape_id"] == "left_box"
    assert conn["target"]["shape_id"] == "right_box"
    assert conn["style"]["end_arrow"] == "filled_triangle"
    assert conn["waypoints"][0] == [180.0, 170.0] and conn["waypoints"][-1] == [780.0, 170.0]


def test_render_zoomed_qa_tiles(tmp_path: Path):
    src = np.full((300, 400, 3), 255, dtype=np.uint8)
    src[40:100, 40:160] = [180, 210, 240]
    ren = src.copy()
    # Introduce a defect only in the right half
    ren[180:260, 240:360] = [240, 120, 120]

    src_p = tmp_path / "src.png"
    ren_p = tmp_path / "ren.png"
    Image.fromarray(src).save(src_p)
    Image.fromarray(ren).save(ren_p)
    manifest = {
        "tiles": [
            {"id": "tile_01", "bbox": [0, 0, 200, 300]},
            {"id": "tile_02", "bbox": [200, 0, 200, 300]},
        ]
    }
    summary = render_zoomed_qa_tiles(src_p, ren_p, manifest, tmp_path / "qa_tiles")
    assert summary["tile_count"] == 2
    # Worst SSIM tile must be sorted first (tile_02)
    assert summary["tiles"][0]["tile_id"] == "tile_02"
    assert summary["tiles"][0]["ssim"] < summary["tiles"][1]["ssim"]
    for t in summary["tiles"]:
        assert Path(t["qa_tile_png"]).exists()
    assert (tmp_path / "qa_tiles" / "zoomed_qa_summary.json").exists()
