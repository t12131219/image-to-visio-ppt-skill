"""L1 offline unit tests: coordinate math, precision, winding, gradients, text, dedup."""

from __future__ import annotations

import math
from pathlib import Path
import sys
import pytest

SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from normalize_ir import (
    cull_adjacent_opaque_duplicates,
    estimate_text_width_px,
    fmt_num,
    normalize_gradient,
    normalize_ir,
    normalize_page_dimensions,
    normalize_subpaths_winding,
    signed_area,
    subpath_to_polygon,
)


def test_fmt_num_no_scientific_notation_and_finite():
    assert fmt_num(0.0) == "0"
    assert fmt_num(-0.0) == "0"
    assert fmt_num(1e-7) == "0"
    assert fmt_num(-5e-8) == "0"
    assert fmt_num(1.23456789) == "1.234568"
    assert "e" not in fmt_num(0.000012).lower()
    with pytest.raises(ValueError):
        fmt_num(float("nan"))
    with pytest.raises(ValueError):
        fmt_num(float("inf"))


def test_coordinate_roundtrip_accuracy():
    pw, ph, scale = normalize_page_dimensions(1600, 900)
    assert math.isclose(pw, 10.0, abs_tol=1e-6)
    assert math.isclose(ph, 5.625, abs_tol=1e-6)
    for px_x, px_y in [(0, 0), (800, 450), (1599.5, 899.25)]:
        vx = px_x * scale
        vy = ph - px_y * scale
        rx = vx / scale
        ry = (ph - vy) / scale
        assert abs(rx - px_x) * scale < 1e-4
        assert abs(ry - px_y) * scale < 1e-4


def test_portrait_long_edge_10in():
    pw, ph, _ = normalize_page_dimensions(600, 1200)
    assert math.isclose(ph, 10.0, abs_tol=1e-6)
    assert math.isclose(pw, 5.0, abs_tol=1e-6)


def test_compound_winding_normalization_outer_hole_island():
    def rect_sp(x1, y1, x2, y2):
        return {
            "closed": True,
            "points": [
                {"a": [x1, y1], "l": [x1, y1], "r": [x1, y1]},
                {"a": [x2, y1], "l": [x2, y1], "r": [x2, y1]},
                {"a": [x2, y2], "l": [x2, y2], "r": [x2, y2]},
                {"a": [x1, y2], "l": [x1, y2], "r": [x1, y2]},
            ],
        }

    # All provided in same winding originally
    subpaths = [rect_sp(0, 0, 100, 100), rect_sp(20, 20, 80, 80), rect_sp(40, 40, 60, 60)]
    norm = normalize_subpaths_winding(subpaths, y_down_input=True)
    areas = [signed_area([(x, -y) for x, y in subpath_to_polygon(sp)]) for sp in norm]
    assert areas[0] > 0, "Outer contour must be CCW (>0 in Visio Y-up)"
    assert areas[1] < 0, "First hole must be CW (<0 in Visio Y-up)"
    assert areas[2] > 0, "Island inside hole must be CCW (>0 in Visio Y-up)"


def test_gradient_clamping_resampling_and_broken_ref_rejection():
    warnings = []
    # Broken ref must raise explicitly (no silent solid fallback)
    with pytest.raises(ValueError):
        normalize_gradient({"ref": "http://evil.example/g.svg"}, warnings, "g1")
    with pytest.raises(ValueError):
        normalize_gradient({"ref": "#missing"}, warnings, "g2")

    # 14 stops -> resampled to <= 10 preserving endpoints
    stops = [{"offset": i / 13.0, "color": "#FF0000" if i % 2 == 0 else "#0000FF"} for i in range(14)]
    g = normalize_gradient({"kind": "linear", "angle_deg": 45, "stops": stops}, warnings, "g3")
    assert len(g["stops"]) <= 10
    assert g["stops"][0]["offset"] == 0.0
    assert g["stops"][-1]["offset"] == 1.0
    assert any("resampled" in w for w in warnings)

    # Off-center radial snaps to preset and warns
    w2 = []
    rg = normalize_gradient(
        {
            "kind": "radial",
            "cx": 0.2,
            "cy": 0.15,
            "stops": [{"offset": 0, "color": "#FFFFFF"}, {"offset": 1, "color": "#000000"}],
        },
        w2,
        "g4",
    )
    assert rg["visio_dir"] in (1, 2, 3, 4, 5)
    assert len(w2) >= 1


def test_cull_adjacent_opaque_duplicates_preserves_alpha_and_cross_layer():
    def box(eid, layer, opacity=1.0, z=1):
        return {
            "id": eid,
            "kind": "shape",
            "shape_type": "rect",
            "layer": layer,
            "z_index": z,
            "bbox": [10, 10, 50, 50],
            "style": {"fill": "#FF0000", "opacity": opacity},
        }

    # Adjacent opaque duplicate -> culled
    res, n = cull_adjacent_opaque_duplicates([box("a", "L1"), box("b", "L1")])
    assert n == 1 and len(res) == 1

    # Cross-layer duplicate -> preserved
    res2, n2 = cull_adjacent_opaque_duplicates([box("a", "L1"), box("b", "L2")])
    assert n2 == 0 and len(res2) == 2

    # Translucent duplicate -> preserved
    res3, n3 = cull_adjacent_opaque_duplicates([box("a", "L1", 0.5), box("b", "L1", 0.5)])
    assert n3 == 0 and len(res3) == 2


def test_normalize_ir_rejects_broken_connector_and_clamps_open_fill():
    bad_ir = {
        "schema_version": "1.0",
        "canvas": {"width_px": 800, "height_px": 600},
        "elements": [
            {
                "id": "c1",
                "kind": "connector",
                "source": {"shape_id": "missing_node", "port": "right"},
                "waypoints": [[0, 0], [100, 100]],
            }
        ],
    }
    with pytest.raises(ValueError, match="missing_node"):
        normalize_ir(bad_ir)

    open_ir = {
        "schema_version": "1.0",
        "canvas": {"width_px": 800, "height_px": 600},
        "elements": [
            {
                "id": "open1",
                "kind": "freeform_path",
                "style": {"fill": "#000000", "stroke": "#FF0000", "stroke_width": 2},
                "subpaths": [
                    {
                        "closed": False,
                        "points": [
                            {"a": [10, 10], "l": [10, 10], "r": [50, 100]},
                            {"a": [100, 10], "l": [60, 100], "r": [100, 10]},
                        ],
                    }
                ],
            }
        ],
    }
    norm = normalize_ir(open_ir)
    assert norm["elements"][0]["no_fill"] is True
    assert norm["elements"][0]["style"]["fill"] is None


def test_estimate_text_width_positive():
    w_en = estimate_text_width_px("Sample Title", "Arial", 20)
    w_zh = estimate_text_width_px("科研图表标题", "Microsoft YaHei", 20)
    assert w_en > 40
    assert w_zh > 80
