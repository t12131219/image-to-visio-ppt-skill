"""Unit tests for two-stage per-element text-scale calibration (calibrate_text_scale.py)."""

from __future__ import annotations

from pathlib import Path
import sys
from PIL import Image, ImageDraw

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from calibrate_text_scale import (
    _resolve_pil_font,
    audit_and_refine_rendered_text,
    calibrate_text_manifest,
    measure_runs_ink_size,
)


def _render_synthetic_canvas(path: Path, scale: float = 1.0) -> None:
    im = Image.new("RGB", (600, 260), (255, 255, 255))
    draw = ImageDraw.Draw(im)

    # 1) Arial box label (28px ground truth inside wide pastel box)
    draw.rectangle([30, 30, 290, 96], fill=(230, 244, 234), outline=(20, 20, 20), width=2)
    f_arial = _resolve_pil_font("Arial", 28.0 * scale)
    draw.text((160, 63), "SoftMax", fill=(17, 17, 17), font=f_arial, anchor="mm")

    # 2) Times New Roman standalone title (34px ground truth)
    f_tnr = _resolve_pil_font("Times New Roman", 34.0 * scale)
    draw.text((310, 155), "Attention", fill=(17, 17, 17), font=f_tnr, anchor="mm")

    # 3) Multi-run label: main 26px + sub 16px + sup 15px
    fs_main = 26.0 * scale
    fs_sub = 16.0 * scale
    fs_sup = 15.0 * scale
    f_main = _resolve_pil_font("Times New Roman", fs_main, bold=True)
    f_sub = _resolve_pil_font("Times New Roman", fs_sub, italic=True)
    f_sup = _resolve_pil_font("Times New Roman", fs_sup, italic=True)
    x0, base_y = 60.0, 218.0
    draw.text((x0, base_y), "Encoder", fill=(17, 17, 17), font=f_main, anchor="ls")
    cx = x0 + float(draw.textlength("Encoder", font=f_main))
    draw.text((cx, base_y + fs_main * 0.22), "i", fill=(17, 17, 17), font=f_sub, anchor="ls")
    cx += float(draw.textlength("i", font=f_sub))
    draw.text((cx, base_y - fs_main * 0.24), "T", fill=(17, 17, 17), font=f_sup, anchor="ls")

    im.save(path)


def test_stage1_recovers_exact_em_and_preserves_multirun_ratios(tmp_path: Path):
    src = tmp_path / "src.png"
    _render_synthetic_canvas(src, scale=1.0)

    # Intentionally undersized (0.72x) text manifest
    tm = {
        "schema_version": "2.0",
        "source_canvas": {"width": 600, "height": 260},
        "text_elements": [
            {
                "id": "t_box",
                "binding": {"mode": "shape_interior", "shape_id": "b1"},
                "source_bbox": [30, 30, 260, 66],
                "runs": [{"text": "SoftMax", "font_family": "Arial", "font_size_px": round(28 * 0.72, 2)}],
            },
            {
                "id": "t_title",
                "binding": {"mode": "standalone"},
                "source_bbox": [210, 128, 200, 54],
                "runs": [{"text": "Attention", "font_family": "Times New Roman", "font_size_px": round(34 * 0.72, 2)}],
            },
            {
                "id": "t_multi",
                "binding": {"mode": "standalone"},
                "source_bbox": [52, 184, 150, 48],
                "runs": [
                    {"text": "Encoder", "font_family": "Times New Roman", "font_size_px": round(26 * 0.72, 2), "bold": True},
                    {"text": "i", "font_family": "Times New Roman", "font_size_px": round(16 * 0.72, 2), "italic": True, "script": "sub"},
                    {"text": "T", "font_family": "Times New Roman", "font_size_px": round(15 * 0.72, 2), "italic": True, "script": "sup"},
                ],
            },
        ],
    }

    cal_tm, rep = calibrate_text_manifest(src, tm)
    assert rep["calibrated_count"] == 3
    assert rep["adjusted_count"] == 3

    # Verify recovered sizes within ±10% of ground truth
    fs_box = cal_tm["text_elements"][0]["runs"][0]["font_size_px"]
    fs_title = cal_tm["text_elements"][1]["runs"][0]["font_size_px"]
    mr = cal_tm["text_elements"][2]["runs"]
    assert abs(fs_box - 28.0) / 28.0 <= 0.12, fs_box
    assert abs(fs_title - 34.0) / 34.0 <= 0.12, fs_title
    assert abs(mr[0]["font_size_px"] - 26.0) / 26.0 <= 0.12, mr

    # Verify exact multi-run relative ratios preserved (sub/main & sup/main)
    orig_sub_r = 16.0 / 26.0
    orig_sup_r = 15.0 / 26.0
    assert abs((mr[1]["font_size_px"] / mr[0]["font_size_px"]) - orig_sub_r) < 0.02, mr
    assert abs((mr[2]["font_size_px"] / mr[0]["font_size_px"]) - orig_sup_r) < 0.02, mr


def test_stage1_narrow_box_overflow_cap(tmp_path: Path):
    im = Image.new("RGB", (260, 140), (255, 255, 255))
    draw = ImageDraw.Draw(im)
    # Narrow but tall box containing wide label
    draw.rectangle([40, 20, 170, 110], fill=(240, 240, 240), outline=(0, 0, 0), width=2)
    f_big = _resolve_pil_font("Arial", 42.0)
    draw.text((105, 65), "LinearModel", fill=(0, 0, 0), font=f_big, anchor="mm")
    src = tmp_path / "narrow.png"
    im.save(src)

    tm = {
        "schema_version": "2.0",
        "source_canvas": {"width": 260, "height": 140},
        "text_elements": [
            {
                "id": "t_narrow",
                "binding": {"mode": "shape_interior", "shape_id": "nb"},
                "source_bbox": [40, 20, 130, 90],
                "runs": [{"text": "LinearModel", "font_family": "Arial", "font_size_px": 18.0}],
            }
        ],
    }
    cal_tm, rep = calibrate_text_manifest(src, tm)
    bw, bh = 130.0, 90.0
    pad = max(3.0, min(6.0, min(bw, bh) * 0.12))
    avail_w = bw - 2.0 * pad
    iw, _ih = measure_runs_ink_size(cal_tm["text_elements"][0]["runs"])
    assert iw <= avail_w * 0.92, f"Overflowed narrow box: ink_w={iw} > avail_w*0.92={avail_w*0.92}"
    assert rep["elements"][0]["overflow_capped"] is True


def test_stage2_audit_and_refine_rendered_text(tmp_path: Path):
    src = tmp_path / "src.png"
    ren = tmp_path / "ren_small.png"
    _render_synthetic_canvas(src, scale=1.0)
    _render_synthetic_canvas(ren, scale=0.76)

    tm = {
        "schema_version": "2.0",
        "source_canvas": {"width": 600, "height": 260},
        "text_elements": [
            {
                "id": "t_box",
                "binding": {"mode": "shape_interior", "shape_id": "b1"},
                "source_bbox": [30, 30, 260, 66],
                "runs": [{"text": "SoftMax", "font_family": "Arial", "font_size_px": 21.0}],
            },
            {
                "id": "t_title",
                "binding": {"mode": "standalone"},
                "source_bbox": [210, 128, 200, 54],
                "runs": [{"text": "Attention", "font_family": "Times New Roman", "font_size_px": 26.0}],
            },
        ],
    }
    ref_tm, rep = audit_and_refine_rendered_text(src, ren, None, None, tm, tol=0.08)
    assert rep["median_h_ratio_vsdx"] is not None and rep["median_h_ratio_vsdx"] < 0.90, rep
    assert rep["adjusted_count"] >= 2, rep
    assert ref_tm["text_elements"][0]["runs"][0]["font_size_px"] > 21.0
    assert ref_tm["text_elements"][1]["runs"][0]["font_size_px"] > 26.0
