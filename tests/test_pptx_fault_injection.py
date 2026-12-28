"""M6 tests: 5 PPTX fault injections (100% detection + auto-repair + <5s text-only rebuild)."""

from __future__ import annotations

import copy
import json
from pathlib import Path
import subprocess
import sys
import time
import zipfile
from lxml import etree
from PIL import Image
import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"
PICTURES_DIR = REPO_ROOT / "Pictures"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from apply_ir_patch import apply_json_patch
from ir_to_pptx import A_NS, P_NS, R_NS, compile_ir_to_pptx
from normalize_ir import normalize_ir
from render_pptx_preview import export_pptx_with_session
from verify_pptx import audit_pptx_static, compute_pptx_visual_metrics


def _load_smoke_01() -> dict:
    return json.loads((FIXTURES_DIR / "smoke_01_fig_arch_02.json").read_text(encoding="utf-8"))


def test_pptx_fault_01_whiteboard_occlusion_detect_and_auto_repair(ppt_session, tmp_path: Path):
    app, _ = ppt_session
    data = _load_smoke_01()
    faulty_ir = copy.deepcopy(data["ir"])
    bad_idx = len(faulty_ir["elements"])
    faulty_ir["elements"].append(
        {
            "id": "fault_whiteboard",
            "kind": "shape",
            "shape_type": "rect",
            "qa_role": "node",
            "origin": "semantic_native",
            "layer": "layer-annotations",
            "z_index": 900,
            "bbox": [10, 10, 1320, 736],
            "rotation_deg": 0.0,
            "style": {"fill": "#FFFFFF", "fill_opacity": 1.0, "stroke": None, "stroke_width": 0.0},
        }
    )

    bad_pptx = tmp_path / "fault_wb.pptx"
    compile_ir_to_pptx(faulty_ir, data["text_manifest"], bad_pptx, profile="fidelity_first", slide_preset="auto_standard")
    st_bad = audit_pptx_static(bad_pptx, text_manifest=data["text_manifest"])
    assert st_bad["status"] == "FAIL"
    assert any("STATIC_WHITEBOARD_RISK" in e for e in st_bad["errors"]), st_bad["errors"]

    bad_png = tmp_path / "fault_wb.png"
    diff_png = tmp_path / "qa_diff_pptx.png"
    export_pptx_with_session(app, bad_pptx, bad_png)
    m_bad = compute_pptx_visual_metrics(
        PICTURES_DIR / "fig_arch_02_tscb_component_pipeline.png",
        bad_pptx,
        bad_png,
        diff_panel_path=diff_png,
    )
    assert m_bad["white_hole_cells"] != [], m_bad
    assert diff_png.is_file()
    with Image.open(diff_png) as dim:
        assert dim.size == (3 * 1344, 756)

    # Auto-repair via RFC 6902 JSON Patch
    repaired_ir = apply_json_patch(faulty_ir, [{"op": "remove", "path": f"/elements/{bad_idx}"}])
    good_pptx = tmp_path / "repaired_wb.pptx"
    compile_ir_to_pptx(repaired_ir, data["text_manifest"], good_pptx, profile="fidelity_first", slide_preset="auto_standard")
    st_good = audit_pptx_static(good_pptx, text_manifest=data["text_manifest"])
    assert st_good["status"] == "PASS", st_good["errors"]

    good_png = tmp_path / "repaired_wb.png"
    export_pptx_with_session(app, good_pptx, good_png)
    m_good = compute_pptx_visual_metrics(PICTURES_DIR / "fig_arch_02_tscb_component_pipeline.png", good_pptx, good_png)
    assert m_good["white_hole_cells"] == [], m_good


def test_pptx_fault_02_missing_text_detect_and_fast_text_only_rebuild(tmp_path: Path):
    data = _load_smoke_01()
    full_tm = data["text_manifest"]
    dropped = full_tm["text_elements"][-2:]
    trunc_tm = copy.deepcopy(full_tm)
    trunc_tm["text_elements"] = trunc_tm["text_elements"][:-2]

    cache_path = tmp_path / "norm_ir_cache.json"
    bad_pptx = tmp_path / "fault_text.pptx"
    compile_ir_to_pptx(data["ir"], trunc_tm, bad_pptx, profile="fidelity_first", ir_cache_out=cache_path)
    st_bad = audit_pptx_static(bad_pptx, text_manifest=full_tm)
    assert st_bad["status"] == "FAIL"
    assert st_bad["text_recall"] < 0.98

    trunc_path = tmp_path / "trunc_tm.json"
    patch_path = tmp_path / "patch_tm.json"
    repaired_tm_path = tmp_path / "repaired_tm.json"
    trunc_path.write_text(json.dumps(trunc_tm, ensure_ascii=False, indent=2), encoding="utf-8")
    patch_ops = [{"op": "add", "path": "/text_elements/-", "value": item} for item in dropped]
    patch_path.write_text(json.dumps(patch_ops, ensure_ascii=False, indent=2), encoding="utf-8")

    p_patch = subprocess.run(
        [
            sys.executable,
            str(SCRIPTS_DIR / "apply_ir_patch.py"),
            "--target",
            str(trunc_path),
            "--patch",
            str(patch_path),
            "--output",
            str(repaired_tm_path),
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    assert p_patch.returncode == 0, p_patch.stderr

    repaired_pptx = tmp_path / "repaired_text.pptx"
    t0 = time.perf_counter()
    p_reb = subprocess.run(
        [
            sys.executable,
            str(SCRIPTS_DIR / "ir_to_pptx.py"),
            "--text-only-rebuild",
            "--ir-cache",
            str(cache_path),
            "--text-manifest",
            str(repaired_tm_path),
            "--output-pptx",
            str(repaired_pptx),
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    elapsed = time.perf_counter() - t0
    assert p_reb.returncode == 0, p_reb.stderr
    assert elapsed < 5.0, f"PPTX --text-only-rebuild took {elapsed:.2f}s >= 5.0s"

    st_good = audit_pptx_static(repaired_pptx, text_manifest=full_tm)
    assert st_good["status"] == "PASS", st_good["errors"]
    assert st_good["text_recall"] == 1.0


def test_pptx_fault_03_bitmap_smuggling_detection(tmp_path: Path):
    data = _load_smoke_01()
    clean_pptx = tmp_path / "clean.pptx"
    compile_ir_to_pptx(data["ir"], data["text_manifest"], clean_pptx, profile="fidelity_first")

    # (a) Forbidden PNG in ppt/media/
    media_pptx = tmp_path / "fault_media.pptx"
    with zipfile.ZipFile(clean_pptx, "r") as zin, zipfile.ZipFile(media_pptx, "w") as zout:
        for name in zin.namelist():
            zout.writestr(name, zin.read(name))
        zout.writestr("ppt/media/smuggled.png", b"\x89PNG\r\n\x1a\nfake")
    st_media = audit_pptx_static(media_pptx)
    assert st_media["status"] == "FAIL"
    assert any("RASTER_SMUGGLING" in e for e in st_media["errors"]), st_media["errors"]

    # (b) Unwhitelisted <p:pic> injected in slide1.xml
    pic_pptx = tmp_path / "fault_pic.pptx"
    with zipfile.ZipFile(clean_pptx, "r") as zin, zipfile.ZipFile(pic_pptx, "w") as zout:
        for name in zin.namelist():
            raw = zin.read(name)
            if name == "ppt/slides/slide1.xml":
                root = etree.fromstring(raw)
                sp_tree = root.find(f".//{{{P_NS}}}spTree")
                pic = etree.SubElement(sp_tree, f"{{{P_NS}}}pic")
                nvp = etree.SubElement(pic, f"{{{P_NS}}}nvPicPr")
                etree.SubElement(nvp, f"{{{P_NS}}}cNvPr", {"id": "9999", "name": "evil_pic"})
                etree.SubElement(nvp, f"{{{P_NS}}}cNvPicPr")
                etree.SubElement(nvp, f"{{{P_NS}}}nvPr")
                bf = etree.SubElement(pic, f"{{{P_NS}}}blipFill")
                etree.SubElement(bf, f"{{{A_NS}}}blip", {f"{{{R_NS}}}embed": "rId1"})
                sp_pr = etree.SubElement(pic, f"{{{P_NS}}}spPr")
                xf = etree.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
                etree.SubElement(xf, f"{{{A_NS}}}off", {"x": "0", "y": "0"})
                etree.SubElement(xf, f"{{{A_NS}}}ext", {"cx": "1000000", "cy": "1000000"})
                raw = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(name, raw)
    st_pic = audit_pptx_static(pic_pptx)
    assert st_pic["status"] == "FAIL"
    assert any("RASTER_SMUGGLING" in e for e in st_pic["errors"]), st_pic["errors"]


def test_pptx_fault_04_out_of_bounds_coordinates_detection(tmp_path: Path):
    data = _load_smoke_01()
    faulty_ir = copy.deepcopy(data["ir"])
    faulty_ir["elements"].append(
        {
            "id": "fault_oob_box",
            "kind": "shape",
            "shape_type": "rect",
            "qa_role": "node",
            "origin": "semantic_native",
            "layer": "layer-shapes",
            "z_index": 200,
            "bbox": [4000, 4000, 600, 400],
            "rotation_deg": 0.0,
            "style": {"fill": "#FF0000", "stroke": "#000000", "stroke_width": 1.0},
        }
    )
    oob_pptx = tmp_path / "fault_oob.pptx"
    compile_ir_to_pptx(faulty_ir, data["text_manifest"], oob_pptx, profile="fidelity_first")
    st = audit_pptx_static(oob_pptx)
    assert st["status"] == "FAIL"
    assert any("Out-of-bounds" in e for e in st["errors"]), st["errors"]


def test_pptx_fault_05_broken_connector_detection(tmp_path: Path):
    c02 = json.loads((FIXTURES_DIR / "core_02_snipaste_16_45_14.json").read_text(encoding="utf-8"))
    # (a) IR level
    bad_ir = copy.deepcopy(c02["ir"])
    bad_ir["elements"].append(
        {
            "id": "fault_dangling_conn",
            "kind": "connector",
            "qa_role": "connector",
            "origin": "semantic_native",
            "layer": "layer-connectors",
            "z_index": 260,
            "routing": "orthogonal",
            "source": {"shape_id": "c_final", "port": "left"},
            "target": {"shape_id": "nonexistent_node_id", "port": "right"},
            "waypoints": [[693, 97], [500, 97]],
            "style": {"stroke": "#000000", "stroke_width": 2.0},
        }
    )
    with pytest.raises(ValueError, match="nonexistent_node_id|target|broken|missing"):
        normalize_ir(bad_ir, c02["text_manifest"])

    # (b) PPTX XML level: tamper <a:endCxn id="99999"/>
    clean_pptx = tmp_path / "c02_clean.pptx"
    compile_ir_to_pptx(c02["ir"], c02["text_manifest"], clean_pptx, profile="editability_first")
    tampered_pptx = tmp_path / "c02_broken_cxn.pptx"
    with zipfile.ZipFile(clean_pptx, "r") as zin, zipfile.ZipFile(tampered_pptx, "w") as zout:
        for name in zin.namelist():
            raw = zin.read(name)
            if name == "ppt/slides/slide1.xml":
                root = etree.fromstring(raw)
                end_cxn = root.find(f".//{{{A_NS}}}endCxn")
                assert end_cxn is not None
                end_cxn.set("id", "99999")
                raw = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(name, raw)
    st = audit_pptx_static(tampered_pptx)
    assert st["status"] == "FAIL"
    assert any("BROKEN_CONNECTOR" in e for e in st["errors"]), st["errors"]
