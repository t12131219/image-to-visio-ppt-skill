"""M4 tests: 5 fault injections (100% detection + auto-repair + <5s text-only rebuild) & dual-platform packaging."""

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
from ir_to_vsdx import compile_ir_to_vsdx
from normalize_ir import normalize_ir
from render_vsdx_preview import export_with_session
from verify_vsdx import VISIO_NS, audit_vsdx_static, compute_visual_metrics


def _load_smoke_01() -> dict:
    return json.loads((FIXTURES_DIR / "smoke_01_fig_arch_02.json").read_text(encoding="utf-8"))


def test_fault_01_whiteboard_occlusion_detect_and_auto_repair(visio_session, tmp_path: Path):
    app, _ = visio_session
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

    bad_vsdx = tmp_path / "fault_whiteboard.vsdx"
    compile_ir_to_vsdx(faulty_ir, data["text_manifest"], bad_vsdx, profile="fidelity_first")

    static_bad = audit_vsdx_static(bad_vsdx, text_manifest=data["text_manifest"])
    assert static_bad["status"] == "FAIL"
    assert any("STATIC_WHITEBOARD_RISK" in e for e in static_bad["errors"]), static_bad["errors"]

    bad_png = tmp_path / "fault_whiteboard.preview.png"
    diff_png = tmp_path / "qa_diff_panel.png"
    export_with_session(app, bad_vsdx, bad_png)
    m_bad = compute_visual_metrics(
        PICTURES_DIR / "fig_arch_02_tscb_component_pipeline.png",
        bad_png,
        diff_panel_path=diff_png,
    )
    assert m_bad["white_hole_cells"] != [], m_bad
    assert diff_png.is_file()
    with Image.open(diff_png) as dim:
        assert dim.size == (3 * 1344, 756)

    # Auto-repair via RFC 6902 JSON Patch removing the occluding element
    repaired_ir = apply_json_patch(faulty_ir, [{"op": "remove", "path": f"/elements/{bad_idx}"}])
    good_vsdx = tmp_path / "repaired_whiteboard.vsdx"
    compile_ir_to_vsdx(repaired_ir, data["text_manifest"], good_vsdx, profile="fidelity_first")

    static_good = audit_vsdx_static(good_vsdx, text_manifest=data["text_manifest"])
    assert static_good["status"] == "PASS", static_good["errors"]

    good_png = tmp_path / "repaired_whiteboard.preview.png"
    export_with_session(app, good_vsdx, good_png)
    m_good = compute_visual_metrics(PICTURES_DIR / "fig_arch_02_tscb_component_pipeline.png", good_png)
    assert m_good["white_hole_cells"] == [], m_good


def test_fault_02_missing_text_detect_and_fast_text_only_rebuild(tmp_path: Path):
    data = _load_smoke_01()
    full_tm = data["text_manifest"]
    assert len(full_tm["text_elements"]) >= 4

    dropped = full_tm["text_elements"][-2:]
    trunc_tm = copy.deepcopy(full_tm)
    trunc_tm["text_elements"] = trunc_tm["text_elements"][:-2]

    cache_path = tmp_path / "norm_ir_cache.json"
    bad_vsdx = tmp_path / "fault_missing_text.vsdx"
    compile_ir_to_vsdx(data["ir"], trunc_tm, bad_vsdx, profile="fidelity_first", ir_cache_out=cache_path)
    assert cache_path.is_file()

    static_bad = audit_vsdx_static(bad_vsdx, text_manifest=full_tm)
    assert static_bad["status"] == "FAIL"
    assert static_bad["text_recall"] < 0.98

    # Repair truncated text manifest using apply_ir_patch.py CLI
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

    # Fast < 5s --text-only-rebuild using normalized IR cache
    repaired_vsdx = tmp_path / "repaired_text.vsdx"
    t0 = time.perf_counter()
    p_reb = subprocess.run(
        [
            sys.executable,
            str(SCRIPTS_DIR / "ir_to_vsdx.py"),
            "--text-only-rebuild",
            "--ir-cache",
            str(cache_path),
            "--text-manifest",
            str(repaired_tm_path),
            "--output-vsdx",
            str(repaired_vsdx),
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    elapsed = time.perf_counter() - t0
    assert p_reb.returncode == 0, p_reb.stderr
    assert elapsed < 5.0, f"--text-only-rebuild took {elapsed:.2f}s >= 5.0s"

    static_good = audit_vsdx_static(repaired_vsdx, text_manifest=full_tm)
    assert static_good["status"] == "PASS", static_good["errors"]
    assert static_good["text_recall"] == 1.0


def test_fault_03_bitmap_smuggling_detection(tmp_path: Path):
    data = _load_smoke_01()
    clean_vsdx = tmp_path / "clean.vsdx"
    compile_ir_to_vsdx(data["ir"], data["text_manifest"], clean_vsdx, profile="fidelity_first")

    # (a) Forbidden PNG in visio/media/
    media_vsdx = tmp_path / "fault_media.vsdx"
    with zipfile.ZipFile(clean_vsdx, "r") as zin, zipfile.ZipFile(media_vsdx, "w") as zout:
        for name in zin.namelist():
            zout.writestr(name, zin.read(name))
        zout.writestr("visio/media/smuggled.png", b"\x89PNG\r\n\x1a\nfake")
    st_media = audit_vsdx_static(media_vsdx)
    assert st_media["status"] == "FAIL"
    assert any("RASTER_SMUGGLING" in e for e in st_media["errors"]), st_media["errors"]

    # (b) ForeignData Bitmap inside page1.xml
    fd_vsdx = tmp_path / "fault_foreign_bitmap.vsdx"
    with zipfile.ZipFile(clean_vsdx, "r") as zin, zipfile.ZipFile(fd_vsdx, "w") as zout:
        for name in zin.namelist():
            raw = zin.read(name)
            if name == "visio/pages/page1.xml":
                root = etree.fromstring(raw)
                sh = root.find(".//v:Shape", namespaces={"v": VISIO_NS})
                assert sh is not None
                etree.SubElement(sh, f"{{{VISIO_NS}}}ForeignData", {"ForeignType": "Bitmap"})
                raw = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(name, raw)
    st_fd = audit_vsdx_static(fd_vsdx)
    assert st_fd["status"] == "FAIL"
    assert any("RASTER_SMUGGLING" in e for e in st_fd["errors"]), st_fd["errors"]


def test_fault_04_out_of_bounds_coordinates_detection(tmp_path: Path):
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
            "bbox": [3000, 3000, 600, 400],
            "rotation_deg": 0.0,
            "style": {"fill": "#FF0000", "stroke": "#000000", "stroke_width": 1.0},
        }
    )
    oob_vsdx = tmp_path / "fault_oob.vsdx"
    compile_ir_to_vsdx(faulty_ir, data["text_manifest"], oob_vsdx, profile="fidelity_first")
    st = audit_vsdx_static(oob_vsdx)
    assert st["status"] == "FAIL"
    assert any("Out-of-bounds" in e for e in st["errors"]), st["errors"]


def test_fault_05_broken_connector_detection(tmp_path: Path):
    # (a) IR level: broken connector target rejected by normalize_ir
    c02 = json.loads((FIXTURES_DIR / "core_02_snipaste_16_45_14.json").read_text(encoding="utf-8"))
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

    # (b) VSDX XML level: tampered <Connect ToSheet="99999"/> caught by audit_vsdx_static
    clean_vsdx = tmp_path / "c02_clean.vsdx"
    compile_ir_to_vsdx(c02["ir"], c02["text_manifest"], clean_vsdx, profile="fidelity_first")
    tampered_vsdx = tmp_path / "c02_broken_connect.vsdx"
    with zipfile.ZipFile(clean_vsdx, "r") as zin, zipfile.ZipFile(tampered_vsdx, "w") as zout:
        for name in zin.namelist():
            raw = zin.read(name)
            if name == "visio/pages/page1.xml":
                root = etree.fromstring(raw)
                conn = root.find(".//v:Connects/v:Connect", namespaces={"v": VISIO_NS})
                assert conn is not None
                conn.set("ToSheet", "99999")
                raw = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(name, raw)
    st = audit_vsdx_static(tampered_vsdx)
    assert st["status"] == "FAIL"
    assert any("BROKEN_CONNECTOR" in e for e in st["errors"]), st["errors"]


def test_m4_dual_platform_packaging_and_install_cli(tmp_path: Path):
    plugin_json_path = REPO_ROOT / "plugins" / "visio-forge" / ".codex-plugin" / "plugin.json"
    openai_yaml_path = REPO_ROOT / "plugins" / "visio-forge" / "skills" / "visio-forge" / "agents" / "openai.yaml"

    plugin_meta = json.loads(plugin_json_path.read_text(encoding="utf-8"))
    for key in ("name", "skills", "interface"):
        assert key in plugin_meta and plugin_meta[key], f"Missing plugin.json key: {key}"
    assert plugin_meta["name"] == "visio-forge"

    yaml_text = openai_yaml_path.read_text(encoding="utf-8")
    for key in ("display_name:", "short_description:", "default_prompt:"):
        assert key in yaml_text, f"Missing openai.yaml key: {key}"

    dest_root = tmp_path / "custom_skills"
    proc = subprocess.run(
        [
            sys.executable,
            str(REPO_ROOT / "install.py"),
            "--target",
            "custom",
            "--destination",
            str(dest_root),
            "--force",
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, proc.stderr
    assert "INSTALLED|skill=visio-forge" in proc.stdout

    installed = dest_root / "visio-forge"
    for rel in (
        "SKILL.md",
        "agents/openai.yaml",
        "resources/base_template.vsdx",
        "resources/base_template.pptx",
        "references/diagram-ir-schema.md",
        "references/text-manifest-v2.md",
        "references/pptx-mapping-rules.md",
        "scripts/ir_to_vsdx.py",
        "scripts/ir_to_pptx.py",
        "scripts/render_pptx_preview.py",
        "scripts/verify_pptx.py",
    ):
        assert (installed / rel).is_file(), f"Missing installed file: {rel}"
    assert list(installed.rglob("__pycache__")) == []
