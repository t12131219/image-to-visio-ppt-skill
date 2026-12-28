"""L2 static OPC/VSDX gate tests (positive + negative smuggling/whiteboard cases)."""

from __future__ import annotations

import json
from pathlib import Path
import sys
import zipfile
from lxml import etree

SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from ir_to_vsdx import compile_ir_to_vsdx
from verify_vsdx import VISIO_NS, audit_vsdx_static


def _load_json(name: str):
    return json.loads((FIXTURES_DIR / name).read_text(encoding="utf-8"))


def test_static_gate_passes_compound_and_richtext(tmp_path: Path):
    ir1 = _load_json("golden_01_compound_holes.json")
    out1 = tmp_path / "g01.vsdx"
    compile_ir_to_vsdx(ir1, None, out1)
    r1 = audit_vsdx_static(out1)
    assert r1["status"] == "PASS", r1["errors"]

    data4 = _load_json("golden_04_rich_text.json")
    out4 = tmp_path / "g04.vsdx"
    compile_ir_to_vsdx(data4["ir"], data4["text_manifest"], out4)
    r4 = audit_vsdx_static(out4, text_manifest=data4["text_manifest"])
    assert r4["status"] == "PASS", r4["errors"]
    assert r4["text_recall"] == 1.0


def test_static_gate_rejects_raster_media_smuggling(tmp_path: Path):
    ir = _load_json("golden_03_connectors.json")
    out = tmp_path / "smuggled.vsdx"
    compile_ir_to_vsdx(ir, None, out)
    with zipfile.ZipFile(out, "a") as zf:
        zf.writestr("visio/media/image1.png", b"\x89PNG\r\n\x1a\nfake")
    res = audit_vsdx_static(out)
    assert res["status"] == "FAIL"
    assert any("RASTER_SMUGGLING" in e for e in res["errors"])


def test_static_gate_rejects_unwhitelisted_foreign_data_and_accepts_whitelisted(tmp_path: Path):
    ir = _load_json("golden_03_connectors.json")
    base_vsdx = tmp_path / "base.vsdx"
    compile_ir_to_vsdx(ir, None, base_vsdx)

    def inject_foreign(src: Path, dst: Path, *, origin: str | None, w: float = 2.0, h: float = 1.0, ftype: str = "Metafile"):
        with zipfile.ZipFile(src, "r") as zin:
            files = {n: zin.read(n) for n in zin.namelist()}
        root = etree.fromstring(files["visio/pages/page1.xml"])
        shapes = root.find(f"{{{VISIO_NS}}}Shapes")
        sh = etree.SubElement(shapes, f"{{{VISIO_NS}}}Shape", {"ID": "999", "Type": "Foreign"})
        etree.SubElement(sh, f"{{{VISIO_NS}}}Cell", {"N": "PinX", "V": "5"})
        etree.SubElement(sh, f"{{{VISIO_NS}}}Cell", {"N": "PinY", "V": "3"})
        etree.SubElement(sh, f"{{{VISIO_NS}}}Cell", {"N": "Width", "V": str(w)})
        etree.SubElement(sh, f"{{{VISIO_NS}}}Cell", {"N": "Height", "V": str(h)})
        if origin is not None:
            sec = etree.SubElement(sh, f"{{{VISIO_NS}}}Section", {"N": "User"})
            row = etree.SubElement(sec, f"{{{VISIO_NS}}}Row", {"N": "QA_Origin"})
            etree.SubElement(row, f"{{{VISIO_NS}}}Cell", {"N": "Value", "V": origin, "U": "STR", "F": f'"{origin}"'})
        fd = etree.SubElement(sh, f"{{{VISIO_NS}}}ForeignData", {"ForeignType": ftype})
        fd.text = "AA=="
        files["visio/pages/page1.xml"] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        with zipfile.ZipFile(dst, "w") as zout:
            for n, d in files.items():
                zout.writestr(n, d)

    # Unwhitelisted ForeignData -> FAIL
    p_un = tmp_path / "unwhitelisted.vsdx"
    inject_foreign(base_vsdx, p_un, origin=None)
    assert any("UNWHITELISTED_FOREIGN" in e for e in audit_vsdx_static(p_un)["errors"])

    # Bitmap even if whitelisted -> FAIL
    p_bmp = tmp_path / "bitmap.vsdx"
    inject_foreign(base_vsdx, p_bmp, origin="office_aux_vector", ftype="Bitmap")
    assert any("RASTER_SMUGGLING" in e for e in audit_vsdx_static(p_bmp)["errors"])

    # Oversized aux vector (>35% page) -> FAIL
    p_big = tmp_path / "oversized.vsdx"
    inject_foreign(base_vsdx, p_big, origin="office_aux_vector", w=9.0, h=5.0)
    assert any("AUX_TOO_LARGE" in e for e in audit_vsdx_static(p_big)["errors"])

    # Valid whitelisted vector -> PASS
    p_ok = tmp_path / "whitelisted_ok.vsdx"
    inject_foreign(base_vsdx, p_ok, origin="office_aux_vector", w=2.0, h=0.8)
    r_ok = audit_vsdx_static(p_ok)
    assert r_ok["status"] == "PASS", r_ok["errors"]
    assert r_ok["aux_vector_count"] == 1


def test_static_gate_rejects_static_whiteboard_overlay(tmp_path: Path):
    ir = {
        "schema_version": "1.0",
        "mode": "semantic",
        "canvas": {"width_px": 1000, "height_px": 600},
        "elements": [
            {"id": f"n{i}", "kind": "shape", "shape_type": "rect", "z_index": i, "bbox": [50 + i * 30, 50, 80, 80], "style": {"fill": "#2266AA"}}
            for i in range(6)
        ]
        + [
            {
                "id": "bad_whiteboard",
                "kind": "shape",
                "shape_type": "rect",
                "qa_role": "background",
                "z_index": 999,
                "bbox": [0, 0, 990, 590],
                "style": {"fill": "#FFFFFF", "fill_opacity": 1.0},
            }
        ],
    }
    out = tmp_path / "whiteboard.vsdx"
    compile_ir_to_vsdx(ir, None, out)
    res = audit_vsdx_static(out)
    assert res["status"] == "FAIL"
    assert any("STATIC_WHITEBOARD_RISK" in e for e in res["errors"])


def test_static_gate_rejects_missing_text_recall(tmp_path: Path):
    data4 = _load_json("golden_04_rich_text.json")
    out = tmp_path / "missing_text.vsdx"
    compile_ir_to_vsdx(data4["ir"], None, out)
    res = audit_vsdx_static(out, text_manifest=data4["text_manifest"])
    assert res["status"] == "FAIL"
    assert any("Text recall" in e for e in res["errors"])
