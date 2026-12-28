#!/usr/bin/env python3
"""Export clean Visio Office16 base_template.vsdx and optionally probe authoritative XML."""

from __future__ import annotations

import argparse
import hashlib
from pathlib import Path
import shutil
import sys
import zipfile

from lxml import etree

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from com_utils import visio_app_session


SKILL_ROOT = SCRIPT_DIR.parent
DEFAULT_SEED = SKILL_ROOT / "resources" / "base_template.vsdx"
DEFAULT_SHA = SKILL_ROOT / "resources" / "base_template.sha256"
VISIO_NS = "http://schemas.microsoft.com/office/visio/2012/main"


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def export_seed(seed_path: Path, sha_path: Path) -> str:
    seed_path.parent.mkdir(parents=True, exist_ok=True)
    with visio_app_session() as (app, _pid):
        doc = app.Documents.Add("")
        try:
            page = doc.Pages.Item(1)
            page.PageSheet.CellsU("PageWidth").ResultIU = 10.0
            page.PageSheet.CellsU("PageHeight").ResultIU = 7.5
            doc.SaveAs(str(seed_path.resolve()))
        finally:
            try:
                doc.Saved = True
                doc.Close()
            except Exception:
                pass
    digest = sha256_file(seed_path)
    sha_path.write_text(f"{digest}  {seed_path.name}\n", encoding="utf-8")
    return digest


def _pretty_xml(elem: etree._Element) -> str:
    return etree.tostring(elem, pretty_print=True, encoding="unicode")


def probe_office16_xml(probe_dir: Path) -> None:
    probe_dir.mkdir(parents=True, exist_ok=True)
    probe_vsdx = probe_dir / "office16_probe.vsdx"

    with visio_app_session() as (app, _pid):
        doc = app.Documents.Add("")
        try:
            page = doc.Pages.Item(1)
            page.PageSheet.CellsU("PageWidth").ResultIU = 10.0
            page.PageSheet.CellsU("PageHeight").ResultIU = 7.5

            # 1) Cubic Bezier NURBS via DrawNURBS
            # xyArray: x0,y0, x1,y1, x2,y2, x3,y3 ; knots: 0,0,0,0,1,1,1,1
            try:
                nurbs = page.DrawNURBS(
                    3,
                    0,
                    (1.0, 5.0, 1.5, 6.5, 2.5, 3.5, 3.0, 5.0),
                    (0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 1.0),
                )
                nurbs.NameU = "ProbeNURBS"
            except Exception as exc:
                print(f"WARN DrawNURBS failed: {exc}", file=sys.stderr)

            # 2) Combined compound hole (outer + inner)
            outer = page.DrawRectangle(4.0, 4.5, 6.0, 6.5)
            inner = page.DrawOval(4.5, 5.0, 5.5, 6.0)
            outer.CellsU("FillForegnd").FormulaU = "RGB(40,120,200)"
            sel = app.ActiveWindow.Selection if hasattr(app, "ActiveWindow") and app.ActiveWindow else None
            if sel is None:
                # Fallback create selection from page
                sel = page.CreateSelection(1, 0, outer)  # visSelTypeEmpty = 1
                sel.Select(outer, 2)
                sel.Select(inner, 2)
            else:
                sel.DeselectAll()
                sel.Select(outer, 2)
                sel.Select(inner, 2)
            try:
                sel.Combine()
                combined = page.Shapes.Item(page.Shapes.Count)
                combined.NameU = "ProbeCompoundHole"
            except Exception as exc:
                print(f"WARN Combine failed: {exc}", file=sys.stderr)

            # 3) Two rectangles with connection points + 1D connectors
            r1 = page.DrawRectangle(1.0, 2.0, 2.5, 3.0)
            r1.NameU = "ProbeNodeA"
            r1.AddRow(7, 0, 0)  # visSectionConnectionPts = 7
            r1.CellsU("Connections.X1").FormulaU = "Width*1"
            r1.CellsU("Connections.Y1").FormulaU = "Height*0.5"

            r2 = page.DrawRectangle(4.0, 2.5, 5.5, 3.5)
            r2.NameU = "ProbeNodeB"
            r2.AddRow(7, 0, 0)
            r2.CellsU("Connections.X1").FormulaU = "Width*0"
            r2.CellsU("Connections.Y1").FormulaU = "Height*0.5"

            c_fixed = page.DrawLine(2.5, 2.5, 4.0, 3.0)
            c_fixed.NameU = "ProbeConnFixed2"
            c_fixed.CellsU("ObjType").ResultIU = 2
            c_fixed.CellsU("ShapeRouteStyle").ResultIU = 1
            c_fixed.CellsU("ConLineRouteExt").ResultIU = 1
            c_fixed.CellsU("ConFixedCode").ResultIU = 2
            c_fixed.CellsU("EndArrow").ResultIU = 13
            c_fixed.CellsU("LinePattern").ResultIU = 2
            c_fixed.CellsU("BeginX").GlueTo(r1.CellsU("Connections.X1"))
            c_fixed.CellsU("EndX").GlueTo(r2.CellsU("Connections.X1"))

            # 4) Rich text with superscript, subscript, strikethrough, 90deg rotation
            txt = page.DrawRectangle(6.5, 4.5, 9.0, 6.0)
            txt.NameU = "ProbeRichText"
            txt.Text = "H2O x2 del"
            txt.CellsU("Angle").FormulaU = "90 deg"
            # visCharacterPos=4 (1=sup, 2=sub), visCharacterStrikethru=12, visCharacterColor=1
            for begin, end, prop, val in (
                (1, 2, 4, 2),
                (5, 6, 4, 1),
                (7, 10, 12, 1),
                (7, 10, 1, 4),  # blue index
            ):
                try:
                    ch = txt.Characters
                    ch.Begin = begin
                    ch.End = end
                    ch.SetCharProps(prop, val)
                except Exception as exc:
                    print(f"WARN SetCharProps({begin},{end},{prop},{val}): {exc}", file=sys.stderr)

            # 5) Linear gradient + hatch with translucent background + shadow
            grad = page.DrawRectangle(6.5, 1.5, 8.0, 3.0)
            grad.NameU = "ProbeGradient"
            try:
                grad.CellsU("FillGradientEnabled").ResultIU = 1
                grad.CellsU("FillGradientDir").ResultIU = 0
                grad.CellsU("FillGradientAngle").FormulaU = "0 deg"
                # visSectionFillGradient = 247 or 25? Probe via numeric constants from Shape
                for sec_id in (25, 245, 246, 247, 248, 249, 250):
                    if grad.SectionExists(sec_id, 0):
                        print(f"INFO gradient section exists: {sec_id} rows={grad.RowCount(sec_id)}")
                # Add gradient stop using CellsU if section already exists after FillGradientEnabled=1
                if grad.CellExistsU("FillGradientStops", 0):
                    print("INFO FillGradientStops exists")
                grad.CellsU("FillForegnd").FormulaU = "RGB(255,0,0)"
                grad.CellsU("FillBkgnd").FormulaU = "RGB(0,0,255)"
            except Exception as exc:
                print(f"WARN Gradient probe: {exc}", file=sys.stderr)

            hatch = page.DrawRectangle(8.2, 1.5, 9.5, 3.0)
            hatch.NameU = "ProbeHatch"
            hatch.CellsU("FillPattern").ResultIU = 2
            hatch.CellsU("FillForegnd").FormulaU = "RGB(20,100,180)"
            hatch.CellsU("FillForegndTrans").ResultIU = 0.0
            hatch.CellsU("FillBkgnd").FormulaU = "RGB(200,230,255)"
            hatch.CellsU("FillBkgndTrans").ResultIU = 0.6
            hatch.CellsU("ShdwPattern").ResultIU = 1
            hatch.CellsU("ShdwForegnd").FormulaU = "RGB(0,0,0)"
            hatch.CellsU("ShdwForegndTrans").ResultIU = 0.7
            hatch.CellsU("ShdwOffsetX").FormulaU = "0.05 in"
            hatch.CellsU("ShdwOffsetY").FormulaU = "-0.05 in"

            doc.SaveAs(str(probe_vsdx.resolve()))
        finally:
            try:
                doc.Saved = True
                doc.Close()
            except Exception:
                pass

    with zipfile.ZipFile(probe_vsdx, "r") as zf:
        zf.extractall(probe_dir / "unpacked")
        page_xml = zf.read("visio/pages/page1.xml")
        doc_xml = zf.read("visio/document.xml")

    root = etree.fromstring(page_xml)
    out_file = probe_dir / "probe_summary.xml"
    parts = ["<!-- Office16 page1.xml probe -->"]
    ns = {"v": VISIO_NS}
    for shape in root.xpath("//v:Shape", namespaces=ns):
        name = shape.get("NameU") or shape.get("Name") or shape.get("ID")
        parts.append(f"\n<!-- SHAPE: {name} -->")
        parts.append(_pretty_xml(shape))
    for connects in root.xpath("//v:Connects", namespaces=ns):
        parts.append("\n<!-- CONNECTS -->")
        parts.append(_pretty_xml(connects))
    out_file.write_text("\n".join(parts), encoding="utf-8")

    # Also save FaceNames and StyleSheets sample
    doc_root = etree.fromstring(doc_xml)
    doc_parts = []
    for tag in ("FaceNames", "StyleSheets", "Colors"):
        for node in doc_root.xpath(f"//v:{tag}", namespaces=ns):
            doc_parts.append(f"<!-- {tag} -->\n" + _pretty_xml(node)[:4000])
    (probe_dir / "document_summary.xml").write_text("\n".join(doc_parts), encoding="utf-8")
    print(f"PROBE_OK|summary={out_file}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Export clean base_template.vsdx and probe Office16 XML.")
    parser.add_argument("--output", type=Path, default=DEFAULT_SEED)
    parser.add_argument("--sha-output", type=Path, default=DEFAULT_SHA)
    parser.add_argument("--probe-xml", type=Path, help="Optional directory to write Office16 XML probes")
    args = parser.parse_args()

    digest = export_seed(args.output, args.sha_output)
    print(f"SEED_OK|path={args.output}|sha256={digest}")
    if args.probe_xml:
        probe_office16_xml(args.probe_xml)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
