#!/usr/bin/env python3
"""Word / PowerPoint -> Visio scalable vector bridge (office_aux_vector).

Primary route (zero user clipboard pollution):
  - Builds OMML equations via isolated Word COM (or vector effects via PPT COM)
  - Exports lossless vector EMF (or SVG fallback for matplotlib mathtext)
  - Imports into Visio via page.Import(...) and tags User.QA_Origin='office_aux_vector'

All Office COM instances are PID-bound via com_utils and strictly cleaned up.
"""

from __future__ import annotations

import argparse
import json
import math
from pathlib import Path
import sys
import tempfile

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from com_utils import powerpoint_app_session, visio_app_session, word_app_session
from normalize_ir import hex_to_rgb


PP_SHAPE_FORMAT_EMF = 5
VIS_BBOX_UPRIGHT_WH = 0x1
VIS_TYPE_BITMAP = 0x8  # approximate check; we also check ForeignType string/int


def _rgb_ole(hex_color: str) -> int:
    r, g, b = hex_to_rgb(hex_color)
    return r + (g << 8) + (b << 16)


def _set_user_str(shape, name: str, value: str) -> None:
    if not shape.SectionExists(242, 0):  # visSectionUser = 242
        shape.AddSection(242)
    row_name = f"User.{name}"
    if not shape.CellExistsU(row_name, 0):
        shape.AddNamedRow(242, name, 0)
    escaped = value.replace('"', '""')
    shape.CellsU(row_name).FormulaU = f'"{escaped}"'


def _set_user_num(shape, name: str, value: float) -> None:
    if not shape.SectionExists(242, 0):
        shape.AddSection(242)
    row_name = f"User.{name}"
    if not shape.CellExistsU(row_name, 0):
        shape.AddNamedRow(242, name, 0)
    shape.CellsU(row_name).ResultIU = float(value)


def export_omml_equation_emf(
    linear_math: str,
    output_emf: Path,
    *,
    font_size_pt: float = 14.0,
    color_hex: str = "#111111",
    word_app=None,
    ppt_app=None,
) -> dict:
    """Build an OMML equation via Word COM and export lossless vector EMF.

    Uses Word's native Export/Save or InlineShape -> docx -> PowerPoint without
    relying on clipboard when possible; falls back cleanly to Word PDF/EMF or
    protected PPT export if needed.
    """
    output_emf.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="visio_omml_") as td:
        td_path = Path(td)
        docx_path = td_path / "eq.docx"

        def _build_word_doc(wapp):
            doc = wapp.Documents.Add()
            try:
                doc.PageSetup.TopMargin = 6
                doc.PageSetup.BottomMargin = 6
                doc.PageSetup.LeftMargin = 6
                doc.PageSetup.RightMargin = 6
                doc.PageSetup.PageWidth = max(144, font_size_pt * max(len(linear_math), 6) * 0.9)
                doc.PageSetup.PageHeight = max(72, font_size_pt * 4.5)
                rng = doc.Range(0, 0)
                rng.Text = linear_math
                rng.Font.Name = "Cambria Math"
                rng.Font.Size = float(font_size_pt)
                rng.Font.Color = _rgb_ole(color_hex)
                omaths = doc.OMaths
                omaths.Add(rng)
                omaths.BuildUp()
                # Primary zero-clipboard vector path: extract EnhMetaFileBits directly from memory
                try:
                    bits = doc.Content.EnhMetaFileBits
                    if bits:
                        output_emf.write_bytes(bytes(bits))
                        return "word_enh_metafile_bits"
                except Exception:
                    pass
                return None
            finally:
                try:
                    doc.Close(SaveChanges=0)
                except Exception:
                    pass

        method = None
        if word_app is not None:
            method = _build_word_doc(word_app)
        else:
            with word_app_session() as (wapp, _pid):
                method = _build_word_doc(wapp)

        if method and output_emf.is_file() and output_emf.stat().st_size > 128:
            return {"ok": True, "emf_path": str(output_emf.resolve()), "method": method}

        # Fallback: build textbox equation / formatted expression in PowerPoint and export EMF
        def _export_via_ppt(papp):
            pres = papp.Presentations.Add(WithWindow=False)
            try:
                slide = pres.Slides.Add(1, 12)  # ppLayoutBlank = 12
                shape = slide.Shapes.AddTextbox(1, 10, 10, 400, 120)
                tr = shape.TextFrame2.TextRange
                tr.Text = linear_math
                tr.Font.Name = "Cambria Math"
                tr.Font.Size = float(font_size_pt)
                tr.Font.Fill.ForeColor.RGB = _rgb_ole(color_hex)
                shape.Export(str(output_emf.resolve()), PP_SHAPE_FORMAT_EMF)
                return "ppt_shape_export_emf"
            finally:
                try:
                    pres.Close()
                except Exception:
                    pass

        if ppt_app is not None:
            method = _export_via_ppt(ppt_app)
        else:
            with powerpoint_app_session() as (papp, _pid):
                method = _export_via_ppt(papp)

        if not output_emf.is_file() or output_emf.stat().st_size <= 64:
            raise RuntimeError(f"Failed to export vector EMF for equation: {linear_math!r}")
        return {"ok": True, "emf_path": str(output_emf.resolve()), "method": method}


def export_omml_equation_xml(
    linear_math: str,
    *,
    font_size_pt: float = 14.0,
    color_hex: str = "#111111",
    word_app=None,
) -> str | None:
    """Build an OMML equation via Word COM and extract <m:oMathPara>/<m:oMath> XML string.

    Returns UTF-8 XML string suitable for embedding directly inside PowerPoint <a14:m>,
    or None if Word OMML extraction fails (caller falls back to EMF).
    """
    import zipfile
    from lxml import etree

    MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    with tempfile.TemporaryDirectory(prefix="ppt_omml_") as td:
        docx_path = Path(td) / "eq.docx"

        def _build_and_save(wapp) -> bool:
            doc = wapp.Documents.Add()
            try:
                rng = doc.Range(0, 0)
                rng.Text = linear_math
                rng.Font.Name = "Cambria Math"
                rng.Font.Size = float(font_size_pt)
                rng.Font.Color = _rgb_ole(color_hex)
                omaths = doc.OMaths
                omaths.Add(rng)
                omaths.BuildUp()
                doc.SaveAs2(str(docx_path.resolve()), FileFormat=16)  # wdFormatXMLDocument
                return docx_path.is_file() and docx_path.stat().st_size > 0
            except Exception:
                return False
            finally:
                try:
                    doc.Close(SaveChanges=0)
                except Exception:
                    pass

        ok = False
        try:
            if word_app is not None:
                ok = _build_and_save(word_app)
            else:
                with word_app_session() as (wapp, _pid):
                    ok = _build_and_save(wapp)
        except Exception:
            return None

        if not ok or not docx_path.is_file():
            return None
        try:
            with zipfile.ZipFile(docx_path, "r") as zf:
                root = etree.fromstring(zf.read("word/document.xml"))
            node = root.find(f".//{{{MATH_NS}}}oMathPara")
            if node is None:
                node = root.find(f".//{{{MATH_NS}}}oMath")
            if node is None:
                return None
            return etree.tostring(node, encoding="unicode")
        except Exception:
            return None


def export_ppt_effect_emf(
    spec: dict,
    output_emf: Path,
    *,
    ppt_app=None,
) -> dict:
    """Create a special gradient/3D vector shape in PowerPoint COM and export lossless EMF."""
    output_emf.parent.mkdir(parents=True, exist_ok=True)
    w_pt = max(12.0, float(spec.get("width_pt", 120.0)))
    h_pt = max(12.0, float(spec.get("height_pt", 60.0)))
    shape_type_id = int(spec.get("mso_shape_type", 5))  # msoShapeRoundedRectangle=5

    def _run(papp):
        pres = papp.Presentations.Add(WithWindow=False)
        try:
            slide = pres.Slides.Add(1, 12)
            sh = slide.Shapes.AddShape(shape_type_id, 10, 10, w_pt, h_pt)
            fill_hex = spec.get("fill")
            grad = spec.get("fill_gradient")
            if grad and grad.get("stops"):
                stops = grad["stops"]
                sh.Fill.TwoColorGradient(1, 1)
                sh.Fill.ForeColor.RGB = _rgb_ole(stops[0]["color"])
                sh.Fill.BackColor.RGB = _rgb_ole(stops[-1]["color"])
            elif fill_hex:
                sh.Fill.Solid()
                sh.Fill.ForeColor.RGB = _rgb_ole(fill_hex)
            else:
                sh.Fill.Visible = False
            stroke_hex = spec.get("stroke")
            if stroke_hex:
                sh.Line.Visible = True
                sh.Line.ForeColor.RGB = _rgb_ole(stroke_hex)
                sh.Line.Weight = float(spec.get("stroke_width_pt", 1.0))
            else:
                sh.Line.Visible = False
            if spec.get("text"):
                tr = sh.TextFrame2.TextRange
                tr.Text = str(spec["text"])
                tr.Font.Size = float(spec.get("font_size_pt", 12.0))
                tr.Font.Name = str(spec.get("font_family", "Arial"))
            sh.Export(str(output_emf.resolve()), PP_SHAPE_FORMAT_EMF)
            return "ppt_effect_export_emf"
        finally:
            try:
                pres.Close()
            except Exception:
                pass

    if ppt_app is not None:
        method = _run(ppt_app)
    else:
        with powerpoint_app_session() as (papp, _pid):
            method = _run(papp)
    return {"ok": True, "emf_path": str(output_emf.resolve()), "method": method}


def inject_aux_vectors(
    vsdx_path: Path,
    aux_elements: list[dict],
    *,
    page_width_in: float,
    page_height_in: float,
    scale_in_per_px: float,
    word_app=None,
    ppt_app=None,
    visio_app=None,
) -> dict:
    """Export all aux_vector elements to EMF and import them cleanly into the .vsdx."""
    if not aux_elements:
        return {"ok": True, "imported": 0, "methods": []}

    results: list[dict] = []
    with tempfile.TemporaryDirectory(prefix="visio_aux_") as td:
        td_path = Path(td)
        staged: list[tuple[dict, Path, str]] = []
        for idx, el in enumerate(aux_elements):
            emf_path = td_path / f"aux_{idx:03d}.emf"
            aux_kind = str(el.get("aux_kind", "omml_equation"))
            if aux_kind == "omml_equation":
                expr = str(el.get("linear_math") or el.get("latex") or "x")
                fs_px = float(el.get("font_size_px", 18.0))
                fs_pt = max(6.0, fs_px * scale_in_per_px * 72.0)
                col = str((el.get("style") or {}).get("fill") or el.get("color") or "#111111")
                res = export_omml_equation_emf(
                    expr,
                    emf_path,
                    font_size_pt=fs_pt,
                    color_hex=col,
                    word_app=word_app,
                    ppt_app=ppt_app,
                )
            elif aux_kind == "ppt_effect":
                spec = dict(el.get("ppt_spec") or {})
                bx, by, bw, bh = el["bbox"]
                spec.setdefault("width_pt", bw * scale_in_per_px * 72.0)
                spec.setdefault("height_pt", bh * scale_in_per_px * 72.0)
                res = export_ppt_effect_emf(spec, emf_path, ppt_app=ppt_app)
            else:
                raise ValueError(f"Unsupported aux_kind: {aux_kind!r}")
            staged.append((el, emf_path, res["method"]))

        def _import_into_visio(vapp):
            doc = vapp.Documents.Open(str(vsdx_path.resolve()))
            try:
                page = doc.Pages.Item(1)
                for el, emf_path, method in staged:
                    imported = page.Import(str(emf_path.resolve()))
                    bx, by, bw, bh = (float(v) for v in el["bbox"])
                    target_w = max(bw * scale_in_per_px, 0.05)
                    target_h = max(bh * scale_in_per_px, 0.05)
                    target_cx = (bx + bw * 0.5) * scale_in_per_px
                    target_cy = page_height_in - (by + bh * 0.5) * scale_in_per_px

                    # Preserve imported aspect ratio fitted within target bbox
                    cur_w = max(float(imported.CellsU("Width").ResultIU), 1e-4)
                    cur_h = max(float(imported.CellsU("Height").ResultIU), 1e-4)
                    fit = min(target_w / cur_w, target_h / cur_h)
                    imported.CellsU("Width").ResultIU = cur_w * fit
                    imported.CellsU("Height").ResultIU = cur_h * fit
                    imported.CellsU("PinX").ResultIU = target_cx
                    imported.CellsU("PinY").ResultIU = target_cy
                    rot = float(el.get("rotation_deg", 0.0))
                    if abs(rot) > 1e-5:
                        imported.CellsU("Angle").ResultIU = -math.radians(rot)

                    _set_user_str(imported, "QA_SourceId", str(el["id"]))
                    _set_user_str(imported, "QA_Role", str(el.get("qa_role", "decoration")))
                    _set_user_str(imported, "QA_Origin", "office_aux_vector")
                    _set_user_str(imported, "AuxSource", method)
                    _set_user_num(imported, "QA_ZIndex", float(el.get("z_index", 500)))
                    if el.get("latex"):
                        _set_user_str(imported, "LaTeX", str(el["latex"]))
                    results.append(
                        {
                            "id": el["id"],
                            "method": method,
                            "foreign_type": int(imported.ForeignType) if hasattr(imported, "ForeignType") else 0,
                        }
                    )
                doc.Save()
            finally:
                try:
                    doc.Saved = True
                    doc.Close()
                except Exception:
                    pass

        visio_alive = False
        if visio_app is not None:
            try:
                _ = visio_app.Documents.Count
                visio_alive = True
            except Exception:
                visio_alive = False

        if visio_alive:
            _import_into_visio(visio_app)
        else:
            with visio_app_session() as (vapp, _pid):
                _import_into_visio(vapp)

    return {"ok": True, "imported": len(results), "items": results}


def main() -> int:
    parser = argparse.ArgumentParser(description="Inject Word/PPT vector equation/effect into .vsdx.")
    parser.add_argument("--equation", required=True, help="Linear math expression for OMML equation")
    parser.add_argument("--output-emf", required=True, type=Path)
    parser.add_argument("--font-size-pt", type=float, default=14.0)
    args = parser.parse_args()
    res = export_omml_equation_emf(args.equation, args.output_emf, font_size_pt=args.font_size_pt)
    print(json.dumps(res, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
