#!/usr/bin/env python3
"""Headless Visio COM read-only opener, DOM dumper, and PNG raster exporter."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys
import time

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from com_utils import visio_app_session

VIS_OPEN_COPY = 0x1
VIS_OPEN_RO = 0x2
VIS_OPEN_DONTLIST = 0x80
VIS_BBOX_UPRIGHT_WH = 0x1


def _safe_cell_str(shape, cell_name: str) -> str | None:
    try:
        if shape.CellExistsU(cell_name, 0):
            return str(shape.CellsU(cell_name).ResultStr(""))
    except Exception:
        pass
    return None


def _safe_cell_val(shape, cell_name: str) -> float | None:
    try:
        if shape.CellExistsU(cell_name, 0):
            return float(shape.CellsU(cell_name).ResultIU)
    except Exception:
        pass
    return None


def _dump_shape(shape, page_h_in: float, scale_px_per_in: float, depth: int = 0) -> dict:
    left, bottom, right, top = shape.BoundingBox(VIS_BBOX_UPRIGHT_WH)
    bbox_px = [
        round(left * scale_px_per_in, 3),
        round((page_h_in - top) * scale_px_per_in, 3),
        round((right - left) * scale_px_per_in, 3),
        round((top - bottom) * scale_px_per_in, 3),
    ]
    is_1d = bool(shape.OneD)
    foreign_type = None
    try:
        ft = int(shape.ForeignType)
        if ft:
            foreign_type = ft
    except Exception:
        pass
    text_val = ""
    try:
        text_val = str(shape.Text or "")
    except Exception:
        pass
    info = {
        "id": int(shape.ID),
        "name": str(shape.NameU or shape.Name or ""),
        "text": text_val,
        "bbox_in": [round(float(left), 6), round(float(bottom), 6), round(float(right), 6), round(float(top), 6)],
        "bbox_px": bbox_px,
        "is_1d": is_1d,
        "foreign_type": foreign_type,
        "pin_x_in": _safe_cell_val(shape, "PinX"),
        "pin_y_in": _safe_cell_val(shape, "PinY"),
        "width_in": _safe_cell_val(shape, "Width"),
        "height_in": _safe_cell_val(shape, "Height"),
        "qa_source_id": _safe_cell_str(shape, "User.QA_SourceId"),
        "qa_role": _safe_cell_str(shape, "User.QA_Role"),
        "qa_origin": _safe_cell_str(shape, "User.QA_Origin"),
        "qa_z_index": _safe_cell_val(shape, "User.QA_ZIndex"),
        "latex": _safe_cell_str(shape, "User.LaTeX"),
        "depth": depth,
    }
    children = []
    try:
        sub = shape.Shapes
        if sub is not None and sub.Count > 0 and depth < 4:
            for i in range(1, sub.Count + 1):
                children.append(_dump_shape(sub.Item(i), page_h_in, scale_px_per_in, depth + 1))
    except Exception:
        pass
    if children:
        info["children"] = children
    return info


def export_with_session(
    app,
    vsdx_path: Path,
    output_png: Path,
    *,
    dom_json: Path | None = None,
    width_px: int | None = None,
    height_px: int | None = None,
    zoom_scale: float = 1.0,
    max_com_dom_shapes: int = 200,
) -> dict:
    """Open .vsdx copy using an existing Visio COM app, lock full-page bounds, export PNG, and dump DOM."""
    t0 = time.monotonic()
    vsdx_path = vsdx_path.resolve()
    output_png.parent.mkdir(parents=True, exist_ok=True)
    doc = app.Documents.OpenEx(str(vsdx_path), VIS_OPEN_COPY | VIS_OPEN_DONTLIST)
    try:
        if doc is None or doc.Pages.Count < 1:
            raise RuntimeError("Visio opened document with 0 pages")
        page = doc.Pages.Item(1)
        ps = page.PageSheet
        page_w = float(ps.CellsU("PageWidth").ResultIU)
        page_h = float(ps.CellsU("PageHeight").ResultIU)
        src_w = _safe_cell_val(ps, "User.SourceWidthPx")
        src_h = _safe_cell_val(ps, "User.SourceHeightPx")
        scale_ppi = _safe_cell_val(ps, "User.ScalePxPerInch")
        if not scale_ppi or scale_ppi <= 0:
            scale_ppi = (src_w / page_w) if src_w and page_w > 0 else 96.0

        exp_w = int(round((width_px or src_w or (page_w * 96.0)) * zoom_scale))
        exp_h = int(round((height_px or src_h or (page_h * 96.0)) * zoom_scale))
        exp_w = max(64, min(8000, exp_w))
        exp_h = max(64, min(8000, exp_h))

        # Configure raster export resolution & size to match exact pixel dimensions
        try:
            # visRasterFitToCustomSize = 3, visRasterResCustom = 3, visRasterPixelsPerInch = 0
            dpi_x = max(36.0, min(600.0, exp_w / max(page_w, 0.1)))
            dpi_y = max(36.0, min(600.0, exp_h / max(page_h, 0.1)))
            app.Settings.SetRasterExportResolution(3, dpi_x, dpi_y, 0)
            app.Settings.SetRasterExportSize(3, exp_w, exp_h, 0)
        except Exception:
            pass
        try:
            app.Settings.RasterExportBackgroundColor = 0xFFFFFF
            app.Settings.RasterExportTransparencyColor = -1
        except Exception:
            pass

        # Prevent Visio page.Export() from tightly cropping to shape bounds and stretching
        frame = page.DrawRectangle(0.0, 0.0, page_w, page_h)
        try:
            frame.CellsU("FillPattern").ResultIU = 0
            frame.CellsU("LinePattern").ResultIU = 1
            frame.CellsU("LineColor").FormulaU = "RGB(255,255,255)"
            frame.CellsU("LineWeight").FormulaU = "0.001 in"
            frame.SendToBack()
            page.Export(str(output_png.resolve()))
        finally:
            try:
                frame.Delete()
            except Exception:
                pass

        top_count = int(page.Shapes.Count)
        connect_count = int(page.Connects.Count)
        dom_truncated = top_count > max_com_dom_shapes
        shapes_dump = []
        if not dom_truncated:
            for i in range(1, top_count + 1):
                shapes_dump.append(_dump_shape(page.Shapes.Item(i), page_h, scale_ppi))

        snapshot = {
            "ok": True,
            "preview_source": "visio_com",
            "vsdx": str(vsdx_path),
            "preview_png": str(output_png.resolve()),
            "page_count": int(doc.Pages.Count),
            "page_width_in": round(page_w, 6),
            "page_height_in": round(page_h, 6),
            "export_size_px": [exp_w, exp_h],
            "top_level_shape_count": top_count,
            "connect_count": connect_count,
            "dom_truncated": dom_truncated,
            "elapsed_sec": round(time.monotonic() - t0, 3),
            "shapes": shapes_dump,
        }
        if dom_json:
            dom_json.parent.mkdir(parents=True, exist_ok=True)
            dom_json.write_text(json.dumps(snapshot, ensure_ascii=False, indent=2), encoding="utf-8")
        return snapshot
    finally:
        try:
            doc.Saved = True
            doc.Close()
        except Exception:
            pass


def render_preview(
    vsdx_path: Path,
    output_png: Path,
    *,
    dom_json: Path | None = None,
    width_px: int | None = None,
    height_px: int | None = None,
    zoom_scale: float = 1.0,
) -> dict:
    with visio_app_session() as (app, _pid):
        return export_with_session(
            app,
            vsdx_path,
            output_png,
            dom_json=dom_json,
            width_px=width_px,
            height_px=height_px,
            zoom_scale=zoom_scale,
        )


def main() -> int:
    parser = argparse.ArgumentParser(description="Render .vsdx preview PNG via headless Visio COM.")
    parser.add_argument("--vsdx", required=True, type=Path)
    parser.add_argument("--output-png", required=True, type=Path)
    parser.add_argument("--dom-json", type=Path)
    parser.add_argument("--width-px", type=int)
    parser.add_argument("--height-px", type=int)
    parser.add_argument("--zoom-scale", type=float, default=1.0)
    args = parser.parse_args()

    res = render_preview(
        args.vsdx,
        args.output_png,
        dom_json=args.dom_json,
        width_px=args.width_px,
        height_px=args.height_px,
        zoom_scale=args.zoom_scale,
    )
    print(
        json.dumps(
            {
                "ok": res["ok"],
                "preview_source": res["preview_source"],
                "preview_png": res["preview_png"],
                "top_level_shape_count": res["top_level_shape_count"],
                "elapsed_sec": res["elapsed_sec"],
            },
            ensure_ascii=False,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
