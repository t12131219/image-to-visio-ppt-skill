#!/usr/bin/env python3
"""Headless PowerPoint Office16 COM preview exporter + DOM snapshot extractor."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from com_utils import powerpoint_app_session


def _safe_parse_meta(descr: str) -> dict:
    if not descr:
        return {}
    try:
        obj = json.loads(descr)
        return obj if isinstance(obj, dict) else {}
    except Exception:
        return {}


def export_pptx_with_session(
    app,
    pptx_path: Path,
    output_png: Path,
    *,
    export_width_px: int | None = None,
    zoom_scale: float = 1.0,
    max_com_dom_shapes: int = 200,
) -> dict:
    """Open .pptx silently with WithWindow=0, export slide1 PNG, and collect DOM snapshot."""
    pptx_path = Path(pptx_path).resolve()
    output_png = Path(output_png).resolve()
    output_png.parent.mkdir(parents=True, exist_ok=True)
    if not pptx_path.is_file():
        raise FileNotFoundError(f"PPTX file not found: {pptx_path}")

    pres = app.Presentations.Open(str(pptx_path), -1, 0, 0)  # ReadOnly=-1, Untitled=0, WithWindow=0
    try:
        if pres is None or pres.Slides.Count < 1:
            raise RuntimeError(f"Opened presentation has zero slides: {pptx_path}")
        slide = pres.Slides.Item(1)
        sw_pt = float(pres.PageSetup.SlideWidth)
        sh_pt = float(pres.PageSetup.SlideHeight)

        if export_width_px is not None:
            ew = max(16, int(round(export_width_px * zoom_scale)))
        else:
            # Default: match 100px per inch (~1000px on 10in match_image, ~1333px on 16:9)
            ew = max(16, int(round((sw_pt / 72.0) * 100.0 * zoom_scale)))
        eh = max(16, int(round(ew * (sh_pt / max(sw_pt, 1e-6)))))

        slide.Export(str(output_png), "PNG", ew, eh)

        top_count = int(slide.Shapes.Count)
        shapes_dump: list[dict] = []
        if top_count <= max_com_dom_shapes:
            for i in range(1, top_count + 1):
                sh = slide.Shapes.Item(i)
                text_val = ""
                try:
                    if sh.HasTextFrame:
                        text_val = str(sh.TextFrame.TextRange.Text)
                except Exception:
                    pass
                is_conn = False
                beg_conn = False
                end_conn = False
                try:
                    if bool(sh.Connector):
                        is_conn = True
                        beg_conn = bool(sh.ConnectorFormat.BeginConnected)
                        end_conn = bool(sh.ConnectorFormat.EndConnected)
                except Exception:
                    pass
                alt = ""
                try:
                    alt = str(sh.AlternativeText or "")
                except Exception:
                    pass
                meta = _safe_parse_meta(alt)
                shapes_dump.append(
                    {
                        "id": int(sh.Id),
                        "name": str(sh.Name),
                        "shape_type": int(sh.Type),
                        "left_pt": round(float(sh.Left), 4),
                        "top_pt": round(float(sh.Top), 4),
                        "width_pt": round(float(sh.Width), 4),
                        "height_pt": round(float(sh.Height), 4),
                        "text": text_val,
                        "is_connector": is_conn,
                        "begin_connected": beg_conn,
                        "end_connected": end_conn,
                        "qa_origin": meta.get("qa_origin"),
                        "qa_role": meta.get("qa_role"),
                        "latex": meta.get("latex"),
                    }
                )
        return {
            "ok": True,
            "render_backend": "powerpoint_com",
            "pptx": str(pptx_path),
            "preview_png": str(output_png),
            "slide_size_pt": [round(sw_pt, 4), round(sh_pt, 4)],
            "export_size_px": [ew, eh],
            "top_level_shape_count": top_count,
            "dom_truncated": top_count > max_com_dom_shapes,
            "shapes": shapes_dump,
        }
    finally:
        try:
            pres.Close()
        except Exception:
            pass


def render_pptx_preview(
    pptx_path: Path,
    output_png: Path,
    *,
    export_width_px: int | None = None,
    zoom_scale: float = 1.0,
    max_com_dom_shapes: int = 200,
) -> dict:
    with powerpoint_app_session() as (app, _pid):
        return export_pptx_with_session(
            app,
            pptx_path,
            output_png,
            export_width_px=export_width_px,
            zoom_scale=zoom_scale,
            max_com_dom_shapes=max_com_dom_shapes,
        )


def main() -> int:
    parser = argparse.ArgumentParser(description="Render PPTX preview PNG via headless PowerPoint COM.")
    parser.add_argument("--pptx", required=True, type=Path)
    parser.add_argument("--output-png", required=True, type=Path)
    parser.add_argument("--snapshot-json", type=Path)
    parser.add_argument("--width", type=int)
    parser.add_argument("--zoom", type=float, default=1.0)
    args = parser.parse_args()

    snap = render_pptx_preview(args.pptx, args.output_png, export_width_px=args.width, zoom_scale=args.zoom)
    if args.snapshot_json:
        args.snapshot_json.parent.mkdir(parents=True, exist_ok=True)
        args.snapshot_json.write_text(json.dumps(snap, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(
        json.dumps(
            {
                "ok": True,
                "preview_png": snap["preview_png"],
                "export_size_px": snap["export_size_px"],
                "top_level_shape_count": snap["top_level_shape_count"],
            },
            ensure_ascii=False,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
