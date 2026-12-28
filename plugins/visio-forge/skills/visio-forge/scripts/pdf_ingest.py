#!/usr/bin/env python3
"""Lossless PDF ingestion for visio-forge v2.

Extracts:
1. Full-page crisp reference raster (page_render.png) at target DPI.
2. Native vector drawings (page.get_drawings()): lines, rects, quads, cubic Beziers,
   fill/stroke colors, opacities, stroke widths, dash patterns.
3. Native PDF linear /Shading gradient objects (when present).
4. Native selectable text spans (page.get_text("dict")): exact font, bold/italic,
   size, color, bbox, and automatic subscript/superscript run tagging.
5. Placed image XObjects (page.get_image_info(xrefs=True)): combines RGB stream +
   SMask alpha channel into lossless RGBA PNGs (sprites/sprite_XX.png) with exact
   page placement bboxes in px.
6. High-DPI cropped rendering (render_pdf_crop) for Agent visual inspection at
   arbitrary zoom without raster pixelation.
"""

from __future__ import annotations

import argparse
import io
import json
import math
import re
from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image


def _fitz():
    try:
        import pymupdf  # type: ignore

        return pymupdf
    except ImportError:
        try:
            import fitz  # type: ignore

            return fitz
        except ImportError as exc:
            raise RuntimeError(
                "PyMuPDF (pymupdf) is required for pdf_ingest.py. "
                "Install it with: pip install pymupdf"
            ) from exc


def _rgb_tuple_to_hex(rgb: tuple[float, ...] | list[float] | None) -> str | None:
    if not rgb or len(rgb) < 3:
        return None
    r, g, b = (int(round(max(0.0, min(1.0, float(v))) * 255.0)) for v in rgb[:3])
    return f"#{r:02X}{g:02X}{b:02X}"


def _int_color_to_hex(c: int) -> str:
    r = (int(c) >> 16) & 0xFF
    g = (int(c) >> 8) & 0xFF
    b = int(c) & 0xFF
    return f"#{r:02X}{g:02X}{b:02X}"


def _parse_pdf_dashes(dashes_str: str | None) -> str:
    if not dashes_str:
        return "solid"
    nums = [float(x) for x in re.findall(r"[-+]?\d*\.?\d+", str(dashes_str))]
    return "dash" if any(n > 0 for n in nums) else "solid"


def _extract_shadings_info(doc, page, scale: float) -> list[dict[str, Any]]:
    """Best-effort extraction of PDF linear /Shading dictionaries (Type 2)."""
    shadings: list[dict[str, Any]] = []
    seen: set[int] = set()
    try:
        page_xref = page.xref
        if page_xref <= 0:
            return shadings
        page_obj = doc.xref_object(page_xref, compressed=False)
        res_refs = [int(m) for m in re.findall(r"/Resources\s+(\d+)\s+0\s+R", page_obj)]
        scan_objs = [page_obj]
        for rx in res_refs:
            try:
                scan_objs.append(doc.xref_object(rx, compressed=False))
            except Exception:
                pass
        sh_dict_refs: list[int] = []
        for txt in scan_objs:
            m = re.search(r"/Shading\s+(\d+)\s+0\s+R", txt)
            if m:
                sh_dict_refs.append(int(m.group(1)))
            inline = re.search(r"/Shading\s*<<([^>]+)>>", txt, re.S)
            if inline:
                for sm in re.finditer(r"/(\w+)\s+(\d+)\s+0\s+R", inline.group(1)):
                    sh_dict_refs.append(int(sm.group(2)))
        # Also scan shading xrefs referenced inside shading dictionaries
        expanded: list[int] = []
        for ref in sh_dict_refs:
            try:
                sobj = doc.xref_object(ref, compressed=False)
                if "/ShadingType" in sobj:
                    expanded.append(ref)
                else:
                    for sm in re.finditer(r"(\d+)\s+0\s+R", sobj):
                        expanded.append(int(sm.group(1)))
            except Exception:
                pass
        for sxref in expanded:
            if sxref in seen:
                continue
            seen.add(sxref)
            try:
                sobj = doc.xref_object(sxref, compressed=False)
            except Exception:
                continue
            m_type = re.search(r"/ShadingType\s+(\d+)", sobj)
            if not m_type:
                continue
            stype = int(m_type.group(1))
            m_coords = re.search(r"/Coords\s*\[([^\]]+)\]", sobj)
            coords = [float(x) for x in m_coords.group(1).split()] if m_coords else []
            # Attempt to extract C0/C1 endpoints for simple Type 2 axial shading
            c0 = re.findall(r"[-+]?\d*\.?\d+", m.group(1)) if (m := re.search(r"/C0\s*\[([^\]]+)\]", sobj)) else None
            c1 = re.findall(r"[-+]?\d*\.?\d+", m.group(1)) if (m := re.search(r"/C1\s*\[([^\]]+)\]", sobj)) else None
            entry: dict[str, Any] = {
                "xref": sxref,
                "shading_type": stype,
                "coords_pt": coords,
            }
            if c0 and len(c0) >= 3:
                entry["c0_hex"] = _rgb_tuple_to_hex([float(v) for v in c0[:3]])
            if c1 and len(c1) >= 3:
                entry["c1_hex"] = _rgb_tuple_to_hex([float(v) for v in c1[:3]])
            if len(coords) == 4:
                dx = coords[2] - coords[0]
                dy = coords[3] - coords[1]
                # PDF coords are y-up; image/PPTX linear angle is y-down CW
                entry["angle_deg_y_down"] = round(math.degrees(math.atan2(-dy, dx)), 2)
            shadings.append(entry)
    except Exception:
        return shadings
    return shadings


def _extract_rgba_sprite(doc, xref: int, smask_xref: int) -> Image.Image | None:
    """Combine a PDF image xref and optional grayscale SMask xref into a lossless RGBA PIL Image."""
    try:
        base_info = doc.extract_image(xref)
        if not base_info or not base_info.get("image"):
            return None
        rgb_im = Image.open(io.BytesIO(base_info["image"])).convert("RGBA")
        if smask_xref and smask_xref > 0:
            try:
                mask_info = doc.extract_image(smask_xref)
                if mask_info and mask_info.get("image"):
                    mask_im = Image.open(io.BytesIO(mask_info["image"])).convert("L")
                    if mask_im.size != rgb_im.size:
                        mask_im = mask_im.resize(rgb_im.size, Image.Resampling.LANCZOS)
                    rgb_im.putalpha(mask_im)
            except Exception:
                pass
        return rgb_im
    except Exception:
        return None


def _drawings_to_records(page, scale: float) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    for idx, d in enumerate(page.get_drawings()):
        rect = d.get("rect")
        if rect is None:
            continue
        bx0, by0, bx1, by1 = float(rect.x0) * scale, float(rect.y0) * scale, float(rect.x1) * scale, float(rect.y1) * scale
        bw, bh = max(0.0, bx1 - bx0), max(0.0, by1 - by0)
        items_out: list[list[Any]] = []
        for it in d.get("items", []):
            op = it[0]
            if op == "l":
                p1, p2 = it[1], it[2]
                items_out.append(["l", round(p1.x * scale, 2), round(p1.y * scale, 2), round(p2.x * scale, 2), round(p2.y * scale, 2)])
            elif op == "re":
                r = it[1]
                items_out.append(["re", round(r.x0 * scale, 2), round(r.y0 * scale, 2), round(r.width * scale, 2), round(r.height * scale, 2)])
            elif op == "c":
                p1, p2, p3, p4 = it[1], it[2], it[3], it[4]
                items_out.append([
                    "c",
                    round(p1.x * scale, 2), round(p1.y * scale, 2),
                    round(p2.x * scale, 2), round(p2.y * scale, 2),
                    round(p3.x * scale, 2), round(p3.y * scale, 2),
                    round(p4.x * scale, 2), round(p4.y * scale, 2),
                ])
            elif op == "qu":
                q = it[1]
                items_out.append([
                    "qu",
                    [round(q.ul.x * scale, 2), round(q.ul.y * scale, 2)],
                    [round(q.ur.x * scale, 2), round(q.ur.y * scale, 2)],
                    [round(q.lr.x * scale, 2), round(q.lr.y * scale, 2)],
                    [round(q.ll.x * scale, 2), round(q.ll.y * scale, 2)],
                ])
        stroke_hex = _rgb_tuple_to_hex(d.get("color"))
        stroke_w_px = float(d.get("width", 0.0) or 0.0) * scale
        pad_s = (stroke_w_px * 0.5) if (stroke_hex and stroke_w_px > 0) else 0.0
        records.append({
            "id": f"pdf_draw_{idx:04d}",
            "seqno": int(d.get("seqno", idx)),
            "bbox_px": [round(bx0, 2), round(by0, 2), round(bw, 2), round(bh, 2)],
            "bbox_outer_px": [
                round(bx0 - pad_s, 2),
                round(by0 - pad_s, 2),
                round(bw + 2.0 * pad_s, 2),
                round(bh + 2.0 * pad_s, 2),
            ],
            "fill": _rgb_tuple_to_hex(d.get("fill")),
            "fill_opacity": round(float(d.get("fill_opacity", 1.0) if d.get("fill_opacity") is not None else 1.0), 4),
            "stroke": stroke_hex,
            "stroke_opacity": round(float(d.get("stroke_opacity", 1.0) if d.get("stroke_opacity") is not None else 1.0), 4),
            "stroke_width_px": round(stroke_w_px, 3),
            "dash": _parse_pdf_dashes(d.get("dashes")),
            "close_path": bool(d.get("closePath", False)),
            "even_odd": bool(d.get("even_odd", False)),
            "items": items_out,
        })
    return records


def _texts_to_records(page, scale: float) -> list[dict[str, Any]]:
    tdict = page.get_text("dict")
    records: list[dict[str, Any]] = []
    lid = 0
    for block in tdict.get("blocks", []):
        if int(block.get("type", 0)) != 0:
            continue
        for line in block.get("lines", []):
            raw_spans = [s for s in line.get("spans", []) if str(s.get("text", "")) != ""]
            if not raw_spans:
                continue
            # Dominant size & baseline to detect sub/superscript runs
            sizes = [float(s.get("size", 10.0)) for s in raw_spans if str(s.get("text", "")).strip()]
            base_size = max(sizes) if sizes else 10.0
            normal_origins = [
                float(s["origin"][1])
                for s in raw_spans
                if str(s.get("text", "")).strip() and float(s.get("size", 10.0)) >= 0.85 * base_size
            ]
            base_y = float(np.median(normal_origins)) if normal_origins else float(raw_spans[0]["origin"][1])
            runs: list[dict[str, Any]] = []
            for s in raw_spans:
                txt = str(s.get("text", ""))
                font_name = str(s.get("font", "Arial"))
                flags = int(s.get("flags", 0))
                is_bold = bool(flags & 16) or ("bold" in font_name.lower())
                is_italic = bool(flags & 2) or ("italic" in font_name.lower()) or ("oblique" in font_name.lower())
                sz_pt = float(s.get("size", base_size))
                oy = float(s["origin"][1])
                script = "normal"
                if txt.strip() and sz_pt < 0.82 * base_size:
                    if oy > base_y + 0.08 * base_size:
                        script = "sub"
                    elif oy < base_y - 0.12 * base_size:
                        script = "sup"
                runs.append({
                    "text": txt,
                    "font_raw": font_name,
                    "font_size_px": round(sz_pt * scale, 2),
                    "color": _int_color_to_hex(int(s.get("color", 0))),
                    "bold": is_bold,
                    "italic": is_italic,
                    "script": script,
                    "origin_px": [round(float(s["origin"][0]) * scale, 2), round(oy * scale, 2)],
                    "bbox_px": [
                        round(float(s["bbox"][0]) * scale, 2),
                        round(float(s["bbox"][1]) * scale, 2),
                        round(float(s["bbox"][2] - s["bbox"][0]) * scale, 2),
                        round(float(s["bbox"][3] - s["bbox"][1]) * scale, 2),
                    ],
                })
            full_text = "".join(r["text"] for r in runs)
            if not full_text.strip():
                continue
            lb = line["bbox"]
            lid += 1
            records.append({
                "id": f"pdf_txt_{lid:03d}",
                "text": full_text,
                "bbox_px": [
                    round(float(lb[0]) * scale, 2),
                    round(float(lb[1]) * scale, 2),
                    round(float(lb[2] - lb[0]) * scale, 2),
                    round(float(lb[3] - lb[1]) * scale, 2),
                ],
                "base_font_size_px": round(base_size * scale, 2),
                "runs": runs,
            })
    return records


def ingest_pdf(
    pdf_path: Path,
    out_dir: Path,
    *,
    page_index: int = 0,
    render_dpi: int = 250,
) -> dict[str, Any]:
    """Ingest one PDF page into crisp reference PNG, native vectors, texts, and RGBA sprites."""
    fitz = _fitz()
    pdf_path = Path(pdf_path).resolve()
    out_dir = Path(out_dir).resolve()
    sprites_dir = out_dir / "sprites"
    out_dir.mkdir(parents=True, exist_ok=True)
    sprites_dir.mkdir(parents=True, exist_ok=True)

    doc = fitz.open(str(pdf_path))
    if page_index < 0 or page_index >= len(doc):
        raise IndexError(f"PDF page_index {page_index} out of range (pages={len(doc)})")
    page = doc[page_index]
    w_pt = float(page.rect.width)
    h_pt = float(page.rect.height)
    scale = float(render_dpi) / 72.0

    # 1. Full-page crisp reference render
    mat = fitz.Matrix(scale, scale)
    pix = page.get_pixmap(matrix=mat, alpha=False)
    render_png = out_dir / "page_render.png"
    pix.save(str(render_png))
    w_px, h_px = int(pix.width), int(pix.height)

    # 2. Native vector drawings + shadings
    drawings = _drawings_to_records(page, scale)
    shadings = _extract_shadings_info(doc, page, scale)

    # 3. Native selectable text spans
    texts = _texts_to_records(page, scale)

    # 4. Placed image XObjects -> lossless RGBA sprites
    xref_to_smask: dict[int, int] = {}
    for img_tuple in page.get_images(full=True):
        ixref = int(img_tuple[0])
        ismask = int(img_tuple[1])
        xref_to_smask[ixref] = ismask

    img_infos = page.get_image_info(xrefs=True)
    sprites: list[dict[str, Any]] = []
    cached_files: dict[tuple[int, int], Path] = {}
    sp_idx = 0
    for info in img_infos:
        xref = int(info.get("xref", 0) or 0)
        if xref <= 0:
            continue
        smask = int(xref_to_smask.get(xref, 0) or 0)
        key = (xref, smask)
        bbox = info.get("bbox")
        if not bbox or len(bbox) != 4:
            continue
        bx0, by0, bx1, by1 = (float(v) * scale for v in bbox)
        bw, bh = bx1 - bx0, by1 - by0
        if bw <= 0.5 or bh <= 0.5:
            continue

        if key in cached_files:
            sprite_path = cached_files[key]
            with Image.open(sprite_path) as im_chk:
                sw, sh = im_chk.size
                alpha_arr = np.asarray(im_chk.getchannel("A"), dtype=np.uint8)
                opaque_ratio = float((alpha_arr > 20).mean())
        else:
            rgba = _extract_rgba_sprite(doc, xref, smask)
            if rgba is None:
                continue
            sp_idx += 1
            sprite_path = sprites_dir / f"sprite_{sp_idx:02d}_xref{xref}.png"
            rgba.save(sprite_path, format="PNG")
            cached_files[key] = sprite_path
            sw, sh = rgba.size
            alpha_arr = np.asarray(rgba.getchannel("A"), dtype=np.uint8)
            opaque_ratio = float((alpha_arr > 20).mean())

        ys_op, xs_op = np.where(alpha_arr > 20)
        if len(xs_op) > 0 and sw > 0 and sh > 0:
            tx0, tx1 = int(xs_op.min()), int(xs_op.max()) + 1
            ty0, ty1 = int(ys_op.min()), int(ys_op.max()) + 1
            trimmed_bbox = [
                round(bx0 + (tx0 / sw) * bw, 2),
                round(by0 + (ty0 / sh) * bh, 2),
                round(((tx1 - tx0) / sw) * bw, 2),
                round(((ty1 - ty0) / sh) * bh, 2),
            ]
            opaque_fill_ratio = round(((tx1 - tx0) * (ty1 - ty0)) / float(sw * sh), 4)
        else:
            trimmed_bbox = [round(bx0, 2), round(by0, 2), round(bw, 2), round(bh, 2)]
            opaque_fill_ratio = 1.0

        sprites.append({
            "id": f"pdf_sprite_{len(sprites) + 1:02d}",
            "xref": xref,
            "smask_xref": smask,
            "file": str(sprite_path),
            "pixel_size": [int(sw), int(sh)],
            "bbox_px": [round(bx0, 2), round(by0, 2), round(bw, 2), round(bh, 2)],
            "trimmed_bbox_px": trimmed_bbox,
            "opaque_fill_ratio": opaque_fill_ratio,
            "has_transparency": bool(opaque_ratio < 0.995),
            "opaque_ratio": round(opaque_ratio, 4),
            "transform": [round(float(v), 5) for v in info.get("transform", (1, 0, 0, 1, 0, 0))],
        })

    # Seed layout boxes: large filled vector rects (>= 10% of page area)
    page_area = float(w_px * h_px)
    seed_boxes: list[dict[str, Any]] = []
    for d in drawings:
        bx, by, bw, bh = d["bbox_px"]
        area = bw * bh
        if 0.06 * page_area <= area <= 0.92 * page_area and (d["fill"] or len(d["items"]) >= 1):
            seed_boxes.append({"id": d["id"], "bbox_px": d["bbox_px"], "fill": d["fill"], "area_ratio": round(area / page_area, 4)})

    manifest: dict[str, Any] = {
        "schema_version": "1.0",
        "pdf_path": str(pdf_path),
        "page_index": int(page_index),
        "page_count": len(doc),
        "page_pt": {"width_pt": round(w_pt, 4), "height_pt": round(h_pt, 4)},
        "render_dpi": int(render_dpi),
        "scale_px_per_pt": round(scale, 6),
        "canvas": {"width_px": w_px, "height_px": h_px},
        "page_render_png": str(render_png),
        "summary": {
            "drawing_count": len(drawings),
            "shading_count": len(shadings),
            "text_line_count": len(texts),
            "sprite_placement_count": len(sprites),
            "unique_sprite_files": len(cached_files),
        },
        "shadings": shadings,
        "drawings": drawings,
        "texts": texts,
        "sprites": sprites,
        "seed_layout_boxes": seed_boxes,
    }
    doc.close()

    manifest_path = out_dir / "pdf_manifest.json"
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest


def render_pdf_crop(
    pdf_path: Path,
    bbox_px: list[float],
    *,
    page_index: int = 0,
    base_dpi: int = 250,
    crop_dpi: int = 450,
    out_png: Path,
) -> Path:
    """Render an arbitrary bbox directly from the PDF at high DPI (no raster upscaling blur)."""
    fitz = _fitz()
    pdf_path = Path(pdf_path).resolve()
    out_png = Path(out_png).resolve()
    out_png.parent.mkdir(parents=True, exist_ok=True)

    doc = fitz.open(str(pdf_path))
    page = doc[page_index]
    px_to_pt = 72.0 / float(base_dpi)
    x0, y0, bw, bh = [float(v) for v in bbox_px]
    clip = fitz.Rect(
        max(0.0, x0 * px_to_pt),
        max(0.0, y0 * px_to_pt),
        min(float(page.rect.width), (x0 + bw) * px_to_pt),
        min(float(page.rect.height), (y0 + bh) * px_to_pt),
    )
    zoom = float(crop_dpi) / 72.0
    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=clip, alpha=False)
    pix.save(str(out_png))
    doc.close()
    return out_png


def main() -> int:
    parser = argparse.ArgumentParser(description="Ingest a PDF page into vectors, texts, RGBA sprites, and crisp PNG.")
    parser.add_argument("--pdf", required=True, type=Path)
    parser.add_argument("--out-dir", required=True, type=Path)
    parser.add_argument("--page", type=int, default=0)
    parser.add_argument("--dpi", type=int, default=250)
    args = parser.parse_args()

    manifest = ingest_pdf(args.pdf, args.out_dir, page_index=args.page, render_dpi=args.dpi)
    print(json.dumps({"ok": True, "manifest": str((args.out_dir / "pdf_manifest.json").resolve()), **manifest["summary"], "canvas": manifest["canvas"]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
