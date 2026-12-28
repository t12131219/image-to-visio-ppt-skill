#!/usr/bin/env python3
"""Overlap-aware IR stitcher: deduplicates shapes/text and fuses cross-partition connectors."""

from __future__ import annotations

import argparse
import copy
import json
import math
from pathlib import Path
import re
from typing import Any


def _bbox_iou(a: list[float], b: list[float]) -> float:
    ax1, ay1, aw, ah = [float(v) for v in a]
    bx1, by1, bw, bh = [float(v) for v in b]
    ix1, iy1 = max(ax1, bx1), max(ay1, by1)
    ix2, iy2 = min(ax1 + aw, bx1 + bw), min(ay1 + ah, by1 + bh)
    iw, ih = max(0.0, ix2 - ix1), max(0.0, iy2 - iy1)
    inter = iw * ih
    if inter <= 0.0:
        return 0.0
    union = aw * ah + bw * bh - inter
    return float(inter / max(union, 1e-6))


def _bbox_center(b: list[float]) -> tuple[float, float]:
    return float(b[0]) + float(b[2]) * 0.5, float(b[1]) + float(b[3]) * 0.5


def _hex_to_rgb(hex_color: str | None) -> tuple[int, int, int] | None:
    if not hex_color or not isinstance(hex_color, str):
        return None
    s = hex_color.strip().lstrip("#")
    if len(s) != 6:
        return None
    try:
        return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    except ValueError:
        return None


def _norm_text(s: str) -> str:
    return re.sub(r"\s+", "", str(s or "")).lower()


def _text_runs_str(t_item: dict) -> str:
    return "".join(str(r.get("text", "")) for r in (t_item.get("runs") or []))


def _interior_margin(bbox: list[float], tile_meta: dict) -> float:
    """Minimum distance from element bbox to any clipped (interior) edge of its source tile."""
    tb = tile_meta.get("bbox")
    if not tb or len(tb) != 4:
        return 1e6
    clipped = tile_meta.get("clipped_edges") or {}
    tx0, ty0, tw, th = [float(v) for v in tb]
    tx1, ty1 = tx0 + tw, ty0 + th
    bx0, by0, bw, bh = [float(v) for v in bbox]
    bx1, by1 = bx0 + bw, by0 + bh
    dists: list[float] = []
    if clipped.get("left"):
        dists.append(bx0 - tx0)
    if clipped.get("right"):
        dists.append(tx1 - bx1)
    if clipped.get("top"):
        dists.append(by0 - ty0)
    if clipped.get("bottom"):
        dists.append(ty1 - by1)
    return min(dists) if dists else 1e6


def _offset_element(el: dict, dx: float, dy: float) -> dict:
    out = copy.deepcopy(el)
    if abs(dx) < 1e-6 and abs(dy) < 1e-6:
        return out
    if out.get("bbox") and len(out["bbox"]) == 4:
        out["bbox"] = [out["bbox"][0] + dx, out["bbox"][1] + dy, out["bbox"][2], out["bbox"][3]]
    if out.get("waypoints"):
        out["waypoints"] = [[float(p[0]) + dx, float(p[1]) + dy] for p in out["waypoints"]]
    if out.get("control_points"):
        out["control_points"] = [[float(p[0]) + dx, float(p[1]) + dy] for p in out["control_points"]]
    if out.get("points"):
        out["points"] = [[float(p[0]) + dx, float(p[1]) + dy] for p in out["points"]]
    if out.get("subpaths"):
        for sp in out["subpaths"]:
            for pt in sp.get("points", []):
                for k in ("a", "l", "r"):
                    if k in pt:
                        pt[k] = [float(pt[k][0]) + dx, float(pt[k][1]) + dy]
    if out.get("cells"):
        for cell in out["cells"]:
            if cell.get("bbox") and len(cell["bbox"]) == 4:
                cell["bbox"] = [cell["bbox"][0] + dx, cell["bbox"][1] + dy, cell["bbox"][2], cell["bbox"][3]]
    return out


def _offset_text(t: dict, dx: float, dy: float) -> dict:
    out = copy.deepcopy(t)
    if abs(dx) < 1e-6 and abs(dy) < 1e-6:
        return out
    if out.get("source_bbox") and len(out["source_bbox"]) == 4:
        sb = out["source_bbox"]
        out["source_bbox"] = [sb[0] + dx, sb[1] + dy, sb[2], sb[3]]
    anc = out.get("anchor") or {}
    if "x" in anc and "y" in anc:
        anc["x"] = float(anc["x"]) + dx
        anc["y"] = float(anc["y"]) + dy
    return out


def _element_bbox(el: dict) -> list[float] | None:
    if el.get("bbox") and len(el["bbox"]) == 4:
        return [float(v) for v in el["bbox"]]
    if el.get("subpaths"):
        xs, ys = [], []
        for sp in el["subpaths"]:
            for pt in sp.get("points", []):
                if "a" in pt:
                    xs.append(float(pt["a"][0]))
                    ys.append(float(pt["a"][1]))
        if xs and ys:
            return [min(xs), min(ys), max(1.0, max(xs) - min(xs)), max(1.0, max(ys) - min(ys))]
    return None


def _pt_in_bbox(pt: tuple[float, float], bbox: list[float], pad: float = 16.0) -> bool:
    bx, by, bw, bh = [float(v) for v in bbox]
    return (bx - pad) <= pt[0] <= (bx + bw + pad) and (by - pad) <= pt[1] <= (by + bh + pad)


def _overlap_box(a: list[float], b: list[float]) -> list[float] | None:
    ax1, ay1, aw, ah = [float(v) for v in a]
    bx1, by1, bw, bh = [float(v) for v in b]
    ix1, iy1 = max(ax1, bx1), max(ay1, by1)
    ix2, iy2 = min(ax1 + aw, bx1 + bw), min(ay1 + ah, by1 + bh)
    if ix2 <= ix1 or iy2 <= iy1:
        return None
    return [ix1, iy1, ix2 - ix1, iy2 - iy1]


def _styles_compatible(s1: dict, s2: dict) -> bool:
    if str(s1.get("dash", "solid")).lower() != str(s2.get("dash", "solid")).lower():
        return False
    c1 = _hex_to_rgb(s1.get("stroke") or "#000000")
    c2 = _hex_to_rgb(s2.get("stroke") or "#000000")
    if c1 and c2:
        dist = math.sqrt(sum((a - b) ** 2 for a, b in zip(c1, c2)))
        if dist > 40.0:
            return False
    return True


def _collinear_overlap(
    p1: tuple[float, float],
    p2: tuple[float, float],
    q1: tuple[float, float],
    q2: tuple[float, float],
    perp_tol: float = 10.0,
) -> bool:
    dx1, dy1 = p2[0] - p1[0], p2[1] - p1[1]
    dx2, dy2 = q2[0] - q1[0], q2[1] - q1[1]
    len1 = math.hypot(dx1, dy1)
    len2 = math.hypot(dx2, dy2)
    if len1 < 1e-3 or len2 < 1e-3:
        return False
    ux1, uy1 = dx1 / len1, dy1 / len1
    ux2, uy2 = dx2 / len2, dy2 / len2
    # Must point roughly the same direction (dot > 0.94)
    if (ux1 * ux2 + uy1 * uy2) < 0.94:
        return False
    # Check perpendicular distance of q1 from line (p1, p2)
    perp = abs((q1[0] - p1[0]) * (-uy1) + (q1[1] - p1[1]) * ux1)
    if perp > perp_tol:
        return False
    # Check overlapping or near-adjacent projection along u1
    proj_q1 = (q1[0] - p1[0]) * ux1 + (q1[1] - p1[1]) * uy1
    proj_q2 = (q2[0] - p1[0]) * ux1 + (q2[1] - p1[1]) * uy1
    return max(0.0, proj_q1) <= min(len1, proj_q2) + 22.0


def _dedup_waypoints(pts: list[list[float]], tol: float = 3.0) -> list[list[float]]:
    out: list[list[float]] = []
    for p in pts:
        fp = [round(float(p[0]), 2), round(float(p[1]), 2)]
        if not out or math.hypot(fp[0] - out[-1][0], fp[1] - out[-1][1]) > tol:
            out.append(fp)
    return out


def stitch_tiles_ir(
    tile_pairs: list[tuple[dict, dict, dict]],
    canvas_w: int,
    canvas_h: int,
) -> tuple[dict, dict, dict]:
    """Stitch per-tile (tile_meta, tile_ir, tile_tm) tuples into one clean global IR + text manifest."""
    kept_shapes: list[tuple[dict, float, str]] = []  # (element, interior_margin, tile_id)
    id_remap: dict[str, str] = {}
    raw_connectors: list[tuple[dict, dict, str]] = []  # (element, tile_meta, tile_id)
    raw_texts: list[tuple[dict, dict, str]] = []  # (text_item, tile_meta, tile_id)

    shapes_in = 0
    shapes_deduped = 0
    texts_in = 0
    texts_deduped = 0
    conns_in = 0
    conns_deduped = 0
    conns_fused = 0
    modes_seen: set[str] = set()

    for tile_meta, tile_ir, tile_tm in tile_pairs:
        tid = str(tile_meta.get("id", "tile"))
        modes_seen.add(str(tile_ir.get("mode", "semantic")))
        tb = tile_meta.get("bbox") or [0, 0, canvas_w, canvas_h]
        is_local = str(tile_ir.get("coordinate_space", "global")).lower() == "tile_local"
        dx, dy = (float(tb[0]), float(tb[1])) if is_local else (0.0, 0.0)

        for raw_el in tile_ir.get("elements", []):
            el = _offset_element(raw_el, dx, dy)
            kind = el.get("kind", "shape")
            if kind == "connector":
                conns_in += 1
                raw_connectors.append((el, tile_meta, tid))
                continue

            shapes_in += 1
            bbox = _element_bbox(el)
            margin = _interior_margin(bbox, tile_meta) if bbox else 0.0
            merged_into: int | None = None
            if bbox is not None:
                for idx, (ke, k_margin, k_tid) in enumerate(kept_shapes):
                    if k_tid == tid:
                        continue  # Never dedup distinct shapes drawn intentionally inside the same tile
                    if ke.get("kind") != kind:
                        continue
                    if kind == "shape" and ke.get("shape_type") != el.get("shape_type"):
                        continue
                    kb = _element_bbox(ke)
                    if kb is None:
                        continue
                    iou = _bbox_iou(bbox, kb)
                    cx1, cy1 = _bbox_center(bbox)
                    cx2, cy2 = _bbox_center(kb)
                    size_sim = (
                        abs(bbox[2] - kb[2]) <= max(bbox[2], kb[2], 1.0) * 0.25
                        and abs(bbox[3] - kb[3]) <= max(bbox[3], kb[3], 1.0) * 0.25
                    )
                    if iou >= 0.60 or (math.hypot(cx1 - cx2, cy1 - cy2) <= 12.0 and size_sim):
                        merged_into = idx
                        break

            if merged_into is not None:
                ke, k_margin, _k_tid = kept_shapes[merged_into]
                shapes_deduped += 1
                if margin > k_margin:
                    # Prefer copy further from any clipped tile border
                    old_id = str(ke["id"])
                    new_id = str(el["id"])
                    id_remap[old_id] = new_id
                    if el.get("text_ref") is None and ke.get("text_ref") is not None:
                        el["text_ref"] = ke["text_ref"]
                    kept_shapes[merged_into] = (el, margin, tid)
                else:
                    id_remap[str(el["id"])] = str(ke["id"])
                    if ke.get("text_ref") is None and el.get("text_ref") is not None:
                        ke["text_ref"] = el["text_ref"]
            else:
                kept_shapes.append((el, margin, tid))

        tm_is_local = str((tile_tm or {}).get("coordinate_space", tile_ir.get("coordinate_space", "global"))).lower() == "tile_local"
        tdx, tdy = (float(tb[0]), float(tb[1])) if tm_is_local else (0.0, 0.0)
        for raw_t in (tile_tm or {}).get("text_elements", []):
            texts_in += 1
            raw_texts.append((_offset_text(raw_t, tdx, tdy), tile_meta, tid))

    # Deduplicate text elements (after remapping shape_id references)
    kept_texts: list[tuple[dict, float, str]] = []
    bound_shape_ids: dict[str, int] = {}
    for t_item, tile_meta, tid in raw_texts:
        binding = t_item.get("binding") or {}
        if binding.get("shape_id") and str(binding["shape_id"]) in id_remap:
            binding["shape_id"] = id_remap[str(binding["shape_id"])]
            t_item["binding"] = binding
        sb = t_item.get("source_bbox")
        margin = _interior_margin(sb, tile_meta) if (sb and len(sb) == 4) else 0.0

        if binding.get("mode") == "shape_interior" and binding.get("shape_id"):
            sid = str(binding["shape_id"])
            if sid in bound_shape_ids:
                kidx = bound_shape_ids[sid]
                kt, k_margin, _ktid = kept_texts[kidx]
                texts_deduped += 1
                if margin > k_margin or (margin == k_margin and len(_text_runs_str(t_item)) > len(_text_runs_str(kt))):
                    kept_texts[kidx] = (t_item, margin, tid)
                continue
            bound_shape_ids[sid] = len(kept_texts)
            kept_texts.append((t_item, margin, tid))
            continue

        # Standalone text dedup across different tiles
        nt = _norm_text(_text_runs_str(t_item))
        dup_idx: int | None = None
        if sb and len(sb) == 4:
            cx1, cy1 = _bbox_center(sb)
            for idx, (kt, _km, k_tid) in enumerate(kept_texts):
                if k_tid == tid:
                    continue
                ksb = kt.get("source_bbox")
                if not ksb or len(ksb) != 4:
                    continue
                knt = _norm_text(_text_runs_str(kt))
                if not nt or not knt:
                    continue
                text_match = (nt == knt) or (nt in knt) or (knt in nt)
                if not text_match:
                    continue
                iou = _bbox_iou(sb, ksb)
                cx2, cy2 = _bbox_center(ksb)
                if iou >= 0.50 or math.hypot(cx1 - cx2, cy1 - cy2) <= 16.0:
                    dup_idx = idx
                    break
        if dup_idx is not None:
            kt, k_margin, _k_tid = kept_texts[dup_idx]
            texts_deduped += 1
            if (margin > k_margin) or (abs(margin - k_margin) < 2.0 and len(_text_runs_str(t_item)) > len(_text_runs_str(kt))):
                kept_texts[dup_idx] = (t_item, margin, tid)
        else:
            kept_texts.append((t_item, margin, tid))

    # Remap connector endpoints & deduplicate exact duplicate connectors
    remapped_conns: list[tuple[dict, dict, str]] = []
    for c_el, t_meta, tid in raw_connectors:
        for side in ("source", "target"):
            end = c_el.get(side)
            if isinstance(end, dict) and end.get("shape_id") and str(end["shape_id"]) in id_remap:
                end["shape_id"] = id_remap[str(end["shape_id"])]
        wps = c_el.get("waypoints") or []
        dup = False
        if len(wps) >= 2:
            p_start = (float(wps[0][0]), float(wps[0][1]))
            p_end = (float(wps[-1][0]), float(wps[-1][1]))
            for kc, _km, k_tid in remapped_conns:
                if k_tid == tid:
                    continue
                kwps = kc.get("waypoints") or []
                if len(kwps) < 2:
                    continue
                ks = (float(kwps[0][0]), float(kwps[0][1]))
                ke = (float(kwps[-1][0]), float(kwps[-1][1]))
                if (
                    math.hypot(p_start[0] - ks[0], p_start[1] - ks[1]) <= 14.0
                    and math.hypot(p_end[0] - ke[0], p_end[1] - ke[1]) <= 14.0
                    and _styles_compatible(c_el.get("style") or {}, kc.get("style") or {})
                ):
                    dup = True
                    conns_deduped += 1
                    break
        if not dup:
            remapped_conns.append((c_el, t_meta, tid))

    # Fuse cross-partition half-connectors whose severed ends meet in the shared overlap zone
    used = [False] * len(remapped_conns)
    final_conns: list[dict] = []
    for i in range(len(remapped_conns)):
        if used[i]:
            continue
        c1, tm1, tid1 = remapped_conns[i]
        cur = copy.deepcopy(c1)
        cur_tm = tm1
        cur_tiles = {tid1}
        used[i] = True

        changed = True
        while changed:
            changed = False
            w1 = cur.get("waypoints") or []
            if len(w1) < 2:
                break
            c1_end = (float(w1[-1][0]), float(w1[-1][1]))
            c1_prev = (float(w1[-2][0]), float(w1[-2][1]))
            c1_no_tgt = not (isinstance(cur.get("target"), dict) and cur["target"].get("shape_id"))

            for j in range(len(remapped_conns)):
                if used[j]:
                    continue
                c2, tm2, tid2 = remapped_conns[j]
                if tid2 in cur_tiles:
                    continue
                w2 = c2.get("waypoints") or []
                if len(w2) < 2:
                    continue
                ov = _overlap_box(cur_tm.get("bbox") or [0, 0, canvas_w, canvas_h], tm2.get("bbox") or [0, 0, canvas_w, canvas_h])
                if ov is None:
                    continue
                if not _styles_compatible(cur.get("style") or {}, c2.get("style") or {}):
                    continue
                c2_start = (float(w2[0][0]), float(w2[0][1]))
                c2_next = (float(w2[1][0]), float(w2[1][1]))
                c2_no_src = not (isinstance(c2.get("source"), dict) and c2["source"].get("shape_id"))
                if not (c1_no_tgt and c2_no_src):
                    continue
                if not (_pt_in_bbox(c1_end, ov) and _pt_in_bbox(c2_start, ov)):
                    continue
                ep_dist = math.hypot(c1_end[0] - c2_start[0], c1_end[1] - c2_start[1])
                if ep_dist <= 22.0 or _collinear_overlap(c1_prev, c1_end, c2_start, c2_next):
                    fused_wps = _dedup_waypoints(list(w1) + list(w2), tol=3.0)
                    cur["waypoints"] = fused_wps
                    if isinstance(c2.get("target"), dict) and c2["target"].get("shape_id"):
                        cur["target"] = copy.deepcopy(c2["target"])
                    st = cur.setdefault("style", {})
                    st2 = c2.get("style") or {}
                    if st2.get("end_arrow") and not st.get("end_arrow"):
                        st["end_arrow"] = st2["end_arrow"]
                    if cur.get("routing") == "orthogonal" or c2.get("routing") == "orthogonal":
                        cur["routing"] = "orthogonal"
                    cur_tiles.add(tid2)
                    used[j] = True
                    conns_fused += 1
                    changed = True
                    break

        final_conns.append(cur)

    # Ensure unique shape IDs across surviving elements
    seen_ids: set[str] = set()
    final_elements: list[dict] = []
    for el, _m, _tid in kept_shapes:
        eid = str(el["id"])
        if eid in seen_ids:
            suffix = 2
            while f"{eid}_{suffix}" in seen_ids:
                suffix += 1
            new_eid = f"{eid}_{suffix}"
            el["id"] = new_eid
            eid = new_eid
        seen_ids.add(eid)
        final_elements.append(el)

    for c_el in final_conns:
        cid = str(c_el["id"])
        if cid in seen_ids:
            suffix = 2
            while f"{cid}_{suffix}" in seen_ids:
                suffix += 1
            c_el["id"] = f"{cid}_{suffix}"
            cid = c_el["id"]
        seen_ids.add(cid)
        final_elements.append(c_el)

    # Make sure text IDs are unique too
    seen_tids: set[str] = set()
    final_texts: list[dict] = []
    for t_item, _m, _tid in kept_texts:
        tid_s = str(t_item["id"])
        if tid_s in seen_tids:
            suffix = 2
            while f"{tid_s}_{suffix}" in seen_tids:
                suffix += 1
            t_item["id"] = f"{tid_s}_{suffix}"
            tid_s = t_item["id"]
        seen_tids.add(tid_s)
        final_texts.append(t_item)

    merged_mode = "hybrid" if ("hybrid" in modes_seen or ("semantic" in modes_seen and "trace" in modes_seen)) else ("semantic" if "semantic" in modes_seen else "trace")
    merged_ir = {
        "schema_version": "1.0",
        "mode": merged_mode,
        "canvas": {"width_px": int(canvas_w), "height_px": int(canvas_h)},
        "elements": final_elements,
    }
    merged_tm = {
        "schema_version": "2.0",
        "source_canvas": {"width": int(canvas_w), "height": int(canvas_h)},
        "text_elements": final_texts,
    }
    report = {
        "ok": True,
        "tile_count": len(tile_pairs),
        "merged_mode": merged_mode,
        "shapes_in": shapes_in,
        "shapes_deduped": shapes_deduped,
        "shapes_out": len(kept_shapes),
        "connectors_in": conns_in,
        "connectors_deduped": conns_deduped,
        "connectors_fused": conns_fused,
        "connectors_out": len(final_conns),
        "texts_in": texts_in,
        "texts_deduped": texts_deduped,
        "texts_out": len(final_texts),
        "id_remap_count": len(id_remap),
        "id_remap": id_remap,
    }
    return merged_ir, merged_tm, report


def main() -> int:
    parser = argparse.ArgumentParser(description="Stitch overlapping per-tile IR/text manifests into one global IR.")
    parser.add_argument("--manifest", required=True, type=Path, help="tiles_manifest.json from partition_diagram.py")
    parser.add_argument("--tile-dir", required=True, type=Path, help="Directory holding tile_XX_ir.json & tile_XX_tm.json")
    parser.add_argument("--out-ir", required=True, type=Path)
    parser.add_argument("--out-manifest", required=True, type=Path)
    parser.add_argument("--out-report", type=Path)
    args = parser.parse_args()

    tmf = json.loads(args.manifest.read_text(encoding="utf-8-sig"))
    cw = int(tmf["canvas"]["width_px"])
    ch = int(tmf["canvas"]["height_px"])

    tile_pairs: list[tuple[dict, dict, dict]] = []
    for tile in tmf.get("tiles", []):
        tid = tile["id"]
        ir_path = args.tile_dir / f"{tid}_ir.json"
        tm_path = args.tile_dir / f"{tid}_tm.json"
        if not ir_path.exists():
            continue
        t_ir = json.loads(ir_path.read_text(encoding="utf-8-sig"))
        t_tm = json.loads(tm_path.read_text(encoding="utf-8-sig")) if tm_path.exists() else {"schema_version": "2.0", "source_canvas": {"width": cw, "height": ch}, "text_elements": []}
        tile_pairs.append((tile, t_ir, t_tm))

    merged_ir, merged_tm, report = stitch_tiles_ir(tile_pairs, cw, ch)
    args.out_ir.parent.mkdir(parents=True, exist_ok=True)
    args.out_ir.write_text(json.dumps(merged_ir, ensure_ascii=False, indent=2), encoding="utf-8")
    args.out_manifest.parent.mkdir(parents=True, exist_ok=True)
    args.out_manifest.write_text(json.dumps(merged_tm, ensure_ascii=False, indent=2), encoding="utf-8")
    if args.out_report:
        args.out_report.parent.mkdir(parents=True, exist_ok=True)
        args.out_report.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
