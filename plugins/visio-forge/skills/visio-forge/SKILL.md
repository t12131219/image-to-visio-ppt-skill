---
name: visio-forge
description: >-
  Reconstruct PNG/JPG/WebP scientific figures, architecture diagrams, flowcharts,
  dense evolution timelines, and illustrations into editable Microsoft Visio (.vsdx)
  files. Use when the user asks to convert an image to Visio (.vsdx), reconstruct a
  diagram in Visio, or edit/verify a Visio diagram generated from an image.
---

# visio-forge (VisioForge)

Local-first, Agent-led pipeline for turning raster images into verified, editable Microsoft Visio (`.vsdx`) diagrams.

## Quality Profiles

- **`fidelity_first` (default)**: Prioritize 1:1 visual alignment and SSIM. Lock dense connector waypoints (`ConFixedCode=2`), preserve compound holes, and route complex equations or unsupported gradients/3D effects through [scripts/office_aux_bridge.py](./scripts/office_aux_bridge.py) (Word/PPT scalable vector EMF/SVG tagged `User.QA_Origin="office_aux_vector"`).
- **`editability_first` (optional)**: Prioritize maximum native editability. Keep all text/formulas as native Visio editable text boxes and enable dynamic orthogonal rerouting (`ConFixedCode=1`).

## Routing Modes

1. **`semantic`**: Architecture diagrams, flowcharts, tables, UML sequence diagrams, and dense evolution timelines. Skip pixel text removal; emit native shapes, 1D connectors, and rich text directly.
2. **`hybrid`**: Algorithm mechanism plots with axes, labels, tables, plus smooth curves/error ribbons. Structure and text stay native; irregular curve ROIs go through local vectorization.
3. **`trace`**: Bio/medical illustrations, 3D gradients, and irregular artwork. Use text removal + local `vtracer` (free default) or optional paid cloud API adapter (explicit user opt-in only).

## User Progress Reporting

Emit at most one concise sentence per stage (no raw logs, paths, or internal stats unless asked):
1. `第 1 步，正在分析原图结构并提取文字。`
2. `第 2 步，正在重建图形、连线与矢量路径。`
3. `第 3 步，正在规范化并生成可编辑 Visio 文件。`
4. `第 4 步，正在预览核对并修正细节。`
5. `第 5 步，正在保存最终 Visio 文件。`

## Core Workflow

1. Run pre-analysis and anchor extraction (`rapidocr-onnxruntime` + `skimage`) to inspect exact dimensions, palette, text bounding boxes, and angles.
2. Author `diagram-ir.json` (v1.0) and `text-manifest.json` (v2.0) directly in the active Agent (Codex / Antigravity).
3. Normalize IR with [scripts/normalize_ir.py](./scripts/normalize_ir.py): compound winding normalization, gradient clamping (`<= 10` stops), 6-decimal formatting (zero scientific notation), font check, and safe adjacent-duplicate culling.
4. Compile to `.vsdx` using [scripts/ir_to_vsdx.py](./scripts/ir_to_vsdx.py) on top of `resources/base_template.vsdx`. For text-only repairs, pass `--text-only-rebuild`.
5. Run [scripts/verify_vsdx.py](./scripts/verify_vsdx.py) (L2 static OPC/no-bitmap/whitelist gate + L3 headless Visio COM export + L4 visual diff metrics). Fix concrete defects via at most 2 targeted patch rounds. Never smuggle raster bitmaps to fake vector output.

## Self-Repair Loop (Max 2 Rounds)

1. Run [scripts/verify_vsdx.py](./scripts/verify_vsdx.py) with `--diff-panel qa_diff_panel.png` to capture L2 structural errors, L4 visual metrics (`white_hole_cells`, `overfill_cells`, `edge_f1`, `ssim`, `ink_recall`), and a 3-panel side-by-side diagnostic PNG (`Source | Rendered | Diff`).
2. Patch only the failing shapes or text entries using [scripts/apply_ir_patch.py](./scripts/apply_ir_patch.py) (`--target ... --patch ... --output ...`, RFC 6902 JSON Patch `add`/`replace`/`remove`).
3. For text-only repairs (missing labels, font tweaks, wording), run [scripts/ir_to_vsdx.py](./scripts/ir_to_vsdx.py) with `--text-only-rebuild --ir-cache <normalized-ir.json> --text-manifest <patched-tm.json> --output-vsdx final.vsdx` for `< 5s` rebuilds without re-normalizing geometry.

## Delivery

Deliver silently (headless `Visio.InvisibleApp`, do not steal focus) into an isolated job directory containing:
- `final.vsdx` (add `--open-visio` only when requested)
- `preview.png` (real Visio COM export)
- `text-manifest.json`, `diagram-ir.json`, and `qa_report.json`

## Key Scripts & References

- References: [references/diagram-ir-schema.md](./references/diagram-ir-schema.md), [references/text-manifest-v2.md](./references/text-manifest-v2.md).
- [scripts/probe_image.py](./scripts/probe_image.py) — Image metadata, dominant palette, and heuristic route recommendation.
- [scripts/extract_anchors.py](./scripts/extract_anchors.py) — Local `rapidocr-onnxruntime` text boxes/angles + geometric candidates.
- [scripts/measure_primitives.py](./scripts/measure_primitives.py) — Edge snapping and exact Hex color sampling.
- [scripts/remove_text_local.py](./scripts/remove_text_local.py) — Local glyph-level text removal (Otsu mask + median/biharmonic inpaint).
- [scripts/vectorize.py](./scripts/vectorize.py) — Pluggable local-first vectorization (`local_skimage_contours`, `local_vtracer`, `direct_svg`, optional `xiaomiao_api` plugin stub) and `--build-trace-ir`.
- [scripts/apply_ir_patch.py](./scripts/apply_ir_patch.py) — RFC 6902 JSON Patch updater for targeted repair rounds.
- [scripts/merge_master_svg.py](./scripts/merge_master_svg.py) — Render Hybrid IR + Text Manifest v2 to standalone Master SVG.
- [scripts/com_utils.py](./scripts/com_utils.py) — PID-bound leak-proof Office COM sessions (`Visio`, `PowerPoint`, `Word`).
- [scripts/export_visio_seed.py](./scripts/export_visio_seed.py) — Export Office16 `resources/base_template.vsdx` and probe authoritative XML.
- [scripts/normalize_ir.py](./scripts/normalize_ir.py) — Winding, gradient, precision, duplicate, and font normalization.
- [scripts/ir_to_vsdx.py](./scripts/ir_to_vsdx.py) — Native OOXML `.vsdx` compiler (`--profile`, `--text-only-rebuild`).
- [scripts/office_aux_bridge.py](./scripts/office_aux_bridge.py) — Word/PPT → Visio scalable vector equation/effect bridge.
- [scripts/render_vsdx_preview.py](./scripts/render_vsdx_preview.py) — Headless Visio COM DOM dump + PNG raster export.
- [scripts/verify_vsdx.py](./scripts/verify_vsdx.py) — L2 static gate + L3/L4 visual verification + 3-panel diff image.
