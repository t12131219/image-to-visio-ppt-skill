---
name: visio-forge
description: >-
  Reconstruct PNG/JPG/WebP scientific figures, architecture diagrams, flowcharts,
  dense evolution timelines, and illustrations into editable Microsoft Visio (.vsdx)
  and/or PowerPoint (.pptx) files. Use when the user asks to convert an image to
  Visio (.vsdx), PowerPoint (.pptx), or both, or edit/verify generated diagrams.
---

# visio-forge (VisioForge · VSDX & PPTX)

Local-first, Agent-led pipeline for turning raster images into verified, editable Microsoft Visio (`.vsdx`) and/or PowerPoint (`.pptx`) diagrams from a single shared IR.

## Output Formats & Slide Presets

- **Format (`--format vsdx | pptx | both`)**:
  - Mentions Visio / `.vsdx` → `vsdx`
  - Mentions PPT / PowerPoint / `.pptx` → `pptx`
  - Mentions both → `both` (1 shared modeling pass, 2 compiled targets + cross-format parity check)
  - Unspecified → ask once briefly (`Visio (.vsdx)、PowerPoint (.pptx)，还是两者都要？默认 Visio`); explicit `$visio-forge` defaults to `vsdx`.
- **PPTX Slide Preset (`--slide-preset`)**:
  - **`auto_standard` (default)**: landscape (`w >= h`) → `16:9` (`13.333 × 7.5 in`), portrait (`h > w`) → `A4` portrait (`8.268 × 11.693 in`), centered with `0.3 in` safe margin.
  - Overrides: `match_image` (long edge `10.0 in`, zero margin), `16x9`, `a4_portrait`, `4x3`.
- **PPTX Table Flag**: `table_grid` defaults to grouped native `<p:sp>` cells (`<p:grpSp>`); pass `--native-ppt-table` for regular `<a:tbl>` data tables.

## Quality Profiles

- **`fidelity_first` (default)**: Prioritize 1:1 visual alignment and SSIM.
  - Visio: lock dense connector waypoints (`ConFixedCode=2`), route complex equations/effects via [scripts/office_aux_bridge.py](./scripts/office_aux_bridge.py) (EMF tagged `office_aux_vector`).
  - PPTX: lock `> 4`-waypoint bundles as `<a:custGeom>` open polylines, prefer native editable OMML (`<a14:m><m:oMathPara>`) extracted from Word `BuildUp()` with EMF fallback.
- **`editability_first` (optional)**: Prioritize maximum native editability (`ConFixedCode=1` dynamic orthogonal rerouting in Visio; `<p:cxnSp>` glued connectors + native editable text/OMML in PPTX).

## Routing Modes (100% Shared Upstream)

1. **`semantic`**: Architecture diagrams, flowcharts, tables, UML sequence diagrams, and dense evolution timelines. Skip pixel text removal; emit native shapes, 1D connectors, and rich text directly.
2. **`hybrid`**: Algorithm mechanism plots with axes, labels, tables, plus smooth curves/error ribbons. Structure and text stay native; irregular curve ROIs go through local vectorization.
3. **`trace`**: Bio/medical illustrations, 3D gradients, and irregular artwork. Use text removal + local `vtracer` (free default) or optional paid cloud API adapter (explicit user opt-in only).

### Dual-Layer Auto-Routing & Proofreading Contract

1. Always run [scripts/probe_image.py](./scripts/probe_image.py) first and follow `recommended_route` (`semantic`, `hybrid` using `hybrid_rois`, or `trace`). Never downgrade `semantic`/`hybrid` block or architecture diagrams to raw `trace`.
2. Always visually proofread `text-manifest.json` against the source image before compiling: fix OCR spacing, math/Greek symbols, subscripts/superscripts (use real `script="sub"`/`"sup"` runs — never raw `_` underscores), and ensure legible text contrast.
3. Automatically escalate `trace` → `hybrid`/`semantic` if L4 visual checks or preview inspection reveal garbled OCR text, box blotches, or blurry traced primitives.
4. **Never blindly re-compile stale test fixtures for user delivery** without running L4 visual diff (checking `l4_warnings`: `LOW_SSIM`, `LOW_EDGE_F1`, `HIGH_DELTA_E`) and inspecting `render_micro_qa_cards` for missing labels, collapsed arcs, wrapping, or collisions.
5. **General compiler guarantees**:
   - Curved arch connectors (`routing="curved"` with 2 `control_points`) work identically for **horizontal (`ch == 0`), vertical (`cw == 0`), and diagonal** paths in both Visio and PowerPoint.
   - Math operator glyphs (`≤≥≈≠⊥⌈⌉⌊⌋⊕⊖⊗∈∉⊂⊃∪∩∞√∑∏∫∂∇✓✗✕`) and combining accents (`\u0302`–`\u0305`, e.g., `x̂`, `v̂`) auto-split to `Cambria Math` runs during `normalize_ir.py` (100% native editable text, zero wide CJK fallback).
   - Single-line standalone labels compute per-run padded width with anti-wrap protection (`wrap="none"` in PPTX; `safety_margin=1.22` + short-label padding in Visio).
   - `normalize_ir.py` automatically warns on `RAW_UNDERSCORE_SUBSCRIPT`, `TEXT_CONNECTOR_COLLISION`, and `CONNECTOR_CONTAINER_TRUNCATION`.
   - Non-CJK text runs automatically set `LangID="1033"` + `AsianFont` in Visio (and `lang="en-US"` in PPTX) so Greek letters (`ε, δ, Δ, τ`), primes (`′`), `±`, `−`, and math brackets (`⌈ ⌉`) never fall back to wide CJK SimSun.
   - `short_dash` / `fine_dash` map consistently to Visio `LinePattern=10` and PPTX `sysDash` for crisp high-density dashed frames and arrows.

## Perception Anchoring, Quantitative Plots & Visual Style Calibration

- **CV Measurement ([scripts/measure_primitives.py](./scripts/measure_primitives.py))**:
  - `detect_structural_lines_and_frames(...)`: detects panel dividers and closed frames directly from source pixels (never omit vertical/horizontal separators).
  - `trace_curve_roi_centerline(...)`: extracts true curve centerlines from plot ROIs instead of hand-coding approximate `sin()` waves.
  - `measure_text_span_highlight_bbox(...)`: computes exact `fontTools` advance-width highlight boxes for substrings inside text runs.
- **Quantitative Plot Mapping ([scripts/compose_primitives.py](./scripts/compose_primitives.py))**:
  - Use `PlotFrame(bbox, x_domain, y_domain)` so bars, scatter points, residual stems, and ticks align mathematically to the same axis scale.
- **Pre-Compile Style Calibration ([scripts/calibrate_visual_style.py](./scripts/calibrate_visual_style.py))**:
  - Parallel to `calibrate_text_scale.py`; supports `--dry-run`, sampling source fills, strokes, and dash density and updating only significant mismatches (`ΔE > 12`, skipping gradients, hatches, and translucent layers).

## Smart Gated Independent Visual Audit Loop

To eliminate author confirmation bias on complex or unseen figures:
- Whenever any `l4_warnings` trigger (`LOW_SSIM < 0.78`, `LOW_EDGE_F1 < 0.75`, `HIGH_DELTA_E > 8.0`, `WHITE_HOLES`, `OVERFILL`) or for publication-grade multi-panel figures, dispatch an **independent read-only Visual Auditor subagent** to inspect `Original + preview + qa_diff` at `high` resolution and emit `[严重]` / `[中度]` / `[轻微]` findings.
- Apply at most 2 targeted patch rounds until zero `[严重]` defects remain. Simple high-scoring figures skip this step automatically.

## User Progress Reporting

Emit at most one concise sentence per stage (no raw logs, paths, or internal stats unless asked):
1. `第 1 步，正在分析原图结构并提取文字。`
2. `第 2 步，正在重建图形、连线与矢量路径。`
3. `第 3 步，正在规范化并生成可编辑 {Visio / PPT / Visio 与 PPT} 文件。`
4. `第 4 步，正在预览核对并修正细节。`
5. `第 5 步，正在保存最终 {Visio / PPT / Visio 与 PPT} 文件。`

## PDF Vector & Transparent Sprite Input (v2)

When the user supplies a `.pdf` (pure vector or hybrid vector + transparent layered artwork):

1. Run [scripts/pdf_ingest.py](./scripts/pdf_ingest.py) (`--pdf`, `--out-dir`, `--dpi 250`) to extract:
   - `page_render.png` (crisp high-DPI reference render),
   - `drawings` (exact PDF vector paths, fills, strokes, dashes), `shadings` (linear gradients),
   - `texts` (100% exact selectable fonts, sizes, colors, and auto-tagged `sub`/`sup` runs — zero OCR errors!),
   - `sprites/sprite_XX.png` (lossless RGBA PNGs merged from PDF RGB + SMask with exact page placement bboxes).
2. Use `render_pdf_crop(...)` at `350–600 DPI` when inspecting dense labels or intricate geometry.

## Hierarchical Adaptive Partition → Agent Tree → Reusable Grouped Composition (v2)

For asymmetric or multi-panel figures (instead of blind uniform grids):

1. Run [scripts/partition_diagram.py](./scripts/partition_diagram.py) with `--propose-tree` (plus optional `--pdf-manifest`) to generate a recursive asymmetric BSP proposal (`layout_tree_proposal.json`) and annotated `tree_proposal_overview.png` (tolerating sparse bridge arrows and thin interior divider lines).
2. The Agent inspects `tree_proposal_overview.png`, refines it into a semantic `layout_tree.json` (`{id, label, bbox, strategy, children}`), and exports zoomed ruler tiles via `--layout-tree` (passing `--pdf` for crisp vector crop rendering).
3. Build **3-tier reusable grouped modules** using [scripts/compose_primitives.py](./scripts/compose_primitives.py):
   - **Tier 1 (Native)**: panels, gradients, banners, pills, block arrows, dividers, dashed connectors, and proofread/PDF-native text.
   - **Tier 2 (Boolean + Parametric Native Groups)**: assemble structured scientific components (`beaker`, `syringe`, `hydrogel_cube`, `phospholipid_bilayer`, `anp_cluster`, `polymer_network`, `digital_scale`, `colonic_crypt`) via `boolean_op` (`union/subtract/intersect/combine/fragment`) wrapped in named `kind: "group"` elements.
   - **Tier 3 (Watertight Cutout Sprite Vector Groups)**: convert ultra-detailed organic transparent RGBA sprites via `vectorize_rgba_sprite_to_group` (defaults to `hierarchical="cutout"` with `no_truncate=True`, upstream iterative path-budget tuning, alpha-silhouette overlap guard, `cv2.inpaint(INPAINT_TELEA)` glyph-stroke erasure, and Canny-gated `auto_detail=True` high-frequency scaling — zero corner slabs, zero puncture holes, zero white erase boxes, wrapped as one single-click draggable `group`).
   - Compilers emit native Visio `<Shape Type="Group">` and PowerPoint `<p:grpSp>` (zero raster bitmaps!), allowing users to select, copy, drag, ungroup, and reuse any module.

## Dual-Stage Micro-Zoom Inspection Loop ("放大" QA)

Full-page previews shrink 20–50 px defects (puncture holes, corner leaks, double rims, unrotated proteins, jagged micro-features) below human visibility. For every complex figure:

1. **Pre-Build Micro-Zoom**: call `export_micro_zoom_crops(...)` from `partition_diagram.py` (`crop_dpi=480` when a source `.pdf` is available, or LANCZOS upscale for raster) on intricate components to confirm exact geometry, tangency, stroke weights, and tilt angles *before* authoring IR groups.
2. **Post-Build Microscope QA Cards**: after compiling and rendering, call `render_micro_qa_cards(...)` to generate 3×–4× zoomed 3-panel cards (`Source | Rendered | 3x Amplified Diff`, sorted worst-SSIM-first) for the weakest modules (`top_k=6` or explicit `only_ids`). Visually inspect every card at `high` resolution and patch only real defects.

## Overlapping Partition → Zoomed Inspection → Stitch → Zoomed QA

For dense or multi-panel figures (automatically triggered when `text_count >= 25`, `edge_density >= 0.055`, extreme aspect ratio, or tiny text `< 16px`):

1. Run [scripts/partition_diagram.py](./scripts/partition_diagram.py) to split the image into overlapping zoomed tiles with **non-occluding outer global pixel coordinate rulers** (`structural_gutters` first, `overlapping_grid` fallback, `single_view` for simple figures).
2. Inspect every zoomed tile (`tile_XX.png`) and its global-coordinate anchor subset (`tile_XX_anchors.json`) before writing native `semantic`/`hybrid` geometry per tile (`tile_XX_ir.json`, `tile_XX_tm.json`). Do NOT rely on raw `trace` smudging for solid-fill blocks, arrows, or formulas.
3. Stitch overlapping tiles via [scripts/stitch_tiles_ir.py](./scripts/stitch_tiles_ir.py): deduplicates overlapping shapes/text (keeping the copy furthest from clipped tile edges) and fuses cross-partition connectors meeting in the shared overlap zone.
4. After compilation, call `render_zoomed_qa_tiles(...)` from `partition_diagram.py` to inspect side-by-side zoomed diff strips (`qa_tile_XX.png`, sorted worst SSIM first) and patch only the weak tiles via `apply_ir_patch.py`.

## Core Workflow

1. Run pre-analysis and anchor extraction (`rapidocr-onnxruntime` + `skimage`) to inspect exact dimensions, palette, text bounding boxes, and angles.
2. Author one shared `diagram-ir.json` (v1.0) and `text-manifest.json` (v2.0) directly in the active Agent (Codex / Antigravity).
3. Normalize IR with [scripts/normalize_ir.py](./scripts/normalize_ir.py): compound winding normalization, full multi-stop preservation (`full_stops` / `raw_cx` / `raw_cy` for PPTX + `<= 10`-stop `stops` for Visio), 6-decimal formatting, font check, and safe adjacent-duplicate culling.
4. **Two-stage text-scale calibration** with [scripts/calibrate_text_scale.py](./scripts/calibrate_text_scale.py):
   - Stage 1 (`--stage pre`): fit each text element's TrueType ink bbox 1:1 against the source image (preserving multi-run `sub`/`sup` ratios, capped safely inside `shape_interior` bounds).
   - Stage 2 (`--stage audit`): after compiling & rendering, audit real glyph ratios across both Visio and PPTX previews and trigger a `< 5s` `--text-only-rebuild` when any element falls outside `±8%`.
5. Compile target(s):
   - VSDX: [scripts/ir_to_vsdx.py](./scripts/ir_to_vsdx.py) on `resources/base_template.vsdx`.
   - PPTX: [scripts/ir_to_pptx.py](./scripts/ir_to_pptx.py) on `resources/base_template.pptx` (pure `lxml` + `zipfile`, zero `python-pptx`).
5. Verify silently: [scripts/verify_vsdx.py](./scripts/verify_vsdx.py) and/or [scripts/verify_pptx.py](./scripts/verify_pptx.py) (L2 static zero-bitmap/whitelist/XSD gate + L3 headless Office COM export + L4 visual diff metrics + cross-format parity when `both`). Never smuggle raster bitmaps to fake vector output.

## Self-Repair Loop (Max 2 Rounds)

1. Run verifier with `--diff-panel qa_diff_*.png` to capture L2 errors, L4 visual metrics (`white_hole_cells`, `overfill_cells`, `edge_f1`, `ssim`, `ink_recall`), and 3-panel diff PNG (`Source | Rendered | Diff`).
2. Patch only the failing elements or text entries via [scripts/apply_ir_patch.py](./scripts/apply_ir_patch.py) (RFC 6902 JSON Patch `add`/`replace`/`remove`).
3. For text-only repairs, pass `--text-only-rebuild --ir-cache <normalized-ir.json> --text-manifest <patched-tm.json>` to `ir_to_vsdx.py` and/or `ir_to_pptx.py` for `< 5s` rebuilds without re-normalizing geometry.

## Delivery

Deliver silently (headless `Visio.InvisibleApp` / `WithWindow=0` PowerPoint, zero focus stealing) into an isolated job directory:
- `final.vsdx` / `final.pptx` (optional `--open-visio` / `--open-ppt` only when requested)
- `preview_vsdx.png` (or `preview.png` for single VSDX) / `preview_pptx.png`
- `qa_diff_vsdx.png` / `qa_diff_pptx.png`
- Shared `text-manifest.json`, `diagram-ir.json`, and `qa_report.json`

## Key Scripts & References

- References: [references/diagram-ir-schema.md](./references/diagram-ir-schema.md), [references/text-manifest-v2.md](./references/text-manifest-v2.md), [references/pptx-mapping-rules.md](./references/pptx-mapping-rules.md).
- Shared: [scripts/pdf_ingest.py](./scripts/pdf_ingest.py), [scripts/compose_primitives.py](./scripts/compose_primitives.py), [scripts/probe_image.py](./scripts/probe_image.py), [scripts/extract_anchors.py](./scripts/extract_anchors.py), [scripts/partition_diagram.py](./scripts/partition_diagram.py), [scripts/stitch_tiles_ir.py](./scripts/stitch_tiles_ir.py), [scripts/calibrate_text_scale.py](./scripts/calibrate_text_scale.py), [scripts/measure_primitives.py](./scripts/measure_primitives.py), [scripts/remove_text_local.py](./scripts/remove_text_local.py), [scripts/vectorize.py](./scripts/vectorize.py), [scripts/apply_ir_patch.py](./scripts/apply_ir_patch.py), [scripts/merge_master_svg.py](./scripts/merge_master_svg.py), [scripts/com_utils.py](./scripts/com_utils.py), [scripts/normalize_ir.py](./scripts/normalize_ir.py), [scripts/office_aux_bridge.py](./scripts/office_aux_bridge.py).
- Visio: [scripts/export_visio_seed.py](./scripts/export_visio_seed.py), [scripts/ir_to_vsdx.py](./scripts/ir_to_vsdx.py), [scripts/render_vsdx_preview.py](./scripts/render_vsdx_preview.py), [scripts/verify_vsdx.py](./scripts/verify_vsdx.py).
- PowerPoint: [scripts/export_pptx_seed.py](./scripts/export_pptx_seed.py), [scripts/ir_to_pptx.py](./scripts/ir_to_pptx.py), [scripts/render_pptx_preview.py](./scripts/render_pptx_preview.py), [scripts/verify_pptx.py](./scripts/verify_pptx.py).
