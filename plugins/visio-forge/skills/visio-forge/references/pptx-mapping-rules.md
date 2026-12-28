# PowerPoint (`.pptx`) DrawingML Mapping Rules (`ir_to_pptx.py`)

Pure `lxml` + `zipfile` compiler over Office16 seed `resources/base_template.pptx` (zero `python-pptx` dependency).

## 1. Slide Presets & Viewport Contract

- Units: `1 in = 914400 EMU`, `1 pt = 12700 EMU`, `rot = round(deg * 60000) % 21600000` (clockwise, matching IR).
- Default `--slide-preset auto_standard`:
  - Landscape (`w >= h`): `16:9` widescreen (`12192000 × 6858000 EMU`, `13.333 × 7.5 in`), `0.3 in` safe margin per side.
  - Portrait (`h > w`): `A4` portrait (`7560000 × 10692000 EMU`, `8.268 × 11.693 in`), `0.3 in` safe margin per side.
- Explicit overrides: `match_image` (long edge `10.0 in`, zero margin), `16x9`, `a4_portrait`, `4x3`.
- DfT metadata stored in `docProps/custom.xml`: `SourceWidthPx`, `SourceHeightPx`, `ScalePxPerInch`, `TextManifestSha256`, `QA_RouteMode`, `QA_Profile`, `SlidePreset`, `ContentX_EMU`, `ContentY_EMU`, `ContentW_EMU`, `ContentH_EMU`.
- L2 verifies `ContentW_EMU / ContentH_EMU` aspect ratio within `<= 0.5%`. L4 and cross-format parity crop `preview_pptx.png` to the content viewport before scoring.

## 2. Strict DrawingML XSD Element Order

- `<p:spPr>`: `xfrm` → `custGeom`/`prstGeom` → fill (`noFill`/`solidFill`/`gradFill`/`pattFill`) → `ln` → `effectLst`.
- `<a:ln>`: fill (`noFill`/`solidFill`) → `prstDash` → `round`/`miter` → `headEnd` → `tailEnd`.
- `<a:rPr>`: `solidFill` → `latin` → `ea` → `cs` (always write both `latin` and `ea` for CJK/mixed text).
- Unique `<p:cNvPr id="...">`: `1` is reserved for root `<p:nvGrpSpPr>`; all shapes/connectors/groups/pics start at `2` and increment monotonically.
- Shape metadata JSON (`qa_source_id`, `qa_role`, `qa_origin`, `qa_z_index`, optional `latex`) is stored in `<p:cNvPr descr="..."/>`.

## 3. Geometry, Compound Holes, Connectors & Tables

- **Compound holes (`freeform_path`)**: emit ALL closed subpaths (outer + hole + island) inside ONE `<a:path w="100000" h="100000">` inside ONE `<p:sp>` (non-zero winding punches holes cleanly). Pure open curves set `fill="none"` on `<a:path>` and `<a:noFill/>` on `<p:spPr>`.
- **Connectors**: `<a:ext cx, cy>` must be `>= 0`; set `flipH="1"` / `flipV="1"` for reversed endpoints.
  - Connection site indices: `rect`/`roundRect`/others use `top=0, left=1, bottom=2, right=3`; **`ellipse` uses `top=0, left=2, bottom=4, right=6`**.
  - `editability_first` (or glued `<= 4` waypoints): native `<p:cxnSp>` (`straightConnector1` / `bentConnector3` / `curvedConnector3`) with `<a:stCxn>`/`<a:endCxn>`.
  - `fidelity_first` (unglued or `> 4` waypoints): locked `<p:sp>` + `<a:custGeom>` open polyline with native arrowheads.
- **Tables (`table_grid`)**: default `<p:grpSp>` of native `<p:sp>` cells (pixel-exact, per-cell hatch, editable text); pass `--native-ppt-table` to emit `<a:tbl>` for regular grids.

## 4. Styles, Rich Text & OMML Equations

- **Gradients**: `<a:gradFill>` consumes `full_stops` (`> 10` stops supported) and `raw_cx`/`raw_cy` (`<a:fillToRect>`) preserved by `normalize_ir.py`.
- **Hatches**: `<a:pattFill>` maps `diagonal_up -> ltUpDiag`, `diagonal_down -> ltDnDiag`, `diagonal_cross -> diagCross`, `cross/grid -> smGrid`, `horizontal -> horz`, `vertical -> vert`, `dots -> pct20`.
- **Rich text**: `<a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></a:bodyPr>`, `sz = round(pt * 100)`, `baseline="30000"` (sup) / `"-25000"` (sub), `strike="sngStrike"`.
- **Equations (`aux_vector`)**: preferred native editable `<mc:AlternateContent><mc:Choice Requires="a14"><a14:m><m:oMathPara>...</m:oMathPara></a14:m></mc:Choice></mc:AlternateContent>` extracted from Word COM `BuildUp()`; EMF fallback tagged `qa_origin="office_aux_vector"`.

## 5. PowerPoint Office16 COM Rules

- Never set `app.Visible = False` (raises COM error in Office16). Use `Presentations.Open(path, ReadOnly=-1, Untitled=0, WithWindow=0)` and `DisplayAlerts = 1` via PID-bound `powerpoint_app_session()`.
- Export previews with `slide.Export(png_path, "PNG", width, height)` (no tight-crop distortion).
- Never run global `taskkill /IM POWERPNT.EXE`.
