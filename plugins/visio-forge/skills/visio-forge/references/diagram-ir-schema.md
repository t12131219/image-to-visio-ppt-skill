# Hybrid Diagram IR v1.0 Schema

`diagram-ir.json` unifies native semantic Visio primitives (Track A), traced freeform paths (Track B), and Word/PPT scalable vector imports (Track C) in a single top-left pixel coordinate space.

## Top-Level Fields

- `schema_version`: `"1.0"`
- `mode`: `"semantic"` | `"hybrid"` | `"trace"`
- `canvas`: `{"width_px": int, "height_px": int}`
- `layers`: array of `{"id": str, "name": str}` (mapped to Visio `<Section N="Layer">` with `Color="255"`)
- `elements`: array ordered back-to-front by `z_index`

## Common Element Fields

- `id`: unique string ID
- `kind`: `"container"` | `"shape"` | `"connector"` | `"table_grid"` | `"freeform_path"` | `"aux_vector"` | `"group"`
- `qa_role`: `"background"` | `"container"` | `"node"` | `"connector"` | `"curve"` | `"hatch"` | `"text"` | `"decoration"` | `"component"` | `"artwork_group"`
- `origin`: `"semantic_native"` | `"roi_freeform"` | `"traced_vector"` | `"office_aux_vector"`
- `layer`: layer ID
- `z_index`: integer paint order (smaller draws first / behind)
- `rotation_deg`: clockwise degrees in pixel space (default `0`)
- `style`: `fill`, `fill_opacity`, `stroke`, `stroke_width`, `stroke_opacity`, `dash`, `begin_arrow`, `end_arrow`, `fill_gradient`, `hatch`, `shadow`

## Supported Element Kinds

- **`shape` / `container`**: `shape_type` in `rect | round_rect | ellipse | chevron | block_arrow | brace_curly | axis | error_bar`; `bbox: [x, y, w, h]`; optional `text_ref` (binds interior text).
- **`connector`**: 1D zero-rotation connector with `routing` (`orthogonal | straight | curved`), `source`/`target` (`{"shape_id": "...", "port": "left|right|top|bottom"}`), `waypoints: [[x,y], ...]`, optional `control_points: [[c1x,c1y],[c2x,c2y]]`, optional `lock_waypoints: bool`.
- **`table_grid`**: Visio `Group` of independent cell shapes (`cells: [{"id", "bbox", "style", "text_ref"}]`).
- **`freeform_path`**: single Visio `<Shape>` with multiple `<Section N="Geometry">` subpaths (`[{"closed": bool, "points": [{"a","l","r"}]}]`), normalized by `normalize_ir.py` (outer/island CCW, hole CW, `NoFill=0` on all closed contours).
- **`aux_vector`**: Word/PPT vector import (`aux_kind: "omml_equation" | "ppt_effect"`, `linear_math`/`latex`/`ppt_spec`, `bbox`). Tagged `User.QA_Origin="office_aux_vector"` to pass the L2 whitelist.
- **`group`** (v2): reusable nested container (`name`, optional auto-computed `bbox: [x, y, w, h]`, `children: [...]` holding `shape`, `freeform_path`, `connector`, or nested `group` elements). Compiles to Visio `<Shape Type="Group">` (relative `PinX`/`PinY`) and PowerPoint `<p:grpSp>` (`off == chOff`, `ext == chExt`). Standalone `text_elements` may optionally declare `"group_id"` to travel with their owning group.
