# Text Manifest v2.0 Schema

`text-manifest.json` records editable lettering, rich formatting runs, math scripts, rotation angles, and optional shape bindings relative to the original raster canvas.

## Top-Level Fields

- `schema_version`: `"2.0"`
- `source_canvas`: `{"width": int, "height": int}`
- `ocr_draft_ref`: optional path to `extract_anchors.py` JSON output
- `text_elements`: array of text items

## Text Element Fields

- `id`: unique string ID
- `binding`: `{"mode": "shape_interior" | "edge_label" | "standalone", "shape_id": str | null}`
- `source_bbox`: `[left, top, width, height]` in pixels
- `anchor`: optional `{"x": float, "y": float, "coordinate_space": "pixels", "h_align": "left|center|right", "v_align": "top|middle|bottom|baseline"}`
- `rotation_deg`: clockwise degrees in pixel space (e.g. `-90` for bottom-to-top vertical lane labels, `-15` for slanted labels)
- `line_height`: float multiplier (default `1.2`)
- `box_style`: optional `{"fill": "#HEX"}` for opaque edge label badges
- `z_index`: integer paint order
- `runs`: array of rich text runs:
  - `text`: string
  - `font_family`: Windows/Office16 font name (e.g. `Arial`, `Times New Roman`, `Microsoft YaHei`, `Cambria Math`)
  - `font_size_px`: positive float
  - `fill`: `#RRGGBB`
  - `bold`, `italic`, `underline`, `strikethrough`: booleans (`strikethrough` maps to Visio `<Cell N="Strikethru" V="1"/>`)
  - `script`: `"normal"` | `"sup"` | `"sub"` (maps to Visio `Character.Pos = 0 | 1 | 2`)
