#!/usr/bin/env python3
"""Export a clean Office16 blank PowerPoint seed template (resources/base_template.pptx)."""

from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
import sys

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from com_utils import powerpoint_app_session

DEFAULT_SEED = SCRIPT_DIR.parent / "resources" / "base_template.pptx"


def export_pptx_seed(output_path: Path = DEFAULT_SEED) -> dict:
    output_path = Path(output_path).resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    if output_path.exists():
        output_path.unlink()

    with powerpoint_app_session() as (app, pid):
        pres = app.Presentations.Add(WithWindow=False)
        try:
            # ppLayoutBlank = 12
            pres.Slides.Add(1, 12)
            pres.SaveAs(str(output_path))
        finally:
            try:
                pres.Close()
            except Exception:
                pass

    if not output_path.is_file() or output_path.stat().st_size < 1000:
        raise RuntimeError(f"Failed to export valid PPTX seed template: {output_path}")

    sha = hashlib.sha256(output_path.read_bytes()).hexdigest()
    sha_path = output_path.with_name(output_path.name + ".sha256")
    sha_path.write_text(f"{sha}  {output_path.name}\n", encoding="utf-8")
    return {
        "ok": True,
        "seed_path": str(output_path),
        "sha256": sha,
        "bytes": output_path.stat().st_size,
        "ppt_pid": pid,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Export clean Office16 base_template.pptx seed.")
    parser.add_argument("--output", type=Path, default=DEFAULT_SEED)
    args = parser.parse_args()
    res = export_pptx_seed(args.output)
    print(json.dumps(res, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
