#!/usr/bin/env python3
"""Apply RFC 6902 JSON Patch (add, replace, remove) to IR or text-manifest JSON."""

from __future__ import annotations

import argparse
import copy
import json
from pathlib import Path
from typing import Any


def _unescape(token: str) -> str:
    return token.replace("~1", "/").replace("~0", "~")


def _resolve_parent(doc: Any, pointer: str) -> tuple[Any, str]:
    if not pointer.startswith("/"):
        raise ValueError(f"Invalid JSON pointer: {pointer!r}")
    parts = [_unescape(p) for p in pointer[1:].split("/")]
    curr = doc
    for p in parts[:-1]:
        if isinstance(curr, list):
            curr = curr[int(p)]
        elif isinstance(curr, dict):
            curr = curr[p]
        else:
            raise KeyError(f"Cannot traverse into {type(curr).__name__} at {p!r}")
    return curr, parts[-1]


def apply_json_patch(doc: Any, ops: list[dict[str, Any]]) -> Any:
    result = copy.deepcopy(doc)
    for op in ops:
        kind = op.get("op")
        path = str(op.get("path", ""))
        if not path:
            raise ValueError(f"Patch op missing path: {op}")
        parent, key = _resolve_parent(result, path)
        if kind == "add":
            val = copy.deepcopy(op["value"])
            if isinstance(parent, list):
                if key == "-":
                    parent.append(val)
                else:
                    parent.insert(int(key), val)
            elif isinstance(parent, dict):
                parent[key] = val
            else:
                raise TypeError(f"Cannot add to {type(parent).__name__}")
        elif kind == "replace":
            val = copy.deepcopy(op["value"])
            if isinstance(parent, list):
                parent[int(key)] = val
            elif isinstance(parent, dict):
                if key not in parent:
                    raise KeyError(f"Replace target missing: {path}")
                parent[key] = val
            else:
                raise TypeError(f"Cannot replace in {type(parent).__name__}")
        elif kind == "remove":
            if isinstance(parent, list):
                del parent[int(key)]
            elif isinstance(parent, dict):
                if key not in parent:
                    raise KeyError(f"Remove target missing: {path}")
                del parent[key]
            else:
                raise TypeError(f"Cannot remove from {type(parent).__name__}")
        else:
            raise ValueError(f"Unsupported patch op: {kind!r}")
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description="Apply RFC 6902 JSON Patch to IR/manifest JSON.")
    parser.add_argument("--target", required=True, type=Path)
    parser.add_argument("--patch", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args()

    doc = json.loads(args.target.read_text(encoding="utf-8-sig"))
    ops = json.loads(args.patch.read_text(encoding="utf-8-sig"))
    patched = apply_json_patch(doc, ops)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(patched, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"ok": True, "output": str(args.output.resolve()), "ops_applied": len(ops)}))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
