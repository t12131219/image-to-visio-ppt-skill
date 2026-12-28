#!/usr/bin/env python3
"""Install visio-forge skill into Antigravity and/or Codex skill directories."""

from __future__ import annotations

import argparse
import shutil
from pathlib import Path


def copy_skill(source: Path, destination: Path, *, force: bool) -> Path:
    dest_root = destination.expanduser().resolve()
    target = dest_root / "visio-forge"
    dest_root.mkdir(parents=True, exist_ok=True)
    if target.exists():
        if not force:
            raise SystemExit(f"Skill already exists: {target}. Re-run with --force to replace.")
        if target.is_symlink():
            target.unlink()
        else:
            shutil.rmtree(target)
    shutil.copytree(
        source,
        target,
        ignore=shutil.ignore_patterns("__pycache__", "*.pyc", "*.pyo", "*.tmp"),
    )
    return target


def main() -> int:
    parser = argparse.ArgumentParser(description="Install visio-forge skill.")
    parser.add_argument(
        "--target",
        choices=["antigravity-workspace", "antigravity-global", "codex", "all", "custom"],
        default="antigravity-workspace",
    )
    parser.add_argument("--destination", type=Path, help="Custom skills root when --target custom")
    parser.add_argument("--force", action="store_true")
    args = parser.parse_args()

    project = Path(__file__).resolve().parent
    source = project / "plugins" / "visio-forge" / "skills" / "visio-forge"
    if not (source / "SKILL.md").is_file():
        raise SystemExit(f"Skill source missing: {source}")

    targets: list[Path] = []
    if args.target in ("antigravity-workspace", "all"):
        targets.append(project / ".agents" / "skills")
    if args.target in ("antigravity-global", "all"):
        targets.append(Path.home() / ".gemini" / "config" / "skills")
    if args.target in ("codex", "all"):
        targets.append(Path.home() / ".codex" / "skills")
    if args.target == "custom":
        if not args.destination:
            parser.error("--destination is required for --target custom")
        targets.append(args.destination)

    for dest in targets:
        installed = copy_skill(source, dest, force=args.force)
        print(f"INSTALLED|skill=visio-forge|destination={installed}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
