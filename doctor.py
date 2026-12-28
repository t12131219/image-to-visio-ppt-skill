#!/usr/bin/env python3
"""Environment diagnostics for the visio-forge plugin."""

from __future__ import annotations

import argparse
import hashlib
import importlib
import importlib.metadata
import json
import platform
import sys
from pathlib import Path


REQUIRED_IMPORTS = {
    "pywin32": "win32com.client",
    "lxml": "lxml.etree",
    "Pillow": "PIL.Image",
    "numpy": "numpy",
    "scipy": "scipy",
    "scikit-image": "skimage",
    "fonttools": "fontTools",
    "matplotlib": "matplotlib",
    "rapidocr-onnxruntime": "rapidocr_onnxruntime",
    "vtracer": "vtracer",
    "pytest": "pytest",
    "pytest-timeout": "pytest_timeout",
}

KEY_FONTS = [
    "Arial",
    "Times New Roman",
    "Calibri",
    "Segoe UI",
    "Cambria Math",
    "Microsoft YaHei",
    "SimSun",
    "Symbol",
]


def check_com_clsid(prog_id: str) -> str | None:
    if platform.system() != "Windows":
        return None
    import winreg

    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, rf"SOFTWARE\Classes\{prog_id}\CLSID") as key:
            value, _ = winreg.QueryValueEx(key, "")
            return str(value)
    except OSError:
        return None


def check_installed_fonts() -> dict[str, bool]:
    found: dict[str, bool] = {name: False for name in KEY_FONTS}
    if platform.system() != "Windows":
        return found
    import winreg

    reg_names: list[str] = []
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(
                hive, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"
            ) as key:
                idx = 0
                while True:
                    try:
                        name, _, _ = winreg.EnumValue(key, idx)
                        reg_names.append(name.lower())
                        idx += 1
                    except OSError:
                        break
        except OSError:
            continue
    for font in KEY_FONTS:
        fl = font.lower()
        found[font] = any(fl in entry for entry in reg_names)
    return found


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def main() -> int:
    parser = argparse.ArgumentParser(description="Diagnose visio-forge environment.")
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--skip-seed", action="store_true", help="Allow running before base_template.vsdx exists")
    args = parser.parse_args()

    root = Path(__file__).resolve().parent
    skill = root / "plugins" / "visio-forge" / "skills" / "visio-forge"
    seed = skill / "resources" / "base_template.vsdx"
    seed_sha_file = skill / "resources" / "base_template.sha256"
    pptx_seed = skill / "resources" / "base_template.pptx"
    pptx_seed_sha_file = skill / "resources" / "base_template.pptx.sha256"

    errors: list[str] = []
    if not ((3, 10) <= sys.version_info[:2] < (3, 15)):
        errors.append(f"Unsupported Python version: {sys.version}")

    packages: dict[str, dict[str, str | bool]] = {}
    for pkg, mod in REQUIRED_IMPORTS.items():
        try:
            importlib.import_module(mod)
            try:
                ver = importlib.metadata.version(pkg)
            except importlib.metadata.PackageNotFoundError:
                ver = "installed"
            packages[pkg] = {"ok": True, "version": ver}
        except Exception as exc:
            packages[pkg] = {"ok": False, "error": str(exc)}
            errors.append(f"Missing package/import {pkg} ({mod}): {exc}")

    com_status = {
        "Visio.Application": check_com_clsid("Visio.Application"),
        "PowerPoint.Application": check_com_clsid("PowerPoint.Application"),
        "Word.Application": check_com_clsid("Word.Application"),
    }
    for prog_id, clsid in com_status.items():
        if not clsid:
            errors.append(f"COM not registered: {prog_id}")

    seed_info: dict[str, object] = {"path": str(seed), "exists": seed.is_file(), "sha256_match": False}
    if seed.is_file() and seed_sha_file.is_file():
        actual = sha256_file(seed)
        expected = seed_sha_file.read_text(encoding="utf-8").strip().split()[0].lower()
        seed_info["actual_sha256"] = actual
        seed_info["expected_sha256"] = expected
        seed_info["sha256_match"] = actual.lower() == expected
        if not seed_info["sha256_match"]:
            errors.append("base_template.vsdx SHA-256 mismatch")
    elif not args.skip_seed:
        errors.append("Missing resources/base_template.vsdx or base_template.sha256")

    pptx_seed_info: dict[str, object] = {"path": str(pptx_seed), "exists": pptx_seed.is_file(), "sha256_match": False}
    if pptx_seed.is_file() and pptx_seed_sha_file.is_file():
        actual_p = sha256_file(pptx_seed)
        expected_p = pptx_seed_sha_file.read_text(encoding="utf-8").strip().split()[0].lower()
        pptx_seed_info["actual_sha256"] = actual_p
        pptx_seed_info["expected_sha256"] = expected_p
        pptx_seed_info["sha256_match"] = actual_p.lower() == expected_p
        if not pptx_seed_info["sha256_match"]:
            errors.append("base_template.pptx SHA-256 mismatch")
    elif not args.skip_seed:
        errors.append("Missing resources/base_template.pptx or base_template.pptx.sha256")

    fonts = check_installed_fonts()
    required_files = [
        skill / "SKILL.md",
        skill / "references" / "pptx-mapping-rules.md",
        skill / "scripts" / "com_utils.py",
        skill / "scripts" / "normalize_ir.py",
        skill / "scripts" / "ir_to_vsdx.py",
        skill / "scripts" / "office_aux_bridge.py",
        skill / "scripts" / "render_vsdx_preview.py",
        skill / "scripts" / "verify_vsdx.py",
        skill / "scripts" / "export_pptx_seed.py",
        skill / "scripts" / "ir_to_pptx.py",
        skill / "scripts" / "render_pptx_preview.py",
        skill / "scripts" / "verify_pptx.py",
    ]
    missing_files = [str(p) for p in required_files if not p.is_file()]
    if missing_files and not args.skip_seed:
        errors.append("Missing skill files: " + ", ".join(missing_files))

    result = {
        "ok": not errors,
        "skill": "visio-forge",
        "python": sys.executable,
        "python_version": platform.python_version(),
        "platform": platform.system().lower(),
        "packages": packages,
        "office_com": com_status,
        "seed": seed_info,
        "pptx_seed": pptx_seed_info,
        "fonts": fonts,
        "errors": errors,
    }
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        status = "DOCTOR_OK" if result["ok"] else "DOCTOR_FAIL"
        print(
            f"{status}|python={result['python_version']}|seed_ok={seed_info['sha256_match']}"
            f"|pptx_seed_ok={pptx_seed_info['sha256_match']}|errors={len(errors)}"
        )
        for err in errors:
            print(f"  ERROR: {err}", file=sys.stderr)
        missing_fonts = [k for k, v in fonts.items() if not v]
        if missing_fonts:
            print(f"  WARN: missing fonts: {', '.join(missing_fonts)}")
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
