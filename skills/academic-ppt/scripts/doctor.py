#!/usr/bin/env python3
"""doctor.py: check the local environment for academic-ppt.

    python3 doctor.py         # offline check of Python, packages, render tools and fonts
    python3 doctor.py --json  # machine-readable JSON summary

Exit code: 0 if all required checks pass, 1 if any required check fails.
"""
import argparse
import importlib.util
import json
import platform
import shutil
import subprocess
import sys

MIN_PYTHON = (3, 9)

REQUIRED_PACKAGES = [
    ("pptx", "python-pptx", "building and auditing .pptx slides"),
    ("PIL", "Pillow", "image sizing and contact sheets"),
    ("fitz", "PyMuPDF", "browsing paper PDFs and 300 dpi figure crops"),
    ("matplotlib", "matplotlib", "data charts and STIX equations"),
    ("numpy", "numpy", "numerical plotting"),
]

EXTERNAL_TOOLS = [
    ("libreoffice", ["soffice", "libreoffice"], "rendering .pptx to PDF for visual inspection", False),
    ("pdftoppm", ["pdftoppm"], "converting rendered PDF slides to PNG previews", False),
    ("pdffonts", ["pdffonts"], "checking font fallback in rendered PDF", False),
    ("pdftotext", ["pdftotext"], "searching paper PDFs for exact source quotes", False),
]

FONT_GROUPS = [
    ("Microsoft YaHei / 微软雅黑 (or Source Han Sans)", ["Microsoft YaHei", "微软雅黑", "Source Han Sans SC", "Source Han Sans CN", "Noto Sans CJK SC", "思源黑体"]),
    ("Arial (or Liberation Sans)", ["Arial", "Liberation Sans", "Helvetica"]),
]


def check_python():
    ver = sys.version_info[:3]
    ok = ver >= MIN_PYTHON
    return {
        "name": "python",
        "category": "runtime",
        "required": True,
        "ok": ok,
        "detail": f"{platform.python_version()} ({sys.executable})",
        "fix": "" if ok else "Use Python 3.9+ (e.g. conda/uv/pyenv)",
    }


def check_package(module, pip_name, purpose, required):
    ok = importlib.util.find_spec(module) is not None
    return {
        "name": pip_name,
        "category": "python-package",
        "required": required,
        "ok": ok,
        "detail": purpose if ok else f"missing ({purpose})",
        "fix": "" if ok else f"pip install {pip_name}",
    }


def check_tool(label, candidates, purpose, required):
    found = next((shutil.which(c) for c in candidates if shutil.which(c)), None)
    return {
        "name": label,
        "category": "external-tool",
        "required": required,
        "ok": found is not None,
        "detail": found or f"not on PATH ({purpose})",
        "fix": "" if found else f"Install {label} ({purpose})",
    }


def check_fonts():
    fc = shutil.which("fc-list")
    if not fc:
        return [{
            "name": "fonts",
            "category": "fonts",
            "required": False,
            "ok": False,
            "detail": "fc-list not found; skipped system font scan",
            "fix": "Ensure Microsoft YaHei (or Source Han Sans SC) and Arial are installed",
        }]
    try:
        out = subprocess.check_output([fc, ":", "family"], text=True, stderr=subprocess.DEVNULL, timeout=10)
    except Exception as exc:
        return [{
            "name": "fonts",
            "category": "fonts",
            "required": False,
            "ok": False,
            "detail": f"fc-list failed: {exc}",
            "fix": "",
        }]
    families = {line.strip().lower() for line in out.splitlines() for line in line.split(",")}
    checks = []
    for label, candidates in FONT_GROUPS:
        hit = next((c for c in candidates if c.lower() in families), None)
        checks.append({
            "name": label,
            "category": "fonts",
            "required": False,
            "ok": hit is not None,
            "detail": f"found {hit}" if hit else "not found in fc-list (render line breaks may differ from PowerPoint)",
            "fix": "" if hit else f"Install one of: {', '.join(candidates)}",
        })
    return checks


def run_checks():
    checks = [check_python()]
    for mod, pkg, desc in REQUIRED_PACKAGES:
        checks.append(check_package(mod, pkg, desc, required=True))
    for label, cands, desc, req in EXTERNAL_TOOLS:
        checks.append(check_tool(label, cands, desc, required=req))
    checks.extend(check_fonts())
    return checks


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--json", action="store_true", help="print machine-readable JSON output")
    args = ap.parse_args()

    checks = run_checks()
    req_missing = [c for c in checks if c["required"] and not c["ok"]]
    opt_missing = [c for c in checks if not c["required"] and not c["ok"]]

    if args.json:
        payload = {
            "skill": "academic-ppt",
            "status": "fail" if req_missing else ("warn" if opt_missing else "ok"),
            "required_failed": len(req_missing),
            "optional_missing": len(opt_missing),
            "checks": checks,
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        sys.exit(1 if req_missing else 0)

    print("== academic-ppt doctor ==")
    for c in checks:
        tag = "OK  " if c["ok"] else ("FAIL" if c["required"] else "WARN")
        print(f"[{tag}] {c['name']:<46} {c['detail']}")
        if not c["ok"] and c["fix"]:
            print(f"       fix: {c['fix']}")
    missing_pkgs = [c["name"] for c in checks if c["category"] == "python-package" and c["required"] and not c["ok"]]
    if missing_pkgs:
        print(f"\nInstall missing required packages:\n  pip install {' '.join(missing_pkgs)}")
    print(f"\nSummary: {len(req_missing)} required issue(s), {len(opt_missing)} optional warning(s).")
    sys.exit(1 if req_missing else 0)


if __name__ == "__main__":
    main()
