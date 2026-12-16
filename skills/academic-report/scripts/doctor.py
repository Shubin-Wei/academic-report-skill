#!/usr/bin/env python3
"""doctor.py: check the local environment for academic-report.

    python3 doctor.py                  # offline check of Python, packages, tools and fonts
    python3 doctor.py --check-network  # also probe Crossref reachability for verify_refs.py
    python3 doctor.py --json           # machine-readable JSON summary

Exit code: 0 if all required checks pass, 1 if any required check fails.
"""
import argparse
import importlib.util
import json
import platform
import shutil
import subprocess
import sys
import urllib.request

MIN_PYTHON = (3, 11)

REQUIRED_PACKAGES = [
    ("docx", "python-docx", "Word (.docx) generation and auditing"),
    ("fitz", "pymupdf", "PDF figure cropping and page-layout checking"),
    ("matplotlib", "matplotlib", "data figures"),
    ("numpy", "numpy", "numerical analysis and plotting"),
    ("PIL", "pillow", "image sizing and contact sheets"),
]

OPTIONAL_PACKAGES = [
    ("pypandoc", "pypandoc_binary", "bundled pandoc for Word equations (optional if pandoc is on PATH)"),
]

EXTERNAL_TOOLS = [
    ("pandoc", ["pandoc"], "Word equation conversion (or install pypandoc_binary)", False),
    ("libreoffice", ["soffice", "libreoffice"], "rendering .docx to PDF and refreshing Word TOC", False),
    ("xelatex", ["xelatex"], "compiling Chinese/English LaTeX reports", False),
    ("latexmk", ["latexmk"], "automated LaTeX + bibliography builds", False),
]

FONT_GROUPS = [
    ("SimSun / 宋体 (or FandolSong)", ["SimSun", "宋体", "NSimSun", "Songti SC", "FandolSong"]),
    ("SimHei / 黑体 (or FandolHei)", ["SimHei", "黑体", "Heiti SC", "FandolHei"]),
    ("Times New Roman (or TeX Gyre Termes)", ["Times New Roman", "TeX Gyre Termes", "Liberation Serif"]),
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
        "fix": "" if ok else "Use Python 3.11+ (e.g. conda/uv/pyenv)",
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
            "fix": "Ensure SimSun/SimHei (or Fandol) and Times New Roman are installed",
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
            "detail": f"found {hit}" if hit else "not found in fc-list (fallback font may alter line breaks)",
            "fix": "" if hit else f"Install one of: {', '.join(candidates)}",
        })
    return checks


def check_crossref():
    req = urllib.request.Request(
        "https://api.crossref.org/works?rows=1",
        headers={"User-Agent": "academic-skills/2.1 (doctor)"},
    )
    try:
        with urllib.request.urlopen(req, timeout=8) as resp:
            ok = resp.status == 200
            detail = f"HTTP {resp.status}"
    except Exception as exc:
        ok = False
        detail = f"unreachable ({type(exc).__name__}: {exc})"
    return {
        "name": "crossref-api",
        "category": "network",
        "required": False,
        "ok": ok,
        "detail": detail,
        "fix": "" if ok else "verify_refs.py requires outbound HTTPS to api.crossref.org (use --preview offline)",
    }


def run_checks(check_network=False):
    checks = [check_python()]
    for mod, pkg, desc in REQUIRED_PACKAGES:
        checks.append(check_package(mod, pkg, desc, required=True))
    for mod, pkg, desc in OPTIONAL_PACKAGES:
        checks.append(check_package(mod, pkg, desc, required=False))
    for label, cands, desc, req in EXTERNAL_TOOLS:
        checks.append(check_tool(label, cands, desc, required=req))
    checks.extend(check_fonts())
    if check_network:
        checks.append(check_crossref())
    # If either pandoc or pypandoc is available, note equation conversion is ready
    has_eq = any(c["name"] in ("pandoc", "pypandoc_binary") and c["ok"] for c in checks)
    checks.append({
        "name": "word-equations",
        "category": "capability",
        "required": False,
        "ok": has_eq,
        "detail": "pandoc or pypandoc_binary ready" if has_eq else "neither pandoc nor pypandoc_binary found",
        "fix": "" if has_eq else "pip install pypandoc_binary",
    })
    return checks


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--check-network", action="store_true", help="probe api.crossref.org reachability")
    ap.add_argument("--json", action="store_true", help="print machine-readable JSON output")
    args = ap.parse_args()

    checks = run_checks(check_network=args.check_network)
    req_missing = [c for c in checks if c["required"] and not c["ok"]]
    opt_missing = [c for c in checks if not c["required"] and not c["ok"]]

    if args.json:
        payload = {
            "skill": "academic-report",
            "status": "fail" if req_missing else ("warn" if opt_missing else "ok"),
            "required_failed": len(req_missing),
            "optional_missing": len(opt_missing),
            "checks": checks,
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        sys.exit(1 if req_missing else 0)

    print("== academic-report doctor ==")
    for c in checks:
        tag = "OK  " if c["ok"] else ("FAIL" if c["required"] else "WARN")
        print(f"[{tag}] {c['name']:<36} {c['detail']}")
        if not c["ok"] and c["fix"]:
            print(f"       fix: {c['fix']}")
    missing_pkgs = [c["name"] for c in checks if c["category"] == "python-package" and c["required"] and not c["ok"]]
    if missing_pkgs:
        print(f"\nInstall missing required packages:\n  pip install {' '.join(missing_pkgs)}")
    print(f"\nSummary: {len(req_missing)} required issue(s), {len(opt_missing)} optional warning(s).")
    sys.exit(1 if req_missing else 0)


if __name__ == "__main__":
    main()
