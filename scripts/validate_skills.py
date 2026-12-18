#!/usr/bin/env python3
"""validate_skills.py: validate Agent Skills frontmatter, links, context bill and plugin manifests.

    python3 scripts/validate_skills.py
    python3 scripts/validate_skills.py --json

Dependency-free (stdlib only) so it runs in bare CI runners and local checkouts alike.
Exit code: 0 on pass (warnings allowed), 1 on any error.
"""
import argparse
import ast
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SKILLS_DIR = ROOT / "skills"
NAME_RE = re.compile(r"^[a-z0-9]+(?:-[a-z0-9]+)*$")
LOCAL_PATH_RE = re.compile(r"`((?:references|scripts|assets)/[A-Za-z0-9_.\-/]+)`")
MD_LINK_RE = re.compile(r"\[[^\]]+\]\(([^)\s]+)\)")


def parse_frontmatter(text):
    """Parse simple block-style YAML frontmatter (top-level keys + one level of metadata)."""
    lines = text.splitlines()
    if not lines or lines[0].strip() != "---":
        return None, "missing opening --- frontmatter delimiter"
    end = None
    for idx in range(1, len(lines)):
        if lines[idx].strip() == "---":
            end = idx
            break
    if end is None:
        return None, "missing closing --- frontmatter delimiter"

    data = {}
    current_map = None
    for raw in lines[1:end]:
        if not raw.strip() or raw.lstrip().startswith("#"):
            continue
        if raw.startswith((" ", "\t")):
            if current_map is None:
                return None, f"unexpected indented line in frontmatter: {raw!r}"
            k, sep, v = raw.strip().partition(":")
            if not sep:
                return None, f"invalid nested frontmatter line: {raw!r}"
            val = v.strip()
            if val.startswith("{") and val.endswith("}"):
                return None, f"flow-style YAML mapping disallowed: {raw!r}"
            data[current_map][k.strip()] = val.strip("\"'")
            continue
        k, sep, v = raw.partition(":")
        if not sep:
            return None, f"invalid frontmatter line: {raw!r}"
        key = k.strip()
        val = v.strip()
        if val == "":
            data[key] = {}
            current_map = key
        else:
            if val.startswith("{") and val.endswith("}"):
                return None, f"flow-style YAML mapping disallowed: {raw!r}"
            data[key] = val.strip("\"'")
            current_map = None
    return data, None


def estimate_tokens(text):
    """Conservative passive token estimate (~1 CJK char ≈ 1.5 tok, ~4 ASCII chars ≈ 1 tok)."""
    cjk = len(re.findall(r"[\u4e00-\u9fff]", text))
    other = len(text) - cjk
    return round(cjk * 1.5 + other / 4.0)


def validate():
    errors = []
    warnings = []
    skill_stats = []
    versions = {}

    if not SKILLS_DIR.is_dir():
        return {"status": "fail", "errors": ["skills/ directory missing"], "warnings": [], "skills": []}

    skill_dirs = sorted(p for p in SKILLS_DIR.iterdir() if p.is_dir())
    if not skill_dirs:
        errors.append("no skill directories found under skills/")

    for sdir in skill_dirs:
        sname = sdir.name
        sfile = sdir / "SKILL.md"
        if not sfile.is_file():
            errors.append(f"{sname}: missing SKILL.md")
            continue
        text = sfile.read_text(encoding="utf-8")
        fm, err = parse_frontmatter(text)
        if err:
            errors.append(f"{sname}/SKILL.md: {err}")
            continue

        name = fm.get("name", "")
        desc = fm.get("description", "")
        if name != sname:
            errors.append(f"{sname}/SKILL.md: frontmatter name {name!r} != directory name {sname!r}")
        if not NAME_RE.match(name) or len(name) > 64:
            errors.append(f"{sname}/SKILL.md: invalid name {name!r} (lowercase letters, digits, hyphens, <=64 chars)")
        if not desc:
            errors.append(f"{sname}/SKILL.md: missing description")
        elif len(desc) > 1024:
            errors.append(f"{sname}/SKILL.md: description is {len(desc)} chars (>1024 Agent Skills spec limit)")
        if not fm.get("license"):
            warnings.append(f"{sname}/SKILL.md: missing license field")

        meta = fm.get("metadata")
        ver = meta.get("version") if isinstance(meta, dict) else None
        if not ver:
            errors.append(f"{sname}/SKILL.md: missing metadata.version")
        else:
            versions[f"skills/{sname}/SKILL.md"] = ver

        line_count = len(text.splitlines())
        if line_count > 500:
            warnings.append(f"{sname}/SKILL.md: {line_count} lines (>500 recommended progressive-disclosure limit)")

        # Check local path pointers inside SKILL.md
        for rel in sorted(set(LOCAL_PATH_RE.findall(text))):
            target = sdir / rel.rstrip("/")
            if not target.exists():
                errors.append(f"{sname}/SKILL.md: referenced path does not exist: {rel}")

        # Check agents/openai.yaml presence and required keys
        openai_yaml = sdir / "agents" / "openai.yaml"
        if not openai_yaml.is_file():
            warnings.append(f"{sname}: missing agents/openai.yaml")
        else:
            ytext = openai_yaml.read_text(encoding="utf-8")
            for req_key in ("display_name:", "short_description:", "default_prompt:"):
                if not re.search(rf"^\s*{re.escape(req_key)}\s*\S+", ytext, re.M):
                    errors.append(f"{sname}/agents/openai.yaml: missing or empty {req_key[:-1]}")

        # Check relative markdown links in references/*.md (outside fenced and inline code)
        refs_dir = sdir / "references"
        if refs_dir.is_dir():
            for md_file in sorted(refs_dir.glob("*.md")):
                md_text = re.sub(r"```.*?```", "", md_file.read_text(encoding="utf-8"), flags=re.S)
                md_text = re.sub(r"`[^`\n]+`", "", md_text)
                for link in MD_LINK_RE.findall(md_text):
                    if link.startswith(("http://", "https://", "mailto:", "#")):
                        continue
                    target_rel = link.split("#", 1)[0]
                    if target_rel and not (md_file.parent / target_rel).exists():
                        errors.append(f"{sname}/references/{md_file.name}: broken link {link!r}")

        # Check Python script syntax in scripts/*.py
        scripts_dir = sdir / "scripts"
        if scripts_dir.is_dir():
            for py_file in sorted(scripts_dir.glob("*.py")):
                try:
                    ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
                except SyntaxError as exc:
                    errors.append(f"{sname}/scripts/{py_file.name}: SyntaxError on line {exc.lineno}: {exc.msg}")

        skill_stats.append({
            "name": sname,
            "version": ver,
            "lines": line_count,
            "description_chars": len(desc),
            "passive_tokens_est": estimate_tokens(f"{name}: {desc}"),
        })

    # Validate JSON manifests & version parity
    manifest_paths = [
        ROOT / "plugin.json",
        ROOT / ".claude-plugin" / "marketplace.json",
        ROOT / ".codex-plugin" / "plugin.json",
        ROOT / ".agents" / "plugins" / "marketplace.json",
    ]
    for mpath in manifest_paths:
        rel = str(mpath.relative_to(ROOT))
        if not mpath.is_file():
            errors.append(f"missing manifest: {rel}")
            continue
        try:
            data = json.loads(mpath.read_text(encoding="utf-8"))
        except json.JSONDecodeError as exc:
            errors.append(f"{rel}: invalid JSON ({exc})")
            continue

        if rel == "plugin.json":
            versions[rel] = data.get("version")
        elif rel == ".codex-plugin/plugin.json":
            versions[rel] = data.get("version")
            skills_ref = data.get("skills")
            if not skills_ref or not (ROOT / skills_ref).is_dir():
                errors.append(f"{rel}: skills path {skills_ref!r} not found")
        elif rel == ".claude-plugin/marketplace.json":
            versions[f"{rel}#metadata"] = (data.get("metadata") or {}).get("version")
            for p in data.get("plugins") or []:
                versions[f"{rel}#{p.get('name')}"] = p.get("version")
                for sp in p.get("skills") or []:
                    if not (ROOT / sp).is_dir():
                        errors.append(f"{rel}: skill path {sp!r} not found")
        elif rel == ".agents/plugins/marketplace.json":
            for p in data.get("plugins") or []:
                versions[f"{rel}#{p.get('name')}"] = p.get("version")

    cff = ROOT / "CITATION.cff"
    if cff.is_file():
        m = re.search(r'^version:\s*["\']?([^"\'\s]+)["\']?\s*$', cff.read_text(encoding="utf-8"), re.M)
        if not m:
            errors.append("CITATION.cff: missing version field")
        else:
            versions["CITATION.cff"] = m.group(1)

    unique_versions = {v for v in versions.values() if v}
    if len(unique_versions) > 1:
        errors.append(f"version mismatch across manifests and skills: {versions}")

    # Parity checks
    pdf_a = SKILLS_DIR / "academic-report" / "scripts" / "pdf_tools.py"
    pdf_b = SKILLS_DIR / "academic-ppt" / "scripts" / "pdf_tools.py"
    if pdf_a.is_file() and pdf_b.is_file():
        if pdf_a.read_text(encoding="utf-8") != pdf_b.read_text(encoding="utf-8"):
            errors.append("pdf_tools.py diverged between academic-report and academic-ppt")

    sty_a = SKILLS_DIR / "academic-report" / "assets" / "latex" / "zh" / "reportstyle.sty"
    sty_b = ROOT / "examples" / "academic-report" / "latex" / "reportstyle.sty"
    if sty_a.is_file() and sty_b.is_file():
        if sty_a.read_text(encoding="utf-8") != sty_b.read_text(encoding="utf-8"):
            errors.append("reportstyle.sty diverged between assets/latex/zh and examples/academic-report/latex")

    return {
        "status": "fail" if errors else ("warn" if warnings else "pass"),
        "version": next(iter(unique_versions), None) if len(unique_versions) == 1 else None,
        "total_passive_tokens_est": sum(s["passive_tokens_est"] for s in skill_stats),
        "skills": skill_stats,
        "errors": errors,
        "warnings": warnings,
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--json", action="store_true", help="output validation report as JSON")
    args = ap.parse_args()

    result = validate()
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
        sys.exit(1 if result["errors"] else 0)

    print("== academic-skills validation ==")
    for s in result["skills"]:
        print(
            f"  {s['name']:<18} v{s['version'] or '?':<7} "
            f"{s['lines']:>3} lines | desc {s['description_chars']:>3}/1024 chars | ~{s['passive_tokens_est']} passive tokens"
        )
    print(f"Total passive frontmatter footprint: ~{result['total_passive_tokens_est']} tokens")
    for w in result["warnings"]:
        print(f"  [WARN] {w}")
    for e in result["errors"]:
        print(f"  [FAIL] {e}")
    print(f"\nResult: {result['status'].upper()} ({len(result['errors'])} error(s), {len(result['warnings'])} warning(s))")
    sys.exit(1 if result["errors"] else 0)


if __name__ == "__main__":
    main()
