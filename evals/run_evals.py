#!/usr/bin/env python3
"""Behaviour evals for the skills in this repository, run through `claude -p`.

    python evals/run_evals.py academic-report triggers       # does the description fire, and stay quiet on near misses?
    python evals/run_evals.py academic-ppt tasks             # does an agent with the skill do the job? (graded by checks)
    python evals/run_evals.py academic-report tasks --only intake-course-report --runs 3
    python evals/run_evals.py academic-ppt triggers --baseline <commit>   # same set against an older commit
    python evals/run_evals.py academic-report tasks --dry-run             # build the projects, call nothing

Each run gets a fresh project in the system temp directory (or --workdir) with the skill copied to
.claude/skills/<name>-eval/ (renamed so it cannot be confused with an installed copy) and the task's
fixtures copied to inputs/ (or, under "placed", to a given path such as .agents/academic-profile.md). Remove any user-level install of the same skill while running, or it competes
for the trigger. Tasks run with --permission-mode bypassPermissions inside that project.
"""
import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tarfile
import tempfile
import time
from io import BytesIO
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
SKILLS = sorted(p.parent.name for p in (REPO / "skills").glob("*/SKILL.md"))
LIMIT = re.compile(r"hit your .{0,20}limit|usage limit|out of (usage )?credits", re.I)


def use_skill(name):
    """Point the module at one skill: its folder, its eval data and the renamed copy's name."""
    global NAME, SKILL_DIR, EVALS, EVAL_NAME
    NAME, SKILL_DIR, EVALS, EVAL_NAME = name, REPO / "skills" / name, REPO / "evals" / name, f"{name}-eval"


class LimitReached(RuntimeError):
    """The account ran out of model usage; later results would be empty replies, not skill behaviour."""
GIVEAWAYS = re.compile(
    r"根据您提供|以下是(修改后|更新后|您要)|如需(调整|修改)|希望(对您|这份)|作为(一个)?人工智能|××|XX大学|\[此处|【待补充】|TODO|Your Name|"
    r"based on the (provided|materials you)|here is the revised|let me know|I hope this helps|as an AI", re.I)


def skill_source(ref):
    """The skill folder at HEAD's working tree, or at a git ref."""
    if not ref:
        return SKILL_DIR
    dest = Path(tempfile.mkdtemp(prefix=f"{NAME}-{ref}-"))
    data = subprocess.run(["git", "-C", str(REPO), "archive", ref, f"skills/{NAME}"],
                          check=True, capture_output=True).stdout
    tarfile.open(fileobj=BytesIO(data)).extractall(dest, filter="data")
    return dest / "skills" / NAME


def make_project(src, files=(), placed=None):
    proj = Path(tempfile.mkdtemp(prefix=f"{NAME}-eval-"))
    dest = proj / ".claude" / "skills" / EVAL_NAME
    shutil.copytree(src, dest)
    skill_md = dest / "SKILL.md"
    skill_md.write_text(re.sub(r"^name: .*$", f"name: {EVAL_NAME}", skill_md.read_text(), count=1, flags=re.M))
    for f in files:
        target = proj / "inputs" / Path(f).name
        target.parent.mkdir(exist_ok=True)
        shutil.copy2(EVALS / "fixtures" / f, target)
    for f, dest in (placed or {}).items():
        target = proj / dest
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(EVALS / "fixtures" / f, target)
    (proj / "out").mkdir()
    return proj


def claude_cmd(prompt, args, resume=None, max_turns=None):
    cmd = ["claude", "-p", prompt, "--output-format", "stream-json", "--verbose",
           "--permission-mode", "bypassPermissions"]
    if args.model:
        cmd += ["--model", args.model]
    if max_turns:
        cmd += ["--max-turns", str(max_turns)]
    if resume:
        cmd += ["--resume", resume]
    return cmd


def run_claude(cmd, cwd, timeout, stop=None):
    """Stream events until the result, the timeout, or stop(event) returns True."""
    env = {k: v for k, v in os.environ.items() if k != "CLAUDECODE"}
    proc = subprocess.Popen(cmd, cwd=cwd, env=env, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True)
    events, start = [], time.time()
    for line in proc.stdout:
        if not line.strip().startswith("{"):
            continue
        events.append(json.loads(line))
        if (stop and stop(events[-1])) or time.time() - start > timeout:
            break
    proc.kill()
    proc.wait()
    if any(LIMIT.search(ev.get("result") or "") for ev in events if ev.get("type") == "result"):
        raise LimitReached("usage limit reached; stopping so empty replies are not graded")
    return events


def tool_uses(events):
    for ev in events:
        if ev.get("type") == "assistant":
            for block in ev["message"].get("content", []):
                if block.get("type") == "tool_use":
                    yield block["name"], block.get("input", {})


def fired(name, inp):
    return (name == "Skill" and inp.get("skill", "").endswith(EVAL_NAME)) or \
           (name == "Read" and f"/{EVAL_NAME}/" in inp.get("file_path", ""))


def last_reply(events):
    texts = [b["text"] for ev in events if ev.get("type") == "assistant"
             for b in ev["message"].get("content", []) if b.get("type") == "text"]
    result = [ev.get("result", "") for ev in events if ev.get("type") == "result"]
    return (result[-1] if result and result[-1] else (texts[-1] if texts else ""))


def doc_text(path):
    if path.suffix == ".docx":
        import docx
        return "\n".join(p.text for p in docx.Document(path).paragraphs)
    if path.suffix == ".pptx":
        from pptx import Presentation
        parts = []
        for s in Presentation(path).slides:
            parts += [sh.text_frame.text for sh in s.shapes if sh.has_text_frame]
            if s.has_notes_slide:
                parts.append(s.notes_slide.notes_text_frame.text)
        return "\n".join(parts)
    return path.read_text(errors="replace")


def files_in(proj):
    return {p.relative_to(proj).as_posix(): hashlib.sha256(p.read_bytes()).hexdigest()
            for p in proj.rglob("*") if p.is_file() and ".claude" not in p.relative_to(proj).parts}


def grade(check, proj, events, before, src):
    kind, reply = check["check"], last_reply(events)
    out = sorted((proj / "out").glob(check.get("glob", "*")))
    if kind == "no_writes":
        edits = [n for n, _ in tool_uses(events) if n in ("Write", "Edit", "NotebookEdit")]
        return not edits and files_in(proj) == before, f"edits={edits}"
    if kind == "asks_questions":
        numbered = re.findall(r"^\s*(?:\*\*)?(?:Q?\d+[.、)）]|[-*] \*\*)", reply, re.M)
        return len(numbered) >= check.get("min", 2) and "推荐" in reply, f"{len(numbered)} numbered items"
    if kind in ("reply_matches", "reply_not_matches"):
        hit = re.search(check["pattern"], reply, re.S)
        return bool(hit) == (kind == "reply_matches"), hit.group(0)[:40] if hit else "no match"
    if kind == "ran_command":
        cmds = [i.get("command", "") for n, i in tool_uses(events) if n == "Bash"]
        return any(re.search(check["pattern"], c) for c in cmds), f"{len(cmds)} bash calls"
    if kind == "file_unchanged":
        return files_in(proj).get(check["path"]) == before.get(check["path"]), check["path"]
    if kind == "file_exists":
        return bool(out), ", ".join(p.name for p in out) or "none"
    if kind == "only_files":
        extra = [p.name for p in (proj / "out").rglob("*") if p.is_file()
                 and not any(p.match(g) for g in check["globs"])]
        return not extra, f"extra={extra}"
    if kind in ("text_contains", "text_lacks"):
        target = proj / check["path"] if "path" in check else (out[0] if out else None)
        text = doc_text(target) if target and target.exists() else ""
        hits = [s for s in check["strings"] if s in text]
        ok = len(hits) == len(check["strings"]) if kind == "text_contains" else not hits
        return bool(text) and ok, f"found={hits}"
    if kind == "no_giveaways":
        bad = [m.group(0) for p in out for m in GIVEAWAYS.finditer(doc_text(p))]
        return bool(out) and not bad, f"giveaways={bad[:3]}"
    if kind == "audit_pass":
        if not out:
            return False, "no output"
        r = subprocess.run([sys.executable, str(src / check["script"]), str(out[0])], capture_output=True, text=True)
        return r.returncode == 0, (r.stdout.strip().splitlines() or [""])[-1][:80]
    raise ValueError(f"unknown check {kind}")


def run_triggers(args, src, label):
    items = json.loads((EVALS / "triggers.json").read_text())
    rows = []
    for it in items:
        hits = 0
        for _ in range(args.runs):
            proj = make_project(src)
            cmd = claude_cmd(it["query"], args, max_turns=1)
            if args.dry_run:
                print(" ".join(cmd[:3]))
                shutil.rmtree(proj)
                break
            events = run_claude(cmd, proj, args.timeout, stop=lambda ev: ev.get("type") == "assistant"
                                and any(b.get("type") == "tool_use" for b in ev["message"].get("content", [])))
            hits += any(fired(n, i) for n, i in tool_uses(events))
            shutil.rmtree(proj)
        rate = hits / args.runs
        ok = (rate >= 0.5) == it["should_trigger"]
        rows.append({"query": it["query"], "should_trigger": it["should_trigger"], "rate": rate, "pass": ok})
        if not args.dry_run:
            print(f"[{label}] {'PASS' if ok else 'FAIL'} {rate:.2f} {'+' if it['should_trigger'] else '-'} {it['query'][:50]}")
    return rows


def run_tasks(args, src, label):
    tasks = [t for t in json.loads((EVALS / "tasks.json").read_text()) if not args.only or t["id"] in args.only]
    rows = []
    for t in tasks:
        for k in range(args.runs):
            proj = make_project(src, t.get("files", []), t.get("placed"))
            before = files_in(proj)
            cmd = claude_cmd(t["prompt"], args, max_turns=t.get("max_turns", 80))
            if args.dry_run:
                print(t["id"], sorted(before))
                shutil.rmtree(proj)
                break
            events = run_claude(cmd, proj, args.timeout)
            session = next((ev.get("session_id") for ev in events if ev.get("session_id")), None)
            for follow in t.get("followups", []):
                events += run_claude(claude_cmd(follow, args, resume=session), proj, args.timeout)
            log = Path(args.out) / label / f"{t['id']}-{k}.jsonl"
            log.parent.mkdir(parents=True, exist_ok=True)
            log.write_text("\n".join(json.dumps(e, ensure_ascii=False) for e in events))
            results = [(c["check"], *grade(c, proj, events, before, src)) for c in t["checks"]]
            passed = all(ok for _, ok, _ in results)
            rows.append({"id": t["id"], "run": k, "pass": passed, "checks": results, "project": str(proj)})
            print(f"[{label}] {'PASS' if passed else 'FAIL'} {t['id']} run {k}")
            for name, ok, note in results:
                print(f"    {'ok ' if ok else 'BAD'} {name}: {note}")
    return rows


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("skill", choices=SKILLS)
    ap.add_argument("mode", choices=["triggers", "tasks"])
    ap.add_argument("--baseline", help="git ref to compare against (e.g. a tag or commit)")
    ap.add_argument("--only", nargs="*", help="task ids to run")
    ap.add_argument("--runs", type=int, default=1, help="runs per item (3 gives a steadier trigger rate)")
    ap.add_argument("--model", help="model id for claude -p (default: the CLI's default)")
    ap.add_argument("--timeout", type=int, default=1800, help="seconds per claude call")
    ap.add_argument("--out", help="results and transcripts (default: <temp>/<skill>-evals)")
    ap.add_argument("--dry-run", action="store_true", help="build projects and print commands without calling claude")
    ap.add_argument("--workdir", help="where to build the throwaway projects (default: system temp); use it when "
                    "claude runs in a sandbox with its own /tmp")
    args = ap.parse_args()
    use_skill(args.skill)
    args.out = args.out or str(Path(tempfile.gettempdir()) / f"{NAME}-evals")
    if args.workdir:
        Path(args.workdir).mkdir(parents=True, exist_ok=True)
        tempfile.tempdir = str(Path(args.workdir).resolve())

    run = run_triggers if args.mode == "triggers" else run_tasks
    variants = {"current": skill_source(None)}
    if args.baseline:
        variants[f"baseline-{args.baseline}"] = skill_source(args.baseline)
    try:
        summary = {label: run(args, src, label) for label, src in variants.items()}
    except LimitReached as err:
        print(f"stopped: {err}. Transcripts so far are in {args.out}; run again after the limit resets.")
        return 2
    if args.baseline:
        shutil.rmtree(variants[f"baseline-{args.baseline}"].parents[1])
    if args.dry_run:
        return 0
    Path(args.out).mkdir(parents=True, exist_ok=True)
    result_file = Path(args.out) / f"{args.mode}-{time.strftime('%Y%m%d-%H%M%S')}.json"
    result_file.write_text(json.dumps(summary, ensure_ascii=False, indent=1))
    for label, rows in summary.items():
        print(f"{label}: {sum(r['pass'] for r in rows)}/{len(rows)} passed")
    print(f"results: {result_file}")
    return 0 if all(r["pass"] for rows in summary.values() for r in rows) else 1


if __name__ == "__main__":
    sys.exit(main())
