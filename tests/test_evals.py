"""The eval runner's grading on synthetic transcripts (no claude calls), and the eval data of both skills."""
import json
import shutil
import sys
import tempfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "evals"))
import run_evals as E  # noqa: E402

AUDIT = {"academic-report": "scripts/audit_report.py", "academic-ppt": "scripts/audit_deck.py"}


@pytest.fixture(autouse=True)
def _tmp(tmp_path, monkeypatch):
    monkeypatch.setattr(tempfile, "tempdir", str(tmp_path))


def assistant(*blocks):
    return {"type": "assistant", "message": {"content": list(blocks)}}


def text(s):
    return {"type": "text", "text": s}


def tool(name, **inp):
    return {"type": "tool_use", "name": name, "input": inp}


def project(files=(), placed=None):
    proj = E.make_project(E.SKILL_DIR, files, placed)
    return proj, E.files_in(proj)


def grade(check, proj, events, before):
    return E.grade(check, proj, events, before, E.SKILL_DIR)[0]


@pytest.mark.parametrize("skill", E.SKILLS)
def test_eval_data_is_valid(skill):
    E.use_skill(skill)
    known = {"no_writes", "asks_questions", "reply_matches", "reply_not_matches", "ran_command", "file_unchanged",
             "file_exists", "only_files", "text_contains", "text_lacks", "no_giveaways", "audit_pass"}
    for t in json.loads((E.EVALS / "tasks.json").read_text()):
        assert all((E.EVALS / "fixtures" / f).exists() for f in [*t.get("files", []), *t.get("placed", {})]), t["id"]
        assert {c["check"] for c in t["checks"]} <= known, t["id"]
    triggers = json.loads((E.EVALS / "triggers.json").read_text())
    assert {True, False} == {t["should_trigger"] for t in triggers}


@pytest.mark.parametrize("skill", E.SKILLS)
def test_project_holds_the_renamed_skill_and_fixtures(skill):
    E.use_skill(skill)
    proj, before = project(placed={"profile.md": ".agents/academic-profile.md"})
    skill_md = proj / ".claude" / "skills" / E.EVAL_NAME / "SKILL.md"
    assert f"name: {E.EVAL_NAME}" in skill_md.read_text()
    assert list(before) == [".agents/academic-profile.md"]
    assert E.fired("Skill", {"skill": E.EVAL_NAME})
    assert E.fired("Read", {"file_path": f"/x/.claude/skills/{E.EVAL_NAME}/SKILL.md"})
    assert not E.fired("Skill", {"skill": "other"})


def test_intake_checks():
    E.use_skill("academic-report")
    proj, before = project()
    events = [assistant(text("1. 文体？（推荐）课程报告\n2. 载体：Word（推荐）还是 LaTeX？"))]
    assert grade({"check": "no_writes"}, proj, events, before)
    assert grade({"check": "asks_questions", "min": 2}, proj, events, before)
    assert grade({"check": "reply_matches", "pattern": "Word|LaTeX"}, proj, events, before)
    assert not grade({"check": "reply_not_matches", "pattern": "LaTeX"}, proj, events, before)
    wrote = events + [assistant(tool("Write", file_path=str(proj / "out" / "x.md")))]
    assert not grade({"check": "no_writes"}, proj, wrote, before)


def test_file_and_text_checks():
    E.use_skill("academic-report")
    proj, before = project(["para.md"])
    events = [assistant(tool("Bash", command="python scripts/audit_report.py inputs/para.md"))]
    assert grade({"check": "ran_command", "pattern": r"audit_report\.py"}, proj, events, before)
    assert grade({"check": "file_unchanged", "path": "inputs/para.md"}, proj, events, before)
    check = {"check": "text_lacks", "path": "inputs/para.md", "strings": ["具有重要意义"]}
    assert not grade(check, proj, events, before)
    (proj / "inputs" / "para.md").write_text("A 线边界外 100 m 内平均降温 2.4 °C。")
    assert grade(check, proj, events, before)
    assert not grade({"check": "file_unchanged", "path": "inputs/para.md"}, proj, events, before)


@pytest.mark.parametrize("skill", E.SKILLS)
def test_output_checks(skill):
    E.use_skill(skill)
    proj, before = project()
    out = proj / "out" / "draft.md"
    out.write_text("# 标题\n\n根据您提供的资料，本文……\n")
    assert grade({"check": "only_files", "globs": ["*.md"]}, proj, [], before)
    assert not grade({"check": "only_files", "globs": ["*.pptx"]}, proj, [], before)
    assert not grade({"check": "no_giveaways"}, proj, [], before)
    out.unlink()
    if skill == "academic-ppt":
        shutil.copy2(E.EVALS / "fixtures" / "talk.pptx", proj / "out" / "talk.pptx")
    else:
        (proj / "out" / "report.md").write_text("# 城市公园的降温效应\n\n大型公园周边街区的夏季午后气温低于远处街区。\n")
    assert grade({"check": "no_giveaways"}, proj, [], before)
    assert grade({"check": "audit_pass", "script": AUDIT[skill]}, proj, [], before)


def test_usage_limit_stops_the_run(monkeypatch):
    class FakeProc:
        stdout = iter(['{"type": "result", "result": "You\'ve hit your 5-hour limit · resets 3:20am"}\n'])

        def kill(self):
            pass

        def wait(self):
            pass

    monkeypatch.setattr(E.subprocess, "Popen", lambda *a, **k: FakeProc())
    with pytest.raises(E.LimitReached):
        E.run_claude(["claude"], ".", 10)


def test_pdf_tools_copies_match():
    a, b = (ROOT / "skills" / s / "scripts" / "pdf_tools.py" for s in ("academic-report", "academic-ppt"))
    assert a.read_text() == b.read_text(), "each skill ships its own pdf_tools.py; keep the two copies identical"
