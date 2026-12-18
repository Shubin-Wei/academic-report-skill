"""Tests for skill spec validation, multi-agent manifests, doctor scripts, and --json audit outputs."""
import json
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
REPORT_SCRIPTS = ROOT / "skills" / "academic-report" / "scripts"
PPT_SCRIPTS = ROOT / "skills" / "academic-ppt" / "scripts"


def test_validate_skills_passes_and_json_schema():
    res = subprocess.run(
        [sys.executable, str(ROOT / "scripts" / "validate_skills.py"), "--json"],
        capture_output=True,
        text=True,
    )
    assert res.returncode == 0, res.stdout + res.stderr
    data = json.loads(res.stdout)
    assert data["status"] == "pass"
    assert data["errors"] == []
    assert data["warnings"] == []
    assert data["version"]
    names = {s["name"] for s in data["skills"]}
    assert names == {"academic-report", "academic-ppt"}
    assert data["total_passive_tokens_est"] < 1000


@pytest.mark.parametrize(
    "skill,script",
    [
        ("academic-report", REPORT_SCRIPTS / "doctor.py"),
        ("academic-ppt", PPT_SCRIPTS / "doctor.py"),
    ],
)
def test_doctor_runs_offline_and_returns_valid_json(skill, script):
    res = subprocess.run([sys.executable, str(script), "--json"], capture_output=True, text=True)
    # Exit code may be 0 or 1 depending on host packages, never crash (2/traceback)
    assert res.returncode in (0, 1), res.stderr
    data = json.loads(res.stdout)
    assert data["skill"] == skill
    assert data["status"] in ("ok", "warn", "fail")
    assert isinstance(data["checks"], list) and len(data["checks"]) >= 5
    # Offline by default: no network check unless --check-network is passed
    assert all(c["category"] != "network" for c in data["checks"])


def test_audit_report_json_and_new_ai_tells(tmp_path):
    bad = tmp_path / "bad.md"
    bad.write_text(
        "# 结论\n\n"
        "并非要否定前人工作，而是本研究换了观测方法。这正是城市绿地降温的关键所在。\n",
        encoding="utf-8",
    )
    res = subprocess.run(
        [sys.executable, str(REPORT_SCRIPTS / "audit_report.py"), str(bad), "--json"],
        capture_output=True,
        text=True,
    )
    assert res.returncode == 0, res.stderr  # only WARN, no FAIL
    data = json.loads(res.stdout)
    assert data["status"] == "warn"
    assert data["fail_count"] == 0
    assert data["warn_count"] >= 2
    msgs = "\n".join(f["message"] for f in data["findings"])
    assert "并非要否定" in msgs
    assert "这正是" in msgs

    # English mic-drop / staging tells
    bad_en = tmp_path / "bad_en.md"
    bad_en.write_text(
        "# Conclusion\n\n"
        "At its core, this matters because parks cool streets. Let that sink in.\n",
        encoding="utf-8",
    )
    res_en = subprocess.run(
        [sys.executable, str(REPORT_SCRIPTS / "audit_report.py"), str(bad_en), "--lang", "en", "--json"],
        capture_output=True,
        text=True,
    )
    assert res_en.returncode == 0, res_en.stderr
    data_en = json.loads(res_en.stdout)
    assert data_en["warn_count"] >= 3

    # Clean academic prose triggers zero findings (no typed CJK-digit spaces in Word/Markdown)
    clean = tmp_path / "clean.md"
    clean.write_text(
        "# 结果\n\n"
        "大型公园边界外300 m内午后气温低于周边街区，特征衰减距离约为166 m。\n",
        encoding="utf-8",
    )
    res_ok = subprocess.run(
        [sys.executable, str(REPORT_SCRIPTS / "audit_report.py"), str(clean), "--json"],
        capture_output=True,
        text=True,
    )
    assert res_ok.returncode == 0, res_ok.stderr
    data_ok = json.loads(res_ok.stdout)
    assert data_ok["status"] == "pass"
    assert data_ok["fail_count"] == 0
    assert data_ok["warn_count"] == 0


def test_audit_deck_json_output(tmp_path):
    pptx = pytest.importorskip("pptx")
    prs = pptx.Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.notes_slide.notes_text_frame.text = "这里是根据您提供的资料整理的演示稿内容。" * 2
    deck = tmp_path / "giveaway.pptx"
    prs.save(deck)

    res = subprocess.run(
        [sys.executable, str(PPT_SCRIPTS / "audit_deck.py"), str(deck), "--json"],
        capture_output=True,
        text=True,
    )
    assert res.returncode == 1, res.stdout + res.stderr
    data = json.loads(res.stdout)
    assert data["status"] == "fail"
    assert data["fail_count"] >= 1
    assert data["slides"] == 1
    assert any("根据您" in m or "对话残留" in m for m in data["fails"]), data["fails"]


def test_ppt_slide_text_and_export_notes_json():
    pytest.importorskip("pptx")
    deck = ROOT / "evals" / "academic-ppt" / "fixtures" / "talk.pptx"
    res1 = subprocess.run([sys.executable, str(PPT_SCRIPTS / "slide_text.py"), str(deck), "--json"],
                          capture_output=True, text=True)
    assert res1.returncode == 0, res1.stderr
    d1 = json.loads(res1.stdout)
    assert d1["file"] == "talk.pptx" and len(d1["slides"]) >= 5

    res2 = subprocess.run([sys.executable, str(PPT_SCRIPTS / "export_notes.py"), str(deck), "--check", "--json"],
                          capture_output=True, text=True)
    assert res2.returncode == 0, res2.stderr
    d2 = json.loads(res2.stdout)
    assert d2["main_units"] == 1352 and d2["unit"] == "chars"
