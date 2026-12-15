# Evals

`tests/` checks the scripts. These evals check the skills themselves: whether an agent picks a skill up for the
right requests, and whether an agent that has it does the job the way its `SKILL.md` says. They run real
`claude -p` sessions, so they cost model usage; nothing here runs in CI.

| Path | What it holds |
|---|---|
| `<skill>/triggers.json` | 20 requests: 10 that should load the skill, 10 near misses that should not (for academic-report: slides, posters, e-mail, translation; for academic-ppt: written reports, pitches, sharing sessions, posters) |
| `<skill>/tasks.json` | task scenarios with checks graded from the transcript and the files the agent leaves |
| `<skill>/fixtures/` | input files copied into each task's `inputs/`, or to a given path under `"placed"` |
| `run_evals.py` | builds a throwaway project per run, calls `claude -p`, grades, writes results and transcripts |

```bash
python evals/run_evals.py academic-report triggers --runs 3          # trigger rate per request
python evals/run_evals.py academic-ppt tasks                         # every task once
python evals/run_evals.py academic-report tasks --only review-existing --runs 3
python evals/run_evals.py academic-ppt tasks --baseline <commit>    # the same tasks against an older version
python evals/run_evals.py academic-report tasks --dry-run            # build the projects, call nothing
```

Each run copies the skill to `.claude/skills/<name>-eval/` in a fresh project, so an installed copy of the same
skill would compete for the trigger: remove it for the run (`npx skills remove <name>` or move the folder).
Tasks run with `--permission-mode bypassPermissions` inside that project. If your `claude` command runs in a
sandbox with its own `/tmp`, pass `--workdir` with a directory the sandbox can see, or the session starts in your
home directory without the skill. Results and transcripts go to `$TMPDIR/<skill>-evals/` (or `--out`).

The runs share your model usage. When a reply says the usage limit is reached, the runner stops with exit code 2
instead of grading empty replies; run again after the limit resets. Task runs that write whole documents take
dozens of turns each, so start with `triggers` and the intake tasks.

A check names something the skill promises and the transcript or output can show: `no_writes` (the first reply
only asks), `asks_questions` (numbered questions with a recommended option), `ran_command`, `file_unchanged`,
`only_files` (only finished files in `out/`), `audit_pass` (the skill's own audit exits 0), `no_giveaways`,
`text_contains` / `text_lacks`, `reply_matches` / `reply_not_matches`. Writing quality beyond these needs a
person reading the output; the transcripts are kept for that.
