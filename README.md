# academic-skills

[![License: MIT](https://img.shields.io/badge/License-MIT-24292f.svg?style=flat-square)](LICENSE)
[![Agent Skills](https://img.shields.io/badge/Standard-Agent_Skills-24292f.svg?style=flat-square)](https://agentskills.io/)
[![Agent Plugins](https://img.shields.io/badge/Standard-Agent_Plugins-24292f.svg?style=flat-square)](https://agent-plugins.org/)
[![skills.sh](https://skills.sh/b/Shubin-Wei/academic-skills)](https://skills.sh/Shubin-Wei/academic-skills)
[![CI](https://github.com/Shubin-Wei/academic-skills/actions/workflows/ci.yml/badge.svg)](https://github.com/Shubin-Wei/academic-skills/actions/workflows/ci.yml)

English | [简体中文](README.zh-CN.md)

Your agent can already produce a report or a deck. These skills make it produce one that survives the reader who grades it: your school's or journal's rules, sources that can be checked, figures that carry the evidence, and text that reads like you wrote it.

Two agent skills for academic work in Chinese or English, in one repository: **academic-report** writes and checks course reports, theses and journal manuscripts as Word or LaTeX; **academic-ppt** builds research talks as PowerPoint with a rehearsal script in the notes. Both follow the open [Agent Skills](https://agentskills.io) and [Agent Plugins](https://agent-plugins.org/) formats (~520 passive frontmatter tokens total) and work with Claude Code, Codex, Antigravity, Gemini CLI, Cursor, GitHub Copilot, OpenCode and other agents that read `SKILL.md`.

| Skill | Use it for | You get |
|---|---|---|
| [academic-report](#academic-report) | course reports, literature reviews, lab reports, homework, proposals, reading and internship reports, theses, journal manuscripts | `.docx`, or LaTeX sources and `.pdf` |
| [academic-ppt](#academic-ppt) | group meetings, conference and course talks, journal clubs, proposal and thesis defences | `.pptx` with the full script in the notes |

## Quick Install

```bash
# Universal installer (auto-detects Claude Code, Codex, Antigravity, Cursor, Gemini CLI, etc.)
npx skills add Shubin-Wei/academic-skills -g

# Or install a single skill / current project only
npx skills add Shubin-Wei/academic-skills -g --skill academic-ppt
npx skills add Shubin-Wei/academic-skills

# Or via GitHub CLI (v2.90+)
gh skill install Shubin-Wei/academic-skills
```

<details>
<summary><strong>Native plugin &amp; manual installs (Claude Code, Codex, Antigravity, Gemini CLI, Cursor, Claude Web)</strong></summary>

- **Claude Code**:
  ```
  /plugin marketplace add Shubin-Wei/academic-skills
  /plugin install academic-report@academic-skills
  /plugin install academic-ppt@academic-skills
  ```
  On Claude Code 2.1.275+: `/plugin install academic-ppt --marketplace Shubin-Wei/academic-skills`.
- **OpenAI Codex CLI** (native plugin via `.codex-plugin/plugin.json` & `.agents/plugins/marketplace.json`):
  ```bash
  codex plugin marketplace add Shubin-Wei/academic-skills
  codex plugin add academic-skills@academic-skills
  ```
  Or per-skill via `$skill-installer install https://github.com/Shubin-Wei/academic-skills/tree/main/skills/academic-report`.
- **Antigravity CLI**:
  ```bash
  agy plugin install https://github.com/Shubin-Wei/academic-skills.git
  ```
- **Gemini CLI**:
  ```bash
  gemini skills install https://github.com/Shubin-Wei/academic-skills.git --path skills
  ```
- **Cursor / Agent Plugins clients** (uses root `plugin.json`): symlink or clone into `~/.cursor/plugins/local/academic-skills`, or run `npx skills add Shubin-Wei/academic-skills -a cursor`.
- **Claude.ai and Claude Desktop**: zip one skill folder (the folder itself at the top of the zip) and upload it in Settings. The questions, structure and writing rules work there as in a terminal agent; render checks need LibreOffice (and TeX for LaTeX reports).
- **Manual copy** — copy `skills/academic-report/`, `skills/academic-ppt/` or both into:

  | Agent | All projects | Current project |
  |---|---|---|
  | Claude Code | `~/.claude/skills/` | `.claude/skills/` |
  | Codex | `~/.agents/skills/` | `.agents/skills/` |
  | Antigravity | `~/.gemini/config/skills/` | `.agents/skills/` |
  | Gemini CLI | `~/.gemini/skills/` | `.agents/skills/` |
  | Cursor | `~/.cursor/skills/` | `.agents/skills/` |
  | GitHub Copilot | `~/.copilot/skills/` | `.agents/skills/` |
  | OpenCode | `~/.config/opencode/skills/` | `.agents/skills/` |

Start a new session after installing so the skills are loaded. Run `python3 skills/academic-report/scripts/doctor.py` or `python3 skills/academic-ppt/scripts/doctor.py` anytime to verify Python packages, render tools and fonts.

</details>

### What a session looks like

```text
You:   Write my 3,000-word course report on urban park cooling in Word; papers are in papers/.
Agent: Before writing, 3 quick choices (recommended first):
       1. Formatting rules: (a) Your school's guide/sample (recommended)  (b) Default GB/T 7714
       2. Front matter: Cover + Chinese abstract + References (recommended), or add TOC / English abstract?
       3. Citations: Author–year (recommended) or superscript numeric?
       [stops and waits — no files written yet]
You:   Use school_rules.pdf, default front matter, author–year. Save settings for next time.
Agent: [reads school_rules.pdf & papers/, saves .agents/academic-profile.md, proposes question-led outline]
You:   Outline looks good — draft it.
Agent: [writes in temp $WORKDIR → builds report.docx → runs audit_report.py (0 FAIL)
        → runs check_pdf.py page-by-page → verifies refs via Crossref → dual-pass review
        → delivers only report.docx in your folder + concise hand-in summary]
```

## Try the samples

After [installation](#quick-install), try either read-only request from a checkout of this repository.

- `$academic-report Review evals/academic-report/fixtures/flawed_report.md. Quote the three passages that most undermine the report's credibility. Leave the file unchanged.`
- `$academic-ppt Check evals/academic-ppt/fixtures/talk.pptx at 150 Chinese characters per minute. How much should I cut for a 10-minute slot including 2 minutes of Q&A? Timing only.`

For an offline check without an agent, run these commands from the repository root. The first uses the Python standard library. The second needs `python-pptx`.

```bash
python3 skills/academic-report/scripts/verify_refs.py examples/academic-report/latex/refs.bib --preview
python3 skills/academic-ppt/scripts/export_notes.py evals/academic-ppt/fixtures/talk.pptx --check --minutes 8
```

The preview lists six entries without contacting Crossref. The deck has 1,352 spoken characters excluding backup slides, about 9 min 1 sec. Cut at least 152 characters for an eight-minute talk and allow extra time for pauses.

New drafts normally start with a discussion. You can ask for an outline only, restrict edits to slide 3, or request a first draft using defaults without waiting for confirmation. Missing evidence stays explicit.

## academic-report

An agent skill for academic written reports: course reports, literature reviews, lab reports, homework, course design and project reports, research proposals, reading and internship reports, bachelor's and master's theses, and journal manuscripts, in Chinese or English.

![Example report built with academic-report](assets/academic-report/preview-en.png)

*The English example (simulated data) built with `build_docx.py` as a course report (top: cover, methods with a numbered equation, results with figure, note and three-line table, APA 7 reference list) and, from the same text, as a journal manuscript (bottom: title page, double spacing, line numbers, figure captions at the end). The Chinese example, in Word and LaTeX, is shown in the [Chinese README](README.zh-CN.md).*

### What changes when the skill is on

- **It asks before it writes.** The first reply is a few questions (Word or LaTeX, whose rules, which front matter, which citation style), each with a recommended answer, and then it waits. With your consent it saves the settings that do not change (school, rules, citation style, your corrections) to `.agents/academic-profile.md`, shared with academic-ppt, so it asks only what is new next time.
- **Structure comes before formatting.** The outline starts from the questions the report answers; you confirm it before any text is written.
- **Every fact can be traced.** Each borrowed statement is matched to a sentence in its source, and the reference list is checked against Crossref.
- **The text reads like the author's.** Filler, symmetrical padding, assistant phrasing and chat residue are rewritten into the report's own objects and evidence; facts, hedges and real step words are kept.
- **It checks before hand-in.** Audit scripts check the wording, citations and figure placement, and a render check goes through the PDF page by page; `evals/` tests the skill itself with real agent runs.

| Before | After |
|---|---|
| Urban parks play a crucial role in cooling cities. On summer afternoons, streets within about 300 m of large parks are cooler than streets farther away. | On summer afternoons, streets within about 300 m of large parks are cooler than streets farther away. |
| It is worth noting that small parks may also provide a degree of cooling to some extent. | Small parks may also provide some cooling. |

<details>
<summary><strong>Everything it handles</strong></summary>

- **Asks before writing**: the first reply is only questions, and the agent stops until you answer (no files, outline or text before that): LaTeX or Word; the school's writing rules, the journal's guide or a sample report to follow; cover, title page, declarations, abstracts, contents, acknowledgements and appendices; the citation style (GB/T 7714—2015 author–year or numeric, GB/T 7714—2025, APA 7, journal styles) and other language rules. For a journal manuscript it first asks for the target journal, its guide for authors and its template, and the journal's format wins. The answers go into a one-page rules sheet that the formatting and the checks follow.
- **Only the finished files**: by default only the `.docx`, or the LaTeX sources and `.pdf` (plus a PDF of the Word version when asked), go into your folder; the rules sheet, outline, source check, scripts and previews stay in a system temp folder, are shown to you in the conversation, and are exported only on request.
- **Structure before formatting**: an outline that starts from the questions the report answers; chapters are organised by question, not by paper, case or date; the outline and the first draft are confirmed for structure before any polishing.
- **Academic language**: formal register, no absolute claims, no defensive hedging, measurements kept apart from inferences and simulations, patterns told in words with only the key numbers (series of values go into tables); full-width Chinese quotes (set in a Chinese font in Word so they do not print as English quotes) kept apart from English quotes; none of the four traits of AI-style writing: empty safe words, symmetric build-up, over-smooth prose and an assistant's voice; no labels in place of explanation: a term's English name or abbreviation glossed once, no coined phrases in quotes, no words strung together with dashes; and no giveaways that show at a glance the writer did not write it: chat residue ("based on the materials you provided", "here is the revised"), unfilled placeholders ("University of X", "[insert figure]"), the writer's own work called "the provided data", or references and experience beyond what the writer has read and done.
- **Sources you can check**: every borrowed fact is traced to a quoted sentence; in-text citations and the reference list match one to one; numeric citations are superscript; reference entries are checked against Crossref; secondary citations are marked.
- **Figures that argue**: figures and tables only where they say more clearly than text, never added to fill space; classic figures cut from the original papers at 300 dpi with their source in the caption ("modified from …" when changed), data figures from real data drawn the way the field's journals draw them; the agent draws no flowcharts, roadmaps or schematic diagrams itself (these come from the literature or from you, or become a table); three-line tables, numbered equations, figures only between paragraphs; a table running over a page continues under "续表 n" / "Table n (continued)" with its header repeated and no caption, and the blocks of a large table split over pages are marked "continued on next page / from previous page".
- **Word without hand formatting**: `report.md` + `report.toml` → `.docx` with cover, Roman and Arabic page numbering, "title | chapter" running headers, native Word equations, three-line tables (split at page breaks under "续表", large tables in blocks), footnotes (1 2 or ① ②), cross-references, a table of contents field, "1.1" or "一、（一）" heading numbers, a keywords line at the margin, a title page and declaration, configurable heading fonts, indents and spacing, school `.dotx` templates, and a journal-manuscript mode (double spacing, line numbers, figure captions at the end).
- **LaTeX templates**: the user's school, course or journal template when there is one (with the submission options of common journal classes); otherwise two entry files sharing `reportstyle.sty` — `main.tex` (ctexbook, reports and theses with chapters) and `article.tex` (ctexart, short reports, lab reports and homework, with a header block and problem/solution environments) — with gbt7714 citations; biblatex output is read too.
- **Skeletons per document type**: course reports and reviews, theses, lab reports, homework, course design, research proposals, reading reports, internship reports and journal manuscripts.
- **Checks**: an audit of wording, the four AI-style traits, labels (glosses repeated, quoted phrases without a source, words joined by dashes), giveaways (chat residue, placeholders, emoji, Markdown marks left in Word or LaTeX), Chinese quotes (straight, unpaired, or in a Western font in Word), paragraphs crowded with numbers, heading punctuation, citations (including numbers not set as superscript), diagrams drawn in the document (TikZ, Mermaid, Word shapes, SmartArt), figure/table mentions (each float after its first mention) and reference entries without a closing full stop, with the abstract length and keyword count (reads `.md`, `.docx` and `.tex`), and a page check of the rendered PDF (a figure or table before its first mention, blank space over 3 cm outside chapter and section ends with the figure that did not fit, a figure alone on a page, a float inside a paragraph, a caption on a different page from its float, a float far from its first mention, a table running over without "续表", a keywords line indented or apart from its abstract, fallback fonts) with contact sheets.

</details>

### Requirements

```bash
pip install python-docx pymupdf matplotlib numpy pillow pypandoc_binary   # Python 3.11+
```

- Word equations are converted by pandoc (`pypandoc_binary` ships it).
- Rendering `.docx` needs LibreOffice; the table of contents is refreshed through LibreOffice's bundled Python (UNO).
- LaTeX needs TeX Live or TinyTeX with XeLaTeX, ctex, gbt7714 and latexmk. SimSun/SimHei and Times New Roman are used when installed, otherwise Fandol and TeX Gyre Termes.
- `verify_refs.py` needs network access to Crossref.

### Use

Tell the agent what you need:

- "Write my course report on … as a Word file, here are the course rules and the papers"
- "Turn these results into a thesis chapter in LaTeX"
- "Check the citations and layout of report.docx"

Or call it by name: `/academic-report` in Claude Code, `$academic-report` in Codex. The skill's documents are in Chinese; agents read them fine, and the report follows your language.

The scripts work on their own:

```bash
S=skills/academic-report/scripts
python3 $S/doctor.py                               # check Python, packages, pandoc/LibreOffice/LaTeX and fonts (--json)
python3 $S/build_docx.py report.toml               # report.md + report.toml → report.docx
python3 $S/audit_report.py report.md               # wording, number density, citations, figure/table mentions (.md, .docx, .tex; --blind, --json)
python3 $S/check_pdf.py report.docx --sheet        # render via LibreOffice, check pages, contact sheets (to a temp folder; --out, --json)
python3 $S/check_pdf.py main.pdf --pages 5-8       # LaTeX output; full-size PNGs of pages 5–8
python3 $S/verify_refs.py report.md                # reference list against Crossref + OpenAlex fallback, retraction & duplicate checks (.md, .txt, .bib, .docx; --json)
python3 $S/pdf_tools.py crop paper.pdf 4 0.08 0.12 0.92 0.55 fig.png   # cut a figure at 300 dpi
```

## academic-ppt

An agent skill for academic presentations: group meetings, conference talks, course presentations, thesis proposals and defences, in Chinese or English.

![Example slides generated with academic-ppt](assets/academic-ppt/preview-en.png)

*Sample slides from `examples/academic-ppt/example_build.py --lang en` (simulated data): flowchart + cleaned traverse, STIX formula + parameter schematic, direct-labeled threshold comparison, and multi-panel log-log scaling with paired bootstrap CI.*

### What changes when the skill is on

- **It asks what the talk is for.** Occasion, length, speaker and the finding you most want remembered come from you, with a recommended answer for each question; nothing is filled in with placeholders. With your consent the settings that do not change (speaker line, template, colour, speaking rate, your corrections) go into `.agents/academic-profile.md`, shared with academic-report, so the next talk starts with fewer questions.
- **The outline starts from one sentence.** The take-home message becomes the conclusion headline, the question gets its own slide, and the headlines read as one argument.
- **Figures are the evidence.** Paper figures are cut at 300 dpi and annotated where the comparison is; data are never swapped to make a result look cleaner.
- **The screen is written, the notes are spoken.** Slides use crisp academic phrases and scoped claims; the full rehearsal script sits in the notes, with nothing in it that the speaker could not say as their own.
- **It checks before hand-off.** An audit script checks type sizes, overflow, citations, template look and giveaways, a renderer shows every page, and `evals/` tests the skill itself with real agent runs.

<details>
<summary><strong>Everything it handles</strong></summary>

- **One message, one judgement per slide**: the outline starts from the sentence the audience should take home and the question it answers; the question gets its own slide, and the conclusion slide answers it point by point, ends with what it means or what comes next, and keeps the key figure on screen during questions.
- **Rhythmic, written-academic headlines**: data, location, method and raw-comparison slides use crisp academic noun phrases, while key findings and section closers use scoped written assertions—avoiding formulaic sentence headlines on every page and keeping colloquial/spoken phrasing in the speaker notes rather than on screen.
- **Structure before formatting**: you confirm the topic, the outline and the first draft; confirmed structure is revisited only when it changes. Group meetings get a light process, defences the full one.
- **The researcher's judgement**: before starting, the skill asks what you most want the audience to remember, what surprised you, and where you expect to be challenged; the script tells the choices and surprises, not only the results.
- **Reading published figures**: show matched detail crops with a locator, check axes and timing before comparing profiles, and distinguish observations from interpretations. See the [figure guide](skills/academic-ppt/references/paper-figures.md).
- **Figures as evidence**: figures from papers are cut at 300 dpi and annotated with accurate boxes, rings, leaders and labels; no AI-generated images.
- **Sources and citations**: every statement on screen and in the script is traced to a quoted sentence in its source; author–year citations on the slide, "Modified from …" for changed figures, a reference list in GB/T 7714—2015 or APA 7, and an automatic check that citations and the reference list match.
- **No giveaways**: nothing on screen or in the script shows at a glance that the speaker did not write it: no chat residue ("based on the materials you provided", "here is the revised"), unfilled placeholders ("University of X", "[insert figure]"), timing or production labels in the notes, or the speaker's own work called "this study"; every reference, term and experience in the script is one the speaker can answer for.
- **Rehearse from a script, speak from cues**: a full script in the notes of each slide for rehearsal and timing, and a cue sheet (time, headline, opening line per slide) to speak from.
- **No AI-template look**: layout follows the content; no big-number tiles, accent-bar cards, icons and emoji, gradients and glow, mood pictures or fake charts; no repeating similar takeaway strips, corner badges or copy-pasted text columns in the exact same position across slides; no "Label: one long sentence" bullet rows or buzzwords; varied density and one focus per slide.
- **Building blocks for research talks**: side-by-side figure comparisons (titled directly by condition/period rather than journal-style `(a)(b)` letters), flowcharts with the data and parameters of each step, spotlight and partial-dim slides, question slides, section dividers for long talks, three-line tables with a highlighted row, formulas in a LaTeX-like STIX font. A compact accent top banner with section names frames a white evidence canvas (a banner-free layout is available, and institution templates are respected).
- **Checks**: an audit script for font sizes, word counts, overflow, overlap, stretched images, missing notes, headlines, citations, bold lines competing with the headline, the AI look and giveaways; a render script for contact sheets, full-size pages and font fallback.

</details>

### Requirements

The scripts need Python 3.9+:

```bash
pip install python-pptx Pillow PyMuPDF matplotlib numpy
```

Render checks also need LibreOffice and poppler-utils (`pdftoppm`, `pdffonts`, `pdftotext`), or PowerPoint with pywin32 on Windows. Chinese talks need Microsoft YaHei (or Source Han Sans) installed, otherwise line breaks in the render differ from PowerPoint. Some agent sandboxes forbid Unix sockets and LibreOffice then fails to start; run the render command in a normal terminal.

### Use

Tell the agent what you need; it calls the skill from its description:

- "Make slides for a 15-minute conference talk on my paper"
- "Prepare a group-meeting update on these results"
- "Review and improve this deck: talk.pptx"

You can also call it by name: `/academic-ppt` in Claude Code, `$academic-ppt` in Codex.

The skill asks first whenever key details are uncertain (occasion, length, presenter info, scope, template, or output filename), confirms the outline in chat, and outputs **only the `.pptx` file** (with full speaker notes embedded inside; intermediate crops, build scripts and previews stay in a temporary directory and are cleaned up). Extra files such as `讲稿.md`, `提示词.md` or source-check tables are exported only when you ask for them. The skill's own documents are in Chinese; agents read them fine, and the slides and script follow the language of your talk.

The scripts also work on their own:

```bash
S=skills/academic-ppt/scripts
python3 $S/doctor.py                               # check Python, packages, LibreOffice/poppler and fonts (--json)
python3 $S/audit_deck.py talk.pptx                 # audit (--json for structured output)
python3 $S/slide_text.py talk.pptx --headlines     # Ghost Deck title chain (--json for structured slide extraction)
python3 $S/render_preview.py talk.pptx             # contact sheet; --full for every page
python3 $S/export_notes.py talk.pptx --check       # estimate duration without writing markdown files (--json)
python3 $S/export_notes.py talk.pptx --cues        # export the script and the cue sheet, estimate the duration; --stamp adds times
python3 $S/pdf_tools.py pages paper.pdf 3 6        # browse a paper's figures
python3 $S/pdf_tools.py crop paper.pdf 5 0.08 0.10 0.92 0.55 fig.png
python3 examples/academic-ppt/example_build.py demo --lang en # a complete example talk on simulated data (default Chinese)
python3 $S/inspect_template.py school.pptx         # layouts and decorations of a school template
```

### Customise

- Colours and language: `ppt_helpers.configure(accent="1C3D5A", accent2="C55A11", lang="en")`.
- Institution template: `ppt_helpers.new_presentation("template.pptx")` keeps the template's masters and removes its sample slides.
- Audit thresholds: see the list of checks at the top of `audit_deck.py`; allowed fonts with `--fonts`.

## Remembering your settings and terminology

Both skills read `.agents/academic-profile.md` in your project when it exists: your name and institution, the writing rules and template you follow, the citation style, the speaker line and slide template, a **shared terminology glossary** (so term translations and symbols stay consistent across reports and talks), and corrections you gave earlier. They then ask only what is new. The file is created only when you agree, after the first set of questions, and is the one file besides the deliverables that the skills write into your folder.

## Evaluating and validating the skills

`scripts/validate_skills.py` checks Agent Skills frontmatter, passive token footprint, local file references, and manifest version parity (run automatically in GitHub Actions CI alongside `python -m pytest tests`). `evals/` checks the skills themselves with real agent runs: for each skill, 20 requests test whether the description fires and stays quiet on near misses, and task scenarios check what an agent with the skill does, for example that the first reply only asks, that a review leaves the file untouched, and that a finished file passes the audit. They call `claude -p` and use your model quota; see [evals/README.md](evals/README.md).

```bash
python3 scripts/validate_skills.py
python3 -m pytest tests
python3 evals/run_evals.py academic-report triggers --runs 3
python3 evals/run_evals.py academic-ppt tasks --baseline <older commit>
```

## Layout

```
skills/academic-report/
  SKILL.md                 process, confirmation points, rules
  agents/openai.yaml       display name and default prompt for Codex
  references/
    intake.md              questionnaire, rules sheet, defaults
    structure.md           structures by genre, introduction, discussion, headings, length
    language.md            Chinese and English academic register, punctuation and quotes, numbers and units, AI-style traits, giveaways
    citations.md           in-text citations, figure sources, reference lists, checking entries
    figures-tables.md      choosing and cutting figures, drawing data figures; captions, tables, equations, placement
    word.md                report.md syntax, report.toml fields, school templates
    latex.md               LaTeX template options, bibliography, floats
    templates.md           rules sheet, outline, source check, notes, review prompts, hand-in checklist
  scripts/                 doctor.py, build_docx.py (+ report_md.py, docx_ooxml.py), audit_report.py (+ audit_read.py, audit_language.py),
                           check_pdf.py (+ lo_export.py), verify_refs.py, pdf_tools.py
  assets/
    docx/                  starter report.toml and report.md
    latex/zh/              main.tex (chapters), article.tex (no chapters), reportstyle.sty, chapters/, refs.bib
skills/academic-ppt/
  SKILL.md                    process, confirmation points, rules
  agents/openai.yaml          display name and default prompt for Codex
  references/
    design-and-figures.md     slide anatomy, headlines, type sizes, colour, layouts, banned styles, figures, field patterns
    paper-figures.md          matched details, profile comparisons and visual checks
    script-and-citations.md   speaker notes, timing, Q&A prep, on-slide citations and reference list
    templates.md              outline, source check, notes, Q&A, confirmation questions, review prompts, literature brief
  scripts/
    doctor.py                 environment and font diagnostics
    ppt_helpers.py            python-pptx helpers
    talk_skeleton.py          starting point of a build script
    recipes.py                concise helper patterns cookbook
    inspect_template.py       layouts, decorations and prompt text of a school template
    slide_text.py             read-only .pptx/.potx inspector (--headlines, --json)
    audit_deck.py             audit
    render_preview.py         rendering and font check
    export_notes.py           script and cue-sheet export, timing (--stamp saves a timed rehearsal copy, --json)
    pdf_tools.py              paper browsing and figure cutting
scripts/validate_skills.py  Agent Skills frontmatter, link, syntax, context-bill and manifest validator
CITATION.cff                citation metadata (CFF 1.2.0)
examples/academic-report/   example report (simulated data, real references): docx/, latex/, docx-en/, scripts/
examples/academic-ppt/      example_build.py: a complete example talk on simulated data
evals/                      behaviour evals per skill and run_evals.py
tests/                      python -m pytest tests
plugin.json                 open Agent Plugins 1.0.0 manifest
.claude-plugin/             Claude Code marketplace listing both skills as plugins
.codex-plugin/              Codex CLI native plugin manifest (+ .agents/plugins/marketplace.json)
.github/workflows/ci.yml    CI running skill validation and pytest
```

## Acknowledgements

The skill draws on these open-source projects, adapted from experience with real course reports, theses and manuscripts:
[WenyuChiou/academic-writing-skills](https://github.com/WenyuChiou/academic-writing-skills) (claim–evidence alignment, change classes),
[bahayonghang/academic-writing-skills](https://github.com/bahayonghang/academic-writing-skills) (Chinese thesis checks),
[Gostyan/docx-skill-4-cn-paper](https://github.com/Gostyan/docx-skill-4-cn-paper) (Chinese Word formatting, equations in borderless tables),
[op7418/Humanizer-zh](https://github.com/op7418/Humanizer-zh) and [blader/humanizer](https://github.com/blader/humanizer) (AI-style patterns),
[lmcggg/graduate-thesis-polish-and-write-skill](https://github.com/lmcggg/graduate-thesis-polish-and-write-skill) (following a sample thesis),
[dvdsosa/scientific-writing-skills](https://github.com/dvdsosa/scientific-writing-skills),
[zepinglee/gbt7714-bibtex-style](https://github.com/zepinglee/gbt7714-bibtex-style) (GB/T 7714 BibTeX styles, used by the LaTeX template),
[laocao521/zh-course-paper-skill](https://github.com/laocao521/zh-course-paper-skill) (Chinese course-paper skill, cover toggle),
[CCandle/CarlosTexArt](https://github.com/CCandle/CarlosTexArt) (light ctexart report template, PDF cover),
and the lab report, homework, thesis and journal templates in the [Overleaf gallery](https://www.overleaf.com/latex/templates) (document skeletons and journal submission options).

Layout evidence: Alley, M., & Neeley, K. A. (2005). Rethinking the design of presentation slides: A case for sentence headlines and visual evidence. Technical Communication, 52(4), 417–426. Alley, M., Schreiber, M., Ramsdell, K., & Muffo, J. (2006). How the design of headlines in presentation slides affects audience retention. Technical Communication, 53(2), 225–234. Garner, J. K., & Alley, M. (2013). How the design of presentation slides affects audience comprehension: A case for the assertion–evidence approach. International Journal of Engineering Education, 29(6), 1564–1579. Naegle, K. M. (2021). Ten simple rules for effective presentation slides. PLoS Computational Biology, 17(12), e1009554.

The skill also draws on these open-source skills, adapted from experience with real academic talks:
[anthropics/skills (pptx)](https://github.com/anthropics/skills),
[Gabberflast/academic-pptx-skill](https://github.com/Gabberflast/academic-pptx-skill),
[ForgerWise/academic-paper-slides](https://github.com/ForgerWise/academic-paper-slides),
[pic-wang/academic-pptx-skill](https://github.com/pic-wang/academic-pptx-skill),
[PHY041/claude-skill-academic-ppt](https://github.com/PHY041/claude-skill-academic-ppt),
[obra/superpowers](https://github.com/obra/superpowers),
[K-Dense-AI/claude-scientific-skills](https://github.com/K-Dense-AI/claude-scientific-skills),
[Imbad0202/academic-research-skills](https://github.com/Imbad0202/academic-research-skills),
[Master-cai/Research-Paper-Writing-Skills](https://github.com/Master-cai/Research-Paper-Writing-Skills),
[gulucaptain/Best-Paper-Writing-Skill](https://github.com/gulucaptain/Best-Paper-Writing-Skill),
[fakerqwq/social-science-paper-writing-skill](https://github.com/fakerqwq/social-science-paper-writing-skill),
[M1n-n9/academic-ppt-master](https://github.com/M1n-n9/academic-ppt-master),
[chuspeeism/dashi-ppt-skill](https://github.com/chuspeeism/dashi-ppt-skill),
[Chen-Po/research-slides-skill](https://github.com/Chen-Po/research-slides-skill),
[xiaohan-2005/research-slides](https://github.com/xiaohan-2005/research-slides).

## License

MIT, see [LICENSE](LICENSE).
