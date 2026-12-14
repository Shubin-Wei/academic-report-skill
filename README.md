# academic-report

English | [简体中文](README.zh-CN.md)

An agent skill for academic written reports: course reports, literature reviews, lab reports, homework, course design and project reports, research proposals, reading and internship reports, bachelor's and master's theses, and journal manuscripts, in Chinese or English. It follows the open [Agent Skills](https://agentskills.io) format and works with Claude Code, Codex, Antigravity (agy), Gemini CLI, Cursor, GitHub Copilot, OpenCode and other agents that read `SKILL.md`.

![Example report built with academic-report](assets/preview-en.png)

*The English example (simulated data) built with `build_docx.py` as a course report (top: cover, methods with a numbered equation, results with figure, note and three-line table, APA 7 reference list) and, from the same text, as a journal manuscript (bottom: title page, double spacing, line numbers, figure captions at the end). The Chinese example, in Word and LaTeX, is shown in the [Chinese README](README.zh-CN.md).*

It runs the whole process, not only the typesetting:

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

## Install

### With the skills CLI (recommended)

```bash
npx skills add Shubin-Wei/academic-report-skill -g     # user level, available in every project
npx skills add Shubin-Wei/academic-report-skill        # current project only
```

Pick agents with `-a`, for example `-a claude-code -a codex`. Update with `npx skills update`, remove with `npx skills remove academic-report`.

### With the agent's own installer

- **Claude Code**:

  ```
  /plugin marketplace add Shubin-Wei/academic-report-skill
  /plugin install academic-report@academic-report
  ```

- **Codex**:

  ```
  $skill-installer install https://github.com/Shubin-Wei/academic-report-skill/tree/main/skills/academic-report
  ```

### By hand

Copy `skills/academic-report/` into:

| Agent | All projects | Current project |
|---|---|---|
| Claude Code | `~/.claude/skills/` | `.claude/skills/` |
| Codex | `~/.agents/skills/` | `.agents/skills/` |
| Antigravity | `~/.gemini/config/skills/` | `.agents/skills/` |
| Gemini CLI | `~/.gemini/skills/` | `.agents/skills/` |
| Cursor | `~/.cursor/skills/` | `.agents/skills/` |
| GitHub Copilot | `~/.copilot/skills/` | `.agents/skills/` |
| OpenCode | `~/.config/opencode/skills/` | `.agents/skills/` |

Start a new session after installing.

### Requirements

```bash
pip install python-docx pymupdf matplotlib numpy pillow pypandoc_binary   # Python 3.11+
```

- Word equations are converted by pandoc (`pypandoc_binary` ships it).
- Rendering `.docx` needs LibreOffice; the table of contents is refreshed through LibreOffice's bundled Python (UNO).
- LaTeX needs TeX Live or TinyTeX with XeLaTeX, ctex, gbt7714 and latexmk. SimSun/SimHei and Times New Roman are used when installed, otherwise Fandol and TeX Gyre Termes.
- `verify_refs.py` needs network access to Crossref.

## Use

Tell the agent what you need:

- "Write my course report on … as a Word file, here are the course rules and the papers"
- "Turn these results into a thesis chapter in LaTeX"
- "Check the citations and layout of report.docx"

Or call it by name: `/academic-report` in Claude Code, `$academic-report` in Codex. The skill's documents are in Chinese; agents read them fine, and the report follows your language.

The scripts work on their own:

```bash
S=skills/academic-report/scripts
python $S/build_docx.py report.toml               # report.md + report.toml → report.docx
python $S/audit_report.py report.md               # wording, number density, citations, figure/table mentions (.md, .docx, .tex)
python $S/check_pdf.py report.docx --sheet        # render via LibreOffice, check pages, contact sheets (to a temp folder; --out)
python $S/check_pdf.py main.pdf --pages 5-8       # LaTeX output; full-size PNGs of pages 5–8
python $S/verify_refs.py report.md                # reference list against Crossref (.md, .txt, .bib)
python $S/pdf_tools.py crop paper.pdf 4 0.08 0.12 0.92 0.55 fig.png   # cut a figure at 300 dpi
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
  scripts/                 build_docx.py (+ report_md.py, docx_ooxml.py), audit_report.py (+ audit_read.py, audit_language.py), check_pdf.py
                           (+ lo_export.py), verify_refs.py, pdf_tools.py
  assets/
    docx/                  starter report.toml and report.md
    latex/zh/              main.tex (chapters), article.tex (no chapters), reportstyle.sty, chapters/, refs.bib
examples/                  one report (simulated data, real references): docx/ and latex/ in Chinese, docx-en/ in English as
                           a course report and a journal manuscript; scripts/ draws the figures and these previews
tests/                     python -m pytest tests
.claude-plugin/            Claude Code plugin manifest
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

## License

MIT, see [LICENSE](LICENSE).
