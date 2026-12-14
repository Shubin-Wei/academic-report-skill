# academic-ppt

English | [简体中文](README.zh-CN.md)

An agent skill for academic presentations: group meetings, conference talks, course presentations, thesis proposals and defences, in Chinese or English. It follows the open [Agent Skills](https://agentskills.io) format and works with Claude Code, Codex, Antigravity (agy), Gemini CLI, Cursor, GitHub Copilot, OpenCode and other agents that read `SKILL.md`.

![Example slides generated with academic-ppt](assets/preview-en.png)

*Sample slides from `examples/example_build.py --lang en` (simulated data): flowchart + cleaned traverse, STIX formula + parameter schematic, direct-labeled threshold comparison, and multi-panel log-log scaling with paired bootstrap CI.*

It does more than generate slides. It runs the whole process:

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

## Install

### With the skills CLI (recommended)

The [skills](https://github.com/vercel-labs/skills) CLI detects which agents you have and installs the skill into each one's folder. It needs Node.js.

```bash
npx skills add Shubin-Wei/academic-ppt-skill -g     # user level, available in every project
npx skills add Shubin-Wei/academic-ppt-skill        # current project only
```

Pick agents with `-a`, for example `-a codex -a antigravity`. Common agent names: `claude-code`, `codex`, `antigravity`, `gemini-cli`, `cursor`, `github-copilot`, `opencode`. Update with `npx skills update`, remove with `npx skills remove academic-ppt`.

### With the agent's own installer

- **Claude Code**: run

  ```
  /plugin marketplace add Shubin-Wei/academic-ppt-skill
  /plugin install academic-ppt@academic-ppt
  ```

- **Codex**: type

  ```
  $skill-installer install https://github.com/Shubin-Wei/academic-ppt-skill/tree/main/skills/academic-ppt
  ```

### By hand

Download this repository and copy the `skills/academic-ppt/` folder into:

| Agent | All projects | Current project |
|---|---|---|
| Claude Code | `~/.claude/skills/` | `.claude/skills/` |
| Codex | `~/.agents/skills/` | `.agents/skills/` |
| Antigravity | `~/.gemini/config/skills/` | `.agents/skills/` |
| Gemini CLI | `~/.gemini/skills/` | `.agents/skills/` |
| Cursor | `~/.cursor/skills/` | `.agents/skills/` |
| GitHub Copilot | `~/.copilot/skills/` | `.agents/skills/` |
| OpenCode | `~/.config/opencode/skills/` | `.agents/skills/` |

Start a new session after installing so that the skill is loaded.

### Requirements

The scripts need Python 3.9+:

```bash
pip install python-pptx Pillow PyMuPDF matplotlib numpy
```

Render checks also need LibreOffice and poppler-utils (`pdftoppm`, `pdffonts`, `pdftotext`), or PowerPoint with pywin32 on Windows. Chinese talks need Microsoft YaHei (or Source Han Sans) installed, otherwise line breaks in the render differ from PowerPoint. Some agent sandboxes forbid Unix sockets and LibreOffice then fails to start; run the render command in a normal terminal.

## Use

Tell the agent what you need; it calls the skill from its description:

- "Make slides for a 15-minute conference talk on my paper"
- "Prepare a group-meeting update on these results"
- "Review and improve this deck: talk.pptx"

You can also call it by name: `/academic-ppt` in Claude Code, `$academic-ppt` in Codex.

The skill asks first whenever key details are uncertain (occasion, length, presenter info, scope, template, or output filename), confirms the outline in chat, and outputs **only the `.pptx` file** (with full speaker notes embedded inside; intermediate crops, build scripts and previews stay in a temporary directory and are cleaned up). Extra files such as `讲稿.md`, `提示词.md` or source-check tables are exported only when you ask for them. The skill's own documents are in Chinese; agents read them fine, and the slides and script follow the language of your talk.

The scripts also work on their own:

```bash
S=skills/academic-ppt/scripts
python $S/audit_deck.py talk.pptx              # audit
python $S/render_preview.py talk.pptx           # contact sheet; --full for every page
python $S/export_notes.py talk.pptx --check     # estimate duration without writing markdown files
python $S/export_notes.py talk.pptx --cues      # export the script and the cue sheet, estimate the duration; --stamp adds times
python $S/pdf_tools.py pages paper.pdf 3 6      # browse a paper's figures
python $S/pdf_tools.py crop paper.pdf 5 0.08 0.10 0.92 0.55 fig.png
python examples/example_build.py demo --lang en # a complete example talk on simulated data (default Chinese)
python $S/inspect_template.py school.pptx       # layouts and decorations of a school template
```

## Layout

```
skills/academic-ppt/
  SKILL.md                    process, confirmation points, rules
  agents/openai.yaml          display name and default prompt for Codex
  references/
    design-and-figures.md     slide anatomy, headlines, type sizes, colour, layouts, banned styles, figures, field patterns
    paper-figures.md          matched details, profile comparisons and visual checks
    script-and-citations.md   speaker notes, timing, Q&A prep, on-slide citations and reference list
    templates.md              outline, source check, notes, Q&A, confirmation questions, review prompts, literature brief
  scripts/
    ppt_helpers.py            python-pptx helpers
    talk_skeleton.py          starting point of a build script
    recipes.py                concise helper patterns cookbook
    inspect_template.py       layouts, decorations and prompt text of a school template
    audit_deck.py             audit
    render_preview.py         rendering and font check
    export_notes.py           script and cue-sheet export, timing (--stamp saves a timed rehearsal copy)
    pdf_tools.py              paper browsing and figure cutting
examples/
  example_build.py            complete example talk on simulated data (demo & regression testing)
.claude-plugin/               Claude Code plugin manifest
```

## Customise

- Colours and language: `ppt_helpers.configure(accent="1C3D5A", accent2="C55A11", lang="en")`.
- Institution template: `ppt_helpers.new_presentation("template.pptx")` keeps the template's masters and removes its sample slides.
- Audit thresholds: see the list of checks at the top of `audit_deck.py`; allowed fonts with `--fonts`.

## References

Layout evidence: Alley, M., & Neeley, K. A. (2005). Rethinking the design of presentation slides: A case for sentence headlines and visual evidence. Technical Communication, 52(4), 417–426. Alley, M., Schreiber, M., Ramsdell, K., & Muffo, J. (2006). How the design of headlines in presentation slides affects audience retention. Technical Communication, 53(2), 225–234. Garner, J. K., & Alley, M. (2013). How the design of presentation slides affects audience comprehension: A case for the assertion–evidence approach. International Journal of Engineering Education, 29(6), 1564–1579. Naegle, K. M. (2021). Ten simple rules for effective presentation slides. PLoS Computational Biology, 17(12), e1009554.

The skill also draws on these open-source skills, adapted from experience with real academic talks:
[anthropics/skills (pptx)](https://github.com/anthropics/skills),
[Gabberflast/academic-pptx-skill](https://github.com/Gabberflast/academic-pptx-skill),
[ForgerWise/academic-paper-slides](https://github.com/ForgerWise/academic-paper-slides),
[pic-wang/academic-pptx-skill](https://github.com/pic-wang/academic-pptx-skill),
[PHY041/claude-skill-academic-ppt](https://github.com/PHY041/claude-skill-academic-ppt).

## License

MIT, see [LICENSE](LICENSE).
