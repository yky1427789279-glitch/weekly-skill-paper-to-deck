# weekly-skill — paper → academic deck in two commands

A text-only Skill for the **论文转学术 PPT** task (and its sibling 学术 PPT 生成与编辑).
It turns a case directory (`/input`: `case.json`, `task.md`, `material.json`,
`artifacts/slide-workorder.json`, a paper PDF, a template `.pptx` or a starting deck) into an
editable `presentation.pptx` that inherits the template, a real PDF export with PNG previews,
speaker notes, a page-level evidence map, and a contract-shaped `result.json` that states
what was verified and what was not.

**Design**: the model does the intellectual work (read the paper, decide the storyline, write
claim-style slides and a talk track); the scripts do the mechanical work (Studio native-shape
layouts, template inheritance, text fitting, evidence locators, numeric audit, export,
compliance report). The model-facing
surface is **two shell commands and one JSON file** — deliberately small, because the
evaluation harness runs each case in 64 model requests / 900 s.

## Install

```bash
# the evaluator installs the package at /skills/weekly-skill
cp -r weekly-skill /skills/weekly-skill
```

Requirements: Python 3.10+ with `python-pptx`, `pymupdf`, `Pillow`, `PyYAML` (usually present in
the sandbox; `pip install python-pptx pymupdf pillow pyyaml` otherwise); LibreOffice (`soffice`)
for PDF export and previews — without it the PPTX still builds and the result says the PDF is
missing. No Node.js, no binary assets, nothing outside this directory.

## Quick start

```bash
cd /app && SKILL=/skills/weekly-skill
python3 $SKILL/scripts/ppt.py inspect     # reads /input, indexes the paper, prints work/brief.md
#   read work/reading_pack.md and work/paper.txt, write work/deck.json (schema: references/deck-schema.md)
python3 $SKILL/scripts/ppt.py build       # → /app/output/presentation.pptx, .pdf, preview/, result.json
```

`inspect` prints everything the author needs: mode, exact slide count, language, template
layouts, starting-deck slides (edit/adapt), workorder instructions, figure/table ids, key
numbers, the paper outline with page numbers. `build` converts `deck.json` to the deck, resolves
human locators (`p.4`, `Fig. 2`, `§3.1`) to evidence units, audits every number against the
paper, maps workorder instructions, exports, and prints what it auto-fixed and what needs a
look. Nothing blocks: an imperfect `deck.json` still produces a complete deck with an honest
report.

## Modes

| mode | given | what the author writes |
|---|---|---|
| `build` | template + paper | one entry per slide (cover … closing), exact slide count |
| `edit` | starting deck + paper | only the slides that change; untouched slides are kept in place; locked slides untouched |
| `adapt` | starting deck + different template | only the changes; every slide is rebuilt on the target template with its content carried over |

## What it guarantees

- **Template authority** — masters, layouts, theme (fonts, colours) and slide size are inherited
  and hash-checked (`template_inheritance`); cards, claim bands and callouts are native shapes
  on the template's own layouts.
- **Evidence traceability** — every slide's `source` locators become an evidence list;
  `claim_source_map.json` maps each bullet/callout/figure/table to the page and a verbatim quote;
  `content_map` records the page-level locator for every slide.
- **Numeric audit** — every number on a slide is checked against the cited pages; missing
  citations are resolved from the paper when possible, PDF-spacing artefacts are exempted with
  the locator, and numbers that exist nowhere are listed in `human_review` (never silently
  passed).
- **Storyline quality rules that render** — claim-style titles, one idea per slide, cover
  metrics, descriptive argument cards, method flows with supplementary explanations,
  figure–interpretation spreads, conclusion cards and boundaries. Source-table bar charts
  have explicit linear axes; ambiguous multi-column data remains a native table.
- **Talk track** — speaker notes are checked as a talk track (not slide text); evidence
  quotations stay in `claim_source_map.json` and are not appended to the spoken notes.
- **Workorder coverage** — every `slide_instructions[i]` is mapped (`applied` / `partial` with a
  reason); slide count is enforced and reported.
- **Honest degradation** — a `result.json` skeleton exists from `inspect` on; missing
  LibreOffice, scanned PDFs, missing figures or templates become explicit exception codes and
  `status: partial`, never a hidden failure.
- **Versions** — every `build` is a snapshot with a page-level diff and change records.

## Repository layout

```
SKILL.md                      skill entry (loaded by the harness; description ≤ 500 chars)
scripts/ppt.py                CLI: inspect · build · check-package
scripts/sslib/                engine modules (core, intake, evidence, plan, deck, studio,
                              static_qa, versioning, render, finalize)
references/deck-schema.md     every deck.json field, source locators, edit ops, examples
references/story-and-layout.md  narrative presets, information density, CJK typography, figure handling
references/failure-playbook.md  symptom → what build did → what to do
examples/                     an illustrative deck.json and a trimmed result.json (marked as examples)
README.md  SUBMISSION.md  CHANGELOG.md  LICENSES.md  manifest.json  GITHUB_URL.txt
```

## Self-check

```bash
python3 scripts/ppt.py check-package          # text-only, file/size limits, strict YAML
                                              # frontmatter, description ≤ 500, SUBMISSION sections
```

Scope: one paper per case (plus supplied tables/images); Chinese or English; the template's
layouts decide what can be placed; figures are used as extracted (never redrawn from pixels).
See `references/failure-playbook.md` for every degradation path.
