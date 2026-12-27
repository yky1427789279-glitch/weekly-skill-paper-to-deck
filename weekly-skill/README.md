# weekly-skill — paper → academic deck in two commands

A text-only Skill for the **论文转学术 PPT** task (and its sibling 学术 PPT 生成与编辑).
It turns a case directory (`/input`: `case.json`, `task.md`, `material.json`,
`artifacts/slide-workorder.json`, a paper PDF, a template `.pptx` or a starting deck) into an
editable `presentation.pptx` that inherits the template, a real PDF export with PNG previews,
speaker notes, a page-level evidence map, and a contract-shaped `result.json` that states
what was verified, what was repaired and what was not.

**Design**: the model does the intellectual work (read the paper, decide the storyline, write
claim-style slides and a talk track); the scripts do the mechanical work (template inheritance,
text fitting, evidence locators, number/unit/reference audit, plan repair, export, compliance
report). The model-facing surface is **two shell commands and one JSON file** — deliberately
small, because the evaluation harness runs each case in 64 model requests / 900 s.

## Install

```bash
# the evaluator installs the package at /skills/weekly-skill
cp -r weekly-skill /skills/weekly-skill
python3 -m pip install -r weekly-skill/scripts/requirements.txt   # only if the sandbox lacks them
```

| Dependency | Version | Source / install | Used for | License |
|---|---|---|---|---|
| Python | 3.10+ (tested 3.12) | runtime | everything | — |
| python-pptx | ≥ 1.0 (tested 1.0.2) | PyPI | PPTX read/write, native shapes/tables | MIT |
| pymupdf | ≥ 1.24 (tested 2.3) | PyPI | PDF text, figures, fonts, previews | AGPL-3.0 / commercial |
| Pillow | ≥ 10 (tested 13.0) | PyPI | PNG previews, montage | HPND |
| PyYAML | ≥ 6 (tested 6.0.5) | PyPI | strict frontmatter lint (`check-package`) | MIT |
| LibreOffice (`soffice`) | any recent (tested 26.8) | system package | PDF export; without it the PPTX still builds and the result says the PDF is missing | MPL-2.0 |

No Node.js, no binary assets, nothing outside this directory. `inspect` installs missing Python
packages itself (best effort) and reports the environment (LibreOffice, theme fonts vs. installed
fonts, template placeholders, `environment/resources.yaml`) in `work/brief.md` before anything is
built. See `LICENSES.md`.

## Quick start

```bash
cd /app && SKILL=/skills/weekly-skill
python3 $SKILL/scripts/ppt.py inspect     # reads /input, indexes the paper, prints work/brief.md,
                                          # writes work/paper.txt and a result.json skeleton
#   read work/paper.txt, write work/deck.json (schema: references/deck-schema.md)
python3 $SKILL/scripts/ppt.py build       # → /app/output/presentation.pptx, .pdf, preview/, result.json
python3 $SKILL/scripts/ppt.py verify      # optional self-check of the output folder
```

## Inputs and outputs

| Input (`/input/…`) | Read by | Meaning |
|---|---|---|
| `case.json`, `task.md` | `inspect` | case id, task text, mode / language / slide count (number **or range**) / output contract |
| `material.json` | `inspect` | title, authors, venue → cover |
| `artifacts/slide-workorder.json` | `inspect` | binding spec: mode, desired slide count, language, template, starting deck, locked slides, per-slide instructions |
| `target-template.pptx` | both | masters, layouts, theme and slide size are inherited (hash-checked) |
| `editing/starting-deck.pptx`, `adaptation/starting-deck.pptx` | both | the deck to edit / adapt |
| `resources/*` (PDF, CSV/XLSX, images) | both | paper text, figures, tables, supplied images → evidence index |
| `environment/resources.yaml` (optional) | `inspect` | runtime tools, echoed in the Environment section |

| Output (`/app/output/…`) | Meaning |
|---|---|
| `presentation.pptx` | the editable deck on your template (native text, tables, pictures, speaker notes) |
| `presentation.pdf`, `preview/montage.png`, `preview/slide-NN.png` | real LibreOffice export + previews (the render checks run on this PDF) |
| `result.json` | `case_id, status, editable_source, export_artifact, content_map, compliance_checks, exceptions` + `slides[]`, `human_review`, `uncertainty`, `build_audit` (repairs and audits the script made) |
| `claim_source_map.json` | every claim/bullet/figure/table → page + verbatim quote |
| `plan.json`, `time_record.json`, `change_records.json`, `versions/` | plan, timing, per-round change records, snapshots and diffs of every build |

## Modes

| mode | given | what the author writes |
|---|---|---|
| `build` | template + paper | one entry per slide (cover … closing), the slide count from brief.md |
| `edit` | starting deck + paper | only the slides that change; untouched slides are kept in place; locked slides untouched |
| `adapt` | starting deck + different template | only the changes; every slide is rebuilt on the target template with its content carried over |

## What it guarantees

- **Honest partial results from the start** — `inspect` writes a `result.json` skeleton (the
  contract fields exist before the deck does); `build` replaces the skeleton right after the
  PPTX is saved, and `build`/finalize failures leave `status: failed/partial` with the reason
  instead of a stale file. `inspect --draft` (optional, off by default) also writes an
  extractive safety-net deck into the output folder when a deliverable is wanted immediately.
- **Template authority** — masters, layouts, theme (fonts, colours) and slide size are inherited
  and hash-checked (`template_inheritance`); sparse templates get native text boxes on the
  template's own layouts (disclosed).
- **Evidence traceability** — every slide's `source` locators (`p.4`, `Fig. 2`, `Table 1`,
  `§3.2`, `Eq. 3`, quotes) become an evidence list; `claim_source_map.json` maps each
  bullet/callout/figure/table to the page and a verbatim quote; `content_map` records the
  page-level locator for every slide.
- **Audits** — numbers (against the cited pages, else the whole paper; PDF-spacing artefacts
  exempted with the locator), units (`2.6 ms` vs the paper's `2.6 s`), figure/table references
  (`Fig. 7` the paper does not have), method names, captions (renumbered to the figure actually
  shown; a schematic on a results page is labelled as such).
- **Plan repair** — a sloppy `deck.json` (73-unit title, 8 bullets, missing title/notes, a locked
  slide touched, duplicate edits, unknown ids) is repaired mechanically and transparently; the
  full text always survives in the notes. `plan_validation` therefore reflects real gaps only.
- **Layout fit** — bullets that overflow at the floor font size move into a labelled block of the
  speaker notes instead of clipping; titles/bullets over the hard width limit are shortened at
  clause boundaries.
- **Storyline rules that render** — claim-style titles, method pages as STEP cards with arrows,
  conclusion pages as KEY cards plus a boundary band, result pages with an enlarged exhibit and a
  key-number callout, two figures side by side when asked, tables that disclose truncation.
- **Talk track** — speaker notes are checked as a talk track (not slide text); the evidence block
  is appended after a separator so it never counts as notes.
- **Honest degradation** — an unreadable PDF (`PDF_PASSWORD_REQUIRED` / `PDF_TEXT_EMPTY`), missing
  LibreOffice, missing figures or templates become explicit exception codes; the status becomes
  `partial`, never a hidden failure.
- **Versions** — every `build` is a snapshot with a page-level diff and change records.

## Boundary conditions (the ones the task names)

| Condition | Identified by | Disposition | Recorded in |
|---|---|---|---|
| figure cannot be extracted | brief.md lists no `FIG-…`, or id without file | no picture; caption cited as a bullet / page cited | `uncertainty`, `build_audit.plan_repairs` |
| formula is an image | equations listed as `Eq. N` only when text-extracted; otherwise a `[figure]`/none | cite `"Eq. N"` or the page; never re-typeset from memory | `content_map` locator |
| PDF encrypted | `PDF_PASSWORD_REQUIRED` (password) / `PDF_ENCRYPTED_OPENED` (permissions only) | no guessing; other sources used; **status `partial`** even if all mechanical checks pass | `exceptions`, `status_reason` |
| template placeholders insufficient | Environment section: layouts with title/body placeholders; `TEMPLATE_PLACEHOLDERS_SPARSE` | native text boxes on the template's layouts; masters untouched | `exceptions` |
| font missing | Environment section (theme fonts vs. installed; CJK-capable?) before build; `render_fonts` after export | theme kept, substitution disclosed | `uncertainty`, `render_fonts` |
| slide count over the limit | brief.md count (exact or range); `slide_count_over` | agenda/section pages dropped, closing/agenda added; content pages never dropped silently | build report, `slide_count` check |

The same table with the model's side of each fix is `references/failure-playbook.md`.

## Template requirements

Any master/layout-based `.pptx` works: 4:3 or 16:9, any theme. Preferred: one layout with a title
placeholder and a body or picture placeholder. Layouts are chosen per slide role (cover →
`Title Slide`; method/result → `Title and Content`; figures → `Picture with Caption` when
present); a template with only a `Blank` layout is handled with native text boxes and disclosed.
The template's own sample slides are removed; its masters, theme and size are kept byte-identical
(hash-checked). Runs carry no explicit font, so the theme's fonts apply everywhere.

## Self-check

```bash
python3 $SKILL/scripts/ppt.py verify      # delivered folder: files, slide count, notes, fonts, PDF pages, result.json
python3 scripts/ppt.py check-package       # this package: text-only, ≤ 50 files / 500 KB / 2 MB, strict YAML, SUBMISSION sections
```

`build` itself prints its report: `auto-fix` lines are repairs the script made, `⚠` lines need an
author's decision; `result.json.compliance_checks` holds the 23 checks (template inheritance,
evidence integrity, numeric audit, edit scope, render fidelity/overflow/fonts, workorder
coverage, visible text, versions, output contract …).

## Repository layout

```
SKILL.md                        skill entry (loaded by the harness; description ≤ 500 chars)
scripts/ppt.py                  CLI: inspect · build · verify · check-package
scripts/requirements.txt        runtime dependencies (versions, licenses)
scripts/local_baseline.py       the naive baseline used in the A/B comparison
scripts/sslib/                  engine modules (core, intake, evidence, plan, deck, static_qa,
                                versioning, render, finalize)
references/deck-schema.md       every deck.json field, locators, audits, repairs, edit ops, examples
references/story-and-layout.md  narrative presets, information density, figures, numbers/units, CJK typography
references/failure-playbook.md  symptom → what build did → what to do
examples/                       an illustrative deck.json and a trimmed result.json (marked as examples)
README.md  SUBMISSION.md  CHANGELOG.md  LICENSES.md  manifest.json  GITHUB_URL.txt
```

## What others can reuse

- `deck.json` + `references/deck-schema.md`: a model-facing slide format with human locators.
- `references/story-and-layout.md`: the page-level outline presets (problem → gap → method →
  results → limitation → conclusion) and density rules for 6–12 slides.
- `claim_source_map.json` / `content_map`: the evidence-mapping table format (claim → page → quote).
- `ppt.py verify` and the 23 compliance checks as a deck self-check independent of the author.
- `scripts/local_baseline.py` and the repository's synthetic cases as an A/B harness.

## Scope and limits

One paper per case (plus supplied tables/images); Chinese or English; the template's layouts
decide what can be placed; figures are used as extracted (never redrawn from pixels); formulas
are cited, not re-typeset; OCR is not assumed for scanned PDFs. See `references/failure-playbook.md`
for every degradation path.

## Maintenance

- Version in `CHANGELOG.md` and `scripts/sslib/core.py` (`SKILL_VERSION`); every change to the
  authoring format is documented in `references/deck-schema.md` and mirrored by the regression
  suite (`cases/` + `tests/` in the repository, run by CI on every push).
- Bug reports and pull requests: GitHub issues on the repository named in `GITHUB_URL.txt`.
  The package is MIT (`LICENSES.md`); dependencies are invoked, not vendored.
