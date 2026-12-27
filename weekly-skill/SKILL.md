---
name: weekly-skill
description: >-
  Turn a research paper (/input case.json, material.json, slide-workorder.json, PPTX
  template or starting deck) into an editable academic deck: storyline, claim-style
  slides, figure/table/equation evidence mapping, speaker notes, number/reference
  audit, PDF export + previews, contract-shaped result.json. Use for paper-to-slides,
  论文转 PPT, 学术 PPT/汇报/幻灯片, presentation.pptx, build/edit/adapt deck from
  /input/case.json. Two commands: scripts/ppt.py inspect, write work/deck.json,
  scripts/ppt.py build.
---

# weekly-skill — paper → academic deck in two commands

The scripts do the mechanical work: template inheritance, text fitting, evidence
locators, number/unit/reference audit, plan repair, PDF export, previews, compliance
report. You do the intellectual work: read the paper, decide the storyline, write
claim-style slides and a talk track. **Never write a slide claim, number, unit or
figure reference you cannot point to in the paper.**

## 0. What you are given

| Path | Meaning |
|---|---|
| `/input/case.json`, `/input/task.md` | the case: `case_id`, task text, maybe `mode`, `language`, `slide_count` (a number or a range), `output_contract` |
| `/input/material.json` | paper title / authors / venue |
| `/input/artifacts/slide-workorder.json` | the binding spec: `mode` (`build` / `edit` / `adapt`), `desired_slide_count`, `language`, template, starting deck, `locked_slides`, `slide_instructions[]` |
| `/input/target-template.pptx` | the template to build on (masters, theme, slide size are inherited — never restyled) |
| `/input/editing/starting-deck.pptx`, `/input/adaptation/starting-deck.pptx` | the deck to edit / adapt |
| `/input/resources/` | the paper PDF, CSV/XLSX tables, supplied images |
| `/app/work`, `/app/output` | work here, deliver there |

The CLI is `/skills/weekly-skill/scripts/ppt.py`; if that path does not exist, the
skill directory is the folder containing this file — use `<skill dir>/scripts/ppt.py`
with `python3` (or `python`). Budget: 64 model requests, 900 s. The flow is **two
shell calls plus one JSON file**.

## 1. `inspect` — one call

```bash
python3 /skills/weekly-skill/scripts/ppt.py inspect
```

Prints `work/brief.md`: mode, **slide count** (exact or a range), language, template
layouts, starting-deck slides (edit/adapt), **workorder instructions and constraints**,
figure ids (`FIG-…`, tagged `[schematic]` when they are architecture drawings), tables
(`TAB-…`, `DATA-…`), display equations (`Eq. N`), key numbers, paper outline with page
numbers, plus an **Environment** section (LibreOffice, theme fonts vs. installed fonts,
template placeholders, runtime resources) and **Input notes** (encrypted PDF, missing
template, …). Also writes `work/paper.txt` (every page starts with `[p.N]`, headings
tagged `<heading>`) and — so that an openable deliverable exists from the first second —
a **safety-net draft** (`/app/output/presentation.pptx` + PDF, extractive, marked
`draft` in `result.json`). The draft is not your deck: `build` replaces it.

## 2. Read, then write `work/deck.json`

Read `paper.txt` — at least the results and method pages, not only the abstract.
Then write **one object per slide** (full schema: `references/deck-schema.md`):

```json
{
  "slides": [
    {"role": "cover", "title": "Paper title", "subtitle": "Venue · year",
     "meta": ["Authors · affiliation"], "notes": "Open with the one question this talk answers.", "source": "p.1"},
    {"role": "background", "title": "Claim-style title: the takeaway of this slide",
     "key": "One sentence the audience should remember.",
     "bullets": [{"text": "Short speakable phrase", "source": "p.2"},
                 {"text": "Another phrase", "source": "§1, p.2"}],
     "notes": "What to say, what to point at, then the transition to the next slide.", "source": "§1, p.2"},
    {"role": "method", "title": "What the method does, as a claim", "key": "…",
     "figure": "FIG-S1-1", "caption": "Fig. 1 | Architecture of the model.",
     "steps": [{"text": "Generate candidate windows (512 tokens)", "source": "p.3"},
               {"text": "Verify each candidate against the evidence", "source": "Eq. 2, p.3"}],
     "notes": "…", "source": "§2, p.3"},
    {"role": "result", "title": "Verification lifts accuracy from 72.0% to 91.4%", "key": "…",
     "figure": "FIG-S1-2", "caption": "Fig. 2 | Accuracy of the four methods.",
     "bullets": [{"text": "Without verification accuracy falls to 84.1%", "source": "p.4"}],
     "callout": "91.4% · +19.4 pp", "notes": "…", "source": "§3, p.4", "time": 60},
    {"role": "conclusion", "title": "Verification is the source of the gain",
     "takeaways": ["Takeaway one", "Takeaway two"], "boundary": "Limit / next step", "notes": "…", "source": "p.6"},
    {"role": "closing", "title": "Thank you", "notes": "…"}
  ],
  "uncertainty": ["Anything the paper does not settle"]
}
```

Rules that decide quality (each maps to a scored dimension):

1. **Storyline from the contribution, not the section order.** Background → gap →
   question → method → results → limitations → conclusion. Keep every result the main
   claim depends on; keep the limitation.
2. **Title = the takeaway** ("Verification lifts accuracy from 72.0% to 91.4%"), never a
   label ("Results"). `key` is one sentence under the title.
3. **One idea per slide**, ≤ 3 bullets, each a phrase a speaker can say aloud (≤ 20
   words). Long sentences belong in `notes`, not on the slide.
4. **`source` on every bullet, figure and number**: `"p.4"`, `"Fig. 2"`, `"Table 1"`,
   `"§3.2"`, `"Eq. 3"`, `"p.5 Fig. 1"` or a verbatim quote (14+ chars). `build` audits
   every number against the pages you cite, resolves missing citations automatically,
   and flags numbers, units (`2.6 ms` vs the paper's `2.6 s`), figure/table numbers
   (`Fig. 7` that the paper does not have) and method names that are not in the paper.
5. **Numbers keep their meaning.** Quote them exactly with the paper's unit; label a
   baseline's or prior work's number as such ("prior best 25.8 BLEU"); a derived number
   (a difference you computed) is written as the paper states it or avoided.
6. **Figures are evidence, used as extracted** (aspect ratio kept, never redrawn). A
   `[schematic]` figure explains the method — never let it stand alone on a results
   page. Two exhibits side by side: `"figure": ["FIG-S1-2", "FIG-S1-3"]` with
   `"caption": ["Fig. 2 | …", "Fig. 3 | …"]`. Captions start with the real label
   (`build` renumbers a caption that names another figure).
7. **`notes` is a talk track** — what to say, where to look in the figure, the
   transition, one line on what to answer if asked — never a copy of the slide text,
   never an instruction ("state the takeaway").
8. **Role decides the layout**: `method` → `steps` (numbered cards with arrows) or the
   architecture figure; `conclusion` → `takeaways` + `boundary` band; `result`/`figure`
   → `figure` + `caption` + `callout`; `table` → `"table": "DATA-S2-1"` or inline
   `{"headers": […], "rows": [[…]], "source": "Table 1, p.4"}`. Other roles:
   `background gap question objective discussion limitation comparison agenda section closing`.
9. **Slide count as brief.md states it** — exactly N, or inside a range. Tag the slide
   that fulfils each workorder instruction with `"instruction": <n>` (the `[n]` in
   brief.md).

## 3. `build` — one call

```bash
python3 /skills/weekly-skill/scripts/ppt.py build
```

Writes to `/app/output`: `presentation.pptx` (editable, on your template),
`presentation.pdf`, `preview/montage.png` + `preview/slide-NN.png`, `result.json`
(`status` ok | partial, `content_map`, `compliance_checks`, `exceptions`,
`human_review`, `build_audit`), `claim_source_map.json`, `plan.json`, `time_record.json`,
`change_records.json`, `versions/`. The command prints what it **auto-fixed**
(dropped/added slides for the count, shortened titles, bullets moved into the notes
instead of overflowing, captions renumbered, changes on locked slides discarded — the
full text always survives in the notes), what it **could not find** (numbers, locators,
ids) and the **reference audit** (phantom figure numbers, changed units, unknown
terms). **Nothing blocks**: an imperfect `deck.json` still yields a complete deck; the
report tells you what is worth one revision.

If you can view images, look at `preview/montage.png` (and 1–2 slide PNGs): fix
empty-looking pages, wrong storyline or flagged numbers in `deck.json` and run `build`
again (every run is a new version, diffs recorded). If you cannot, fix what the report
flags and deliver. `python3 …/ppt.py verify` re-checks the output folder (files, slide
count, notes, fonts, PDF pages, result.json) — optional, one call.

## 4. Edit and adapt

Write **only what changes**; unmentioned starting slides are kept in place
automatically and locked slides stay untouched (a change to a locked slide is discarded
and reported).

```json
{"slides": [
  {"edit": {"slide": 2, "action": "update", "reason": "workorder"}, "title": "New claim title", "source": "p.3"},
  {"edit": {"slide": 5, "action": "update"}, "ops": [{"op": "replace_text", "find": "may", "replace": "does"}]},
  {"role": "conclusion", "title": "…", "takeaways": ["…"], "notes": "…",
   "edit": {"action": "new", "after": 3}},
  {"edit": {"slide": 4, "action": "remove"}}
]}
```

Fields you omit on an `update` entry keep the slide's existing content (a title-only
edit keeps body, figure and notes). `ops`: `set_title`, `replace_text`, `set_bullets`,
`set_callout`, `set_notes`, `delete_shape`, `replace_picture` (details in
`references/deck-schema.md`). **adapt**: every slide is rebuilt on the target
template with its content carried over — again write only the changes.

## 5. When something is wrong

- **Input notes** in brief.md name the problem: `PDF_PASSWORD_REQUIRED` (encrypted
  paper — do not guess its content; build from other supplied material and say so in
  `uncertainty`; the result is honestly `partial`), `PDF_TEXT_EMPTY` (scanned),
  `TEMPLATE_MISSING`, `WORKORDER_MISSING`, sparse template (placeholders are replaced by
  native text boxes — nothing for you to do).
- No LibreOffice in the sandbox → no PDF; `status` becomes `partial` with
  `EXPORT_TOOL_MISSING`. If the Environment section or `environment/resources.yaml`
  names an `office-renderer`, convert `presentation.pptx` with it and run
  `build --pdf-source PATH`; else deliver the PPTX and say so in `uncertainty`.
- Figure not extracted / formula is an image → do not redraw or guess; cite the page
  (`"source": "p.7"`) or the equation (`"Eq. 3"`) and state the gap in `uncertainty`.
- `build` prints `⚠ number(s) NOT found`, `⚠ … reference(s)`, `⚠ … unit(s)` or
  `⚠ … method name(s)` → check the paper; fix or remove; rebuild once.
- Time nearly gone → the PPTX, PDF and `result.json` already exist (since `inspect`).
  Do not start a third revision.
- Never put workflow words on slides (evidence ids, `FIG-`, "this slide", "source:
  p.4" inside bullets — the caption carries the source line for you).

References (read only when needed): `references/deck-schema.md` (every field, edit
ops, the repairs `build` makes, examples), `references/story-and-layout.md` (narrative
presets, information density, CJK typography, figure handling),
`references/failure-playbook.md` (symptom → cause → fix).
