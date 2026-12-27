---
name: weekly-skill
description: >-
  Turn a research paper plus /input case.json, material.json and
  slide-workorder.json into an editable academic deck on the supplied PPTX
  template or starting deck: storyline, claim-style slides, figure/table evidence
  mapping, speaker notes, PDF export with previews, and a contract-shaped
  result.json. Use for paper-to-slides, 学术 PPT, 论文转 PPT, build/edit/adapt deck,
  presentation.pptx, or /input/case.json slide tasks. Two commands:
  scripts/ppt.py inspect, write work/deck.json, scripts/ppt.py build.
---

# weekly-skill — paper → academic deck in two commands

The scripts do the mechanical work: template inheritance, **Studio native-shape
layouts**, text fitting, evidence locators, numeric audit, PDF export, previews and
compliance. You do the intellectual work: read the paper, decide the storyline, write
claim-style slides and a talk track. Do not write a one-off PPT renderer: `build`
already turns the JSON into cover metrics, mechanism flows, explanation cards,
figure–interpretation spreads, native tables and data-driven bar charts. **Never write
a slide claim or number you cannot point to in the paper.**

## 0. What you are given

| Path | Meaning |
|---|---|
| `/input/case.json`, `/input/task.md` | the case: `case_id`, task text, maybe `mode`, `language`, `slide_count`, `output_contract` |
| `/input/material.json` | paper title / authors / venue |
| `/input/artifacts/slide-workorder.json` | the binding spec: `mode` (`build` / `edit` / `adapt`), `desired_slide_count`, `language`, template, starting deck, `locked_slides`, `slide_instructions[]` |
| `/input/target-template.pptx` | the template to build on (masters, theme, slide size are inherited — never restyled) |
| `/input/editing/starting-deck.pptx`, `/input/adaptation/starting-deck.pptx` | the deck to edit / adapt |
| `/input/resources/` | the paper PDF, CSV/XLSX tables, supplied images |
| `/app/work`, `/app/output` | work here, deliver there |

Budget: 64 model requests, 900 s. The flow is **two shell calls plus one JSON file**.

## 1. `inspect` — one call

```bash
python3 /skills/weekly-skill/scripts/ppt.py inspect
```

Prints `work/brief.md`: mode, **exact slide count**, language, template layouts,
starting-deck slides (edit/adapt), **workorder instructions**, total time budget when
provided, figure ids (`FIG-…`), tables (`TAB-…`, `DATA-…`), key numbers and paper outline
with page numbers. Also writes `work/paper.txt` (every page starts with `[p.N]`, headings
tagged `<heading>`), `work/reading_pack.md` (source navigation, not a deck draft) and a
`result.json` skeleton in `/app/output`.

## 2. Read, then write `work/deck.json`

Read `work/reading_pack.md` first, then `paper.txt` — at least the results and method
pages, not only the abstract. The reading pack is deterministic source navigation,
not a deck draft; verify its excerpts against the page context before quoting.
Then write **one object per slide** (full schema: `references/deck-schema.md`):

```json
{
  "visual_engine": "studio",
  "story": {"question": "Which question does this talk answer?",
            "main_claim": "The paper's defensible main conclusion",
            "key_evidence": ["Fig. 2", "Table 1"],
            "boundary": "The dataset, regime or assumption that limits the claim"},
  "slides": [
    {"role": "cover", "title": "Paper title", "subtitle": "Venue · year",
     "meta": ["Authors · affiliation"],
     "metrics": [{"value": "91.4%", "label": "Primary result · exact paper value", "source": "Table 1, p.4"}],
     "notes": "Open with the one question this talk answers.", "source": "p.1"},
    {"role": "background", "title": "Claim-style title: the takeaway of this slide",
     "key": "One sentence the audience should remember.",
     "bullets": [{"text": "Short speakable phrase", "source": "p.2"},
                 {"text": "Another phrase", "source": "§1, p.2"}],
     "notes": "What to say, what to point at, then the transition to the next slide.", "source": "§1, p.2"},
    {"role": "method", "title": "What the method does, as a claim", "key": "…",
     "steps": [{"text": "Generate candidate windows (512 tokens)", "source": "p.3"},
               {"text": "Verify each candidate against the evidence", "source": "p.3"}],
     "cards": [{"title": "Why verification", "text": "Errors are removed before aggregation", "source": "p.3"},
               {"title": "Boundary", "text": "The generator still limits recall", "source": "p.5"}],
     "notes": "…", "source": "§2, p.3"},
    {"role": "result", "title": "Verification lifts accuracy from 72.0% to 91.4%", "key": "…",
     "figure": "FIG-S1-1", "caption": "Fig. 1 | Accuracy of the four methods.",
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

1. **Storyline from the contribution, not the section order.** Fill `story.question`,
   `main_claim`, `key_evidence` and `boundary` before allocating slides. Background → gap →
   question → method → results → limitations → conclusion. Drop what the paper
   spends pages on but the talk does not need; keep every result the main claim
   depends on and put every `key_evidence` item on a slide.
2. **Title = the takeaway** ("Verification lifts accuracy from 72.0% to 91.4%"), never a
   label ("Results"). `key` is one sentence under the title. For Chinese, target ≤ 28
   characters in titles and ≤ 40 in `key`; break at clauses, never leave a one-character
   orphan line. Move detail into `notes`.
3. **One idea per slide, with an explicit visual structure.** Use ≤ 3 evidence bullets
   **or** 2–4 `cards` (`{"title", "text", "source"}`) for gaps, comparisons and
   limitations. A mechanism page takes 2–4 `steps` plus at most 2 supplementary `cards`
   for rationale or boundary. Each phrase must be speakable (≤ 20 words); long sentences
   belong in `notes`. Do not repeat the title, `key`, bullets and cards with new wording.
4. **`source` on every bullet, card, metric, figure and number**: `"p.4"`, `"Fig. 2"`, `"Table 1"`,
   `"§3.2"`, `"p.5 Fig. 1"` or a verbatim quote (14+ chars). For a key claim, prefer a
   slide-level `"support_quote": "verbatim source sentence"` (and optionally
   `"key_source": "Fig. 2"`) over citing a whole page. `build` audits every
   number on a slide against the pages you cite, resolves missing citations
   automatically, and flags numbers that exist nowhere in the paper.
5. **`notes` is a talk track** — what to say, where to look in the figure, the
   transition — never a copy of the slide text, never an instruction ("state the
   takeaway").
6. **Role decides the Studio layout**:
   - `cover`: optional 2–3 `metrics` (`{"value", "label", "source"}`) for the paper's
     exact headline numbers; use no metric when the paper has none worth showing.
   - `method`: `steps` → a horizontal numbered flow; supplementary `cards` appear below
     the formula/callout. Keep `label` short (for example `Q·Kᵀ`) and put the explanation
     in `text`.
   - `discussion` / `limitation` / `comparison`: 2–4 non-overlapping `cards` create a
     comparison grid; add a `callout` for the interpretive boundary.
   - `result` / `figure`: `figure` + 2–3 interpretation bullets; start every bullet with a
     descriptive label and colon (`"编码器：…"`, `"投影方式：…"`), never a bare phrase that
     forces a generic card title. Never place a second table on the same figure slide.
   - `table`: native editable table. With 3–8 rows and exactly one non-negative numeric
     column, Studio also creates a large-number panel and native bar chart automatically.
     For a multi-column table, either leave it as a table or choose one explicit comparison
     with `"chart": {"label_column": 0, "value_column": 2, "metric_label": "Primary BLEU", "axis_max": 30}`
     (zero-based columns; `axis_max` is optional and must not truncate a value). Never chart
     a column merely because it contains numbers. On an auto-chart result, use `callout`
     for a source-backed comparator, absolute difference or training cost shown in the
     paper; do not repeat the `key` or add an unrelated statistic.
   - `conclusion`: `takeaways` + `boundary`; `closing` and `section` are divider pages.
7. **Slide count is exact** (brief.md). Tag the slide that fulfils each workorder
   instruction with `"instruction": <n>` (n = the `[n]` in brief.md).
8. Figures are used as extracted (aspect ratio kept, never cropped or redrawn from
   memory). For a tall architecture figure, keep it on one side with 2–3 concise,
   descriptively labelled interpretation points on the other; remove a duplicate callout
   to gain height. Do not leave the rest of a tall-figure slide empty. A Q/K/V mechanism
   page may use `steps` + formula without repeating Fig. 2 when that figure already
   supports the multi-head page. Never invent numbers, curves or conditions.
9. **Respect total presentation time.** When brief.md reports a time budget, give every
   slide `time` in seconds, allocate most time to the main results, and keep the sum
   within budget. `build` reports missing or excess allocations.
10. **Keep the claim inside the evidence.** A development-set or single-configuration
   ablation supports a conclusion only for that setting: put the dataset/configuration
   qualifier in the title, `key` or `callout`, and repeat it when the conclusion reuses the
   result. For every primary result, show its baseline and evaluation conditions. Check
   whether the method needs a component that supplies order, position or another inductive
   bias removed by the architecture. If a table is an excerpt, write `节选` / `excerpt` in
   the caption and never rely on an omitted row elsewhere. Do not name an evidence domain
   in the boundary or conclusion unless its relevant quantitative result was presented.

## 3. `build` — one call

```bash
python3 /skills/weekly-skill/scripts/ppt.py build
```

Writes to `/app/output`: `presentation.pptx` (editable, on your template),
`presentation.pdf`, `preview/montage.png` + `preview/slide-NN.png`, `result.json`
(`status` ok | partial, `content_map`, `compliance_checks`, `exceptions`,
`human_review`), `claim_source_map.json`, `plan.json`, `time_record.json`,
`change_records.json`. The command prints what it auto-fixed, numbers it could not
find in the paper, the workorder mapping and validation notes. **Nothing blocks**:
a slide with an unmatched locator still renders; the report tells you what to fix.

If you can view images, look at `preview/montage.png` (and 1–2 slide PNGs): fix
empty-looking pages, wrapped titles, one-character orphan lines, tiny figures or wrong
storyline in `deck.json` and run `build` again (every run is a new version, diffs
recorded). Treat `LAYOUT_WARNING` for a small figure as a required inspection: rebalance
the side explanation and figure, or use a dedicated figure slide, then rebuild once.
A blank/near-blank extracted figure must be removed and replaced with source-backed
text/table or a verified different figure in that same revision; never leave an empty
exhibit frame. If you cannot view images, use those printed warnings and the
render/text-fidelity checks; do not ignore a small-figure or blank-figure warning.

## 4. Edit and adapt

Write **only what changes**; unmentioned starting slides are kept in place
automatically and locked slides stay untouched.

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

- No LibreOffice in the sandbox → no PDF; `status` becomes `partial` with
  `EXPORT_TOOL_MISSING`. If the runtime has an `office-renderer`, convert
  `presentation.pptx` with it and run `build --pdf-source PATH`; else deliver the PPTX and say
  so in `uncertainty`.
- Figure not extracted / formula is an image / PDF encrypted or scanned → do not
  redraw or guess; cite the page (`"source": "p.7"`) and state the gap in `uncertainty`.
- `build` prints `⚠ number(s) NOT found` → check the paper; fix or remove the number,
  rebuild once.
- Time nearly gone → after `build` the PPTX, PDF and `result.json` already exist.
  Do not start a third revision.
- Never put workflow words on slides (evidence ids, `FIG-`, "this slide", "source:
  p.4" inside bullets — the caption carries the source line for you).

References (read only when needed): `references/deck-schema.md` (every field, edit
ops, examples), `references/story-and-layout.md` (narrative presets, information
density, CJK typography, figure handling), `references/failure-playbook.md`
(symptom → cause → fix).
