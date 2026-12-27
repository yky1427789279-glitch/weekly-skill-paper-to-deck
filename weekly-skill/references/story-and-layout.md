# Story, slides and layout — the rules that decide quality

Read this once before writing `deck.json` when the paper is long, the slide count is
tight, or the talk is in Chinese. Everything here maps to a scored dimension.

## 1. Storyline before slides

The deck is a **rewrite**, not a summary in section order. Decide three things first:

1. **The question** the paper asks (one sentence, in the paper's own terms).
2. **The main claim** the paper defends, and the 2–4 pieces of evidence it rests on.
3. **The boundary** — what the evidence does *not* show (dataset, regime, assumptions).

Record this contract in `deck.json`; `build` checks its completeness and whether each
key exhibit is identifiable on a slide:

```json
"story": {
  "question": "Does verification improve accuracy enough to justify its cost?",
  "main_claim": "Verification improves accuracy on the evaluated benchmark.",
  "key_evidence": ["Fig. 2", "Table 1"],
  "boundary": "One synthetic benchmark; no claim of cross-domain generalisation."
}
```

Then allocate slides. Default order for a paper report (`cover … closing`):

| # | role | carries |
|---|---|---|
| 1 | `cover` | title, venue, authors |
| 2 | `background` | the problem in the reader's world — no results yet |
| 3 | `gap` / `question` | the specific shortcoming of prior work; the question |
| 4 | `method` | what the method does (steps), why it addresses the gap |
| 5–7 | `result` (one per main finding) | each with its figure/table and the number that matters |
| 8 | `comparison` / `discussion` | against baselines; mechanism or interpretation |
| 9 | `limitation` | honest boundary |
| 10 | `conclusion` | takeaways + boundary; answers the question opened on slide 3 |
| 11 | `closing` | thanks / Q&A |

Sizing: 6–7 slides → merge background+gap, one result page, conclusion with the
limitation as `boundary`. 8–10 → the table above without agenda/section pages.
12+ → add an `agenda` after the cover, one `result` per finding, and `section` dividers
only if the workorder asks. **Exact count wins**: drop agenda/section/limitation pages
before dropping a result the main claim depends on.

When brief.md reports a total duration, assign `time` (seconds) to every slide and keep
the sum within budget. Reserve the largest allocations for the main result exhibits;
cover, agenda and closing get short fixed allocations. Do not sacrifice the key evidence
or boundary merely to make the timings fit.

What to cut: related-work detail, implementation minutiae, secondary ablations, any
figure the main claim does not need. What never to cut: the evidence behind the main
claim and the boundary.

## 2. One idea per slide

- **Title = the takeaway.** "Verification lifts accuracy from 72.0% to 91.4%", not
  "Results". If the title is a noun phrase, the slide has no idea yet.
- **`key` = one sentence** a listener remembers; the title and key must not say the
  same thing twice (title: the number; key: why it matters / the comparison).
- **Bullets = phrases**, ≤ 3, ≤ 20 words, no full sentences with "we" — the sentence
  form belongs in `notes`. A bullet that restates the title is dropped on render.
  For gaps, comparisons and limitations, 2–4 `cards` (`title`, `text`, `source`) are
  often clearer than bullets; use one form unless the cards intentionally add rationale.
- **Cover metrics**: 2–3 exact source values at most. They orient the audience to the
  question and evidence; do not manufacture a metric merely to fill the cover.
- **Results page**: one main result in title/key, the exhibit enlarged in a side-by-side
  spread, ≤ 2 support bullets (ablation, cost, robustness), a `callout` with the single
  number. A table with exactly one non-negative numeric column becomes a native bar
  chart plus a large-number panel; multi-column tables stay tabular unless `chart`
  explicitly selects a meaningful comparison. Do not put the method on the results page
  or results on the method page.
- **Method page**: 2–4 `steps`, each one action + one parameter; the cards render with
  arrows. Add at most two supplementary `cards` for rationale or boundary, not a second
  retelling of the flow. No experiment-results numbers here.
- **Conclusion page**: 2–3 `takeaways` (each one claim + its number) and one
  `boundary`. It must answer the question from slide 3 in the listener's words.

Density: a 4:3 template fits less than 16:9 — on 4:3 keep titles ≤ 60 chars and
bullets ≤ 16 words. When text does not fit, do not shrink it: remove repetition →
shorten → move detail to `notes` → split the slide. The builder shrinks fonts only as
a last resort and reports it; treat every reported shrink as a plan problem.

## 3. Figures and tables as evidence

Use a figure only if it answers a presentation question. Handling modes:

- **preserve** (default): the extracted image, aspect ratio kept, caption with the
  original label ("Fig. 2 | …"), source page appended automatically.
- **overview + detail / split / cross-slide**: a dense multi-panel figure that is
  *core* evidence gets its own slide, or one slide per panel — write it as two
  `result` entries citing the same id and name the panels in the caption
  ("Fig. 3A", "Fig. 3B–C"). A tall architecture figure remains height-limited even on
  a dedicated slide: keep it on one side and use 2–3 concise interpretation bullets on
  the other, rather than leaving a wide empty area. Remove a duplicate callout before
  shrinking the figure. A Q/K/V page can use steps + a formula callout without Fig. 2
  when the same exhibit is already used on the multi-head mechanism page. If an
  extracted figure is blank/near-blank, do not place it; replace it with source-backed
  text/table or another verified figure.
- **not-use**: decorative, duplicate, unreadable or irrelevant figures.
- **redraw from data** only when a `DATA-…` table exists: render it natively
  (`"table": "DATA-S2-1"`). Never redraw a curve from memory or from pixels.

Conflicts: if a figure visibly prints numbers that disagree with the text/table,
prefer the table, and record the conflict in `uncertainty`.

Tables: ≤ 7 rows on a slide (the builder truncates and says so); inline tables need
`"source"`. Keep units in the header ("Accuracy (%)"), not in every cell.

## 4. Speaker notes are a second channel

`notes` is what the presenter says — never what the slide says. Structure (3–5
sentences): (1) the takeaway in speakable words; (2) where to look in the exhibit
("the third bar", "the right column"); (3) the transition to the next slide, or the
limitation if this is the last content slide. Add `time` when the workorder gives a
timing. Evidence quotations stay in `claim_source_map.json`; they are not appended to
the talk track. Forbidden in notes: "state the takeaway", "explain the figure", the slide's
own bullet text, evidence ids.

## 5. Language and typography (CJK)

- Match the workorder language exactly (`zh` / `en`); do not mix a Chinese deck with
  English titles. Keep proper nouns, method names and units in their original script.
- Fonts are applied by the builder — never name a font in `deck.json`. Studio uses the
  template's Latin theme font and an installed East-Asian font for Chinese; the render
  report lists substitutions and `result.json.uncertainty` records missing fonts.
- Chinese punctuation: full-width "，。；：（）" in Chinese text, half-width in
  numbers/units ("72.0%", "+19.4 个百分点"). No space between Chinese and
  full-width punctuation; one space between Chinese and Latin words is fine.
- Chinese titles stay ≤ 28 characters (≈ 56 width units); the claim band ≤ 40.

## 6. What never appears on a slide

Evidence ids (`E-S1-P4-01`), asset ids (`FIG-S1-1`), role names, "this slide",
"source: p.4" inside bullets (captions carry the source line), placeholders
("TBD", "XXX"), workflow words ("evidence", "locator", "plan"), instructions to
yourself. These fail the visible-text check and are reported.

## 7. Self-check before `build`

- [ ] Slide count equals brief.md exactly; cover first; closing last (or as workorder says)
- [ ] Every result the main claim needs has a slide; every slide has a reason to exist
- [ ] Every title is a claim (except cover/divider/closing); no title equals a bullet; no content slide is only a title
- [ ] Every number has a `source`; every figure id exists in brief.md; every
      workorder instruction has a slide tagged with `instruction`
- [ ] `notes` on every slide is a talk track, not slide text
- [ ] If a total duration is given, every slide has `time` and their sum fits
- [ ] After build, inspect every `LAYOUT_WARNING`: no one-character orphan line,
      small core figure or clipped caption remains without a documented reason
- [ ] Nothing on a slide names the workflow
