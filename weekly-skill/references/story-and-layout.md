# Story, slides and layout — the rules that decide quality

Read this once before writing `deck.json` when the paper is long, the slide count is
tight, or the talk is in Chinese. Everything here maps to a scored dimension.

## 1. Storyline before slides

The deck is a **rewrite**, not a summary in section order. Decide three things first:

1. **The question** the paper asks (one sentence, in the paper's own terms).
2. **The main claim** the paper defends, and the 2–4 pieces of evidence it rests on.
3. **The boundary** — what the evidence does *not* show (dataset, regime, assumptions).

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
only if the workorder asks. **The count in brief.md wins** — exactly N, or anywhere
inside a stated range: drop agenda/section/limitation pages before dropping a result
the main claim depends on. Never pad with empty pages.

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
- **Results page**: one main result in title/key, the exhibit enlarged (the builder
  gives it ~60% width), ≤ 2 support bullets (ablation, cost, robustness), a `callout`
  with the single number. Do not put the method on the results page or results on the
  method page.
- **Method page**: 2–4 `steps`, each one action + one parameter; the cards render with
  arrows. No results numbers here.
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
  ("Fig. 3A", "Fig. 3B–C").
- **two exhibits side by side**: `"figure": ["FIG-S1-2", "FIG-S1-3"]` with one caption
  each — for a before/after or baseline/ours comparison that the audience must see
  together. Each gets about half the width; if a panel becomes unreadable, use two
  slides instead.
- **not-use**: decorative, duplicate, unreadable or irrelevant figures.
- **redraw from data** only when a `DATA-…` table exists: render it natively
  (`"table": "DATA-S2-1"`). Never redraw a curve from memory or from pixels.

What a figure *is* matters: brief.md tags architecture / pipeline / overview drawings
as `[schematic]`. A schematic explains the method — it belongs on the method page and
is **never** evidence of a result; a results page shows measurement figures and tables.
(`build` labels a schematic that ends up alone on a results page, but the right fix is
the storyline.) A caption always names the figure actually shown: start it with the
label from brief.md; a caption copied from another figure is renumbered by `build` and
reported.

Conflicts: if a figure visibly prints numbers that disagree with the text/table,
prefer the table, and record the conflict in `uncertainty`.

Tables: ≤ 7 rows on a slide (longer tables show the first 7 rows and the caption says
so); inline tables need `"source"`. Keep units in the header ("Accuracy (%)"), not in
every cell. A PDF table without structured rows cannot be re-typed reliably — cite it
by caption or quote its numbers in a bullet with the page as `source`.

## 3b. Numbers, units and names

- Quote numbers exactly as the paper prints them, **with the paper's unit**
  ("2.6 s", "28.4 BLEU", "91.4%"). `build` flags a number whose unit differs from
  the paper's and a figure/table number the paper does not have.
- A number that belongs to prior work or a baseline is labelled as such in the text
  ("prior best 25.8 BLEU", "baseline 72.0%"); never let it read as this paper's result.
- A derived number (a difference you computed) is written as the paper states it, or
  avoided — if you must show it, the paper's two source numbers are in the `source`.
- Use the paper's exact method/dataset names (`build` flags an acronym or name that
  occurs nowhere in the paper).

## 4. Speaker notes are a second channel

`notes` is what the presenter says — never what the slide says. Structure (3–5
sentences): (1) the takeaway in speakable words; (2) where to look in the exhibit
("the third bar", "the right column"); (3) the transition to the next slide, or the
limitation if this is the last content slide; (4) optionally one line on what to
answer if asked ("if asked about cost: 2.6 s per sample, slide 5"). Add `time` when the
workorder gives a timing. Forbidden in notes: "state the takeaway", "explain the
figure", the slide's own bullet text, evidence ids. `build` may append two kinds of
block after your talk track — "Full title/Full text" (something it shortened on the
slide) and "Additional points" (bullets it moved off a crowded slide); they are
labelled, they are yours to read, and the evidence block follows after a separator.

## 5. Language and typography (CJK)

- Match the workorder language exactly (`zh` / `en`); do not mix a Chinese deck with
  English titles. Keep proper nouns, method names and units in their original script.
- Fonts come from the template's theme — never name a font in `deck.json` (runs carry
  no explicit font, so PowerPoint, Keynote and LibreOffice all resolve the theme). If a
  theme font is not installed in the sandbox, the **Environment** section of brief.md
  says so before you build, the render report lists the substitution, and
  `result.json.uncertainty` carries it. Disclose, do not change the theme.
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

- [ ] Slide count equals brief.md (exactly N, or inside the range); cover first; closing last (or as workorder says)
- [ ] Every result the main claim needs has a slide; every slide has a reason to exist
- [ ] Every title is a claim; no title equals a bullet; no slide is only a title
- [ ] Every number has a `source` **and the paper's unit**; baseline / prior-work numbers are labelled
- [ ] Every figure id exists in brief.md; every `Fig. N` / `Table N` mentioned in text exists in the paper; no schematic alone on a results page
- [ ] Every workorder instruction has a slide tagged with `instruction`
- [ ] `notes` on every slide is a talk track, not slide text
- [ ] Nothing on a slide names the workflow

After `build`: read its report. Lines starting `auto-fix` are things the script repaired
(your text is intact in the notes); lines starting `⚠` are things only you can decide.
`python3 …/ppt.py verify` re-checks the delivered folder in one call.
