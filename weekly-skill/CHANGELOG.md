# Changelog

## 4.0.0 — 2026-12-28

Major build-mode visual revision after controlled comparisons showed that contract additions alone did not improve the deck.

- Add the Studio native-shape renderer for new build decks: cover metrics, argument cards,
  mechanism flows, figure–interpretation spreads, conclusion cards, native tables and
  data-driven bar charts. Edit/adapt retain the preservation renderer; `visual_engine:
  "legacy"` remains available for compatibility.
- Bar charts use source-table labels/values, a zero baseline and visible linear ticks.
  Automatic selection is limited to 3–8 rows with one non-negative, single-unit numeric
  column; year-like, mixed-unit, negative, missing or ambiguous multi-column data stay
  tabular unless an explicit valid selection is supplied. Zero values have no bar.
- `chart_rendered` events identify the actual selected columns and rows. Finalize audits
  those visible fields; a table fallback still audits every cell. This removes the former
  contradiction between explicit chart selection and content-map completeness.
- Source arrays become readable footer locators automatically. Missing and blank figures
  are distinguished as `missing_not_placed` and `blank_not_placed`; neither leaves an empty
  exhibit frame. Studio-only visible-text checks do not contaminate legacy/edit/adapt.
- Authoring guidance now requires descriptive figure labels, explicit development/config
  qualifiers, same-exhibit result callouts, and coverage of order/position mechanisms when
  the architecture requires them. Section labels no longer skip numbers.

Validation: four end-to-end regressions; Studio feature, legacy fallback and selected-chart
regressions; two isolated fresh Agent trials completed in 704.5 s and 408.7 s with one
preview revision each and final 23 pass / 0 warn / 0 fail. A separate one-round anonymous
review scored the old/new/no-Skill decks 76/86/93; this is local diagnostic evidence, not
an official-score prediction.

## 3.3.1 — 2026-12-27

Post-blind-review targeted fixes. Later submitted as Attempt 185151; official total 74.00. The scorecard did not expose a separate GitHub-points field.

- Speaker notes no longer receive an appended evidence dump; source extracts remain in
  `claim_source_map.json`. Native table text can use up to 15.5 pt when row geometry permits.
- Blank/near-blank extracted rasters are detected and not placed. Their captions are excluded
  from visible-claim/completeness checks, while content_map records `rendered: false` and
  `figure_policy` warns instead of hiding the omission.
- Tall-figure guidance now keeps 2–3 concise side interpretation points instead of prescribing
  an empty dedicated page; blank figures require replacement in the same preview revision.
- Finalize reads current-build events/exceptions rather than accumulating resolved warnings from
  earlier versions; full history remains in state and versions.

Validation: 17 focused feature assertions and four end-to-end regressions. A replay of the
v3.3.0 blank-Figure-3 deck records `blank_not_placed`, zero note evidence dumps and no hard
compliance failure. One fresh independent Agent trial completed a 10-slide PPT/PDF in 474.53 s
with one preview revision and replaced the blank exhibit with a source-backed native table.

## 3.3.0 — 2026-12-27

Contract and authoring-quality revision on top of the 3.0.1 rollback. Not submitted.

- Parse explicit total presentation durations from structured metadata or task.md, expose the
  budget in brief.md, and warn on unallocated/over-budget slide times; absent durations keep
  the old optional-time behaviour.
- Add optional `story.question/main_claim/key_evidence/boundary` fields and check that key
  exhibits are anchored on actual slides. No slides are generated from the story object.
- Add `support_quote` / `key_source` for claim-level evidence. Verbatim quotes are matched
  before locator punctuation stripping, preventing fuzzy self-citation of deck.json.
- Rank only already-cited units in `claim_source_map` and retain at most three per claim;
  slide-level numeric audit keeps the full citation set. Cross-language lexical overlap is
  reported as not scored instead of being mislabelled as weak evidence.
- Count inline native tables in `metrics.tables_used`; repair DELIVERY_NOTES rebuild commands
  and the stale `slideskill.py` provenance string.
- Add non-blocking Chinese title/key concision warnings, require inspection of small-figure
  `LAYOUT_WARNING`s, and document dedicated slides for dense/tall architecture figures.
- `inspect` now writes `work/reading_pack.md`, a deterministic source-navigation pack with
  question/method/result/boundary excerpts and exhibit locators. It does not write a deck draft.

Validation: 14 focused feature assertions, three retained rollback checks and four end-to-end
build/edit/adapt/real-paper cases. Agent A/B results are recorded separately before submission.

## 3.0.1 — 2026-12-27

Rollback to the 3.0.0 model-facing surface after three platform submissions scored
74.6667 (3.0.0), 69.6667 (3.1.0) and 65.0 (3.2.0). The platform exposes no per-check
breakdown, so those scores do not identify a cause; this release isolates the original
surface instead of adding more inferred fixes. Not submitted yet.

The `SKILL.md`, authoring schema, conversion rules and normal-input rendering behaviour
are restored from commit `14d684d` (the first submission). Only failure-path fixes are
retained; they do not rewrite a valid deck:

- `build` no longer crashes when the model writes fewer slides than requested (the
  auto-added-slide report treated role names as dictionaries).
- A slide list nested under `deck` / `pages` / `outline` / `plan` / `presentation` /
  `data` / `result` is accepted.
- A build exception writes `status: failed` (or `partial` when an earlier PPTX exists)
  with the reason instead of leaving a stale `result.json`.

The 3.1/3.2 plan-repair loop, layout-driven bullet moves, unit/reference/term audits,
range-count handling, environment report, equation locators, multi-figure additions and
`verify` command are not part of this rollback. The extractive draft remains absent, as
it was in 3.0.0.

## 3.0.0 — 2026-12-27

Rewrite of the model-facing surface for the 论文转学术 PPT task (sibling of 学术 PPT 生成与编辑).
The engine (template inheritance, evidence index, numeric audit, export, compliance) is carried
over from 2.0.1; everything the model sees is new.

### Changed

- **Two commands instead of eighteen.** `scripts/ppt.py inspect` (reads `/input`, indexes the
  paper, prints `work/brief.md`, writes `work/paper.txt` and a `result.json` skeleton) and
  `scripts/ppt.py build` (deck.json → PPTX + PDF + previews + result.json). `check-package`
  stays as the submission lint.
- **`deck.json` replaces `slide_plan.json` as the authoring format.** Human-readable `source`
  locators (`p.4`, `Fig. 2`, `Table 1`, `§3.1`, file names, verbatim quotes) are resolved to
  evidence units automatically; `key` / `steps` / `takeaways` / `boundary` / `notes` / `time`
  replace the engine's internal field names; role aliases are accepted.
- **Validation is advisory, never blocking.** Numbers without a citation are resolved from the
  paper and the page is attached; PDF-spacing artefacts (`7 . 7 · 10 19`) are exempted with the
  locator; numbers absent everywhere are exempted with "not found" and listed in
  `human_review`. Workorder instructions are mapped automatically (build: by slide position,
  edit/adapt: by starting slide). Slide count is enforced by dropping agenda/section pages or
  adding closing/agenda, and reported when still off.
- **edit/adapt sparse authoring.** Unmentioned starting slides are kept in place in deck order
  (`edit.after` for new slides); roles are inferred from the starting deck; auto-fixes apply to
  new slides only so a title-only edit keeps body, figure and notes.
- **SKILL.md: 161 lines**, description 499 chars (harness catalog bound), self-contained happy
  path; three references (`deck-schema`, `story-and-layout`, `failure-playbook`).
- Role cards hug their text, grow the font to fill (≤ 22 pt), are vertically centred and get
  arrows between STEP cards; a conclusion `boundary` renders as a regular-weight band instead of
  a fourth KEY card; sentence callouts are regular weight so they never overflow the band.
- `brief.md` filters the outline to numbered/standard section headings and drops in-text
  "Table 2 summarizes…" references from the table list; small integers are hidden from key
  numbers.

### Removed

- `slideskill.py` and its 15 authoring subcommands (doctor, prepare, outline, find-evidence,
  evidence, plan-template, validate-plan, auto-plan, export, finalize, all, diff, rollback,
  audit, status, selftest) from the shipped skill; `sslib/selftest.py`; nine engineering
  references replaced by three author-facing ones. Versioning, diff and rollback records are
  still produced by `build`.

### Kept

- `sslib/{core,intake,evidence,plan,deck,static_qa,versioning,render,finalize}.py` from 2.0.1;
  `local_baseline.py` for A/B audits.

## 2.0.1 — 2026-12-26

Effective-bullets view shared by validator/builder/content_map; sparse edit plans keep
`_provided` across finalize; role cards; result-first skeleton; `desired_slide_count` read
from the workorder; finalize survives unmatched numbers.

## 1.x — 2026-12-25

First complete pipeline (evidence ids, numeric audit, template inheritance, PDF export checks,
versioning) and submission package.
