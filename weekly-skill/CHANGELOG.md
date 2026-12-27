# Changelog

## 3.2.0 — 2026-12-27

The 3.1.0 submission scored **69.67**, 5 points below the 3.0.0 submission (74.67); the platform
does not disclose per-check scores. Across the four proxy cases 3.1.0's repairs and audits never
fired on normal input (0 triggers), so the one behaviour change a graded run could see was that
`inspect` wrote an extractive safety-net draft into `/app/output` (v1 = draft, output folder
non-empty before the author's build). That default is reverted; everything else from 3.1.0 is
kept — it is inert on normal decks and only acts on the edge conditions it was written for.

### Changed

- `inspect` writes only the `result.json` skeleton again (plus `work/`). The safety-net draft is
  opt-in: `inspect --draft` (or `SLIDESKILL_DRAFT=1`) still produces the extractive PPTX + PDF
  marked `draft`; the first `build` is version v1 again.
- SKILL.md / README / failure-playbook: draft paragraph removed from the default flow.

## 3.1.0 — 2026-12-27

Item-by-item audit of the task statement after the first platform evaluation of 3.0.0 (74.67).
Every change is additive and reported; the two-command flow is unchanged.

### Added

- **Safety-net draft.** `inspect` builds the engine's extractive plan through the normal
  build → export → finalize path and leaves an openable PPTX + PDF + `result.json` (marked
  `draft`) in the output folder before any `deck.json` exists — the runtime contract's "save
  honest partial deliverables early". `--no-draft` skips it.
- **Environment report in brief.md** before anything is built: LibreOffice, theme fonts vs.
  installed fonts (CJK-capable or not), template layouts with/without title and body
  placeholders (`TEMPLATE_PLACEHOLDERS_SPARSE`), `environment/resources.yaml` (also looked up
  next to the work dir), plus **Input notes** for every intake/evidence exception.
- **Plan repair loop.** `build` re-validates and mechanically fixes what would otherwise be a
  hard `plan_validation` failure: over-long titles and bullets shortened at clause boundaries
  (full text in the notes), more than 7 bullets → extras moved to the notes, missing
  title/claim/notes/evidence, empty content slides (one verbatim source sentence), unknown
  figure/table ids, missing image files, unstructured PDF tables, inline tables without
  evidence, **changes on locked slides discarded**, duplicate / out-of-range / target-less edit
  entries, malformed ops. Every repair is printed (`auto-fix (plan)`) and stored in
  `result.json.build_audit`.
- **Layout fit.** `build` trial-renders the plan; bullets that still overflow at the floor font
  size move into a labelled notes block (a lone last bullet is shortened) — nothing is clipped.
- **Audits**: units next to numbers vs. the paper (`2.6 ms` vs `2.6 s`), figure/table numbers
  cited in slide text (`Fig. 7` the paper does not have; text citing a different figure than the
  one shown), acronyms / method names absent from the paper. Captions are renumbered to the
  figure actually shown; a schematic figure on a results page is labelled as such. All written
  to `result.json.build_audit.reference_audit` and `uncertainty`.
- **Slide-count range** (`"8-10"`): exact / range / free policies; trim over the maximum,
  pad under the minimum. `--slides` override pins one number.
- **Encrypted PDFs**: `PDF_PASSWORD_REQUIRED` (no guessing; result downgraded to `partial` even
  if mechanical checks pass) and `PDF_ENCRYPTED_OPENED` (permissions-only encryption); no longer
  mis-reported as `PDF_TEXT_EMPTY`.
- **Equation locators** `"Eq. N"` / `"Equation (3)"` / `"式(3)"` resolve to the unit carrying the
  display equation; brief.md lists the equations it can find. Figures are tagged
  `[schematic]` / `[results]` in brief.md.
- **Two figures side by side**: `"figure": ["FIG-…", "FIG-…"]` with one caption each.
  Truncated tables disclose it in the caption.
- **`ppt.py verify`**: independent self-check of an output folder (files, slide count, notes,
  editable text, font floor, PDF pages, result.json contract / status / content_map /
  human_review) — the documented 自查方法.
- `scripts/requirements.txt`; README sections for inputs/outputs, dependency versions and
  licenses, template requirements, boundary conditions, self-check, maintenance and reuse.

### Fixed

- `build` crashed with a traceback whenever the model wrote **fewer** slides than requested
  (the auto-added-slides line treated role names as dicts) — no deck beyond the skeleton.
- `deck.json` nested under another key (`{"deck": {"slides": […]}}`) is accepted.
- A failed build now writes `status: failed/partial` with the reason instead of leaving the
  previous `result.json` untouched.
- SKILL.md: skill-directory fallback when the package is not at `/skills/weekly-skill`; Chinese
  trigger words in the description (498 chars); workorder constraints in brief.md; "Next" points
  at §2.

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
