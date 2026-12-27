# Changelog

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
