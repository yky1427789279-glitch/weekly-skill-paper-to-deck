# Failure playbook — symptom → what `build` did → what you do

`build` never refuses to render a deck that has a parseable `slides` list. It auto-fixes
what is mechanical, reports what it could not fix, and marks `result.json.status`
`partial` when a core check fails. `partial` with a clear reason is the honest outcome
for a real gap — not something to hide.

## Input and environment

| Symptom | What happened | What you do |
|---|---|---|
| `inspect` says `PDF_TEXT_EMPTY` / few evidence units | scanned or image-only PDF | rely on other sources (notes, tables, supplied images, OCR text if `/input` has it); keep the deck minimal and put the gap in `uncertainty`; never invent paper content |
| `inspect` lists no figures (`FIG-…`) | none extracted (vector art, or captions not detected) | do not redraw; cite the page (`"source": "p.7"`) and describe the figure in a bullet; state it in `uncertainty` |
| figure id in brief.md but image missing | asset extraction failed | same as above — use the caption unit as evidence, omit `"figure"` |
| no `target-template.pptx` | neutral 16:9 template generated at runtime (`TEMPLATE_MISSING`) | proceed; `uncertainty` says no template was supplied |
| edit/adapt requested but no starting deck | downgraded to build (`STARTING_DECK_MISSING`, error → `partial`) | check `editing/` and `adaptation/`; pass `--starting-deck PATH` to `inspect` if it lives elsewhere; otherwise deliver the build and say so |
| no `slide-workorder.json` | mode/count inferred from `case.json`/`task.md` (`WORKORDER_MISSING`) | follow `task.md`; record the inference in `uncertainty` |
| several candidate templates/decks | hint-based selection; candidates listed in `work/case_brief.json` | re-run `inspect --template PATH` / `--starting-deck PATH` if the choice is wrong |
| `python-pptx` / `pymupdf` missing | `build` prints `BUILD FAILED: DeckBuildError` | `pip install python-pptx pymupdf pillow`; if impossible, report the blocker — no PPTX can be produced |
| LibreOffice missing | no PDF/previews, `EXPORT_TOOL_MISSING`, render checks skipped, `partial` | look for `soffice` (set `OFFICE_BIN=/path/to/soffice`); if the runtime exposes an `office-renderer`, convert `presentation.pptx` with it and re-run `build`; otherwise deliver the PPTX and say the PDF is missing |
| LibreOffice conversion fails once | `EXPORT_FAILED` with the stderr tail in `work/render_report.json` | run `build` again (first run can race a profile lock) |
| no CJK font in the sandbox | PDF substitutes; `render_fonts` warns | keep the theme font; disclose in `uncertainty` |

## deck.json

| `build` prints | Meaning | What you do |
|---|---|---|
| `ERROR: … has no slides list` / `could not convert` | JSON invalid or wrong shape | fix the JSON (the hint shows the minimal form); rebuild |
| `⚠ slide count N > requested M` | too many slides; agenda/section pages were dropped automatically, still over | remove N−M slides (merge results, drop dividers); rebuild |
| `⚠ slide count N ≠ requested M` | too few; a closing/agenda was added automatically, still short | add the missing result/discussion pages — do not pad with empty pages |
| `⚠ source locator(s) not matched` | a `source` string did not resolve to any unit | use `p.N`, `Fig. N`, `Table N`, `§N` or a verbatim quote; the slide still rendered |
| `⚠ unknown figure/table id(s)` | id not in brief.md | use the ids printed in brief.md |
| `evidence auto-resolved for k number(s)` | a number was not in the cited pages but was found elsewhere in the paper | fine; optionally fix the `source` so the page is explicit |
| `⚠ number(s) NOT found anywhere in the sources` | a number on a slide exists nowhere in the paper | check the paper: correct the number, or remove it, or (if it is truly yours, e.g. a count of your own slides) leave it — it is listed in `human_review.exempted_numbers`. Never leave an invented data number |
| `workorder: … partial=k` | an instruction has no slide addressing it | tag or write the slide; or keep `partial` with the printed reason if the instruction genuinely does not apply |
| `✗ [plan.locked_slide_modified]` | you changed a locked slide | make it `keep` (or remove the entry) |
| `✗ [plan.bullet_too_long]` / `title_too_long` | text above the hard width limit | shorten; move detail to `notes` |
| `! [plan.notes_short]` | talk track < 24 chars | write what to say |
| `! [plan.thin_slide]` | a content slide with one line and no visual | add a second point, a `callout`, or merge it |
| `! [plan.title_generic]` | a label instead of a claim ("Results") | rewrite as the takeaway |
| `! [plan.language_mismatch]` | deck language differs from the workorder | translate titles/bullets/notes or set `language` |

## Render and finalize

| check | Meaning | What you do |
|---|---|---|
| `render_text_fidelity` warn/fail | some slide text is missing from the PDF (clipping, overflow, glyph) | look at `preview/slide-XX.png`; shorten or split; avoid emoji/rare glyphs |
| `render_overflow_clipping` | a text block touches the page edge, or a page is blank | shorten title/bullets; a blank page means a figure failed to load — check the asset |
| `figure_policy` | picture cropped or < 48 PPI | the builder never crops — a kept picture was replaced wrongly; lower PPI → give the figure more room |
| `edit_scope_preservation` fail | a locked or `keep` slide changed | remove the fields/ops from that entry; every build starts from the starting deck, so this is recoverable |
| `workorder_coverage` fail | an instruction is `not_applicable` or unmapped | address it on the named slide, or map it with a real reason |
| `status: partial` after all of the above | a core check still fails | read `partial_reasons` in `result.json`; fix what is fixable within budget; otherwise deliver `partial` — it is the honest result |

## Budget

Priority when requests/time run low: (1) workorder instructions actually addressed,
(2) numbers, captions, figure fidelity, (3) a valid `presentation.pptx` + `result.json`
(both exist right after the first `build`), (4) a revision pass on the montage. Never
start a third `build` if the clock is close to the limit.

## Never

- fabricate a number, a curve, a condition or a conclusion that is not in the paper;
- write a PDF/PNG by hand and present it as an export, or edit `result.json` by hand;
- put workflow words or ids on a slide;
- change the template's masters, theme fonts/colours or slide size;
- drop a result the main claim depends on just to make the slide count.
