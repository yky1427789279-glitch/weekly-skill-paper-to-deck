# Failure playbook — symptom → what `build` did → what you do

`build` never refuses to render a deck that has a parseable `slides` list. It repairs
what is mechanical (and prints every repair), reports what it could not fix, and marks
`result.json.status` `partial` when a core check fails. `partial` with a clear reason is
the honest outcome for a real gap — not something to hide.

## Input and environment (the **Input notes** and **Environment** sections of brief.md)

| Symptom | What happened | What you do |
|---|---|---|
| `PDF_PASSWORD_REQUIRED` | the paper PDF is encrypted; no text or figures were extracted (not a scanned-PDF problem) | do not guess the paper's content; build from the other supplied materials (notes, tables, images), say so in `uncertainty`; the result is honestly `partial` |
| `PDF_TEXT_EMPTY` / few evidence units | scanned or image-only PDF | rely on other sources (notes, tables, supplied images, OCR text if `/input` has it); keep the deck minimal and put the gap in `uncertainty`; never invent paper content |
| `PYMUPDF_MISSING` | PDF library absent | `pip install pymupdf`; if impossible, proceed with non-PDF sources |
| `inspect` lists no figures (`FIG-…`) | none extracted (vector art, captions not detected, formulas as images) | do not redraw; cite the page (`"source": "p.7"`) or the equation (`"Eq. 3"`) and describe the exhibit in a bullet; state it in `uncertainty` |
| figure id in brief.md but image missing | asset extraction failed | `build` drops the picture and cites the caption as a bullet (recorded in `uncertainty`); you can describe the figure in a bullet |
| no `target-template.pptx` | neutral 16:9 template generated at runtime (`TEMPLATE_MISSING`) | proceed; `uncertainty` says no template was supplied |
| *sparse template* in the Environment section | the template has no title/body placeholder on some layouts | nothing to do: text goes into native text boxes on the template's own layouts (masters/theme untouched); check the previews |
| edit/adapt requested but no starting deck | downgraded to build (`STARTING_DECK_MISSING`, error → `partial`) | check `editing/` and `adaptation/`; pass `--starting-deck PATH` to `inspect` if it lives elsewhere; otherwise deliver the build and say so |
| no `slide-workorder.json` | mode/count inferred from `case.json`/`task.md` (`WORKORDER_MISSING`) | follow `task.md`; record the inference in `uncertainty` |
| several candidate templates/decks | hint-based selection; candidates listed in `work/case_brief.json` | re-run `inspect --template PATH` / `--starting-deck PATH` if the choice is wrong |
| `python-pptx` / `pymupdf` missing | `build` prints `BUILD FAILED: DeckBuildError` | `pip install python-pptx pymupdf pillow`; if impossible, report the blocker — no PPTX can be produced |
| LibreOffice missing | no PDF/previews, `EXPORT_TOOL_MISSING`, render checks skipped, `partial` | look for `soffice` (set `OFFICE_BIN=/path/to/soffice`); if `environment/resources.yaml` names an `office-renderer`, convert `presentation.pptx` with it and re-run `build` (`--pdf-source PATH`); otherwise deliver the PPTX and say the PDF is missing |
| LibreOffice conversion fails once | `EXPORT_FAILED` with the stderr tail in `work/render_report.json` | run `build` again (first run can race a profile lock) |
| theme font not installed / no CJK font | shown in the Environment section before you build; after export `render_fonts` warns | keep the theme font; disclose in `uncertainty`; never rename fonts in the deck |

## deck.json

| `build` prints | Meaning | What you do |
|---|---|---|
| `ERROR: … has no slides list` / `could not convert` | JSON invalid or wrong shape | fix the JSON (the hint shows the minimal form); rebuild |
| `auto-fix: added/dropped … to meet the slide count` | the count was repaired with low-information pages | fine; make sure no result you need was dropped |
| `⚠ slide count N > maximum M` / `> requested M` | too many slides; agenda/section pages were dropped automatically, still over | remove N−M slides (merge results, drop dividers); rebuild |
| `⚠ slide count N < minimum M` / `< requested M` | too few; a closing/agenda page was added automatically, still short | add the missing result/discussion pages — do not pad with empty pages |
| `auto-fix (plan): k mechanical repair(s): …` | a validation error was repaired mechanically (shortened title, bullets moved to notes, locked-slide change discarded, …) — see `references/deck-schema.md` | nothing is lost: full text is in the notes; fix the source in `deck.json` if you want it on the slide |
| `auto-fix (layout): … moved into the speaker notes` | bullets that overflowed at the floor font size | fine; or split the slide and rebuild |
| `auto-fix: caption renumbered to the figure actually shown` | the caption named another figure than the picture below it | fine; keep captions starting with the label from brief.md |
| `⚠ schematic/architecture figure presented on a results slide` | a drawing stands where measurement evidence should | move it to the method page, or add the measurement figure/table |
| `⚠ source locator(s) not matched` | a `source` string did not resolve to any unit | use `p.N`, `Fig. N`, `Table N`, `Eq. N`, `§N` or a verbatim quote; the slide still rendered |
| `⚠ unknown figure/table id(s)` | id not in brief.md | use the ids printed in brief.md |
| `evidence auto-resolved for k number(s)` | a number was not in the cited pages but was found elsewhere in the paper | fine; optionally fix the `source` so the page is explicit |
| `⚠ number(s) NOT found anywhere in the sources` | a number on a slide exists nowhere in the paper | check the paper: correct the number, or remove it, or (if it is truly yours, e.g. a count of your own slides) leave it — it is listed in `human_review.exempted_numbers`. Never leave an invented data number |
| `⚠ … figure/table reference(s) to numbers the paper does not have` | text cites `Fig. 7` but the paper has three figures | cite a figure/table from brief.md or drop the reference |
| `note: slide text cites a different figure than the one shown` | the slide shows Fig. 2 but the text says Fig. 3 | check whether that is intended; otherwise fix the text or the figure |
| `⚠ … number+unit pair(s) whose unit differs from the paper` | `2.6 ms` where the paper says `2.6 s` | use the paper's unit |
| `⚠ … acronym(s)/method name(s) not found in the paper` | a name that occurs nowhere in the paper | use the paper's exact name |
| `workorder: … partial=k` | an instruction has no slide addressing it | tag or write the slide; or keep `partial` with the printed reason if the instruction genuinely does not apply |
| `✗ [plan.bullet_too_long]` / other `✗` lines | a validation error the repair loop could not fix mechanically | fix by hand (shorten, cite, …) and rebuild |

## Render and finalize

| check | Meaning | What you do |
|---|---|---|
| `render_text_fidelity` warn/fail | some slide text is missing from the PDF (clipping, overflow, glyph) | look at `preview/slide-XX.png`; shorten or split; avoid emoji/rare glyphs |
| `render_overflow_clipping` | a text block touches the page edge, or a page is blank | shorten title/bullets; a blank page means a figure failed to load — check the asset |
| `figure_policy` | picture cropped or < 48 PPI | the builder never crops — a kept picture was replaced wrongly; lower PPI → give the figure more room |
| `edit_scope_preservation` fail | a locked or `keep` slide changed | remove the fields/ops from that entry; every build starts from the starting deck, so this is recoverable |
| `workorder_coverage` fail | an instruction is `not_applicable` or unmapped | address it on the named slide, or map it with a real reason |
| `status: partial` with "The source PDF could not be read" | numbers/claims could not be audited | deliver only what you can vouch for; the gap is stated |
| `status: partial` after all of the above | a core check still fails | read `partial_reasons` in `result.json`; fix what is fixable within budget; otherwise deliver `partial` — it is the honest result |

`python3 …/ppt.py verify` re-checks the delivered folder (files, slide count, notes,
fonts, PDF pages, result.json contract, content_map, human_review) and prints
PASS / WARN / FAIL rows — fix the FAIL rows and rebuild.

## Budget

Priority when requests/time run low: (1) workorder instructions actually addressed,
(2) numbers, units, captions, figure fidelity, (3) a valid `presentation.pptx` +
`result.json` (both exist right after `inspect` as the safety-net draft, and again
after the first `build`), (4) a revision pass on the montage. Never start a third
`build` if the clock is close to the limit.

## Never

- fabricate a number, a unit, a curve, a condition or a conclusion that is not in the paper;
- present a baseline's or prior work's number as this paper's result, or a schematic as data;
- write a PDF/PNG by hand and present it as an export, or edit `result.json` by hand;
- put workflow words or ids on a slide;
- change the template's masters, theme fonts/colours or slide size;
- drop a result the main claim depends on just to make the slide count.
