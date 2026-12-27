# `deck.json` schema

`build` converts `deck.json` into the deck. Every field is optional unless marked
**required**. Unknown fields are ignored; aliases are accepted (`claim`/`key_message` for
`key`, `points` for `bullets`, `note`/`speaker_notes` for `notes`, `fig` for `figure`).
The `slides` list may sit at the top level or nested under `deck` / `pages` / `outline`.

## Top level

| Field | Type | Meaning |
|---|---|---|
| `slides` | object[] **required** | one entry per slide, in delivery order |
| `language` | `zh` \| `en` | default: the workorder's language |
| `title`, `subtitle` | string | override the cover title/subtitle (default: `material.json`) |
| `meta` | string[] | cover meta lines (authors, affiliation, venue, date) |
| `mode` | `build` \| `edit` \| `adapt` | default: the workorder's mode |
| `audience` | string | used in notes/agenda only |
| `instructions` | object | explicit workorder mapping: `{"2": "applied: slide 3 retitled", "3": "partial: no such slide"}`; keys are the `[n]` from brief.md. Without it, `build` maps instructions automatically (slide position in build mode; `edit.slide` in edit mode) |
| `drop_unreferenced` | bool | edit/adapt: remove starting slides you did not mention (default `false`: they are kept in place) |
| `uncertainty` | string[] | surfaced in `result.json.uncertainty` |

**Slide count.** brief.md states the count as the workorder gives it: exactly N, or a
range such as 8–10. `build` enforces it: over the maximum, agenda/section pages are
dropped first; under the minimum, a closing/agenda page is added. Content pages are
never dropped silently — if the count still cannot be met, the deck is delivered with a
`⚠ slide count` line and you decide.

## Slide entry

| Field | Type | Applies to | Meaning |
|---|---|---|---|
| `role` | string | all | `cover` `agenda` `section` `background` `gap` `question` `objective` `method` `result` `figure` `table` `comparison` `discussion` `limitation` `conclusion` `closing` `references` `content` (aliases such as `intro`, `results`, `summary`, `thanks` are mapped) |
| `title` | string **required** | all | the takeaway, claim-style (≤ ~48 width units ≈ 48 Latin / 24 CJK characters; longer titles are shortened at a clause boundary and the full title goes to the notes) |
| `subtitle` | string | cover | sub-line under the title |
| `meta` | string[] | cover | lines under the subtitle |
| `key` | string | content roles | one-sentence key message, rendered as a band under the title. Missing → the title doubles as the key (band hidden) |
| `bullets` | (string \| object)[] | content roles | `{"text": "...", "source": "p.4"}` or a plain string; ≤ 5 shown comfortably (7 is the hard cap — beyond that the extra bullets move into the notes); `level: 1` for a sub-point |
| `steps` | (string \| object)[] | `method` | 2–4 steps → numbered cards with arrows. `{"label": "Optional", "text": "...", "source": "p.3"}`; a leading "Step 1:" is stripped (the card prints STEP n) |
| `takeaways` | (string \| object)[] | `conclusion` | 2–4 takeaways → KEY cards |
| `boundary` | string \| object | `conclusion` | limit / next step → band under the cards |
| `figure` | string \| object \| array | any | figure id from brief.md (`"FIG-S1-1"`); **two ids** → side by side. Object form: `{"id", "caption", "placement": "right|left|top|bottom", "source_note"}` |
| `caption` | string \| string[] | with figure/table | "Fig. 2 | What it shows." — one per figure when two are shown; the source page line is appended automatically. A caption that names a different figure than the one shown is renumbered to the real label |
| `placement` | string | with figure | `right` (default) `left` `top` `bottom` |
| `table` | string \| object | any | id (`"DATA-S2-1"`, `"TAB-S1-1"`) → native editable table; or inline `{"headers": [...], "rows": [[...]], "source": "Table 1, p.4"}`. Tables longer than 7 rows show the first 7 and say so in the caption |
| `callout` | string \| object | any | bottom band: a key number (`"91.4% · +19.4 pp"`, bold) or a sentence (regular weight). Object: `{"text", "source"}` |
| `notes` | string **required** | all | the talk track: what to say, what to point at, the transition (≥ 24 chars). Missing → a role-specific default is written and reported |
| `time` | int | all | planned seconds on this slide |
| `source` | string \| string[] | all | human locator(s) for the whole slide → `content_map` + evidence (see below) |
| `instruction` | int \| int[] | all | the workorder instruction(s) this slide fulfils (`[n]` in brief.md) |
| `edit` | object | edit/adapt | see below |

### `source` locators (resolved to evidence units automatically)

| You write | Resolves to |
|---|---|
| `"p.4"`, `"page 4"`, `"第4页"` | every text unit on that page of the paper |
| `"Fig. 2"`, `"Figure 2"`, `"图2"` | the figure caption unit (+ the image asset) |
| `"Table 1"`, `"表1"` | the table caption unit |
| `"Eq. 3"`, `"Equation (3)"`, `"式(3)"` | the unit carrying display equation (3) |
| `"§3.2"`, `"Sec. 3"`, `"section 3"` | text units under that section heading |
| `"Introduction"`, `"Methods"`, `"结论"` (≤ 40 chars) | units under a matching section heading |
| `"results.csv"`, `"paper"` | all units of that source file |
| a verbatim quote (14+ chars) | the unit containing it (fuzzy fallback) |
| `"p.5 Fig. 1"`, `"§3, p.4, Table 1"` | the union |

Compound locators are fine. Anything unmatched is reported in `build` output
(`⚠ source locator not matched`) and left empty — nothing blocks.

### Audits run by `build` (advisory: reported, written to `result.json.build_audit`, never blocking)

| Audit | What is checked | Where it lands |
|---|---|---|
| numbers | every number in title/key/bullets/callout/table cells appears in the cited evidence; missing citations are resolved from the whole paper; PDF-spacing artefacts (`7 . 7 · 10 19`) are exempted with the locator | `evidence auto-resolved`, `⚠ number(s) NOT found`, `human_review.exempted_numbers` |
| references | every `Fig. N` / `Table N` / `图N` / `表N` mentioned on a slide exists in the paper; text that cites a different figure than the one shown is noted | `⚠ … reference(s)`, `uncertainty` |
| units | the unit printed next to a number is a unit the paper uses for that number (`2.6 ms` vs `2.6 s`) | `⚠ … unit(s)`, `uncertainty` |
| terms | acronyms / method names on slides occur in the paper | `⚠ … method name(s)` |
| captions | the caption names the figure actually shown; a `[schematic]` figure on a results page is labelled "(schematic, not experimental data)" | `auto-fix: caption renumbered`, `⚠ schematic … on a results slide` |

### Repairs `build` makes to the plan (each one printed as `auto-fix (plan)`)

| Situation | Repair |
|---|---|
| title above the hard width limit | shortened at a clause boundary; full title appended to the notes |
| a bullet above the hard length limit, or more than 7 bullets | shortened / extra bullets moved into the notes (full text kept) |
| content slide with no title / no claim / no bullets / no notes | title from the first bullet or the role; claim = title; one verbatim sentence from the cited source as a bullet; default talk track |
| no evidence on a slide | metadata (material.json) evidence, reported |
| figure/table id unknown, image file missing, PDF table without rows | the figure/table is dropped and its caption is cited as a bullet; recorded in `uncertainty` |
| inline table without evidence | evidence from the slide, from the cell values, or metadata |
| a locked starting slide was changed | the change is discarded (the slide stays `keep`), reported |
| two entries edit the same starting slide; an entry names a slide that does not exist; a `remove` without target; a malformed op | merged / turned into a new slide / dropped / op removed — reported |
| first slide is not a cover (edit/adapt) | accepted (`allow_no_cover`), reported |

### Layout fit (`auto-fix (layout)`)

`build` trial-renders the plan; bullets that still overflow their box at the minimum
font size are moved — whole, from the end — into a labelled block of the speaker notes
("补充要点…" / "Additional points…"). A single last bullet that still does not fit is
shortened at a clause boundary with its full text in the notes. Nothing is clipped and
no text is shrunk below the floor.

## Edit / adapt entries

| Field | Meaning |
|---|---|
| `edit.slide` | 1-based slide number in the **starting deck** |
| `edit.action` | `keep` \| `update` (default when `slide` is set) \| `new` \| `remove` |
| `edit.after` | with `action: new`: insert after this starting slide |
| `edit.ops` | object[] — see below |
| `edit.reason` | why (goes to `change_records`) |

Fields you add to an `update` entry (`title`, `key`, `bullets`, `callout`, `figure`,
`table`, `notes`) **replace** that part of the slide; fields you omit keep the
existing content. A title-only edit keeps body, figure and notes. `role` is inferred
from the starting deck when omitted. Slides you do not mention are kept in place in
their original order (unless `drop_unreferenced: true`). Locked slides must stay
untouched (`keep` or unmentioned) — anything else is discarded.

### `ops`

| op | arguments | effect |
|---|---|---|
| `set_title` | `text` | replace the title, keeping its box and style |
| `replace_text` | `find`, `replace`, optional `name` (shape name) | string replace inside runs; formatting outside the match is kept |
| `set_bullets` | `bullets` | rewrite the body bullets (strings or `{text, source}`) |
| `set_callout` | `text` | set / update the bottom band (empty text removes it) |
| `set_notes` | `text` | replace the speaker notes verbatim |
| `delete_shape` | `name` | remove the shape with that exact name |
| `replace_picture` | `figure` (id), `caption`, `source_note` | replace / insert a figure from the indexed assets |

## Examples

### build — a results page with a native data table

```json
{"role": "table", "title": "M is faster than the baseline despite verification",
 "key": "Runtime 2.6 s per sample vs 4.7 s; memory stays below 3.2 GB.",
 "table": "DATA-S2-1", "caption": "Table 1 | Accuracy and runtime of the four methods.",
 "bullets": [{"text": "Oracle is slower (9.1 s) for 2.6 points more", "source": "p.5"}],
 "notes": "Read the runtime column left to right; M beats the baseline because verification prunes candidates early.",
 "source": "§3.1, p.5", "time": 45}
```

### build — two figures side by side

```json
{"role": "result", "title": "Verification helps on both splits", "key": "The gain holds for the clean and the noisy split.",
 "figure": ["FIG-S1-2", "FIG-S1-3"], "caption": ["Fig. 2 | Clean split.", "Fig. 3 | Noisy split."],
 "callout": "+19.4 pp on both", "notes": "Point at the M bar in each panel, then contrast the ablation bars.",
 "source": "p.4"}
```

### build — an inline table

```json
{"role": "table", "title": "Three datasets, one protocol",
 "table": {"headers": ["Dataset", "Docs", "Labels"], "rows": [["A", "1,204", "12"], ["B", "870", "9"]], "source": "Table 2, p.6"},
 "notes": "Stress that the protocol was identical across the three datasets."}
```

### edit — retitle slide 2, fix a wording on slide 5, add a takeaway page after slide 3

```json
{"slides": [
  {"edit": {"slide": 2, "action": "update", "reason": "workorder [2]"}, "title": "方法 M 概览：检索与验证两个阶段", "source": "p.3"},
  {"edit": {"slide": 5, "action": "update", "reason": "hedge"}, "ops": [{"op": "replace_text", "find": "proves", "replace": "supports"}]},
  {"role": "conclusion", "title": "核验阶段是主要来源", "takeaways": [{"text": "准确率 72.0% → 91.4%", "source": "p.4"}],
   "boundary": "单一合成基准", "notes": "回到开场问题，用两条结论收束。", "edit": {"action": "new", "after": 3}}
]}
```

### adapt — one changed title, everything else carried over

```json
{"slides": [{"edit": {"slide": 3, "action": "update", "reason": "sharpen"}, "title": "Prior work reaches only 68.5%", "source": "p.2"}]}
```
