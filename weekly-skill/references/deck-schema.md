# `deck.json` schema

`build` converts `deck.json` into the deck. Every field is optional unless marked
**required**. Unknown fields are ignored; aliases are accepted (`claim`/`key_message` for
`key`, `points` for `bullets`, `note`/`speaker_notes` for `notes`, `fig` for `figure`).

## Top level

| Field | Type | Meaning |
|---|---|---|
| `slides` | object[] **required** | one entry per slide, in delivery order |
| `language` | `zh` \| `en` | default: the workorder's language |
| `title`, `subtitle` | string | override the cover title/subtitle (default: `material.json`) |
| `meta` | string[] | cover meta lines (authors, affiliation, venue, date) |
| `mode` | `build` \| `edit` \| `adapt` | default: the workorder's mode |
| `audience` | string | used in notes/agenda only |
| `story` | object | optional narrative contract: `{"question", "main_claim", "key_evidence": ["Fig. 2", "Table 1"], "boundary"}`; `build` checks completeness and key-exhibit anchors |
| `visual_engine` | `studio` \| `legacy` | default `studio` for new build decks: native cards, metrics, figure spreads and data-driven charts. Edit/adapt always use the preservation renderer; `legacy` is a compatibility fallback |
| `time_budget_sec` | int | optional override; normally read automatically from workorder/case/task duration |
| `instructions` | object | explicit workorder mapping: `{"2": "applied: slide 3 retitled", "3": "partial: no such slide"}`; keys are the `[n]` from brief.md. Without it, `build` maps instructions automatically (slide position in build mode; `edit.slide` in edit mode) |
| `drop_unreferenced` | bool | edit/adapt: remove starting slides you did not mention (default `false`: they are kept in place) |
| `uncertainty` | string[] | surfaced in `result.json.uncertainty` |

## Slide entry

| Field | Type | Applies to | Meaning |
|---|---|---|---|
| `role` | string | all | `cover` `agenda` `section` `background` `gap` `question` `objective` `method` `result` `figure` `table` `comparison` `discussion` `limitation` `conclusion` `closing` `references` `content` (aliases such as `intro`, `results`, `summary`, `thanks` are mapped) |
| `title` | string **required** | all | the takeaway, claim-style (≤ ~48 width units; longer titles shrink) |
| `subtitle` | string | cover | sub-line under the title |
| `meta` | string[] | cover | lines under the subtitle |
| `key` | string | content roles | one-sentence key message, rendered as a band under the title. Missing → the title doubles as the key (band hidden) |
| `support_quote`, `key_source` | string | content roles | optional verbatim source sentence / precise locator for the key claim; `support_quote` narrows claim-level evidence and is also included in the slide's numeric audit |
| `bullets` | (string \| object)[] | content roles | `{"text": "...", "source": "p.4"}` or `{"text": "...", "support_quote": "verbatim source sentence"}`; plain strings are accepted; ≤ 5 (7 hard); `level: 1` for a sub-point |
| `cards` | object[] | Studio build | supplemental or replacement explanation cards: `{"title": "Why", "text": "...", "source": "p.4"}`. On a `steps` page they supplement (never replace) the flow; elsewhere use cards instead of bullets unless all content is intentionally present |
| `metrics` | object[] | Studio build | exact source-backed cover/result numbers: `{"value": "28.4", "label": "WMT14 EN-DE BLEU", "source": "Table 2, p.8"}`. Prefer 2–3 on a cover; avoid a separate metrics row on an auto-chart table |
| `chart` | object | Studio table | optional native bar-chart selection for a table: `{"label_column": 0, "value_column": 2, "metric_label": "Primary BLEU", "axis_max": 30}` (zero-based). `axis_max` is optional and must be ≥ every plotted value. Automatic only for 3–8 rows with exactly one non-negative, single-unit numeric column |
| `steps` | (string \| object)[] | `method` | 2–4 steps → numbered cards with arrows. `{"label": "Optional", "text": "...", "source": "p.3"}`; a leading "Step 1:" is stripped (the card prints STEP n) |
| `takeaways` | (string \| object)[] | `conclusion` | 2–4 takeaways → KEY cards |
| `boundary` | string \| object | `conclusion` | limit / next step → band under the cards |
| `figure` | string \| object | any | figure id from brief.md (`"FIG-S1-1"`). Object form: `{"id", "caption", "placement": "right|left|top|bottom", "source_note"}` |
| `caption` | string | with figure/table | "Fig. 2 | What it shows." — the source page line is appended automatically |
| `placement` | string | with figure | `right` (default) `left` `top` `bottom` |
| `table` | string \| object | any | id (`"DATA-S2-1"`, `"TAB-S1-1"`) → native editable table; or inline `{"headers": [...], "rows": [[...]], "source": "Table 1, p.4"}` |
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
| `"§3.2"`, `"Sec. 3"`, `"section 3"` | text units under that section heading |
| `"Introduction"`, `"Methods"`, `"结论"` (≤ 40 chars) | units under a matching section heading |
| `"results.csv"`, `"paper"` | all units of that source file |
| a verbatim quote (14+ chars) | the unit containing it (fuzzy fallback) |
| `"p.5 Fig. 1"`, `"§3, p.4, Table 1"` | the union |

Compound locators are fine. Anything unmatched is reported in `build` output
(`⚠ source locator not matched`) and left empty — nothing blocks.

### Numeric audit

Every number on a slide (title, key, bullets, cards, metrics, callout, table cells) is checked
against the evidence cited on that slide. A number not found there is searched
across the whole paper; if found, the page is added to the slide's evidence and
reported under `evidence auto-resolved`. If it exists nowhere, it is listed under
`number_exemptions` with the reason "not found in any source text", appears in
`result.json.human_review.exempted_numbers`, and `build` prints
`⚠ number(s) NOT found`. Years are exempt. Derived numbers (a difference you
computed) should be written as the paper states them, or avoided.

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
untouched (`keep` or unmentioned).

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
