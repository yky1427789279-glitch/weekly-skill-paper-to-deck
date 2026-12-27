"""Compliance checks and result assembly.

Turns the generated deck + plan + evidence index + render report into
`/app/output/result.json` (with the required output-contract root fields),
`plan.json`, `claim_source_map.json`, `change_records.json`, `versions.json`,
`compliance_report.json`, `render_report.json` and `DELIVERY_NOTES.md`.
"""
from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from .core import (
    SKILL_VERSION,
    cjk_ratio,
    dedupe_exceptions,
    exception,
    extract_numbers,
    file_record,
    norm_text,
    now_iso,
    read_json,
    sha256_file,
    truncate,
    write_json,
    write_text,
)
from .evidence import index_units_by_id, locator_string
try:
    from . import static_qa
except Exception:  # pragma: no cover
    static_qa = None  # type: ignore
from .intake import profile_template
from .plan import (
    ADMIN_ROLES,
    HARD_TITLE_UNITS,
    claim_visible,
    collect_global_number_context,
    effective_bullets,
    exemption_reason,
    exemption_token,
    normalise_plan,
    notes_talk,
    slide_evidence_ids,
    table_cell_texts,
    validate_plan,
    visible_texts,
)
from .versioning import load_change_records, load_versions, strip_internal_plan


_WORD_RE = re.compile(r"[A-Za-z][A-Za-z0-9._%-]+|[\u4e00-\u9fff]|\d+(?:\.\d+)?%?")
_CJK_RE = re.compile(r"[\u4e00-\u9fff]")
# Sub/superscripts, arrows, math operators and variation selectors are re-encoded in PDF text
# extraction; units containing them are reported separately instead of counted as fidelity misses.
_EXOTIC_TEXT_RE = re.compile(r"[\u2070-\u209f\u2190-\u21ff\u2200-\u22ff\u2a00-\u2aff\ufe0f]")
_STOPWORDS = {
    "the", "and", "for", "with", "that", "this", "from", "are", "was", "were", "has", "have",
    "not", "but", "its", "our", "their", "than", "into", "also", "can", "may", "which",
    "these", "those", "been", "being", "more", "most", "such", "using", "used", "based",
    "study", "paper", "we", "by", "on", "of", "in", "to", "as", "at", "an", "is", "it",
    "or", "be", "a", "only", "such", "when", "where", "while", "over", "under", "about",
}


def _content_tokens(text: str) -> set[str]:
    toks = _WORD_RE.findall(text or "")
    out: set[str] = set()
    for t in toks:
        low = t.lower()
        if "\u4e00" <= low <= "\u9fff" or len(low) > 1:
            if low not in _STOPWORDS:
                out.add(low)
    return out


def _lexical_overlap(claim: str, evidence_text: str) -> float:
    """Share of the claim's content tokens that also occur in the cited evidence text."""
    ct = _content_tokens(claim)
    if not ct:
        return 1.0
    et = _content_tokens(evidence_text)
    return round(len(ct & et) / len(ct), 3)


def _rank_claim_units(claim_text: str, claim_units: list[tuple[str, dict[str, Any]]]) -> list[tuple[str, dict[str, Any]]]:
    """Rank only units already cited by the claim; never introduce new evidence.

    This is a deterministic presentation ranking, not a semantic-entailment decision.
    Substantive units outrank headings/references, then exact claim numbers, lexical
    overlap and shared technical terms. Original citation order breaks every tie.
    """
    numbers = [n.get("raw") for n in extract_numbers(claim_text or "")]
    tokens = _content_tokens(claim_text or "")
    ranked = []
    for position, (eid, unit) in enumerate(claim_units):
        text = str(unit.get("text") or "")
        kind = str(unit.get("kind") or "").lower()
        # Some PDF extractors type section labels as paragraphs. A short, number-free
        # label is still weaker support than the paragraph/caption that explains it.
        explicit_nonclaim = kind in {"heading", "reference", "references"}
        short_label = len(text.strip()) < 60 and not extract_numbers(text)
        # Full paragraphs/captions → short label-like paragraphs → explicit headings/refs.
        support_tier = 2 if explicit_nonclaim else (1 if short_label else 0)
        number_hits = sum(1 for raw in numbers if raw and raw in text)
        overlap = _lexical_overlap(claim_text or "", text)
        shared = len(tokens & _content_tokens(text))
        ranked.append(((support_tier, -number_hits, -overlap, -shared, position), (eid, unit)))
    return [item for _, item in sorted(ranked, key=lambda pair: pair[0])]


def _best_quote(unit_text: str, claim_text: str, limit: int = 240) -> str:
    """Quote the sentence that supports the claim: the one carrying its numbers, else the first."""
    text = norm_text(unit_text)
    if not text:
        return ""
    sents = [s.strip() for s in re.split(r"(?<=[。！？；])\s*|(?<=[.!?;])\s+", text) if s.strip()]
    claim_nums = [n["raw"] for n in extract_numbers(claim_text or "")]
    for s in sents:
        if any(num and num in s for num in claim_nums):
            return truncate(s, limit)
    return truncate((sents[0] if sents else text), limit)

OUTPUT_CONTRACT_FIELDS = [
    "case_id",
    "status",
    "editable_source",
    "export_artifact",
    "content_map",
    "compliance_checks",
    "exceptions",
]

try:
    from pptx import Presentation
except Exception:  # pragma: no cover
    Presentation = None  # type: ignore


# ---------------------------------------------------------------------------
# Final deck inspection (python-pptx)
# ---------------------------------------------------------------------------

def _shape_type_name(shape) -> str:
    try:
        return str(shape.shape_type).split(" ")[0].split(".")[-1]
    except Exception:
        return "UNKNOWN"


def _ph_type(shape) -> str:
    try:
        raw = str(shape.placeholder_format.type)
        return raw.split(" ")[0].split(".")[-1].upper()
    except Exception:
        return ""


def _field_evidence_ids(entry: dict[str, Any], field: str, slide_ids: list[str]) -> list[str]:
    """Evidence ids attached to the exact field/bullet being mapped (fallback: slide ids)."""
    ids: list[str] = []

    def _clean(value: Any) -> list[str]:
        return [str(e) for e in (value or []) if str(e).strip()]

    if field.startswith("bullets["):
        try:
            idx = int(field.split("[", 1)[1].split("]", 1)[0])
            b = (entry.get("bullets") or [])[idx]
            if isinstance(b, dict):
                ids = _clean(b.get("evidence"))
        except Exception:
            ids = []
    elif field == "claim":
        ids = _clean(entry.get("claim_evidence"))
    elif field == "callout":
        c = entry.get("callout")
        if isinstance(c, dict):
            ids = _clean(c.get("evidence"))
    elif field.startswith("figure."):
        f = entry.get("figure")
        if isinstance(f, dict):
            ids = _clean(f.get("evidence"))
    elif field.startswith("table."):
        t = entry.get("table")
        if isinstance(t, dict):
            ids = _clean(t.get("evidence"))
    return ids or list(slide_ids)


def inspect_final_deck(pptx_path: str | Path) -> dict[str, Any]:
    path = Path(pptx_path)
    info: dict[str, Any] = {"path": str(path), "exists": path.is_file(), "slide_count": 0, "slides": []}
    if not path.is_file() or Presentation is None:
        info["error"] = "missing pptx or python-pptx"
        return info
    prs = Presentation(str(path))
    info["slide_width_emu"] = int(prs.slide_width)
    info["slide_height_emu"] = int(prs.slide_height)
    info["slide_size_pt"] = [round(prs.slide_width / 12700, 2), round(prs.slide_height / 12700, 2)]
    info["layouts"] = [l.name for l in prs.slide_layouts]
    slides = []
    for i, slide in enumerate(prs.slides, start=1):
        shapes = []
        texts: list[dict[str, Any]] = []
        pics: list[dict[str, Any]] = []
        has_table = False
        for shape in slide.shapes:
            item: dict[str, Any] = {
                "name": shape.name,
                "type": _shape_type_name(shape),
                "placeholder": _ph_type(shape) or None,
                "box": [int(shape.left or 0), int(shape.top or 0), int(shape.width or 0), int(shape.height or 0)],
            }
            if getattr(shape, "has_text_frame", False):
                tf = shape.text_frame
                item["text"] = norm_text(tf.text)
                for pi, p in enumerate(tf.paragraphs):
                    t = norm_text(p.text)
                    if t:
                        texts.append({"shape": shape.name, "paragraph": pi, "text": t, "placeholder": item["placeholder"]})
            if getattr(shape, "has_table", False):
                has_table = True
                rows = []
                for ri, row in enumerate(shape.table.rows):
                    vals = [norm_text(c.text) for c in row.cells]
                    rows.append(vals)
                    for ci, v in enumerate(vals):
                        if v:
                            texts.append({"shape": shape.name, "table_cell": [ri, ci], "text": v, "placeholder": None})
                item["table_rows"] = rows
            try:
                image = shape.image
                blob = image.blob
                px = getattr(image, "size", (0, 0))
                w_in = (shape.width or 0) / 914400
                h_in = (shape.height or 0) / 914400
                ppi = round(px[0] / w_in, 1) if w_in > 0 and px and px[0] else None
                crops = []
                for attr in ("crop_left", "crop_right", "crop_top", "crop_bottom"):
                    try:
                        crops.append(round(float(getattr(shape, attr)), 4))
                    except Exception:
                        crops.append(0.0)
                pic = {
                    "name": shape.name,
                    "pixel_size": [int(px[0]), int(px[1])] if px else None,
                    "display_in": [round(w_in, 2), round(h_in, 2)],
                    "effective_ppi": ppi,
                    "crop": crops,
                    "cropped": any(abs(c) > 0.001 for c in crops),
                    "image_sha256": __import__("hashlib").sha256(blob).hexdigest(),
                }
                pics.append(pic)
                item["picture"] = pic
            except Exception:
                pass
            shapes.append(item)
        notes = ""
        try:
            if slide.has_notes_slide:
                notes = norm_text(slide.notes_slide.notes_text_frame.text)
        except Exception:
            notes = ""
        layout_name = slide.slide_layout.name if slide.slide_layout is not None else None
        slides.append(
            {
                "slide": i,
                "layout": layout_name,
                "shapes": shapes,
                "texts": texts,
                "pictures": pics,
                "has_table": has_table,
                "notes": notes,
                "notes_len": len(notes),
                "shape_names": [s.name for s in slide.shapes],
                "plain_text": norm_text(" | ".join(t["text"] for t in texts)),
            }
        )
    info["slides"] = slides
    info["slide_count"] = len(slides)
    return info


# ---------------------------------------------------------------------------
# Compliance checks
# ---------------------------------------------------------------------------

def _check(cid: str, title: str, status: str, expected: Any = None, actual: Any = None, detail: str = "", **extra) -> dict[str, Any]:
    item = {"id": cid, "title": title, "status": status, "detail": detail}
    if expected is not None:
        item["expected"] = expected
    if actual is not None:
        item["actual"] = actual
    item.update(extra)
    return item


def _compact_cmp(text: str) -> str:
    import unicodedata
    value = unicodedata.normalize("NFKC", str(text or ""))
    value = re.sub(r"[\s\u3000]+", "", value)
    value = value.lower()
    return value


def _theme_expected_fonts(profile: dict[str, Any] | None) -> list[str]:
    fonts: list[str] = []
    if profile:
        tf = (profile.get("theme") or {}).get("fonts") or {}
        for key in ("major_latin", "major_ea", "minor_latin", "minor_ea"):
            v = tf.get(key)
            if v and v not in fonts:
                fonts.append(str(v))
    return fonts


def _font_present(expected: str, pdf_fonts: list[str]) -> bool:
    norm_expected = re.sub(r"\s+", "", expected).lower()
    if not norm_expected:
        return True
    for f in pdf_fonts:
        nf = re.sub(r"\s+", "", str(f)).lower()
        if norm_expected in nf or nf in norm_expected:
            return True
    return False


def _align_plan_to_deck(plan: dict[str, Any], brief: dict[str, Any], starting_profile: dict[str, Any] | None) -> list[dict[str, Any]]:
    """Return per final-deck-slide pseudo entries in deck order."""
    slides = [s for s in (plan.get("slides") or []) if str((s.get("edit") or {}).get("action")) != "remove"]
    mode = plan.get("mode")
    if mode not in {"edit", "adapt"}:
        for i, s in enumerate(slides, start=1):
            s["_deck_index"] = i
        return slides
    profile = starting_profile or {}
    base_slides = profile.get("slides") or []
    base_count = int(profile.get("slide_count") or len(base_slides) or 0)
    referenced = {int((s.get("edit") or {}).get("source_slide")) for s in slides if (s.get("edit") or {}).get("source_slide")}
    aligned = list(slides)
    if not plan.get("drop_unreferenced"):
        for src in range(1, base_count + 1):
            if src in referenced:
                continue
            base = base_slides[src - 1] if src - 1 < len(base_slides) else {}
            aligned.append(
                {
                    "index": None,
                    "role": "untouched",
                    "title": base.get("title", ""),
                    "claim": None,
                    "bullets": None,
                    "evidence": [],
                    "speaker_notes": base.get("notes", ""),
                    "source_anchor": f"starting deck slide {src} (untouched)",
                    "edit": {"source_slide": src, "action": "keep", "ops": []},
                    "_synthetic_untouched": True,
                }
            )
    for i, s in enumerate(aligned, start=1):
        s["_deck_index"] = i
    return aligned


def run_finalize(
    brief: dict[str, Any],
    plan: dict[str, Any],
    work_dir: str | Path,
    output_dir: str | Path,
    *,
    evidence_index: dict[str, Any] | None = None,
    figure_index: dict[str, Any] | None = None,
    validation_report: dict[str, Any] | None = None,
    render_report: dict[str, Any] | None = None,
) -> dict[str, Any]:
    work = Path(work_dir)
    out = Path(output_dir)
    plan = normalise_plan(plan, brief)
    evidence_index = evidence_index or read_json(work / "evidence_index.json", default={}) or {}
    figure_index = figure_index or read_json(work / "figure_index.json", default={}) or {}
    validation_report = validation_report or read_json(work / "plan_validation.json", default=None)
    render_report = render_report or read_json(work / "render_report.json", default=None)
    template_profile = read_json(work / "build_template_profile.json") or read_json(work / "template_profile.json")
    starting_profile = read_json(work / "starting_deck_struct_profile.json")
    versions = load_versions(work)
    change_records = load_change_records(work)
    state = read_json(work / "state.json", default={}) or {}
    current_events = read_json(work / "current_build_events.json", default=None)
    event_source = current_events if isinstance(current_events, list) else (state.get("events") or [])
    blank_figure_events = [e for e in event_source if e.get("kind") == "figure_blank"]
    missing_figure_events = [e for e in event_source if e.get("kind") == "figure_missing"]
    omitted_figure_events = blank_figure_events + missing_figure_events
    omitted_figure_slides = {int(e.get("slide")) for e in omitted_figure_events if e.get("slide")}
    chart_events = [e for e in event_source if e.get("kind") == "chart_rendered" and e.get("slide")]
    for e in chart_events:
        pos = int(e["slide"]) - 1
        if 0 <= pos < len(plan.get("slides") or []):
            plan["slides"][pos]["_chart_rendered"] = {
                "label_column": e.get("label_column"), "value_column": e.get("value_column"),
                "row_count": e.get("row_count"),
            }
    mode = plan.get("mode") or brief.get("mode") or "build"
    # adapt mode with a distinct supplied target template: the deck is rebuilt on that
    # template (starting deck supplies content), so the template is the inheritance reference.
    _tpl_path = (brief.get("template") or {}).get("path")
    _deck_path = (brief.get("starting_deck") or {}).get("path")
    adapt_to_template = bool(
        mode == "adapt"
        and _tpl_path
        and _deck_path
        and Path(_tpl_path).is_file()
        and Path(_deck_path).is_file()
        and Path(_tpl_path).resolve() != Path(_deck_path).resolve()
    )

    pptx_path = out / "presentation.pptx"
    pdf_path = out / "presentation.pdf"
    deck = inspect_final_deck(pptx_path)
    units_by_id = index_units_by_id(evidence_index)
    figures_by_id = {f["id"]: f for f in figure_index.get("figures", [])}
    tables_by_id = {t["id"]: t for t in figure_index.get("tables", [])}
    data_tables_by_id = {t["id"]: t for t in figure_index.get("data_tables", [])}
    mode = plan.get("mode") or brief.get("mode") or "build"
    checks: list[dict[str, Any]] = []
    exceptions: list[dict[str, Any]] = list(brief.get("exceptions") or [])
    exceptions.extend(evidence_index.get("exceptions") or [])
    # Build/versioning history stays in state; the delivered result uses only this build.
    current_exceptions = read_json(work / "current_build_exceptions.json", default=None)
    exceptions.extend(current_exceptions if isinstance(current_exceptions, list) else (state.get("exceptions") or []))
    if render_report and render_report.get("exceptions"):
        exceptions.extend(render_report["exceptions"])

    if validation_report is None:
        validation_report = validate_plan(plan, evidence_index, figure_index, brief, template_profile, starting_profile)
    vstats = validation_report.get("stats", {})
    vnum = vstats.get("numeric", {})
    # validation stats carry unmatched as an int count plus per-slide counts; the
    # detailed list comes from plan.unmatched_number errors when available.
    unmatched_errors = [e for e in (validation_report.get("errors") or []) if e.get("code") == "plan.unmatched_number"]
    unmatched_numbers: list[dict[str, Any]] = [
        {"slide": e.get("slide"), "field": e.get("field"), "token": e.get("token"), "message": truncate(e.get("message", ""), 180)} for e in unmatched_errors
    ]
    if not unmatched_numbers and isinstance(vnum.get("unmatched"), int) and vnum["unmatched"] > 0:
        for a in vnum.get("per_slide", []):
            if a.get("unmatched"):
                unmatched_numbers.append({"slide": a.get("slide"), "unmatched": a.get("unmatched")})
    elif not unmatched_numbers and isinstance(vnum.get("unmatched"), list):
        unmatched_numbers = vnum["unmatched"]

    # ---- 1. inputs & contract ---------------------------------------------
    oq = brief.get("open_questions") or []
    checks.append(
        _check(
            "inputs_and_contract",
            "Input contract interpreted from actual files",
            "warn" if oq else "pass",
            detail=f"mode={brief.get('mode')} ({brief.get('mode_source')}); requested_slide_count={brief.get('requested_slide_count')} ({brief.get('slide_count_source')}); template={(brief.get('template') or {}).get('path')}; starting_deck={(brief.get('starting_deck') or {}).get('path')}",
            open_questions=oq,
        )
    )

    # ---- 2. slide count ----------------------------------------------------
    requested = brief.get("requested_slide_count")
    actual_count = deck.get("slide_count", 0)
    effective = vstats.get("effective_slide_count", actual_count)
    policy = plan.get("slide_count_policy") or "exact"
    slide_range = brief.get("slide_count_range")
    count_ok = True
    if requested is not None and policy == "exact":
        count_ok = effective == int(requested) and actual_count == effective
    elif requested is not None and policy == "range" and slide_range:
        count_ok = slide_range[0] <= effective <= slide_range[1] and actual_count == effective
    elif requested is not None:
        count_ok = actual_count == effective
    checks.append(
        _check(
            "slide_count",
            "Delivered slide count matches the workorder / plan",
            "pass" if count_ok else "fail",
            expected=requested if requested is not None else effective,
            actual=actual_count,
            detail=f"policy={policy}; effective_plan_count={effective}; deck_slides={actual_count}" + (f"; unreferenced_starting_slides={vstats.get('unreferenced_starting_slides')}" if vstats.get("unreferenced_starting_slides") else ""),
        )
    )

    # ---- 2b. presentation time budget ---------------------------------------
    time_budget = plan.get("time_budget_sec") or brief.get("time_budget_sec")
    allocated_time = int(vstats.get("allocated_time_sec") or 0)
    untimed = list(vstats.get("untimed_slides") or [])
    time_status = "skipped"
    time_detail = "No total presentation duration was supplied; per-slide time is optional."
    if time_budget:
        time_status = "warn" if untimed or allocated_time > int(time_budget) else "pass"
        time_detail = f"budget={int(time_budget)}s; allocated={allocated_time}s; remaining={int(time_budget) - allocated_time}s; untimed_slides={untimed}"
    checks.append(
        _check(
            "time_budget",
            "Per-slide speaking times fit the supplied presentation duration",
            time_status,
            expected=int(time_budget) if time_budget else None,
            actual=allocated_time if time_budget else None,
            detail=time_detail,
            untimed_slides=untimed,
        )
    )

    # ---- 3. narrative roles ------------------------------------------------
    aligned = _align_plan_to_deck(plan, brief, starting_profile)
    roles = [s.get("role") for s in aligned]
    narrative_issues = []
    if roles and roles[0] != "cover" and not plan.get("allow_no_cover"):
        narrative_issues.append("first slide is not a cover")
    if len(roles) >= 6 and not any(r in {"conclusion", "discussion", "closing"} for r in roles):
        narrative_issues.append("no conclusion/closing role")
    checks.append(
        _check(
            "narrative_roles",
            "Page sequence carries an academic narrative (cover → … → conclusion)",
            "pass" if not narrative_issues else "warn",
            actual=roles,
            detail="; ".join(narrative_issues) if narrative_issues else "role sequence present: " + " → ".join(str(r) for r in roles),
        )
    )
    story_stats = vstats.get("story") or {}
    story_issue_count = len(story_stats.get("missing_fields") or []) + len(story_stats.get("key_evidence_missing") or []) + len(story_stats.get("role_issues") or [])
    checks.append(
        _check(
            "story_contract",
            "Optional story contract is complete and its key exhibits are on slides",
            "skipped" if not story_stats.get("provided") else ("pass" if story_issue_count == 0 else "warn"),
            actual=story_stats,
            detail="No story object supplied; existing decks remain valid." if not story_stats.get("provided") else "Question/main claim/boundary fields, key-exhibit anchors and answering/limitation roles checked.",
        )
    )

    # ---- 4. plan validation ------------------------------------------------
    plan_errors = validation_report.get("errors", [])
    plan_warns = validation_report.get("warnings", [])
    checks.append(
        _check(
            "plan_validation",
            "Slide plan passes structural validation",
            "pass" if not plan_errors else "fail",
            actual=f"{len(plan_errors)} errors / {len(plan_warns)} warnings",
            detail="; ".join(f"[{e.get('code')}] {e.get('message')}" for e in plan_errors[:5]),
            errors=plan_errors[:40],
            warnings=plan_warns[:40],
        )
    )

    # ---- 5. content map / evidence integrity -------------------------------
    content_map: list[dict[str, Any]] = []
    claim_entries: list[dict[str, Any]] = []
    missing_evidence_slides: list[int] = []
    rendered_missing: list[dict[str, Any]] = []
    unknown_evidence: list[dict[str, Any]] = []
    unverified_slides: list[int] = []
    claim_counter = 0

    for pos, entry in enumerate(aligned, start=1):
        deck_slide = deck["slides"][pos - 1] if pos - 1 < len(deck.get("slides", [])) else {}
        title_actual = next((t["text"] for t in deck_slide.get("texts", []) if (t.get("placeholder") in {"TITLE", "CENTER_TITLE"}) or t["shape"].startswith("TITLE_")), "") if deck_slide else ""
        if not title_actual and entry.get("title"):
            title_actual = norm_text(entry.get("title"))
        role = entry.get("role")
        edit_info = entry.get("edit") or {}
        is_untouched = bool(entry.get("_synthetic_untouched")) or (str(edit_info.get("action")) == "keep")
        # Bullets shown on the slide. In edit mode the plan is sparse and preserved body
        # paragraphs are not listed in the plan, so read them from the rendered deck when
        # the plan carries no explicit bullets.
        entry_bullets = [b["text"] for b in effective_bullets(entry)] if not is_untouched else []
        if not entry_bullets:
            _seen_b: set[str] = set()
            for _t in deck_slide.get("texts", []):
                _shape = str(_t.get("shape") or "")
                _ph = str(_t.get("placeholder") or "")
                if _t.get("table_cell") is not None:
                    continue
                if not (_ph in {"BODY", "OBJECT"} or _shape.startswith(("BODY_", "CARD_TEXT_"))):
                    continue
                _txt = norm_text(_t.get("text") or "")
                if _txt and _txt not in _seen_b:
                    _seen_b.add(_txt)
                    entry_bullets.append(_txt)
        ids = slide_evidence_ids(entry)
        for eid in ids:
            if eid not in units_by_id:
                unknown_evidence.append({"slide": pos, "evidence_id": eid})
        evidence_expanded = []
        for eid in ids:
            unit = units_by_id.get(eid)
            if not unit:
                continue
            evidence_expanded.append(
                {
                    "id": eid,
                    "source_id": unit.get("source_id"),
                    "locator": locator_string(unit),
                    "page": unit.get("page"),
                    "section": unit.get("section"),
                    "kind": unit.get("kind"),
                    "quote": truncate(unit.get("text", ""), 260),
                }
            )

        slides_claims: list[dict[str, Any]] = []
        if is_untouched:
            # describe untouched slide from actual deck content
            claim_counter += 1
            slides_claims.append(
                {
                    "claim_id": f"S{pos:02d}-C1",
                    "field": "title",
                    "text": title_actual,
                    "evidence": ids,
                    "cited": bool(ids),
                    "verification": "untouched_slide_not_reverified",
                    "lexical_overlap": None,
                }
            )
            if evidence_expanded:
                # attach slide-level evidence as supplemental
                slides_claims[0]["evidence"] = ids
        else:
            for field, text in visible_texts(entry, plan):
                if pos in omitted_figure_slides and field.startswith("figure."):
                    continue
                claim_counter += 1
                field_ids = list(dict.fromkeys(_field_evidence_ids(entry, field, ids)))
                cited_units = [units_by_id[e] for e in field_ids if e in units_by_id]
                evidence_text = " ".join(u.get("text", "") for u in cited_units)
                cross_language = bool(evidence_text) and bool(_CJK_RE.search(text)) != bool(_CJK_RE.search(evidence_text))
                overlap = None if not cited_units or cross_language else _lexical_overlap(text, evidence_text)
                if not field_ids:
                    verification = "no_evidence_cited"
                elif (
                    overlap is not None
                    and len(_content_tokens(text)) >= 5
                    and overlap < 0.25
                    and field not in {"title", "claim", "subtitle", "meta_lines"}
                ):
                    verification = "cited_low_overlap"
                else:
                    verification = "evidence_cited"
                slides_claims.append(
                    {
                        "claim_id": f"S{pos:02d}-C{len(slides_claims) + 1}",
                        "field": field,
                        "text": text,
                        "evidence": field_ids,
                        "cited": bool(field_ids),
                        "verification": verification,
                        "lexical_overlap": overlap,
                        "language_check": "cross_language_not_scored" if cross_language else ("same_language_lexical_overlap" if cited_units else "no_evidence"),
                    }
                )
            if not ids:
                missing_evidence_slides.append(pos)
                unverified_slides.append(pos)
            for c in slides_claims:
                cited_ids = list(dict.fromkeys(c.get("evidence") or []))
                claim_units = [(eid, units_by_id[eid]) for eid in cited_ids if eid in units_by_id]
                selected_units = _rank_claim_units(c["text"], claim_units)[:3]
                selected_evidence = [
                    {
                        "id": eid,
                        "source_id": u.get("source_id"),
                        "locator": locator_string(u),
                        "page": u.get("page"),
                        "label": u.get("label"),
                        "quote": truncate(u.get("text", ""), 260),
                    }
                    for eid, u in selected_units
                ]
                quotes = [
                    {"id": eid, "quote": _best_quote(u.get("text", ""), c["text"])}
                    for eid, u in selected_units
                ]
                claim_entries.append(
                    {
                        "claim_id": c["claim_id"],
                        "slide": pos,
                        "role": role,
                        "field": c["field"],
                        "claim_text": c["text"],
                        "candidate_evidence_count": len(claim_units),
                        "evidence": selected_evidence,
                        "quotes": quotes,
                        "cited": c["cited"],
                        "verification": c["verification"],
                        "lexical_overlap": c.get("lexical_overlap"),
                        "language_check": c.get("language_check"),
                    }
                )

        content_map.append(
            {
                "slide": pos,
                "role": role,
                "title": title_actual,
                "claim": norm_text(entry.get("claim")) if not is_untouched else "",
                "bullets": entry_bullets,
                "claims": slides_claims,
                "evidence": evidence_expanded,
                "figures": [
                    {
                        "id": entry["figure"]["id"],
                        "label": (figures_by_id.get(entry["figure"]["id"]) or {}).get("label"),
                        "page": (figures_by_id.get(entry["figure"]["id"]) or {}).get("page"),
                        "method": (figures_by_id.get(entry["figure"]["id"]) or {}).get("method"),
                        "redrawable": (figures_by_id.get(entry["figure"]["id"]) or {}).get("redrawable"),
                        "caption": norm_text(entry["figure"].get("caption", "")),
                        "rendered": pos not in omitted_figure_slides,
                        "issue": next(("missing_not_placed" if e.get("kind") == "figure_missing" else "blank_not_placed" for e in omitted_figure_events if e.get("slide") and int(e["slide"]) == pos), None) if pos in omitted_figure_slides else None,
                    }
                    for _ in [0]
                    if isinstance(entry.get("figure"), dict) and entry["figure"].get("id")
                ],
                "tables": [
                    {
                        "id": entry["table"].get("id"),
                        "caption": norm_text(entry["table"].get("caption", "")),
                        "rows": (entry["table"].get("max_rows") or 7) if entry["table"].get("id") in data_tables_by_id else None,
                    }
                    for _ in [0]
                    if isinstance(entry.get("table"), dict)
                ],
                "speaker_notes": deck_slide.get("notes", ""),
                "notes_talk": notes_talk(deck_slide.get("notes")),
                "notes_present": bool(deck_slide.get("notes")),
                "source_anchor": entry.get("source_anchor") or ("untouched starting slide" if is_untouched else ""),
                "time_sec": entry.get("time_sec"),
                "plan_ref": f"plan.json#/slides/{entry['index'] - 1}" if entry.get("index") else None,
                "edit": {"source_slide": edit_info.get("source_slide"), "action": edit_info.get("action"), "changed": bool(edit_info.get("action") not in {None, "keep"})} if mode in {"edit", "adapt"} else None,
                "evidence_status": "untouched_base_slide" if is_untouched else ("verified_citation" if ids and not any(e["evidence_id"] == "" for e in unknown_evidence) else "missing_evidence"),
            }
        )

        if not is_untouched:
            hay = _compact_cmp(" ".join(t.get("text", "") for t in deck_slide.get("texts", [])))
            for field, text in list(visible_texts(entry, plan)) + list(table_cell_texts(entry)):
                if pos in omitted_figure_slides and field.startswith("figure."):
                    continue
                key = _compact_cmp(text)
                if len(key) >= 2 and key not in hay:
                    rendered_missing.append({"slide": pos, "field": field, "text": truncate(text, 70)})

    checks.append(
        _check(
            "content_map_completeness",
            "Every delivered slide has a content-map entry whose planned text is actually on the slide",
            "fail" if rendered_missing else "pass" if len(content_map) == actual_count and all(c.get("role") and c.get("title") for c in content_map) else "warn" if len(content_map) == actual_count else "fail",
            expected=actual_count,
            actual=len(content_map),
            detail=(f"{len(rendered_missing)} planned text(s) missing from the rendered slide: " + "; ".join(f"slide {m['slide']} {m['field']}: '{m['text']}'" for m in rendered_missing[:5]))
            if rendered_missing
            else "content_map entries (and all planned text found on the slides): " + ", ".join(f"{c['slide']}:{c['role']}" for c in content_map[:12]),
            missing_rendered=rendered_missing[:20],
        )
    )
    checks.append(
        _check(
            "evidence_integrity",
            "All cited evidence ids exist; every new content slide cites evidence",
            "pass" if not unknown_evidence and not missing_evidence_slides else "fail" if unknown_evidence else "warn",
            actual={"unknown": len(unknown_evidence), "slides_without_evidence": missing_evidence_slides, "unique_evidence": vstats.get("unique_evidence")},
            detail="unknown ids: " + json.dumps(unknown_evidence[:5], ensure_ascii=False) if unknown_evidence else (f"{len(missing_evidence_slides)} slide(s) cite no evidence" if missing_evidence_slides else f"{vstats.get('evidence_refs', 0)} evidence refs across {vstats.get('unique_evidence', 0)} unique units"),
        )
    )
    checks.append(
        _check(
            "numeric_audit",
            "Every number shown on slides matches the cited evidence",
            "pass" if vnum.get("unmatched", 0) == 0 else "fail",
            expected=0,
            actual=vnum.get("unmatched", 0),
            detail=f"checked={vnum.get('checked', 0)} matched={vnum.get('matched', 0)} exempt={vnum.get('exempt', 0)} years_exempt={vnum.get('years_exempt', 0)} derived={vnum.get('derived', 0)} unmatched={vnum.get('unmatched', 0)} match_rate={vnum.get('match_rate')}",
            per_slide=[{"slide": a["slide"], "checked": a["checked"], "matched": a["matched"], "unmatched": a["unmatched"]} for a in vnum.get("per_slide", []) if a.get("unmatched")],
        )
    )

    # ---- 6. template inheritance ------------------------------------------
    final_profile = profile_template(pptx_path) if pptx_path.is_file() else None
    ref_profile = template_profile if (mode == "build" or adapt_to_template) else (starting_profile or template_profile)
    inheritance_issues = []
    inheritance_soft: list[str] = []
    inheritance = {"reference": "template" if mode == "build" else ("template (adapt target)" if adapt_to_template else "starting_deck")}
    if final_profile and ref_profile and not final_profile.get("error") and not ref_profile.get("error"):
        for key, label in [
            ("slide_width_emu", "slide width"),
            ("slide_height_emu", "slide height"),
            ("masters", "slide-master count"),
        ]:
            a, b = final_profile.get(key), ref_profile.get(key)
            if a != b:
                inheritance_issues.append(f"{label} changed: {b} → {a}")
        f_theme_hash = (final_profile.get("theme") or {}).get("sha256")
        r_theme_hash = (ref_profile.get("theme") or {}).get("sha256")
        if f_theme_hash != r_theme_hash:
            inheritance_issues.append(f"theme part hash changed: {r_theme_hash} → {f_theme_hash}")
        f_fonts = (final_profile.get("theme") or {}).get("fonts")
        r_fonts = (ref_profile.get("theme") or {}).get("fonts")
        if f_fonts != r_fonts:
            inheritance_issues.append(f"theme fonts changed: {r_fonts} → {f_fonts}")
        r_layouts = [l["name"] for l in ref_profile.get("layouts", [])]
        f_layouts = [l["name"] for l in final_profile.get("layouts", [])]
        if f_layouts != r_layouts:
            inheritance_issues.append(f"layout set changed: {len(r_layouts)} → {len(f_layouts)}")
        used_layouts = [s.get("layout") for s in deck.get("slides", [])]
        foreign = [l for l in used_layouts if l and l not in r_layouts]
        if foreign:
            inheritance_issues.append(f"slides use layouts not in the reference: {sorted(set(foreign))}")
        fingerprint_equal = final_profile.get("fingerprint") == ref_profile.get("fingerprint")
        inheritance.update(
            {
                "reference_path": ref_profile.get("path"),
                "reference_fingerprint": ref_profile.get("fingerprint"),
                "final_fingerprint": final_profile.get("fingerprint"),
                "fingerprint_equal": fingerprint_equal,
                "slide_size_in": final_profile.get("slide_size_in"),
                "theme_fonts": f_fonts,
                "theme_colors": (final_profile.get("theme") or {}).get("colors"),
                "layouts_used": sorted(set(l for l in used_layouts if l)),
            }
        )
        if not fingerprint_equal:
            # hard fields (size, theme part, masters, theme fonts, layout set) are all equal here;
            # a package-level hash difference is reported as a soft note, not a failure
            inheritance_soft.append("package fingerprint differs in non-structural parts (e.g. notesMaster, embedded parts, slide payload); hard template fields are equal")
    else:
        inheritance_issues.append("could not profile final deck or reference template")
    inheritance["soft_notes"] = inheritance_soft
    checks.append(
        _check(
            "template_inheritance",
            "Deck keeps the template/starting-deck master, layouts, theme and slide size",
            "fail" if inheritance_issues else ("warn" if inheritance_soft else "pass"),
            detail="; ".join(inheritance_issues + inheritance_soft) if (inheritance_issues or inheritance_soft) else f"inherited from {inheritance.get('reference_path')} ({inheritance.get('reference')}); fingerprint_equal={inheritance.get('fingerprint_equal')}",
            inheritance=inheritance,
        )
    )

    # ---- 7. footer / page numbers -----------------------------------------
    ref_has_num = bool(ref_profile and ref_profile.get("slide_number_available"))
    content_indices = [i for i, s in enumerate(aligned, start=1) if (s.get("role") or "content") not in {"cover"}]
    num_slides = [s["slide"] for i, s in enumerate(deck.get("slides", []), start=1) if any(n.startswith("PAGE_NUMBER_") for n in s.get("shape_names", []))]
    footer_slides = [s["slide"] for s in deck.get("slides", []) if any(n.startswith("FOOTER_") for n in s.get("shape_names", []))]
    missing_num = [i for i in content_indices if i not in num_slides]
    if not ref_has_num:
        footer_status = "pass"
        footer_detail = "Reference template defines no slide-number placeholder; footer numbering not enforced."
    elif mode in {"edit", "adapt"} and not num_slides:
        footer_status = "pass"
        footer_detail = "Edit/adapt mode: page numbers and footer geometry stay exactly as in the starting deck (no new footer shapes added, so the original slide numbers are kept)."
    elif not missing_num:
        footer_status = "pass"
        footer_detail = f"page numbers on {len(num_slides)} slides; footer text on {len(footer_slides)} slides"
    elif len(missing_num) >= len(content_indices) and content_indices:
        footer_status = "warn"
        footer_detail = f"No page numbers placed on content slides (template has slide-number placeholder). Missing: {missing_num}"
    else:
        footer_status = "warn"
        footer_detail = f"Page number missing on some content slides: {missing_num}"
    checks.append(_check("footer_and_page_numbers", "Footer / page number follow the template geometry", footer_status, detail=footer_detail))

    # ---- 8. speaker notes --------------------------------------------------
    notes_missing = [s["slide"] for s in deck.get("slides", []) if len(notes_talk(s.get("notes") or "")) < 10]
    notes_evidence = [s["slide"] for s in deck.get("slides", []) if "证据与定位" in (s.get("notes") or "")]
    notes_status = "pass" if not notes_missing else ("warn" if len(notes_missing) < len(deck.get("slides", [])) else "fail")
    checks.append(
        _check(
            "speaker_notes",
            "Every slide has a non-empty talk track (≥10 chars); source extracts stay in claim_source_map",
            notes_status,
            expected=actual_count,
            actual=actual_count - len(notes_missing),
            detail=f"missing/too short talk track: {notes_missing}; legacy evidence blocks remaining on {len(notes_evidence)} slides (evidence text does not count towards the talk track)",
        )
    )

    # ---- 9. figure / table policy -----------------------------------------
    figure_slides = []
    fig_issues = []
    fig_warns = []
    crops_ok = True
    low_ppi = []
    missing_captions = []
    for s in deck.get("slides", []):
        pics = [p for p in s.get("pictures", []) if p["name"].startswith("FIGURE_")]
        if not pics:
            continue
        figure_slides.append(s["slide"])
        for p in pics:
            if p.get("cropped"):
                crops_ok = False
                fig_issues.append(f"slide {s['slide']}: picture {p['name']} is cropped (crop={p['crop']})")
            ppi = p.get("effective_ppi")
            if ppi is not None and ppi < 96:
                low_ppi.append({"slide": s["slide"], "figure": p["name"], "effective_ppi": ppi})
                if ppi < 48:
                    fig_issues.append(f"slide {s['slide']}: effective resolution {ppi} ppi < 48")
                else:
                    fig_warns.append(f"slide {s['slide']}: effective resolution {ppi} ppi")
        has_caption = any(n.startswith("CAPTION_") for n in s.get("shape_names", []))
        if not has_caption:
            missing_captions.append(s["slide"])
            fig_warns.append(f"slide {s['slide']}: figure has no visible caption")
    fig_status = "fail" if fig_issues else ("warn" if fig_warns or omitted_figure_events else "pass")
    for e in blank_figure_events:
        fig_warns.append(f"slide {e.get('slide')}: {e.get('figure')} was blank/near-blank and was not placed; replace with source-backed content")
    for e in missing_figure_events:
        fig_warns.append(f"slide {e.get('slide')}: {e.get('figure')} was missing and was not placed; replace the reference or use source-backed content")
    checks.append(
        _check(
            "figure_policy",
            "Figures come from real sources, keep aspect ratio (no crop) and carry captions; blank rasters are rejected",
            fig_status if figure_slides or omitted_figure_events else "pass",
            actual={"figure_slides": figure_slides, "low_ppi": low_ppi, "missing_captions": missing_captions, "blank_not_placed": blank_figure_events, "missing_not_placed": missing_figure_events},
            detail="; ".join(fig_issues + fig_warns) if (fig_issues or fig_warns) else ("all pictures uncropped with captions" if figure_slides else "no figures used"),
        )
    )
    table_slides = []
    table_issues = []
    for s in deck.get("slides", []):
        if s.get("has_table"):
            table_slides.append(s["slide"])
    for c in content_map:
        for t in c.get("tables") or []:
            tid = t.get("id")
            if tid and tid not in data_tables_by_id and tid not in tables_by_id:
                table_issues.append(f"slide {c['slide']}: table id '{tid}' is not traceable to a source table")
    trunc_events = [e for e in event_source if e.get("kind") == "table_rows_truncated"]
    checks.append(
        _check(
            "table_policy",
            "Tables are native/editable and traceable to source data",
            ("fail" if table_issues else ("warn" if trunc_events else "pass")),
            actual={"table_slides": table_slides, "truncated": trunc_events},
            detail="; ".join(table_issues) if table_issues else (f"truncation disclosed for slides {[e.get('slide') for e in trunc_events]}" if trunc_events else (f"native tables on slides {table_slides}" if table_slides else "no tables used")),
        )
    )

    # ---- 10. static package QA (adapted qa_pptx) ---------------------------
    static_report = None
    static_diff = None
    if static_qa is not None and pptx_path.is_file():
        try:
            static_report = static_qa.inspect_pptx(pptx_path, profile="group-meeting")
        except Exception as exc:
            static_report = {"status": "failed", "summary": {"error": 1, "warning": 0, "info": 0}, "issues": [{"severity": "error", "code": "qa.crash", "message": str(exc), "path": ""}]}
        # baseline comparison for edit/adapt: new errors only
        baseline_issues: list[dict[str, Any]] = []
        if mode in {"edit", "adapt"} and (brief.get("starting_deck") or {}).get("path") and Path(brief["starting_deck"]["path"]).is_file():
            try:
                base_report = static_qa.inspect_pptx(Path(brief["starting_deck"]["path"]), profile="group-meeting")
                baseline_issues = base_report.get("issues", [])
            except Exception:
                baseline_issues = []
        issues = static_report.get("issues", [])
        if baseline_issues:
            from collections import Counter

            base_counts = Counter((i.get("severity"), i.get("code")) for i in baseline_issues)
            new_issues = []
            for i in issues:
                key = (i.get("severity"), i.get("code"))
                if base_counts.get(key, 0) > 0:
                    base_counts[key] -= 1
                else:
                    new_issues.append(i)
            static_diff = {"baseline_issues": len(baseline_issues), "new_issues": new_issues}
            eval_issues = new_issues
        else:
            eval_issues = issues
        errs = [i for i in eval_issues if i.get("severity") == "error"]
        warns = [i for i in eval_issues if i.get("severity") == "warning"]
        static_status = "fail" if errs else ("warn" if warns else "pass")
        for i in errs:
            exceptions.append(exception(i.get("code", "static_qa.error"), i.get("message", ""), severity="error", effect="PPTX package/structure defect.", mitigation="Fix the cited issue and rebuild.", where=i.get("path", "static_qa")))
        for i in warns[:10]:
            exceptions.append(exception(i.get("code", "static_qa.warning"), i.get("message", ""), severity="warning", effect="Review the flagged slide/package detail.", mitigation="Inspect the slide and rebuild if needed.", where=i.get("path", "static_qa")))
        checks.append(
            _check(
                "static_package_qa",
                "PPTX package integrity, geometry, overlap, bleed and visible-text static QA",
                static_status,
                actual={"errors": len(errs), "warnings": len(warns), "baseline_compared": bool(static_diff)},
                detail="; ".join(f"[{i.get('code')}] {truncate(i.get('message',''), 120)}" for i in (errs + warns)[:6]) or "no static QA issues",
                top_issues=(errs + warns)[:20],
            )
        )
    else:
        checks.append(_check("static_package_qa", "Static PPTX QA", "skipped", detail="static QA module unavailable or PPTX missing"))

    # ---- 11. export / render checks ---------------------------------------
    export = (render_report or {}).get("export") or {}
    pdf_info = (render_report or {}).get("pdf") or {}
    previews = (render_report or {}).get("previews") or {}
    pdf_exists = pdf_path.is_file() and bool(pdf_info.get("ok"))
    if not pdf_exists:
        checks.append(
            _check(
                "export_pdf",
                "A real PDF export exists and matches the deck",
                "fail",
                detail="PDF export missing or failed: " + "; ".join(e.get("code", "") + ": " + e.get("message", "") for e in (export.get("exceptions") or [])[:3]),
            )
        )
        for cid, title in [
            ("render_text_fidelity", "Rendered PDF text matches the deck (no clipping/missing text)"),
            ("render_overflow_clipping", "No text blocks touch page edges; no blank pages"),
            ("render_fonts", "Exported fonts match the theme or substitutions are disclosed"),
            ("render_previews", "Per-slide PNG previews were rendered"),
        ]:
            checks.append(_check(cid, title, "skipped", detail="skipped because no PDF export is available"))
    else:
        page_count = int(pdf_info.get("page_count") or 0)
        pages = pdf_info.get("pages") or []
        size_match = True
        size_detail = []
        exp_w, exp_h = deck.get("slide_size_pt", [0, 0])
        for p in pages[:2]:
            w, h = p.get("width_pt"), p.get("height_pt")
            if w is None or h is None:
                continue
            if abs(w - exp_w) > 1.5 or abs(h - exp_h) > 1.5:
                size_match = False
                size_detail.append(f"page {p['page']}: {w}x{h}pt vs slide {exp_w}x{exp_h}pt")
        report_sha = str((render_report or {}).get("pptx_sha256") or "")
        current_sha = sha256_file(pptx_path) if pptx_path.is_file() else ""
        hash_match = bool(report_sha) and report_sha == current_sha
        if report_sha and not hash_match:
            exceptions.append(
                exception(
                    "EXPORT_STALE",
                    f"render report pptx_sha256={report_sha[:12]}… does not match current presentation.pptx {current_sha[:12]}…; the PDF/previews may belong to an older deck.",
                    severity="error",
                    effect="export_pdf fails until the deck is re-exported.",
                    mitigation="Run `slideskill.py export` after the latest build, then finalize.",
                    where="finalize:export_pdf",
                )
            )
        export_ok = page_count == actual_count and size_match and hash_match
        checks.append(
            _check(
                "export_pdf",
                "A real PDF export exists and matches the deck",
                "pass" if export_ok else "fail",
                expected=actual_count,
                actual=page_count,
                detail=(export.get("engine") or "unknown engine") + f"; pages={page_count}; page_size_match={size_match}; render_report_matches_current_pptx={hash_match}" + ("; " + "; ".join(size_detail) if size_detail else ""),
            )
        )
        # text fidelity: compare per-paragraph texts from the final deck against PDF page text
        missing_units: list[dict[str, Any]] = []
        exotic_units: list[dict[str, Any]] = []
        total_units = 0
        for i, dslide in enumerate(deck.get("slides", []), start=1):
            if i > len(pages):
                break
            pdf_cmp = _compact_cmp(pages[i - 1].get("text", ""))
            for t in dslide.get("texts", []):
                txt = t.get("text", "")
                if len(txt) < 2:
                    continue
                if _EXOTIC_TEXT_RE.search(txt):
                    exotic_units.append({"slide": i, "text": truncate(txt, 60)})
                    continue
                total_units += 1
                cmp = _compact_cmp(txt)
                if cmp and cmp not in pdf_cmp:
                    # tolerate segment-order differences: check 60% of chunks
                    chunks = [c for c in re.split(r"[，,；;。.!?！？|]", txt) if len(c.strip()) >= 2]
                    ok_chunks = sum(1 for c in chunks if _compact_cmp(c) in pdf_cmp)
                    if not chunks or ok_chunks / max(1, len(chunks)) < 0.6:
                        missing_units.append({"slide": i, "shape": t.get("shape"), "field": "table_cell" if "table_cell" in t else "text", "text": truncate(txt, 80)})
        kept = max(0, total_units - len(missing_units))
        rate = kept / max(1, total_units)
        if rate >= 0.99:
            fid_status = "pass"
        elif rate >= 0.85:
            fid_status = "warn"
        else:
            fid_status = "fail"
        checks.append(
            _check(
                "render_text_fidelity",
                "Rendered PDF text matches the deck (no clipping/missing text)",
                fid_status,
                expected=total_units,
                actual=kept,
                detail=f"text units found in PDF: {kept}/{total_units} ({rate:.1%}); missing examples: " + "; ".join(f"slide {m['slide']}: {m['text']}" for m in missing_units[:5]) + (f"; skipped {len(exotic_units)} units containing sub/superscript or math symbols (PDF re-encodes them)" if exotic_units else ""),
                missing=missing_units[:40],
            )
        )
        # overflow / blank
        edge_blocks = []
        blank_pages = []
        for p in pages:
            w, h = p.get("width_pt") or exp_w, p.get("height_pt") or exp_h
            for b in p.get("blocks") or []:
                x0, y0, x1, y1 = b["bbox"]
                if x1 >= w - 1.0 or y1 >= h - 1.0 or x0 <= 1.0 or y0 <= 1.0:
                    edge_blocks.append({"page": p["page"], "text": truncate(b["text"], 50), "bbox": b["bbox"]})
            if p.get("text_chars", 0) < 5 and (p.get("image_count") or 0) == 0 and (p.get("drawing_count") or 0) <= 1:
                blank_pages.append(p["page"])
        overflow_status = "pass" if not edge_blocks and not blank_pages else ("fail" if blank_pages else "warn")
        checks.append(
            _check(
                "render_overflow_clipping",
                "No text blocks touch page edges; no blank pages",
                overflow_status,
                actual={"edge_blocks": len(edge_blocks), "blank_pages": blank_pages},
                detail="; ".join([f"page {e['page']}: '{e['text']}'" for e in edge_blocks[:6]] + [f"blank page {b}" for b in blank_pages]) or "no edge overflow or blank pages detected",
                edge_blocks=edge_blocks[:20],
            )
        )
        # fonts
        pdf_fonts = [str(f) for f in (pdf_info.get("fonts") or [])]
        expected_fonts = _theme_expected_fonts(ref_profile)
        # explicit run fonts from deck
        explicit_fonts: list[str] = []
        try:
            prs_final = Presentation(str(pptx_path))
            for slide in prs_final.slides:
                for shape in slide.shapes:
                    if getattr(shape, "has_text_frame", False):
                        for p in shape.text_frame.paragraphs:
                            for r in p.runs:
                                try:
                                    if r.font.name and r.font.name not in explicit_fonts:
                                        explicit_fonts.append(r.font.name)
                                except Exception:
                                    pass
        except Exception:
            pass
        has_cjk = any(cjk_ratio(s2.get("plain_text", "")) > 0.15 for s2 in deck.get("slides", []))
        to_check = [f for f in expected_fonts + explicit_fonts if f]
        if not has_cjk:
            to_check = [f for f in to_check if not re.search(r"[\u4e00-\u9fff]|yahei|hei|song|kai|fang|noto|source han|pingfang|deng", f, re.IGNORECASE)]
        missing_fonts = [f for f in dict.fromkeys(to_check) if not _font_present(f, pdf_fonts)]
        font_status = "pass" if not missing_fonts else "warn"
        checks.append(
            _check(
                "render_fonts",
                "Exported fonts match the theme or substitutions are disclosed",
                font_status if pdf_fonts or missing_fonts else "warn",
                actual={"pdf_fonts": pdf_fonts, "expected": list(dict.fromkeys(to_check)), "missing": missing_fonts},
                detail="all expected fonts present in PDF" if not missing_fonts else f"substituted/missing fonts: {missing_fonts}; PDF uses: {pdf_fonts}",
            )
        )
        # previews
        prev_count = int(previews.get("count") or 0)
        prev_ok = prev_count == actual_count
        checks.append(
            _check(
                "render_previews",
                "Per-slide PNG previews were rendered",
                "pass" if prev_ok and previews.get("montage") else ("warn" if prev_count else "fail"),
                expected=actual_count,
                actual=prev_count,
                detail=f"renderer={previews.get('renderer')} montage={bool(previews.get('montage'))}",
            )
        )

    # ---- 12. edit scope preservation --------------------------------------
    if adapt_to_template:
        checks.append(
            _check(
                "edit_scope_preservation",
                "Adapt-to-template: slides rebuilt on the target template; source slide mapping recorded",
                "pass",
                actual={"template": _tpl_path, "starting_deck": _deck_path},
                detail="adapt mode with a distinct target template rebuilds every slide on the target template; each slide keeps edit.source_slide and appears in content_map/change_records",
            )
        )
    elif mode in {"edit", "adapt"}:
        base_fp = starting_profile.get("slides") if starting_profile else None
        # use deck fingerprints to compare by source mapping
        from .versioning import deck_fingerprint

        base_deck_fp = deck_fingerprint((brief.get("starting_deck") or {}).get("path") or "") if (brief.get("starting_deck") or {}).get("path") else None
        final_deck_fp = deck_fingerprint(pptx_path)
        locked = sorted({int(x) for x in (plan.get("locked_slides") or brief.get("workorder", {}).get("interpreted", {}).get("locked_slides") or [])})
        scope_issues = []
        scope_detail = []
        remaining_base = list(range(1, (base_deck_fp or {}).get("slide_count", 0) + 1)) if base_deck_fp else []
        base_slides_fp = (base_deck_fp or {}).get("slides", [])
        final_slides_fp = (final_deck_fp or {}).get("slides", [])
        # map final deck positions to source slides
        mapping: list[tuple[int, int | None]] = []
        for pos, entry in enumerate(aligned, start=1):
            src = (entry.get("edit") or {}).get("source_slide")
            mapping.append((pos, int(src) if src else None))
            if src and int(src) in remaining_base:
                remaining_base.remove(int(src))
        for pos, src in mapping:
            if src is None or pos > len(final_slides_fp) or src > len(base_slides_fp):
                continue
            same = final_slides_fp[pos - 1].get("hash") == base_slides_fp[src - 1].get("hash")
            action = str(((aligned[pos - 1] if pos - 1 < len(aligned) else {}) or {}).get("edit", {}).get("action") or "update").lower()
            if src in locked and not same:
                scope_issues.append(f"locked source slide {src} changed (now output slide {pos})")
            elif action == "keep" and not same:
                scope_issues.append(f"untouched source slide {src} (edit.action=keep) changed in output slide {pos}")
            elif same:
                scope_detail.append(f"src{src}→out{pos}:unchanged")
            else:
                scope_detail.append(f"src{src}→out{pos}:modified")
        for src in remaining_base:
            scope_detail.append(f"src{src}:removed")
        checks.append(
            _check(
                "edit_scope_preservation",
                "Locked/untouched slides are unchanged; only targeted slides differ from the starting deck",
                "pass" if not scope_issues else "fail",
                actual={"locked": locked, "mapping": scope_detail[:30]},
                detail="; ".join(scope_issues) if scope_issues else f"locked slides={locked}; " + ", ".join(scope_detail[:12]),
            )
        )
    else:
        checks.append(_check("edit_scope_preservation", "Edit-scope preservation (edit/adapt mode only)", "skipped", detail="build mode: all slides are new"))

    # ---- 13. workorder coverage -------------------------------------------
    wo_instr = brief.get("workorder", {}).get("interpreted", {}).get("slide_instructions", [])
    if wo_instr:
        mapped_cr = {}
        for cr in plan.get("change_requests") or []:
            if isinstance(cr, dict):
                iid = cr.get("instruction_id", cr.get("index"))
                if iid is not None:
                    mapped_cr[int(iid)] = cr
        missing_cr = [it["index"] for it in wo_instr if int(it.get("index", 0)) not in mapped_cr]
        declined_cr = [i for i, cr in mapped_cr.items() if str(cr.get("status", "")).lower() == "not_applicable"]
        partial_cr = [i for i, cr in mapped_cr.items() if str(cr.get("status", "")).lower() == "partial"]
        # An instruction that was never mapped or explicitly declined means the user's
        # request was not fulfilled: that is a failed core check, not a warning.
        if missing_cr or declined_cr:
            cr_status = "fail"
        elif partial_cr:
            cr_status = "warn"
        else:
            cr_status = "pass"
        checks.append(
            _check(
                "workorder_coverage",
                "Every workorder instruction is mapped in change_requests and executed",
                cr_status,
                expected=len(wo_instr),
                actual=len(mapped_cr),
                detail=f"mapped={len(mapped_cr)}/{len(wo_instr)}; applied={sum(1 for cr in mapped_cr.values() if str(cr.get('status', '')).lower() == 'applied')}; partial={partial_cr}; not_applicable={declined_cr}" + (f"; unmapped={missing_cr}" if missing_cr else ""),
            )
        )
    else:
        checks.append(_check("workorder_coverage", "Workorder instruction coverage", "skipped", detail="no per-slide workorder instructions found"))

    # ---- 14. visible text filter ------------------------------------------
    leak_errors = [e for e in plan_errors if e.get("code") == "plan.internal_leak"]
    editorial = [w for w in plan_warns if w.get("code") == "plan.editorial_label"]
    checks.append(
        _check(
            "visible_text_filter",
            "No internal workflow terms, evidence ids or placeholders on slides",
            "fail" if leak_errors else ("warn" if editorial else "pass"),
            detail="; ".join(e.get("message", "") for e in (leak_errors + editorial)[:6]) or "clean",
        )
    )

    # ---- 15. sentence: status derivation ----------------------------------
    hard_ids = {"plan_validation", "slide_count", "template_inheritance", "numeric_audit", "static_package_qa", "export_pdf", "edit_scope_preservation", "render_text_fidelity", "render_overflow_clipping"}
    fails = [c for c in checks if c["status"] == "fail"]
    hard_fails = [c for c in fails if c["id"] in hard_ids]
    warns = [c for c in checks if c["status"] == "warn"]
    skipped = [c for c in checks if c["status"] == "skipped"]
    pptx_ok = pptx_path.is_file() and bool(deck.get("slide_count"))
    if not pptx_ok:
        status = "failed"
        status_reason = "presentation.pptx missing or unreadable"
    elif hard_fails or fails:
        status = "partial"
        status_reason = "Compliance failures: " + ", ".join(c["id"] for c in fails)
    else:
        status = "ok"
        status_reason = "All core checks passed" + (f" with {len(warns)} warning(s)" if warns else "")

    # exceptions from checks -----------------------------------------------
    for c in fails:
        exceptions.append(exception("CHECK_FAILED:" + c["id"], c.get("detail", "")[:400] or c["title"], severity="error", effect="Delivery is marked partial until resolved.", mitigation="Fix the underlying issue and rerun build/export/finalize.", where="compliance"))
    for c in warns:
        if c["id"] in {"render_fonts", "footer_and_page_numbers", "render_text_fidelity", "render_overflow_clipping", "narrative_roles", "story_contract", "workorder_coverage", "time_budget"}:
            exceptions.append(exception("CHECK_WARN:" + c["id"], c.get("detail", "")[:400] or c["title"], severity="warning", effect="Review before delivery.", mitigation="Adjust the plan/template or disclose in notes.", where="compliance"))
    exceptions = dedupe_exceptions(exceptions)

    overall = "fail" if any(c["status"] == "fail" for c in checks) else ("pass_with_warnings" if warns else "pass")
    summary = {
        "pass": sum(1 for c in checks if c["status"] == "pass"),
        "warn": sum(1 for c in checks if c["status"] == "warn"),
        "fail": sum(1 for c in checks if c["status"] == "fail"),
        "skipped": len(skipped),
    }

    # ---- 16. uncertainty & limitations ------------------------------------
    uncertainty: list[str] = []
    for u in plan.get("uncertainty") or []:
        if u and u not in uncertainty:
            uncertainty.append(str(u))
    if not (pdf_info.get("ok")):
        uncertainty.append("PDF export / preview could not be produced in this environment (see exceptions.EXPORT_TOOL_MISSING); the PPTX is still editable.")
    if any(c["id"] == "render_fonts" and c["status"] == "warn" for c in checks):
        uncertainty.append("Some theme fonts were substituted in the PDF export; the PPTX keeps the theme font names.")
    for e in exceptions:
        if e.get("code") == "FONT_AUTOSHRINK":
            uncertainty.append(f"Font autoshrink applied: {e.get('message')}")
    for c in content_map:
        if c.get("evidence_status") == "untouched_base_slide":
            uncertainty.append(f"Slide {c['slide']} is an untouched starting-deck slide; its claims were not re-verified against the new evidence index.")
    if any(f.get("method") in {"page_region_render", "embedded_image"} for f in figure_index.get("figures", [])):
        uncertainty.append("Figures are extracted page/bitmap assets; visual inspection status is not_inspected unless the agent checked the previews.")
    uncertainty = list(dict.fromkeys(uncertainty))

    limitations = [
        "Numeric audit checks that every numeric token shown on a slide appears in the cited evidence text; it does not validate the scientific correctness of the interpretation.",
        "Visual checks are automated (geometry, text fidelity, fonts, image presence); design quality and figure readability still require human or agent visual inspection of preview PNGs.",
        "Figure assets are extracted from PDF pages/embedded images; redrawn charts are only allowed when structured data rows are supplied (none are invented).",
    ]
    if not pdf_info.get("ok"):
        limitations.append("No rendered PDF/PNG preview is available in this run, so export-level checks were skipped (see exceptions).")
    if template_profile is None:
        limitations.append("No template PPTX was supplied; a neutral 16:9 default template was generated at runtime.")

    # ---- 17. deliverables & result assembly -------------------------------
    claim_source_map = {
        "schema": "claim-source-map/v1",
        "generated_at": now_iso(),
        "case_id": brief.get("case_id"),
        "entries": claim_entries,
        "summary": {
            "claims": len(claim_entries),
            "with_evidence": sum(1 for c in claim_entries if c["evidence"]),
            "cited": sum(1 for c in claim_entries if c.get("cited")),
            "cited_low_overlap": sum(1 for c in claim_entries if c.get("verification") == "cited_low_overlap"),
            "cross_language_not_scored": sum(1 for c in claim_entries if c.get("language_check") == "cross_language_not_scored"),
            "untouched_not_reverified": sum(1 for c in claim_entries if c.get("verification") == "untouched_slide_not_reverified"),
            "wording_note": "Each claim retains at most three deterministically selected units from its own cited evidence; slide-level numeric audits still use the full citation set. cited means an evidence id and source extract are present, not semantic entailment. Cross-language lexical overlap is not scored.",
        },
    }
    write_json(out / "claim_source_map.json", claim_source_map)
    write_json(out / "plan.json", strip_internal_plan(plan))
    write_json(work / "compliance_report.json", {"schema": "compliance/v1", "generated_at": now_iso(), "overall": overall, "summary": summary, "checks": checks})
    write_json(out / "compliance_report.json", {"schema": "compliance/v1", "generated_at": now_iso(), "overall": overall, "summary": summary, "checks": checks})
    if render_report is not None:
        write_json(out / "render_report.json", render_report)
    write_json(out / "change_records.json", change_records)
    write_json(out / "versions.json", versions)

    # standalone time record (the contract asks for plan / claim-source / time / change records)
    _timeline = state.get("timeline") or []
    _started_at = _timeline[0]["started_at"] if _timeline else (brief.get("generated_at") or now_iso())
    write_json(
        out / "time_record.json",
        {
            "schema": "time-record/v1",
            "case_id": brief.get("case_id"),
            "started_at": _started_at,
            "finished_at": now_iso(),
            "total_stage_duration_s": round(sum(float(t.get("duration_s", 0) or 0) for t in _timeline), 2),
            "stages": _timeline,
        },
    )

    # deliverables inventory
    deliverables = []
    for p in sorted(out.rglob("*")):
        if not p.is_file():
            continue
        if p.name == "result.json" or p.name == "DELIVERY_NOTES.md":
            continue
        rel = p.relative_to(out).as_posix()
        if rel.startswith("versions/") and p.suffix == ".pptx":
            kind = "version_snapshot"
        elif rel.startswith("preview/"):
            kind = "preview_png"
        elif p.suffix == ".pptx":
            kind = "editable_deck"
        elif p.suffix == ".pdf":
            kind = "pdf_export"
        elif p.suffix == ".json":
            kind = "record_json"
        elif p.suffix == ".md":
            kind = "notes_md"
        else:
            kind = "other"
        deliverables.append({"path": str(p), "rel_path": rel, "kind": kind, "bytes": p.stat().st_size, "sha256": sha256_file(p)})

    timeline = state.get("timeline") or []
    started_at = timeline[0]["started_at"] if timeline else (brief.get("generated_at") or now_iso())
    total_stage_s = round(sum(float(t.get("duration_s", 0) or 0) for t in timeline), 2)

    versions_public = [
        {
            "version": it.get("version"),
            "created_at": it.get("created_at"),
            "label": it.get("label"),
            "reason": it.get("reason"),
            "pptx": it.get("pptx_rel"),
            "sha256": it.get("pptx_sha256"),
            "slide_count": it.get("slide_count"),
            "changed_slides": it.get("changed_slides"),
        }
        for it in versions.get("items", [])
    ]
    current_version = versions.get("current")
    cur_item = next((it for it in versions.get("items", []) if it.get("version") == current_version), None)
    delivered_sha = sha256_file(pptx_path)
    version_hash_ok = bool(cur_item and cur_item.get("pptx_sha256") == delivered_sha)
    checks.append(
        _check(
            "version_and_change_records",
            "Versions, page-level diff and change records exist and match the delivered PPTX",
            "pass" if versions.get("items") and change_records.get("rounds") and version_hash_ok else "fail",
            actual={"versions": len(versions.get("items", [])), "current": current_version, "change_rounds": len(change_records.get("rounds", [])), "current_hash_matches": version_hash_ok},
            detail=f"current={current_version}; delivered_sha={(delivered_sha or '')[:12]}…; snapshot_sha={((cur_item or {}).get('pptx_sha256') or '')[:12]}…",
        )
    )
    # recompute summary/overall after this last check
    fails = [c for c in checks if c["status"] == "fail"]
    hard_fails = [c for c in fails if c["id"] in hard_ids or c["id"] == "version_and_change_records"]
    warns = [c for c in checks if c["status"] == "warn"]
    skipped = [c for c in checks if c["status"] == "skipped"]
    if not pptx_ok:
        status = "failed"
        status_reason = "presentation.pptx missing or unreadable"
    elif fails:
        status = "partial"
        status_reason = "Compliance failures: " + ", ".join(c["id"] for c in fails)
    else:
        status = "ok"
        status_reason = "All core checks passed" + (f" with {len(warns)} warning(s)" if warns else "")
    overall = "fail" if fails else ("pass_with_warnings" if warns else "pass")
    summary = {
        "pass": sum(1 for c in checks if c["status"] == "pass"),
        "warn": len(warns),
        "fail": len(fails),
        "skipped": len(skipped),
    }
    compliance_block = {"schema": "compliance/v1", "generated_at": now_iso(), "overall": overall, "summary": summary, "checks": checks}
    write_json(work / "compliance_report.json", compliance_block)
    write_json(out / "compliance_report.json", compliance_block)

    pdf_ok = pdf_path.is_file() and bool(pdf_info.get("ok"))
    editable_source = {
        "path": str(pptx_path),
        "rel_path": "presentation.pptx",
        "kind": "pptx",
        "editable": bool(pptx_ok),
        "sha256": delivered_sha,
        "bytes": pptx_path.stat().st_size if pptx_path.is_file() else None,
        "slide_count": actual_count,
        "slide_size_in": deck.get("slide_size_pt") and [round(deck["slide_size_pt"][0] / 72, 3), round(deck["slide_size_pt"][1] / 72, 3)],
        "inheritance": inheritance,
        "current_version": current_version,
        "versions": [v.get("version") for v in versions.get("items", [])],
    }
    export_artifact = None
    if pdf_ok:
        pages = pdf_info.get("pages") or []
        export_artifact = {
            "exists": True,
            "path": str(pdf_path),
            "rel_path": "presentation.pdf",
            "kind": "pdf",
            "sha256": sha256_file(pdf_path),
            "bytes": pdf_path.stat().st_size,
            "pages": int(pdf_info.get("page_count") or 0),
            "page_size_pt": [pages[0].get("width_pt"), pages[0].get("height_pt")] if pages else None,
            "engine": export.get("engine"),
            "preview_dir": str(out / "preview"),
            "previews": previews.get("slides", []),
            "montage": previews.get("montage"),
            "render_report": "render_report.json",
        }
    else:
        export_artifact = {"exists": False, "reason": "export failed or unavailable", "exceptions": export.get("exceptions", [])}

    checks_now = compliance_block["checks"]
    # numeric accounting: every exemption / derived number is listed so a reviewer can audit it
    exemptions_used: list[dict[str, Any]] = []
    derived_used: list[dict[str, Any]] = []
    for scope, holder in [("plan", plan)] + [("slide", s) for s in (plan.get("slides") or [])]:
        slide_no = holder.get("index") if scope == "slide" else None
        for item in holder.get("number_exemptions") or []:
            exemptions_used.append(
                {
                    "scope": scope,
                    "slide": slide_no,
                    "token": exemption_token(item),
                    "reason": exemption_reason(item) or None,
                    "auditable": bool(exemption_reason(item)),
                }
            )
        for item in holder.get("derived_numbers") or []:
            if isinstance(item, dict):
                derived_used.append(
                    {
                        "scope": scope,
                        "slide": slide_no,
                        "text": item.get("text"),
                        "formula": item.get("formula") or None,
                        "evidence": item.get("evidence") or [],
                        "auditable": bool(item.get("formula") and item.get("evidence")),
                    }
                )
            elif isinstance(item, str):
                derived_used.append({"scope": scope, "slide": slide_no, "text": item, "formula": None, "evidence": [], "auditable": False})
    low_overlap_claims = [
        {"claim_id": c["claim_id"], "slide": c["slide"], "field": c["field"], "claim_text": truncate(c["claim_text"], 120), "lexical_overlap": c.get("lexical_overlap")}
        for c in claim_entries
        if c.get("verification") == "cited_low_overlap"
    ]
    wp = brief.get("workorder", {}).get("interpreted", {})
    result: dict[str, Any] = {
        "schema": "academic-slides-result/v1",
        "generated_at": now_iso(),
        "case_id": brief.get("case_id"),
        "status": status,
        "status_reason": status_reason,
        "partial_reasons": [c["id"] for c in fails] if status == "partial" else [],
        "editable_source": editable_source,
        "export_artifact": export_artifact,
        "slides": [
            {
                "slide": c["slide"],
                "role": c["role"],
                "title": c["title"],
                "claim": c["claim"],
                "bullets": c.get("bullets", []),
                "figures": [f.get("id") for f in c.get("figures", []) if f.get("id")],
                "tables": [t.get("id") for t in c.get("tables", []) if t.get("id")],
                "notes_talk": c.get("notes_talk", ""),
                "time_sec": c.get("time_sec"),
            }
            for c in content_map
        ],
        "content_map": content_map,
        "compliance_checks": compliance_block,
        "exceptions": exceptions,
        "provenance": {
            "skill": {"name": "weekly-skill", "version": SKILL_VERSION, "dir": str(Path(__file__).resolve().parent.parent.parent)},
            "generated_by": "academic-slides skill pipeline (scripts/ppt.py)",
            "mode": mode,
            "mode_source": brief.get("mode_source"),
            "language": plan.get("language"),
            "audience": plan.get("audience"),
            "inputs": {
                "input_dir": brief.get("input_dir"),
                "case_json": brief.get("metadata_files", {}).get("case_json"),
                "material_json": brief.get("metadata_files", {}).get("material_json"),
                "workorder_json": brief.get("metadata_files", {}).get("workorder_json"),
                "task_md": brief.get("metadata_files", {}).get("task_md"),
                "resources_yaml": brief.get("metadata_files", {}).get("resources_yaml"),
                "template": (brief.get("template") or {}).get("path"),
                "starting_deck": (brief.get("starting_deck") or {}).get("path"),
                "sources": [{k: s.get(k) for k in ("id", "rel_path", "kind", "bytes", "sha256")} for s in brief.get("sources", [])],
            },
            "pipeline": {"build": "python-pptx", "export": export.get("engine"), "pdf_inspect": (render_report or {}).get("pdf", {}).get("engine"), "static_qa": "adapted academic-ppt-cn qa_pptx.py"},
        },
        "plan": {
            "path": str(out / "plan.json"),
            "slide_roles": roles,
            "requested_slide_count": requested,
            "delivered_slide_count": actual_count,
            "slide_count_policy": policy,
            "slide_count_matches_workorder": bool(count_ok),
            "time_budget_sec": int(time_budget) if time_budget else None,
            "allocated_time_sec": allocated_time,
            "untimed_slides": untimed,
            "change_requests": plan.get("change_requests") or [],
        },
        "claim_source_map": {
            "path": str(out / "claim_source_map.json"),
            "entries": len(claim_entries),
            "with_evidence": claim_source_map["summary"]["with_evidence"],
            "cited": claim_source_map["summary"]["cited"],
            "cited_low_overlap": claim_source_map["summary"]["cited_low_overlap"],
            "cross_language_not_scored": claim_source_map["summary"]["cross_language_not_scored"],
            "untouched_not_reverified": claim_source_map["summary"]["untouched_not_reverified"],
            "note": "cited = evidence id attached + supporting quote sentence; semantic entailment is not checked, see lexical_overlap and human_review.low_overlap_claims.",
        },
        "time_record": {
            "path": str(out / "time_record.json"),
            "started_at": started_at,
            "finished_at": now_iso(),
            "total_stage_duration_s": total_stage_s,
            "stages": timeline,
        },
        "change_records": {
            "path": str(out / "change_records.json"),
            "rounds": len(change_records.get("rounds", [])),
            "current_round": change_records["rounds"][-1] if change_records.get("rounds") else None,
        },
        "versions": {"path": str(out / "versions.json"), "current": current_version, "items": versions_public},
        "uncertainty": uncertainty,
        "limitations": limitations,
        "metrics": {
            "slides": actual_count,
            "roles": vstats.get("roles"),
            "bullets": vstats.get("bullets"),
            "evidence_refs": vstats.get("evidence_refs"),
            "unique_evidence": vstats.get("unique_evidence"),
            "figures_used": vstats.get("figures_used"),
            "tables_used": vstats.get("tables_used"),
            "numeric_checked": vnum.get("checked"),
            "numeric_matched": vnum.get("matched"),
            "numeric_match_rate": vnum.get("match_rate"),
            "claims_total": len(claim_entries),
            "claims_cited": claim_source_map["summary"]["cited"],
            "claims_cited_low_overlap": claim_source_map["summary"]["cited_low_overlap"],
            "claims_untouched_not_reverified": claim_source_map["summary"]["untouched_not_reverified"],
            "notes_present": actual_count - len(notes_missing),
            "compliance": summary,
        },
        "workorder": {
            "interpreted": {k: wp.get(k) for k in ("mode", "mode_source", "requested_slide_count", "slide_count_source", "language", "audience", "time_budget_sec", "time_budget_source", "locked_slides", "constraints", "slide_instructions")},
            "open_questions": brief.get("open_questions") or [],
        },
        "human_review": {
            "unverified_slides": sorted(set(unverified_slides)),
            "unmatched_numbers": unmatched_numbers[:20],
            "low_overlap_claims": low_overlap_claims[:20],
            "exempted_numbers": exemptions_used[:40],
            "derived_numbers": derived_used[:40],
            "low_ppi_figures": low_ppi,
            "open_questions": brief.get("open_questions") or [],
            "preview_hint": "Open /app/output/preview/montage.png (or slide-XX.png) to visually confirm layout, figure readability and captions (only if an image tool is available).",
        },
        "deliverables": deliverables,
    }

    # contract self-check — honour the case's own output_contract (list or dict) and
    # keep the seven default root fields as well.
    contract_fields: list[str] = []
    for f in list(brief.get("output_contract") or []) + OUTPUT_CONTRACT_FIELDS:
        if str(f).strip() and str(f) not in contract_fields:
            contract_fields.append(str(f))
    # Any contract field this pipeline does not populate natively is emitted as null
    # (presence is the contract) and disclosed, rather than silently dropped.
    for f in contract_fields:
        if f not in result:
            result[f] = None
            uncertainty.append(f"output_contract field '{f}' has no dedicated content in this pipeline; emitted as null for contract presence.")
    present_only = [f for f in contract_fields if f not in result]
    missing_fields = present_only
    contract_ok = not missing_fields
    checks_final = list(result["compliance_checks"]["checks"]) + [
        _check(
            "output_contract",
            "result.json contains all output_contract root fields",
            "pass" if contract_ok else "fail",
            actual=[f for f in contract_fields if f in result],
            detail="fields: " + ", ".join(contract_fields) + (f"; missing: {present_only}" if present_only else ""),
        )
    ]
    fails_final = [c for c in checks_final if c["status"] == "fail"]
    warns_final = [c for c in checks_final if c["status"] == "warn"]
    if not contract_ok:
        result["status"] = "partial"
        result["status_reason"] = "result.json missing contract fields: " + ", ".join(missing_fields)
    result["compliance_checks"] = {
        "schema": "compliance/v1",
        "generated_at": now_iso(),
        "overall": "fail" if fails_final else ("pass_with_warnings" if warns_final else "pass"),
        "summary": {"pass": sum(1 for c in checks_final if c["status"] == "pass"), "warn": len(warns_final), "fail": len(fails_final), "skipped": sum(1 for c in checks_final if c["status"] == "skipped")},
        "checks": checks_final,
    }
    write_json(out / "compliance_report.json", result["compliance_checks"])
    write_json(out / "result.json", result)

    notes_md = _delivery_notes(brief, plan, result, deck, evidence_index, figure_index)
    write_text(out / "DELIVERY_NOTES.md", notes_md)
    return result


def _delivery_notes(brief: dict[str, Any], plan: dict[str, Any], result: dict[str, Any], deck: dict[str, Any], evidence_index: dict[str, Any], figure_index: dict[str, Any]) -> str:
    lines = []
    lines.append(f"# Delivery notes — case `{result.get('case_id')}`")
    lines.append("")
    lines.append(f"- status: **{result.get('status')}** — {result.get('status_reason')}")
    lines.append(f"- mode: {result.get('provenance', {}).get('mode')} | language: {result.get('provenance', {}).get('language')} | audience: {result.get('provenance', {}).get('audience') or 'n/a'}")
    lines.append(f"- deck: `presentation.pptx` ({len(deck.get('slides', []))} slides, {deck.get('slide_size_pt')} pt) — editable via PowerPoint / Keynote / LibreOffice / python-pptx")
    lines.append(f"- export: `presentation.pdf`" + (f" ({result['export_artifact'].get('pages')} pages, engine {result['export_artifact'].get('engine')})" if (result.get("export_artifact") or {}).get("exists") else " — NOT produced (see exceptions)"))
    lines.append(f"- previews: `preview/slide-XX.png`, `preview/montage.png`")
    lines.append(f"- records: `plan.json`, `claim_source_map.json`, `time_record.json`, `change_records.json`, `versions.json`, `compliance_report.json`, `render_report.json`")
    lines.append("")
    lines.append("## Slide map")
    lines.append("")
    lines.append("| # | role | title | claim | evidence | notes |")
    lines.append("|---|------|-------|-------|----------|-------|")
    for c in result.get("content_map", []):
        ev = ", ".join(e["id"] for e in c.get("evidence", [])[:3]) + ("…" if len(c.get("evidence", [])) > 3 else "")
        lines.append(f"| {c['slide']} | {c['role']} | {truncate(c.get('title',''), 40)} | {truncate(c.get('claim',''), 48)} | {ev or '—'} | {'yes' if c.get('notes_present') else 'no'} |")
    lines.append("")
    comp = result.get("compliance_checks", {})
    lines.append(f"## Compliance ({comp.get('overall')}: {comp.get('summary')})")
    lines.append("")
    for c in comp.get("checks", []):
        mark = {"pass": "PASS", "warn": "WARN", "fail": "FAIL", "skipped": "SKIP"}.get(c.get("status"), c.get("status"))
        lines.append(f"- {mark} `{c.get('id')}` — {c.get('title')}" + (f" :: {truncate(c.get('detail',''), 180)}" if c.get("detail") else ""))
    lines.append("")
    if result.get("exceptions"):
        lines.append("## Exceptions")
        lines.append("")
        for e in result["exceptions"]:
            lines.append(f"- [{e.get('severity')}] `{e.get('code')}` — {e.get('message')} (effect: {e.get('effect')}; mitigation: {e.get('mitigation')})")
        lines.append("")
    if result.get("uncertainty"):
        lines.append("## Uncertainty")
        lines.append("")
        for u in result["uncertainty"]:
            lines.append(f"- {u}")
        lines.append("")
    lines.append("## Rebuild / revise")
    lines.append("")
    lines.append("- From `/app`, edit `work/deck.json`, then run `python3 /skills/weekly-skill/scripts/ppt.py build`; the PPTX, PDF, previews and result records are regenerated together.")
    lines.append("- To re-read the inputs or change template/deck overrides, run `python3 /skills/weekly-skill/scripts/ppt.py inspect` first, then revise `work/deck.json` and build again.")
    lines.append("- Earlier PPTX and plan snapshots are kept in `versions/`; copy a snapshot aside before rebuilding. Every build writes a new version and page-level diff.")
    lines.append("")
    return "\n".join(lines)
