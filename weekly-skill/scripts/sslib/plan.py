"""Slide plan schema, plan-template generation, validation (incl. evidence
integrity and numeric audit) and a deterministic extractive auto-plan fallback.
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from .core import (
    cjk_ratio,
    compact_text,
    extract_numbers,
    is_year_like,
    norm_text,
    now_iso,
    number_keys,
    text_units,
    truncate,
    write_json,
)
from .evidence import index_units_by_id, locator_string

ALLOWED_ROLES = {
    "cover", "agenda", "section", "background", "gap", "question", "objective",
    "method", "result", "figure", "table", "comparison", "discussion",
    "limitation", "conclusion", "closing", "references", "content", "custom",
}
ROLE_ALIASES = {
    "title": "cover", "intro": "background", "introduction": "background",
    "motivation": "background", "problem": "gap", "research_gap": "gap",
    "methods": "method", "methodology": "method", "results": "result",
    "data": "result", "findings": "result", "summary": "conclusion",
    "outlook": "conclusion", "limitations": "limitation", "limitations_and_outlook": "limitation",
    "end": "closing", "thank_you": "closing", "thanks": "closing", "refs": "references",
    "toc": "agenda", "outline": "agenda", "overview": "agenda",
}
ADMIN_ROLES = {"cover", "agenda", "section", "closing", "references"}

# Limits (CJK/fullwidth = 1 unit, Latin ≈ 0.55 unit)
MAX_TITLE_UNITS = 48
HARD_TITLE_UNITS = 72
MAX_CLAIM_UNITS = 66
MAX_BULLETS = 5
HARD_BULLETS = 7
MAX_BULLET_UNITS = 66
HARD_BULLET_UNITS = 110
MIN_NOTES_CHARS = 24

INTERNAL_LEAK_PATTERNS = [
    (re.compile(r"\bE-[A-Z0-9]+-(?:P\d+|L\d+|T\d+|B\d+|J\d+)[-A-Z0-9]*"), "evidence id leaked onto a slide"),
    (re.compile(r"\bFIG-[A-Z0-9]+-|\bTAB-[A-Z0-9]+-|\bDATA-[A-Z0-9]+-"), "figure/table asset id leaked onto a slide"),
    (re.compile(r"\b(template\s*dna|production\s*planning\s*table|mockup-derived|internal\s*route|qa\s*note|source\s*gap|candidate\s*plan|visual_review|source_ref|slide_plan)\b", re.I), "internal workflow term"),
    (re.compile(r"(模板\s*DNA|视觉底稿|制作说明|页面任务|候选方案|设计理由|内部路线|占位符|待补充|待填写)", re.I), "internal workflow term"),
    (re.compile(r"\b(TODO|TBD|lorem ipsum|placeholder)\b", re.I), "placeholder text"),
    (re.compile(r"(示例文本|在此插入图片|点击添加标题|点击添加文本|作为\s*AI|作为一个语言模型|根据你的要求|以下是为你生成的)", re.I), "model/placeholder text"),
    (re.compile(r"(读图要点|读图结论|关键认识|综合判断|支持证据|证据观察|预期输出|本文切口|作者解释|作者综合模型|证据锚点|本页重点|一句话结论)"), "editorial labels to replace with a direct statement"),
    (re.compile(r"\[\s*证据\s*\]|\[evidence\]", re.I), "evidence block leaked onto a slide"),
]
LABEL_STRIP_RE = re.compile(
    r"(?:(?:extended\s+data\s+|supplementary\s+)?(?:fig(?:ure)?\.?|table|tab\.?)\s*[0-9]+[A-Za-z]?(?:\s*[-–—]\s*[0-9A-Za-z]+)?|图\s*[0-9]+(?:[-–—.][0-9]+)?[A-Za-z]?|表\s*[0-9]+(?:[-–—.][0-9]+)?[A-Za-z]?)",
    re.IGNORECASE,
)
# Locator-like strings ("p.5", "page 5-6", "slide 3", "L0012", "line 12") are positions, not data values.
LOCATOR_STRIP_RE = re.compile(
    r"(?:(?<![A-Za-z])pp?\.\s*[0-9]+(?:\s*[-–—]\s*[0-9]+)?|\bpages?\s+[0-9]+(?:\s*[-–—]\s*[0-9]+)?|\bslides?\s+[0-9]+|\blines?\s+[0-9]+|\bL[0-9]{3,5}\b)",
    re.IGNORECASE,
)
# Titles that only label a section instead of stating the takeaway.
GENERIC_TITLE_RE = re.compile(
    r"^(?:results?|key results?|findings?|methods?(?: overview)?|background|introduction|overview|outline|summary|conclusions?|discussion|limitations?(?:\s*&\s*discussion)?|"
    r"研究背景|背景|方法|方法概览|结果|关键结果|结论|讨论|局限与讨论|小结|汇报结构|概述|摘要)\s*[:：]?\s*$",
    re.IGNORECASE,
)


def _count_policy(brief: dict[str, Any]) -> str:
    """'range' when the workorder gives a span, 'exact' when it pins one number, else 'free'."""
    if brief.get("requested_slide_count") is None:
        return "free"
    if brief.get("slide_count_range"):
        return "range"
    return "exact"


def _story_anchor_key(value: Any) -> str:
    text = norm_text(str(value or "")).lower()
    text = re.sub(r"\bfigure\s*", "fig. ", text)
    text = re.sub(r"图\s*", "fig.", text)
    text = re.sub(r"\btable\s*", "table ", text)
    text = re.sub(r"表\s*", "table", text)
    return re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", text)


def normalise_bullet(item: Any) -> dict[str, Any]:
    if isinstance(item, str):
        return {"text": norm_text(item), "level": 0, "evidence": []}
    if isinstance(item, dict):
        return {
            "text": norm_text(item.get("text", item.get("content", ""))),
            "level": int(item.get("level", 0) or 0),
            "evidence": [str(x) for x in (item.get("evidence") or [])],
        }
    return {"text": norm_text(str(item)), "level": 0, "evidence": []}


def normalise_role(role: Any) -> str:
    r = str(role or "").strip().lower().replace(" ", "_").replace("-", "_")
    r = ROLE_ALIASES.get(r, r)
    return r if r in ALLOWED_ROLES else (r or "content")


def normalise_plan(plan: dict[str, Any], brief: dict[str, Any] | None = None) -> dict[str, Any]:
    brief = brief or {}
    out = dict(plan or {})
    out.setdefault("schema", "slide-plan/v1")
    out.setdefault("case_id", brief.get("case_id"))
    out.setdefault("mode", brief.get("mode") or "build")
    out["mode"] = str(out["mode"]).lower()
    out.setdefault("language", brief.get("language") or "zh")
    out.setdefault("audience", brief.get("audience"))
    out.setdefault("time_budget_sec", brief.get("time_budget_sec"))
    out.setdefault("time_budget_source", brief.get("time_budget_source"))
    out.setdefault("story", {})
    out.setdefault("title", brief.get("title"))
    out.setdefault("subtitle", brief.get("subtitle"))
    out.setdefault("deck_meta", {})
    out.setdefault("footer", {})
    out.setdefault("number_exemptions", [])
    out.setdefault("derived_numbers", [])
    out.setdefault("uncertainty", [])
    out.setdefault("change_requests", [])
    out.setdefault("change_records", [])
    out.setdefault("locked_slides", [])
    out.setdefault("drop_unreferenced", False)
    out.setdefault("preserve_unmentioned", True)
    out.setdefault("slide_count_policy", "exact")
    out.setdefault("slides", [])
    if out.get("requested_slide_count") is None:
        out["requested_slide_count"] = brief.get("requested_slide_count")

    slides: list[dict[str, Any]] = []
    edit_mode = out["mode"] in {"edit", "adapt"}
    injected = {
        "role", "layout", "title", "subtitle", "claim", "claim_evidence", "bullets", "callout", "figure", "table",
        "speaker_notes", "evidence", "source_anchor", "number_exemptions", "derived_numbers",
        "time_sec", "uncertainty", "edit",
    }
    for i, raw in enumerate(out.get("slides") or [], start=1):
        raw = dict(raw or {})
        # A plan that was already normalised once carries `_provided`; trust it so that
        # defaults injected by normalisation never turn into "explicit edits" on a
        # second pass.  Only keys outside the injected default set are added back.
        previous = raw.get("_provided")
        if isinstance(previous, list):
            extra = set(raw.keys()) - injected - {"index", "_provided"}
            provided = sorted((set(str(k) for k in previous) | extra) & set(raw.keys()))
        else:
            provided = sorted(k for k in raw.keys() if k not in {"index", "_provided"})
        s = dict(raw)
        s["index"] = i
        s["_provided"] = provided
        s["role"] = normalise_role(s.get("role"))
        s.setdefault("layout", "auto")
        s.setdefault("title", "")
        s.setdefault("subtitle", None)
        if edit_mode and "claim" not in raw:
            s["claim"] = None
        else:
            s.setdefault("claim", "")
        s.setdefault("claim_evidence", [])
        s["claim_evidence"] = [str(x) for x in (s.get("claim_evidence") or [])]
        if edit_mode and "bullets" not in raw:
            s["bullets"] = None
        else:
            s["bullets"] = [normalise_bullet(b) for b in (s.get("bullets") or [])]
        s.setdefault("callout", None)
        if isinstance(s.get("callout"), str):
            s["callout"] = {"text": norm_text(s["callout"]), "evidence": []}
        s.setdefault("figure", None)
        if isinstance(s.get("figure"), str):
            s["figure"] = {"id": s["figure"], "caption": "", "evidence": []}
        s.setdefault("table", None)
        if isinstance(s.get("table"), str):
            s["table"] = {"id": s["table"], "caption": "", "evidence": []}
        s.setdefault("speaker_notes", "")
        s["speaker_notes"] = norm_text(s.get("speaker_notes", ""))
        s.setdefault("evidence", [])
        s["evidence"] = [str(x) for x in (s.get("evidence") or [])]
        s.setdefault("source_anchor", "")
        s.setdefault("number_exemptions", [])
        s.setdefault("derived_numbers", [])
        s.setdefault("time_sec", None)
        s.setdefault("uncertainty", [])
        edit = s.get("edit")
        if edit is None and out["mode"] in {"edit", "adapt"}:
            edit = {"source_slide": None, "action": "new", "ops": [], "reason": ""}
        if isinstance(edit, dict):
            edit = dict(edit)
            edit.setdefault("action", "update" if edit.get("source_slide") else "new")
            edit.setdefault("ops", [])
            edit.setdefault("source_slide", None)
            if edit.get("source_slide") is not None:
                try:
                    edit["source_slide"] = int(edit["source_slide"])
                except Exception:
                    pass
            s["edit"] = edit
        elif edit is None:
            s.pop("edit", None)
        slides.append(s)
    out["slides"] = slides
    # normalise figure/table evidence/caption fields
    for s in out["slides"]:
        for key in ("figure", "table"):
            item = s.get(key)
            if isinstance(item, dict):
                item = dict(item)
                item.setdefault("evidence", [])
                item["evidence"] = [str(x) for x in (item.get("evidence") or [])]
                item.setdefault("caption", "")
                item["caption"] = norm_text(item.get("caption", ""))
                if key == "figure":
                    item.setdefault("placement", "right")
                    item.setdefault("source_note", "")
                s[key] = item
        if isinstance(s.get("callout"), dict):
            s["callout"]["text"] = norm_text(s["callout"].get("text", ""))
            s["callout"]["evidence"] = [str(x) for x in (s["callout"].get("evidence") or [])]
    return out


# ---------------------------------------------------------------------------
# Helpers to collect visible text / evidence ids
# ---------------------------------------------------------------------------

def slide_evidence_ids(slide: dict[str, Any]) -> list[str]:
    ids: list[str] = []

    def add(values):
        for v in values or []:
            v = str(v).strip()
            if v and v not in ids:
                ids.append(v)

    add(slide.get("evidence"))
    for b in slide.get("bullets") or []:
        add(b.get("evidence"))
    callout = slide.get("callout")
    if isinstance(callout, dict):
        add(callout.get("evidence"))
    for key in ("figure", "table"):
        item = slide.get(key)
        if isinstance(item, dict):
            add(item.get("evidence"))
    return ids


def claim_visible(slide: dict[str, Any], plan: dict[str, Any]) -> bool:
    claim = norm_text(slide.get("claim"))
    title = norm_text(slide.get("title"))
    if not claim:
        return False
    if slide.get("show_claim") is False:
        return False
    if slide.get("show_claim") is True:
        return True
    return claim.lower() != title.lower()


def notes_talk(notes: Any) -> str:
    """Talk track of speaker notes: everything before the '—— 证据与定位 ——' evidence block."""
    text = norm_text(notes or "")
    for marker in ("—— 证据与定位 ——", "-- 证据与定位 --"):
        if marker in text:
            text = text.split(marker)[0]
    return text.strip()


def effective_bullets(slide: dict[str, Any]) -> list[dict[str, Any]]:
    """Bullets that are actually rendered: exact duplicates of the visible title or claim are
    dropped by the builder, so validation, audit and content_map must use the same view."""
    bullets = [b for b in (slide.get("bullets") or []) if isinstance(b, dict) and norm_text(b.get("text"))]
    if str(slide.get("role") or "") == "cover":
        return bullets
    title_key = compact_text(slide.get("title") or "")
    claim_key = ""
    if claim_visible(slide, {"cover": {}}):
        claim_key = compact_text(slide.get("claim") or "")
    out: list[dict[str, Any]] = []
    for b in bullets:
        k = compact_text(b.get("text") or "")
        if not k:
            continue
        if title_key and k == title_key:
            continue
        if claim_key and k == claim_key:
            continue
        out.append(b)
    return out


def dropped_bullets(slide: dict[str, Any]) -> list[dict[str, Any]]:
    """Bullets removed from the rendered slide because they repeat the title or the claim."""
    original = [b for b in (slide.get("bullets") or []) if isinstance(b, dict) and norm_text(b.get("text"))]
    keep = {id(b) for b in effective_bullets(slide)}
    return [b for b in original if id(b) not in keep]


def visible_texts(slide: dict[str, Any], plan: dict[str, Any]) -> list[tuple[str, str]]:
    """(field, text) pairs that are rendered on the slide (not notes/footer)."""
    items: list[tuple[str, str]] = []
    studio_active = str(plan.get("mode") or "build") == "build" and str(plan.get("visual_engine") or "studio").lower() == "studio"
    if slide.get("role") == "cover":
        for key in ("title", "subtitle"):
            if slide.get(key):
                items.append((key, norm_text(slide[key])))
        cover = plan.get("cover") or {}
        if isinstance(cover, dict):
            for i, line in enumerate(cover.get("meta_lines") or []):
                items.append((f"cover.meta_lines[{i}]", norm_text(line)))
        for i, line in enumerate(slide.get("meta_lines") or []):
            items.append((f"meta_lines[{i}]", norm_text(line)))
    else:
        if slide.get("title"):
            items.append(("title", norm_text(slide["title"])))
        if slide.get("subtitle"):
            items.append(("subtitle", norm_text(slide["subtitle"])))
    if claim_visible(slide, plan):
        items.append(("claim", norm_text(slide["claim"])))
    for i, b in enumerate(effective_bullets(slide)):
        if b.get("text"):
            items.append((f"bullets[{i}]", b["text"]))
    if studio_active:
        for i, component in enumerate(slide.get("cards") or []):
            if not isinstance(component, dict):
                continue
            if component.get("title"):
                items.append((f"cards[{i}].title", norm_text(component["title"])))
            if component.get("text"):
                items.append((f"cards[{i}].text", norm_text(component["text"])))
        for i, metric in enumerate(slide.get("metrics") or []):
            if not isinstance(metric, dict):
                continue
            if metric.get("value"):
                items.append((f"metrics[{i}].value", norm_text(metric["value"])))
            if metric.get("label"):
                items.append((f"metrics[{i}].label", norm_text(metric["label"])))
        if slide.get("role") == "cover" and norm_text((plan.get("story") or {}).get("question")):
            items.append(("story.question", norm_text((plan.get("story") or {}).get("question"))))
        if slide.get("role") == "conclusion" and norm_text((plan.get("story") or {}).get("main_claim")) and norm_text((plan.get("story") or {}).get("main_claim")) != norm_text(slide.get("claim")):
            items.append(("story.main_claim", norm_text((plan.get("story") or {}).get("main_claim"))))
        chart = slide.get("chart")
        if isinstance(chart, dict) and chart.get("metric_label") and slide.get("_chart_rendered"):
            items.append(("chart.metric_label", norm_text(chart["metric_label"])))
    callout = slide.get("callout")
    if isinstance(callout, dict) and callout.get("text"):
        items.append(("callout", callout["text"]))
    fig = slide.get("figure")
    if isinstance(fig, dict) and fig.get("caption"):
        items.append(("figure.caption", fig["caption"]))
        if fig.get("source_note"):
            items.append(("figure.source_note", str(fig["source_note"])))
    tab = slide.get("table")
    if isinstance(tab, dict) and tab.get("caption"):
        items.append(("table.caption", tab["caption"]))
        if tab.get("source_note"):
            items.append(("table.source_note", str(tab["source_note"])))
    return items


def table_cell_texts(slide: dict[str, Any]) -> list[tuple[str, str]]:
    """(field, text) pairs for native table cells (inline rows or resolved data rows)."""
    items: list[tuple[str, str]] = []
    tab = slide.get("table")
    if not isinstance(tab, dict):
        return items
    headers = tab.get("headers") if isinstance(tab.get("headers"), list) else None
    chart = slide.get("_chart_rendered") if isinstance(slide.get("_chart_rendered"), dict) else None
    selected = None
    rows = list(tab.get("rows") or [])
    if chart:
        try:
            selected = {int(chart.get("label_column")), int(chart.get("value_column"))}
            if chart.get("row_count") is not None:
                rows = rows[: max(0, int(chart["row_count"]))]
        except (TypeError, ValueError):
            selected = None
    if headers:
        for ci, cell in enumerate(headers):
            if selected is not None and ci not in selected:
                continue
            if cell is not None and str(cell).strip():
                items.append((f"table.headers[{ci}]", norm_text(cell)))
    for ri, row in enumerate(rows):
        if isinstance(row, (list, tuple)):
            for ci, cell in enumerate(row):
                if selected is not None and ci not in selected:
                    continue
                if cell is not None and str(cell).strip():
                    items.append((f"table.rows[{ri}][{ci}]", norm_text(cell)))
        elif row is not None and str(row).strip():
            items.append((f"table.rows[{ri}]", norm_text(row)))
    return items


def auditable_texts(slide: dict[str, Any], plan: dict[str, Any]) -> list[tuple[str, str]]:
    """All texts on the slide that a reader sees, including native table cells."""
    return visible_texts(slide, plan) + table_cell_texts(slide)


def display_texts(slide: dict[str, Any], plan: dict[str, Any]) -> list[tuple[str, str]]:
    texts = visible_texts(slide, plan)
    if slide.get("title") and slide.get("role") == "cover":
        pass
    return texts


# ---------------------------------------------------------------------------
# Numeric audit
# ---------------------------------------------------------------------------

def _token_in_text(token: str, text: str) -> bool:
    if not token or not text:
        return False
    pattern = r"(?<![\d.,])" + re.escape(token) + r"(?![\d])"
    return re.search(pattern, text) is not None


def _allowed_numbers_for(ids: list[str], units_by_id: dict[str, dict[str, Any]], extra_texts: list[str], extra_numbers: list[str]) -> tuple[set[str], str]:
    keys: set[str] = set()
    texts: list[str] = list(extra_texts)
    for token in extra_numbers:
        keys |= number_keys(token)
    for eid in ids:
        unit = units_by_id.get(eid)
        if not unit:
            continue
        texts.append(unit.get("text", ""))
        for token in unit.get("numbers", []):
            keys |= number_keys(token)
        for n in extract_numbers(unit.get("text", "")):
            keys |= number_keys(n["norm"])
    return keys, " \n ".join(texts)


def exemption_token(item: Any) -> str:
    """Token of a number_exemptions entry (string or {token, reason, evidence})."""
    if isinstance(item, dict):
        for key in ("token", "text", "value", "number"):
            if item.get(key) is not None:
                return str(item[key]).strip()
        return ""
    return str(item or "").strip()


def exemption_reason(item: Any) -> str:
    if isinstance(item, dict):
        for key in ("reason", "why", "justification", "note", "rationale"):
            if item.get(key):
                return str(item[key]).strip()
    return ""


def numeric_audit_slide(
    slide: dict[str, Any],
    plan: dict[str, Any],
    units_by_id: dict[str, dict[str, Any]],
    global_keys: set[str],
    global_text: str,
    table_source_texts: list[str] | None = None,
    extra_fields: list[tuple[str, str]] | None = None,
) -> dict[str, Any]:
    ids = slide_evidence_ids(slide)
    allowed_keys, allowed_text = _allowed_numbers_for(ids, units_by_id, [], [])
    for extra in table_source_texts or []:
        allowed_text = allowed_text + "\n" + str(extra)
        for n in extract_numbers(str(extra)):
            allowed_keys |= number_keys(n["norm"])
    allowed_keys |= global_keys
    allowed_text = allowed_text + "\n" + global_text
    exemptions = set()
    for tok in (plan.get("number_exemptions") or []) + (slide.get("number_exemptions") or []):
        exemptions |= number_keys(exemption_token(tok))
    derived = []
    for item in (plan.get("derived_numbers") or []) + (slide.get("derived_numbers") or []):
        if isinstance(item, dict):
            derived.append(item)
        elif isinstance(item, str):
            derived.append({"text": item, "formula": "", "evidence": []})

    matched = 0
    exempt = 0
    years = 0
    derived_hits = 0
    unmatched: list[dict[str, Any]] = []
    checked = 0
    for field, text in auditable_texts(slide, plan) + list(extra_fields or []):
        stripped = LOCATOR_STRIP_RE.sub(" ", LABEL_STRIP_RE.sub(" ", text))
        for n in extract_numbers(stripped):
            checked += 1
            norm = n["norm"]
            keys = number_keys(norm)
            if is_year_like(norm):
                years += 1
                continue
            if keys & exemptions:
                exempt += 1
                continue
            if keys & allowed_keys or any(_token_in_text(k, allowed_text) for k in keys if len(k) >= 2):
                matched += 1
                continue
            if any(norm == str(d.get("text", "")).strip() or n["raw"].strip() == str(d.get("text", "")).strip() for d in derived):
                derived_hits += 1
                continue
            unmatched.append({"field": field, "token": n["raw"], "norm": norm, "context": n["context"]})
    return {
        "slide": slide.get("index"),
        "checked": checked,
        "matched": matched,
        "exempt": exempt,
        "years_exempt": years,
        "derived": derived_hits,
        "unmatched": unmatched,
        "evidence_ids": ids,
        "score": round(matched / max(1, checked - exempt - years - derived_hits), 3) if checked else 1.0,
    }


def collect_global_number_context(brief: dict[str, Any], units_by_id: dict[str, dict[str, Any]], plan: dict[str, Any]) -> tuple[set[str], str]:
    """Metadata numbers (title/authors/year/venue/footer) that do not need an evidence citation."""
    keys: set[str] = set()
    texts: list[str] = []
    meta_texts: list[str] = []
    for eid in ("E-META-01",):
        unit = units_by_id.get(eid)
        if unit:
            meta_texts.append(unit.get("text", ""))
    for key in ("title", "subtitle", "audience"):
        if plan.get(key):
            meta_texts.append(str(plan[key]))
    deck_meta = plan.get("deck_meta") or {}
    if isinstance(deck_meta, dict):
        for v in deck_meta.values():
            if isinstance(v, (str, int, float)):
                meta_texts.append(str(v))
    footer = plan.get("footer") or {}
    if isinstance(footer, dict) and footer.get("text"):
        meta_texts.append(str(footer["text"]))
    if isinstance(plan.get("cover"), dict):
        for line in plan["cover"].get("meta_lines") or []:
            meta_texts.append(str(line))
    for text in meta_texts:
        texts.append(text)
        for n in extract_numbers(text):
            keys |= number_keys(n["norm"])
    return keys, "\n".join(texts)


# ---------------------------------------------------------------------------
# Validation
# ---------------------------------------------------------------------------

def _issue(list_: list[dict[str, Any]], code: str, message: str, slide: int | None = None, **extra) -> None:
    item = {"code": code, "message": message}
    if slide is not None:
        item["slide"] = slide
    item.update(extra)
    list_.append(item)


def _cjk_concision_warnings(title: str, claim: str, language: str, slide: int, warnings: list[dict[str, Any]]) -> None:
    """Non-blocking prompts for the two common causes of CJK orphan lines."""
    if not str(language or "").lower().startswith("zh"):
        return
    if title and cjk_ratio(title) >= 0.25 and len(title) > 28:
        _issue(warnings, "plan.title_cjk_concision", f"Chinese-dominant title is {len(title)} characters (target ≤ 28); shorten at a clause boundary to avoid one-character orphan lines.", slide)
    if claim and cjk_ratio(claim) >= 0.25 and len(claim) > 40:
        _issue(warnings, "plan.claim_cjk_concision", f"Chinese-dominant key/claim is {len(claim)} characters (target ≤ 40); move supporting detail into speaker notes.", slide)


def _effective_slide_count(plan: dict[str, Any], starting_slide_count: int | None) -> tuple[int, list[int], list[int]]:
    mode = plan.get("mode")
    slides = plan.get("slides") or []
    active = [s for s in slides if not (s.get("edit") or {}).get("action") == "remove"]
    if mode not in {"edit", "adapt"} or not starting_slide_count:
        return len(active), [], []
    referenced = {int((s.get("edit") or {}).get("source_slide")) for s in slides if (s.get("edit") or {}).get("source_slide")}
    unreferenced = [i for i in range(1, starting_slide_count + 1) if i not in referenced]
    extra = 0 if plan.get("drop_unreferenced") else len(unreferenced)
    return len(active) + extra, unreferenced, sorted(referenced)


def validate_plan(
    plan: dict[str, Any],
    evidence_index: dict[str, Any],
    figure_index: dict[str, Any],
    brief: dict[str, Any],
    template_profile: dict[str, Any] | None = None,
    starting_profile: dict[str, Any] | None = None,
    strict: bool = False,
) -> dict[str, Any]:
    plan = normalise_plan(plan, brief)
    errors: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    units_by_id = index_units_by_id(evidence_index)
    figures_by_id = {f["id"]: f for f in figure_index.get("figures", [])}
    tables_by_id = {t["id"]: t for t in figure_index.get("tables", [])}
    data_tables_by_id = {t["id"]: t for t in figure_index.get("data_tables", [])}
    slides = plan.get("slides") or []
    mode = plan.get("mode")
    starting_slide_count = (starting_profile or {}).get("slide_count")

    # ---- top-level checks --------------------------------------------------
    if not slides:
        _issue(errors, "plan.no_slides", "plan.slides is empty")
        return _validation_report(plan, errors, warnings, {"slides": 0})

    if len(slides) < 3:
        _issue(errors, "plan.too_few_slides", f"Deck has only {len(slides)} slides; at least 3 are required for a coherent academic report.")

    effective_count, unreferenced, referenced = _effective_slide_count(plan, starting_slide_count)
    requested = plan.get("requested_slide_count")
    policy = plan.get("slide_count_policy") or "exact"
    slide_range = brief.get("slide_count_range")
    count_ok = True
    if requested is not None:
        if policy == "exact":
            if effective_count != int(requested):
                count_ok = False
                _issue(
                    errors,
                    "plan.slide_count_mismatch",
                    f"Effective slide count is {effective_count} but the workorder requests {requested}"
                    + (f" (includes {len(unreferenced)} unreferenced starting-deck slides: {unreferenced}; include them in slides or set drop_unreferenced=true)" if unreferenced else ""),
                )
        elif policy == "range" and slide_range:
            lo, hi = slide_range
            if not (lo <= effective_count <= hi):
                count_ok = False
                _issue(errors, "plan.slide_count_out_of_range", f"Effective slide count {effective_count} is outside requested range {lo}-{hi}.")
        elif policy == "free":
            _issue(warnings, "plan.slide_count_override", f"slide_count_policy=free: delivering {effective_count} slides while workorder mentions {requested}.")
    else:
        if effective_count < 3:
            count_ok = False

    # role sequence
    if slides and slides[0].get("role") != "cover" and not plan.get("allow_no_cover"):
        _issue(errors, "plan.first_slide_not_cover", f"First slide role is '{slides[0].get('role')}' but should be 'cover' (set allow_no_cover=true only if the workorder forbids a cover).")
    role_names = [s.get("role") for s in slides if (s.get("edit") or {}).get("action") != "remove"]
    if effective_count >= 6 and not any(r in {"conclusion", "discussion", "closing"} for r in role_names):
        _issue(warnings, "plan.no_conclusion", "No conclusion/discussion/closing slide found in a deck of 6+ slides.")

    # locked slides in edit/adapt
    locked = sorted({int(x) for x in (plan.get("locked_slides") or brief.get("workorder", {}).get("interpreted", {}).get("locked_slides") or [])})

    # template layouts
    layout_names: list[str] = []
    layout_index_map: dict[str, int] = {}
    if template_profile and template_profile.get("layouts"):
        for l in template_profile["layouts"]:
            layout_names.append(str(l["name"]))
            layout_index_map[str(l["name"]).lower()] = int(l["index"])
            layout_index_map[str(l["index"])] = int(l["index"])

    seen_source_slides: dict[int, int] = {}
    if mode in {"edit", "adapt"} and not starting_slide_count:
        _issue(errors, "plan.edit_without_starting_deck", "mode is edit/adapt but no starting deck profile is available; switch to build or supply the starting deck.")

    global_keys, global_text = collect_global_number_context(brief, units_by_id, plan)
    # ---- numeric-accounting guardrails: exemptions must be justified and few ----
    exempt_items = list(plan.get("number_exemptions") or [])
    for s in slides:
        exempt_items += list(s.get("number_exemptions") or [])
    no_reason = [exemption_token(x) for x in exempt_items if isinstance(x, dict) and not exemption_reason(x)]
    bare = [str(x) for x in exempt_items if not isinstance(x, dict)]
    if no_reason:
        _issue(warnings, "plan.exemption_without_reason", f"number_exemptions entries without a reason: {no_reason}. Use {{'token': '12.3', 'reason': '...'}}.")
    if bare:
        _issue(warnings, "plan.exemption_bare_token", f"{len(bare)} number_exemptions are bare tokens ({bare[:4]}); use objects with token + reason so the exemption is auditable.")
    if len(exempt_items) > 2:
        _issue(warnings, "plan.many_exemptions", f"{len(exempt_items)} numbers are exempted from the evidence audit; an audit with many exemptions is not credible — cite the source sentence instead.")
    derived_all = list(plan.get("derived_numbers") or []) + [d for s in slides for d in (s.get("derived_numbers") or [])]
    incomplete_derived = [d for d in derived_all if isinstance(d, dict) and (not d.get("formula") or not d.get("evidence"))]
    if incomplete_derived:
        _issue(
            warnings,
            "plan.derived_incomplete",
            f"{len(incomplete_derived)} derived_numbers lack a formula or evidence ids: {[str(d.get('text')) for d in incomplete_derived][:4]}. State how it was computed and from which evidence.",
        )
    audit_slides: list[dict[str, Any]] = []
    totals = {"checked": 0, "matched": 0, "exempt": 0, "years_exempt": 0, "derived": 0, "unmatched": 0}
    total_bullets = 0
    total_evidence_refs = 0
    unique_evidence: set[str] = set()
    figure_ids_used: list[str] = []
    table_ids_used: list[str] = []

    for idx, slide in enumerate(slides, start=1):
        sidx = idx
        role = slide.get("role")
        if role not in ALLOWED_ROLES:
            _issue(warnings, "plan.unknown_role", f"Role '{role}' is not in the known role set; treated as custom.", sidx)
        edit = slide.get("edit") if isinstance(slide.get("edit"), dict) else None
        is_removed = bool(edit and edit.get("action") == "remove")
        is_locked_keep = bool(edit and int(edit.get("source_slide") or 0) in locked and str(edit.get("action")) == "keep")
        if is_removed:
            if not (edit.get("source_slide") or edit.get("slides")):
                _issue(errors, "plan.remove_missing_target", "edit.action=remove requires edit.source_slide.", sidx)
            continue

        if edit and edit.get("source_slide") is not None:
            src = int(edit["source_slide"])
            if starting_slide_count and not (1 <= src <= starting_slide_count):
                _issue(errors, "plan.source_slide_out_of_range", f"edit.source_slide={src} is outside the starting deck range 1..{starting_slide_count}.", sidx)
            if src in seen_source_slides:
                _issue(errors, "plan.duplicate_source_slide", f"edit.source_slide={src} is already mapped by slide {seen_source_slides[src]}.", sidx)
            seen_source_slides.setdefault(src, sidx)
            if src in locked and str(edit.get("action")) != "keep":
                _issue(errors, "plan.locked_slide_modified", f"Slide {src} is locked by the workorder; use edit.action='keep' and do not change its content.", sidx)
        elif mode in {"edit", "adapt"}:
            if not (edit and edit.get("action") in {"new", "insert"}):
                _issue(warnings, "plan.new_slide_without_action", "In edit/adapt mode this slide has no edit.source_slide; set edit.action='new' explicitly.", sidx)

        # ---- title / claim / bullets --------------------------------------
        has_source = bool(edit and edit.get("source_slide") is not None)
        provided = set(slide.get("_provided") or [])
        title = norm_text(slide.get("title"))
        content_role = role not in ADMIN_ROLES
        if is_locked_keep or has_source:
            # Edit/adapt slide mapped onto an existing slide: validate only fields
            # explicitly provided; unspecified fields mean "keep existing content".
            if not is_locked_keep:
                if "title" in provided and title:
                    units = text_units(title)
                    if units > HARD_TITLE_UNITS:
                        _issue(errors, "plan.title_too_long", f"Title is {units:.0f} width-units (hard limit {HARD_TITLE_UNITS}).", sidx)
                    elif units > MAX_TITLE_UNITS:
                        _issue(warnings, "plan.title_long", f"Title is {units:.0f} width-units (target ≤ {MAX_TITLE_UNITS}).", sidx)
                if "title" in provided and not title and edit and str(edit.get("action")) not in {"keep"}:
                    _issue(warnings, "plan.edit_empty_title", "title was provided as empty; kept the existing slide title instead.", sidx)
                claim = norm_text(slide.get("claim"))
                if claim and text_units(claim) > MAX_CLAIM_UNITS:
                    _issue(warnings, "plan.claim_long", f"Claim is {text_units(claim):.0f} width-units (target ≤ {MAX_CLAIM_UNITS}).", sidx)
                _cjk_concision_warnings(title if "title" in provided else "", claim, str(plan.get("language") or ""), sidx, warnings)
                bullets = slide.get("bullets") or []
                total_bullets += len(bullets)
                if "bullets" in provided and slide.get("bullets") is not None:
                    if len(bullets) > HARD_BULLETS:
                        _issue(errors, "plan.too_many_bullets", f"{len(bullets)} bullets (hard limit {HARD_BULLETS}).", sidx)
                    elif len(bullets) > MAX_BULLETS:
                        _issue(warnings, "plan.many_bullets", f"{len(bullets)} bullets (target ≤ {MAX_BULLETS}).", sidx)
                    for bi, b in enumerate(bullets):
                        if not b.get("text"):
                            _issue(errors, "plan.empty_bullet", f"bullets[{bi}] has empty text.", sidx)
                            continue
                        u = text_units(b["text"])
                        if u > HARD_BULLET_UNITS:
                            _issue(errors, "plan.bullet_too_long", f"bullets[{bi}] is {u:.0f} width-units (hard limit {HARD_BULLET_UNITS}).", sidx)
                        elif u > MAX_BULLET_UNITS:
                            _issue(warnings, "plan.bullet_long", f"bullets[{bi}] is {u:.0f} width-units (target ≤ {MAX_BULLET_UNITS}).", sidx)
                notes = notes_talk(slide.get("speaker_notes"))
                if notes and len(notes) < MIN_NOTES_CHARS:
                    _issue(warnings, "plan.notes_short", f"speaker_notes talk track is only {len(notes)} chars (< {MIN_NOTES_CHARS}).", sidx)
        else:
            if not title:
                _issue(errors, "plan.missing_title", "Slide title is empty.", sidx)
            else:
                units = text_units(title)
                if units > HARD_TITLE_UNITS:
                    _issue(errors, "plan.title_too_long", f"Title is {units:.0f} width-units (hard limit {HARD_TITLE_UNITS}).", sidx)
                elif units > MAX_TITLE_UNITS:
                    _issue(warnings, "plan.title_long", f"Title is {units:.0f} width-units (target ≤ {MAX_TITLE_UNITS}); prefer a shorter claim-style title.", sidx)

            claim = norm_text(slide.get("claim"))
            if content_role and not claim:
                _issue(errors, "plan.missing_claim", "Content slide needs a one-sentence claim (even if the title already states it).", sidx)
            if claim and text_units(claim) > MAX_CLAIM_UNITS:
                _issue(warnings, "plan.claim_long", f"Claim is {text_units(claim):.0f} width-units (target ≤ {MAX_CLAIM_UNITS}).", sidx)
            _cjk_concision_warnings(title, claim, str(plan.get("language") or ""), sidx, warnings)
            if content_role and title and GENERIC_TITLE_RE.match(title.strip()):
                _issue(
                    warnings,
                    "plan.title_generic",
                    f"Title '{truncate(title, 40)}' is a generic section label; state the takeaway of the slide (a claim-style title) instead.",
                    sidx,
                )

            bullets = slide.get("bullets") or []
            dropped = dropped_bullets(slide)
            if dropped:
                _issue(
                    warnings,
                    "plan.bullet_duplicate_removed",
                    f"{len(dropped)} bullet(s) repeat the title or claim and are dropped on the slide: "
                    + "; ".join(f"'{truncate(b.get('text', ''), 28)}'" for b in dropped[:3]),
                    sidx,
                )
            total_bullets += len(effective_bullets(slide))
            if len(bullets) > HARD_BULLETS:
                _issue(errors, "plan.too_many_bullets", f"{len(bullets)} bullets (hard limit {HARD_BULLETS}).", sidx)
            elif len(bullets) > MAX_BULLETS:
                _issue(warnings, "plan.many_bullets", f"{len(bullets)} bullets (target ≤ {MAX_BULLETS}).", sidx)
            for bi, b in enumerate(bullets):
                if not b.get("text"):
                    _issue(errors, "plan.empty_bullet", f"bullets[{bi}] has empty text.", sidx)
                    continue
                u = text_units(b["text"])
                if u > HARD_BULLET_UNITS:
                    _issue(errors, "plan.bullet_too_long", f"bullets[{bi}] is {u:.0f} width-units (hard limit {HARD_BULLET_UNITS}).", sidx)
                elif u > MAX_BULLET_UNITS:
                    _issue(warnings, "plan.bullet_long", f"bullets[{bi}] is {u:.0f} width-units (target ≤ {MAX_BULLET_UNITS}).", sidx)
                if b.get("level", 0) not in (0, 1):
                    _issue(warnings, "plan.bullet_level", f"bullets[{bi}] level={b.get('level')} not in 0/1; clamped.", sidx)
            eff_bullets = effective_bullets(slide)
            claim_shown = claim_visible(slide, plan)
            has_content = bool(eff_bullets) or claim_shown or bool(slide.get("callout")) or bool(slide.get("figure")) or bool(slide.get("table"))
            if content_role and not has_content:
                _issue(errors, "plan.empty_slide", "Content slide has no rendered bullet, claim, figure, table or callout.", sidx)
            if content_role and has_content and not slide.get("figure") and not slide.get("table") and not slide.get("callout"):
                n_text_bullets = len(eff_bullets) + (1 if claim_shown else 0)
                if n_text_bullets < 2:
                    _issue(
                        warnings,
                        "plan.thin_slide",
                        f"Only {n_text_bullets} rendered text line(s) and no visual: the slide will look empty. Add a second point, a callout or a figure/table.",
                        sidx,
                    )

            notes = notes_talk(slide.get("speaker_notes"))
            if not notes:
                _issue(errors, "plan.missing_notes", "speaker_notes is empty; every slide needs a short talk track.", sidx)
            elif len(notes) < MIN_NOTES_CHARS:
                _issue(warnings, "plan.notes_short", f"speaker_notes talk track is only {len(notes)} chars (< {MIN_NOTES_CHARS}); add what to say.", sidx)

        # ---- evidence integrity -------------------------------------------
        ids = slide_evidence_ids(slide)
        if not is_locked_keep and not has_source:
            if not ids:
                _issue(errors, "plan.missing_evidence", "No evidence ids cited on this slide (slide.evidence, bullets/callout/figure/table evidence).", sidx)
        if has_source and not is_locked_keep and not ids:
            modifies = any(k in provided for k in ("title", "claim", "bullets", "callout", "figure", "table")) or bool((edit or {}).get("ops"))
            if modifies:
                _issue(warnings, "plan.edit_slide_without_evidence", "Edited slide cites no evidence ids; content_map will flag its new content as evidence-unverified.", sidx)
        for eid in ids:
            if eid not in units_by_id:
                _issue(errors, "plan.unknown_evidence", f"Evidence id '{eid}' does not exist in evidence_index.json.", sidx, evidence_id=eid)
            else:
                unique_evidence.add(eid)
        total_evidence_refs += len(ids)

        # ---- figure / table ------------------------------------------------
        fig = slide.get("figure")
        if isinstance(fig, dict):
            fid = fig.get("id")
            if not fid:
                _issue(errors, "plan.figure_missing_id", "figure.id is missing.", sidx)
            elif fid not in figures_by_id:
                _issue(errors, "plan.unknown_figure", f"Figure id '{fid}' is not in figure_index.json (available: {', '.join(list(figures_by_id)[:12]) or 'none'}).", sidx)
            else:
                finfo = figures_by_id[fid]
                figure_ids_used.append(fid)
                if not finfo.get("file") or not Path(finfo["file"]).is_file():
                    _issue(errors, "plan.figure_file_missing", f"Figure {fid} has no extracted image file (method={finfo.get('method')}); use its caption as evidence or another figure.", sidx)
                if not fig.get("caption"):
                    _issue(warnings, "plan.figure_caption_missing", f"Figure {fid} has no caption text; add a concise caption with the source label ({finfo.get('label')}).", sidx)
                if fig.get("placement") not in {"left", "right", "top", "bottom", "full", "auto"}:
                    _issue(warnings, "plan.figure_placement", f"figure.placement='{fig.get('placement')}' not recognised; using 'right'.", sidx)
        tab = slide.get("table")
        if isinstance(tab, dict):
            tid = tab.get("id")
            rows = tab.get("rows")
            if tid:
                if tid in data_tables_by_id:
                    dt = data_tables_by_id[tid]
                    table_ids_used.append(tid)
                    max_rows = int(tab.get("max_rows") or 7)
                    if dt.get("n_rows", 0) > max_rows:
                        _issue(warnings, "plan.table_truncated", f"Data table {tid} has {dt['n_rows']} data rows; slide will show the first {max_rows} (recorded as an exception).", sidx)
                    if not tab.get("caption"):
                        _issue(warnings, "plan.table_caption_missing", f"Table {tid} has no caption.", sidx)
                elif tid in tables_by_id:
                    tinfo = tables_by_id[tid]
                    table_ids_used.append(tid)
                    if not rows and not tinfo.get("rows"):
                        _issue(errors, "plan.table_not_structured", f"PDF table {tid} has no structured rows; cite it as a figure crop or provide inline table.rows with exact values from evidence.", sidx)
                else:
                    _issue(errors, "plan.unknown_table", f"Table id '{tid}' is not a known data table or PDF table.", sidx)
                if not rows and not tab.get("evidence"):
                    _issue(warnings, "plan.table_no_evidence", f"Table {tid} has no evidence ids; cite the table's evidence unit.", sidx)
            elif rows:
                # Inline native tables are real tables too; give them a deterministic
                # identity for metrics even though they have no FIG/DATA asset id.
                table_ids_used.append(f"inline-slide-{sidx}")
                if not tab.get("evidence"):
                    _issue(errors, "plan.inline_table_no_evidence", "Inline table rows require evidence ids so cells can be audited.", sidx)
            else:
                _issue(errors, "plan.table_empty", "table requires either id (data_ref) or rows.", sidx)

        # ---- layout --------------------------------------------------------
        layout = slide.get("layout")
        if layout not in (None, "auto", "") and template_profile:
            key = str(layout).strip()
            if key.lower() not in layout_index_map and key not in layout_index_map:
                _issue(warnings, "plan.unknown_layout", f"layout '{layout}' not found in template; using auto selection (available: {', '.join(layout_names[:10])}).", sidx)
            else:
                slide["layout"] = layout_names[layout_index_map[key.lower()]] if key.lower() in layout_index_map else layout_names[layout_index_map[key]]

        # ---- edit ops ------------------------------------------------------
        if edit and isinstance(edit.get("ops"), list):
            for oi, op in enumerate(edit["ops"]):
                if not isinstance(op, dict) or not op.get("op"):
                    _issue(errors, "plan.bad_edit_op", f"edit.ops[{oi}] must be an object with an 'op' field.", sidx)
                    continue
                name = str(op.get("op")).lower()
                if name not in {"replace_text", "set_title", "set_bullets", "set_notes", "delete_shape", "set_callout", "replace_picture"}:
                    _issue(warnings, "plan.unsupported_edit_op", f"edit.ops[{oi}].op='{name}' is not supported by the builder; it will be recorded as skipped.", sidx)
                if name == "replace_text" and (op.get("find") is None or op.get("replace") is None):
                    _issue(errors, "plan.bad_replace_op", f"edit.ops[{oi}] replace_text requires 'find' and 'replace'.", sidx)
                if name == "delete_shape" and not (op.get("name") or op.get("shape")):
                    _issue(errors, "plan.bad_delete_op", f"edit.ops[{oi}] delete_shape requires 'name'.", sidx)

        # ---- numeric audit -------------------------------------------------
        # Native table cells are audited too: data-table cells come from the
        # indexed source rows, inline cells must match the cited evidence.
        audit_slide = slide
        table_source_texts: list[str] = []
        tab = slide.get("table")
        if isinstance(tab, dict):
            tid = tab.get("id")
            src = None
            if not tab.get("rows") and tid:
                if tid in data_tables_by_id:
                    src = data_tables_by_id[tid]
                elif tid in tables_by_id:
                    src = tables_by_id[tid]
            if src and src.get("rows"):
                max_rows = int(tab.get("max_rows") or 7)
                audit_slide = dict(slide)
                audit_slide["table"] = dict(tab, rows=list(src["rows"])[:max_rows])
                table_source_texts = [
                    " ".join(str(c) for c in r) if isinstance(r, (list, tuple)) else str(r)
                    for r in src["rows"]
                ]
        ops_fields: list[tuple[str, str]] = []
        if isinstance((edit or {}).get("ops"), list):
            for oi, op in enumerate(edit["ops"]):
                if not isinstance(op, dict):
                    continue
                name = str(op.get("op")).lower()
                if name in {"replace_text", "set_title"} and op.get("replace") is not None:
                    ops_fields.append((f"edit.ops[{oi}].replace", norm_text(op.get("replace"))))
                elif name == "set_title" and op.get("text") is not None:
                    ops_fields.append((f"edit.ops[{oi}].text", norm_text(op.get("text"))))
                elif name == "set_callout" and op.get("text") is not None:
                    ops_fields.append((f"edit.ops[{oi}].text", norm_text(op.get("text"))))
                elif name == "set_bullets" and isinstance(op.get("bullets"), list):
                    for bi, b in enumerate(op["bullets"]):
                        txt = b.get("text") if isinstance(b, dict) else b
                        if txt:
                            ops_fields.append((f"edit.ops[{oi}].bullets[{bi}]", norm_text(txt)))
        audit = numeric_audit_slide(
            audit_slide,
            plan,
            units_by_id,
            global_keys,
            global_text,
            table_source_texts=table_source_texts,
            extra_fields=ops_fields,
        )
        audit_slides.append(audit)
        for key in totals:
            totals[key] += audit.get(key, 0) if key != "unmatched" else 0
        totals["unmatched"] += len(audit["unmatched"])
        for miss in audit["unmatched"]:
            _issue(
                errors,
                "plan.unmatched_number",
                f"Number '{miss['token']}' in {miss['field']} is not present in the cited evidence ({', '.join(ids) or 'none'}). Quote it exactly, cite the right evidence id, or declare it under derived_numbers/number_exemptions with a reason.",
                sidx,
                token=miss["token"],
                field=miss["field"],
            )

        # ---- visible text filter ------------------------------------------
        for field, text in visible_texts(slide, plan):
            for pattern, why in INTERNAL_LEAK_PATTERNS:
                m = pattern.search(text)
                if m:
                    code = "plan.internal_leak" if "leaked" in why or "placeholder" in why or "model" in why else "plan.editorial_label"
                    target = errors if code == "plan.internal_leak" else warnings
                    _issue(target, code, f"{why}: '{m.group(0)}' in {field}.", sidx, field=field)

    # ---- cross-slide checks ------------------------------------------------
    if mode in {"edit", "adapt"} and starting_slide_count:
        if unreferenced and not plan.get("drop_unreferenced"):
            pass  # already reflected in effective count
        # every workorder instruction should be mapped
    instr = brief.get("workorder", {}).get("interpreted", {}).get("slide_instructions", [])
    if instr:
        mapped = {}
        for cr in plan.get("change_requests") or []:
            if isinstance(cr, dict):
                iid = cr.get("instruction_id", cr.get("index"))
                if iid is not None:
                    mapped[int(iid)] = cr
        for item in instr:
            iid = int(item.get("index", 0))
            if iid not in mapped:
                _issue(warnings, "plan.instruction_unmapped", f"Workorder instruction #{iid} ({truncate(item.get('instruction', ''), 80)}) is not listed in change_requests.")
            else:
                status = str(mapped[iid].get("status", "")).lower()
                if status not in {"applied", "partial", "not_applicable"}:
                    _issue(warnings, "plan.instruction_bad_status", f"change_requests[{iid}].status='{mapped[iid].get('status')}' should be applied/partial/not_applicable.")
                if status in {"partial", "not_applicable"} and not mapped[iid].get("note"):
                    _issue(warnings, "plan.instruction_no_note", f"change_requests[{iid}] is {status} without a note explaining why.")

    # ---- language sanity ---------------------------------------------------
    lang = str(plan.get("language") or "").lower()
    cjk_slides = 0
    content_slides = 0
    for slide in slides:
        texts = " ".join(t for _, t in visible_texts(slide, plan))
        if len(texts) > 20:
            content_slides += 1
            if cjk_ratio(texts) > 0.25:
                cjk_slides += 1
    if content_slides:
        if lang.startswith("zh") and cjk_slides / content_slides < 0.4:
            _issue(warnings, "plan.language_mismatch", f"language=zh but only {cjk_slides}/{content_slides} content slides are predominantly Chinese.")
        if lang.startswith("en") and cjk_slides / content_slides > 0.5:
            _issue(warnings, "plan.language_mismatch", f"language=en but {cjk_slides}/{content_slides} content slides are predominantly Chinese.")

    # ---- optional story contract -------------------------------------------
    active_slides = [s for s in slides if not (isinstance(s.get("edit"), dict) and str(s["edit"].get("action")) == "remove")]
    story = plan.get("story") if isinstance(plan.get("story"), dict) else {}
    story_report: dict[str, Any] = {"provided": bool(story), "missing_fields": [], "key_evidence_missing": [], "role_issues": []}
    if story:
        missing = [k for k in ("question", "main_claim", "boundary") if not str(story.get(k) or "").strip()]
        if not story.get("key_evidence"):
            missing.append("key_evidence")
        story_report["missing_fields"] = missing
        for key in missing:
            _issue(warnings, "plan.story_field_missing", f"story.{key} is empty; state the question, main claim, key exhibits and evidence boundary before allocating slides.")
        anchor_by_slide = []
        for s in active_slides:
            anchors = [s.get("source_anchor") or ""]
            for key in ("figure", "table"):
                item = s.get(key)
                if isinstance(item, dict):
                    anchors.extend([item.get("id") or "", item.get("caption") or ""])
            anchor_by_slide.append((int(s.get("index") or 0), [_story_anchor_key(a) for a in anchors if _story_anchor_key(a)]))
        key_items = story.get("key_evidence") or []
        if not isinstance(key_items, list):
            key_items = [key_items]
        for raw in key_items:
            if isinstance(raw, dict):
                label = raw.get("label") or raw.get("source") or raw.get("id") or raw.get("text")
            else:
                label = raw
            target = _story_anchor_key(label)
            found_on = [idx for idx, anchors in anchor_by_slide if target and any(target in a or (len(a) >= 4 and a in target) for a in anchors)]
            if not found_on:
                story_report["key_evidence_missing"].append(str(label or ""))
                _issue(warnings, "plan.story_key_evidence_missing", f"story.key_evidence item '{truncate(str(label or ''), 80)}' is not identifiable in a slide source_anchor, figure/table id or caption; put the exhibit on a slide and anchor it.")
        roles_present = {str(s.get("role")) for s in active_slides}
        if story.get("main_claim") and not roles_present.intersection({"conclusion", "closing", "discussion"}):
            story_report["role_issues"].append("main_claim_unanswered")
            _issue(warnings, "plan.story_main_claim_unanswered", "story.main_claim is present but no conclusion/discussion/closing role answers it.")
        if story.get("boundary") and not roles_present.intersection({"limitation", "discussion", "conclusion"}):
            story_report["role_issues"].append("boundary_no_section")
            _issue(warnings, "plan.story_boundary_no_section", "story.boundary is present but no limitation/discussion/conclusion role carries it.")

    # ---- presentation time budget ------------------------------------------
    time_budget = plan.get("time_budget_sec") or brief.get("time_budget_sec")
    timed = active_slides
    allocated_time = 0
    untimed_slides: list[int] = []
    for s in timed:
        value = s.get("time_sec")
        if value is None:
            untimed_slides.append(int(s.get("index") or 0))
            continue
        try:
            allocated_time += max(0, int(value))
        except Exception:
            untimed_slides.append(int(s.get("index") or 0))
    if time_budget:
        budget = int(time_budget)
        if allocated_time > budget:
            _issue(warnings, "plan.time_budget_exceeded", f"Slide times sum to {allocated_time}s, exceeding the presentation budget {budget}s by {allocated_time - budget}s; shorten the talk or rebalance time toward the main results.")
        if untimed_slides:
            _issue(warnings, "plan.time_budget_unallocated", f"Presentation budget is {budget}s but slide(s) {untimed_slides} have no `time_sec`; allocate the full talk, including transitions and Q&A if required.")

    stats = {
        "slides": len(slides),
        "effective_slide_count": effective_count,
        "unreferenced_starting_slides": unreferenced,
        "roles": {r: role_names.count(r) for r in sorted(set(role_names))},
        "bullets": total_bullets,
        "evidence_refs": total_evidence_refs,
        "unique_evidence": len(unique_evidence),
        "figures_used": len(set(figure_ids_used)),
        "tables_used": len(set(table_ids_used)),
        "time_budget_sec": int(time_budget) if time_budget else None,
        "allocated_time_sec": allocated_time,
        "untimed_slides": untimed_slides,
        "story": story_report,
        "numeric": {
            "checked": totals["checked"],
            "matched": totals["matched"],
            "exempt": totals["exempt"],
            "years_exempt": totals["years_exempt"],
            "derived": totals["derived"],
            "unmatched": totals["unmatched"],
            "match_rate": round(totals["matched"] / max(1, totals["checked"] - totals["exempt"] - totals["years_exempt"] - totals["derived"]), 3),
            "per_slide": audit_slides,
        },
    }
    return _validation_report(plan, errors, warnings, stats)


def _validation_report(plan: dict[str, Any], errors: list[dict], warnings: list[dict], stats: dict[str, Any]) -> dict[str, Any]:
    return {
        "schema": "plan-validation/v1",
        "generated_at": now_iso(),
        "ok": not errors,
        "errors": errors,
        "warnings": warnings,
        "stats": stats,
        "plan_summary": {
            "case_id": plan.get("case_id"),
            "mode": plan.get("mode"),
            "slides": len(plan.get("slides") or []),
            "requested_slide_count": plan.get("requested_slide_count"),
            "roles": [s.get("role") for s in (plan.get("slides") or [])],
        },
    }


def format_validation(report: dict[str, Any], max_items: int = 40) -> str:
    lines = []
    status = "OK" if report.get("ok") else "ERRORS"
    lines.append(f"validate-plan: {status} — {len(report.get('errors', []))} errors, {len(report.get('warnings', []))} warnings")
    st = report.get("stats", {})
    if st:
        num = st.get("numeric", {})
        lines.append(
            f"slides={st.get('slides')} effective={st.get('effective_slide_count')} bullets={st.get('bullets')} "
            f"evidence_refs={st.get('evidence_refs')} unique_evidence={st.get('unique_evidence')} figures={st.get('figures_used')} tables={st.get('tables_used')}"
        )
        lines.append(
            f"numeric audit: checked={num.get('checked')} matched={num.get('matched')} exempt={num.get('exempt')} years={num.get('years_exempt')} derived={num.get('derived')} unmatched={num.get('unmatched')} match_rate={num.get('match_rate')}"
        )
        lines.append(f"roles: {st.get('roles')}")
    for item in report.get("errors", [])[:max_items]:
        lines.append(f"  ERROR [{item.get('code')}] slide {item.get('slide', '-')}: {item.get('message')}")
    if len(report.get("errors", [])) > max_items:
        lines.append(f"  … and {len(report['errors']) - max_items} more errors")
    for item in report.get("warnings", [])[:max_items]:
        lines.append(f"  WARN  [{item.get('code')}] slide {item.get('slide', '-')}: {item.get('message')}")
    if len(report.get("warnings", [])) > max_items:
        lines.append(f"  … and {len(report['warnings']) - max_items} more warnings")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Plan skeleton (for the agent to fill)
# ---------------------------------------------------------------------------

def suggest_roles(n: int, has_starting_deck: bool = False) -> list[str]:
    if has_starting_deck:
        return ["content"] * n
    if n <= 5:
        base = ["cover", "background", "method"]
        results = max(1, n - 4)
        return (base + ["result"] * results + ["conclusion"])[:n]
    if n == 6:
        return ["cover", "background", "method", "result", "conclusion", "closing"]
    if n == 7:
        return ["cover", "agenda", "background", "method", "result", "conclusion", "closing"]
    results = max(1, n - 8)
    return ["cover", "agenda", "background", "gap", "method"] + ["result"] * results + ["limitation", "conclusion", "closing"]


def build_plan_template(brief: dict[str, Any], evidence_index: dict[str, Any], figure_index: dict[str, Any], template_profile: dict[str, Any] | None) -> dict[str, Any]:
    n = brief.get("requested_slide_count")
    mode = brief.get("mode") or "build"
    starting_profile = {}
    if mode in {"edit", "adapt"}:
        starting_profile = brief.get("starting_deck") or {}
        if not n:
            n = starting_profile.get("slide_count") or 8
    if not n:
        n_fig = figure_index.get("stats", {}).get("figures", 0) if isinstance(figure_index.get("stats"), dict) else len(figure_index.get("figures", []))
        n = max(8, min(14, 8 + min(4, n_fig)))
    n = int(n)
    roles = suggest_roles(n, mode in {"edit", "adapt"})
    slides: list[dict[str, Any]] = []
    for i, role in enumerate(roles, start=1):
        if mode in {"edit", "adapt"}:
            # Sparse-by-construction skeleton: only fields the author adds become
            # explicit edits, so filling a title never clears bullets/notes/figure.
            slot: dict[str, Any] = {
                "index": i,
                "role": role,
                "edit": {
                    "source_slide": i if i <= int((brief.get("starting_deck") or {}).get("slide_count") or n) else None,
                    "action": "keep",
                    "ops": [],
                    "reason": "",
                },
            }
            slides.append(slot)
            continue
        slot = {
            "index": i,
            "role": role,
            "layout": "auto",
            "title": "",
            "subtitle": None,
            "claim": "",
            "show_claim": None,
            "bullets": [],
            "callout": None,
            "figure": None,
            "table": None,
            "speaker_notes": "",
            "evidence": [],
            "source_anchor": "",
        }
        slides.append(slot)
    wo = brief.get("workorder", {}).get("interpreted", {})
    template = {
        "schema": "slide-plan/v1",
        "case_id": brief.get("case_id"),
        "mode": mode,
        "language": brief.get("language") or "zh",
        "audience": brief.get("audience"),
        "title": brief.get("title") or "",
        "subtitle": brief.get("subtitle") or "",
        "deck_meta": {"authors": "", "affiliation": "", "venue": "", "date": "", "footer": brief.get("footer") or "", "short_title": ""},
        "footer": {"enabled": True, "text": brief.get("footer") or "", "page_numbers": True, "format": "{n}", "show_total": False},
        "requested_slide_count": brief.get("requested_slide_count"),
        "slide_count_policy": _count_policy(brief),
        "template": (brief.get("template") or {}).get("path"),
        "starting_deck": (brief.get("starting_deck") or {}).get("path"),
        "drop_unreferenced": False,
        "preserve_unmentioned": True,
        "locked_slides": wo.get("locked_slides") or [],
        "number_exemptions": [],
        "derived_numbers": [],
        "slides": slides,
        "change_requests": [
            {
                "instruction_id": item.get("index"),
                "instruction": item.get("instruction"),
                "slides": item.get("slides") or [],
                "status": "applied" if item.get("instruction") else "not_applicable",
                "how": "",
                "note": "",
            }
            for item in wo.get("slide_instructions", [])
        ],
        "change_records": [],
        "uncertainty": [],
        "_guide": [
            "Fill every slide with a claim-style title, one-sentence claim, <=4 bullets (<=60 width-units each), a talk track and the evidence ids you relied on.",
            "Every number shown on a slide must be present in the cited evidence text (validate-plan checks this). Put derived numbers in derived_numbers with formula + evidence.",
            "Use figure ids from work/figure_index.json and data table ids from work/figure_index.json; keep captions tied to the source label (e.g. 'Fig. 2 | ...').",
            "In edit/adapt mode keep edit.source_slide, set only fields you change; locked slides must keep action='keep' and untouched fields.",
            "Map each workorder instruction in change_requests (applied/partial/not_applicable + note).",
            "Run: slideskill.py validate-plan --plan work/slide_plan.json",
        ],
    }
    return template


# ---------------------------------------------------------------------------
# Auto-plan (deterministic extractive baseline)
# ---------------------------------------------------------------------------

SENTENCE_SPLIT_RE = re.compile(r"(?<=[。！？；])\s*|(?<=[.!?;])\s+")


def _split_sentences(text: str) -> list[str]:
    parts = [norm_text(p) for p in SENTENCE_SPLIT_RE.split(text or "") if norm_text(p)]
    out: list[str] = []
    for p in parts:
        if len(p) > 240:
            for sub in re.split(r"(?<=[，,、])\s*", p):
                if norm_text(sub):
                    out.append(norm_text(sub))
        else:
            out.append(p)
    return out


def _strip_leading_label(caption: str, label: str) -> str:
    """'Fig. 1. Accuracy …' + 'Fig. 1' → 'Accuracy …' (avoid duplicated labels)."""
    cap = norm_text(caption)
    lab = norm_text(label)
    if not cap:
        return ""
    if lab and cap.lower().startswith(lab.lower()):
        cap = cap[len(lab):]
    cap = re.sub(r"^[\s.:：|｜\-–—]+", "", cap)
    return cap.strip()


def _shorten_to_units(text: str, limit: float) -> str:
    text = norm_text(text)
    if text_units(text) <= limit:
        return text
    sentences = _split_sentences(text)
    chosen = ""
    for s in sentences:
        candidate = (chosen + " " + s).strip()
        if text_units(candidate) <= limit:
            chosen = candidate
        else:
            break
    if chosen:
        return chosen
    # hard trim on clause boundaries
    clauses = [c for c in re.split(r"(?<=[，,、：:])\s*", text) if c]
    acc = ""
    for c in clauses:
        if text_units((acc + c).strip()) <= limit:
            acc = (acc + c).strip()
        else:
            break
    if acc:
        return acc
    return truncate(text, max(12, int(limit)), ellipsis="…")


def _sentences_with_numbers(units: list[dict[str, Any]], limit: int = 3) -> list[tuple[str, dict[str, Any]]]:
    results: list[tuple[str, dict[str, Any]]] = []
    for unit in units:
        for sent in _split_sentences(unit.get("text", "")):
            if extract_numbers(sent) and 18 <= len(sent) <= 260:
                results.append((sent, unit))
                if len(results) >= limit:
                    return results
    # fallback: any sentence
    for unit in units:
        for sent in _split_sentences(unit.get("text", "")):
            if 18 <= len(sent) <= 260:
                results.append((sent, unit))
                if len(results) >= limit:
                    return results
    return results[:limit]


def _units_in_sections(units: list[dict[str, Any]], keyword_re: str, exclude_kinds=("reference", "heading", "caption", "metadata")) -> list[dict[str, Any]]:
    pattern = re.compile(keyword_re, re.IGNORECASE)
    hits = [u for u in units if u.get("kind") not in exclude_kinds and pattern.search(u.get("section", "") or "")]
    if hits:
        return hits
    return [u for u in units if u.get("kind") not in exclude_kinds and pattern.search(u.get("text", "") or "")]


def auto_plan(
    brief: dict[str, Any],
    evidence_index: dict[str, Any],
    figure_index: dict[str, Any],
    template_profile: dict[str, Any] | None = None,
    starting_profile: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Deterministic extractive baseline plan.

    It is intentionally conservative: every numeric bullet is a verbatim source
    sentence, so the numeric audit passes without human intervention. Quality is
    a baseline, not a polished narrative — the agent is expected to improve it.
    """
    mode = brief.get("mode") or "build"
    units = [u for u in evidence_index.get("units", []) if u.get("kind") != "reference"]
    units_by_id = index_units_by_id(evidence_index)
    metadata_unit = units_by_id.get("E-META-01")
    figures = [f for f in figure_index.get("figures", []) if f.get("label") and f.get("file")]
    data_tables = figure_index.get("data_tables", [])
    pdf_tables = [t for t in figure_index.get("tables", []) if t.get("structured")]

    if mode in {"edit", "adapt"}:
        return _auto_plan_edit(brief, evidence_index, figure_index, starting_profile)

    n = brief.get("requested_slide_count")
    if not n:
        n = max(8, min(14, 9 + min(4, len(figures))))
    n = int(n)
    roles = suggest_roles(n, False)
    language = brief.get("language") or "zh"
    zh = str(language).lower().startswith("zh")

    def txt(z: str, e: str) -> str:
        return z if zh else e

    # title / metadata
    deck_title = brief.get("title")
    if not deck_title:
        meta_units = [u for u in units if u.get("kind") in {"heading", "paragraph"} and u.get("page") in (1, None)]
        deck_title = truncate(meta_units[0]["text"], 70) if meta_units else f"Case {brief.get('case_id')}"
    material = brief.get("material", {}).get("raw") or {}
    case = brief.get("case", {}).get("raw") or {}
    authors = ""
    venue = ""
    year = ""
    if isinstance(material, dict):
        raw_authors = material.get("authors") or material.get("author") or ""
        if isinstance(raw_authors, (list, tuple)):
            raw_authors = ", ".join(str(a) for a in raw_authors if str(a).strip())
        authors = str(raw_authors)
        venue = str(material.get("venue") or material.get("journal") or material.get("conference") or "")
        year = str(material.get("year") or material.get("date") or "")
    if isinstance(case, dict):
        c_authors = case.get("authors") or case.get("author") or ""
        if isinstance(c_authors, (list, tuple)):
            c_authors = ", ".join(str(a) for a in c_authors if str(a).strip())
        authors = authors or str(c_authors)
        venue = venue or str(case.get("venue") or case.get("journal") or "")
        year = year or str(case.get("year") or case.get("date") or "")
    meta_ids = ["E-META-01"] if metadata_unit else []
    first_heading = next((u for u in units if u.get("kind") == "heading" and len(u["text"]) <= 80), None)
    cover_evidence = meta_ids or ([first_heading["id"]] if first_heading else [units[0]["id"]] if units else [])

    headings = [u for u in units if u.get("kind") == "heading" and len(u["text"]) <= 90]
    section_titles = []
    for h in headings:
        t = re.sub(r"^\s*\d+(?:\.\d+)*[.、]?\s*", "", h["text"]).strip()
        if t and t.lower() not in {"abstract", "summary", "references", "acknowledgements", "acknowledgments", "致谢", "参考文献"} and t not in section_titles:
            section_titles.append(t)
    if not section_titles:
        section_titles = [txt("研究背景", "Background"), txt("方法", "Method"), txt("结果", "Results")]

    # candidate pools (short-sentence notes/CJK paragraphs fall back to a lower length bar)
    paras = [u for u in units if u.get("kind") in {"paragraph", "abstract", "list"} and len(u.get("text", "")) >= 60]
    if len(paras) < 5:
        paras = [u for u in units if u.get("kind") not in {"heading", "caption", "reference", "metadata", "meta"} and len(u.get("text", "")) >= 20]
    intro_units = _units_in_sections(paras, r"introduction|background|摘要|引言|背景|overview")
    gap_units = _units_in_sections(paras, r"(however|but|yet|lack|remain|limitation|gap|few|challenge|尚未|不足|然而|缺乏|挑战|空白)") or paras[:4]
    method_units = _units_in_sections(paras, r"method|approach|framework|model|we propose|we develop|方法|模型|框架|流程")
    result_units = _units_in_sections(paras, r"result|finding|experiment|evaluation|performance|robust|cost|ablat|accuracy|结果|实验|评估|发现|鲁棒|成本|消融|准确") or paras
    limit_units = _units_in_sections(paras, r"(limit|caveat|future|remain|only|not|局限|不足|展望|未来)") or paras[-3:]
    concl_units = _units_in_sections(paras, r"conclusion|summary|outlook|结论|总结|展望") or result_units[-2:] or paras[-2:]
    if not _units_in_sections(paras, r"conclusion|summary|outlook|结论|总结|展望"):
        # short conclusion paragraphs are filtered out of `paras`; look them up again with a lower length bar
        loose_paras = [u for u in units if u.get("kind") not in {"heading", "caption", "reference", "meta"} and len(u.get("text", "")) >= 24]
        loose_concl = _units_in_sections(loose_paras, r"conclusion|summary|outlook|结论|总结|展望")
        if loose_concl:
            concl_units = loose_concl

    # figure/table inventory for result slides
    assets: list[dict[str, Any]] = []
    for f in figures:
        assets.append({"type": "figure", "id": f["id"], "label": f.get("label"), "caption": f.get("caption", ""), "evidence": f.get("caption_evidence_id"), "page": f.get("page")})
    for t in data_tables:
        assets.append({"type": "data_table", "id": t["id"], "label": t.get("name"), "caption": f"{t.get('name')} ({t.get('n_rows')} rows)", "evidence": None, "page": None})
    if not assets:
        for t in pdf_tables:
            assets.append({"type": "pdf_table", "id": t["id"], "label": t.get("label"), "caption": t.get("caption", ""), "evidence": t.get("caption_evidence_id"), "page": t.get("page")})
    if len(assets) >= 2 and roles.count("result") == 1 and "gap" in roles:
        # two real assets (e.g. a figure and a data table) deserve two result slides
        roles[roles.index("gap")] = "result"

    def assign_text_slide(
        slide: dict[str, Any],
        bullets: list[dict[str, Any]],
        fallback_title: str,
        fallback_claim: str,
        extra_pool: list[dict[str, Any]] | None = None,
    ) -> None:
        """Claim-style title from the first fresh sentence, claim band from the next, rest as bullets.

        When every bullet was consumed by the title and the claim (common with short Chinese
        paragraphs), up to two more sentences are pulled from ``extra_pool`` so the body is not
        left empty.
        """
        if not bullets:
            slide["title"] = fallback_title
            slide["claim"] = fallback_claim
            slide["bullets"] = []
            return
        taken = {compact_text(s.get("title") or "") for s in slides if s.get("title")}

        def _is_taken(txt: str) -> bool:
            ct = compact_text(txt)
            if not ct:
                return False
            if ct in used_texts:
                return True
            for t in taken:
                if ct == t or ct.startswith(t[:24]) or t.startswith(ct[:24]):
                    return True
            return False

        title_src = next((b for b in bullets if not _is_taken(b.get("text") or "")), bullets[0])
        rest = [b for b in bullets if b is not title_src]
        claim_src = next((b for b in rest if not _is_taken(b.get("text") or "")), rest[0] if rest else None)
        title = _shorten_to_units(title_src["text"], 46) or fallback_title
        claim = _shorten_to_units(claim_src["text"], MAX_CLAIM_UNITS) if claim_src else ""
        if not claim or compact_text(claim) == compact_text(title):
            # only one fresh sentence: use the section label as title and keep the sentence as the claim
            claim = _shorten_to_units(title_src["text"], MAX_CLAIM_UNITS) or fallback_claim
            title = fallback_title
        slide["title"] = title
        slide["claim"] = claim
        rest = [b for b in bullets if b is not title_src and b is not claim_src]
        if not rest and extra_pool:
            seen = {compact_text(title), compact_text(claim or title)}
            for u in extra_pool:
                for sent in _split_sentences(u.get("text", "")):
                    ss = _shorten_to_units(sent, MAX_BULLET_UNITS - 2)
                    key = compact_text(ss)
                    if text_units(ss) < 6 or key in seen or key.startswith(compact_text(title)[:18]):
                        continue
                    rest.append({"text": ss, "level": 0, "evidence": [u["id"]]})
                    seen.add(key)
                    if len(rest) >= 2:
                        break
                if len(rest) >= 2:
                    break
        slide["bullets"] = rest if rest else []
        for b in slide.get("bullets") or []:
            used_texts.add(compact_text(b.get("text") or ""))
        used_texts.add(compact_text(slide.get("title") or ""))
        used_texts.add(compact_text(slide.get("claim") or ""))

    slides: list[dict[str, Any]] = []
    used_evidence: set[str] = set()
    used_texts: set[str] = set()
    asset_cursor = 0

    def pick_bullets(pool: list[dict[str, Any]], k: int = 3, prefer_numbers: bool = True, exclude_ids: set[str] | None = None) -> list[dict[str, Any]]:
        items: list[dict[str, Any]] = []
        exclude_ids = exclude_ids or set()
        ordered = list(pool)
        if prefer_numbers:
            ordered.sort(key=lambda u: (-len(u.get("numbers", [])), u.get("page") or 0))
        for unit in ordered:
            if unit["id"] in exclude_ids:
                continue
            sents = _split_sentences(unit.get("text", ""))
            if prefer_numbers:
                sents.sort(key=lambda s: -len(extract_numbers(s)))
            for sent in sents:
                if len(sent) < 12:
                    continue
                bullet = _shorten_to_units(sent, MAX_BULLET_UNITS - 2)
                if text_units(bullet) < 6:
                    continue
                ck = compact_text(bullet)
                if ck in used_texts or any(compact_text(b["text"]) == ck for b in items):
                    continue
                items.append({"text": bullet, "level": 0, "evidence": [unit["id"]]})
                if len(items) >= k:
                    break
            if len(items) >= k:
                break
        return items

    for role in roles:
        slide: dict[str, Any] = {
            "role": role,
            "layout": "auto",
            "title": "",
            "claim": "",
            "bullets": [],
            "callout": None,
            "figure": None,
            "table": None,
            "speaker_notes": "",
            "evidence": [],
            "source_anchor": "",
            "show_claim": None,
        }
        if role == "cover":
            slide["title"] = _shorten_to_units(deck_title, 44)
            meta_lines = []
            if authors:
                meta_lines.append(truncate(authors, 60))
            if venue or year:
                meta_lines.append(truncate(" · ".join(x for x in [venue, year] if x), 60))
            slide["subtitle"] = truncate(" · ".join(x for x in [venue, year] if x), 60) if (venue or year) else txt("学术汇报", "Academic report")
            slide["meta_lines"] = meta_lines
            slide["claim"] = ""
            slide["evidence"] = cover_evidence
            slide["speaker_notes"] = txt(f"开场：介绍题目“{truncate(deck_title, 40)}”及汇报主线（背景—问题—方法—结果—结论）。", f"Opening: introduce '{truncate(deck_title, 40)}' and the storyline (background, question, method, results, conclusion).")
            slide["source_anchor"] = "title/metadata"
            slide["_role_hint"] = "cover"
        elif role == "agenda":
            bullets = []
            for t in section_titles[:4]:
                bullet = _shorten_to_units(t, 40)
                bullet_unit = next((h for h in headings if t in h["text"]), None)
                bullets.append({"text": bullet, "level": 0, "evidence": [bullet_unit["id"]] if bullet_unit else cover_evidence})
            slide["title"] = txt("汇报结构", "Overview")
            slide["claim"] = txt("按“背景—问题—方法—结果—结论”展开", "Structured as background, gap, method, results, conclusion")
            slide["bullets"] = bullets or [{"text": txt("背景 → 方法 → 结果 → 结论", "Background → Method → Results → Conclusion"), "level": 0, "evidence": cover_evidence}]
            slide["evidence"] = [e for b in slide["bullets"] for e in b["evidence"]] or cover_evidence
            slide["speaker_notes"] = txt("说明各部分的顺序与时间分配，帮助听众建立预期。", "Walk through the order of the talk and expected timing.")
        elif role in {"background", "gap", "question", "objective"}:
            pool = gap_units if role in {"gap", "question"} else intro_units
            bullets = pick_bullets(pool, 4)
            if not bullets:
                bullets = pick_bullets(paras[:6], 4)
            assign_text_slide(
                slide,
                bullets,
                {
                    "background": txt("研究背景", "Background"),
                    "gap": txt("研究空白与问题", "Gap & question"),
                    "question": txt("核心研究问题", "Research question"),
                    "objective": txt("研究目标", "Objective"),
                }[role],
                txt("交代研究背景与问题", "Set up background and question"),
                extra_pool=pool,
            )
            slide["evidence"] = [e for b in bullets for e in b["evidence"]] or cover_evidence
            slide["speaker_notes"] = txt("先用背景信息建立语境，再点明已有工作的不足和本页要回答的问题。", "Set context, then state the shortcoming of prior work and the question this deck answers.")
        elif role == "method":
            bullets = pick_bullets(method_units if method_units else paras, 4, prefer_numbers=False)
            if not bullets:
                bullets = pick_bullets(paras[:8], 4, prefer_numbers=False)
            assign_text_slide(slide, bullets, txt("方法概览", "Method overview"), txt("方法步骤与数据", "Method and data"), extra_pool=(method_units or paras))
            slide["evidence"] = [e for b in bullets for e in b["evidence"]] or cover_evidence
            slide["speaker_notes"] = txt("按“输入—处理—输出”讲清方法的关键步骤，避免展开实现细节。", "Explain input, processing and output of the method without implementation details.")
        elif role in {"result", "figure", "table"}:
            asset = assets[asset_cursor] if asset_cursor < len(assets) else None
            if asset:
                asset_cursor += 1
                label = asset.get("label") or ""
                raw_caption = norm_text(asset.get("caption", ""))
                cap_body = _strip_leading_label(raw_caption, label) if raw_caption else ""
                cap = _shorten_to_units(raw_caption or cap_body, 70)
                if asset["type"] == "figure" and label:
                    slide["figure"] = {
                        "id": asset["id"],
                        "caption": cap if cap else label,
                        "placement": "right",
                        "source_note": f"p.{asset['page']}" if asset.get("page") else "",
                        "evidence": [asset["evidence"]] if asset.get("evidence") else [],
                    }
                elif asset["type"] == "data_table":
                    slide["table"] = {"id": asset["id"], "caption": cap or label, "max_rows": 7, "evidence": []}
                elif asset["type"] == "pdf_table":
                    slide["table"] = {"id": asset["id"], "caption": cap or label, "max_rows": 7, "evidence": [asset["evidence"]] if asset.get("evidence") else []}
                ev_ids = [asset["evidence"]] if asset.get("evidence") else []
                # Prefer result sentences that support this exhibit: metric keywords first,
                # token overlap with the caption next, same page only as a tie-breaker.
                import re as _re

                metric_re = _re.compile(r"accuracy|outperform|improv|achiev|reduc|效率|提升|提高|降低|减少|准确|优于|显著|best|better", _re.I)
                cap_tokens = {t for t in _re.findall(r"[A-Za-z]{4,}|[\u4e00-\u9fff]{2}", (asset.get("caption") or "") + " " + (asset.get("label") or ""))}

                def _rank_unit(u):
                    text = u.get("text") or ""
                    toks = set(_re.findall(r"[A-Za-z]{4,}|[\u4e00-\u9fff]{2}", text))
                    return (
                        -int(bool(metric_re.search(text))),
                        -len(cap_tokens & toks),
                        -int(bool(asset.get("page") and u.get("page") == asset.get("page"))),
                        -len(u.get("numbers") or []),
                    )

                ranked = sorted(result_units, key=_rank_unit)
                bullets = pick_bullets(ranked, 3, prefer_numbers=False, exclude_ids=used_evidence)
                if not bullets:
                    bullets = pick_bullets(result_units, 3, prefer_numbers=True, exclude_ids=used_evidence)
                if not bullets and asset.get("caption"):
                    bullets = [{"text": _shorten_to_units(asset["caption"], MAX_BULLET_UNITS - 2), "level": 0, "evidence": ev_ids or cover_evidence}]
                if asset["type"] == "data_table":
                    title_seed = label or cap_body
                else:
                    title_seed = cap_body or label
                title_seed = title_seed or (bullets[0]["text"] if bullets else txt("结果", "Result"))
                slide["title"] = _shorten_to_units(title_seed, 44)
                slide["claim"] = _shorten_to_units(bullets[0]["text"], MAX_CLAIM_UNITS) if bullets else (cap_body or cap or txt("关键结果", "Key result"))
                slide["bullets"] = bullets
                slide["evidence"] = list(dict.fromkeys(ev_ids + [e for b in bullets for e in b["evidence"]])) or cover_evidence
            else:
                bullets = pick_bullets(result_units, 4, prefer_numbers=True, exclude_ids=used_evidence)
                assign_text_slide(slide, bullets, txt("关键结果", "Key results"), txt("关键结果", "Key results"), extra_pool=result_units)
                slide["evidence"] = [e for b in bullets for e in b["evidence"]] or cover_evidence
            slide["speaker_notes"] = txt("先给出本页结论，再指向图/表中的关键数字；图中坐标、单位与图例保持原样。", "State the takeaway first, then point to the key numbers in the figure/table; keep axes, units and legends intact.")
        elif role in {"discussion", "limit", "limitation"}:
            bullets = pick_bullets(limit_units, 4, prefer_numbers=False)
            assign_text_slide(slide, bullets, txt("局限与讨论", "Limitations & discussion"), txt("说明研究的适用边界", "State the boundaries of this study"), extra_pool=limit_units)
            slide["evidence"] = [e for b in bullets for e in b["evidence"]] or cover_evidence
            slide["speaker_notes"] = txt("主动说明数据、方法与外推范围的限制，给出下一步工作方向。", "State data, method and generalisability limits, then next steps.")
        elif role == "conclusion":
            bullets = pick_bullets(concl_units, 4, prefer_numbers=True)
            if not bullets:
                bullets = pick_bullets(result_units[-3:], 4, prefer_numbers=True)
            assign_text_slide(slide, bullets, txt("结论", "Conclusion"), txt("总结主要发现", "Summarise the main findings"), extra_pool=(concl_units + limit_units))
            slide["evidence"] = [e for b in bullets for e in b["evidence"]] or cover_evidence
            slide["speaker_notes"] = txt("用 2–3 条结论收束全文，回到开场提出的问题。", "Close with 2–3 takeaways and return to the opening question.")
        elif role == "closing":
            slide["title"] = txt("谢谢 · 欢迎讨论", "Thank you · Discussion")
            slide["claim"] = ""
            slide["evidence"] = slide_evidence_ids(slides[-1]) if slides else cover_evidence
            if not slide["evidence"]:
                slide["evidence"] = cover_evidence
            slide["speaker_notes"] = txt("致谢并邀请提问；如需可展示致谢与联系人信息。", "Thank the audience and invite questions.")
        else:  # section / custom / references
            bullets = pick_bullets(paras[:6], 4, prefer_numbers=False, exclude_ids=used_evidence)
            assign_text_slide(slide, bullets, txt("小结", "Section"), txt("小结", "Section"))
            slide["evidence"] = [e for b in bullets for e in b["evidence"]] or cover_evidence
            slide["speaker_notes"] = txt("概括本部分要点并过渡到下一页。", "Summarise and transition.")
        for b in slide.get("bullets") or []:
            for e in b.get("evidence", []):
                used_evidence.add(e)
            used_texts.add(compact_text(b.get("text") or ""))
        used_texts.add(compact_text(slide.get("title") or ""))
        used_texts.add(compact_text(slide.get("claim") or ""))
        slides.append(slide)

    # ---- post-process: no silent empty slides, concrete talk tracks ----------
    unit_by_id = {u["id"]: u for u in units}

    def _loc_of(slide: dict[str, Any]) -> str:
        ids: list[str] = []
        for e in slide.get("evidence") or []:
            if e and e not in ids:
                ids.append(str(e))
        for b in slide.get("bullets") or []:
            for e in b.get("evidence") or []:
                if e and e not in ids:
                    ids.append(str(e))
        out: list[str] = []
        for eid in ids[:2]:
            u = unit_by_id.get(eid)
            if u:
                out.append(locator_string(u))
        return ", ".join(out)

    body_pool = [u for u in units if u.get("kind") in {"paragraph", "abstract", "list", "note", "text"} and len(u.get("text") or "") >= 20]
    role_pools = {
        "background": intro_units, "gap": gap_units, "question": gap_units, "objective": intro_units,
        "method": method_units, "result": result_units, "figure": result_units, "table": result_units,
        "conclusion": concl_units, "discussion": limit_units, "limitation": limit_units,
    }
    for s in slides:
        eff = effective_bullets(s)
        has_visual = bool(s.get("figure") or s.get("table") or s.get("callout"))
        claim_line = 1 if claim_visible(s, {"cover": {}}) else 0
        if s.get("role") not in {"cover", "closing"} and not has_visual and (len(eff) + claim_line) < 2:
            keys = {compact_text(s.get("title") or ""), compact_text(s.get("claim") or "")} | {compact_text(b.get("text") or "") for b in eff}
            pool = list(role_pools.get(s.get("role"), []) or []) or body_pool
            for u in pool:
                for sent in _split_sentences(u.get("text") or ""):
                    ss = _shorten_to_units(sent, MAX_BULLET_UNITS - 4)
                    k = compact_text(ss)
                    if text_units(ss) < 8 or not k or k in keys or k in used_texts or any(k.startswith(x[:16]) or x.startswith(k[:16]) for x in keys if len(x) >= 8):
                        continue
                    eff.append({"text": ss, "level": 0, "evidence": [u["id"]]})
                    keys.add(k)
                    used_texts.add(k)
                    if len(eff) >= 2:
                        break
                if len(eff) >= 2:
                    break
            s["bullets"] = eff
        else:
            s["bullets"] = eff

    for si, s in enumerate(slides):
        role = s.get("role")
        title = s.get("title") or deck_title
        claim = s.get("claim") or ""
        eff = s.get("bullets") or []
        nxt_title = slides[si + 1].get("title") if si + 1 < len(slides) else ""
        loc = _loc_of(s)
        if role == "cover":
            talk = txt(
                f"各位好，今天汇报《{truncate(deck_title, 36)}》。我会先交代背景与研究问题，再讲方法和关键结果，最后给出结论与适用边界。",
                f"Hello everyone. Today I present \"{truncate(deck_title, 36)}\": background and research question, method, key results, then conclusions and limitations.",
            )
        elif role == "closing":
            last_claim = next((x.get("claim") for x in reversed(slides[:-1]) if x.get("claim")), "")
            last_claim = last_claim.strip().rstrip("。.!?；; ")
            talk = txt(
                "以上是本次汇报的主要结论" + (f"：{truncate(last_claim, 80)}" if last_claim else "") + "。欢迎就方法、数据与适用边界提问。",
                "That concludes the talk" + (f": {truncate(last_claim, 90)}" if last_claim else "") + ". Questions on the method, data and scope are welcome.",
            )
        else:
            lead = (claim or title).strip().rstrip("。.!?；; ")
            parts = [txt(f"这一页的结论是：{lead}。", f"The takeaway of this slide: {lead}.")]
            if eff:
                b0 = truncate(eff[0]["text"], 90).rstrip("。.!?；; ")
                parts.append(txt(f"支撑要点：{b0}。", f"Supporting point: {b0}."))
            if loc:
                parts.append(txt(f"依据见 {loc}。", f"Evidence: {loc}."))
            if nxt_title and role not in {"closing"}:
                nxt_clean = truncate(nxt_title, 42).rstrip("… .。")
                parts.append(txt(f"接下来看：{nxt_clean}。", f"Next: {nxt_clean}."))
            talk = " ".join(parts)
        s["speaker_notes"] = talk

    # ensure conclusion exists if the role list short-circuited
    plan: dict[str, Any] = {
        "schema": "slide-plan/v1",
        "case_id": brief.get("case_id"),
        "mode": "build",
        "language": language,
        "audience": brief.get("audience"),
        "title": deck_title,
        "subtitle": brief.get("subtitle") or "",
        "deck_meta": {"authors": authors, "affiliation": "", "venue": venue, "date": year, "footer": brief.get("footer") or "", "short_title": truncate(deck_title, 30)},
        "footer": {"enabled": True, "text": brief.get("footer") or "", "page_numbers": True, "format": "{n}", "show_total": False},
        "requested_slide_count": brief.get("requested_slide_count"),
        "slide_count_policy": _count_policy(brief),
        "template": (brief.get("template") or {}).get("path"),
        "slides": slides,
        "change_requests": [],
        "change_records": [],
        "uncertainty": [
            "Auto-plan is an extractive baseline: titles and bullets reuse source sentences. Refine wording and narrative before high-stakes delivery.",
            "Figure captions come from the source caption; verify panel details visually before presenting.",
        ],
    }
    if brief.get("workorder", {}).get("interpreted", {}).get("slide_instructions"):
        role_hints = [
            (("cover", "title slide", "venue", "封面", "标题页", "首页"), {"cover"}),
            (("agenda", "outline", "roadmap", "目录", "提纲"), {"agenda"}),
            (("background", "introduction", "motivation", "problem", "gap", "背景", "引言", "问题", "空白"), {"background", "gap", "intro"}),
            (("method", "approach", "methodology", "pipeline", "framework", "方法", "框架", "流程"), {"method"}),
            (("result", "experiment", "evaluation", "accuracy", "performance", "metric", "结果", "实验", "性能", "指标"), {"result", "figure", "table"}),
            (("limitation", "discussion", "局限", "讨论", "展望"), {"discussion", "limitation", "limit"}),
            (("conclusion", "summary", "takeaway", "结论", "总结", "小结"), {"conclusion"}),
            (("closing", "thank", "question", "致谢", "谢谢", "问答"), {"closing"}),
        ]
        plan_slides = plan.get("slides") or [] if isinstance(plan.get("slides"), list) else slides
        plan_roles = {(s.get("index") or i): s.get("role") for i, s in enumerate(plan_slides, start=1)}
        change_requests = []
        for item in brief["workorder"]["interpreted"]["slide_instructions"]:
            text = str(item.get("instruction") or "").lower()
            targets = [int(n) for n in (item.get("slides") or []) if isinstance(n, int) or str(n).isdigit()]
            targets = [n for n in targets if n in plan_roles]
            matched: list[int] = []
            if targets:
                matched = targets
            else:
                for needles, roles in role_hints:
                    if any(needle in text for needle in needles):
                        matched = [idx for idx, role in plan_roles.items() if role in roles]
                        if matched:
                            break
            if matched:
                change_requests.append(
                    {
                        "instruction_id": item.get("index"),
                        "instruction": item.get("instruction"),
                        "slides": sorted(matched),
                        "status": "applied",
                        "how": "auto-plan routed this instruction to slide(s) " + ", ".join(str(n) for n in sorted(matched)),
                        "note": "keyword/role routing by the extractive baseline; check that the slide content actually satisfies the instruction",
                    }
                )
            else:
                change_requests.append(
                    {
                        "instruction_id": item.get("index"),
                        "instruction": item.get("instruction"),
                        "slides": [],
                        "status": "not_applicable",
                        "how": "",
                        "note": "auto-plan could not match this instruction to a slide; author a manual plan and map it in change_requests",
                    }
                )
        plan["change_requests"] = change_requests
    return plan


def _auto_plan_edit(brief: dict[str, Any], evidence_index: dict[str, Any], figure_index: dict[str, Any], starting_profile: dict[str, Any] | None) -> dict[str, Any]:
    """Minimal edit-mode baseline: keep the starting deck, map simple title edits."""
    profile = starting_profile or {}
    deck_slides = profile.get("slides") or []
    wo = brief.get("workorder", {}).get("interpreted", {})
    instructions = wo.get("slide_instructions", [])
    change_requests = []
    title_overrides: dict[int, str] = {}
    for item in instructions:
        text = item.get("instruction") or ""
        target = (item.get("slides") or [None])[0]
        status = "not_applicable"
        how = ""
        note = "auto-plan only applies simple title rewrites; author a manual plan for this instruction"
        m = re.search(r"(?:标题|title)\s*(?:改为|改成|设为|to|:|=)\s*[“\"']?([^”\"']+)[”\"']?", text, re.IGNORECASE)
        if m and target:
            title_overrides[int(target)] = m.group(1).strip()
            status = "applied"
            how = f"title of slide {target} replaced"
            note = ""
        change_requests.append({"instruction_id": item.get("index"), "instruction": text, "slides": item.get("slides") or [], "status": status, "how": how, "note": note})
    slides = []
    for i, ds in enumerate(deck_slides, start=1):
        new_title = title_overrides.get(i)
        # Sparse: only what actually changes is written, so untouched slides keep their
        # body, figures and notes byte-for-byte.
        slide: dict[str, Any] = {
            "index": i,
            "role": "cover" if i == 1 else "content",
            "edit": {"source_slide": i, "action": "update" if new_title else "keep", "ops": [], "reason": "auto-plan baseline"},
        }
        if new_title:
            slide["title"] = new_title
            slide["edit"]["ops"] = [{"op": "set_title", "text": new_title}]
        slides.append(slide)
    return {
        "schema": "slide-plan/v1",
        "case_id": brief.get("case_id"),
        "mode": brief.get("mode"),
        "language": brief.get("language") or "zh",
        "audience": brief.get("audience"),
        "title": brief.get("title") or (deck_slides[0].get("title") if deck_slides else ""),
        "requested_slide_count": brief.get("requested_slide_count"),
        "slide_count_policy": _count_policy(brief),
        "template": (brief.get("template") or {}).get("path"),
        "starting_deck": (brief.get("starting_deck") or {}).get("path"),
        "drop_unreferenced": False,
        "locked_slides": wo.get("locked_slides") or [],
        "slides": slides,
        "change_requests": change_requests,
        "uncertainty": ["Auto-plan in edit mode only preserves the starting deck and applies simple title rewrites; free-form edit instructions need a manual plan."],
    }
