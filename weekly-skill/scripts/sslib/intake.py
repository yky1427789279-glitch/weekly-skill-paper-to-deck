"""Input intake: discovery, case/material/workorder interpretation, template
profiling and deck summarisation.

Everything here reads the actual runtime files (`/input/case.json`,
`material.json`, `artifacts/slide-workorder.json`, PPTX files, task.md,
environment/resources.yaml). Nothing is assumed from labels alone: unknown or
ambiguous fields are reported as open questions and recorded in the brief.
"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from .core import (
    exception,
    file_record,
    natural_key,
    norm_text,
    now_iso,
    read_json,
    read_text,
    sha256_file,
    sha256_text,
    write_json,
)

try:  # python-pptx is the primary reader/writer; intake degrades gracefully
    from pptx import Presentation
except Exception:  # pragma: no cover - handled at runtime
    Presentation = None  # type: ignore

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

TEXT_INPUT_EXT = {".md", ".txt", ".rst", ".tex", ".csv", ".tsv"}
TABLE_EXT = {".csv", ".tsv", ".xlsx", ".xlsm", ".xls"}
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".webp", ".bmp"}
OFFICE_EXT = {".docx", ".pptx", ".pdf"}


# ---------------------------------------------------------------------------
# File discovery and classification
# ---------------------------------------------------------------------------

def _is_metadata_name(name: str) -> bool:
    low = name.lower()
    return low in {
        "case.json",
        "material.json",
        "slide-workorder.json",
        "workorder.json",
        "config.json",
        "challenge.json",
        "resources.yaml",
        "resources.yml",
        "task.md",
        "instruction.md",
        "prompt.md",
        "challenge.md",
    }


def discover_files(input_dir: str | Path) -> list[dict[str, Any]]:
    root = Path(input_dir)
    found: list[dict[str, Any]] = []
    if not root.exists():
        return found
    for path in sorted(root.rglob("*"), key=lambda p: natural_key(p.as_posix())):
        if not path.is_file():
            continue
        if any(part in {".git", "__pycache__", ".venv", "venv", "node_modules"} for part in path.parts):
            continue
        suffix = path.suffix.lower()
        if suffix == ".pdf":
            kind = "pdf"
        elif suffix in {".md", ".txt", ".rst", ".tex"}:
            kind = "text"
        elif suffix in TABLE_EXT:
            kind = "table"
        elif suffix in IMAGE_EXT:
            kind = "image"
        elif suffix == ".docx":
            kind = "docx"
        elif suffix == ".pptx":
            kind = "pptx"
        elif suffix == ".json":
            kind = "json"
        else:
            kind = "other"
        rel = path.relative_to(root).as_posix()
        found.append(
            {
                "path": str(path),
                "rel_path": rel,
                "name": path.name,
                "suffix": suffix,
                "kind": kind,
                "bytes": path.stat().st_size,
                "sha256": sha256_file(path),
                "is_metadata": _is_metadata_name(path.name) or rel.split("/")[0] == "environment",
            }
        )
    return found


# ---------------------------------------------------------------------------
# Workorder / case interpretation
# ---------------------------------------------------------------------------

def _norm_key(key: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(key).lower())


def _walk(obj: Any, prefix: str = ""):
    if isinstance(obj, dict):
        yield prefix, obj
        for key, value in obj.items():
            child = f"{prefix}.{key}" if prefix else str(key)
            yield from _walk(value, child)
    elif isinstance(obj, list):
        yield prefix, obj
        for index, value in enumerate(obj):
            yield from _walk(value, f"{prefix}[{index}]")


def mode_from_text(text: Any) -> str | None:
    if text is None:
        return None
    value = str(text).lower()
    if re.search(r"\b(adapt|adaptation|tailor|convert|remix|restructure|shorten|condense|expand|rebrand|re-?target)\b|改编|改写|换受众|调整受众|缩短|压缩成|扩写|重构|改造", value):
        return "adapt"
    if re.search(r"\b(edit|revise|revision|modify|update|patch|redline|fix|repair)\b|编辑|修改|修订|改稿|更正|修复", value):
        return "edit"
    if re.search(r"\b(build|create|generate|new|from[- ]scratch|fresh|compose)\b|生成|新建|制作|从零|起草", value):
        return "build"
    return None


def _parse_slide_numbers(value: Any) -> list[int]:
    numbers: list[int] = []
    if value is None:
        return numbers
    if isinstance(value, bool):
        return numbers
    if isinstance(value, (int, float)):
        numbers.append(int(value))
    elif isinstance(value, str):
        text = value.lower()
        if re.search(r"\b(all|whole|every|entire)\b|全部|整稿|全稿|所有", text):
            return numbers
        for match in re.finditer(r"\d+", text):
            numbers.append(int(match.group(0)))
    elif isinstance(value, list):
        for item in value:
            numbers.extend(_parse_slide_numbers(item))
    elif isinstance(value, dict):
        for key in ("slide", "slides", "page", "pages", "index", "indices", "target", "targets", "slide_number"):
            for k, v in value.items():
                if _norm_key(k) in {_norm_key(key)}:
                    numbers.extend(_parse_slide_numbers(v))
    return numbers


def _parse_int(value: Any) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return int(value)
    if isinstance(value, str):
        match = re.search(r"\d+", value)
        if match:
            return int(match.group(0))
    return None


def _parse_duration_sec(value: Any, key: str = "") -> int | None:
    """Parse an explicit presentation duration, never a bare context-free number.

    Structured numeric values default to minutes unless the key names seconds. Text may
    use hours/minutes/seconds, Chinese units, HH:MM:SS or MM:SS. Values outside 30 s–4 h
    are treated as unmapped rather than silently clamped.
    """
    if value is None or isinstance(value, bool):
        return None
    nk = _norm_key(key)
    seconds = 0.0
    if isinstance(value, (int, float)):
        seconds = float(value) * (1 if "sec" in nk and "min" not in nk else 60)
    else:
        text = str(value).strip().lower()
        if not text:
            return None
        clock = re.fullmatch(r"(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?", text)
        if clock:
            if clock.group(3) is not None:
                seconds = int(clock.group(1)) * 3600 + int(clock.group(2)) * 60 + int(clock.group(3))
            else:
                seconds = int(clock.group(1)) * 60 + int(clock.group(2))
        else:
            unit_re = r"(?:hours?|hrs?|h|小时|minutes?|mins?|分钟|分|seconds?|secs?|s|秒)"
            matches = list(re.finditer(rf"(\d+(?:\.\d+)?)\s*({unit_re})", text, re.I))
            if matches:
                for m in matches:
                    number, unit = float(m.group(1)), m.group(2).lower()
                    if unit in {"h", "hr", "hrs", "hour", "hours", "小时"}:
                        seconds += number * 3600
                    elif unit in {"s", "sec", "secs", "second", "seconds", "秒"}:
                        seconds += number
                    else:
                        seconds += number * 60
            else:
                bare = re.fullmatch(r"\d+(?:\.\d+)?", text)
                if bare:
                    seconds = float(text) * (1 if "sec" in nk and "min" not in nk else 60)
    result = int(round(seconds))
    return result if 30 <= result <= 14400 else None


def _duration_from_text(text: str) -> tuple[int | None, str | None]:
    """Duration only when task.md explicitly frames it as the talk/presentation budget."""
    if not text:
        return None, None
    unit = r"(?:\d+(?:\.\d+)?\s*(?:hours?|hrs?|h|小时|minutes?|mins?|分钟|分|seconds?|secs?|s|秒)|\d{1,2}:\d{1,2}(?::\d{1,2})?)"
    patterns = [
        rf"(?:总时长|汇报时长|演讲时长|报告时长|答辩时长|时间限制|时长)\s*(?:为|是|限制为|[:：])?\s*({unit})",
        rf"(?:presentation|talk|speech|duration|time\s+limit|time\s+budget)[^.\n]{{0,30}}?({unit})",
        rf"({unit})\s*(?:的)?(?:中文|英文)?(?:学术)?(?:汇报|演讲|报告|presentation|talk)",
    ]
    for pattern in patterns:
        m = re.search(pattern, text, re.I)
        if m:
            sec = _parse_duration_sec(m.group(1))
            if sec is not None:
                return sec, m.group(0).strip()
    return None, None


MODE_KEYS = {
    "mode", "taskmode", "workmode", "operation", "action", "requesttype",
    "tasktype", "deckmode", "editmode", "interactionmode", "purpose",
}
SLIDE_COUNT_KEYS = {
    "slidecount", "totalslides", "totalslidecount", "numslides", "numberslides",
    "targetslidecount", "requiredslidecount", "pagecount", "slide_total",
    "total_slide_count", "nslides", "slide_number_total", "totalslidescount",
}
TEMPLATE_KEYS = {
    "template", "templatepath", "targettemplate", "templatefile", "master",
    "layouttemplate", "pptxtemplate", "mastertemplate", "templatepptx",
}
DECK_KEYS = {
    "startingdeck", "startdeck", "sourcedeck", "inputdeck", "basedeck",
    "deckpath", "editfrom", "existingdeck", "sourcepptx", "startingdeckpath",
    "editingdeck", "adaptationdeck", "initialdeck", "draftdeck", "deck",
}
LANGUAGE_KEYS = {"language", "lang", "locale", "outputlanguage", "slidelanguage"}
AUDIENCE_KEYS = {"audience", "targetaudience", "receiver", "occasion", "context", "foraudience"}
DURATION_KEYS = {
    "duration", "durationminutes", "durationmin", "durationseconds", "durationsec",
    "presentationduration", "talkduration", "speechduration", "presentationtime",
    "talktime", "speechtime", "totaltime", "totaltimeminutes", "totaltimeseconds",
    "timebudget", "timebudgetminutes", "timebudgetseconds", "timelimit",
    "timelimitminutes", "timelimitseconds", "allottedtime", "timeallocation",
    "presentationminutes", "talkminutes", "minutes", "mins",
}
TITLE_KEYS = {"title", "decktitle", "presentationtitle", "papertitle"}
SUBTITLE_KEYS = {"subtitle", "decktitle_sub", "subtitletext"}
FOOTER_KEYS = {"footer", "footertext", "runningfooter", "footernote", "footers"}
PRESERVE_KEYS = {
    "preservation", "preserve", "sourcepreservation", "lockedslides", "immutable",
    "unchanged", "keep", "donotmodify", "protectedslides", "preserveslides",
    "preservationrules", "locked", "locked_slides",
}
CONSTRAINT_KEYS = {
    "constraints", "requirements", "rules", "must", "mustnot", "limits",
    "style", "tone", "styling", "limits_and_rules", "criteria", "acceptance",
}
INSTRUCTION_KEYS = {
    "instructions", "requests", "changes", "edits", "perslide", "per_slide",
    "slide_instructions", "slideinstructions", "edits_requested", "operations",
    "requested_changes", "edit_requests", "tasks", "items", "instruction",
}
# Every key set is compared against `_norm_key(key)` (lowercase alphanumerics only), so the
# sets themselves must be normalised too; otherwise underscore keys such as
# `desired_slide_count` never match.  Explicit extra aliases are added below.
SLIDE_COUNT_KEYS = SLIDE_COUNT_KEYS | {
    "desiredslidecount", "desiredslidecounttotal", "recommendedslidecount",
    "slidecountdesired", "slidecounttarget", "targetslidecount",
}
MODE_KEYS = {_norm_key(k) for k in MODE_KEYS}
SLIDE_COUNT_KEYS = {_norm_key(k) for k in SLIDE_COUNT_KEYS}
TEMPLATE_KEYS = {_norm_key(k) for k in TEMPLATE_KEYS}
DECK_KEYS = {_norm_key(k) for k in DECK_KEYS}
LANGUAGE_KEYS = {_norm_key(k) for k in LANGUAGE_KEYS}
AUDIENCE_KEYS = {_norm_key(k) for k in AUDIENCE_KEYS}
DURATION_KEYS = {_norm_key(k) for k in DURATION_KEYS}
TITLE_KEYS = {_norm_key(k) for k in TITLE_KEYS}
SUBTITLE_KEYS = {_norm_key(k) for k in SUBTITLE_KEYS}
FOOTER_KEYS = {_norm_key(k) for k in FOOTER_KEYS}
PRESERVE_KEYS = {_norm_key(k) for k in PRESERVE_KEYS}
CONSTRAINT_KEYS = {_norm_key(k) for k in CONSTRAINT_KEYS}
INSTRUCTION_KEYS = {_norm_key(k) for k in INSTRUCTION_KEYS}
PRESERVE_STRICT_WORDS = re.compile(
    r"preserve|unchanged|untouched|do\s+not\s+(modify|change|touch)|保持|保留|不得修改|不要改|不修改|原样",
    re.IGNORECASE,
)


def _parse_output_contract(case: Any) -> list[str] | None:
    """Read the case's required output_contract root fields.

    Accepts a list of field names, or a dict whose keys are field names (a nested
    `fields` / `required_fields` list is also honoured when present).
    """
    if not isinstance(case, dict):
        return None
    for key in ("output_contract", "outputContract", "required_fields", "result_fields"):
        value = case.get(key)
        if isinstance(value, list):
            names = [str(x) for x in value if isinstance(x, (str, int))]
            if names:
                return names
        elif isinstance(value, dict):
            for nested in ("fields", "required_fields", "required", "properties"):
                if isinstance(value.get(nested), list):
                    names = [str(x) for x in value[nested] if isinstance(x, (str, int))]
                    if names:
                        return names
            names = [str(k) for k in value.keys()]
            if names:
                return names
    return None


def _clean_mode_hint(text: str) -> str | None:
    return mode_from_text(text)


def _extract_instruction_items(payload: Any, base_path: str) -> list[dict[str, Any]]:
    """Normalise heterogeneous per-slide instruction records."""
    items: list[Any]
    if isinstance(payload, list):
        items = payload
    elif isinstance(payload, dict):
        items = [payload]
    else:
        items = [{"instruction": str(payload)}]

    result: list[dict[str, Any]] = []
    for idx, item in enumerate(items):
        if isinstance(item, str):
            text = norm_text(item)
            slides = _parse_slide_numbers(text)
            m = re.match(r"^\s*(?:slide|page|第|p\.?|pg\.?)\s*(\d+)\s*(?:页|张)?\s*[:：\-–—.]?\s*(.+)$", text, re.IGNORECASE)
            if m:
                slides = [int(m.group(1))]
                text = m.group(2).strip()
            result.append(
                {
                    "index": idx + 1,
                    "slide": slides[0] if len(slides) == 1 else None,
                    "slides": slides,
                    "action": None,
                    "instruction": text,
                    "source": f"{base_path}[{idx}]",
                    "raw": item,
                }
            )
            continue
        if not isinstance(item, dict):
            continue
        slide: int | None = None
        slides: list[int] = []
        action: str | None = None
        text = ""
        target = ""
        for key, value in item.items():
            nk = _norm_key(key)
            if nk in {"slide", "slidenumber", "slideindex", "page", "pages", "target", "targets", "slides", "scope", "slide_no", "pageno"}:
                slides = _parse_slide_numbers(value)
            elif nk in {"action", "op", "operation", "type", "kind", "change_type"}:
                action = str(value)
            elif nk in {"instruction", "text", "request", "change", "prompt", "description", "detail", "content", "new_text", "to", "what", "task", "directive", "command"}:
                text = norm_text(value)
            elif nk in {"target_text", "target"}:
                target = norm_text(value)
            elif nk in {"id", "instruction_id", "request_id"}:
                continue
        if not slides and text:
            slides = _parse_slide_numbers(text)
            m = re.match(r"^\s*(?:slide|page|第|p\.?|pg\.?)\s*(\d+)\s*(?:页|张)?\s*[:：\-–—.]?\s*(.+)$", text, re.IGNORECASE)
            if m:
                slides = [int(m.group(1))]
                text = m.group(2).strip()
        if len(slides) == 1:
            slide = slides[0]
        result.append(
            {
                "index": idx + 1,
                "slide": slide,
                "slides": slides,
                "action": action,
                "target_text": target or None,
                "instruction": text,
                "source": f"{base_path}[{idx}]",
                "raw": item,
            }
        )
    return result


def interpret_workorder(
    workorder: dict[str, Any] | None,
    workorder_path: str,
    case: dict[str, Any] | None,
    material: dict[str, Any] | None,
    task_md: str,
    input_dir: str | Path,
) -> dict[str, Any]:
    """Best-effort extraction of the contract fields from all metadata files.

    Returns values plus ``*_source`` breadcrumbs and an ``unmapped`` list so the
    agent can verify the interpretation instead of trusting it blindly.
    """
    sources: list[tuple[str, dict[str, Any]]] = []
    if isinstance(workorder, dict):
        sources.append((f"{workorder_path}", workorder))
    if isinstance(case, dict):
        sources.append(("case.json", case))
    if isinstance(material, dict):
        sources.append(("material.json", material))

    interpreted: dict[str, Any] = {
        "mode": None,
        "mode_source": None,
        "requested_slide_count": None,
        "slide_count_source": None,
        "slide_count_range": None,
        "language": None,
        "language_source": None,
        "audience": None,
        "audience_source": None,
        "time_budget_sec": None,
        "time_budget_source": None,
        "time_budget_text": None,
        "title": None,
        "title_source": None,
        "subtitle": None,
        "footer": None,
        "footer_source": None,
        "template_path": None,
        "template_source": None,
        "starting_deck_path": None,
        "starting_deck_source": None,
        "locked_slides": [],
        "preserve_all": None,
        "preserve_raw": [],
        "constraints": [],
        "slide_instructions": [],
        "unmapped": [],
        "open_questions": [],
        "sources_scanned": [name for name, _ in sources],
    }

    # ---- first pass: structured key mapping -------------------------------
    for source_name, payload in sources:
        for path, container in _walk(payload):
            if not isinstance(container, dict):
                continue
            for key, value in container.items():
                nk = _norm_key(key)
                breadcrumb = f"{path}.{key}" if path else f"{source_name}:{key}"
                if isinstance(value, (dict, list)):
                    # lists we care about
                    if nk in INSTRUCTION_KEYS and isinstance(value, list) and any(isinstance(x, (dict, str)) for x in value):
                        items = _extract_instruction_items(value, breadcrumb)
                        if items:
                            interpreted["slide_instructions"].extend(items)
                    if nk in PRESERVE_KEYS:
                        nums = _parse_slide_numbers(value)
                        if nums:
                            interpreted["locked_slides"].extend(nums)
                        if isinstance(value, str) and PRESERVE_STRICT_WORDS.search(value):
                            if isinstance(value, list):
                                interpreted["preserve_raw"].extend(str(v) for v in value)
                            else:
                                interpreted["preserve_raw"].append(value)
                    if nk in CONSTRAINT_KEYS:
                        for item in (value if isinstance(value, list) else [value]):
                            if isinstance(item, str) and item.strip():
                                interpreted["constraints"].append(item.strip())
                            elif isinstance(item, dict):
                                for v in item.values():
                                    if isinstance(v, str) and v.strip():
                                        interpreted["constraints"].append(v.strip())
                    if nk in {"slides", "slide_list", "slidedefs", "slidedefinitions"} and isinstance(value, list) and value and all(isinstance(x, dict) for x in value):
                        items = _extract_instruction_items(value, breadcrumb)
                        if any(it.get("instruction") or it.get("slides") for it in items):
                            interpreted["slide_instructions"].extend(items)
                    continue

                if not isinstance(value, str) and not isinstance(value, (int, float, bool)):
                    continue
                sval = "" if value is None else str(value).strip()
                if not sval:
                    continue

                if nk in MODE_KEYS and interpreted["mode"] is None:
                    mode = _clean_mode_hint(sval)
                    if mode:
                        interpreted["mode"] = mode
                        interpreted["mode_source"] = breadcrumb
                    else:
                        interpreted["unmapped"].append({"source": breadcrumb, "key": key, "value": sval, "reason": "mode-like key with unrecognised value"})
                    continue
                if nk in SLIDE_COUNT_KEYS and interpreted["requested_slide_count"] is None:
                    rng = re.search(r"(\d+)\s*(?:[-–—~到至to]+)\s*(\d+)", sval)
                    num = _parse_int(sval)
                    if rng:
                        interpreted["slide_count_range"] = [int(rng.group(1)), int(rng.group(2))]
                        interpreted["requested_slide_count"] = int(rng.group(2))
                        interpreted["slide_count_source"] = breadcrumb
                    elif num is not None:
                        interpreted["requested_slide_count"] = num
                        interpreted["slide_count_source"] = breadcrumb
                    continue
                if nk in TEMPLATE_KEYS and interpreted["template_path"] is None:
                    interpreted["template_path"] = sval
                    interpreted["template_source"] = breadcrumb
                    continue
                if nk in DECK_KEYS and interpreted["starting_deck_path"] is None and not nk == "deck":
                    interpreted["starting_deck_path"] = sval
                    interpreted["starting_deck_source"] = breadcrumb
                    continue
                if nk in LANGUAGE_KEYS and interpreted["language"] is None:
                    low = sval.lower()
                    if any(x in low for x in ("zh", "中文", "chinese", "cn", "汉语", "简体")):
                        interpreted["language"] = "zh"
                    elif any(x in low for x in ("en", "english", "英文")):
                        interpreted["language"] = "en"
                    else:
                        interpreted["language"] = sval
                    interpreted["language_source"] = breadcrumb
                    continue
                if nk in AUDIENCE_KEYS and interpreted["audience"] is None:
                    interpreted["audience"] = sval
                    interpreted["audience_source"] = breadcrumb
                    continue
                if nk in DURATION_KEYS and interpreted["time_budget_sec"] is None:
                    seconds = _parse_duration_sec(value, nk)
                    if seconds is not None:
                        interpreted["time_budget_sec"] = seconds
                        interpreted["time_budget_source"] = breadcrumb
                        interpreted["time_budget_text"] = sval
                    else:
                        interpreted["unmapped"].append({"source": breadcrumb, "key": key, "value": sval, "reason": "duration-like key with unrecognised or implausible value"})
                    continue
                if nk in TITLE_KEYS and interpreted["title"] is None:
                    interpreted["title"] = sval
                    interpreted["title_source"] = breadcrumb
                    continue
                if nk in SUBTITLE_KEYS and interpreted["subtitle"] is None:
                    interpreted["subtitle"] = sval
                    continue
                if nk in FOOTER_KEYS and interpreted["footer"] is None:
                    interpreted["footer"] = sval
                    interpreted["footer_source"] = breadcrumb
                    continue
                if nk in PRESERVE_KEYS:
                    nums = _parse_slide_numbers(sval)
                    if nums:
                        interpreted["locked_slides"].extend(nums)
                    if PRESERVE_STRICT_WORDS.search(sval):
                        interpreted["preserve_raw"].append(f"{breadcrumb}: {sval}")
                    continue
                if nk in CONSTRAINT_KEYS:
                    interpreted["constraints"].append(sval)
                    continue
                if nk in INSTRUCTION_KEYS and isinstance(value, str):
                    interpreted["slide_instructions"].append(
                        {
                            "index": len(interpreted["slide_instructions"]) + 1,
                            "slide": (_parse_slide_numbers(sval) or [None])[0],
                            "slides": _parse_slide_numbers(sval),
                            "action": None,
                            "instruction": sval,
                            "source": breadcrumb,
                            "raw": value,
                        }
                    )
                    continue

    # ---- task.md fallback hints -------------------------------------------
    if task_md:
        if interpreted["mode"] is None:
            m = re.search(r"(?:mode|模式)\s*[:=：]\s*([A-Za-z\u4e00-\u9fff/]+)", task_md)
            hint = mode_from_text(m.group(1)) if m else None
            if hint:
                interpreted["mode"] = hint
                interpreted["mode_source"] = "task.md"
        if interpreted["requested_slide_count"] is None:
            m = re.search(r"(\d{1,2})\s*(?:页|张|slides?)", task_md)
            if m and 3 <= int(m.group(1)) <= 60:
                interpreted["requested_slide_count"] = int(m.group(1))
                interpreted["slide_count_source"] = "task.md"
        if interpreted["language"] is None:
            if re.search(r"中文|汉语|Chinese", task_md) and not re.search(r"English|英文", task_md[:200]):
                interpreted["language"] = "zh"
                interpreted["language_source"] = "task.md"
        if interpreted["time_budget_sec"] is None:
            seconds, matched_text = _duration_from_text(task_md)
            if seconds is not None:
                interpreted["time_budget_sec"] = seconds
                interpreted["time_budget_source"] = "task.md"
                interpreted["time_budget_text"] = matched_text

    # ---- defaults & open questions ----------------------------------------
    if interpreted["mode"] is None:
        interpreted["mode"] = "build"
        interpreted["mode_source"] = "default(build: no explicit mode found in workorder/case/task.md)"
        interpreted["open_questions"].append(
            "No explicit mode found; defaulted to 'build'. Confirm against slide-workorder.json and override with --mode or plan.mode if the workorder means edit/adapt."
        )
    if interpreted["requested_slide_count"] is None:
        interpreted["open_questions"].append(
            "No explicit total slide count found; the plan may choose a count (validator only enforces >= 3 and role coverage) or --slides N can pin it."
        )
    interpreted["locked_slides"] = sorted({n for n in interpreted["locked_slides"] if isinstance(n, int) and n > 0})
    interpreted["preserve_all"] = bool(interpreted["preserve_raw"]) if interpreted["preserve_raw"] else False
    seen_constraints: list[str] = []
    for c in interpreted["constraints"]:
        if c not in seen_constraints:
            seen_constraints.append(c)
    interpreted["constraints"] = seen_constraints

    # de-duplicate instructions by (slide, instruction)
    deduped: list[dict[str, Any]] = []
    seen_instr: set[tuple] = set()
    for item in interpreted["slide_instructions"]:
        key = (tuple(item.get("slides") or []), item.get("action"), item.get("instruction"))
        if key in seen_instr:
            continue
        seen_instr.add(key)
        deduped.append(item)
    for i, item in enumerate(deduped):
        item["index"] = i + 1
    interpreted["slide_instructions"] = deduped

    # instructions that say "keep / lock / preserve / unchanged" also lock those slides
    keep_action_re = re.compile(
        r"^\s*(?:keep|lock|locked|preserve|freeze|unchanged|no[_\s-]?change|none|keep[_\s-]?unchanged|keep[_\s-]?as[_\s-]?is|保持|保留|锁定|不变|不改|原样)\s*$",
        re.IGNORECASE,
    )
    keep_text_re = re.compile(
        r"^\s*(?:keep|leave\s+(?:it|this|slide)|do\s+not\s+(?:change|modify|edit|touch)|don'?t\s+(?:change|modify|edit|touch)|unchanged|no\s+change|保持|保留|锁定|不变|不改|原样|无需修改|不要修改|不得修改)",
        re.IGNORECASE,
    )
    modify_hint_re = re.compile(
        r"(?:改|替换|更新|新增|修改|删除|调整|重写|rewrite|replace|update|revise|add\s|remove|delete|change\s+the|edit\s+the|redesign)",
        re.IGNORECASE,
    )
    locked_from_instructions: list[int] = []
    for item in interpreted["slide_instructions"]:
        action = str(item.get("action") or "").strip()
        text = str(item.get("instruction") or "").strip()
        if action:
            is_keep = bool(keep_action_re.match(action)) and not modify_hint_re.search(action)
        else:
            is_keep = bool(keep_text_re.match(text)) and not modify_hint_re.search(text)
        if is_keep:
            item["action"] = item.get("action") or "keep"
            item["locks_slide"] = True
            for n in item.get("slides") or []:
                if isinstance(n, int) and n > 0:
                    locked_from_instructions.append(n)
    if locked_from_instructions:
        interpreted["locked_from_instructions"] = sorted(set(locked_from_instructions))
        interpreted["locked_slides"] = sorted(set(interpreted.get("locked_slides") or []) | set(locked_from_instructions))

    # ---- report workorder keys we did not understand -----------------------
    known_keys = set()
    for group in (MODE_KEYS, SLIDE_COUNT_KEYS, TEMPLATE_KEYS, DECK_KEYS, LANGUAGE_KEYS, AUDIENCE_KEYS, TITLE_KEYS, SUBTITLE_KEYS, FOOTER_KEYS, PRESERVE_KEYS, CONSTRAINT_KEYS, INSTRUCTION_KEYS):
        known_keys |= set(group)
    known_keys |= {"slides", "slidelist", "slidedefs", "slidedefinitions", "id", "instructionid", "requestid"}
    # keys that live inside instruction/slide records and are consumed by _extract_instruction_items
    known_keys |= {"slide", "page", "pages", "target", "targets", "scope", "slidenumber", "slideindex", "pageno", "action", "op", "operation", "type", "kind", "changetype", "text", "request", "change", "prompt", "description", "detail", "content", "newtext", "to", "what", "task", "directive", "command", "targettext"}
    benign_keys = {"caseid", "schema", "version", "taskid", "challengeid", "createdat", "updatedat", "notes", "comment", "meta", "metadata"}
    if isinstance(workorder, dict):
        already = {u.get("source") for u in interpreted["unmapped"]}
        for path, container in _walk(workorder):
            if not isinstance(container, dict):
                continue
            for key, value in container.items():
                nk = _norm_key(key)
                if nk in known_keys or nk in benign_keys:
                    continue
                if value is None or (isinstance(value, str) and not value.strip()):
                    continue
                if isinstance(value, (str, int, float)):
                    val_txt = str(value).strip()
                elif isinstance(value, dict):
                    val_txt = "{dict: " + ", ".join(list(value.keys())[:6]) + "}"
                elif isinstance(value, list):
                    val_txt = f"[list of {len(value)}] " + (str(value[0])[:60] if value else "")
                else:
                    continue
                breadcrumb = f"{path}.{key}" if path else f"{workorder_path}:{key}"
                if breadcrumb not in already:
                    already.add(breadcrumb)
                    interpreted["unmapped"].append(
                        {"source": breadcrumb, "key": key, "value": val_txt, "reason": "unrecognised workorder key — read it yourself; override with CLI flags if it changes mode/count/template"}
                    )

    # resolve relative paths later in select_assets()
    return interpreted


# ---------------------------------------------------------------------------
# Template profiling & deck summary
# ---------------------------------------------------------------------------

def _placeholder_type_name(ph) -> str:
    raw = str(ph.placeholder_format.type)
    return raw.split(" ")[0].split(".")[-1].upper()


def _box_of(shape) -> list[int]:
    return [int(shape.left or 0), int(shape.top or 0), int(shape.width or 0), int(shape.height or 0)]


def _placeholder_size_pt(prs, placeholder) -> float | None:
    ns = NS
    el = placeholder._element
    try:
        lst = el.find("p:txBody/a:lstStyle", ns)
        if lst is not None:
            lvl1 = lst.find("a:lvl1pPr", ns)
            if lvl1 is not None:
                d = lvl1.find("a:defRPr", ns)
                if d is not None and d.get("sz"):
                    return round(int(d.get("sz")) / 100.0, 1)
        master = prs.slide_master
        tx = master.element.find("p:txStyles", ns)
        if tx is not None:
            ptype = _placeholder_type_name(placeholder)
            if ptype in {"TITLE", "CENTER_TITLE"}:
                style = tx.find("p:titleStyle", ns)
            elif ptype in {"BODY", "OBJECT", "SUBTITLE", "TEXT"}:
                style = tx.find("p:bodyStyle", ns)
            else:
                style = tx.find("p:otherStyle", ns)
            if style is not None:
                lvl1 = style.find("a:lvl1pPr", ns)
                if lvl1 is not None:
                    d = lvl1.find("a:defRPr", ns)
                    if d is not None and d.get("sz"):
                        return round(int(d.get("sz")) / 100.0, 1)
    except Exception:
        return None
    return None


def _read_theme(prs) -> dict[str, Any]:
    theme = {
        "part": None,
        "sha256": None,
        "fonts": {"major_latin": None, "major_ea": None, "minor_latin": None, "minor_ea": None},
        "colors": {},
    }
    try:
        for part in prs.part.package.iter_parts():
            partname = str(part.partname)
            if "theme" in partname and "theme1.xml" in partname:
                blob = part.blob
                theme["part"] = partname
                theme["sha256"] = sha256_file_bytes(blob)
                root = ET.fromstring(blob)
                fs = root.find(".//a:fontScheme", NS)
                if fs is not None:
                    def _face(parent, tag):
                        node = fs.find(f"{parent}/{tag}", NS)
                        return node.get("typeface") if node is not None else None
                    theme["fonts"] = {
                        "major_latin": _face("a:majorFont", "a:latin"),
                        "major_ea": _face("a:majorFont", "a:ea") or _face("a:majorFont", "a:latin"),
                        "minor_latin": _face("a:minorFont", "a:latin"),
                        "minor_ea": _face("a:minorFont", "a:ea") or _face("a:minorFont", "a:latin"),
                    }
                cs = root.find(".//a:clrScheme", NS)
                if cs is not None:
                    for child in cs:
                        name = child.tag.split("}")[-1]
                        value = None
                        for sub in child:
                            value = sub.get("val") or sub.get("lastClr")
                        theme["colors"][name] = value
                break
    except Exception:
        pass
    return theme


def sha256_file_bytes(blob: bytes) -> str:
    import hashlib
    return hashlib.sha256(blob).hexdigest()


def _placeholder_meta(prs, layout) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    for ph in layout.placeholders:
        items.append(
            {
                "idx": int(ph.placeholder_format.idx),
                "type": _placeholder_type_name(ph),
                "name": ph.name,
                "box": _box_of(ph),
                "size_pt": _placeholder_size_pt(prs, ph),
            }
        )
    return items


def _classify_layout(name: str, placeholders: list[dict[str, Any]]) -> dict[str, Any]:
    types = [p["type"] for p in placeholders]
    title_box = next((p["box"] for p in placeholders if p["type"] in {"TITLE", "CENTER_TITLE"}), None)
    center_title = "CENTER_TITLE" in types
    subtitle_box = next((p["box"] for p in placeholders if p["type"] == "SUBTITLE"), None)
    body_types = {"OBJECT", "BODY", "TEXT", "PICTURE", "CHART", "TABLE", "MEDIA", "CLIP_ART", "DGM", "ORG_CHART"}
    body_boxes = [p["box"] for p in placeholders if p["type"] in body_types]
    body_sizes = [p["size_pt"] for p in placeholders if p["type"] in body_types and p["size_pt"]]
    title_sizes = [p["size_pt"] for p in placeholders if p["type"] in {"TITLE", "CENTER_TITLE"} and p["size_pt"]]
    footer_box = next((p["box"] for p in placeholders if p["type"] == "FOOTER"), None)
    number_box = next((p["box"] for p in placeholders if p["type"] == "SLIDE_NUMBER"), None)
    date_box = next((p["box"] for p in placeholders if p["type"] == "DATE"), None)
    has_picture = "PICTURE" in types
    low = name.lower()
    is_cover = bool(center_title or (subtitle_box and title_box and not body_boxes) or ("title slide" in low) or ("封面" in name))
    is_section = ("section" in low or "节" in name or "章节" in name or "过渡" in name or "divider" in low) and not is_cover
    return {
        "is_cover": bool(is_cover),
        "is_section": bool(is_section),
        "has_title": title_box is not None,
        "title_box": title_box,
        "subtitle_box": subtitle_box,
        "body_boxes": body_boxes,
        "body_slot_count": len(body_boxes),
        "has_picture": has_picture,
        "footer_box": footer_box,
        "slide_number_box": number_box,
        "date_box": date_box,
        "title_size_pt": title_sizes[0] if title_sizes else None,
        "body_size_pt": body_sizes[0] if body_sizes else None,
        "placeholder_types": types,
    }


def profile_template(pptx_path: str | Path) -> dict[str, Any]:
    path = Path(pptx_path)
    info: dict[str, Any] = {
        "schema": "template-profile/v1",
        "path": str(path),
        "exists": path.is_file(),
        "sha256": sha256_file(path),
        "bytes": path.stat().st_size if path.is_file() else None,
        "profiled_at": now_iso(),
    }
    if Presentation is None:
        info["error"] = "python-pptx is not importable in this environment"
        return info
    if not path.is_file():
        info["error"] = "file does not exist"
        return info
    try:
        prs = Presentation(str(path))
    except Exception as exc:
        info["error"] = f"cannot open presentation: {exc}"
        return info

    width, height = int(prs.slide_width), int(prs.slide_height)
    theme = _read_theme(prs)
    layouts: list[dict[str, Any]] = []
    for index, layout in enumerate(prs.slide_layouts):
        placeholders = _placeholder_meta(prs, layout)
        meta = _classify_layout(layout.name, placeholders)
        layouts.append(
            {
                "index": index,
                "name": layout.name,
                "placeholders": placeholders,
                "shape_count": len(list(layout.shapes)),
                **meta,
            }
        )
    slides = []
    for i, slide in enumerate(prs.slides, start=1):
        title = ""
        try:
            if slide.shapes.title is not None:
                title = norm_text(slide.shapes.title.text)
        except Exception:
            title = ""
        slides.append({"index": i, "title": title, "layout": slide.slide_layout.name, "shape_count": len(slide.shapes)})

    master_count = len(prs.slide_masters)
    master_shape_counts = []
    try:
        for master in prs.slide_masters:
            master_shape_counts.append(len(list(master.shapes)))
    except Exception:
        pass

    fingerprint_payload = {
        "slide_width": width,
        "slide_height": height,
        "theme_sha256": theme.get("sha256"),
        "theme_fonts": theme.get("fonts"),
        "theme_colors": theme.get("colors"),
        "masters": master_count,
        "master_shape_counts": master_shape_counts,
        "layouts": [
            {
                "index": l["index"],
                "name": l["name"],
                "placeholders": [(p["idx"], p["type"], p["box"]) for p in l["placeholders"]],
            }
            for l in layouts
        ],
    }
    import json as _json
    fingerprint = sha256_text(_json.dumps(fingerprint_payload, ensure_ascii=False, sort_keys=True))

    info.update(
        {
            "slide_width_emu": width,
            "slide_height_emu": height,
            "aspect": round(width / height, 4) if height else None,
            "slide_size_in": [round(width / 914400, 3), round(height / 914400, 3)],
            "theme": theme,
            "masters": master_count,
            "layouts": layouts,
            "slides": slides,
            "slide_count": len(slides),
            "fingerprint": fingerprint,
            "footer_available": any(l["footer_box"] for l in layouts),
            "slide_number_available": any(l["slide_number_box"] for l in layouts),
        }
    )
    return info


def summarize_deck(pptx_path: str | Path) -> dict[str, Any]:
    path = Path(pptx_path)
    summary: dict[str, Any] = {
        "schema": "deck-summary/v1",
        "path": str(path),
        "exists": path.is_file(),
        "sha256": sha256_file(path),
        "bytes": path.stat().st_size if path.is_file() else None,
        "summarized_at": now_iso(),
    }
    if Presentation is None or not path.is_file():
        summary["error"] = "python-pptx unavailable or file missing"
        return summary
    try:
        prs = Presentation(str(path))
    except Exception as exc:
        summary["error"] = f"cannot open presentation: {exc}"
        return summary
    slides = []
    for i, slide in enumerate(prs.slides, start=1):
        shapes = []
        text_parts = []
        for shape in slide.shapes:
            item: dict[str, Any] = {
                "name": shape.name,
                "type": str(shape.shape_type),
                "has_text": bool(getattr(shape, "has_text_frame", False)),
            }
            if getattr(shape, "has_text_frame", False):
                text = norm_text(shape.text_frame.text)
                if text:
                    text_parts.append(text)
                item["text"] = text[:400]
            if getattr(shape, "has_table", False):
                try:
                    rows = [[norm_text(cell.text) for cell in row.cells] for row in shape.table.rows]
                    item["table_rows"] = rows
                    text_parts.extend(cell for row in rows for cell in row if cell)
                except Exception:
                    pass
            shapes.append(item)
        notes = ""
        try:
            if slide.has_notes_slide:
                notes = norm_text(slide.notes_slide.notes_text_frame.text)
        except Exception:
            notes = ""
        title = ""
        try:
            if slide.shapes.title is not None:
                title = norm_text(slide.shapes.title.text)
        except Exception:
            title = ""
        slides.append(
            {
                "index": i,
                "layout": slide.slide_layout.name if slide.slide_layout is not None else None,
                "title": title,
                "text": " | ".join(text_parts)[:800],
                "shape_names": [s.name for s in slide.shapes],
                "shape_count": len(slide.shapes),
                "notes": notes[:400],
                "notes_len": len(notes),
            }
        )
    summary.update(
        {
            "slide_count": len(slides),
            "slide_width_emu": int(prs.slide_width),
            "slide_height_emu": int(prs.slide_height),
            "slide_size_in": [round(prs.slide_width / 914400, 3), round(prs.slide_height / 914400, 3)],
            "layouts": [l.name for l in prs.slide_layouts],
            "slides": slides,
        }
    )
    return summary


# ---------------------------------------------------------------------------
# Asset selection (template vs starting deck)
# ---------------------------------------------------------------------------

def _resolve_candidate(value: str | None, input_dir: Path, extra_bases: list[Path]) -> str | None:
    if not value:
        return None
    raw = str(value).strip().strip('"\'')
    p = Path(raw)
    candidates = []
    if p.is_absolute():
        candidates.append(p)
    else:
        candidates.append(input_dir / raw)
        for base in extra_bases:
            candidates.append(base / raw)
        candidates.append(input_dir / "artifacts" / raw)
        candidates.append(Path("/app") / raw)
        candidates.append(Path("/app/input") / raw)
    for c in candidates:
        if c.is_file():
            return str(c.resolve())
    return None


def select_assets(
    files: list[dict[str, Any]],
    interpreted: dict[str, Any],
    input_dir: str | Path,
    workorder_path: str,
    mode: str,
) -> dict[str, Any]:
    root = Path(input_dir)
    extra_bases = [Path(workorder_path).parent] if workorder_path else []
    pptx_files = [f for f in files if f["kind"] == "pptx"]

    template_path = _resolve_candidate(interpreted.get("template_path"), root, extra_bases)
    deck_path = _resolve_candidate(interpreted.get("starting_deck_path"), root, extra_bases)
    template_reason = interpreted.get("template_source") if template_path else None
    deck_reason = interpreted.get("starting_deck_source") if deck_path else None

    def _hint(name: str, words: list[str]) -> bool:
        low = name.lower()
        return any(w in low for w in words)

    remaining = [f for f in pptx_files if f["path"] not in {template_path, deck_path}]
    if template_path is None:
        hinted = [f for f in remaining if _hint(f["rel_path"], ["template", "master", "模板", "母版"])]
        if hinted:
            template_path = hinted[0]["path"]
            template_reason = f"filename hint template: {hinted[0]['rel_path']}"
            remaining = [f for f in remaining if f["path"] != template_path]
    if deck_path is None and mode in {"edit", "adapt"}:
        hinted = [f for f in remaining if _hint(f["rel_path"], ["starting", "deck", "draft", "source", "editing", "adaptation", "初稿", "底稿", "原稿", "编辑"])]
        preferred = [f for f in hinted if "editing" in f["rel_path"].lower() or "adaptation" in f["rel_path"].lower()]
        pick = (preferred or hinted)
        if pick:
            deck_path = pick[0]["path"]
            deck_reason = f"filename hint starting deck: {pick[0]['rel_path']}"
            remaining = [f for f in remaining if f["path"] != deck_path]

    # fallbacks
    if template_path is None and mode in {"edit", "adapt"} and deck_path is not None:
        template_path = deck_path
        template_reason = "fallback: reuse starting deck as template authority"
    if template_path is None and remaining:
        if mode in {"edit", "adapt"} and deck_path is not None:
            template_path = deck_path
            template_reason = "fallback: reuse starting deck as template authority"
        elif mode == "build":
            template_path = remaining[0]["path"]
            template_reason = f"fallback: single/first pptx used as template ({remaining[0]['rel_path']})"
            remaining = remaining[1:]
    if deck_path is None and mode in {"edit", "adapt"}:
        # any remaining/second pptx could be the starting deck
        if remaining:
            deck_path = remaining[0]["path"]
            deck_reason = f"fallback: second pptx treated as starting deck ({remaining[0]['rel_path']})"
            remaining = remaining[1:]
        elif template_path:
            deck_path = template_path
            deck_reason = "fallback: only pptx available, used as starting deck"

    warnings: list[str] = []
    exceptions: list[dict[str, Any]] = []
    if mode in {"edit", "adapt"} and deck_path is None:
        warnings.append("edit/adapt mode requested but no starting deck PPTX found; downgrading to build")
        exceptions.append(
            exception(
                "STARTING_DECK_MISSING",
                "Workorder asks for edit/adapt but no starting-deck PPTX was found under /input.",
                severity="error",
                effect="Cannot preserve source slides; deck will be built from the template instead.",
                mitigation="Recorded as partial; check that the case supplies editing/adaptation starting-deck.pptx.",
                where="intake.select_assets",
            )
        )
        mode = "build"
    if template_path is None:
        warnings.append("no template PPTX found; a neutral default 16:9 template will be generated at build time")
        exceptions.append(
            exception(
                "TEMPLATE_MISSING",
                "No target-template.pptx was found under /input.",
                severity="warning",
                effect="A neutral 16:9 default template is generated so the deck still opens and stays editable.",
                mitigation="Template inheritance checks compare against the generated fallback template and say so.",
                where="intake.select_assets",
            )
        )
    return {
        "template_path": template_path,
        "template_reason": template_reason,
        "template_is_starting_deck": bool(template_path and deck_path and template_path == deck_path),
        "starting_deck_path": deck_path,
        "starting_deck_reason": deck_reason,
        "mode": mode,
        "pptx_candidates": [f["rel_path"] for f in pptx_files],
        "warnings": warnings,
        "exceptions": exceptions,
    }


# ---------------------------------------------------------------------------
# Brief builder
# ---------------------------------------------------------------------------

def _collect_sources(files: list[dict[str, Any]], template_path: str | None, deck_path: str | None) -> list[dict[str, Any]]:
    skip_paths = {template_path, deck_path}
    sources: list[dict[str, Any]] = []
    order = {"pdf": 0, "docx": 1, "text": 2, "table": 3, "image": 4, "json": 5, "other": 6, "pptx": 7}
    candidates = [f for f in files if not f["is_metadata"] and f["path"] not in skip_paths and f["kind"] != "pptx"]
    candidates.sort(key=lambda f: (order.get(f["kind"], 9), -f["bytes"], natural_key(f["rel_path"])))
    for i, f in enumerate(candidates, start=1):
        sources.append(
            {
                "id": f"S{i}",
                "path": f["path"],
                "rel_path": f["rel_path"],
                "kind": f["kind"],
                "bytes": f["bytes"],
                "sha256": f["sha256"],
            }
        )
    return sources


def _find_case_file(input_dir: Path) -> Path | None:
    for candidate in [
        input_dir / "case.json",
        input_dir / "artifacts" / "case.json",
        input_dir / "task.json",
        input_dir / "challenge.json",
    ]:
        if candidate.is_file():
            return candidate
    matches = sorted(input_dir.rglob("case.json"))
    return matches[0] if matches else None


def _find_workorder_file(input_dir: Path) -> Path | None:
    preferred = [
        input_dir / "artifacts" / "slide-workorder.json",
        input_dir / "slide-workorder.json",
        input_dir / "artifacts" / "workorder.json",
        input_dir / "workorder.json",
    ]
    for candidate in preferred:
        if candidate.is_file():
            return candidate
    matches = sorted(input_dir.rglob("*workorder*.json"))
    return matches[0] if matches else None


def _find_file(input_dir: Path, names: list[str]) -> Path | None:
    for name in names:
        for base in [input_dir, input_dir / "artifacts", Path("/app")]:
            candidate = base / name
            if candidate.is_file():
                return candidate
    matches = sorted(input_dir.rglob(names[0].split("/")[-1]))
    return matches[0] if matches else None


def build_brief(
    input_dir: str | Path,
    work_dir: str | Path,
    overrides: dict[str, Any] | None = None,
) -> dict[str, Any]:
    input_root = Path(input_dir).resolve()
    work_root = Path(work_dir).resolve()
    work_root.mkdir(parents=True, exist_ok=True)
    overrides = overrides or {}

    files = discover_files(input_root)
    case_path = _find_case_file(input_root)
    material_path = _find_file(input_root, ["material.json", "artifacts/material.json"])
    workorder_path = _find_workorder_file(input_root)
    task_md_path = _find_file(input_root, ["task.md", "TASK.md", "instruction.md"])
    resources_yaml_path = _find_file(input_root, ["environment/resources.yaml", "resources.yaml", "environment/resources.yml"])

    case = read_json(case_path) if case_path else None
    material = read_json(material_path) if material_path else None
    workorder = read_json(workorder_path) if workorder_path else None
    task_md = read_text(task_md_path) if task_md_path else ""
    resources_yaml = read_text(resources_yaml_path) if resources_yaml_path else ""

    interpreted = interpret_workorder(
        workorder if isinstance(workorder, dict) else None,
        str(workorder_path) if workorder_path else "",
        case if isinstance(case, dict) else None,
        material if isinstance(material, dict) else None,
        task_md,
        input_root,
    )
    if overrides.get("mode"):
        interpreted["mode"] = overrides["mode"]
        interpreted["mode_source"] = "cli --mode override"
    if overrides.get("slides") is not None:
        interpreted["requested_slide_count"] = int(overrides["slides"])
        interpreted["slide_count_source"] = "cli --slides override"
    if overrides.get("template"):
        interpreted["template_path"] = str(Path(overrides["template"]).resolve())
        interpreted["template_source"] = "cli --template override"
    if overrides.get("starting_deck"):
        interpreted["starting_deck_path"] = str(Path(overrides["starting_deck"]).resolve())
        interpreted["starting_deck_source"] = "cli --starting-deck override"

    # no explicit mode: a starting deck under editing/ or adaptation/ (with no target template) means edit/adapt
    mode_explicit = bool(interpreted.get("mode_source")) and not str(interpreted.get("mode_source")).startswith("default(")
    if not mode_explicit and not overrides.get("mode"):
        pptx_files = [f for f in files if f["kind"] == "pptx"]
        editing_pptx = [f for f in pptx_files if any(seg in f["rel_path"].lower() for seg in ("editing/", "adaptation/"))]
        template_pptx = [f for f in pptx_files if "template" in f["rel_path"].lower() or "模板" in f["rel_path"]]
        if editing_pptx and not template_pptx:
            hint_mode = "adapt" if "adaptation/" in editing_pptx[0]["rel_path"].lower() else "edit"
            interpreted["mode"] = hint_mode
            interpreted["mode_source"] = f"heuristic: starting deck at {editing_pptx[0]['rel_path']} and no target-template.pptx; no explicit mode in workorder/case/task.md"
            interpreted["open_questions"].append(
                f"No explicit mode; inferred '{hint_mode}' from the presence of {editing_pptx[0]['rel_path']} (no template file). Override with --mode build if a fresh deck was actually requested."
            )

    assets = select_assets(
        files,
        interpreted,
        input_root,
        str(workorder_path) if workorder_path else "",
        interpreted["mode"],
    )
    interpreted["mode"] = assets["mode"]

    template_profile = None
    template_profile_path = None
    if assets["template_path"]:
        template_profile = profile_template(assets["template_path"])
        template_profile_path = work_root / "template_profile.json"
        write_json(template_profile_path, template_profile)

    deck_profile = None
    deck_profile_path = None
    deck_struct_profile = None
    deck_struct_profile_path = None
    if assets["starting_deck_path"]:
        deck_profile = summarize_deck(assets["starting_deck_path"])
        deck_profile_path = work_root / "starting_deck_profile.json"
        write_json(deck_profile_path, deck_profile)
        deck_struct_profile = profile_template(assets["starting_deck_path"])
        deck_struct_profile_path = work_root / "starting_deck_struct_profile.json"
        write_json(deck_struct_profile_path, deck_struct_profile)

    sources = _collect_sources(files, assets["template_path"], assets["starting_deck_path"])

    # language: only fall back to a default after looking at the actual instruction/material text
    if not interpreted.get("language") or str(interpreted.get("language_source") or "").startswith("default("):
        probe_bits = [task_md or ""]
        for payload in (case, material):
            if isinstance(payload, dict):
                for key in ("task", "instruction", "title", "paper_title", "topic", "subtitle", "language"):
                    v = payload.get(key)
                    if isinstance(v, str):
                        probe_bits.append(v)
        probe_bits.extend(Path(s["rel_path"]).stem for s in sources[:10])
        probe = " ".join(probe_bits)
        cjk_n = len(re.findall(r"[\u4e00-\u9fff]", probe))
        latin_n = len(re.findall(r"[A-Za-z]", probe))
        if cjk_n + latin_n >= 12:
            lang = "zh" if cjk_n >= 0.15 * (cjk_n + latin_n) else "en"
            interpreted["language"] = lang
            interpreted["language_source"] = f"inferred from task/case/material text + source names (cjk_chars={cjk_n}, latin_chars={latin_n})"

    case_id = None
    case_id_source = None
    for candidate_source, payload in [("case.json", case), ("workorder", workorder), ("material.json", material)]:
        if isinstance(payload, dict):
            for key in ("case_id", "caseId", "id", "task_id"):
                if payload.get(key):
                    case_id = str(payload[key])
                    case_id_source = f"{candidate_source}:{key}"
                    break
        if case_id:
            break
    if not case_id:
        case_id = input_root.name or "case"
        case_id_source = "input directory name"

    output_contract = _parse_output_contract(case) or [
        "case_id",
        "status",
        "editable_source",
        "export_artifact",
        "content_map",
        "compliance_checks",
        "exceptions",
    ]

    open_questions = list(interpreted.get("open_questions", []))
    exceptions: list[dict[str, Any]] = list(assets.get("exceptions", []))
    if not workorder:
        exceptions.append(
            exception(
                "WORKORDER_MISSING",
                "artifacts/slide-workorder.json was not found; contract fields were derived from case.json/task.md/defaults only.",
                severity="warning",
                effect="Mode, slide count and per-slide instructions may be incomplete.",
                mitigation="Open questions list what could not be determined; CLI flags or plan fields can override.",
                where="intake.build_brief",
            )
        )
    if not material:
        exceptions.append(
            exception(
                "MATERIAL_JSON_MISSING",
                "material.json was not found; source materials were discovered from file extensions.",
                severity="info",
                effect="Figure/table metadata mapping may be incomplete.",
                mitigation="All discovered PDF/text/table/image files are still indexed.",
                where="intake.build_brief",
            )
        )

    brief: dict[str, Any] = {
        "schema": "case-brief/v1",
        "generated_at": now_iso(),
        "case_id": case_id,
        "case_id_source": case_id_source,
        "input_dir": str(input_root.resolve()),
        "work_dir": str(work_root.resolve()),
        "mode": interpreted["mode"],
        "mode_source": interpreted.get("mode_source"),
        "requested_slide_count": interpreted.get("requested_slide_count"),
        "slide_count_source": interpreted.get("slide_count_source"),
        "slide_count_range": interpreted.get("slide_count_range"),
        "language": interpreted.get("language") or "zh",
        "language_source": interpreted.get("language_source") or "default(zh)",
        "audience": interpreted.get("audience"),
        "audience_source": interpreted.get("audience_source"),
        "time_budget_sec": interpreted.get("time_budget_sec"),
        "time_budget_source": interpreted.get("time_budget_source"),
        "time_budget_text": interpreted.get("time_budget_text"),
        "title": interpreted.get("title"),
        "title_source": interpreted.get("title_source"),
        "subtitle": interpreted.get("subtitle"),
        "footer": interpreted.get("footer"),
        "footer_source": interpreted.get("footer_source"),
        "template": {
            "path": assets["template_path"],
            "reason": assets["template_reason"],
            "profile_path": str(template_profile_path) if template_profile_path else None,
            "exists": bool(assets["template_path"]),
            "source": "starting_deck" if assets.get("template_is_starting_deck") else ("supplied_template" if assets["template_path"] else "generated_default"),
            "fingerprint": (template_profile or {}).get("fingerprint"),
            "slide_size_in": (template_profile or {}).get("slide_size_in"),
            "layout_count": len((template_profile or {}).get("layouts", [])),
        },
        "starting_deck": {
            "path": assets["starting_deck_path"],
            "reason": assets["starting_deck_reason"],
            "profile_path": str(deck_profile_path) if deck_profile_path else None,
            "struct_profile_path": str(deck_struct_profile_path) if deck_struct_profile_path else None,
            "fingerprint": (deck_struct_profile or {}).get("fingerprint"),
            "exists": bool(assets["starting_deck_path"]),
            "slide_count": (deck_profile or {}).get("slide_count"),
        },
        "pptx_candidates": assets.get("pptx_candidates", []),
        "sources": sources,
        "metadata_files": {
            "case_json": file_record(case_path) if case_path else None,
            "material_json": file_record(material_path) if material_path else None,
            "workorder_json": file_record(workorder_path) if workorder_path else None,
            "task_md": file_record(task_md_path) if task_md_path else None,
            "resources_yaml": file_record(resources_yaml_path) if resources_yaml_path else None,
        },
        "workorder": {
            "path": str(workorder_path) if workorder_path else None,
            "parsed": isinstance(workorder, dict),
            "interpreted": interpreted,
            "raw": workorder if isinstance(workorder, dict) else None,
        },
        "case": {
            "path": str(case_path) if case_path else None,
            "parsed": isinstance(case, dict),
            "raw": case if isinstance(case, dict) else None,
        },
        "material": {
            "path": str(material_path) if material_path else None,
            "parsed": isinstance(material, dict),
            "raw": material if isinstance(material, dict) else None,
        },
        "task_md": {
            "path": str(task_md_path) if task_md_path else None,
            "sha256": sha256_text(task_md) if task_md else None,
            "chars": len(task_md),
        },
        "resources_yaml": {
            "path": str(resources_yaml_path) if resources_yaml_path else None,
            "sha256": sha256_text(resources_yaml) if resources_yaml else None,
            "content": resources_yaml[:8000] if resources_yaml else None,
        },
        "output_contract": output_contract,
        "open_questions": open_questions,
        "exceptions": exceptions,
        "warnings": assets.get("warnings", []),
        "discovered_files": [
            {k: f[k] for k in ("path", "rel_path", "kind", "bytes", "sha256", "is_metadata")}
            for f in files
        ],
    }
    write_json(work_root / "case_brief.json", brief)
    return brief


def human_brief(brief: dict[str, Any]) -> str:
    """Compact human/agent-readable summary printed by `inspect`."""
    lines: list[str] = []
    lines.append(f"case_id: {brief['case_id']}  ({brief.get('case_id_source')})")
    lines.append(f"mode: {brief['mode']}  ({brief.get('mode_source')})")
    lines.append(f"requested_slide_count: {brief.get('requested_slide_count')}  ({brief.get('slide_count_source')})")
    if brief.get("slide_count_range"):
        lines.append(f"slide_count_range: {brief['slide_count_range']}")
    lines.append(f"language: {brief.get('language')}  audience: {brief.get('audience')}")
    if brief.get("time_budget_sec"):
        lines.append(f"time_budget_sec: {brief['time_budget_sec']}  ({brief.get('time_budget_source')}; {brief.get('time_budget_text')})")
    if brief.get("title"):
        lines.append(f"title hint: {brief['title']}  ({brief.get('title_source')})")
    tpl = brief.get("template", {})
    lines.append(f"template: {tpl.get('path')}  ({tpl.get('reason')})")
    deck = brief.get("starting_deck", {})
    lines.append(f"starting_deck: {deck.get('path')}  slides={deck.get('slide_count')}  ({deck.get('reason')})")
    wo = brief.get("workorder", {}).get("interpreted", {})
    lines.append(f"workorder instructions: {len(wo.get('slide_instructions', []))}")
    for item in wo.get("slide_instructions", []):
        lines.append(f"  - [{item.get('index')}] slides={item.get('slides')} action={item.get('action')}: {item.get('instruction')}")
    if wo.get("locked_slides"):
        lines.append(f"locked slides: {wo['locked_slides']}" + (f" (from instructions: {wo['locked_from_instructions']})" if wo.get("locked_from_instructions") else ""))
    if wo.get("unmapped"):
        lines.append(f"UNMAPPED workorder keys ({len(wo['unmapped'])}) — read them yourself and override with --mode/--slides/--template/--starting-deck if needed:")
        for u in wo["unmapped"][:15]:
            lines.append(f"  - {u.get('source')}: {str(u.get('value'))[:140]}")
    if wo.get("constraints"):
        lines.append("constraints:")
        for c in wo["constraints"][:10]:
            lines.append(f"  - {c}")
    lines.append(f"sources ({len(brief.get('sources', []))}):")
    for s in brief.get("sources", [])[:20]:
        lines.append(f"  {s['id']} [{s['kind']}] {s['rel_path']} ({s['bytes']} B)")
    if brief.get("open_questions"):
        lines.append("open questions:")
        for q in brief["open_questions"]:
            lines.append(f"  - {q}")
    if brief.get("exceptions"):
        lines.append("exceptions:")
        for e in brief["exceptions"]:
            lines.append(f"  - {e['code']} ({e['severity']}): {e['message']}")
    lines.append("output_contract fields: " + ", ".join(brief.get("output_contract", [])))
    return "\n".join(lines)
