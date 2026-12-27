#!/usr/bin/env python3
"""weekly-skill: paper -> academic deck. Two commands.

    python3 ppt.py inspect   # read /input, index the paper, write work/brief.md (+ print it)
    # ... you write work/deck.json (schema: SKILL.md section 3) ...
    python3 ppt.py build     # deck.json -> presentation.pptx + PDF + previews + result.json

The scripts do the mechanical work (template inheritance, text fitting, evidence
locators, numeric audit, PDF export, compliance report). You do the intellectual
work: read the paper, decide the storyline, write claim-style slides and a talk track.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import time
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_DIR = SCRIPT_DIR.parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from sslib import core, deck, evidence, finalize, intake, plan as planlib, render, versioning  # noqa: E402
from sslib.core import (  # noqa: E402
    DEFAULT_INPUT_DIR,
    DEFAULT_OUTPUT_DIR,
    DEFAULT_WORK_DIR,
    dedupe_exceptions,
    exception,
    now_iso,
    read_json,
    read_text,
    sha256_file,
    stdout_utf8,
    write_json,
    write_text,
)

SKILL_VERSION = core.SKILL_VERSION
ROLLBACK_HINT = "SLIDESKILL_ROLLBACK_HINT"
SKILL_ROOT = str(SKILL_DIR).replace("\\", "/")
ROLE_ALIASES = {
    "title": "cover", "cover": "cover", "opening": "cover",
    "toc": "agenda", "outline": "agenda", "agenda": "agenda", "overview": "agenda",
    "divider": "section", "section": "section", "part": "section",
    "intro": "background", "introduction": "background", "background": "background", "context": "background",
    "motivation": "background", "related": "background", "related work": "background",
    "problem": "gap", "gap": "gap", "challenge": "gap", "limitation-of-prior": "gap", "pain-point": "gap",
    "question": "question", "research-question": "question", "objective": "objective", "goal": "objective",
    "approach": "method", "method": "method", "methods": "method", "methodology": "method", "pipeline": "method",
    "framework": "method", "design": "method", "model": "method", "system": "method",
    "experiment": "result", "experiments": "result", "result": "result", "results": "result",
    "evaluation": "result", "finding": "result", "findings": "result",
    "figure": "figure", "chart": "figure", "demo": "figure",
    "table": "table", "comparison": "comparison", "compare": "comparison", "baseline": "comparison",
    "ablation": "result", "robustness": "result", "cost": "result",
    "discussion": "discussion", "analysis": "discussion", "interpretation": "discussion",
    "limitation": "limitation", "limitations": "limitation", "threats": "limitation",
    "conclusion": "conclusion", "conclusions": "conclusion", "summary": "conclusion", "takeaway": "conclusion",
    "future": "conclusion", "future-work": "conclusion", "outlook": "conclusion",
    "thanks": "closing", "thank-you": "closing", "closing": "closing", "q&a": "closing", "qa": "closing",
    "references": "references", "citation": "references", "bibliography": "references",
    "content": "content", "custom": "custom", "other": "content",
}


# ---------------------------------------------------------------------------
# Paths / state helpers
# ---------------------------------------------------------------------------

def resolve_paths(args) -> tuple[Path, Path, Path]:
    input_dir = Path(getattr(args, "input", None) or os.environ.get("SLIDESKILL_INPUT") or DEFAULT_INPUT_DIR)
    work_dir = Path(getattr(args, "work", None) or os.environ.get("SLIDESKILL_WORK") or DEFAULT_WORK_DIR)
    output_dir = Path(getattr(args, "output", None) or os.environ.get("SLIDESKILL_OUTPUT") or DEFAULT_OUTPUT_DIR)
    return input_dir, work_dir, output_dir


def state_path(work_dir: Path) -> Path:
    return work_dir / "state.json"


def load_state(work_dir: Path) -> dict[str, Any]:
    state = read_json(state_path(work_dir), default=None)
    if not isinstance(state, dict):
        state = {}
    state.setdefault("schema", "academic-slides-state/v1")
    state.setdefault("skill", {"name": "weekly-skill", "version": SKILL_VERSION, "dir": SKILL_ROOT})
    state.setdefault("created_at", now_iso())
    state.setdefault("timeline", [])
    state.setdefault("exceptions", [])
    state.setdefault("events", [])
    return state


def save_state(work_dir: Path, state: dict[str, Any]) -> None:
    state["updated_at"] = now_iso()
    write_json(state_path(work_dir), state)


def add_exceptions(work_dir: Path, items: list[dict[str, Any]] | None) -> None:
    if not items:
        return
    state = load_state(work_dir)
    state["exceptions"] = dedupe_exceptions(list(state.get("exceptions", [])) + [i for i in items if isinstance(i, dict)])
    save_state(work_dir, state)


def add_events(work_dir: Path, items: list[dict[str, Any]] | None) -> None:
    if not items:
        return
    state = load_state(work_dir)
    state["events"] = list(state.get("events", [])) + [i for i in items if isinstance(i, dict)]
    save_state(work_dir, state)


def timer(work_dir: Path, stage: str) -> core.Timer:
    return core.Timer(state_path(work_dir)).stage(stage)


def fix_rollback_hints(work_dir: Path, output_dir: Path) -> None:
    command_prefix = f"python3 {SKILL_ROOT}/scripts/ppt.py"
    for path in [work_dir / "change_records.json", output_dir / "change_records.json"]:
        data = read_json(path)
        if not isinstance(data, dict):
            continue
        changed = False
        for rnd in data.get("rounds", []):
            rc = rnd.get("rollback_command")
            if isinstance(rc, str) and (ROLLBACK_HINT in rc or rc.startswith("python3 <SKILL_DIR>")):
                rnd["rollback_command"] = rc.replace(ROLLBACK_HINT, command_prefix).replace("python3 <SKILL_DIR>", command_prefix)
                changed = True
        if changed:
            write_json(path, data)


def _rel(path: str | Path, base: Path) -> str:
    try:
        return str(Path(path).relative_to(base)).replace("\\", "/")
    except Exception:
        return str(path)


def ensure_deps() -> dict[str, Any]:
    """Best-effort: install python-pptx / pymupdf / pillow when missing (short timeout) and
    locate LibreOffice. Never raises; the outcome is printed once by `inspect`."""
    def has(mod: str) -> bool:
        try:
            return core.module_version(mod) is not None
        except Exception:
            return False

    out: dict[str, Any] = {"installed": [], "missing": [], "soffice": None}
    missing: list[str] = []
    if not has("pptx"):
        missing.append("python-pptx")
    if not has("pymupdf") and not has("fitz"):
        missing.append("pymupdf")
    if not has("PIL"):
        missing.append("pillow")
    if missing and sys.executable:
        run = core.run_cmd([sys.executable, "-m", "pip", "install", "--quiet", "--disable-pip-version-check", "--timeout", "30", *missing], timeout=120)
        out["installed"] = missing if run.get("ok") else []
        out["install_stderr"] = (run.get("stderr") or "")[-300:]
    if not has("pptx"):
        out["missing"].append("python-pptx")
    if not has("pymupdf") and not has("fitz"):
        out["missing"].append("pymupdf")
    if not has("PIL"):
        out["missing"].append("pillow")
    out["soffice"] = core.find_soffice()
    return out


# ---------------------------------------------------------------------------
# Result skeletons (result-first: a contract-shaped result.json exists from inspect on)
# ---------------------------------------------------------------------------

def _contract_fields(brief: dict[str, Any]) -> list[str]:
    fields: list[str] = []
    for f in list(brief.get("output_contract") or []) + core.OUTPUT_CONTRACT_FIELDS:
        if str(f).strip() and str(f) not in fields:
            fields.append(str(f))
    return fields


def write_result_skeleton(output_dir: Path, brief: dict[str, Any], stage: str) -> dict[str, Any]:
    output_dir.mkdir(parents=True, exist_ok=True)
    result: dict[str, Any] = {f: None for f in _contract_fields(brief)}
    result.update(
        {
            "schema": "academic-slides-result/v1",
            "case_id": brief.get("case_id"),
            "status": "partial",
            "status_reason": f"result-first skeleton written by `{stage}`; the deck has not been built and finalized yet",
            "generated_at": now_iso(),
            "editable_source": {"path": str(output_dir / "presentation.pptx"), "exists": False, "sha256": None},
            "export_artifact": {"exists": False, "path": None},
            "content_map": [],
            "slides": [],
            "compliance_checks": {"schema": "compliance/v1", "generated_at": now_iso(), "overall": "pending", "summary": {"pass": 0, "warn": 0, "fail": 0, "skipped": 0}, "checks": []},
            "exceptions": [exception("RESULT_SKELETON", f"No deck has been built yet (stage: {stage}).", severity="info", effect="Deliverable fields are null until build runs.", mitigation="Write work/deck.json and run `ppt.py build`.", where="ppt.write_result_skeleton")],
            "provenance": {"skill": {"name": "weekly-skill", "version": SKILL_VERSION, "dir": SKILL_ROOT}, "generated_by": f"ppt.py {stage} (result-first skeleton)"},
        }
    )
    write_json(output_dir / "result.json", result)
    return result


def write_post_build_result(output_dir: Path, brief: dict[str, Any], reason: str) -> dict[str, Any]:
    """Checkpoint right after build: an openable PPTX exists even if export/finalize never finish."""
    output_dir.mkdir(parents=True, exist_ok=True)
    pptx = output_dir / "presentation.pptx"
    pdf = output_dir / "presentation.pdf"
    result: dict[str, Any] = {f: None for f in _contract_fields(brief)}
    result.update(
        {
            "case_id": brief.get("case_id"),
            "status": "partial",
            "status_reason": reason,
            "generated_at": now_iso(),
            "editable_source": {"path": str(pptx), "exists": pptx.is_file(), "sha256": sha256_file(pptx) if pptx.is_file() else None},
            "export_artifact": {"exists": pdf.is_file(), "path": str(pdf) if pdf.is_file() else None},
            "content_map": [],
            "compliance_checks": {"schema": "compliance/v1", "generated_at": now_iso(), "overall": "pending", "summary": {"pass": 0, "warn": 0, "fail": 0, "skipped": 0}, "checks": []},
            "exceptions": [exception("POST_BUILD_CHECKPOINT", reason, severity="info", effect="Compliance report not yet generated.", mitigation="finalize replaces this file.", where="ppt.write_post_build_result")],
            "provenance": {"skill": {"name": "weekly-skill", "version": SKILL_VERSION, "dir": SKILL_ROOT}, "generated_by": "ppt.py build (post-build checkpoint)"},
        }
    )
    write_json(output_dir / "result.json", result)
    return result


# ---------------------------------------------------------------------------
# inspect
# ---------------------------------------------------------------------------

def _units_by_page(index: dict[str, Any]) -> dict[str, dict[int, list[dict]]]:
    out: dict[str, dict[int, list[dict]]] = {}
    for u in index.get("units", []):
        if u.get("page") is None:
            continue
        out.setdefault(u.get("source_id"), {}).setdefault(int(u["page"]), []).append(u)
    for pages in out.values():
        for units in pages.values():
            units.sort(key=lambda u: ((u.get("bbox") or [0, 0, 0, 0])[1], (u.get("bbox") or [0, 0, 0, 0])[0]))
    return out


def write_paper_txt(brief: dict[str, Any], index: dict[str, Any], work_dir: Path) -> tuple[Path, int]:
    """Full source text with page markers, in reading order, for the model to read selectively."""
    lines: list[str] = []
    src_names = {s["id"]: s for s in index.get("sources", [])}
    by_page = _units_by_page(index)
    # PDFs first (in source order), then other sources
    order = [s["id"] for s in index.get("sources", [])]
    for sid in order:
        src = src_names.get(sid, {})
        pages = by_page.get(sid, {})
        name = Path(str(src.get("path") or src.get("rel_path") or sid)).name
        if pages:
            lines.append(f"===== SOURCE {sid}: {name} ({len(pages)} pages) =====")
            for pno in sorted(pages):
                lines.append(f"[p.{pno}]")
                for u in pages[pno]:
                    kind = u.get("kind")
                    text = str(u.get("text") or "").strip()
                    if not text:
                        continue
                    tag = f"<{kind}>" if kind in {"heading", "figure_caption", "table_caption"} else ""
                    lines.append(f"{tag}{text}")
                lines.append("")
        else:
            units = [u for u in index.get("units", []) if u.get("source_id") == sid]
            if units:
                lines.append(f"===== SOURCE {sid}: {name} =====")
                for u in units:
                    lines.append(str(u.get("text") or ""))
                lines.append("")
    text = "\n".join(lines)
    path = work_dir / "paper.txt"
    write_text(path, text)
    return path, len(text)


def write_reading_pack(index: dict[str, Any], figs: dict[str, Any], work_dir: Path) -> Path:
    """A compact, deterministic source-navigation pack; never a generated deck draft."""
    source_kind = {s["id"]: str(s.get("kind") or "") for s in index.get("sources", [])}
    categories = [
        ("question", "Research question and gap", re.compile(r"abstract|introduction|background|related work|摘要|引言|背景|研究问题", re.I), 6),
        ("method", "Method and experimental design", re.compile(r"method|approach|model|architecture|experiment|方法|模型|架构|实验", re.I), 8),
        ("result", "Results and interpretation", re.compile(r"result|evaluation|analysis|结果|评估|分析", re.I), 12),
        ("boundary", "Limitations, discussion and conclusion", re.compile(r"limitation|discussion|conclusion|future|局限|讨论|结论|后续", re.I), 8),
    ]
    units = [u for u in index.get("units", []) if source_kind.get(u.get("source_id")) in {"pdf", "txt", "text", "md", "markdown"} and u.get("kind") in {"paragraph", "figure_caption", "table_caption"} and str(u.get("text") or "").strip()]
    lines = [
        "# Reading pack — source navigation, not a deck draft",
        "",
        "Deterministically selected source excerpts. Read this first to locate the question, method, main results and boundaries; then verify the relevant pages in `paper.txt` before writing numbers or `support_quote`. Excerpts may be truncated and are not a substitute for the paper context.",
        "",
    ]
    for key, title, section_re, limit in categories:
        candidates = []
        for pos, u in enumerate(units):
            section = str(u.get("section") or "")
            text = str(u.get("text") or "")
            if not section_re.search(section + " " + text[:90]):
                continue
            nums = len(core.extract_numbers(text))
            exhibit_refs = len(re.findall(r"\b(?:fig(?:ure)?|table)\s*\d+|图\s*\d+|表\s*\d+", text, re.I))
            claim_terms = len(re.findall(r"\b(?:we propose|we show|outperform|achieve|improve|limit|however)\b|本文|提出|结果|优于|限制", text, re.I))
            priority = (3 if key == "result" and nums else 0) + min(nums, 3) + 2 * min(exhibit_refs, 2) + min(claim_terms, 2)
            if key == "question" and pos < 3:
                priority += 3
            candidates.append((-priority, pos, u))
        chosen = sorted(sorted(candidates)[:limit], key=lambda item: item[1])
        if not chosen:
            continue
        lines.extend([f"## {title}", ""])
        for _, _, u in chosen:
            loc = evidence.locator_string(u)
            text = core.truncate(core.norm_text(u.get("text")), 700)
            lines.append(f"- **{loc}** [{u.get('id')}] {text}")
        lines.append("")

    figures = figs.get("figures") or []
    if figures:
        lines.extend(["## Figure and table exhibits", ""])
        for f in figures:
            caption = core.truncate(core.norm_text(f.get("caption")), 500)
            lines.append(f"- **{f.get('label') or f.get('id')}** [{f.get('id')}] p.{f.get('page')} — {caption or '(no caption; inspect the extracted image)'}")
        for t in figs.get("data_tables") or []:
            lines.append(f"- **{t.get('name') or t.get('id')}** [{t.get('id')}] — native structured data, {len(t.get('rows') or [])} rows; inspect headers/rows in `figure_index.json`.")
        lines.append("")
    lines.extend(["## Key numeric passages", ""])
    numeric = [u for u in units if u.get("kind") == "paragraph" and core.extract_numbers(str(u.get("text") or ""))]
    numeric = sorted(numeric, key=lambda u: (-len(core.extract_numbers(str(u.get("text") or ""))), str(u.get("id"))))[:12]
    for u in numeric:
        lines.append(f"- **{evidence.locator_string(u)}** [{u.get('id')}] {core.truncate(core.norm_text(u.get('text')), 500)}")
    lines.append("")
    path = work_dir / "reading_pack.md"
    write_text(path, "\n".join(lines))
    return path


def write_brief_md(brief: dict[str, Any], index: dict[str, Any], figs: dict[str, Any], template_profile: dict[str, Any], work_dir: Path, paper_path: Path, paper_chars: int) -> str:
    L: list[str] = []
    mode = brief.get("mode") or "build"
    L.append(f"# Brief — case `{brief.get('case_id')}`")
    L.append("")
    L.append(f"- **mode**: `{mode}`  |  **language**: {brief.get('language') or 'zh'}  |  **audience**: {brief.get('audience') or 'not specified'}")
    if brief.get("time_budget_sec"):
        sec = int(brief["time_budget_sec"])
        L.append(f"- **presentation time budget**: **{sec // 60} min {sec % 60} s** ({brief.get('time_budget_source')}); give every slide `time` (seconds), prioritising the main results. `build` checks the sum.")
    req = brief.get("requested_slide_count")
    if req is not None:
        L.append(f"- **slide count**: exactly **{req}** (the workorder fixes it; fewer or more makes the result partial)")
    else:
        L.append("- **slide count**: not fixed by the workorder (choose what the material supports; 8–14 is typical)")
    tp = brief.get("template") or {}
    if tp.get("path"):
        prof = template_profile or {}
        layouts = prof.get("layouts") or []
        size = prof.get("slide_size_in") or []
        L.append(f"- **template**: `{Path(tp['path']).name}`" + (f" ({size[0]:g}×{size[1]:g} in) " if len(size) == 2 else " ") + "— masters, theme, fonts and slide size are inherited automatically; you never restyle them")
        if layouts:
            parts = []
            for lo in layouts:
                phs = [p.get("type", "") for p in lo.get("placeholders", []) if p.get("type") not in {"DATE", "FOOTER", "SLIDE_NUMBER"}]
                parts.append(f"`{lo.get('name')}`[{','.join(phs)}]")
            L.append(f"  - layouts: {' · '.join(parts)}")
    sd = brief.get("starting_deck") or {}
    if sd.get("exists"):
        prof = read_json(work_dir / "starting_deck_profile.json")
        slides = (prof or {}).get("slides") or []
        L.append(f"- **starting deck**: `{Path(sd['path']).name}` — {sd.get('slide_count')} slides")
        for s in slides[:40]:
            L.append(f"  - {s.get('index')}: {_short(s.get('title'), 70)}" + (f"  ({s.get('picture_count', 0)} pic)" if s.get("picture_count") else ""))
        locked = ((brief.get("workorder") or {}).get("interpreted") or {}).get("locked_slides") or []
        if locked:
            L.append(f"  - **locked slides** (must stay unchanged): {locked}")
        L.append(f"  - mode `{mode}`: " + ("rebuild every slide on the target template, seeding content from the starting deck" if mode == "adapt" and (brief.get("template") or {}).get("path") and Path(str((brief.get("template") or {}).get("path"))).resolve() != Path(str(sd.get("path"))).resolve() else "edit the starting deck in place; untouched slides are kept"))
    wo = ((brief.get("workorder") or {}).get("interpreted") or {})
    instr = wo.get("slide_instructions") or []
    if instr:
        L.append(f"- **workorder instructions** ({len(instr)}) — every one must be satisfied; tag the slide that fulfils each with `\"instruction\": <n>`:")
        for it in instr:
            raw_idx = ((it.get("raw") or {}).get("index"))
            target = f"slide {raw_idx}" if raw_idx is not None else "any slide"
            L.append(f"  - [{it.get('index')}] ({target}) `{it.get('action')}`: {_short(it.get('instruction') or it.get('detail'), 200)}")
    L.append(f"- **output contract**: {', '.join(brief.get('output_contract') or core.OUTPUT_CONTRACT_FIELDS)}")
    L.append("")

    # ---- paper ----
    stats = index.get("stats", {}) or {}
    srcs = index.get("sources", []) or []
    pdf_srcs = [s for s in srcs if s.get("kind") == "pdf"]
    L.append("## Sources")
    for s in srcs:
        name = Path(str(s.get("rel_path") or s.get("path") or s.get("id"))).name
        extra = ""
        if s.get("kind") == "pdf" and s.get("pages"):
            extra = f" — {s['pages']} pages"
        L.append(f"- `{s['id']}` {name}{extra}")
    L.append("")
    # sections: numbered headings and the standard unnumbered ones only — bold table rows and
    # author lines are also detected as "headings" by the extractor and would just be noise here
    sections = stats.get("sections") or []
    sec_pages: dict[str, set[int]] = {}
    for u in index.get("units", []):
        if u.get("kind") == "heading" and u.get("page") is not None:
            name = str(u.get("text") or "").strip()
            if _is_section_heading(name):
                sec_pages.setdefault(name, set()).add(int(u["page"]))
    if sec_pages:
        L.append("## Paper outline (section → page)")
        for sec, pages in sec_pages.items():
            L.append(f"- p.{','.join(str(p) for p in sorted(pages))}  {_short(sec, 80)}")
        L.append("")
    # figures
    figures = figs.get("figures", []) or []
    if figures:
        L.append("## Figures (use the id in `\"figure\": \"...\"`; the image is extracted for you, aspect ratio kept)")
        for f in figures:
            px = f.get("pixel_size") or []
            cap = _short(f.get("caption"), 110) if f.get("caption") else "(no caption)"
            where = f"p.{f['page']}" if f.get("page") else Path(str(f.get("file") or "")).name
            L.append(f"- `{f['id']}`  {f.get('label') or f.get('method')}  {where}  {px[0] if px else '?'}×{px[1] if px else '?'}px  — {cap}")
        L.append("")
    tables = [t for t in (figs.get("tables", []) or []) if not _is_intext_reference(t.get("caption"))]
    data_tables = figs.get("data_tables", []) or []
    if tables or data_tables:
        L.append("## Tables")
        for t in tables:
            rows = "structured rows available" if t.get("structured") else "caption only (quote numbers from the text, or build an inline table from the paper's stated values)"
            L.append(f"- `{t['id']}`  {t.get('label')}  p.{t.get('page')}  — {_short(t.get('caption'), 100)}  [{rows}]")
        for t in data_tables:
            hdr = t.get("headers") or []
            nrows = len(t["rows"]) if isinstance(t.get("rows"), list) else (t.get("rows") or "?")
            L.append(f"- `{t['id']}`  {t.get('name')}  ({nrows} rows × {len(hdr)} cols; headers: {', '.join(map(str, hdr))})  — render natively with `\"table\": \"{t['id']}\"` or pick rows into an inline table")
        L.append("")
    # key numbers: aggregate numeric tokens across units (most frequent first)
    nums = _key_numbers(index)
    if nums:
        L.append("## Key numbers (quote exactly; the build audits every number on a slide against the pages you cite)")
        for tok, cnt, loc in nums[:28]:
            L.append(f"- `{tok}` ×{cnt}  e.g. {loc}")
        L.append("")
    L.append("## Reading pack and full text")
    L.append("`reading_pack.md` is a deterministic source-navigation pack: question, method, results, boundaries and figure/table exhibits with page locators. It is not a generated deck draft.")
    L.append(f"`{_rel(paper_path, work_dir.parent)}` ({paper_chars:,} chars) is the full source text. Every page starts with a `[p.N]` marker; headings are tagged `<heading>`. Read the pages that carry the methods/results before writing numbers or verbatim `support_quote`.")
    L.append("")
    L.append("## Next")
    L.append("1. Read `reading_pack.md`, then the relevant method/results pages in `paper.txt`; the pack locates passages but does not replace their context.")
    L.append("2. Write `work/deck.json` following SKILL.md §3 — one entry per slide, exact slide count, `\"source\"` locators for every claim that carries a number.")
    L.append(f"3. Run `python3 {SKILL_ROOT}/scripts/ppt.py build`.")
    text = "\n".join(L)
    write_text(work_dir / "brief.md", text)
    return text


def _short(s: Any, n: int) -> str:
    s = re.sub(r"\s+", " ", str(s or "")).strip()
    return s if len(s) <= n else s[: n - 1] + "…"


_SECTION_HEADING_RE = re.compile(r"^\s*(?:\d+(?:\.\d+)*\s+\S.*|[IVX]+\.\s+\S.*)$")
_STANDARD_HEADINGS = {"abstract", "introduction", "background", "related work", "conclusion", "conclusions", "discussion", "references", "acknowledgments", "acknowledgements", "appendix", "summary", "methods", "method", "experiments", "results"}


def _is_section_heading(name: str) -> bool:
    if _SECTION_HEADING_RE.match(name):
        return True
    key = re.sub(r"[^a-z ]", "", name.lower()).strip()
    return key in _STANDARD_HEADINGS


_INTEXT_REF_RE = re.compile(r"^\s*(?:Table|Figure|Fig\.)\s*\d+\s+(?:summarizes|shows|presents|lists|compares|reports|illustrates|gives|describes|contains|provides)\b", re.I)


def _is_intext_reference(caption: Any) -> bool:
    return bool(_INTEXT_REF_RE.match(str(caption or "")))


def _key_numbers(index: dict[str, Any], max_items: int = 40) -> list[tuple[str, int, str]]:
    """(token, occurrences, first locator) over paragraph/caption/table-row units, years excluded."""
    agg: dict[str, list] = {}
    for u in index.get("units", []):
        if u.get("kind") in {"heading", "metadata"}:
            continue
        loc = evidence.locator_string(u)
        for raw in u.get("numbers") or []:
            tok = str(raw).strip()
            if not tok or core.is_year_like(core._normalise_number_token(tok)):
                continue
            if re.fullmatch(r"\d{1,2}", tok):
                continue        # bare small integers ("4 methods", "3 windows") are not headline numbers
            a = agg.setdefault(tok, [0, loc, 0])
            a[0] += 1
            a[2] += u.get("chars") or len(u.get("text") or "")
    out = [(t, v[0], v[1]) for t, v in agg.items()]
    out.sort(key=lambda x: (-x[1], x[2], x[0]))
    return out[:max_items]


def cmd_inspect(args) -> int:
    input_dir, work_dir, output_dir = resolve_paths(args)
    work_dir.mkdir(parents=True, exist_ok=True)
    if not input_dir.exists():
        print(f"ERROR: input directory not found: {input_dir}")
        return 2
    deps = ensure_deps()
    if deps["installed"]:
        print(f"[installed missing runtime packages: {', '.join(deps['installed'])}]")
    if deps["missing"]:
        print(f"ERROR: required Python packages are missing and could not be installed: {', '.join(deps['missing'])}. Install them (pip install …) and rerun inspect.")
        return 3
    overrides = {"mode": getattr(args, "mode", None), "slides": getattr(args, "slides", None), "template": getattr(args, "template", None), "starting_deck": getattr(args, "starting_deck", None)}
    t0 = time.time()
    with timer(work_dir, "inspect"):
        brief = intake.build_brief(input_dir, work_dir, overrides)
    state = load_state(work_dir)
    state.update({"case_id": brief.get("case_id"), "mode": brief.get("mode"), "input_dir": str(input_dir), "work_dir": str(work_dir), "deps": deps})
    save_state(work_dir, state)
    add_exceptions(work_dir, brief.get("exceptions"))
    with timer(work_dir, "prepare"):
        res = evidence.build_evidence_index(brief, work_dir)
    idx, figs = res["index"], res["figures"]
    add_exceptions(work_dir, idx.get("exceptions"))
    st = load_state(work_dir)
    st["prepared_at"] = now_iso()
    st["prepare_stats"] = idx.get("stats", {})
    save_state(work_dir, st)
    paper_path, paper_chars = write_paper_txt(brief, idx, work_dir)
    write_reading_pack(idx, figs, work_dir)
    template_profile = read_json(work_dir / "template_profile.json")
    brief_md = write_brief_md(brief, idx, figs, template_profile, work_dir, paper_path, paper_chars)
    if not (output_dir / "result.json").is_file() or getattr(args, "force_result", False):
        write_result_skeleton(output_dir, brief, "inspect")
    stdout_utf8()
    print(brief_md)
    print(f"[inspect: {len(idx.get('units', []))} evidence units, {len(figs.get('figures', []))} figures, {time.time() - t0:.1f}s; result.json skeleton written to {_rel(output_dir, work_dir.parent)}]")
    if not deps.get("soffice"):
        print("[warn] LibreOffice (soffice) not found: the PPTX will still build, but there will be no PDF/previews and status=partial. If the runtime has an office-renderer, convert presentation.pptx with it and pass `build --pdf-source PATH`.]")
    return 0


# ---------------------------------------------------------------------------
# deck.json -> slide_plan.json
# ---------------------------------------------------------------------------

PAGE_RE = re.compile(r"(?:\bp{1,2}\.?\s*|page\s+|第\s*)(\d{1,3})", re.I)
FIG_RE = re.compile(r"(?:\bfig(?:ure)?s?\.?\s*|图\s*)(\d{1,2})", re.I)
TAB_RE = re.compile(r"(?:\btables?\s*(?:no\.?\s*)?|表\s*)(\d{1,2})", re.I)
SEC_RE = re.compile(r"(?:§\s*|sec(?:tion)?s?\.?\s*)(\d+(?:\.\d+)*)", re.I)
# "Stage 1:", "Step 2 -", "Phase 3.", "第2步：", "STEP 4 " — structural ordinals, not data; the card
# renderer already prints STEP n / KEY n, and the numeric audit must not count them as claims.
ORDINAL_PREFIX_RE = re.compile(r"^\s*(?:step|stage|phase|part|阶段|第\s*[一二三四五六七八九十\d]+\s*步)\s*[一二三四五六七八九十\d]*\s*[:：.\-—–)]\s*", re.I)
ORDINAL_ONLY_RE = re.compile(r"^\s*(?:step|stage|phase|part|阶段)\s*[一二三四五六七八九十\d]+\s*", re.I)


def _strip_ordinal(text: str) -> tuple[str, bool]:
    m = ORDINAL_PREFIX_RE.match(text)
    if m:
        rest = text[m.end():].strip()
        return (rest, True) if rest else (text, False)
    m = ORDINAL_ONLY_RE.match(text)
    if m:
        rest = text[m.end():].strip()
        # only when what follows is clearly a sentence (not "Stage 2 of 3")
        if rest and re.match(r"[A-Za-z\u4e00-\u9fff]", rest) and not re.match(r"^(?:of|/)\b", rest, re.I):
            return rest, True
    return text, False


def _as_list(v: Any) -> list[Any]:
    if v is None:
        return []
    if isinstance(v, list):
        return v
    if isinstance(v, (str, int, float)):
        return [v]
    return list(v)


def _to_bullet(b: Any) -> tuple[str, Any]:
    """Return (text, source) from a bullet that may be a string or {text, source}."""
    if isinstance(b, dict):
        text = str(b.get("text") or b.get("point") or b.get("content") or "").strip()
        src = b.get("source") or b.get("support_quote") or b.get("src") or b.get("evidence") or b.get("cite") or b.get("ref")
        return text, src
    return str(b).strip(), None


def norm_claim(v: Any) -> str:
    if isinstance(v, dict):
        v = v.get("text")
    return core.norm_text(str(v or "")) if v else ""


class Converter:
    def __init__(self, ctx: dict[str, Any]):
        self.ctx = ctx
        self.brief = ctx["brief"]
        self.index = ctx["index"]
        self.figs = ctx["figs"]
        self.units_by_id = evidence.index_units_by_id(self.index)
        self.figures_by_id = {f["id"]: f for f in self.figs.get("figures", [])}
        self.tables_by_id = {t["id"]: t for t in self.figs.get("tables", [])}
        self.data_by_id = {t["id"]: t for t in self.figs.get("data_tables", [])}
        pdf_srcs = {s["id"] for s in self.index.get("sources", []) if s.get("kind") == "pdf"}
        self.pages: dict[tuple[str, int], list[str]] = {}
        self.sections: dict[str, list[str]] = {}
        self.by_source: dict[str, list[str]] = {}
        self.source_names: dict[str, str] = {}
        self.source_kinds: dict[str, str] = {}
        for s in self.index.get("sources", []):
            self.source_kinds[s["id"]] = str(s.get("kind") or "")
            p = Path(str(s.get("rel_path") or s.get("path") or ""))
            if p.stem:
                self.source_names[p.stem.lower()] = s["id"]
            if p.name:
                self.source_names[p.name.lower()] = s["id"]
        for u in self.index.get("units", []):
            self.by_source.setdefault(u.get("source_id"), []).append(u["id"])
            if u.get("source_id") in pdf_srcs and u.get("page") is not None:
                self.pages.setdefault((u["source_id"], int(u["page"])), []).append(u["id"])
            sec = str(u.get("section") or "").strip()
            if sec:
                self.sections.setdefault(sec, []).append(u["id"])
        self.meta_ids = [u["id"] for u in self.index.get("units", []) if u.get("source_id") == "META"][:4]
        self.starting_slides: dict[int, dict[str, Any]] = {}
        sp = read_json(Path(ctx.get("work_dir", ".")) / "starting_deck_profile.json") if ctx.get("work_dir") else None
        for s in (sp or {}).get("slides") or []:
            try:
                self.starting_slides[int(s.get("index"))] = s
            except Exception:
                pass
        self.report: dict[str, Any] = {"unresolved_sources": [], "unknown_figures": [], "role_aliases": {}, "dropped_fields": [], "stripped_ordinals": [], "auto_claim": [], "auto_evidence": []}

    def infer_role(self, src_slide: int | None, default: str = "content") -> str:
        """Role of an existing starting-deck slide, from its layout and title."""
        s = self.starting_slides.get(int(src_slide)) if src_slide else None
        if not s:
            return default
        layout = str(s.get("layout") or "").lower()
        title = str(s.get("title") or "").lower()
        if re.search(r"thank|thanks|q\s*&\s*a|question|谢谢|感谢|讨论", title):
            return "closing"
        if "title slide" in layout or src_slide == 1:
            return "cover"
        if "section" in layout or "section header" in layout:
            return "section"
        if re.search(r"^(?:outline|overview|agenda|toc|目录|提纲)\b", title):
            return "agenda"
        if re.search(r"^(?:conclusion|summary|takeaway|结论|总结)", title):
            return "conclusion"
        if re.search(r"^(?:method|approach|方法)", title):
            return "method"
        if re.search(r"^(?:result|results|experiment|结果|实验)", title):
            return "result"
        return default

    # -- evidence resolution ------------------------------------------------
    def resolve(self, src: Any, where: str = "") -> list[str]:
        """Human locator(s) -> evidence unit ids. Never raises; unknown -> []."""
        if src is None or src == "":
            return []
        out: list[str] = []

        def add(ids):
            for i in ids or []:
                if i and i not in out:
                    out.append(i)

        for item in _as_list(src):
            if isinstance(item, dict):
                item = item.get("id") or item.get("source") or item.get("text") or ""
            s = str(item).strip()
            if not s:
                continue
            if s in self.units_by_id:            # already an id
                add([s])
                continue
            if s in self.figures_by_id:
                add([self.figures_by_id[s].get("caption_evidence_id")])
                continue
            if s in self.tables_by_id:
                add([self.tables_by_id[s].get("caption_evidence_id")])
                continue
            if s in self.data_by_id:
                dt = self.data_by_id[s]
                add([u["id"] for u in self.index.get("units", []) if u.get("source_id") == dt.get("source_id")][:40])
                continue
            if s.lower() in self.source_names:      # a source file name such as "results.csv" / "paper"
                add(self.by_source.get(self.source_names[s.lower()], [])[:40])
                continue
            before = len(out)
            # Verbatim quotes must be matched before punctuation/locator stripping.
            # Otherwise parentheses and decimal section-like tokens turn an exact quote
            # into a fuzzy search that can accidentally cite deck.json itself.
            if len(s) >= 14:
                exact_quote = self._quote_units(s, exact_only=True)
                if exact_quote:
                    add(exact_quote)
                    continue
            rest = s
            for m in PAGE_RE.finditer(s):
                add(self._page_units(int(m.group(1))))
            for m in FIG_RE.finditer(s):
                add(self._label_units("figure", m.group(1)))
            for m in TAB_RE.finditer(s):
                add(self._label_units("table", m.group(1)))
            for m in SEC_RE.finditer(s):
                add(self._section_units(m.group(1)))
            rest = PAGE_RE.sub(" ", FIG_RE.sub(" ", TAB_RE.sub(" ", SEC_RE.sub(" ", s))))
            rest = re.sub(r"[\s,;，；/|()（）\[\]]+", " ", rest).strip()
            # section names like "Introduction", "Methods", "结论"
            if rest and len(rest) <= 40 and rest.lower() not in {"abstract", "paper", "source", "fig", "table"}:
                hit = [sec for sec in self.sections if rest.lower() in sec.lower()]
                for sec in hit[:2]:
                    add(self.sections[sec][:8])
            # a quote (>= 14 chars): find the unit that contains it
            if len(rest) >= 14:
                add(self._quote_units(rest))
            if rest.lower() == "abstract":
                add([u["id"] for u in self.index.get("units", []) if u.get("kind") == "paragraph" and u.get("page") == 1][:6])
            if len(out) == before:
                self.report["unresolved_sources"].append({"where": where, "source": s})
        return out

    def _page_units(self, pno: int) -> list[str]:
        ids: list[str] = []
        for (sid, p), lst in self.pages.items():
            if p == pno:
                ids.extend(lst)
        return ids

    def _label_units(self, kind: str, num: str) -> list[str]:
        table = self.figures_by_id if kind == "figure" else self.tables_by_id
        for item in table.values():
            lab = str(item.get("label") or "")
            if re.search(rf"(?<!\d){re.escape(num)}(?!\d)", lab):
                cap = item.get("caption_evidence_id")
                return [cap] if cap else []
        return []

    def _section_units(self, num: str) -> list[str]:
        ids: list[str] = []
        pat = re.compile(rf"^\s*(?:\d+\.)?{re.escape(num)}(?![\d.])")
        for sec, lst in self.sections.items():
            if pat.match(sec):
                ids.extend(lst[:10])
        return ids

    def _quote_units(self, q: str, top: int = 2, exact_only: bool = False) -> list[str]:
        qn = core.norm_text(q)
        ql = qn.lower()
        exact_units = [u for u in self.index.get("units", []) if ql and ql in core.norm_text(u.get("text", "")).lower()]
        # Prefer paper/text/data evidence over a serialised deck when both contain
        # the same sentence; JSON-only inputs remain usable.
        primary_units = [u for u in exact_units if self.source_kinds.get(u.get("source_id")) != "json"]
        exact = [u["id"] for u in (primary_units or exact_units)]
        if exact:
            return exact[:top]
        if exact_only:
            return []
        hits = evidence.find_evidence(self.index, q, top=top)
        if hits and hits[0].get("score", 0) >= 6:
            return [h["id"] for h in hits[:top]]
        return []

    # -- slides ----------------------------------------------------------------
    def convert(self, deck: dict[str, Any]) -> tuple[dict[str, Any], dict[str, Any]]:
        brief = self.brief
        mode = str(deck.get("mode") or brief.get("mode") or "build").lower()
        edit_mode = mode in {"edit", "adapt"}
        plan: dict[str, Any] = {
            "schema": "slide-plan/v1",
            "case_id": brief.get("case_id"),
            "mode": mode,
            "language": deck.get("language") or brief.get("language") or "zh",
            "audience": deck.get("audience") or brief.get("audience"),
            "time_budget_sec": deck.get("time_budget_sec") or brief.get("time_budget_sec"),
            "time_budget_source": brief.get("time_budget_source"),
            "story": deck.get("story") if isinstance(deck.get("story"), dict) else {},
            "visual_engine": str(deck.get("visual_engine") or "studio"),
            "title": deck.get("title") or brief.get("title"),
            "subtitle": deck.get("subtitle") or brief.get("subtitle"),
            "requested_slide_count": brief.get("requested_slide_count"),
            "slide_count_policy": "exact" if brief.get("requested_slide_count") else "free",
            "cover": {"meta_lines": [str(m) for m in _as_list(deck.get("meta"))]},
            "footer": deck.get("footer") if isinstance(deck.get("footer"), dict) else {},
            "slides": [],
            "change_requests": [],
            "change_records": [],
            "uncertainty": [str(u) for u in _as_list(deck.get("uncertainty"))],
            "locked_slides": list(((brief.get("workorder") or {}).get("interpreted") or {}).get("locked_slides") or deck.get("locked_slides") or []),
            "drop_unreferenced": bool(deck.get("drop_unreferenced", not bool(deck.get("keep_unmentioned", True)))),
            "preserve_unmentioned": True,
        }
        raw_slides = _as_list(deck.get("slides"))
        if edit_mode:
            raw_slides = self._complete_edit_entries(raw_slides, bool(plan.get("drop_unreferenced")))
        for i, e in enumerate(raw_slides, start=1):
            if not isinstance(e, dict):
                e = {"title": str(e)}
            plan["slides"].append(self.convert_slide(i, e, edit_mode))
        self._ensure_cover(plan)
        self._fix_slide_count(plan)
        plan["change_requests"] = self.build_change_requests(deck, plan)
        plan["change_records"] = self.build_change_records(plan)
        return plan, self.report

    def _complete_edit_entries(self, entries: list[Any], drop_unreferenced: bool) -> list[Any]:
        """Insert `keep` entries for starting slides the model did not mention, in deck order.

        Without this the engine appends untouched slides after every mentioned one, which can push a
        kept thank-you page ahead of the content it closes. New slides stay where the model put them
        (or after the slide named by `edit.after`)."""
        n_total = 0
        for s in self.starting_slides:
            n_total = max(n_total, int(s))
        mentioned: set[int] = set()
        for e in entries:
            ed = e.get("edit") if isinstance(e, dict) else None
            if isinstance(ed, dict) and ed.get("source_slide", ed.get("slide")) is not None:
                try:
                    mentioned.add(int(ed.get("source_slide", ed.get("slide"))))
                except Exception:
                    pass
        if not n_total or drop_unreferenced:
            return entries
        out: list[Any] = []
        last_src = 0

        def flush(upto: int):
            for n in range(last_src + 1, upto + 1):
                if n not in mentioned:
                    out.append({"role": self.infer_role(n), "edit": {"slide": n, "action": "keep"}})

        for e in entries:
            ed = e.get("edit") if isinstance(e, dict) else None
            src = after = None
            if isinstance(ed, dict):
                try:
                    src = int(ed.get("source_slide", ed.get("slide"))) if ed.get("source_slide", ed.get("slide")) is not None else None
                except Exception:
                    src = None
                try:
                    after = int(ed["after"]) if ed.get("after") is not None else None
                except Exception:
                    after = None
            anchor = src if src is not None else after
            if anchor is not None and anchor > last_src:
                flush(anchor - 1)
                last_src = max(last_src, anchor)
            out.append(e)
        flush(n_total)
        if len(out) != len(entries):
            self.report["auto_kept"] = sorted(set(range(1, n_total + 1)) - mentioned)
        return out

    def convert_slide(self, i: int, e: dict[str, Any], edit_mode: bool) -> dict[str, Any]:
        ed0 = e.get("edit") if isinstance(e.get("edit"), dict) else None
        src_slide = None
        if ed0:
            src_slide = ed0.get("source_slide", ed0.get("slide"))
        role_raw = str(e.get("role") or e.get("type") or e.get("kind") or "").strip().lower()
        if not role_raw:
            if edit_mode and src_slide is not None:
                role_raw = self.infer_role(src_slide)         # existing slide: keep its narrative role
            elif i == 1 and not edit_mode:
                role_raw = "cover"
            else:
                role_raw = "content"
        role = ROLE_ALIASES.get(role_raw, None)
        if role is None:
            role = role_raw if role_raw in {"objective", "question", "references", "custom"} else "content"
            if role_raw not in ROLE_ALIASES and role != "content":
                self.report["role_aliases"][role_raw] = role
        s: dict[str, Any] = {"index": i, "role": role}
        if e.get("layout"):
            s["layout"] = str(e["layout"])
        if e.get("title") is not None and str(e.get("title")).strip():
            s["title"] = str(e["title"]).strip()
        if e.get("subtitle"):
            s["subtitle"] = str(e["subtitle"]).strip()
        if role == "cover" and e.get("meta"):
            s["meta_lines"] = [str(m) for m in _as_list(e["meta"])]
        key = e.get("key") or e.get("claim") or e.get("key_message") or e.get("message") or e.get("takeaway")
        if key and str(key).strip() and role not in {"cover", "closing", "section", "agenda"}:
            s["claim"] = str(key).strip()
        key_source = e.get("key_source") or e.get("support_quote")
        if key_source:
            s["claim_evidence"] = self.resolve(key_source, where=f"slide {i} support_quote")
        provided_bullets = False
        bullets: list[dict[str, Any]] = []
        where = f"slide {i}"
        if e.get("steps") and not e.get("bullets"):
            provided_bullets = True
            for st in _as_list(e["steps"]):
                if isinstance(st, dict):
                    label = str(st.get("label") or st.get("name") or "").strip()
                    text = str(st.get("text") or st.get("desc") or st.get("description") or "").strip()
                    src = st.get("source") or st.get("src") or st.get("evidence")
                    if label and ORDINAL_ONLY_RE.fullmatch(label + " "):
                        label = ""     # "Stage 1" adds nothing: the card already prints STEP 1
                else:
                    label, text, src = "", str(st).strip(), None
                if text:
                    text, stripped = _strip_ordinal(text)
                    if stripped:
                        self.report["stripped_ordinals"].append({"where": where, "text": text})
                    bullets.append({"text": f"{label}: {text}" if label else text, "evidence": self.resolve(src, where)})
        elif (e.get("takeaways") or e.get("key_points")) and not e.get("bullets"):
            provided_bullets = True
            for t in _as_list(e.get("takeaways") or e.get("key_points")):
                text, src = _to_bullet(t)
                if text:
                    bullets.append({"text": text, "evidence": self.resolve(src, where)})
            bnd = e.get("boundary") or e.get("limitation") or e.get("next_step")
            if bnd:
                text, src = _to_bullet(bnd)
                b_ids = self.resolve(src, where)
                s["callout"] = {"text": text, "evidence": b_ids}   # renders as the bottom boundary band, not a 4th takeaway card
                self.report.setdefault("boundary_as_callout", []).append({"where": where})
        elif e.get("bullets") or e.get("points"):
            provided_bullets = True
            for b in _as_list(e.get("bullets") or e.get("points")):
                text, src = _to_bullet(b)
                if text:
                    bullets.append({"text": text, "evidence": self.resolve(src, where), **({"level": 1} if isinstance(b, dict) and b.get("level") else {})})
        if provided_bullets:
            s["bullets"] = bullets
        # Studio-only semantic components. They remain ordinary auditable plan data;
        # legacy rendering ignores them, and edit/adapt never invokes Studio.
        if e.get("cards"):
            s["cards"] = [
                {"title": str(c.get("title") or c.get("label") or "").strip(),
                 "text": str(c.get("text") or c.get("body") or "").strip(),
                 "evidence": self.resolve(c.get("source") or c.get("evidence"), where)}
                for c in _as_list(e.get("cards")) if isinstance(c, dict)
            ]
        if e.get("metrics"):
            s["metrics"] = [
                {"value": str(m.get("value") or "").strip(),
                 "label": str(m.get("label") or m.get("text") or "").strip(),
                 "evidence": self.resolve(m.get("source") or m.get("evidence"), where)}
                for m in _as_list(e.get("metrics")) if isinstance(m, dict)
            ]
        if isinstance(e.get("chart"), dict):
            s["chart"] = dict(e["chart"])
        slide_ids = self.resolve(e.get("source"), where)
        for eid in s.get("claim_evidence") or []:
            if eid not in slide_ids:
                slide_ids.append(eid)
        # figure
        fig = e.get("figure") or e.get("fig") or e.get("image")
        if fig and not (isinstance(fig, str) and fig.lower() in {"keep", "none", "existing"}):
            if isinstance(fig, str):
                if fig in self.figures_by_id:
                    f = self.figures_by_id[fig]
                    s["figure"] = {"id": fig, "caption": str(e.get("caption") or f.get("caption") or ""), "placement": e.get("placement") or "right", "source_note": f"p.{f['page']}" if f.get("page") else "", "evidence": []}
                else:
                    self.report["unknown_figures"].append({"where": where, "figure": fig})
            elif isinstance(fig, dict):
                s["figure"] = fig
        # table
        tbl = e.get("table")
        if tbl:
            if isinstance(tbl, str):
                if tbl in self.tables_by_id or tbl in self.data_by_id:
                    s["table"] = {"id": tbl, "caption": str(e.get("caption") or ""), "evidence": []}
                else:
                    self.report["unknown_figures"].append({"where": where, "table": tbl})
            elif isinstance(tbl, dict) and tbl.get("rows"):
                headers = tbl.get("headers") or tbl.get("header") or (tbl["rows"][0] if tbl["rows"] else [])
                rows = tbl["rows"][1:] if not (tbl.get("headers") or tbl.get("header")) and len(tbl["rows"]) > 1 else tbl["rows"]
                s["table"] = {
                    "headers": [str(h) for h in headers],
                    "rows": [[("" if c is None else str(c)) for c in r] for r in rows],
                    "caption": str(tbl.get("caption") or e.get("caption") or ""),
                    "source_note": str(tbl.get("source") or e.get("source") or ""),
                    "evidence": self.resolve(tbl.get("source") or e.get("source"), where),
                }
        # callout (a slide-level `callout` wins; a conclusion `boundary` is already placed there)
        co = e.get("callout") or e.get("highlight") or e.get("key_number")
        if co:
            if isinstance(co, dict):
                s["callout"] = {"text": str(co.get("text") or ""), "evidence": self.resolve(co.get("source") or co.get("evidence"), where)}
            else:
                s["callout"] = {"text": str(co), "evidence": []}
        # notes / time
        notes = e.get("notes") or e.get("speaker_notes") or e.get("note") or e.get("talk")
        if notes and str(notes).strip():
            s["speaker_notes"] = str(notes).strip()
        tsec = e.get("time") or e.get("time_sec") or e.get("seconds")
        if tsec:
            try:
                s["time_sec"] = int(float(tsec))
            except Exception:
                pass
        # edit block
        if e.get("edit"):
            ed = dict(e["edit"])
            if "slide" in ed and "source_slide" not in ed:
                ed["source_slide"] = ed.pop("slide")
            ed.setdefault("action", "update" if ed.get("source_slide") else "new")
            ed.setdefault("ops", [])
            if e.get("reason") and not ed.get("reason"):
                ed["reason"] = str(e["reason"])
            s["edit"] = ed
        elif edit_mode:
            s["edit"] = {"source_slide": None, "action": "new", "ops": [], "reason": str(e.get("reason") or "new slide")}
        elif e.get("reason"):
            s["reason"] = str(e["reason"])
        # evidence union: slide source + bullets + figure/table caption units
        ids = list(slide_ids)
        for b in bullets:
            ids.extend(b.get("evidence") or [])
        for component in (s.get("cards") or []) + (s.get("metrics") or []):
            ids.extend(component.get("evidence") or [])
        fig_item = s.get("figure")
        if isinstance(fig_item, dict) and fig_item.get("id") in self.figures_by_id:
            cap = self.figures_by_id[fig_item["id"]].get("caption_evidence_id")
            if cap:
                ids.append(cap)
        tab_item = s.get("table")
        if isinstance(tab_item, dict) and tab_item.get("id") in self.tables_by_id:
            cap = self.tables_by_id[tab_item["id"]].get("caption_evidence_id")
            if cap:
                ids.append(cap)
        if isinstance(tab_item, dict) and tab_item.get("id") in self.data_by_id:
            ids.extend(self.resolve(tab_item["id"], where))
        if isinstance(s.get("callout"), dict):
            ids.extend(s["callout"].get("evidence") or [])
        if isinstance(tab_item, dict) and tab_item.get("evidence"):
            ids.extend(tab_item["evidence"])
        ids = [x for x in dict.fromkeys(ids) if x in self.units_by_id]
        if isinstance(tab_item, dict) and tab_item.get("id") and tab_item.get("evidence") is not None and not tab_item.get("evidence"):
            tab_item["evidence"] = [x for x in self.resolve(tab_item["id"], where) if x in self.units_by_id]
        is_existing = bool(edit_mode and src_slide is not None)
        if not ids and self.meta_ids and not is_existing:
            # cover/agenda/section/closing carry no data claim; anchor them to the paper metadata
            # so the evidence-integrity check stays honest instead of failing on a thank-you page
            ids = list(self.meta_ids)
            self.report["auto_evidence"].append({"where": where, "role": role, "evidence": ids[:1]})
        if ids:
            s["evidence"] = ids
        if e.get("source"):
            raw_anchor = e.get("source")
            s["source_anchor"] = "; ".join(str(x) for x in raw_anchor) if isinstance(raw_anchor, (list, tuple)) else str(raw_anchor)
        # ---- advisory auto-fixes for NEW slides only: an existing slide keeps what the model did not touch ----
        if not is_existing and role not in planlib.ADMIN_ROLES and not norm_claim(s.get("claim")) and s.get("title"):
            s["claim"] = str(s["title"]).strip()          # claim-style title doubles as the claim (band hidden)
            self.report["auto_claim"].append({"where": where})
        if not is_existing and not norm_claim(s.get("speaker_notes")):
            s["speaker_notes"] = self._default_notes(role)
            self.report.setdefault("auto_notes", []).append({"where": where, "role": role})
        if e.get("instruction") is not None:
            s["instruction"] = e["instruction"]
        return s

    def _default_notes(self, role: str) -> str:
        zh = (self.brief.get("language") or "zh").startswith("zh")
        table = {
            "cover": ("Open with the one question this talk answers and preview its three parts.", "用一句话点出本次汇报要回答的问题，并预告三个部分。"),
            "closing": ("Thank the audience and open the floor for questions; the result slides are the backup for the two most likely questions.", "感谢听众并进入提问环节；结果页可用于回答最可能的两个问题。"),
            "agenda": ("Preview each part in one sentence and say where the main result lands.", "用一句话预告每个部分，并指出主结果所在位置。"),
            "section": ("One sentence on why this part matters before moving on.", "用一句话说明这一部分为什么重要，然后继续。"),
        }
        en, cn = table.get(role, ("State the takeaway of this slide, point at the evidence, then transition to the next slide.", "先说本页结论，再指向证据，然后过渡到下一页。"))
        return cn if zh else en

    def _ensure_cover(self, plan: dict[str, Any]) -> None:
        slides = plan["slides"]
        if not slides or plan["mode"] != "build":
            return
        first = slides[0]
        if first.get("role") != "cover":
            if not first.get("bullets") and not first.get("figure") and not first.get("table") and first.get("title"):
                first["role"] = "cover"
                return
            brief = self.brief
            cover = {"index": 1, "role": "cover", "title": brief.get("title") or "Presentation", "subtitle": brief.get("subtitle") or ""}
            meta_src = (brief.get("material") or {}).get("raw") or {}
            meta: list[str] = []
            if meta_src.get("authors"):
                meta.append(", ".join(map(str, _as_list(meta_src["authors"])[:6])))
            for k in ("affiliation", "venue", "date", "year"):
                if meta_src.get(k):
                    meta.append(str(meta_src[k]))
            if meta:
                cover["meta_lines"] = meta
            plan["slides"].insert(0, cover)
            self.report["auto_cover"] = True
        for i, s in enumerate(plan["slides"], start=1):
            s["index"] = i

    def _fix_slide_count(self, plan: dict[str, Any]) -> None:
        req = plan.get("requested_slide_count")
        if req is None or plan["mode"] != "build":
            return
        slides = plan["slides"]
        n = len(slides)
        if n > int(req):
            dropped: list[dict[str, Any]] = []
            # drop section dividers and agenda pages first (least information), from the end
            for role in ("section", "agenda"):
                while len(slides) > int(req):
                    cand = [s for s in slides if s.get("role") == role]
                    if not cand:
                        break
                    s = cand[-1]
                    slides.remove(s)
                    dropped.append({"title": s.get("title"), "role": role})
            if dropped:
                self.report["auto_dropped"] = dropped
            if len(slides) > int(req):
                self.report["slide_count_over"] = {"have": len(slides), "requested": int(req)}
        elif n < int(req):
            roles = [s.get("role") for s in slides]
            added: list[str] = []
            while len(slides) < int(req):
                if "closing" not in roles:
                    slides.append({"index": len(slides) + 1, "role": "closing", "title": "Thank you" if plan.get("language") == "en" else "谢谢", "speaker_notes": "Thank the audience and open the floor for questions. " + ("Point back to the one-sentence takeaway of the talk." if plan.get("language") == "en" else "回到开头提出的问题，用一句话收束本次汇报的主结论。")})
                    added.append("closing")
                    roles.append("closing")
                elif "agenda" not in roles and len(slides) >= 3:
                    slides.insert(1, {"index": 2, "role": "agenda", "title": "Outline" if plan.get("language") == "en" else "汇报提纲", "bullets": [{"text": t, "evidence": []} for t in self._agenda_items(slides)], "speaker_notes": "Preview the three parts of the talk in one sentence each; tell the audience where the main result lands." if plan.get("language") == "en" else "用一句话预告每个部分，并指出主结果所在的位置。"})
                    added.append("agenda")
                    roles.insert(1, "agenda")
                else:
                    break
            if added:
                self.report["auto_added"] = added
            if len(slides) != int(req):
                self.report["slide_count_mismatch"] = {"have": len(slides), "requested": int(req)}
        for i, s in enumerate(plan["slides"], start=1):
            s["index"] = i

    def _agenda_items(self, slides: list[dict[str, Any]]) -> list[str]:
        items: list[str] = []
        seen: set[str] = set()
        for s in slides:
            r = s.get("role")
            if r in {"cover", "agenda", "closing", "section"}:
                continue
            if r not in seen:
                seen.add(r)
                items.append(str(s.get("title") or r).strip())
        return items[:5]

    # -- workorder -------------------------------------------------------------
    def build_change_requests(self, deck: dict[str, Any], plan: dict[str, Any]) -> list[dict[str, Any]]:
        instr = ((self.brief.get("workorder") or {}).get("interpreted") or {}).get("slide_instructions") or []
        if not instr:
            return []
        explicit = deck.get("instructions") or {}
        if not isinstance(explicit, dict):
            explicit = {}
        slides = plan["slides"]
        mode = plan["mode"]
        crs: list[dict[str, Any]] = []
        for it in instr:
            try:
                idx = int(it.get("index", 0))
            except Exception:
                idx = 0
            try:
                slide_no = int((it.get("raw") or {}).get("index"))
            except Exception:
                slide_no = None
            action = str(it.get("action") or "").strip()
            detail = str(it.get("instruction") or it.get("detail") or (it.get("raw") or {}).get("detail") or "").strip()
            status, note = None, ""
            ex = explicit.get(str(idx), explicit.get(idx))
            if ex is not None:
                if isinstance(ex, dict):
                    status = str(ex.get("status") or "applied").lower()
                    note = str(ex.get("note") or ex.get("how") or ex.get("detail") or "")
                else:
                    txt = str(ex)
                    m = re.match(r"\s*(applied|partial|not_applicable|not applicable|na)\s*[:：\-—]?\s*(.*)", txt, re.I)
                    if m:
                        status = m.group(1).lower().replace(" ", "_")
                        note = m.group(2)
                    else:
                        status, note = "applied", txt
                if status == "na":
                    status = "not_applicable"
            if status is None:
                tagged = [s for s in slides if idx in _instr_tag(s.get("instruction"))]
                if tagged:
                    status = "applied"
                    note = "; ".join(f"slide {s['index']}: {_short(s.get('title') or s.get('claim') or s.get('role'), 60)}" for s in tagged[:3])
                elif mode == "build":
                    pos = slide_no if slide_no is not None else None
                    if pos is not None and 1 <= pos <= len(slides):
                        s = slides[pos - 1]
                        status = "applied"
                        note = f"slide {pos} ({s.get('role')}): {_short(s.get('title'), 60)}"
                    else:
                        status, note = "partial", f"instruction names slide {slide_no} but the deck has {len(slides)} slides"
                else:
                    src_slide = slide_no if slide_no is not None else idx
                    entries = [s for s in slides if (s.get("edit") or {}).get("source_slide") == src_slide]
                    if entries:
                        s = entries[0]
                        status = "applied"
                        note = f"starting slide {src_slide} → {s['edit'].get('action')}: {_short(s.get('title') or s['edit'].get('reason') or '', 60)}"
                    elif action.lower() in {"keep", "preserve", "none", "unchanged", ""}:
                        status, note = "applied", f"starting slide {src_slide} kept unchanged"
                    else:
                        status, note = "partial", f"no deck.json entry addresses starting slide {src_slide} ({action}: {detail[:60]})"
            cr = {"instruction_id": idx, "status": status, "instruction": f"{action}: {detail}"[:200]}
            if note:
                cr["how"] = note
            crs.append(cr)
        return crs

    def build_change_records(self, plan: dict[str, Any]) -> list[dict[str, Any]]:
        recs: list[dict[str, Any]] = []
        for s in plan["slides"]:
            ed = s.get("edit")
            if not ed:
                continue
            if ed.get("action") in {"keep", "adapt_rebuild"}:
                continue
            fields = [k for k in ("title", "subtitle", "claim", "bullets", "callout", "figure", "table", "speaker_notes") if k in s]
            if ed.get("ops"):
                fields.append(f"{len(ed['ops'])} op(s)")
            if ed.get("action") == "remove" or fields:
                recs.append({"slide": s["index"], "change": f"{ed.get('action')}: {', '.join(fields) if fields else 'remove slide'}", "reason": str(ed.get("reason") or ""), "evidence": list(s.get("evidence") or [])})
        return recs


def _instr_tag(v: Any) -> list[int]:
    out: list[int] = []
    for x in _as_list(v):
        try:
            out.append(int(x))
        except Exception:
            pass
    return out


# ---------------------------------------------------------------------------
# numeric auto-resolve (advisory audit: fix what is fixable, flag the rest)
# ---------------------------------------------------------------------------

def auto_resolve_numbers(plan: dict[str, Any], conv: Converter, ctx: dict[str, Any]) -> tuple[list[dict], list[dict], list[dict]]:
    """Advisory numeric audit: attach the page a number comes from, exempt PDF-spacing artefacts,
    and flag what is genuinely absent. Returns (resolved, spaced, flagged)."""
    units_by_id = conv.units_by_id
    resolved: list[dict] = []
    spaced: list[dict] = []
    flagged: list[dict] = []
    seen: set[tuple] = set()
    for _ in range(4):
        report = planlib.validate_plan(plan, ctx["index"], ctx["figs"], ctx["brief"], ctx["template_profile"], ctx["starting_profile"])
        misses = [e for e in report["errors"] if e.get("code") == "plan.unmatched_number"]
        if not misses:
            break
        progress = False
        for miss in misses:
            sidx = miss.get("slide")
            if not sidx or sidx < 1 or sidx > len(plan["slides"]):
                continue
            slide = plan["slides"][sidx - 1]
            token = str(miss.get("token") or "")
            key = (sidx, token, str(miss.get("field")))
            if key in seen:
                continue
            seen.add(key)
            norm_keys = core.number_keys(core._normalise_number_token(token))
            ex = list(slide.get("number_exemptions") or [])

            def exempt(reason: str):
                if not any(str(x.get("token")) == token for x in ex if isinstance(x, dict)):
                    ex.append({"token": token, "reason": reason})
                slide["number_exemptions"] = ex

            # 1) a unit anywhere in the sources that the strict audit accepts for this token
            hit_id = None
            for cand in evidence.find_evidence(ctx["index"], token, top=6, numbers_only=True):
                allowed_keys, allowed_text = planlib._allowed_numbers_for([cand["id"]], units_by_id, [], [])
                if bool(norm_keys & allowed_keys) or any(planlib._token_in_text(k, allowed_text) for k in norm_keys if len(k) >= 2):
                    hit_id = cand["id"]
                    break
            if hit_id:
                ids = list(slide.get("evidence") or [])
                if hit_id not in ids:
                    ids.append(hit_id)
                slide["evidence"] = ids
                fld = str(miss.get("field") or "")
                m = re.match(r"bullets?\[(\d+)\]", fld)
                if m and slide.get("bullets"):
                    bi = int(m.group(1))
                    if bi < len(slide["bullets"]):
                        be = list(slide["bullets"][bi].get("evidence") or [])
                        if hit_id not in be:
                            be.append(hit_id)
                        slide["bullets"][bi]["evidence"] = be
                unit = units_by_id.get(hit_id, {})
                resolved.append({"slide": sidx, "field": miss.get("field"), "token": token, "evidence": hit_id, "locator": evidence.locator_string(unit) if unit else hit_id})
                progress = True
                continue
            # 2) PDF extraction spaced the digits ("7 . 7 · 10 19" for 7.7×10¹⁹): the strict audit can
            #    never see it, so exempt it with the locator rather than call it "not found"
            loose = _loose_number_pattern(token)
            if loose:
                unit = None
                for u in ctx["index"].get("units", []):
                    m = loose.search(str(u.get("text") or ""))
                    if m and re.search(r"\s", m.group(0)):   # only a *spaced* match counts as an artefact
                        unit = u
                        break
                if unit:
                    loc = evidence.locator_string(unit)
                    exempt(f"present in the source as spaced digits (PDF extraction): {loc}")
                    spaced.append({"slide": sidx, "field": miss.get("field"), "token": token, "locator": loc})
                    progress = True
                    continue
            # 3) genuinely absent
            exempt("not found in any source text; model-authored number — verify against the paper or remove")
            flagged.append({"slide": sidx, "field": miss.get("field"), "token": token, "text": _field_text(slide, miss.get("field"))})
            progress = True
        if not progress:
            break
    return resolved, spaced, flagged


def _loose_number_pattern(token: str) -> re.Pattern | None:
    """Regex for a decimal token that tolerates spaces around its separator and ·/x for ×."""
    digits = re.sub(r"[^\d.]", "", str(token or ""))
    parts = [p for p in digits.split(".") if p]
    if len(parts) < 2:
        return None            # integers are already matched exactly
    body = r"\s*[.,]\s*".join(re.escape(p) for p in parts)
    return re.compile(rf"(?<!\d){body}(?!\d)")


def _field_text(slide: dict[str, Any], field: Any) -> str:
    fld = str(field or "")
    if fld in ("title", "claim", "callout") and isinstance(slide.get(fld), (str, dict)):
        v = slide.get(fld)
        return str(v.get("text") if isinstance(v, dict) else v)[:120]
    m = re.match(r"bullets?\[(\d+)\]", fld)
    if m and slide.get("bullets"):
        bi = int(m.group(1))
        if bi < len(slide["bullets"]):
            return str(slide["bullets"][bi].get("text"))[:120]
    return ""


# ---------------------------------------------------------------------------
# build
# ---------------------------------------------------------------------------

def load_ctx(work_dir: Path) -> dict[str, Any]:
    brief = read_json(work_dir / "case_brief.json")
    if not isinstance(brief, dict):
        raise SystemExit("work/case_brief.json not found. Run `ppt.py inspect` first.")
    return {
        "brief": brief,
        "index": read_json(work_dir / "evidence_index.json", default={}) or {},
        "figs": read_json(work_dir / "figure_index.json", default={}) or {},
        "template_profile": read_json(work_dir / "template_profile.json"),
        "starting_profile": read_json(work_dir / "starting_deck_struct_profile.json"),
        "work_dir": str(work_dir),
    }


def _run_build(brief, plan, ctx, work_dir: Path, output_dir: Path, label: str, reason: str) -> dict[str, Any]:
    with timer(work_dir, "build"):
        result = deck.build_deck(plan, brief, ctx["index"], ctx["figs"], work_dir, output_dir, label=label, reason=reason)
        # Current-version channels feed finalize; state keeps the full historical audit.
        write_json(work_dir / "current_build_events.json", result.get("events") or [])
        write_json(work_dir / "current_build_exceptions.json", result.get("exceptions") or [])
        if result.get("mode") in {"edit", "adapt"}:
            result["baseline_path"] = (brief.get("starting_deck") or {}).get("path")
        else:
            result["baseline_path"] = result.get("build_template_path") or (brief.get("template") or {}).get("path")
        record = versioning.record_build(output_dir, work_dir, result, plan, brief, label=label, reason=reason)
    if isinstance(result.get("effective_plan"), dict):
        write_json(work_dir / "plan_built.json", result["effective_plan"])
    add_exceptions(work_dir, result.get("exceptions"))
    add_events(work_dir, result.get("events"))
    state = load_state(work_dir)
    state["current_version"] = record["version"]
    state["last_build"] = {"version": record["version"], "pptx": result["pptx_path"], "slide_count": result["slide_count"], "built_at": result["built_at"], "mode": result.get("mode")}
    state["plan_path"] = str(work_dir / "slide_plan.json")
    save_state(work_dir, state)
    fix_rollback_hints(work_dir, output_dir)
    return result | {"version_record": record}


DECK_HINT = """deck.json must be a JSON object with a `slides` list. Minimal form:
{
  "slides": [
    {"role": "cover", "title": "Paper title", "subtitle": "Venue · year", "meta": ["Authors · affiliation"]},
    {"role": "background", "title": "Claim-style title", "key": "One-sentence key message", "bullets": [{"text": "short phrase", "source": "p.2"}], "notes": "talk track", "source": "§1, p.2"},
    {"role": "result", "title": "Result claim", "key": "...", "figure": "FIG-S1-1", "caption": "Fig. 1 | ...", "bullets": [{"text": "...", "source": "p.4"}], "notes": "...", "callout": "91.4%", "source": "p.4"},
    {"role": "conclusion", "title": "Conclusions", "takeaways": ["...", "..."], "boundary": "limit / next step", "notes": "..."},
    {"role": "closing", "title": "Thank you", "notes": "..."}
  ]
}
Full schema: references/deck-schema.md."""


def write_failed_result(output_dir: Path, brief: dict[str, Any], reason: str, pptx_exists: bool) -> dict[str, Any]:
    """Leave an honest contract-shaped result when the build itself fails."""
    result = write_post_build_result(output_dir, brief, reason)
    result["status"] = "partial" if pptx_exists else "failed"
    result["status_reason"] = reason + (" — the presentation.pptx in the output folder is from an earlier build, not from this run." if pptx_exists else " — no presentation.pptx was produced.")
    result["exceptions"] = list(result.get("exceptions") or []) + [exception("BUILD_FAILED", reason, severity="error", effect="No deck was produced in this run.", mitigation="Fix deck.json (see the hint above) and run `ppt.py build` again.", where="ppt.build")]
    write_json(output_dir / "result.json", result)
    return result


def cmd_build(args) -> int:
    input_dir, work_dir, output_dir = resolve_paths(args)
    if not (work_dir / "case_brief.json").is_file() or not (work_dir / "evidence_index.json").is_file():
        rc = cmd_inspect(argparse.Namespace(input=str(input_dir), work=str(work_dir), output=str(output_dir), mode=None, slides=None, template=None, starting_deck=None))
        if rc != 0:
            return rc
    ctx = load_ctx(work_dir)
    brief = ctx["brief"]
    deck_path = Path(args.deck) if args.deck else work_dir / "deck.json"
    deck = read_json(deck_path)
    if not isinstance(deck, dict) or not _as_list(deck.get("slides")):
        alt = None
        if isinstance(deck, dict):
            # Accept a slide list nested under a wrapper object; normal deck.json is unchanged.
            for k in ("deck", "pages", "outline", "plan", "presentation", "data", "result"):
                if isinstance(deck.get(k), dict) and _as_list(deck[k].get("slides")):
                    alt = deck[k]
                    break
                if _as_list(deck.get(k)) and all(isinstance(x, dict) for x in _as_list(deck[k])):
                    alt = {"slides": deck[k]}
                    break
        if alt is not None:
            deck = alt | {k: v for k, v in deck.items() if k not in alt and not isinstance(v, (list, dict))}
        else:
            print(f"ERROR: {deck_path} is missing or has no `slides` list.\n{DECK_HINT}")
            return 2
    t0 = time.time()
    conv = Converter(ctx)
    try:
        plan, rep = conv.convert(deck)
    except Exception as exc:
        print(f"ERROR: could not convert deck.json: {type(exc).__name__}: {exc}\n{DECK_HINT}")
        return 2
    resolved, spaced, flagged = auto_resolve_numbers(plan, conv, ctx)
    report = planlib.validate_plan(plan, ctx["index"], ctx["figs"], brief, ctx["template_profile"], ctx["starting_profile"])
    write_json(work_dir / "plan_validation.json", report)
    write_json(work_dir / "slide_plan.json", plan)
    write_json(work_dir / "deck_conversion.json", {"report": rep, "numbers_resolved": resolved, "numbers_spaced_pdf": spaced, "numbers_flagged": flagged, "validation_errors": len(report["errors"]), "validation_warnings": len(report["warnings"])})
    stdout_utf8()
    print(f"deck.json → {len(plan['slides'])} slides (mode={plan['mode']}, language={plan.get('language')}) in {time.time() - t0:.1f}s")
    for k, label in (("auto_cover", "added a cover slide from material.json"), ("auto_dropped", "dropped low-information slides to meet the slide count"), ("auto_added", "added slides to reach the requested count")):
        if rep.get(k):
            items = rep[k] if isinstance(rep[k], list) else [rep[k]]
            print(f"  auto-fix: {label}: " + ", ".join(str((d.get("title") or d.get("role")) if isinstance(d, dict) else d) for d in items))
    quiet_fixes = []
    if rep.get("auto_claim"):
        quiet_fixes.append(f"claim=title on {len(rep['auto_claim'])} slide(s) without `key`")
    if rep.get("auto_notes"):
        quiet_fixes.append(f"default talk track on {len(rep['auto_notes'])} slide(s) without `notes` ({', '.join(x['where'] for x in rep['auto_notes'][:4])})")
    if rep.get("auto_evidence"):
        quiet_fixes.append(f"metadata evidence on {len(rep['auto_evidence'])} slide(s) without a `source` ({', '.join(x['where'] for x in rep['auto_evidence'][:4])})")
    if rep.get("stripped_ordinals"):
        quiet_fixes.append(f"stripped 'Step/Stage n' prefix from {len(rep['stripped_ordinals'])} text(s) (cards print STEP n)")
    if rep.get("auto_kept"):
        quiet_fixes.append(f"kept unmentioned starting slides in place: {rep['auto_kept']}")
    if quiet_fixes:
        print("  auto-fix: " + "; ".join(quiet_fixes))
    if rep.get("slide_count_over"):
        print(f"  ⚠ slide count {rep['slide_count_over']['have']} > requested {rep['slide_count_over']['requested']}: remove {rep['slide_count_over']['have'] - rep['slide_count_over']['requested']} slide(s) from deck.json and rebuild")
    if rep.get("slide_count_mismatch"):
        print(f"  ⚠ slide count {rep['slide_count_mismatch']['have']} ≠ requested {rep['slide_count_mismatch']['requested']}: fix deck.json and rebuild")
    if rep.get("unresolved_sources"):
        print(f"  ⚠ {len(rep['unresolved_sources'])} `source` locator(s) not matched to the paper: " + "; ".join(f"{u['where']} '{_short(u['source'], 30)}'" for u in rep["unresolved_sources"][:5]) + " — use `p.N`, `Fig. N`, `Table N` or a verbatim quote")
    if rep.get("unknown_figures"):
        print(f"  ⚠ unknown figure/table id(s): {[u.get('figure') or u.get('table') for u in rep['unknown_figures']]} — use ids from brief.md")
    if resolved:
        print(f"  evidence auto-resolved for {len(resolved)} number(s): " + "; ".join(f"s{r['slide']} {r['token']}→{r['locator']}" for r in resolved[:6]))
    if spaced:
        print(f"  {len(spaced)} number(s) present in the PDF only as spaced digits (exempted with locator): " + "; ".join(f"s{s_['slide']} '{s_['token']}'→{s_['locator']}" for s_ in spaced[:4]))
    if flagged:
        print(f"  ⚠ {len(flagged)} number(s) NOT found anywhere in the sources (verify or remove): " + "; ".join(f"s{f['slide']} '{f['token']}'" for f in flagged[:6]))
    crs = plan.get("change_requests") or []
    if crs:
        by = {}
        for cr in crs:
            by[cr["status"]] = by.get(cr["status"], 0) + 1
        print(f"  workorder: {len(crs)} instruction(s) → " + ", ".join(f"{k}={v}" for k, v in by.items()))
    errs = [e for e in report["errors"] if e.get("code") != "plan.unmatched_number"]
    print(f"  validation: {len(errs)} error(s), {len(report['warnings'])} warning(s) (advisory — the deck is built regardless)")
    for e in errs[:6]:
        print(f"    ✗ s{e.get('slide', '?')} [{e.get('code')}] {_short(e.get('message'), 140)}")
    for w in report["warnings"][:8]:
        print(f"    ! s{w.get('slide', '?')} [{w.get('code')}] {_short(w.get('message'), 140)}")
    if len(report["warnings"]) > 8:
        print(f"    ... {len(report['warnings']) - 8} more warnings in work/plan_validation.json")

    label = getattr(args, "label", None) or ("v" + str(len(versioning.load_versions(work_dir).get("items", [])) + 1))
    reason = getattr(args, "reason", None) or ""
    try:
        built = _run_build(brief, plan, ctx, work_dir, output_dir, label=label, reason=reason)
    except Exception as exc:
        print(f"BUILD FAILED: {type(exc).__name__}: {exc}")
        import traceback
        traceback.print_exc()
        write_failed_result(output_dir, brief, f"build failed: {type(exc).__name__}: {str(exc)[:300]}", (output_dir / "presentation.pptx").is_file())
        return 3
    rec = built["version_record"]
    print(f"build: {built['pptx_path']} — {built['slide_count']} slides, version {rec['version']} ({time.time() - t0:.1f}s)")
    write_post_build_result(output_dir, brief, "preliminary result after build; export/finalize have not completed yet")
    budget = float(os.environ.get("SLIDESKILL_BUDGET_SECONDS") or 900)
    if budget and (time.time() - t0) > max(60.0, budget - 90.0):
        print(f"budget guard: {time.time() - t0:.0f}s elapsed of {budget:.0f}s — skipping export; finalize records the missing PDF")
    else:
        with timer(work_dir, "export"):
            export_report = render.export_and_render(Path(built["pptx_path"]), output_dir, work_dir, pdf_source=getattr(args, "pdf_source", None))
        add_exceptions(work_dir, export_report.get("exceptions"))
        exp = export_report.get("export", {})
        if exp.get("ok"):
            pdf = export_report.get("pdf", {})
            prev = export_report.get("previews", {})
            print(f"export: {exp.get('pdf_path')} ({exp.get('engine')}) — {pdf.get('page_count')} pages, {len(pdf.get('fonts') or [])} fonts, previews {prev.get('count')} + montage {'✓' if prev.get('montage') else '✗'}")
        else:
            print("export FAILED (recorded; result will be partial):")
            for e in exp.get("exceptions", [])[:4]:
                print(f"  - [{e.get('severity')}] {e.get('code')}: {_short(e.get('message'), 160)}")
    plan_for_finalize = plan
    if plan["mode"] == "adapt":
        pb = read_json(work_dir / "plan_built.json")
        if isinstance(pb, dict) and pb.get("slides"):
            plan_for_finalize = pb
    with timer(work_dir, "finalize"):
        try:
            result = finalize.run_finalize(brief, planlib.normalise_plan(plan_for_finalize, brief), work_dir, output_dir, validation_report=report, render_report=read_json(work_dir / "render_report.json"))
        except Exception as exc:
            print(f"ERROR: finalize crashed: {type(exc).__name__}: {exc}")
            result = write_post_build_result(output_dir, brief, f"finalize crashed: {type(exc).__name__}: {exc}")
    state = load_state(work_dir)
    state["result_status"] = result.get("status")
    state["result_generated_at"] = result.get("generated_at")
    save_state(work_dir, state)
    fix_rollback_hints(work_dir, output_dir)
    comp = result.get("compliance_checks", {})
    print(f"finalize: status={result.get('status')}" + (f" — {_short(result.get('status_reason'), 160)}" if result.get("status") != "ok" else " — all hard checks pass"))
    print(f"  compliance: {comp.get('overall')} {comp.get('summary')}")
    for c in comp.get("checks", []):
        if c.get("status") in {"fail", "warn"}:
            print(f"    {c['status'].upper():4} [{c.get('id')}] {_short(c.get('detail', ''), 150)}")
    hr = result.get("human_review") or {}
    if hr.get("unmatched_numbers") or hr.get("exempted_numbers"):
        print(f"  human review: unmatched={hr.get('unmatched_numbers')} exempted={[x.get('token') if isinstance(x, dict) else x for x in (hr.get('exempted_numbers') or [])][:8]}")
    print(f"  deliverables: {output_dir / 'presentation.pptx'}, presentation.pdf, preview/montage.png, result.json, claim_source_map.json")
    print(f"  total: {time.time() - t0:.1f}s")
    print("NEXT: if you can view images, look at preview/montage.png (and 1–2 slide PNGs). To revise: edit deck.json and run `ppt.py build` again. Otherwise deliver.")
    return 0 if result.get("status") in {"ok", "partial"} else 1


# ---------------------------------------------------------------------------
# check-package: submission lint (text-only, limits, frontmatter, SUBMISSION sections)
# ---------------------------------------------------------------------------

BINARY_SUFFIXES = {".pptx", ".pdf", ".docx", ".xlsx", ".png", ".jpg", ".jpeg", ".gif", ".zip", ".tgz", ".pyc", ".woff", ".ttf"}


def cmd_check_package(args) -> int:
    root = Path(args.dir) if args.dir else SKILL_DIR
    issues: list[str] = []
    files = [p for p in root.rglob("*") if p.is_file() and ".git" not in p.parts and "__pycache__" not in p.parts]
    total = 0
    for p in files:
        size = p.stat().st_size
        total += size
        if p.is_symlink():
            issues.append(f"symlink not allowed: {p}")
        if size > 500 * 1024:
            issues.append(f"file exceeds 500KB: {p.relative_to(root)} ({size} B)")
        try:
            p.read_bytes().decode("utf-8")
        except UnicodeDecodeError:
            issues.append(f"non-UTF-8/binary file: {p.relative_to(root)}")
        if p.suffix.lower() in BINARY_SUFFIXES:
            issues.append(f"binary/office file not allowed in submission: {p.relative_to(root)}")
    if len(files) > 50:
        issues.append(f"too many files: {len(files)} > 50")
    if total > 2 * 1024 * 1024:
        issues.append(f"total size exceeds 2MB: {total} B")
    skill_md = root / "SKILL.md"
    if not skill_md.is_file():
        issues.append("SKILL.md missing at package root")
    else:
        issues.extend(core.skill_frontmatter_issues(skill_md.read_text(encoding="utf-8", errors="replace"), max_description=500))
    subm = root / "SUBMISSION.md"
    if not subm.is_file():
        issues.append("SUBMISSION.md missing (required by task statement)")
    else:
        stext = subm.read_text(encoding="utf-8", errors="replace")
        for section in ("好任务", "好作品", "好效果"):
            if section not in stext:
                issues.append(f"SUBMISSION.md missing section: {section}")
    for p in files:
        if p.suffix.lower() in {".md", ".txt", ".json", ".py", ".yml", ".yaml"} and p.stat().st_size < 2_000_000:
            t = p.read_text(encoding="utf-8", errors="ignore")
            if re.search(r"(?:asp_|ghp_|gho_|github_pat_|sk-)[A-Za-z0-9_]{20,}", t):
                issues.append(f"possible credential literal in {p.relative_to(root)}")
    print(f"package check: {root}")
    print(f"  files: {len(files)} / 50 | total: {total:,} B / {2 * 1024 * 1024:,} B")
    if issues:
        print(f"  FAILED ({len(issues)} issue(s)):")
        for i in issues:
            print(f"    - {i}")
        return 1
    print("  PASSED: text-only, size/file limits, SKILL.md frontmatter (name + description ≤ 500), SUBMISSION.md sections, no credential literals")
    return 0


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------

def main(argv: list[str] | None = None) -> int:
    stdout_utf8()
    p = argparse.ArgumentParser(prog="ppt.py", description="weekly-skill: paper -> editable academic deck on your template (two commands).")
    sub = p.add_subparsers(dest="cmd", required=True)
    pi = sub.add_parser("inspect", help="read /input, index the paper, write work/brief.md and print it")
    pi.add_argument("--input", help="input directory (default /input)")
    pi.add_argument("--work", help="work directory (default /app/work)")
    pi.add_argument("--output", help="output directory (default /app/output)")
    pi.add_argument("--mode", help="override build|edit|adapt")
    pi.add_argument("--slides", type=int, help="override requested slide count")
    pi.add_argument("--template", help="override template path")
    pi.add_argument("--starting-deck", dest="starting_deck", help="override starting deck path")
    pi.set_defaults(func=cmd_inspect)
    pb = sub.add_parser("build", help="work/deck.json -> presentation.pptx + PDF + previews + result.json")
    pb.add_argument("--deck", help="deck.json path (default work/deck.json)")
    pb.add_argument("--input", help="input directory (default /input)")
    pb.add_argument("--work", help="work directory (default /app/work)")
    pb.add_argument("--output", help="output directory (default /app/output)")
    pb.add_argument("--label", help="version label (default vN)")
    pb.add_argument("--reason", help="one-line reason for this build")
    pb.add_argument("--pdf-source", dest="pdf_source", help="adopt a PDF rendered by an external tool (e.g. the runtime's office-renderer) instead of LibreOffice")
    pb.set_defaults(func=cmd_build)
    pc = sub.add_parser("check-package", help="lint this skill package against the submission limits")
    pc.add_argument("--dir", help="package root (default: this skill)")
    pc.set_defaults(func=cmd_check_package)
    args = p.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
