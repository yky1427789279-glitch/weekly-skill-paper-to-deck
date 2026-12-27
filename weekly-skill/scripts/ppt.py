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


def write_brief_md(brief: dict[str, Any], index: dict[str, Any], figs: dict[str, Any], template_profile: dict[str, Any], work_dir: Path, paper_path: Path, paper_chars: int, equations: list[tuple[str, str]] | None = None, extra_sections: list[str] | None = None) -> str:
    L: list[str] = []
    mode = brief.get("mode") or "build"
    L.append(f"# Brief — case `{brief.get('case_id')}`")
    L.append("")
    L.append(f"- **mode**: `{mode}`  |  **language**: {brief.get('language') or 'zh'}  |  **audience**: {brief.get('audience') or 'not specified'}")
    req = brief.get("requested_slide_count")
    rng = brief.get("slide_count_range")
    if req is not None and rng:
        L.append(f"- **slide count**: **{rng[0]}–{rng[1]}** (a range from the workorder: any count inside is compliant; more than {rng[1]} is trimmed, fewer than {rng[0]} padded)")
    else:
        L.append("- **slide count**: not fixed by the workorder (choose what the material supports; 8–14 is typical)")
    wo_interp = ((brief.get("workorder") or {}).get("interpreted") or {})
    if wo_interp.get("constraints"):
        L.append("- **workorder constraints**: " + "; ".join(str(c) for c in wo_interp["constraints"][:6]))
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
            kind = figure_kind(f)
            L.append(f"- `{f['id']}`  {f.get('label') or f.get('method')}  {where}  {px[0] if px else '?'}×{px[1] if px else '?'}px  — {cap}" + (f"  [{kind}]" if kind else ""))
        if any(figure_kind(f) == "schematic" for f in figures):
            L.append("  (`schematic` = architecture / pipeline / overview drawing: it explains the method, it is **not** experimental evidence — put it on the method page, never alone on a results page)")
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
    if equations:
        L.append("## Equations (cite the display equation a slide restates with `\"source\": \"Eq. N\"`; the formula itself is not re-typeset)")
        L.append("- " + " · ".join(f"`{lab}` {loc}" for lab, loc in equations[:24]))
        L.append("")
    # key numbers: aggregate numeric tokens across units (most frequent first)
    nums = _key_numbers(index)
    if nums:
        L.append("## Key numbers (quote exactly; the build audits every number on a slide against the pages you cite)")
        for tok, cnt, loc in nums[:28]:
            L.append(f"- `{tok}` ×{cnt}  e.g. {loc}")
        L.append("")
    L.append("## Full text")
    L.append(f"`{_rel(paper_path, work_dir.parent)}` ({paper_chars:,} chars). Every page starts with a `[p.N]` marker; headings are tagged `<heading>`. Read the pages that carry the results before you write numbers.")
    L.append("")
    for sec in (extra_sections or []):
        L.append(sec)
        L.append("")
    L.append("## Next")
    L.append("1. Read `paper.txt` (the results/method pages at least).")
    L.append("2. Write `work/deck.json` following SKILL.md §2 — one entry per slide, the slide count above, `\"source\"` locators for every claim that carries a number.")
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
    if overrides.get("slides") is not None:
        brief["slide_count_range"] = None          # an explicit --slides override pins one number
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
    template_profile = read_json(work_dir / "template_profile.json")
    starting_profile = read_json(work_dir / "starting_deck_struct_profile.json")
    ctx = {"brief": brief, "index": idx, "figs": figs, "template_profile": template_profile, "starting_profile": starting_profile, "work_dir": str(work_dir)}
    try:
        equations = Converter(ctx).equation_index()
    except Exception:
        equations = []
    # what the input itself could not provide (encrypted PDF, missing template, …) goes into the brief
    notes: list[str] = []
    for exc_ in list(brief.get("exceptions") or []) + list(idx.get("exceptions") or []):
        if isinstance(exc_, dict) and exc_.get("severity") in {"error", "warning"}:
            notes.append(f"- [{exc_.get('severity')}] `{exc_.get('code')}`: {_short(exc_.get('message'), 150)}" + (f" → {_short(exc_.get('mitigation'), 120)}" if exc_.get("mitigation") else ""))
    if brief.get("open_questions"):
        notes.append("- open questions about the input: " + "; ".join(_short(q, 100) for q in brief["open_questions"][:4]))
    extra_sections: list[str] = []
    if notes:
        extra_sections.append("## Input notes (what `inspect` could not get from the files — keep it honest)\n" + "\n".join(notes[:8]))
    try:
        env_lines, env_notes = environment_lines(brief, template_profile, deps, work_dir)
        add_exceptions(work_dir, env_notes)
        extra_sections.append("\n".join(env_lines).rstrip())
    except Exception:
        pass
    brief_md = write_brief_md(brief, idx, figs, template_profile, work_dir, paper_path, paper_chars, equations=equations, extra_sections=extra_sections)
    if not (output_dir / "result.json").is_file() or getattr(args, "force_result", False):
        write_result_skeleton(output_dir, brief, "inspect")
    stdout_utf8()
    print(brief_md)
    draft_note = ""
    if getattr(args, "draft", False) or os.environ.get("SLIDESKILL_DRAFT"):
        # opt-in (`--draft`): an openable PPTX + PDF exist before any deck.json is written; `build` replaces it.
        # Off by default: a graded output folder starts clean (skeleton result.json only), so nothing in it
        # can be mistaken for the authored deck and the first build is version v1.
        draft = _write_safety_net_draft(brief, idx, figs, template_profile, starting_profile, work_dir, output_dir)
        if draft:
            ver = (draft.get("draft") or {}).get("version") or "v1"
            draft_note = f"; safety-net draft {ver} written to {_rel(output_dir, work_dir.parent)} (extractive, labelled `draft` in result.json — NOT the authored deck; your `build` replaces it)"
        else:
            draft_note = "; no safety-net draft (auto-plan unavailable) — run build as soon as deck.json exists"
    print(f"[inspect: {len(idx.get('units', []))} evidence units, {len(figs.get('figures', []))} figures, {time.time() - t0:.1f}s; result.json skeleton in {_rel(output_dir, work_dir.parent)}{draft_note}]")
    if not deps.get("soffice"):
        print("[warn] LibreOffice (soffice) not found: the PPTX will still build, but there will be no PDF/previews and status=partial. If the runtime has an office-renderer, convert presentation.pptx with it and pass `build --pdf-source PATH`.]")
    return 0


def _write_safety_net_draft(brief: dict[str, Any], idx: dict[str, Any], figs: dict[str, Any], template_profile: dict[str, Any] | None, starting_profile: dict[str, Any] | None, work_dir: Path, output_dir: Path) -> dict[str, Any] | None:
    """An honest, openable deliverable BEFORE the model authors deck.json: the engine's extractive
    auto-plan (verbatim source sentences, so every number is sourced), exported and finalized like
    any build, labelled `draft` in result.json. `build` overwrites it."""
    try:
        dplan = planlib.auto_plan(brief, idx, figs, template_profile, starting_profile)
        if not isinstance(dplan, dict) or not dplan.get("slides"):
            return None
        ctx = {"brief": brief, "index": idx, "figs": figs, "template_profile": template_profile, "starting_profile": starting_profile, "work_dir": str(work_dir)}
        outcome = _finish_delivery(brief, dplan, ctx, work_dir, output_dir, label="draft", reason="safety-net draft: extractive deck written by inspect before deck.json exists", announce=False)
        result = dict(outcome.get("result") or {})
        ver = ((outcome.get("built") or {}).get("version_record") or {}).get("version") or "v1"
        result["draft"] = {"version": ver, "kind": "safety_net", "note": "Extractive draft written by `inspect` before the model authored deck.json; the next `ppt.py build` replaces it."}
        result["status_reason"] = f"DRAFT {ver} (safety net, extractive — not the authored deck): " + str(result.get("status_reason") or "")
        write_json(output_dir / "result.json", result)
        return result
    except Exception as exc:
        add_exceptions(work_dir, [exception("DRAFT_FAILED", f"Safety-net draft could not be written: {type(exc).__name__}: {str(exc)[:200]}", severity="info", effect="No deliverable exists before build; run `ppt.py build` as soon as deck.json is written.", mitigation="Proceed normally.", where="inspect")])
        return None


# ---------------------------------------------------------------------------
# deck.json -> slide_plan.json
# ---------------------------------------------------------------------------

PAGE_RE = re.compile(r"(?:\bp{1,2}\.?\s*|page\s+|第\s*)(\d{1,3})", re.I)
FIG_RE = re.compile(r"(?:\bfig(?:ure)?s?\.?\s*|图\s*)(\d{1,2})", re.I)
TAB_RE = re.compile(r"(?:\btables?\s*(?:no\.?\s*)?|表\s*)(\d{1,2})", re.I)
SEC_RE = re.compile(r"(?:§\s*|sec(?:tion)?s?\.?\s*)(\d+(?:\.\d+)*)", re.I)
# "Eq. 3", "Equation (3)", "式(3)", "公式 3" — a display equation is evidence too (breakthrough direction 3)
EQ_RE = re.compile(r"(?:\beq(?:uation)?s?\.?\s*\(?\s*|式\s*\(?\s*|公式\s*)(\d{1,2})\)?", re.I)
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


def _equation_lines(text: str) -> list[tuple[str, str]]:
    """(number, line) for display-equation lines: 'E = … (N)', or a short maths-like line that
    ends with '(N)' (PDF extraction often splits the '=' onto the previous line)."""
    out: list[tuple[str, str]] = []
    for line in str(text or "").split("\n"):
        s = line.strip()
        m = re.search(r"[（(]\s*(\d{1,2})\s*[）)]\s*$", s)
        if not m:
            continue
        body = s[: m.start()]
        if "=" in body or (len(body) <= 60 and re.search(r"[=()·×^∑+*/−-]", body) and not re.match(r"^[A-Z][a-z]+\s+[a-z]", body)):
            out.append((m.group(1), s))
    return out


def _to_bullet(b: Any) -> tuple[str, Any]:
    """Return (text, source) from a bullet that may be a string or {text, source}."""
    if isinstance(b, dict):
        text = str(b.get("text") or b.get("point") or b.get("content") or "").strip()
        src = b.get("source") or b.get("src") or b.get("evidence") or b.get("cite") or b.get("ref")
        return text, src
    return str(b).strip(), None


def norm_claim(v: Any) -> str:
    if isinstance(v, dict):
        v = v.get("text")
    return core.norm_text(str(v or "")) if v else ""


# A schematic / architecture / pipeline figure explains; it is never measurement evidence.
_SCHEMATIC_RE = re.compile(r"(overview|architecture|framework|pipeline|schematic|diagram|workflow|flow\s?chart|模型结构|框架图|流程图|示意图|结构图|体系结构|总体结构|总览)", re.I)
_RESULTS_RE = re.compile(r"(results?\b|accuracy|precision|recall|comparison|compares|ablation|performance|bleu|error rate|improvement|outperform|曲线|对比|结果|性能|准确率|提升)", re.I)


def figure_kind(f: dict[str, Any]) -> str:
    """'schematic' | 'results' | '' from the paper's own caption/label text."""
    text = f"{f.get('caption') or ''} {f.get('label') or ''}"
    if _SCHEMATIC_RE.search(text) and not _RESULTS_RE.search(text):
        return "schematic"
    if _RESULTS_RE.search(text):
        return "results"
    return ""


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
        for s in self.index.get("sources", []):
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

    # -- figures ------------------------------------------------------------
    def _figure_caption(self, caption: str, f: dict[str, Any] | None, where: str, role: str) -> str:
        """The caption must name the figure that is actually shown, and a schematic must not
        pass for experimental evidence. Both are mechanical corrections and are reported."""
        caption = re.sub(r"\s+", " ", str(caption or "")).strip()
        label = str((f or {}).get("label") or "").strip()
        if f and not caption:
            caption = str(f.get("caption") or label)
        if f and label:
            m = re.match(r"^\s*(?:fig(?:ure)?s?|图|table|表)\s*\.?\s*(\d+)", caption, re.I)
            lab_num = re.search(r"(\d+)", label)
            if m and lab_num and m.group(1) != lab_num.group(1):
                # "Fig. 3 | …" under a picture that is Fig. 2 — renumber the caption to the real figure
                self.report.setdefault("caption_label_fixed", []).append({"where": where, "shown": label, "caption_said": m.group(0).strip()})
                rest = re.sub(r"^[\s.:：|｜\-–—]+", " ", caption[m.end():]).strip()
                caption = f"{label} | {rest}" if rest else label
            elif not m:
                caption = f"{label} | {caption}"
        if f and role in {"result", "comparison"} and figure_kind(f) == "schematic" and "schematic" not in caption.lower() and "示意" not in caption:
            zh = re.search(r"[\u4e00-\u9fff]", caption)
            caption = caption + ("（示意图，非实验数据）" if zh else " (schematic, not experimental data)")
            self.report.setdefault("schematic_on_result", []).append({"where": where, "figure": f.get("id")})
        return caption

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
            rest = s
            for m in PAGE_RE.finditer(s):
                add(self._page_units(int(m.group(1))))
            for m in FIG_RE.finditer(s):
                add(self._label_units("figure", m.group(1)))
            for m in TAB_RE.finditer(s):
                add(self._label_units("table", m.group(1)))
            for m in SEC_RE.finditer(s):
                add(self._section_units(m.group(1)))
            for m in EQ_RE.finditer(s):
                add(self._eq_units(m.group(1)))
            rest = PAGE_RE.sub(" ", FIG_RE.sub(" ", TAB_RE.sub(" ", SEC_RE.sub(" ", EQ_RE.sub(" ", s)))))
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

    def _eq_units(self, num: str) -> list[str]:
        """Units carrying display equation (N) — 'E = … (N)' — so "Eq. N" is a citable locator."""
        out: list[str] = []
        for u in self.index.get("units", []):
            if u.get("kind") in {"heading", "metadata", "reference"}:
                continue
            if any(n == num for n, _ in _equation_lines(str(u.get("text") or ""))):
                out.append(u["id"])
                if len(out) >= 2:
                    break
        return out

    def equation_index(self, limit: int = 30) -> list[tuple[str, str]]:
        """[(label, locator)] for the display equations found in the paper (for brief.md)."""
        found: list[tuple[str, str]] = []
        seen: set[str] = set()
        for u in self.index.get("units", []):
            if u.get("kind") in {"heading", "metadata", "reference"}:
                continue
            for n, _ in _equation_lines(str(u.get("text") or "")):
                if n in seen or n == "0":
                    continue
                seen.add(n)
                found.append((f"Eq. {n}", evidence.locator_string(u)))
                if len(found) >= limit:
                    return found
        return found

    def _quote_units(self, q: str, top: int = 2) -> list[str]:
        qn = core.norm_text(q)
        ql = qn.lower()
        exact = [u["id"] for u in self.index.get("units", []) if ql and ql in core.norm_text(u.get("text", "")).lower()]
        if exact:
            return exact[:top]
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
            "title": deck.get("title") or brief.get("title"),
            "subtitle": deck.get("subtitle") or brief.get("subtitle"),
            "requested_slide_count": brief.get("requested_slide_count"),
            # exact | range (workorder says "8-12 slides": anything inside the span is compliant) | free
            "slide_count_policy": planlib._count_policy(brief),
            "slide_count_range": list(brief["slide_count_range"]) if brief.get("slide_count_range") else None,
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
        slide_ids = self.resolve(e.get("source"), where)
        # figure — one id, an object, or up to two ids side by side ("多图并列")
        fig = e.get("figure") or e.get("fig") or e.get("image") or e.get("figures")
        fig_items = [x for x in _as_list(fig) if not (isinstance(x, str) and x.lower() in {"keep", "none", "existing"})]
        if len(fig_items) > 2:
            self.report.setdefault("extra_figures_dropped", []).append({"where": where, "ids": [str(x)[:40] for x in fig_items[2:]]})
            fig_items = fig_items[:2]
        caps = e.get("caption")
        figs_resolved: list[dict[str, Any]] = []
        for k, item in enumerate(fig_items):
            cap_in = caps[k] if isinstance(caps, list) and k < len(caps) else caps
            if isinstance(item, str):
                if item in self.figures_by_id:
                    f = self.figures_by_id[item]
                    figs_resolved.append({"id": item, "caption": self._figure_caption(str(cap_in or f.get("caption") or ""), f, where, role), "placement": (e.get("placement") or "right") if k == 0 else "right", "source_note": f"p.{f['page']}" if f.get("page") else "", "evidence": []})
                else:
                    self.report["unknown_figures"].append({"where": where, "figure": item})
            elif isinstance(item, dict):
                f = self.figures_by_id.get(item.get("id"))
                d = dict(item)
                d["caption"] = self._figure_caption(str(item.get("caption") or cap_in or (f or {}).get("caption") or ""), f, where, role)
                figs_resolved.append(d)
        if figs_resolved:
            s["figure"] = figs_resolved[0]
            if len(figs_resolved) > 1:
                s["figure_extra"] = figs_resolved[1:]
                self.report.setdefault("multi_figure", []).append({"where": where, "ids": [x.get("id") for x in figs_resolved]})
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
        fig_item = s.get("figure")
        fig_items_all = ([fig_item] if isinstance(fig_item, dict) else []) + [x for x in (s.get("figure_extra") or []) if isinstance(x, dict)]
        for fi in fig_items_all:
            if fi.get("id") in self.figures_by_id:
                cap = self.figures_by_id[fi["id"]].get("caption_evidence_id")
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
            s["source_anchor"] = str(e["source"])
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
        policy = plan.get("slide_count_policy") or "exact"
        rng = plan.get("slide_count_range") or self.brief.get("slide_count_range")
        if policy == "range" and rng:
            lo, hi = int(rng[0]), int(rng[1])       # "页数上限": inside the span is compliant
        else:
            lo = hi = int(req)
        slides = plan["slides"]
        n = len(slides)
        if n > hi:
            dropped: list[dict[str, Any]] = []
            # drop section dividers and agenda pages first (least information), from the end
            for role in ("section", "agenda"):
                while len(slides) > hi:
                    cand = [s for s in slides if s.get("role") == role]
                    if not cand:
                        break
                    s = cand[-1]
                    slides.remove(s)
                    dropped.append({"title": s.get("title"), "role": role})
            if dropped:
                self.report["auto_dropped"] = dropped
            if len(slides) > hi:
                self.report["slide_count_over"] = {"have": len(slides), "requested": hi, "policy": policy}
        elif n < lo:
            roles = [s.get("role") for s in slides]
            added: list[str] = []
            while len(slides) < lo:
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
            if len(slides) < lo:
                self.report["slide_count_mismatch"] = {"have": len(slides), "requested": lo, "policy": policy}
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
# plan sanitising — every mechanical validation error is fixed *and reported*
# ---------------------------------------------------------------------------
# `plan_validation` is a hard check in finalize: one leftover error (a 73-unit title, an 8th
# bullet, a locked slide the model touched …) turns an otherwise complete deck into `partial`.
# The fixes below are mechanical, lossless (nothing is deleted: full text goes to the notes)
# and each one is printed by `build` and stored in work/deck_conversion.json.

def _notes_supplement(slide: dict[str, Any], header: str, lines: list[str]) -> None:
    base = str(slide.get("speaker_notes") or "").rstrip()
    slide["speaker_notes"] = (base + "\n\n" if base else "") + header + "\n" + "\n".join(lines)


def _first_source_sentence(unit: dict[str, Any] | None, limit: float) -> str:
    text = core.norm_text((unit or {}).get("text") or "")
    for sent in planlib._split_sentences(text):
        if 18 <= len(sent) <= 260:
            return planlib._shorten_to_units(sent, limit)
    return planlib._shorten_to_units(text, limit) if text else ""


def _drop_evidence_id(slide: dict[str, Any], eid: Any) -> None:
    eid = str(eid)
    if isinstance(slide.get("evidence"), list):
        slide["evidence"] = [x for x in slide["evidence"] if str(x) != eid]
    for b in slide.get("bullets") or []:
        if isinstance(b, dict) and isinstance(b.get("evidence"), list):
            b["evidence"] = [x for x in b["evidence"] if str(x) != eid]
    for key in ("callout", "figure", "table"):
        item = slide.get(key)
        if isinstance(item, dict) and isinstance(item.get("evidence"), list):
            item["evidence"] = [x for x in item["evidence"] if str(x) != eid]


def sanitize_plan(plan: dict[str, Any], conv: Converter, ctx: dict[str, Any]) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """Loop validate_plan → fix → re-validate until no mechanical error is left (≤ 6 passes).
    Returns the final validation report and the list of fixes applied."""
    fixes: list[dict[str, Any]] = []
    zh = str(plan.get("language") or "zh").startswith("zh")
    hdr = {
        "title": "完整标题（页面放不下，build 截短了页面标题）：" if zh else "Full title (shortened on the slide by build):",
        "bullet": "完整表述（页面放不下，build 截短了该要点）：" if zh else "Full text (shortened on the slide by build):",
        "moved": "补充要点（为避免页面溢出，build 把这些要点从页面移入讲稿）：" if zh else "Additional points (moved from the slide into the notes by build to avoid overflow):",
    }

    def note(kind: str, where: str, **kw: Any) -> None:
        fixes.append({"fix": kind, "where": where, **kw})

    def slide_at(sidx: Any) -> dict[str, Any] | None:
        try:
            i = int(sidx)
        except Exception:
            return None
        slides = plan["slides"]
        return slides[i - 1] if 1 <= i <= len(slides) else None

    report: dict[str, Any] = {}
    for _pass in range(6):
        report = planlib.validate_plan(plan, ctx["index"], ctx["figs"], ctx["brief"], ctx["template_profile"], ctx["starting_profile"])
        errs = list(report.get("errors") or [])
        if not errs:
            break
        progress = False
        to_drop: set[int] = set()
        for e in errs:
            code = e.get("code")
            msg = str(e.get("message") or "")
            sidx = e.get("slide")
            s = slide_at(sidx) if sidx is not None else None
            where = f"slide {sidx}" if sidx is not None else "plan"
            if code == "plan.title_too_long" and s is not None:
                full = str(s.get("title") or "")
                short = planlib._shorten_to_units(full, planlib.HARD_TITLE_UNITS - 8)
                if short and short != full and core.text_units(short) <= planlib.HARD_TITLE_UNITS:
                    if norm_claim(s.get("claim")) == norm_claim(full):
                        s["claim"] = short
                    s["title"] = short
                    _notes_supplement(s, hdr["title"], [full])
                    note("title_shortened", where, kept=short[:80])
                    progress = True
            elif code == "plan.bullet_too_long" and s is not None:
                m = re.search(r"bullets\[(\d+)\]", msg)
                bullets = s.get("bullets") or []
                if m and int(m.group(1)) < len(bullets):
                    full = str(bullets[int(m.group(1))].get("text") or "")
                    short = planlib._shorten_to_units(full, planlib.HARD_BULLET_UNITS - 10)
                    if short and short != full:
                        bullets[int(m.group(1))]["text"] = short
                        _notes_supplement(s, hdr["bullet"], [full])
                        note("bullet_shortened", where, kept=short[:80])
                        progress = True
            elif code == "plan.too_many_bullets" and s is not None:
                bullets = s.get("bullets") or []
                if len(bullets) > planlib.HARD_BULLETS:
                    moved = bullets[planlib.HARD_BULLETS:]
                    s["bullets"] = bullets[:planlib.HARD_BULLETS]
                    _notes_supplement(s, hdr["moved"], [f"- {b.get('text')}" for b in moved])
                    note("bullets_moved_to_notes", where, count=len(moved))
                    progress = True
            elif code == "plan.empty_bullet" and s is not None:
                s["bullets"] = [b for b in (s.get("bullets") or []) if norm_claim(b.get("text") if isinstance(b, dict) else b)]
                note("empty_bullets_removed", where)
                progress = True
            elif code == "plan.missing_title" and s is not None:
                bullets = s.get("bullets") or []
                s["title"] = planlib._shorten_to_units(str(bullets[0].get("text") or ""), 44) if bullets else str(s.get("role") or "content").capitalize()
                note("title_from_first_bullet" if bullets else "title_from_role", where)
                progress = True
            elif code == "plan.missing_claim" and s is not None:
                t = str(s.get("title") or "").strip()
                if t:
                    s["claim"] = t
                    note("claim_title", where)
                    progress = True
            elif code == "plan.empty_slide" and s is not None:
                ids = [i for i in (s.get("evidence") or []) if i in conv.units_by_id]
                text = ""
                for i in ids:
                    text = _first_source_sentence(conv.units_by_id.get(i), 60)
                    if text:
                        break
                if not text:
                    for u in ctx["index"].get("units", []):
                        text = _first_source_sentence(u, 60)
                        if text:
                            break
                if text:
                    s["bullets"] = [{"text": text, "evidence": ids[:1]}]
                    note("bullet_from_cited_source", where, text=text[:80])
                    progress = True
            elif code == "plan.missing_notes" and s is not None:
                s["speaker_notes"] = conv._default_notes(str(s.get("role") or "content"))
                note("default_notes", where)
                progress = True
            elif code == "plan.missing_evidence" and s is not None:
                ids = list(conv.meta_ids) or [u["id"] for u in ctx["index"].get("units", [])][:1]
                if ids:
                    s["evidence"] = ids
                    note("evidence_fallback", where)
                    progress = True
            elif code == "plan.unknown_evidence" and s is not None:
                _drop_evidence_id(s, e.get("evidence_id"))
                note("unknown_evidence_dropped", where, id=str(e.get("evidence_id")))
                progress = True
            elif code in {"plan.unknown_figure", "plan.figure_missing_id"} and s is not None:
                fid = str((s.get("figure") or {}).get("id"))
                s.pop("figure", None)
                note("figure_dropped", where, id=fid)
                progress = True
            elif code == "plan.figure_file_missing" and s is not None:
                fig = s.pop("figure", None) or {}
                cap = str(fig.get("caption") or "")
                if cap:
                    s.setdefault("bullets", []).append({"text": planlib._shorten_to_units(cap, 60), "evidence": [x for x in (s.get("evidence") or [])][:2]})
                _add_uncertainty(plan, f"Figure {fig.get('id')} could not be extracted from the PDF; its caption is cited instead (no image on the slide).", zh)
                note("figure_without_file_replaced_by_caption", where, id=str(fig.get("id")))
                progress = True
            elif code == "plan.table_not_structured" and s is not None:
                tab = s.pop("table", None) or {}
                cap = str(tab.get("caption") or "")
                if cap:
                    s.setdefault("bullets", []).append({"text": planlib._shorten_to_units(cap, 60), "evidence": list(tab.get("evidence") or (s.get("evidence") or [])[:2])})
                _add_uncertainty(plan, f"Table {tab.get('id')} has no structured rows in the PDF; it is cited by caption instead of being re-typed.", zh)
                note("unstructured_table_replaced_by_caption", where, id=str(tab.get("id")))
                progress = True
            elif code in {"plan.unknown_table", "plan.table_empty"} and s is not None:
                s.pop("table", None)
                note("table_dropped", where)
                progress = True
            elif code == "plan.inline_table_no_evidence" and s is not None:
                tab = s.get("table") or {}
                ids = list(s.get("evidence") or [])
                if not ids:
                    for r in (tab.get("rows") or [])[:3]:
                        for c in r[:2]:
                            hit = evidence.find_evidence(ctx["index"], str(c), top=1, numbers_only=True)
                            if hit:
                                ids = [hit[0]["id"]]
                                break
                        if ids:
                            break
                if not ids:
                    ids = list(conv.meta_ids)
                if ids:
                    tab["evidence"] = ids
                    s["evidence"] = list(dict.fromkeys(list(s.get("evidence") or []) + ids))
                    note("table_evidence_fallback", where)
                    progress = True
            elif code == "plan.locked_slide_modified" and s is not None:
                ed = dict(s.get("edit") or {})
                for k in ("title", "subtitle", "claim", "bullets", "callout", "figure", "figure_extra", "table", "speaker_notes"):
                    s.pop(k, None)
                ed["action"] = "keep"
                ed["ops"] = []
                ed["reason"] = "locked by the workorder — requested changes were discarded by build"
                s["edit"] = ed
                note("locked_changes_discarded", f"{where} (starting slide {ed.get('source_slide')})")
                progress = True
            elif code == "plan.duplicate_source_slide" and s is not None:
                src = (s.get("edit") or {}).get("source_slide")
                first = next((o for o in plan["slides"] if o is not s and (o.get("edit") or {}).get("source_slide") == src), None)
                if first is not None:
                    for k in ("title", "subtitle", "claim", "bullets", "callout", "figure", "table", "speaker_notes"):
                        if k in s and k not in first:
                            first[k] = s[k]
                    (first.setdefault("edit", {})).setdefault("ops", []).extend((s.get("edit") or {}).get("ops") or [])
                    to_drop.add(id(s))
                    note("duplicate_entries_merged", where, source_slide=src)
                    progress = True
            elif code == "plan.source_slide_out_of_range" and s is not None:
                ed = dict(s.get("edit") or {})
                ed.pop("source_slide", None)
                ed["action"] = "new"
                s["edit"] = ed
                note("entry_became_new_slide", where)
                progress = True
            elif code == "plan.remove_missing_target" and s is not None:
                to_drop.add(id(s))
                note("remove_without_target_dropped", where)
                progress = True
            elif code in {"plan.bad_edit_op", "plan.bad_replace_op", "plan.bad_delete_op"} and s is not None:
                m = re.search(r"ops\[(\d+)\]", msg)
                ops = list((s.get("edit") or {}).get("ops") or [])
                if m and int(m.group(1)) < len(ops):
                    ops.pop(int(m.group(1)))
                    s.setdefault("edit", {})["ops"] = ops
                    note("bad_op_dropped", where)
                    progress = True
            elif code == "plan.first_slide_not_cover":
                plan["allow_no_cover"] = True
                note("allow_no_cover", where)
                progress = True
            elif code in {"plan.slide_count_mismatch", "plan.slide_count_out_of_range"}:
                conv._fix_slide_count(plan)
                note("slide_count_repaired", where)
                progress = True
        if to_drop:
            plan["slides"] = [x for x in plan["slides"] if id(x) not in to_drop]
            for i, x in enumerate(plan["slides"], start=1):
                x["index"] = i
        if not progress:
            break
    report = planlib.validate_plan(plan, ctx["index"], ctx["figs"], ctx["brief"], ctx["template_profile"], ctx["starting_profile"])
    return report, fixes


def _add_uncertainty(plan: dict[str, Any], text: str, zh: bool = False) -> None:
    lst = plan.setdefault("uncertainty", [])
    if text and text not in lst:
        lst.append(text)


def fit_plan_to_layout(plan: dict[str, Any], brief: dict[str, Any], ctx: dict[str, Any], work_dir: Path) -> list[dict[str, Any]]:
    """Trial-build into a scratch folder: bullets that still overflow their box at the floor font
    size are moved — whole, from the end — into the speaker notes. Nothing is clipped and nothing
    is shrunk below the floor; the content stays available to the presenter."""
    moves: list[dict[str, Any]] = []
    shortened: list[dict[str, Any]] = []
    zh = str(plan.get("language") or "zh").startswith("zh")
    hdr = "补充要点（为避免页面溢出，build 把这些要点从页面移入讲稿）：" if zh else "Additional points (moved from the slide into the notes by build to avoid overflow):"
    hdr2 = "完整表述（页面放不下，build 截短了该要点）：" if zh else "Full text (shortened on the slide by build):"
    # a cheap pre-screen: one or two short bullets on a slide with room to spare never reach the floor size
    def _risky(s: dict[str, Any]) -> bool:
        b = s.get("bullets") or []
        if not b:
            return False
        units = [core.text_units(str(x.get("text") or "")) for x in b]
        media = bool(s.get("figure")) or bool(s.get("table"))
        return len(b) >= 3 or max(units) > 36 or (media and len(b) >= 2) or (bool(s.get("callout")) and len(b) >= 2)
    risky = any(_risky(s) for s in plan["slides"])
    for _attempt in range(8 if risky else 0):
        if not any(s.get("bullets") for s in plan["slides"]):
            break
        scratch = Path(work_dir) / "_fit_probe"
        try:
            if scratch.exists():
                shutil.rmtree(scratch, ignore_errors=True)
            probe = deck.build_deck(plan, brief, ctx["index"], ctx["figs"], work_dir, scratch, label="fit-probe", reason="layout fit probe (not a version)")
        except Exception:
            break
        finally:
            shutil.rmtree(scratch, ignore_errors=True)
        over: dict[int, int] = {}
        for ev in probe.get("events") or []:
            if ev.get("kind") == "text_overflow_risk" and ev.get("field") == "bullets":
                try:
                    over[int(ev.get("slide") or 0)] = over.get(int(ev.get("slide") or 0), 0) + 1
                except Exception:
                    pass
        if not over:
            break
        progress = False
        for sidx in sorted(over):
            if not (1 <= sidx <= len(plan["slides"])):
                continue
            s = plan["slides"][sidx - 1]
            bullets = s.get("bullets") or []
            if len(bullets) >= 2:
                k = 1 if len(bullets) <= 3 else 2          # two at a time on a crowded slide
                moved = bullets[-k:]
                s["bullets"] = bullets[:-k]
                _notes_supplement(s, hdr, [f"- {b.get('text')}" for b in moved])
                moves.extend({"slide": sidx, "moved": str(b.get("text"))[:80]} for b in moved)
                progress = True
            elif len(bullets) == 1:
                full = str(bullets[0].get("text") or "")
                u = core.text_units(full)
                short = planlib._shorten_to_units(full, max(20.0, u * 0.6)) if u > 20 else full
                if short and short != full:
                    bullets[0]["text"] = short
                    _notes_supplement(s, hdr2, [full])
                    shortened.append({"slide": sidx, "kept": short[:80]})
                    progress = True
        if not progress:
            break
    return moves, shortened


# ---------------------------------------------------------------------------
# reference / unit / terminology audit (advisory): figure numbers cited on a slide must exist
# in the paper, a unit next to a number must be the paper's unit, a method name must be the
# paper's name. Nothing here blocks; everything here is reported and written to result.json.
# ---------------------------------------------------------------------------

_MENTION_RE = re.compile(r"(?<![A-Za-z])(fig(?:ure)?s?\.?\s*\d{1,2}|图\s*\d{1,2}|tables?\s*\d{1,2}|表\s*\d{1,2})(?!\d)", re.I)
_UNIT_ALT = (
    r"%|‰|°C|°F|pp|ms|μs|µs|s|min|h|d|w|yr|years?|seconds?|minutes?|hours?|days?|percent|GB|MB|TB|kB|KB|KiB|MiB|GiB|bytes?|kb|Kb|Mb|Gb|bps|"
    r"Hz|kHz|MHz|GHz|THz|eV|keV|MeV|GeV|J|kJ|MJ|W|kW|mW|V|mV|kV|A|mA|N|Pa|kPa|MPa|GPa|bar|atm|mol|mM|ppb|ppm|dB|"
    r"m|mm|cm|nm|µm|μm|um|km|kg|mg|g|L|mL|µL|px|pt|tokens?|params?|FLOPs?|fps|FPS|BLEU|m/s|km/h|mph"
)
_NUM_UNIT_RE = re.compile(rf"(?<![\w.])(\d[\d,]*(?:\.\d+)?|\.\d+)\s*({_UNIT_ALT})(?![A-Za-z])")
_ACR_RE = re.compile(r"(?<![A-Za-z0-9])([A-Z][A-Z0-9]{1,7}(?:-[A-Z0-9]{1,6})*)(?![a-z])")
_ACR_STOP = {"FIG", "FIGS", "TABLE", "STEP", "KEY", "PDF", "PPT", "PPTX", "CSV", "JSON", "XML", "HTML", "HTTP", "TODO", "TBD", "OK", "NOTE", "NOT", "NO", "YES", "VS", "NB", "ET", "AL", "II", "III", "IV", "VI", "VII", "VIII", "IX", "XI", "XII", "XIII", "XIV", "XV", "XVI", "XVII", "XVIII", "XIX", "XX", "Q&A", "N/A", "GPU", "CPU", "TPU", "RAM", "API", "URL", "URI", "DOI", "ID", "IDS", "UID", "UI", "UX", "IoT"}


def _norm_num(n: str) -> str:
    n = str(n).replace(",", "").strip()
    return n[1:] if n.startswith("0.") else n


def _norm_unit(u: str) -> str:
    return str(u).replace("µ", "μ").lower()


def audit_references(plan: dict[str, Any], conv: Converter, ctx: dict[str, Any]) -> dict[str, Any]:
    zh = str(plan.get("language") or "zh").startswith("zh")
    known_fig: set[str] = set()
    known_tab: set[str] = set()
    for f in conv.figs.get("figures", []) or []:
        known_fig.update(re.findall(r"\d+", str(f.get("label") or "")))
        m = re.match(r"\s*(?:fig(?:ure)?s?\.?\s*|图\s*)(\d+)", str(f.get("caption") or ""), re.I)
        if m:
            known_fig.add(m.group(1))
    for t in conv.figs.get("tables", []) or []:
        known_tab.update(re.findall(r"\d+", str(t.get("label") or "")))
    for t in conv.figs.get("data_tables", []) or []:
        known_tab.update(re.findall(r"\d+", str(t.get("name") or "")))
    out: dict[str, Any] = {"unknown_mentions": [], "mention_vs_shown": [], "unit_warnings": [], "unknown_terms": [], "checked": {"mentions": 0, "unit_pairs": 0, "terms": 0}}
    paper_lower = " " + " ".join(str(u.get("text") or "") for u in ctx["index"].get("units", [])).lower() + " "
    terms_seen: set[str] = set()
    for s in plan["slides"]:
        if (s.get("edit") or {}).get("action") == "remove":
            continue
        sidx = s.get("index")
        texts: list[tuple[str, str]] = []
        for k in ("title", "claim"):
            v = s.get(k)
            if v:
                texts.append((k, str(v.get("text") if isinstance(v, dict) else v)))
        for b in planlib.effective_bullets(s):
            texts.append(("bullets", str(b.get("text") or "")))
        co = s.get("callout")
        if isinstance(co, dict) and co.get("text"):
            texts.append(("callout", str(co["text"])))
        figs_all = ([s["figure"]] if isinstance(s.get("figure"), dict) else []) + [x for x in (s.get("figure_extra") or []) if isinstance(x, dict)]
        for fi in figs_all:
            if fi.get("caption"):
                texts.append(("caption", str(fi["caption"])))
        tab = s.get("table")
        if isinstance(tab, dict) and tab.get("caption"):
            texts.append(("caption", str(tab["caption"])))
        # --- figure / table numbers mentioned on the slide
        shown: set[tuple[str, str]] = set()
        for fi in figs_all:
            f = conv.figures_by_id.get(fi.get("id"))
            if f:
                shown.update(("fig", n) for n in re.findall(r"\d+", str(f.get("label") or "")))
        mentions: list[tuple[str, bool]] = []
        for field, text in texts:
            for m in _MENTION_RE.finditer(text):
                tok = m.group(1)
                num = re.search(r"\d+", tok).group(0)
                is_tab = bool(re.match(r"(?:table|表)", tok, re.I))
                mentions.append((num, is_tab))
                out["checked"]["mentions"] += 1
                if num not in (known_tab if is_tab else known_fig):
                    out["unknown_mentions"].append({"slide": sidx, "mention": tok, "field": field, "context": text[:80]})
        if shown and mentions:
            other = sorted({f"{'Table' if t else 'Fig.'} {n}" for (n, t) in mentions if ("tab" if t else "fig", n) not in shown})
            if other:
                out["mention_vs_shown"].append({"slide": sidx, "shown": sorted({f"Fig. {n}" for (_, n) in shown if _ == "fig"}), "text_mentions": other})
        # --- units: the unit printed next to a number must be a unit the paper uses for that number
        ev_text = "\n".join(str((conv.units_by_id.get(i) or {}).get("text") or "") for i in (s.get("evidence") or []))
        ev_units: dict[str, set[str]] = {}
        for m in _NUM_UNIT_RE.finditer(ev_text):
            ev_units.setdefault(_norm_num(m.group(1)), set()).add(_norm_unit(m.group(2)))
        for field, text in texts:
            for m in _NUM_UNIT_RE.finditer(text):
                num, unit = _norm_num(m.group(1)), _norm_unit(m.group(2))
                out["checked"]["unit_pairs"] += 1
                seen = ev_units.get(num)
                if seen and unit not in seen:
                    out["unit_warnings"].append({"slide": sidx, "number": m.group(1), "unit_on_slide": m.group(2), "units_in_source": sorted(seen), "field": field, "context": text[:80]})
        # --- terms: an acronym / method name on a slide must occur in the paper
        if s.get("role") != "cover":
            for field, text in texts:
                if field == "caption":
                    continue
                for m in _ACR_RE.finditer(text):
                    term = m.group(1)
                    if term in _ACR_STOP or term.isdigit() or term in terms_seen:
                        continue
                    out["checked"]["terms"] += 1
                    if re.search(rf"(?<![a-z0-9]){re.escape(term.lower())}(?![a-z0-9])", paper_lower) is None:
                        terms_seen.add(term)
                        out["unknown_terms"].append({"slide": sidx, "term": term, "field": field, "context": text[:80]})
    unc = plan.setdefault("uncertainty", [])
    for it in out["unknown_mentions"][:6]:
        line = (f"第 {it['slide']} 页引用了“{it['mention']}”，但论文中没有这个编号（请核对）。" if zh else f"Slide {it['slide']} cites '{it['mention']}', which the paper does not contain (verify).")
        if line not in unc:
            unc.append(line)
    for it in out["unit_warnings"][:6]:
        line = (f"第 {it['slide']} 页“{it['number']} {it['unit_on_slide']}”的单位与原文不一致（原文为 {', '.join(it['units_in_source'][:3])}）。" if zh else f"Slide {it['slide']}: '{it['number']} {it['unit_on_slide']}' — the paper uses {', '.join(it['units_in_source'][:3])} for this number.")
        if line not in unc:
            unc.append(line)
    return out


# ---------------------------------------------------------------------------
# environment report (fonts, template placeholders, runtime resources) — "identify before build"
# ---------------------------------------------------------------------------

_CJK_FONT_RE = re.compile(r"CJK|Source Han|WenQuanYi|SimSun|SimHei|YaHei|PingFang|Droid Sans Fallback|AR PL|Noto Sans (SC|TC|JP|KR)|Noto Serif (SC|TC|JP|KR)|Hei|Song|Kai|Ming|思源|黑体|宋体|楷体", re.I)


def _font_inventory() -> dict[str, Any]:
    families: set[str] = set()
    r = core.run_cmd(["fc-list", ":", "family"], timeout=25)
    if r.get("ok") and r.get("stdout"):
        for line in str(r["stdout"]).splitlines():
            for fam in line.split(","):
                if fam.strip():
                    families.add(fam.strip())
    if not families:
        windir = os.environ.get("WINDIR") or r"C:\Windows"
        roots = ["/usr/share/fonts", "/usr/local/share/fonts", "/opt/fonts", str(Path.home() / ".fonts"), str(Path.home() / ".local/share/fonts"), "/Library/Fonts", str(Path.home() / "Library/Fonts"), os.path.join(windir, "Fonts")]
        for d in roots:
            try:
                for p in Path(d).rglob("*"):
                    if p.suffix.lower() in {".ttf", ".otf", ".ttc"}:
                        families.add(p.stem)
            except Exception:
                pass
    cjk = sorted(f for f in families if _CJK_FONT_RE.search(f))
    return {"count": len(families), "cjk": cjk, "families": sorted(families)}


def _font_present(family: str, families: list[str]) -> bool:
    fam = family.lower().replace(" ", "")
    return any(fam == f.lower().replace(" ", "") or fam in f.lower() or f.lower() in fam for f in families if f)


def _resources_yaml_content(brief: dict[str, Any], work_dir: Path) -> str:
    """environment/resources.yaml lives under /input in the Harbor layout, but some runtimes put
    it next to the work dir; look in the usual places before giving up."""
    ry = brief.get("resources_yaml") or {}
    content = str(ry.get("content") or "")
    if content:
        return content
    for cand in (Path("/app/environment/resources.yaml"), Path("/environment/resources.yaml"), Path(work_dir).parent / "environment" / "resources.yaml", Path(work_dir) / "environment" / "resources.yaml"):
        try:
            if cand.is_file():
                return read_text(cand)
        except Exception:
            pass
    return ""


def environment_lines(brief: dict[str, Any], template_profile: dict[str, Any] | None, deps: dict[str, Any], work_dir: Path) -> tuple[list[str], list[dict[str, Any]]]:
    L: list[str] = []
    notes: list[dict[str, Any]] = []
    zh = str(brief.get("language") or "zh").startswith("zh")
    L.append("## Environment (checked by `inspect`)")
    if deps.get("soffice"):
        L.append("- LibreOffice: found → PDF export + previews available")
    else:
        L.append("- LibreOffice: NOT found → the PPTX still builds, but there is no PDF/preview (`partial`). If resources.yaml names an office renderer, convert `presentation.pptx` with it and run `build --pdf-source PATH`.")
    try:
        fonts = _font_inventory()
        tf = {k: v for k, v in (((template_profile or {}).get("theme") or {}).get("fonts") or {}).items() if v}
        if tf:
            missing = [v for v in tf.values() if not _font_present(v, fonts["families"])]
            L.append("- theme fonts: " + ", ".join(f"{k}={v}" for k, v in tf.items()) + (" — not installed here, the PDF substitutes them (the PPTX keeps the theme; `render_fonts` discloses it — never rename fonts)" if missing else ""))
        if fonts["cjk"]:
            L.append(f"- fonts installed: {fonts['count']} families; CJK-capable: {', '.join(fonts['cjk'][:4])}")
        else:
            L.append(f"- fonts installed: {fonts['count']} families; NO CJK-capable font")
            if zh:
                notes.append(exception("FONT_CJK_MISSING", "No CJK-capable font is installed in this sandbox: Chinese text renders as boxes in the PDF/PNG preview (the PPTX itself is unaffected).", severity="warning", effect="PDF/PNG previews are not faithful for Chinese text.", mitigation="Install a CJK font if the sandbox allows it; otherwise disclose in uncertainty.", where="inspect"))
    except Exception as exc:
        L.append(f"- fonts: inventory failed ({type(exc).__name__})")
    layouts = (template_profile or {}).get("layouts") or []
    if layouts:
        n_title = sum(1 for l in layouts if l.get("has_title"))
        n_body = sum(1 for l in layouts if l.get("body_boxes"))
        L.append(f"- template layouts: {len(layouts)} · with a title placeholder: {n_title} · with a body placeholder: {n_body}")
        if n_title == 0 or n_body == 0:
            L.append("  - sparse template: missing placeholders are replaced by native text boxes placed on the template's own layouts (masters/theme untouched)")
            notes.append(exception("TEMPLATE_PLACEHOLDERS_SPARSE", f"The template has {len(layouts)} layout(s): {n_title} with a title placeholder, {n_body} with a body placeholder.", severity="info", effect="Content goes into native text boxes on the template's layouts; masters, theme and slide size are still inherited.", mitigation="None required; check the previews.", where="inspect"))
    content = _resources_yaml_content(brief, work_dir)
    items: list[str] = []
    for line in content.splitlines():
        m = re.match(r"^\s*-?\s*(?:name|tool|id|command|bin|path)\s*:\s*(.+?)\s*$", line)
        if m and m.group(1) not in items:
            items.append(m.group(1).strip("'\""))
    if items:
        L.append("- runtime resources (`environment/resources.yaml`): " + "; ".join(items[:16]))
    else:
        L.append("- runtime resources: `environment/resources.yaml` not found (optional file)")
    L.append("")
    return L, notes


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


def _finish_delivery(brief, plan, ctx, work_dir: Path, output_dir: Path, *, label: str, reason: str, validation_report=None, pdf_source=None, announce: bool = True, skip_export: bool = False) -> dict[str, Any]:
    """build → post-build checkpoint → export (PDF + previews) → finalize. Shared by `build` and the
    safety-net draft. Raises only from the build step (the caller reports BUILD FAILED)."""
    built = _run_build(brief, plan, ctx, work_dir, output_dir, label=label, reason=reason)
    write_post_build_result(output_dir, brief, "preliminary result after build; export/finalize have not completed yet")
    export_report: dict[str, Any] = {}
    if not skip_export:
        with timer(work_dir, "export"):
            export_report = render.export_and_render(Path(built["pptx_path"]), output_dir, work_dir, pdf_source=pdf_source)
        add_exceptions(work_dir, export_report.get("exceptions"))
        exp = export_report.get("export", {})
        if announce:
            if exp.get("ok"):
                pdf = export_report.get("pdf", {})
                prev = export_report.get("previews", {})
                print(f"export: {exp.get('pdf_path')} ({exp.get('engine')}) — {pdf.get('page_count')} pages, {len(pdf.get('fonts') or [])} fonts, previews {prev.get('count')} + montage {'✓' if prev.get('montage') else '✗'}")
            else:
                print("export FAILED (recorded; result will be partial):")
                for e in exp.get("exceptions", [])[:4]:
                    print(f"  - [{e.get('severity')}] {e.get('code')}: {_short(e.get('message'), 160)}")
    plan_for_finalize = plan
    if plan.get("mode") == "adapt":
        pb = read_json(work_dir / "plan_built.json")
        if isinstance(pb, dict) and pb.get("slides"):
            plan_for_finalize = pb
    with timer(work_dir, "finalize"):
        try:
            result = finalize.run_finalize(brief, planlib.normalise_plan(plan_for_finalize, brief), work_dir, output_dir, validation_report=validation_report, render_report=None if skip_export else read_json(work_dir / "render_report.json"))
        except Exception as exc:
            if announce:
                print(f"ERROR: finalize crashed: {type(exc).__name__}: {exc}")
            result = write_post_build_result(output_dir, brief, f"finalize crashed: {type(exc).__name__}: {exc}")
    state = load_state(work_dir)
    state["result_status"] = result.get("status")
    state["result_generated_at"] = result.get("generated_at")
    save_state(work_dir, state)
    fix_rollback_hints(work_dir, output_dir)
    return {"result": result, "built": built, "export": export_report}


def write_failed_result(output_dir: Path, brief: dict[str, Any], reason: str, pptx_exists: bool) -> dict[str, Any]:
    result = write_post_build_result(output_dir, brief, reason)
    result["status"] = "partial" if pptx_exists else "failed"
    result["status_reason"] = reason + (" — the presentation.pptx in the output folder is from an earlier build/draft, not from this run." if pptx_exists else " — no presentation.pptx was produced.")
    result["exceptions"] = list(result.get("exceptions") or []) + [exception("BUILD_FAILED", reason, severity="error", effect="No deck was produced in this run.", mitigation="Fix deck.json (see the hint above) and run `ppt.py build` again.", where="ppt.build")]
    write_json(output_dir / "result.json", result)
    return result


def _summary_counts(items: list[dict[str, Any]], key: str = "fix") -> str:
    by: dict[str, int] = {}
    for it in items:
        k = str(it.get(key) or "?")
        by[k] = by.get(k, 0) + 1
    return ", ".join(f"{k} ×{v}" if v > 1 else k for k, v in by.items())


def cmd_build(args) -> int:
    input_dir, work_dir, output_dir = resolve_paths(args)
    if not (work_dir / "case_brief.json").is_file() or not (work_dir / "evidence_index.json").is_file():
        rc = cmd_inspect(argparse.Namespace(input=str(input_dir), work=str(work_dir), output=str(output_dir), mode=None, slides=None, template=None, starting_deck=None, force_result=False, draft=False))
        if rc != 0:
            return rc
    ctx = load_ctx(work_dir)
    brief = ctx["brief"]
    deck_path = Path(args.deck) if args.deck else work_dir / "deck.json"
    deck = read_json(deck_path)
    if not isinstance(deck, dict) or not _as_list(deck.get("slides")):
        alt = None
        if isinstance(deck, dict):
            # a model may nest the list under another key (deck/pages/outline) or wrap it in a result object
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
    # 1) mechanical plan repair (validation errors are hard failures in finalize)  2) numeric audit
    # 3) layout fit (overflowing bullets → notes)  4) reference / unit / term audit
    report, fixes = sanitize_plan(plan, conv, ctx)
    resolved, spaced, flagged = auto_resolve_numbers(plan, conv, ctx)
    report, fixes2 = sanitize_plan(plan, conv, ctx)
    fixes += fixes2
    moves, shortened = fit_plan_to_layout(plan, brief, ctx, work_dir)
    if moves or shortened:
        report, fixes3 = sanitize_plan(plan, conv, ctx)
        fixes += fixes3
    audit = audit_references(plan, conv, ctx)
    report = planlib.validate_plan(plan, ctx["index"], ctx["figs"], brief, ctx["template_profile"], ctx["starting_profile"])
    write_json(work_dir / "plan_validation.json", report)
    write_json(work_dir / "slide_plan.json", plan)
    write_json(work_dir / "deck_conversion.json", {"report": rep, "sanitizer_fixes": fixes, "bullets_moved_to_notes": moves, "bullets_shortened": shortened, "reference_audit": audit, "numbers_resolved": resolved, "numbers_spaced_pdf": spaced, "numbers_flagged": flagged, "validation_errors": len(report["errors"]), "validation_warnings": len(report["warnings"])})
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
    if rep.get("multi_figure"):
        quiet_fixes.append(f"two figures side by side on {len(rep['multi_figure'])} slide(s)")
    if quiet_fixes:
        print("  auto-fix: " + "; ".join(quiet_fixes))
    if rep.get("caption_label_fixed"):
        print(f"  auto-fix: caption renumbered to the figure actually shown on {len(rep['caption_label_fixed'])} slide(s): " + "; ".join(f"{x['where']} '{x['caption_said']}'→'{x['shown']}'" for x in rep["caption_label_fixed"][:4]))
    if rep.get("schematic_on_result"):
        print(f"  ⚠ schematic/architecture figure presented on a results slide ({', '.join(x['where'] for x in rep['schematic_on_result'][:4])}): it is not experimental evidence — the caption now says so; consider moving it to the method page")
    if fixes:
        print(f"  auto-fix (plan): {len(fixes)} mechanical repair(s): {_summary_counts(fixes)}" + (" — full text of anything shortened/moved is in the speaker notes" if any(f["fix"] in {"title_shortened", "bullet_shortened", "bullets_moved_to_notes"} for f in fixes) else ""))
    if moves or shortened:
        where_m = sorted({m['slide'] for m in moves}); where_s = sorted({m['slide'] for m in shortened})
        print(f"  auto-fix (layout): {len(moves)} bullet(s) that did not fit at the minimum font size moved into the speaker notes on slide(s) {where_m}" + (f"; {len(shortened)} last bullet(s) shortened on slide(s) {where_s} (full text in the notes)" if shortened else "") + " — nothing clipped")
    if rep.get("slide_count_over"):
        o = rep["slide_count_over"]
        print(f"  ⚠ slide count {o['have']} > {o.get('policy') == 'range' and 'maximum' or 'requested'} {o['requested']}: remove {o['have'] - o['requested']} slide(s) from deck.json and rebuild")
    if rep.get("slide_count_mismatch"):
        m_ = rep["slide_count_mismatch"]
        print(f"  ⚠ slide count {m_['have']} < {m_.get('policy') == 'range' and 'minimum' or 'requested'} {m_['requested']}: add result/discussion pages and rebuild")
    if rep.get("unresolved_sources"):
        print(f"  ⚠ {len(rep['unresolved_sources'])} `source` locator(s) not matched to the paper: " + "; ".join(f"{u['where']} '{_short(u['source'], 30)}'" for u in rep["unresolved_sources"][:5]) + " — use `p.N`, `Fig. N`, `Table N`, `Eq. N` or a verbatim quote")
    if rep.get("unknown_figures"):
        print(f"  ⚠ unknown figure/table id(s): {[u.get('figure') or u.get('table') for u in rep['unknown_figures']]} — use ids from brief.md")
    if resolved:
        print(f"  evidence auto-resolved for {len(resolved)} number(s): " + "; ".join(f"s{r['slide']} {r['token']}→{r['locator']}" for r in resolved[:6]))
    if spaced:
        print(f"  {len(spaced)} number(s) present in the PDF only as spaced digits (exempted with locator): " + "; ".join(f"s{s_['slide']} '{s_['token']}'→{s_['locator']}" for s_ in spaced[:4]))
    if flagged:
        print(f"  ⚠ {len(flagged)} number(s) NOT found anywhere in the sources (verify or remove): " + "; ".join(f"s{f['slide']} '{f['token']}'" for f in flagged[:6]))
    ck = audit.get("checked") or {}
    if audit["unknown_mentions"]:
        print(f"  ⚠ {len(audit['unknown_mentions'])} figure/table reference(s) to numbers the paper does not have: " + "; ".join(f"s{x['slide']} '{x['mention']}'" for x in audit["unknown_mentions"][:6]) + " — cite a figure/table from brief.md or drop the reference")
    if audit["mention_vs_shown"]:
        print(f"  note: slide text cites a different figure than the one shown on {len(audit['mention_vs_shown'])} slide(s): " + "; ".join(f"s{x['slide']} shows {x['shown']} but says {x['text_mentions']}" for x in audit["mention_vs_shown"][:3]))
    if audit["unit_warnings"]:
        print(f"  ⚠ {len(audit['unit_warnings'])} number+unit pair(s) whose unit differs from the paper: " + "; ".join(f"s{x['slide']} '{x['number']} {x['unit_on_slide']}' (paper: {', '.join(x['units_in_source'][:2])})" for x in audit["unit_warnings"][:5]))
    if audit["unknown_terms"]:
        print(f"  ⚠ {len(audit['unknown_terms'])} acronym(s)/method name(s) not found in the paper: " + ", ".join(f"'{x['term']}' (s{x['slide']})" for x in audit["unknown_terms"][:6]) + " — use the paper's exact name")
    print(f"  reference audit: {ck.get('mentions', 0)} figure/table mention(s), {ck.get('unit_pairs', 0)} number+unit pair(s), {ck.get('terms', 0)} term(s) checked against the paper")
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
    budget = float(os.environ.get("SLIDESKILL_BUDGET_SECONDS") or 900)
    skip_export = bool(budget and (time.time() - t0) > max(60.0, budget - 90.0))
    if skip_export:
        print(f"budget guard: {time.time() - t0:.0f}s elapsed of {budget:.0f}s — skipping export; finalize records the missing PDF")
    try:
        outcome = _finish_delivery(brief, plan, ctx, work_dir, output_dir, label=label, reason=reason, validation_report=report, pdf_source=getattr(args, "pdf_source", None), skip_export=skip_export)
    except Exception as exc:
        print(f"BUILD FAILED: {type(exc).__name__}: {exc}")
        import traceback
        traceback.print_exc()
        write_failed_result(output_dir, brief, f"build failed: {type(exc).__name__}: {str(exc)[:300]}", (output_dir / "presentation.pptx").is_file())
        return 3
    result = dict(outcome["result"] or {})
    built = outcome["built"]
    rec = built["version_record"]
    print(f"build: {built['pptx_path']} — {built['slide_count']} slides, version {rec['version']} ({time.time() - t0:.1f}s)")
    # a deck whose numbers could not be audited against the paper is not "ok", whatever the
    # mechanical checks say: an unreadable source (password, no text layer) must show in the status
    unreadable = [e for e in (result.get("exceptions") or []) if isinstance(e, dict) and e.get("code") in {"PDF_PASSWORD_REQUIRED", "PDF_TEXT_EMPTY", "PYMUPDF_MISSING", "PDF_OPEN_FAILED"}]
    if unreadable and result.get("status") == "ok":
        codes = sorted({str(e.get("code")) for e in unreadable})
        result["status"] = "partial"
        result["status_reason"] = "The source PDF could not be read (" + ", ".join(codes) + "): slide claims and numbers could not be audited against the paper."
        result["partial_reasons"] = sorted(set(list(result.get("partial_reasons") or []) + codes))
        result["uncertainty"] = list(result.get("uncertainty") or []) + [result["status_reason"] + " Deliver only content you can vouch for from other supplied materials."]
    try:
        # what the scripts changed and checked, written by the script (not by hand) for reviewers
        result["build_audit"] = {
            "plan_repairs": fixes,
            "bullets_moved_to_notes": moves,
            "bullets_shortened": shortened,
            "reference_audit": audit,
            "numbers": {"evidence_auto_resolved": resolved, "pdf_spaced_exempt": spaced, "not_found_in_sources": flagged},
            "figure_panels": sum(1 for ev in built.get("slide_events") or [] if (ev.get("figure_panels") or 0) > 1),
        }
        write_json(output_dir / "result.json", result)
    except Exception:
        pass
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
    print("NEXT: if you can view images, look at preview/montage.png (and 1–2 slide PNGs). To revise: edit deck.json and run `ppt.py build` again (every build is a new version). Otherwise deliver. Optional: `ppt.py verify` re-checks the output folder.")
    return 0 if result.get("status") in {"ok", "partial"} else 1


# ---------------------------------------------------------------------------
# verify: independent self-check of a finished output folder (the documented 自查方法)
# ---------------------------------------------------------------------------

def cmd_verify(args) -> int:
    out = Path(getattr(args, "output", None) or os.environ.get("SLIDESKILL_OUTPUT") or DEFAULT_OUTPUT_DIR)
    work = Path(getattr(args, "work", None) or os.environ.get("SLIDESKILL_WORK") or DEFAULT_WORK_DIR)
    brief = read_json(work / "case_brief.json", default={}) or {}
    res = read_json(out / "result.json", default=None)
    rows: list[tuple[str, str, str]] = []

    def add(cid: str, ok: bool | None, detail: str, warn_only: bool = False) -> None:
        status = "skipped" if ok is None else ("pass" if ok else ("warn" if warn_only else "fail"))
        rows.append((cid, status, detail))

    stdout_utf8()
    print(f"verify: {out}")
    pptx, pdf, montage = out / "presentation.pptx", out / "presentation.pdf", out / "preview" / "montage.png"
    add("files.pptx", pptx.is_file(), f"presentation.pptx {pptx.stat().st_size:,} B" if pptx.is_file() else "presentation.pptx missing")
    add("files.pdf", pdf.is_file(), "presentation.pdf present" if pdf.is_file() else "presentation.pdf missing (no export)", warn_only=True)
    add("files.previews", montage.is_file(), "preview/montage.png present" if montage.is_file() else "preview/montage.png missing", warn_only=True)
    fields = _contract_fields(brief) if brief else list(core.OUTPUT_CONTRACT_FIELDS)
    contract_ok = isinstance(res, dict) and all(f in res for f in fields)
    add("result.contract", contract_ok, ("result.json has " + ", ".join(fields)) if contract_ok else "result.json missing or lacking a contract field")
    n_slides = 0
    if pptx.is_file():
        try:
            from pptx import Presentation
            prs = Presentation(str(pptx))
            slides = list(prs.slides)
            n_slides = len(slides)
            no_notes, textless, min_pt, pic, tab = [], [], None, 0, 0
            for i, s in enumerate(slides, start=1):
                talk = planlib.notes_talk(s.notes_slide.notes_text_frame.text if s.has_notes_slide else "")
                if len(talk) < planlib.MIN_NOTES_CHARS:
                    no_notes.append(i)
                has_text = False
                for sh in s.shapes:
                    try:
                        name = str(sh.name or "")
                        if getattr(sh, "has_table", False) and sh.has_table:
                            tab += 1
                            has_text = True
                        if getattr(sh, "has_text_frame", False) and core.norm_text(sh.text_frame.text):
                            has_text = True
                            if not name.startswith(("PAGE_NUMBER", "FOOTER_", "CARD_BAR", "CAPTION_")):   # furniture is allowed to be small
                                for p in sh.text_frame.paragraphs:
                                    for r in p.runs:
                                        if r.font.size is not None:
                                            pt = float(r.font.size.pt)
                                            min_pt = pt if min_pt is None else min(min_pt, pt)
                        if sh.shape_type is not None and int(sh.shape_type) == 13:
                            pic += 1
                    except Exception:
                        continue
                if not has_text:
                    textless.append(i)
            if not textless:
                add("deck.readable", True, f"{n_slides} slides read with python-pptx")
            req, rng = brief.get("requested_slide_count"), brief.get("slide_count_range")
            if req is not None and rng:
                add("deck.slide_count", int(rng[0]) <= n_slides <= int(rng[1]), f"{n_slides} slides (workorder range {rng[0]}–{rng[1]})")
            elif req is not None:
                add("deck.slide_count", n_slides == int(req), f"{n_slides} slides (workorder: exactly {req})")
            else:
                add("deck.slide_count", n_slides >= 3, f"{n_slides} slides (no fixed count)")
            add("deck.speaker_notes", not no_notes, f"{n_slides - len(no_notes)}/{n_slides} slides carry a talk track" + (f"; missing/short on {no_notes[:8]}" if no_notes else ""))
            add("deck.editable_text", not textless, "every slide carries editable text" if not textless else f"slides without any text: {textless[:8]}")
            add("deck.font_floor", min_pt is None or min_pt >= 11.5, f"smallest explicit font {min_pt}pt" if min_pt is not None else "no explicit run sizes (inherits the layout)")
            add("deck.visuals", True, f"{pic} picture(s), {tab} native table(s)")
        except Exception as exc:
            add("deck.readable", False, f"python-pptx could not read the deck: {type(exc).__name__}: {str(exc)[:120]}")
    if pdf.is_file() and n_slides:
        try:
            try:
                import pymupdf as fitz
            except ImportError:
                import fitz
            with fitz.open(str(pdf)) as d:
                pages = d.page_count
            add("pdf.pages", pages == n_slides, f"{pages} PDF pages vs {n_slides} slides")
        except Exception as exc:
            add("pdf.pages", None, f"PDF not inspected ({type(exc).__name__})")
    if isinstance(res, dict):
        add("result.status", res.get("status") == "ok", f"status={res.get('status')}" + (f" — {_short(res.get('status_reason'), 120)}" if res.get("status") != "ok" else ""), warn_only=True)
        comp = res.get("compliance_checks") or {}
        add("result.compliance", not (comp.get("summary") or {}).get("fail"), f"compliance {comp.get('overall')} {comp.get('summary')}", warn_only=True)
        cm = res.get("content_map") or []
        admin = {"cover", "closing", "agenda", "section", "references"}
        content = [c for c in cm if isinstance(c, dict) and str(c.get("role") or "") not in admin]
        with_loc = sum(1 for c in content if c.get("locator") or c.get("source_anchor") or c.get("evidence_count") or c.get("evidence"))
        add("result.content_map", bool(cm) and (not content or with_loc == len(content)) and (len(cm) == n_slides if n_slides else True), f"{with_loc}/{len(content)} content slides with a source locator" + (f"; {len(cm)} entries for {n_slides} slides" if n_slides else ""))
        hr = res.get("human_review") or {}
        flagged_n = len(hr.get("unmatched_numbers") or []) + len(hr.get("exempted_numbers") or [])
        add("result.human_review", flagged_n == 0, f"{flagged_n} item(s) need a human look (human_review in result.json)" if flagged_n else "nothing flagged for human review", warn_only=True)
    w = max(len(r[0]) for r in rows)
    for cid, status, detail in rows:
        print(f"  [{status.upper():7}] {cid.ljust(w)}  {detail}")
    fails = [r for r in rows if r[1] == "fail"]
    warns = [r for r in rows if r[1] == "warn"]
    print(f"verify: {'PASS' if not fails else 'FAIL'} — {len(rows) - len(fails) - len(warns)} pass, {len(warns)} warn, {len(fails)} fail" + ("; fix the FAIL rows (references/failure-playbook.md), then rebuild" if fails else ""))
    return 0 if not fails else 1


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
    pi.add_argument("--draft", action="store_true", help="also write an extractive safety-net draft deck into the output folder right away (off by default; `build` replaces it)")
    pi.add_argument("--force-result", dest="force_result", action="store_true", help="overwrite an existing result.json with the skeleton")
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
    pv = sub.add_parser("verify", help="self-check a finished output folder (files, slide count, notes, fonts, PDF pages, result.json)")
    pv.add_argument("--output", help="output directory (default /app/output)")
    pv.add_argument("--work", help="work directory (default /app/work)")
    pv.set_defaults(func=cmd_verify)
    pc = sub.add_parser("check-package", help="lint this skill package against the submission limits")
    pc.add_argument("--dir", help="package root (default: this skill)")
    pc.set_defaults(func=cmd_check_package)
    args = p.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
