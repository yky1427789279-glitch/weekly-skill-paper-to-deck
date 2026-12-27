"""Page-level versioning, diff, change records and rollback."""
from __future__ import annotations

import json
import shutil
from pathlib import Path
from typing import Any

from .core import (
    now_iso,
    read_json,
    sha256_bytes,
    sha256_file,
    sha256_text,
    write_json,
)

try:
    from pptx import Presentation
except Exception:  # pragma: no cover
    Presentation = None  # type: ignore


# ---------------------------------------------------------------------------
# Fingerprints
# ---------------------------------------------------------------------------

def _shape_fp(shape) -> dict[str, Any]:
    item: dict[str, Any] = {
        "name": shape.name,
        "type": str(getattr(shape, "shape_type", "")).split(" ")[0].split(".")[-1],
        "box": [int(getattr(shape, "left", 0) or 0), int(getattr(shape, "top", 0) or 0), int(getattr(shape, "width", 0) or 0), int(getattr(shape, "height", 0) or 0)],
    }
    try:
        if getattr(shape, "has_text_frame", False):
            item["text"] = " ".join(shape.text_frame.text.split())
    except Exception:
        pass
    try:
        if getattr(shape, "has_table", False):
            item["table"] = [[" ".join(c.text.split()) for c in row.cells] for row in shape.table.rows]
    except Exception:
        pass
    try:
        image = shape.image  # Picture only
        item["image_sha256"] = sha256_bytes(image.blob)
        try:
            item["crop"] = [round(float(shape.crop_left), 4), round(float(shape.crop_right), 4), round(float(shape.crop_top), 4), round(float(shape.crop_bottom), 4)]
        except Exception:
            pass
    except Exception:
        pass
    return item


def slide_fingerprint(slide) -> dict[str, Any]:
    shapes = [_shape_fp(s) for s in slide.shapes]
    notes = ""
    try:
        if slide.has_notes_slide:
            notes = " ".join((slide.notes_slide.notes_text_frame.text or "").split())
    except Exception:
        notes = ""
    payload = {"shapes": shapes, "notes": notes}
    payload["hash"] = sha256_text(json.dumps(payload, ensure_ascii=False, sort_keys=True))
    try:
        payload["layout"] = slide.slide_layout.name if slide.slide_layout is not None else None
    except Exception:
        payload["layout"] = None
    return payload


def deck_fingerprint(path: str | Path) -> dict[str, Any]:
    p = Path(path)
    result: dict[str, Any] = {"path": str(p), "exists": p.is_file(), "sha256": sha256_file(p), "slide_count": 0, "slides": []}
    if not p.is_file() or Presentation is None:
        return result
    prs = Presentation(str(p))
    result["slide_width_emu"] = int(prs.slide_width)
    result["slide_height_emu"] = int(prs.slide_height)
    slides = [slide_fingerprint(s) for s in prs.slides]
    result["slides"] = slides
    result["slide_count"] = len(slides)
    result["structure_sha256"] = sha256_text(
        json.dumps(
            {
                "slide_width_emu": result["slide_width_emu"],
                "slide_height_emu": result["slide_height_emu"],
                "layouts": [l.name for l in prs.slide_layouts],
                "masters": len(prs.slide_masters),
            },
            ensure_ascii=False,
            sort_keys=True,
        )
    )
    return result


# ---------------------------------------------------------------------------
# Page-level diff
# ---------------------------------------------------------------------------

def _slide_details(before: dict[str, Any] | None, after: dict[str, Any] | None) -> dict[str, Any]:
    details: dict[str, Any] = {"text_changes": [], "shapes_added": [], "shapes_removed": [], "notes_changed": False, "image_changed": False, "layout_changed": False}
    b_shapes = (before or {}).get("shapes", [])
    a_shapes = (after or {}).get("shapes", [])
    b_names = [s.get("name", "") for s in b_shapes]
    a_names = [s.get("name", "") for s in a_shapes]
    for name in a_names:
        if name not in b_names:
            details["shapes_added"].append(name)
    for name in b_names:
        if name not in a_names:
            details["shapes_removed"].append(name)
    # text comparison: match by position among text-bearing shapes
    b_text = [s for s in b_shapes if "text" in s]
    a_text = [s for s in a_shapes if "text" in s]
    for i in range(max(len(a_text), len(b_text))):
        bs = b_text[i] if i < len(b_text) else None
        as_ = a_text[i] if i < len(a_text) else None
        bt = (bs or {}).get("text", "")
        at = (as_ or {}).get("text", "")
        if bt != at:
            details["text_changes"].append({"shape_before": (bs or {}).get("name"), "shape_after": (as_ or {}).get("name"), "before": bt, "after": at})
    # tables
    b_tables = [s.get("table") for s in b_shapes if "table" in s]
    a_tables = [s.get("table") for s in a_shapes if "table" in s]
    if b_tables != a_tables:
        details["table_changed"] = True
    # images
    b_imgs = sorted(s.get("image_sha256", "") for s in b_shapes if s.get("image_sha256"))
    a_imgs = sorted(s.get("image_sha256", "") for s in a_shapes if s.get("image_sha256"))
    if b_imgs != a_imgs:
        details["image_changed"] = True
    if (before or {}).get("notes", "") != (after or {}).get("notes", ""):
        details["notes_changed"] = True
        details["notes_before"] = (before or {}).get("notes", "")[:300]
        details["notes_after"] = (after or {}).get("notes", "")[:300]
    if (before or {}).get("layout") != (after or {}).get("layout") and before is not None and after is not None:
        details["layout_changed"] = True
    return details


def diff_deck_fingerprints(before: dict[str, Any], after: dict[str, Any]) -> dict[str, Any]:
    b_slides = before.get("slides", [])
    a_slides = after.get("slides", [])
    b_hashes = [s.get("hash") for s in b_slides]
    a_hashes = [s.get("hash") for s in a_slides]
    matched_b: set[int] = set()
    matched_a: set[int] = set()
    pairs: list[tuple[int | None, int | None, str]] = []
    # 1) identical content (regardless of position) -> unchanged/moved
    for ai, ah in enumerate(a_hashes):
        for bi, bh in enumerate(b_hashes):
            if bi in matched_b or ah != bh:
                continue
            status = "unchanged" if ai == bi else "moved"
            pairs.append((bi, ai, status))
            matched_b.add(bi)
            matched_a.add(ai)
            break
    # 2) remaining by position -> modified
    for i in range(min(len(b_slides), len(a_slides))):
        if i in matched_b or i in matched_a:
            continue
        pairs.append((i, i, "modified"))
        matched_b.add(i)
        matched_a.add(i)
    # 3) leftovers
    for bi in range(len(b_slides)):
        if bi not in matched_b:
            pairs.append((bi, None, "removed"))
            matched_b.add(bi)
    for ai in range(len(a_slides)):
        if ai not in matched_a:
            pairs.append((None, ai, "added"))
            matched_a.add(ai)

    entries: list[dict[str, Any]] = []
    for bi, ai, status in sorted([p for p in pairs if p[1] is not None], key=lambda p: p[1]):
        before_slide = b_slides[bi] if bi is not None else None
        after_slide = a_slides[ai]
        entry: dict[str, Any] = {
            "slide_after": ai + 1,
            "slide_before": (bi + 1) if bi is not None else None,
            "status": status,
            "layout": after_slide.get("layout"),
        }
        if status == "modified":
            details = _slide_details(before_slide, after_slide)
            entry["details"] = details
            # if fingerprints differ but no visible detail was captured, note it
            if not any(details.get(k) for k in ("text_changes", "shapes_added", "shapes_removed", "notes_changed", "image_changed", "table_changed", "layout_changed")):
                entry["details"]["geometry_or_style_changed"] = True
        entries.append(entry)
    for bi, ai, status in pairs:
        if ai is None:
            entries.append({"slide_after": None, "slide_before": bi + 1, "status": "removed", "layout": (b_slides[bi] or {}).get("layout")})

    summary = {
        "slides_before": len(b_slides),
        "slides_after": len(a_slides),
        "unchanged": sum(1 for e in entries if e["status"] == "unchanged"),
        "modified": sum(1 for e in entries if e["status"] == "modified"),
        "added": sum(1 for e in entries if e["status"] == "added"),
        "removed": sum(1 for e in entries if e["status"] == "removed"),
        "moved": sum(1 for e in entries if e["status"] == "moved"),
    }
    changed_slides = [e["slide_after"] for e in entries if e["status"] in {"modified", "added"}]
    return {"schema": "deck-diff/v1", "generated_at": now_iso(), "before_sha256": before.get("sha256"), "after_sha256": after.get("sha256"), "summary": summary, "changed_slides": changed_slides, "slides": entries}


def diff_decks(old_path: str | Path, new_path: str | Path) -> dict[str, Any]:
    return diff_deck_fingerprints(deck_fingerprint(old_path), deck_fingerprint(new_path))


# ---------------------------------------------------------------------------
# Version storage / change records / rollback
# ---------------------------------------------------------------------------

def strip_internal_plan(plan: dict[str, Any]) -> dict[str, Any]:
    # `_provided` is kept: rollback restores this snapshot as the working plan and the
    # edit-mode intent ("which fields were explicitly authored") must survive.
    def clean(obj):
        if isinstance(obj, dict):
            return {k: clean(v) for k, v in obj.items() if k not in {"_guide", "_role_hint"}}
        if isinstance(obj, list):
            return [clean(v) for v in obj]
        return obj
    return clean(plan)


def load_versions(work_dir: str | Path) -> dict[str, Any]:
    data = read_json(Path(work_dir) / "versions.json")
    if not isinstance(data, dict):
        data = {}
    data.setdefault("schema", "versions/v1")
    data.setdefault("current", None)
    data.setdefault("items", [])
    return data


def load_change_records(work_dir: str | Path) -> dict[str, Any]:
    data = read_json(Path(work_dir) / "change_records.json")
    if not isinstance(data, dict):
        data = {}
    data.setdefault("schema", "change-records/v1")
    data.setdefault("rounds", [])
    return data


def _next_version_number(items: list[dict[str, Any]]) -> int:
    best = 0
    for item in items:
        try:
            best = max(best, int(str(item.get("version", "v0")).lstrip("v")))
        except Exception:
            continue
    return best + 1


def record_build(
    output_dir: str | Path,
    work_dir: str | Path,
    build_result: dict[str, Any],
    plan: dict[str, Any],
    brief: dict[str, Any],
    *,
    label: str = "initial",
    reason: str = "",
) -> dict[str, Any]:
    out = Path(output_dir)
    work = Path(work_dir)
    out.mkdir(parents=True, exist_ok=True)
    (out / "versions").mkdir(parents=True, exist_ok=True)
    versions = load_versions(work)
    n = _next_version_number(versions["items"])
    version = f"v{n}"
    prev_item = None
    for item in versions["items"]:
        if item.get("version") == versions.get("current"):
            prev_item = item
            break
    if prev_item is None and versions["items"]:
        prev_item = versions["items"][-1]

    # snapshot
    snap = out / "versions" / f"{version}_presentation.pptx"
    shutil.copy2(build_result["pptx_path"], snap)
    plan_snap = out / "versions" / f"{version}_plan.json"
    write_json(plan_snap, strip_internal_plan(plan))

    # diff vs previous version (or baseline template / starting deck)
    after_fp = deck_fingerprint(build_result["pptx_path"])
    baseline_note = "baseline"
    before_fp = {"slides": [], "slide_count": 0, "sha256": None}
    if prev_item:
        prev_path = Path(prev_item.get("pptx_path") or (out / prev_item.get("pptx_rel", "")))
        if not prev_path.is_file():
            prev_path = out / str(prev_item.get("pptx_rel", ""))
        if prev_path.is_file():
            before_fp = deck_fingerprint(prev_path)
            baseline_note = prev_item["version"]
    else:
        if build_result.get("mode") in {"edit", "adapt"}:
            baseline_path = build_result.get("baseline_path") or (brief.get("starting_deck") or {}).get("path")
        else:
            baseline_path = build_result.get("baseline_path") or (brief.get("template") or {}).get("path")
        if baseline_path and Path(baseline_path).is_file():
            before_fp = deck_fingerprint(baseline_path)
            baseline_note = "baseline"
    diff = diff_deck_fingerprints(before_fp, after_fp)
    diff_name = f"diff_{baseline_note}_to_{version}.json"
    write_json(work / "diffs" / diff_name, diff)
    shutil.copy2(work / "diffs" / diff_name, out / "versions" / diff_name)

    size = snap.stat().st_size
    item = {
        "version": version,
        "created_at": now_iso(),
        "label": label,
        "reason": reason,
        "mode": build_result.get("mode"),
        "pptx_path": str(snap),
        "pptx_rel": f"versions/{version}_presentation.pptx",
        "pptx_sha256": sha256_file(snap),
        "bytes": size,
        "slide_count": build_result.get("slide_count"),
        "plan_file": f"versions/{version}_plan.json",
        "plan_sha256": sha256_file(plan_snap),
        "template_fingerprint": build_result.get("template_fingerprint"),
        "diff_file": f"diffs/{diff_name}",
        "diff_summary": diff.get("summary"),
        "changed_slides": diff.get("changed_slides", []),
        "baseline": baseline_note,
    }
    versions["items"].append(item)
    versions["current"] = version
    write_json(work / "versions.json", versions)
    write_json(out / "versions.json", versions)

    # change record
    records = load_change_records(work)
    round_no = len(records["rounds"]) + 1
    what_changed = []
    for ev in build_result.get("slide_events", []):
        if ev.get("changed") or (ev.get("fields") and ev.get("fields") != ["locked_keep"]):
            what_changed.append(
                {
                    "slide": ev.get("index"),
                    "role": ev.get("role"),
                    "source_slide": ev.get("source_slide"),
                    "fields": ev.get("fields", []),
                    "autofit": ev.get("autofit", []),
                    "warnings": ev.get("warnings", []),
                }
            )
    plan_records = [c for c in (plan.get("change_records") or []) if isinstance(c, dict)]
    entry = {
        "round": round_no,
        "version": version,
        "timestamp": item["created_at"],
        "action": "build",
        "trigger": label,
        "reason": reason,
        "instructions": plan.get("change_requests") or [],
        "what_changed": what_changed,
        "author_change_records": plan_records,
        "diff_summary": diff.get("summary"),
        "changed_slides": diff.get("changed_slides", []),
        "diff_ref": diff_name,
        "versions_available": [it.get("version") for it in versions["items"]],
        "rollback_command": f"SLIDESKILL_ROLLBACK_HINT rollback --version {prev_item['version'] if prev_item else version}",
    }
    records["rounds"].append(entry)
    write_json(work / "change_records.json", records)
    write_json(out / "change_records.json", records)

    return {"version": version, "item": item, "diff": diff, "change_record": entry, "versions": versions}


def rollback(output_dir: str | Path, work_dir: str | Path, version: str, reason: str = "") -> dict[str, Any]:
    out = Path(output_dir)
    work = Path(work_dir)
    versions = load_versions(work)
    target = next((it for it in versions["items"] if it.get("version") == version), None)
    if target is None:
        raise ValueError(f"version {version} not found; available: {[it.get('version') for it in versions['items']]}")
    src = Path(target.get("pptx_path") or "")
    if not src.is_file():
        src = out / str(target.get("pptx_rel", ""))
    if not src.is_file():
        raise FileNotFoundError(f"snapshot for {version} is missing: {src}")
    previous_current = versions.get("current")
    shutil.copy2(src, out / "presentation.pptx")
    plan_src = out / str(target.get("plan_file", ""))
    if plan_src.is_file():
        plan_data = read_json(plan_src)
        if isinstance(plan_data, dict):
            write_json(work / "slide_plan.json", plan_data)
    versions["current"] = version
    write_json(work / "versions.json", versions)
    write_json(out / "versions.json", versions)
    records = load_change_records(work)
    round_no = len(records["rounds"]) + 1
    entry = {
        "round": round_no,
        "version": version,
        "timestamp": now_iso(),
        "action": "rollback",
        "trigger": "rollback",
        "reason": reason or f"restore {version}",
        "from_version": previous_current,
        "to_version": version,
        "what_changed": [{"field": "presentation.pptx", "before": previous_current, "after": version}],
        "diff_summary": None,
        "changed_slides": [],
        "versions_available": [it.get("version") for it in versions["items"]],
    }
    records["rounds"].append(entry)
    write_json(work / "change_records.json", records)
    write_json(out / "change_records.json", records)
    return {"restored": version, "from": previous_current, "pptx_path": str(out / "presentation.pptx"), "change_record": entry, "versions": versions}
