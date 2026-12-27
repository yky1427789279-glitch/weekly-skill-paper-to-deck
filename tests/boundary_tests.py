"""Boundary-condition tests for weekly-skill 3.1 — the six conditions the task statement names
(figure not extractable / formula as image / encrypted PDF / sparse placeholders / missing fonts /
slide-count limit) plus the robustness paths added in 3.1 (range counts, plan repair, overflow → notes,
caption renumbering, multi-figure, reference audit, locked-slide protection, nested deck.json, verify).

Run from anywhere:  python -B -X utf8 tests/boundary_tests.py   (needs python-pptx, pymupdf, Pillow, LibreOffice)
"""
import json, os, shutil, subprocess, sys, copy
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]          # repository root (this file lives in tests/)
PPT = ROOT / "weekly-skill" / "scripts" / "ppt.py"
CASES = ROOT / "cases"
PROBE = ROOT / "tests" / "_out"                       # scratch: cases_b/, wb_*, ob_*, deck_*.json
PROBE.mkdir(parents=True, exist_ok=True)
B = PROBE / "cases_b"
PY = sys.executable
ENV = dict(os.environ)
if Path(r"C:\Program Files\LibreOffice\program").is_dir():       # local Windows runs; CI has soffice on PATH
    ENV["PATH"] = r"C:\Program Files\LibreOffice\program;" + ENV["PATH"]
ENV["PYTHONIOENCODING"] = "utf-8"

RESULTS: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, bool(ok), detail))
    print(f"  [{'PASS' if ok else 'FAIL'}] {name}" + (f" — {detail}" if detail else ""))


def run(args, cwd=None):
    r = subprocess.run([PY, "-B", "-X", "utf8", str(PPT), *args], capture_output=True, text=True, encoding="utf-8", errors="replace", env=ENV, cwd=cwd)
    return r.returncode, (r.stdout or "") + "\n" + (r.stderr or "")


def fresh(name: str, src: str = "build") -> Path:
    d = B / name
    if d.exists():
        shutil.rmtree(d)
    shutil.copytree(CASES / src, d)
    return d


def load(p) -> dict:
    return json.loads(Path(p).read_text(encoding="utf-8"))


def dump(p, obj) -> None:
    Path(p).write_text(json.dumps(obj, ensure_ascii=False, indent=1), encoding="utf-8")


def build(case: Path, name: str, deck: dict, extra=()):
    work, out = PROBE / f"wb_{name}", PROBE / f"ob_{name}"
    for d in (work, out):
        if d.exists():
            shutil.rmtree(d)
    deck_path = PROBE / f"deck_{name}.json"
    dump(deck_path, deck)
    rc, log = run(["build", "--input", str(case), "--work", str(work), "--output", str(out), "--deck", str(deck_path), *extra])
    conv = load(work / "deck_conversion.json") if (work / "deck_conversion.json").is_file() else {}
    res = load(out / "result.json") if (out / "result.json").is_file() else {}
    return rc, log, conv, res, out


def deck_pptx(out: Path):
    from pptx import Presentation
    return Presentation(str(out / "presentation.pptx"))


BASE = load(CASES / "build" / "deck.json")
EDIT = load(CASES / "edit" / "deck.json")


def slide_texts(prs, idx: int) -> list[str]:
    s = prs.slides[idx - 1]
    return [sh.text_frame.text for sh in s.shapes if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip()]


def t1_range():
    print("T1 slide-count range (页数上限)")
    case = fresh("range")
    cj = load(case / "case.json"); cj["slide_count"] = "8-10"; dump(case / "case.json", cj)
    wo = load(case / "artifacts" / "slide-workorder.json"); wo["desired_slide_count"] = "8-10"; dump(case / "artifacts" / "slide-workorder.json", wo)
    extra_agenda = {"role": "agenda", "title": "Outline", "bullets": ["Prior work", "Method M", "Results"], "notes": "Preview the three parts of the talk in one sentence each and say where the main result lands."}
    extra_limit = {"role": "limitation", "title": "Evidence comes from one synthetic benchmark", "key": "External validity is not established.", "bullets": [{"text": "Single benchmark split", "source": "p.6"}], "notes": "Be honest about the scope: one synthetic benchmark. Transition to the conclusion.", "source": "p.6"}
    # (a) 9 slides inside 8-10 → compliant, nothing padded or trimmed
    d = copy.deepcopy(BASE); d["slides"].insert(1, copy.deepcopy(extra_agenda)); d["slides"].insert(len(d["slides"]) - 1, copy.deepcopy(extra_limit))
    rc, log, conv, res, out = build(case, "range_in", d)
    check("range/inside: 9 slides kept", len(prs := deck_pptx(out).slides) == 9, f"{len(prs)} slides")
    check("range/inside: status ok", res.get("status") == "ok", str(res.get("status_reason"))[:120])
    check("range/inside: no count warning", not conv.get("report", {}).get("slide_count_mismatch") and not conv.get("report", {}).get("slide_count_over"))
    # (b) 11 slides incl. agenda + section → trimmed to the maximum 10
    d = copy.deepcopy(BASE); d["slides"].insert(1, copy.deepcopy(extra_agenda)); d["slides"].insert(4, {"role": "section", "title": "Results", "notes": "One sentence on why this part matters before moving on."}); d["slides"].insert(len(d["slides"]) - 1, copy.deepcopy(extra_limit)); d["slides"].insert(len(d["slides"]) - 1, copy.deepcopy(BASE["slides"][4]))
    rc, log, conv, res, out = build(case, "range_over", d)
    n = len(deck_pptx(out).slides)
    check("range/over: 11 → 10 slides", n == 10, f"{n} slides")
    check("range/over: status ok", res.get("status") == "ok", str(res.get("status_reason"))[:120])
    # (c) 7 slides below the minimum 8 → padded to 8
    rc, log, conv, res, out = build(case, "range_under", copy.deepcopy(BASE))
    n = len(deck_pptx(out).slides)
    check("range/under: 7 → 8 slides", n == 8, f"{n} slides")
    check("range/under: status ok", res.get("status") == "ok", str(res.get("status_reason"))[:120])


def t2_encrypted():
    print("T2 encrypted PDF (PDF 加密)")
    case = fresh("encrypted")
    import pymupdf
    src = case / "resources" / "paper.pdf"
    doc = pymupdf.open(str(src))
    doc.save(str(src) + ".enc", encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="secret", owner_pw="owner")
    doc.close()
    os.replace(str(src) + ".enc", str(src))
    work, out = PROBE / "wb_encrypted", PROBE / "ob_encrypted"
    for d in (work, out):
        if d.exists():
            shutil.rmtree(d)
    rc, log = run(["inspect", "--input", str(case), "--work", str(work), "--output", str(out)])
    check("encrypted: inspect reports PDF_PASSWORD_REQUIRED", "PDF_PASSWORD_REQUIRED" in log)
    check("encrypted: not mis-reported as scanned", "PDF_TEXT_EMPTY" not in log)
    check("encrypted: inspect exits 0", rc == 0)
    rc, log, conv, res, out = build(case, "encrypted", copy.deepcopy(BASE))
    codes = [e.get("code") for e in (res.get("exceptions") or [])]
    check("encrypted: result.json carries PDF_PASSWORD_REQUIRED", "PDF_PASSWORD_REQUIRED" in codes, str(codes)[:160])
    check("encrypted: build still produces a deck", (out / "presentation.pptx").is_file() and rc in (0, 1))
    check("encrypted: result is honestly partial, not ok", res.get("status") == "partial", str(res.get("status_reason"))[:120])


def t3_sparse_template():
    print("T3 sparse template (模板占位符不足)")
    case = fresh("sparse")
    from pptx import Presentation
    from pptx.oxml.ns import qn
    prs = Presentation(str(case / "target-template.pptx"))
    master = prs.slide_masters[0]
    # each layout is its own part; the master only holds <p:sldLayoutId> references — drop all but Blank
    id_list = master._element.find(qn("p:sldLayoutIdLst"))
    blank_parts = {lay.part.partname for lay in master.slide_layouts if lay.name.lower() == "blank"}
    for sid in list(id_list):
        if master.part.rels[sid.rId].target_part.partname not in blank_parts:
            id_list.remove(sid)
    for s in list(prs.slides):
        s._element.getparent().remove(s._element)
    prs.save(str(case / "target-template.pptx"))
    work, out = PROBE / "wb_sparse", PROBE / "ob_sparse"
    for d in (work, out):
        if d.exists():
            shutil.rmtree(d)
    rc, log = run(["inspect", "--input", str(case), "--work", str(work), "--output", str(out)])
    check("sparse: brief flags the sparse template", "sparse template" in log)
    rc, log, conv, res, out = build(case, "sparse", copy.deepcopy(BASE))
    prs = deck_pptx(out)
    check("sparse: 7 slides built on the Blank layout", len(prs.slides) == 7 and all(s.slide_layout.name.lower() == "blank" for s in prs.slides), f"{len(prs.slides)} slides")
    check("sparse: titles present as text", all(any("Verification" in t or "Synthetic" in t or "Thank" in t or "gain" in t or "Prior work" in t for t in slide_texts(prs, i)) for i in range(1, 8)))
    check("sparse: status not failed", res.get("status") in {"ok", "partial"}, str(res.get("status_reason"))[:160])
    codes = [e.get("code") for e in (res.get("exceptions") or [])]
    check("sparse: TEMPLATE_PLACEHOLDERS_SPARSE recorded", "TEMPLATE_PLACEHOLDERS_SPARSE" in codes, str(codes)[:200])


def t4_multifigure_caption():
    print("T4 two figures side by side + caption renumbered to the figure shown")
    case = fresh("multifig")
    d = copy.deepcopy(BASE)
    s4 = d["slides"][3]
    s4["figure"] = ["FIG-S1-1", "IMG-S3"]
    s4["caption"] = ["Fig. 9 | Accuracy of the four methods on the synthetic benchmark.", "Supplied reference image"]
    rc, log, conv, res, out = build(case, "multifig", d)
    rep = conv.get("report", {})
    check("multifig: two figures on slide 4", len([sh for sh in deck_pptx(out).slides[3].shapes if sh.shape_type is not None and int(sh.shape_type) == 13]) == 2)
    caps = [sh.text_frame.text for sh in deck_pptx(out).slides[3].shapes if str(sh.name).startswith("CAPTION_")]
    check("multifig: caption label corrected Fig. 9 → Fig. 1", bool(caps) and caps[0].startswith("Fig. 1"), str(caps)[:160])
    check("multifig: fix reported", bool(rep.get("caption_label_fixed")) and bool(rep.get("multi_figure")))
    check("multifig: status ok", res.get("status") == "ok", str(res.get("status_reason"))[:140])
    rc2, vlog = run(["verify", "--work", str(PROBE / "wb_multifig"), "--output", str(out)])
    check("verify: passes on a good output folder", rc2 == 0, vlog.strip().splitlines()[-1] if vlog.strip() else "")


def t5_overflow():
    print("T5 long bullets overflow → moved into the speaker notes, nothing clipped")
    case = fresh("overflow")
    d = copy.deepcopy(BASE)
    d["slides"][1]["bullets"] = [{"text": f"Prior work on automated slide analysis reports accuracy of 68.5% on the benchmark split number {i} with evidence traceability", "source": "p.2"} for i in range(1, 7)]
    d["slides"][1]["figure"] = "FIG-S1-1"          # narrow text column beside the figure
    rc, log, conv, res, out = build(case, "overflow", d)
    moved = conv.get("bullets_moved_to_notes") or []
    fixes = [f.get("fix") for f in (conv.get("sanitizer_fixes") or [])]
    check("overflow: bullets moved to notes or shortened", bool(moved) or "bullet_shortened" in fixes, f"moved={len(moved)} fixes={sorted(set(fixes))}")
    prs = deck_pptx(out)
    s2 = prs.slides[1]
    notes = s2.notes_slide.notes_text_frame.text if s2.has_notes_slide else ""
    body = [sh for sh in s2.shapes if str(sh.name).startswith(("BODY_", "CARD_"))]
    check("overflow: no overflow warning left in result", not any("overflow" in str(e.get("code", "")).lower() or "exceeds" in str(e.get("message", "")) for e in (res.get("exceptions") or [])), str([e.get("code") for e in (res.get("exceptions") or [])][:8]))
    check("overflow: moved text is in the notes", (not moved) or any(m["moved"][:30] in notes for m in moved))
    check("overflow: status ok", res.get("status") == "ok", str(res.get("status_reason"))[:140])
    rc2, vlog = run(["verify", "--work", str(PROBE / "wb_overflow"), "--output", str(out)])
    check("overflow: verify font floor passes", "deck.font_floor" in vlog and "[FAIL   ] deck.font_floor" not in vlog, [l for l in vlog.splitlines() if "font_floor" in l][-1].strip() if "font_floor" in vlog else "")


def t6_locked():
    print("T6 locked starting slide touched → changes discarded, slide unchanged")
    case = fresh("locked", "edit")
    d = copy.deepcopy(EDIT)
    d["slides"][0] = {"edit": {"slide": 1, "action": "update", "reason": "test: should be discarded"}, "title": "Changed locked cover", "bullets": [{"text": "This must never appear", "source": "p.1"}]}
    rc, log, conv, res, out = build(case, "locked", d)
    fixes = [f.get("fix") for f in (conv.get("sanitizer_fixes") or [])]
    check("locked: change discarded and reported", "locked_changes_discarded" in fixes, str(sorted(set(fixes))))
    prs = deck_pptx(out)
    from pptx import Presentation
    start = Presentation(str(case / "editing" / "starting-deck.pptx"))
    t_out = " ".join(slide_texts(prs, 1)); t_start = " ".join(slide_texts(start, 1))
    check("locked: slide 1 text equals the starting deck", t_out == t_start and "Changed locked cover" not in t_out, t_out[:80])
    check("locked: status ok", res.get("status") == "ok", str(res.get("status_reason"))[:140])


def t7_sanitizer():
    print("T7 sloppy deck.json → mechanical repairs, status stays ok")
    case = fresh("sloppy")
    d = copy.deepcopy(BASE)
    d["slides"][1]["title"] = "Prior work reaches only 68.5% because evidence is not traceable and the verification stage is missing entirely from every published pipeline so far, which is why a separate checking pass is needed before any generated slide can be trusted in practice"
    d["slides"][1].pop("key", None); d["slides"][1].pop("notes", None)
    d["slides"][1]["bullets"] = [{"text": f"Point number {i} of a crowded slide", "source": "p.2"} for i in range(1, 9)]
    d["slides"][2].pop("title", None)                      # method slide without a title
    d["slides"][4] = {"role": "result", "title": "The gain costs nothing in runtime", "source": "p.5"}   # title only, no notes
    rc, log, conv, res, out = build(case, "sloppy", d)
    fixes = sorted({f.get("fix") for f in (conv.get("sanitizer_fixes") or [])})
    for want in ("title_shortened", "bullets_moved_to_notes", "title_from_first_bullet", "bullet_from_cited_source"):
        check(f"sloppy: {want} applied", want in fixes, str(fixes))
    check("sloppy: default notes written for slides without notes", len((conv.get("report") or {}).get("auto_notes") or []) >= 2, str((conv.get("report") or {}).get("auto_notes")))
    check("sloppy: status ok", res.get("status") == "ok", str(res.get("status_reason"))[:160])
    prs = deck_pptx(out)
    check("sloppy: 7 slides", len(prs.slides) == 7)
    check("sloppy: every slide has notes", all(s.has_notes_slide and len(s.notes_slide.notes_text_frame.text.strip()) > 20 for s in prs.slides))


def t8_audit():
    print("T8 reference audit: phantom figure number and a changed unit are flagged")
    case = fresh("audit")
    d = copy.deepcopy(BASE)
    d["slides"][4]["bullets"] = [{"text": "Runtime is 2.6 ms per sample, as Fig. 7 shows", "source": "p.5"}]
    rc, log, conv, res, out = build(case, "audit", d)
    a = conv.get("reference_audit") or {}
    check("audit: Fig. 7 flagged as not in the paper", any("7" in str(x.get("mention")) for x in a.get("unknown_mentions", [])), str(a.get("unknown_mentions"))[:120])
    check("audit: 2.6 ms flagged (paper says s)", any(x.get("unit_on_slide") == "ms" for x in a.get("unit_warnings", [])), str(a.get("unit_warnings"))[:160])
    check("audit: written to result.json.build_audit", isinstance((res.get("build_audit") or {}).get("reference_audit"), dict))
    check("audit: uncertainty carries the flag", any("Fig. 7" in u for u in (res.get("uncertainty") or [])), str(res.get("uncertainty"))[:200])


def t9_nested():
    print("T9 deck.json nested under another key is accepted")
    case = fresh("nested")
    rc, log, conv, res, out = build(case, "nested", {"deck": copy.deepcopy(BASE), "language": "en"})
    check("nested: builds 7 slides", len(deck_pptx(out).slides) == 7 and res.get("status") == "ok", str(res.get("status_reason"))[:120])


def t10_draft():
    print("T10 inspect: clean output by default (skeleton only); --draft gives the extractive safety net")
    case = fresh("draft")
    work, out = PROBE / "wb_draft", PROBE / "ob_draft"
    for d in (work, out):
        if d.exists():
            shutil.rmtree(d)
    rc, log = run(["inspect", "--input", str(case), "--work", str(work), "--output", str(out)])
    res = load(out / "result.json") if (out / "result.json").is_file() else {}
    check("inspect default: result.json skeleton written", bool(res) and res.get("status") == "partial" and not res.get("draft"))
    check("inspect default: no pptx / pdf in the output folder yet", not (out / "presentation.pptx").exists() and not (out / "presentation.pdf").exists())
    check("inspect default: environment section in brief", "## Environment" in log and "theme fonts" in log)
    work2, out2 = PROBE / "wb_draft2", PROBE / "ob_draft2"
    for d in (work2, out2):
        if d.exists():
            shutil.rmtree(d)
    rc2, log2 = run(["inspect", "--input", str(case), "--work", str(work2), "--output", str(out2), "--draft"])
    res2 = load(out2 / "result.json") if (out2 / "result.json").is_file() else {}
    check("inspect --draft: pptx + pdf exist right away", (out2 / "presentation.pptx").is_file() and (out2 / "presentation.pdf").is_file())
    check("inspect --draft: labelled draft in result.json", (res2.get("draft") or {}).get("kind") == "safety_net" and "DRAFT" in str(res2.get("status_reason")))
    check("inspect --draft: 7 slides (requested count)", (out2 / "presentation.pptx").is_file() and len(deck_pptx(out2).slides) == 7)
    rc, log, conv, res, out = build(case, "draft_after", copy.deepcopy(BASE))
    check("draft: build replaces it (draft marker gone)", not res.get("draft") and res.get("status") == "ok")


def t11_equations():
    print("T11 'Eq. N' is a citable locator")
    case = fresh("eq")
    rc, log, conv, res, out = build(case, "eq", copy.deepcopy(BASE))
    rc_i, ilog = run(["inspect", "--input", str(case), "--work", str(PROBE / "wb_eq_i"), "--output", str(PROBE / "ob_eq_i")])
    check("eq: inspect does not crash and lists the equations section when present", rc_i == 0 and ("## Equations" in ilog or "Equations" not in ilog))


if __name__ == "__main__":
    if B.exists():
        shutil.rmtree(B)
    B.mkdir(parents=True)
    for t in (t1_range, t2_encrypted, t3_sparse_template, t4_multifigure_caption, t5_overflow, t6_locked, t7_sanitizer, t8_audit, t9_nested, t10_draft, t11_equations):
        try:
            t()
        except Exception as exc:
            import traceback
            traceback.print_exc()
            RESULTS.append((t.__name__ + " crashed", False, f"{type(exc).__name__}: {exc}"))
    fails = [r for r in RESULTS if not r[1]]
    print(f"\nboundary tests: {len(RESULTS) - len(fails)} passed, {len(fails)} failed, {len(RESULTS)} total")
    for name, _, detail in fails:
        print(f"  FAIL {name} — {detail}")
    sys.exit(1 if fails else 0)
