#!/usr/bin/env python3
"""Naive local baseline deck (no skill pipeline) for an A/B-style audit comparison.

This is the "without skill" side of a *local synthetic* comparison, not the platform's
official baseline Agent.  It uses python-pptx's default template and dumps extracted
paragraphs as bullets: no template inheritance, no claim band, no evidence ids, no
speaker notes, no numeric audit, no PDF export.  Run the same deterministic audit on
both decks:

    python3 scripts/slideskill.py prepare --work /app/work
    python3 scripts/local_baseline.py --work /app/work --out /app/work/baseline
    python3 scripts/slideskill.py audit --pptx /app/work/baseline/baseline.pptx --work /app/work --report /tmp/base.json
    python3 scripts/slideskill.py audit --pptx /app/output/presentation.pptx \
        --plan /app/work/slide_plan.json --work /app/work --report /tmp/skill.json

Only a baseline PPTX file is written; it is a diagnostic artifact, never a deliverable.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path


def main() -> int:
    ap = argparse.ArgumentParser(description="Build a naive baseline deck from work/evidence_index.json")
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--out", default=None, help="output directory (default <work>/baseline)")
    ap.add_argument("--slides", type=int, default=5)
    args = ap.parse_args()
    try:
        from pptx import Presentation
        from pptx.util import Inches, Pt
    except Exception as exc:  # pragma: no cover
        print(f"ERROR: python-pptx is required for the baseline: {exc}")
        return 2
    work = Path(args.work)
    index_path = work / "evidence_index.json"
    if not index_path.is_file():
        print(f"ERROR: {index_path} not found; run `slideskill.py prepare` first.")
        return 2
    ev = json.loads(index_path.read_text(encoding="utf-8"))
    units = [u for u in ev.get("units", []) if u.get("kind") in {"paragraph", "abstract"} and len(u.get("text", "")) >= 60]
    if not units:
        units = [u for u in ev.get("units", []) if len(u.get("text", "")) >= 20]
    meta = next((u for u in ev.get("units", []) if u.get("kind") == "metadata"), None)
    deck_title = ""
    if meta:
        deck_title = re.sub(r"^[^:：]*[:：]\s*", "", meta.get("text", "")).strip()
    deck_title = deck_title or ev.get("case_id") or "Baseline deck"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    cover = prs.slides.add_slide(prs.slide_layouts[0])
    cover.shapes.title.text = deck_title[:90]
    if len(cover.placeholders) > 1:
        cover.placeholders[1].text = "naive baseline: raw extracted sentences, no skill"
    for i in range(max(1, args.slides - 1)):
        unit = units[i % len(units)] if units else None
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = (unit.get("section") or deck_title or f"Slide {i + 2}")[:80]
        tf = slide.placeholders[1].text_frame
        tf.word_wrap = True
        text = (unit or {}).get("text", "") or "No extractable text."
        sents = [s.strip() for s in re.split(r"(?<=[。！？；])\s*|(?<=[.!?;])\s+", text) if s.strip()][:4] or [text]
        for j, sent in enumerate(sents):
            p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
            p.text = sent[:300]
            p.font.size = Pt(16)
    out = Path(args.out) if args.out else work / "baseline"
    out.mkdir(parents=True, exist_ok=True)
    target = out / "baseline.pptx"
    prs.save(str(target))
    print(f"wrote {target} ({target.stat().st_size} bytes, {len(prs.slides._sldIdLst)} slides)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
