"""Source intake → searchable evidence index, figure/table index, and outline.

Reads the *actual* runtime materials (PDF, Markdown/text, CSV/XLSX, DOCX,
images) and produces stable, locator-bearing evidence units (`E-...` ids) that
the slide plan must cite. Figures are extracted from real PDF pages (embedded
image or clipped page render); captions are matched by number. Nothing here
invents scientific content: if a source is unreadable, the limitation is
recorded.
"""
from __future__ import annotations

import csv
import json
import re
from pathlib import Path
from typing import Any

from .core import (
    exception,
    extract_numbers,
    is_year_like,
    norm_text,
    now_iso,
    natural_key,
    read_json,
    sha256_file,
    truncate,
    write_json,
    write_text,
)

try:
    try:
        import pymupdf as fitz  # PyMuPDF >= 1.24
    except Exception:
        import fitz  # PyMuPDF legacy
except Exception:  # pragma: no cover
    fitz = None  # type: ignore

CAPTION_EN_RE = re.compile(
    r"^(?:(?:extended\s+data|supplementary|supp\.?|appendix)\s+)?"
    r"(fig(?:ure)?\.?|table|tab\.?)\s*([0-9]+[a-zA-Z]?(?:\s*[-–—]\s*[0-9a-zA-Z]+)?|[sS][0-9]+)"
    r"(?:\s*[.:：|｜\-–—]\s*|\s+|$)",
    re.IGNORECASE,
)
CAPTION_CN_RE = re.compile(r"^(图|表)\s*([0-9]+(?:[-–—.][0-9]+)?(?:[a-zA-Z])?)(?:\s*[.:：、|｜\-–—]\s*|\s+|$)")

HEADING_PATTERNS = [
    re.compile(r"^\s*\d+(?:\.\d+)*[.、]?\s+[A-Z\u4e00-\u9fff]"),
    re.compile(r"^\s*[一二三四五六七八九十]+[、.．]\s*\S"),
    re.compile(
        r"^(abstract|summary|introduction|background|related work|methods?|materials? and methods?|"
        r"experimental|results?|discussion|conclusions?|outlook|limitations?|references|"
        r"acknowledg(?:e)?ments?|appendix|supplementary|摘要|引言|引言与背景|背景|方法|结果|讨论|结论|展望|局限|参考文献|致谢)\b",
        re.IGNORECASE,
    ),
]
REFERENCE_SECTION_RE = re.compile(r"references|bibliography|参考文献", re.IGNORECASE)


def _slug_token(label: str) -> str:
    m = re.search(r"([0-9]+[a-zA-Z]?(?:\.[0-9]+)?|[sS][0-9]+)", label or "")
    if m:
        return m.group(1).upper()
    return re.sub(r"[^A-Za-z0-9]+", "", label or "X").upper() or "X"


def _canonical_label(text: str) -> tuple[str | None, str | None]:
    """Return (canonical_label, kind) for a caption-like text block."""
    m = CAPTION_EN_RE.match(text)
    if m:
        word = m.group(1).lower()
        number = m.group(2).strip()
        kind = "figure" if word.startswith("fig") else "table"
        if kind == "figure":
            return f"Fig. {number}", kind
        return f"Table {number}", kind
    m = CAPTION_CN_RE.match(text)
    if m:
        word = m.group(1)
        number = m.group(2).strip()
        kind = "figure" if word == "图" else "table"
        if kind == "figure":
            return f"图 {number}", kind
        return f"表 {number}", kind
    return None, None


def _looks_like_heading(text: str, size: float | None, median: float | None, bold: bool) -> bool:
    if len(text) > 110 or not text:
        return False
    if _canonical_label(text)[0]:
        return False
    # Full sentences that carry measurements ("Method M achieves 91.4% ...") are body text,
    # not section headings, even when they are set in a larger or bold face.
    if text.rstrip().endswith((".", "。")) and (re.search(r"\d+(?:\.\d+)?\s*%", text) or len(text.split()) >= 12):
        return False
    if HEADING_PATTERNS[0].match(text) or HEADING_PATTERNS[1].match(text):
        if not text.rstrip().endswith((".", "。")) or len(text) <= 60:
            return True
    if HEADING_PATTERNS[2].match(text.strip()):
        return True
    if median and size and size >= median * 1.14 and len(text) <= 90:
        return True
    if bold and len(text) <= 70 and not text.rstrip().endswith((".", "。")):
        return True
    return False


# ---------------------------------------------------------------------------
# PDF extraction
# ---------------------------------------------------------------------------

def _extract_pdf(path: Path, source: dict[str, Any], work_dir: Path, fig_dir: Path, counters: dict[str, int], exceptions: list[dict]) -> tuple[list[dict], list[dict], list[dict], dict]:
    units: list[dict[str, Any]] = []
    figures: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    meta: dict[str, Any] = {"pages": 0, "page_infos": [], "metadata": {}, "text_chars": 0}
    if fitz is None:
        exceptions.append(
            exception(
                "PYMUPDF_MISSING",
                "PyMuPDF (fitz) is not importable; PDF evidence extraction skipped.",
                severity="error",
                effect="No evidence units or figures can be extracted from PDF sources.",
                mitigation="Install PyMuPDF (`pip install pymupdf`) or supply text/markdown materials.",
                where=f"evidence:{path.name}",
            )
        )
        return units, figures, tables, meta
    try:
        doc = fitz.open(str(path))
    except Exception as exc:
        exceptions.append(
            exception(
                "PDF_OPEN_FAILED",
                f"Cannot open PDF {path.name}: {exc}",
                severity="error",
                effect="This source contributes no evidence.",
                mitigation="Check the file; other sources are still indexed.",
                where=f"evidence:{path.name}",
            )
        )
        return units, figures, tables, meta

    # An encrypted PDF opens fine and then yields *nothing* page by page; without this check it
    # would be mis-reported as "scanned or image-only". Say what actually happened instead.
    if bool(getattr(doc, "needs_pass", False)):
        try:
            auth = int(doc.authenticate("") or 0)
        except Exception:
            auth = 0
        if auth <= 0:
            meta["encrypted"] = "password_required"
            exceptions.append(
                exception(
                    "PDF_PASSWORD_REQUIRED",
                    f"PDF {path.name} is encrypted and needs a password; no text or figures were extracted.",
                    severity="error",
                    effect="This source contributes no evidence (not a scanned-PDF problem).",
                    mitigation="Ask for the password or a decrypted copy; do not guess the paper's content. Other sources are still indexed.",
                    where=f"evidence:{path.name}",
                )
            )
            return units, figures, tables, meta
    if bool(getattr(doc, "is_encrypted", False)):
        meta["encrypted"] = "owner_password_only"
        exceptions.append(
            exception(
                "PDF_ENCRYPTED_OPENED",
                f"PDF {path.name} is encrypted with permissions only (empty user password); text and figures were extracted normally.",
                severity="info",
                effect="None for evidence extraction; copying/printing may be restricted by the file.",
                mitigation="None required.",
                where=f"evidence:{path.name}",
            )
        )

    sid = source["id"]
    meta["pages"] = doc.page_count
    try:
        meta["metadata"] = {k: v for k, v in (doc.metadata or {}).items() if v}
    except Exception:
        meta["metadata"] = {}

    page_captions: list[tuple[int, dict[str, Any]]] = []  # (pno, unit)

    for pno in range(doc.page_count):
        page = doc[pno]
        meta["page_infos"].append(
            {"page": pno + 1, "width": round(page.rect.width, 1), "height": round(page.rect.height, 1)}
        )
        try:
            data = page.get_text("dict")
        except Exception:
            continue
        blocks: list[dict[str, Any]] = []
        sizes: list[float] = []
        for block in data.get("blocks", []):
            if block.get("type") != 0:
                continue
            lines = block.get("lines", [])
            line_texts: list[str] = []
            block_sizes: list[float] = []
            bold = False
            for line in lines:
                span_texts: list[str] = []
                for span in line.get("spans", []):
                    text = span.get("text", "")
                    if not text.strip():
                        continue
                    span_texts.append(text)
                    sz = float(span.get("size", 10) or 10)
                    block_sizes.append(sz)
                    sizes.append(sz)
                    if span.get("flags", 0) & 16 or "bold" in str(span.get("font", "")).lower():
                        bold = True
                if span_texts:
                    line_texts.append(" ".join(span_texts) if _needs_space(span_texts) else "".join(span_texts))
            text = norm_text(" ".join(line_texts))
            if not text:
                continue
            bbox = block.get("bbox") or (0, 0, 0, 0)
            blocks.append(
                {
                    "text": text,
                    "bbox": [round(float(v), 1) for v in bbox],
                    "size": max(block_sizes) if block_sizes else None,
                    "bold": bold,
                }
            )
        layout = _page_columns(page)
        if layout.get("two_column"):
            page_w = float(layout["width"])
            col_top = min((b["bbox"][1] for b in blocks if (b["bbox"][2] - b["bbox"][0]) < 0.62 * page_w), default=0.0)

            def _reading_key(b: dict[str, Any]):
                x0, y0, x1, _y1 = b["bbox"]
                if (x1 - x0) >= 0.62 * page_w:
                    # spanning block (title/abstract/caption): top band before columns, bottom band after
                    return (0 if y0 <= col_top else 2, 0, round(y0, 1), round(x0, 1))
                col = 0 if x1 <= float(layout["mid"]) + 4 else 1
                return (1, col, round(y0, 1), round(x0, 1))

            blocks.sort(key=_reading_key)
        else:
            blocks.sort(key=lambda b: (round(b["bbox"][1], 1), round(b["bbox"][0], 1)))
        median = sorted(sizes)[len(sizes) // 2] if sizes else None
        section = "Front matter"
        seq = 0
        for block in blocks:
            text = block["text"]
            seq += 1
            label, cap_kind = _canonical_label(text)
            if label:
                kind = "caption"
            elif _looks_like_heading(text, block["size"], median, block["bold"]):
                kind = "heading"
                section = text
            elif REFERENCE_SECTION_RE.search(section):
                kind = "reference"
            else:
                kind = "paragraph"
            numbers = []
            for n in extract_numbers(text):
                if n["norm"] not in numbers:
                    numbers.append(n["norm"])
            unit = {
                "id": f"E-{sid}-P{pno + 1}-{seq:02d}",
                "source_id": sid,
                "page": pno + 1,
                "section": section,
                "kind": kind,
                "text": text[:6000],
                "chars": len(text),
                "bbox": block["bbox"],
                "numbers": numbers,
                "label": label,
            }
            units.append(unit)
            if kind == "caption" and label:
                page_captions.append((pno, unit))
        meta["text_chars"] += sum(u["chars"] for u in units if u["source_id"] == sid and u["page"] == pno + 1)

    # ---- figures and tables from captions --------------------------------
    seen_labels: dict[str, int] = {}
    for pno, cap_unit in page_captions:
        label = cap_unit["label"]
        _, cap_kind = _canonical_label(cap_unit["text"])
        num = _slug_token(label)
        base_key = f"{cap_kind}:{num}"
        seen_labels[base_key] = seen_labels.get(base_key, 0) + 1
        suffix = "" if seen_labels[base_key] == 1 else chr(ord("a") + seen_labels[base_key] - 1)
        if cap_kind == "figure":
            fig_id = f"FIG-{sid}-{num}{suffix.upper()}"
            try:
                fig = _extract_pdf_figure(doc, pno, cap_unit, fig_id, fig_dir, exceptions, source)
                if fig:
                    figures.append(fig)
            except Exception as exc:
                exceptions.append(
                    exception(
                        "FIGURE_EXTRACT_FAILED",
                        f"Could not extract figure {label} on page {pno + 1}: {exc}",
                        severity="warning",
                        effect="Figure is listed from its caption only and cannot be placed as an image.",
                        mitigation="Cite the caption unit for the claim or omit the figure from slides.",
                        where=f"evidence:{path.name}:p{pno + 1}",
                    )
                )
                figures.append(
                    {
                        "id": fig_id,
                        "label": label,
                        "caption": truncate(cap_unit["text"], 400),
                        "source_id": sid,
                        "page": pno + 1,
                        "section": cap_unit["section"],
                        "caption_evidence_id": cap_unit["id"],
                        "file": None,
                        "method": "caption_only",
                        "redrawable": False,
                        "redraw_basis": None,
                    }
                )
        else:
            tab_id = f"TAB-{sid}-{num}{suffix.lower()}"
            entry = _extract_pdf_table(doc, pno, cap_unit, tab_id, source)
            tables.append(entry)

    try:
        doc.close()
    except Exception:
        pass
    return units, figures, tables, meta


def _needs_space(texts: list[str]) -> bool:
    if not texts:
        return False
    for a, b in zip(texts, texts[1:]):
        if a and b and (a[-1].isascii() and a[-1].isalnum()) and (b[0].isascii() and b[0].isalnum()):
            return True
    return False


def _page_columns(page) -> dict[str, Any]:
    """Detect a two-column text layout from text-block geometry (PyMuPDF)."""
    width = float(page.rect.width)
    mid = float(page.rect.x0) + width / 2.0
    info: dict[str, Any] = {"two_column": False, "mid": mid, "width": width}
    try:
        raw = [b for b in page.get_text("blocks") if b[6] == 0 and norm_text(b[4])]
    except Exception:
        return info
    left = right = crossing = span = 0
    for b in raw:
        x0, x1 = float(b[0]), float(b[2])
        if x1 - x0 >= 0.62 * width:
            span += 1
            continue
        if x1 <= mid + 2:
            left += 1
        elif x0 >= mid - 2:
            right += 1
        else:
            crossing += 1
    col_blocks = left + right + crossing
    if col_blocks >= 6 and left >= 3 and right >= 3 and crossing <= 0.15 * col_blocks + 1:
        info["two_column"] = True
        info["counts"] = {"left": left, "right": right, "crossing": crossing, "span": span}
    return info


def _column_of(box: Any, layout: dict[str, Any]) -> str:
    """'left' | 'right' | 'span' for a block/caption box relative to detected columns."""
    if not layout.get("two_column"):
        return "span"
    x0, x1 = float(box[0]), float(box[2])
    mid = float(layout["mid"])
    if x1 <= mid + 4:
        return "left"
    if x0 >= mid - 4:
        return "right"
    return "span"


def _extract_pdf_figure(doc, pno: int, cap_unit: dict[str, Any], fig_id: str, fig_dir: Path, exceptions: list[dict], source: dict[str, Any]) -> dict[str, Any] | None:
    page = doc[pno]
    cap = fitz.Rect(cap_unit["bbox"])
    blocks = [b for b in page.get_text("blocks") if b[6] == 0 and norm_text(b[4])]
    layout = _page_columns(page)
    cap_col = _column_of(cap_unit["bbox"], layout)
    band_x0 = float(page.rect.x0) + 16.0
    band_x1 = float(page.rect.x1) - 16.0
    if cap_col == "left":
        band_x1 = min(band_x1, float(layout["mid"]) - 8.0)
    elif cap_col == "right":
        band_x0 = max(band_x0, float(layout["mid"]) + 8.0)
    cap_text = cap_unit["text"][:40]
    others = []
    for b in blocks:
        btext = norm_text(b[4])
        if abs(b[1] - cap.y0) <= 3 and abs(b[3] - cap.y1) <= 3 and btext[:40] == cap_text:
            continue
        if layout.get("two_column") and cap_col in {"left", "right"}:
            # only blocks in the caption's column can bound the figure band
            if min(float(b[2]), band_x1) - max(float(b[0]), band_x0) <= 0:
                continue
        others.append(b)
    above = [b for b in others if b[3] <= cap.y0 + 2]
    below = [b for b in others if b[1] >= cap.y1 - 2]

    def band_for(direction: str):
        if direction == "above":
            top = max([b[3] for b in above], default=page.rect.y0 + 40) + 2
            bottom = cap.y0 - 2
        else:
            top = cap.y1 + 2
            bottom = min([b[1] for b in below], default=page.rect.y1 - 36) - 2
        if bottom - top < 40:
            return None
        return fitz.Rect(band_x0, top, band_x1, bottom)

    band_above = band_for("above")
    band_below = band_for("below")

    graphics: list[tuple[Any, str, int | None]] = []
    try:
        for img in page.get_images(full=True):
            xref = img[0]
            try:
                for rect in page.get_image_rects(xref):
                    if rect.width >= 8 and rect.height >= 8:
                        graphics.append((fitz.Rect(rect), "image", xref))
            except Exception:
                continue
    except Exception:
        pass
    try:
        for drawing in page.get_drawings():
            rect = drawing.get("rect")
            if rect is not None and rect.width >= 4 and rect.height >= 4:
                graphics.append((fitz.Rect(rect), "drawing", None))
    except Exception:
        pass

    def band_score(band) -> float:
        if band is None:
            return -1.0
        score = 0.0
        for rect, _kind, _xref in graphics:
            inter = rect & band
            if not inter.is_empty:
                score += inter.get_area()
        return score

    band = band_above if band_score(band_above) >= band_score(band_below) else band_below
    if band is None:
        band = band_above or band_below or fitz.Rect(
            band_x0,
            max(page.rect.y0 + 40, cap.y0 - 260),
            band_x1,
            max(page.rect.y0 + 80, cap.y0 - 2),
        )

    inter_rects = []
    for rect, kind, xref in graphics:
        inter = rect & band
        if not inter.is_empty and inter.get_area() >= 36:
            inter_rects.append((inter, kind, xref))

    crop = band
    if inter_rects:
        union = fitz.Rect(inter_rects[0][0])
        for inter, _k, _x in inter_rects[1:]:
            union |= inter
        if union.get_area() >= 0.16 * band.get_area():
            crop = fitz.Rect(
                max(band.x0, union.x0 - 4),
                max(band.y0, union.y0 - 4),
                min(band.x1, union.x1 + 4),
                min(band.y1, union.y1 + 4),
            )
    if crop.width < 40 or crop.height < 40:
        exceptions.append(
            exception(
                "FIGURE_REGION_TOO_SMALL",
                f"Figure region for {cap_unit.get('label')} on page {pno + 1} is too small ({crop.width:.0f}x{crop.height:.0f} pt).",
                severity="warning",
                effect="Figure image omitted.",
                mitigation="Use the caption text as evidence or a higher-resolution source.",
                where=f"evidence:{source['path']}:p{pno + 1}",
            )
        )
        return None

    method = "page_region_render"
    png_bytes: bytes | None = None
    best_cover = 0.0
    best_xref = None
    for inter, kind, xref in inter_rects:
        if kind == "image" and xref:
            cover = inter.get_area() / max(1.0, crop.get_area())
            if cover > best_cover:
                best_cover = cover
                best_xref = xref
    if best_xref is not None and best_cover >= 0.6:
        try:
            info = doc.extract_image(best_xref)
            if info and info.get("image"):
                pix = fitz.Pixmap(info["image"])
                if pix.width >= 180 and pix.height >= 100:
                    method = "embedded_image"
                    png_bytes = info["image"]
        except Exception:
            png_bytes = None

    dpi = 200
    if png_bytes is None:
        try:
            dpi = int(min(300, max(150, 1500.0 / max(1.0, crop.width / 72.0))))
        except Exception:
            dpi = 200
        pix = page.get_pixmap(clip=crop, dpi=dpi, alpha=False)
        png_bytes = pix.tobytes("png")

    out_path = fig_dir / f"{fig_id.lower()}.png"
    out_path.write_bytes(png_bytes)
    pixel_size = [0, 0]
    try:
        from PIL import Image
        with Image.open(out_path) as im:
            pixel_size = [im.width, im.height]
    except Exception:
        try:
            pix = fitz.Pixmap(png_bytes)
            pixel_size = [pix.width, pix.height]
        except Exception:
            pass

    return {
        "id": fig_id,
        "label": cap_unit.get("label"),
        "caption": truncate(cap_unit["text"], 500),
        "source_id": source["id"],
        "source_path": str(source["path"]),
        "page": pno + 1,
        "section": cap_unit.get("section"),
        "caption_evidence_id": cap_unit["id"],
        "file": str(out_path),
        "bbox_pt": [round(crop.x0, 1), round(crop.y0, 1), round(crop.x1, 1), round(crop.y1, 1)],
        "pixel_size": pixel_size,
        "method": method,
        "dpi": dpi if method == "page_region_render" else None,
        "redrawable": False,
        "redraw_basis": None,
        "redraw_reason": "source figure is a bitmap/vector page asset; no structured data rows were supplied, so a redraw would invent data",
        "vision_status": "not_inspected",
    }


def _extract_pdf_table(doc, pno: int, cap_unit: dict[str, Any], tab_id: str, source: dict[str, Any]) -> dict[str, Any]:
    page = doc[pno]
    cap = fitz.Rect(cap_unit["bbox"])
    blocks = [b for b in page.get_text("blocks") if b[6] == 0 and norm_text(b[4])]
    layout = _page_columns(page)
    cap_col = _column_of(cap_unit["bbox"], layout)
    band_x0 = float(page.rect.x0) + 16.0
    band_x1 = float(page.rect.x1) - 16.0
    if cap_col == "left":
        band_x1 = min(band_x1, float(layout["mid"]) - 8.0)
    elif cap_col == "right":
        band_x0 = max(band_x0, float(layout["mid"]) + 8.0)
    same_col = [b for b in blocks if not (layout.get("two_column") and cap_col in {"left", "right"} and min(float(b[2]), band_x1) - max(float(b[0]), band_x0) <= 0)]
    below = [b for b in same_col if b[1] >= cap.y1 - 2 and norm_text(b[4])[:30] != cap_unit["text"][:30]]
    next_top = min([b[1] for b in below], default=page.rect.y1 - 36) - 2
    band = fitz.Rect(band_x0, cap.y1 + 2, band_x1, max(cap.y1 + 60, next_top))
    rows: list[list[str]] | None = None
    raw_text = ""
    try:
        raw_text = page.get_text("text", clip=band)
        parsed: list[list[str]] = []
        for line in raw_text.splitlines():
            line = line.rstrip()
            if not line.strip():
                continue
            cells = [c.strip() for c in re.split(r"\s{2,}|\t|\|", line.strip()) if c.strip()]
            if len(cells) >= 2:
                parsed.append(cells)
        if len(parsed) >= 2:
            width = max(len(r) for r in parsed)
            if all(len(r) >= max(2, width - 1) for r in parsed[: min(len(parsed), 8)]):
                rows = parsed
    except Exception:
        rows = None
    return {
        "id": tab_id,
        "label": cap_unit.get("label"),
        "caption": truncate(cap_unit["text"], 500),
        "source_id": source["id"],
        "source_path": str(source["path"]),
        "page": pno + 1,
        "section": cap_unit.get("section"),
        "caption_evidence_id": cap_unit["id"],
        "structured": rows is not None,
        "rows": rows,
        "confidence": "low" if rows else None,
        "raw_text": raw_text[:2000] if raw_text else "",
        "redrawable": rows is not None,
        "redraw_note": (
            "Rows parsed from PDF text layout; verify cell boundaries before redrawing."
            if rows
            else "No reliable structured rows parsed from the PDF table; use the table caption/crop as evidence."
        ),
    }


# ---------------------------------------------------------------------------
# Markdown / text / docx / tables / images
# ---------------------------------------------------------------------------

def _extract_text_units(path: Path, source: dict[str, Any]) -> tuple[list[dict], dict]:
    sid = source["id"]
    text = path.read_text(encoding="utf-8", errors="replace")
    units: list[dict[str, Any]] = []
    section = "Front matter"
    lines = text.splitlines()
    buffer: list[str] = []
    buffer_start = 0
    seq = 0

    def flush():
        nonlocal buffer, buffer_start, seq
        content = norm_text(" ".join(buffer))
        buffer = []
        if not content:
            return
        seq += 1
        kind = "reference" if REFERENCE_SECTION_RE.search(section) else "paragraph"
        label, cap_kind = _canonical_label(content)
        if label:
            kind = "caption"
            if cap_kind == "figure":
                kind = "caption"
        numbers = []
        for n in extract_numbers(content):
            if n["norm"] not in numbers:
                numbers.append(n["norm"])
        units.append(
            {
                "id": f"E-{sid}-L{buffer_start:04d}-{seq:02d}",
                "source_id": sid,
                "page": None,
                "line_start": buffer_start,
                "line_end": buffer_start + max(1, len(content.split()) // 12),
                "section": section,
                "kind": kind,
                "text": content[:6000],
                "chars": len(content),
                "numbers": numbers,
                "label": label,
            }
        )

    for index, raw_line in enumerate(lines, start=1):
        line = raw_line.rstrip()
        stripped = line.strip()
        if not stripped:
            flush()
            continue
        if stripped.startswith("#"):
            flush()
            heading = stripped.lstrip("#").strip()
            section = heading
            kind = "heading"
            label, _ = _canonical_label(heading)
            seq += 1
            numbers = [n["norm"] for n in extract_numbers(heading)]
            units.append(
                {
                    "id": f"E-{sid}-L{index:04d}-{seq:02d}",
                    "source_id": sid,
                    "page": None,
                    "line_start": index,
                    "line_end": index,
                    "section": section,
                    "kind": kind,
                    "text": heading,
                    "chars": len(heading),
                    "numbers": numbers,
                    "label": label,
                }
            )
            continue
        if not buffer:
            buffer_start = index
        buffer.append(stripped)
        # single-line captions or short headings without markdown markers
        label, _ = _canonical_label(stripped)
        if label and len(buffer) == 1:
            flush()
    flush()
    return units, {"chars": len(text), "lines": len(lines)}


def _extract_docx_units(path: Path, source: dict[str, Any], exceptions: list[dict]) -> list[dict]:
    sid = source["id"]
    try:
        import docx  # python-docx
    except Exception:
        exceptions.append(
            exception(
                "PYTHON_DOCX_MISSING",
                "python-docx is not importable; DOCX paragraphs were not extracted.",
                severity="warning",
                effect=f"Source {path.name} contributes no evidence.",
                mitigation="Install python-docx or supply PDF/Markdown.",
                where=f"evidence:{path.name}",
            )
        )
        return []
    units: list[dict[str, Any]] = []
    try:
        document = docx.Document(str(path))
    except Exception as exc:
        exceptions.append(
            exception("DOCX_OPEN_FAILED", f"Cannot open DOCX {path.name}: {exc}", severity="warning", where=f"evidence:{path.name}")
        )
        return []
    section = "Front matter"
    seq = 0
    for para in document.paragraphs:
        text = norm_text(para.text)
        if not text:
            continue
        seq += 1
        style = (para.style.name if para.style is not None else "") or ""
        label, _ = _canonical_label(text)
        kind = "caption" if label else ("heading" if "Heading" in style or "标题" in style else "paragraph")
        if kind == "heading":
            section = text
        units.append(
            {
                "id": f"E-{sid}-B{seq:03d}",
                "source_id": sid,
                "page": None,
                "section": section,
                "kind": kind,
                "text": text[:6000],
                "chars": len(text),
                "numbers": [n["norm"] for n in extract_numbers(text)],
                "label": label,
            }
        )
    for ti, table in enumerate(getattr(document, "tables", []), start=1):
        rows = []
        for row in table.rows:
            rows.append([norm_text(cell.text) for cell in row.cells])
        seq += 1
        text = "\n".join(" | ".join(r) for r in rows)
        units.append(
            {
                "id": f"E-{sid}-B{seq:03d}",
                "source_id": sid,
                "page": None,
                "section": section,
                "kind": "table_text",
                "text": text[:6000],
                "chars": len(text),
                "numbers": [n["norm"] for n in extract_numbers(text)],
                "label": f"Table {ti}",
            }
        )
    return units


def _read_xlsx(path: Path) -> list[tuple[str, list[list[str]]]]:
    try:
        import openpyxl
    except Exception:
        return []
    sheets: list[tuple[str, list[list[str]]]] = []
    try:
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
    except Exception:
        return []
    for ws in wb.worksheets:
        rows: list[list[str]] = []
        for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
            if r_idx >= 300:
                break
            cells = ["" if v is None else str(v).strip() for v in row]
            if any(cells):
                rows.append(cells)
        if rows:
            sheets.append((ws.title, rows))
    try:
        wb.close()
    except Exception:
        pass
    return sheets


def _read_csv(path: Path) -> list[tuple[str, list[list[str]]]]:
    text = ""
    for encoding in ("utf-8-sig", "utf-8", "gbk", "latin-1"):
        try:
            text = path.read_text(encoding=encoding)
            break
        except Exception:
            continue
    if not text:
        return []
    sample = text[:4000]
    delimiter = ","
    try:
        delimiter = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except Exception:
        if path.suffix.lower() == ".tsv":
            delimiter = "\t"
    rows: list[list[str]] = []
    for row in csv.reader(text.splitlines(), delimiter=delimiter):
        if len(rows) >= 300:
            break
        cells = [str(c).strip() for c in row]
        if any(cells):
            rows.append(cells)
    return [(path.stem, rows)] if rows else []


def _extract_table_source(path: Path, source: dict[str, Any], exceptions: list[dict]) -> tuple[list[dict], list[dict]]:
    sid = source["id"]
    suffix = path.suffix.lower()
    if suffix in {".csv", ".tsv"}:
        sheets = _read_csv(path)
    else:
        sheets = _read_xlsx(path)
        if not sheets:
            exceptions.append(
                exception(
                    "XLSX_READ_FAILED",
                    f"Could not read spreadsheet {path.name} (openpyxl missing or file unreadable).",
                    severity="warning",
                    effect="Table rows are not indexed.",
                    mitigation="Install openpyxl or export CSV.",
                    where=f"evidence:{path.name}",
                )
            )
    data_tables: list[dict[str, Any]] = []
    units: list[dict[str, Any]] = []
    for ti, (name, rows) in enumerate(sheets, start=1):
        if not rows:
            continue
        headers = rows[0]
        width = max(len(r) for r in rows)
        headers = [h if h else f"col{j + 1}" for j, h in enumerate(headers)] + [f"col{j + 1}" for j in range(len(headers), width)]
        data_rows = rows[1:] if len(rows) > 1 else []
        table_id = f"DATA-{sid}-{ti}"
        data_tables.append(
            {
                "id": table_id,
                "source_id": sid,
                "source_path": str(path),
                "name": name,
                "headers": headers,
                "rows": data_rows[:200],
                "n_rows": len(data_rows),
                "n_cols": width,
                "truncated": len(data_rows) > 200,
            }
        )
        for r_idx, row in enumerate(data_rows[:200], start=2):
            cells = list(row) + [""] * (width - len(row))
            text = " | ".join(f"{headers[j]}: {cells[j]}" for j in range(width) if cells[j] != "")
            nums = []
            for n in extract_numbers(text):
                if n["norm"] not in nums:
                    nums.append(n["norm"])
            units.append(
                {
                    "id": f"E-{sid}-T{ti}-R{r_idx:03d}",
                    "source_id": sid,
                    "page": None,
                    "section": name,
                    "kind": "table_row",
                    "text": text[:2000],
                    "chars": len(text),
                    "numbers": nums,
                    "label": None,
                    "locator": {"table": name, "row": r_idx, "columns": headers},
                }
            )
    return data_tables, units


# ---------------------------------------------------------------------------
# Index assembly
# ---------------------------------------------------------------------------

def build_evidence_index(brief: dict[str, Any], work_dir: str | Path, input_dir: str | Path | None = None) -> dict[str, Any]:
    work_root = Path(work_dir)
    fig_dir = work_root / "figures"
    fig_dir.mkdir(parents=True, exist_ok=True)
    exceptions: list[dict[str, Any]] = []
    units: list[dict[str, Any]] = []
    figures: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    data_tables: list[dict[str, Any]] = []
    images: list[dict[str, Any]] = []
    source_meta: dict[str, dict[str, Any]] = {}
    counters: dict[str, int] = {}

    for source in brief.get("sources", []):
        path = Path(source["path"])
        kind = source["kind"]
        sid = source["id"]
        source_meta[sid] = {"id": sid, "path": str(path), "kind": kind, "sha256": source.get("sha256"), "bytes": source.get("bytes")}
        try:
            if kind == "pdf":
                u, f, t, meta = _extract_pdf(path, source, work_root, fig_dir, counters, exceptions)
                units.extend(u)
                figures.extend(f)
                tables.extend(t)
                source_meta[sid].update(meta)
                if meta.get("text_chars", 0) < 40 and not meta.get("encrypted"):
                    exceptions.append(
                        exception(
                            "PDF_TEXT_EMPTY",
                            f"PDF {path.name} yielded almost no extractable text (scanned or image-only?).",
                            severity="warning",
                            effect="Evidence index for this source is empty except possibly figures.",
                            mitigation="OCR is not assumed; figures/captions or other text sources are used instead.",
                            where=f"evidence:{path.name}",
                        )
                    )
            elif kind == "text":
                u, meta = _extract_text_units(path, source)
                units.extend(u)
                source_meta[sid].update(meta)
            elif kind == "docx":
                units.extend(_extract_docx_units(path, source, exceptions))
            elif kind == "table":
                dt, u = _extract_table_source(path, source, exceptions)
                data_tables.extend(dt)
                units.extend(u)
            elif kind == "image":
                entry = {
                    "id": f"IMG-{sid}",
                    "source_id": sid,
                    "source_path": str(path),
                    "file": str(path),
                    "label": None,
                    "caption": "",
                    "method": "supplied_image",
                    "pixel_size": None,
                    "redrawable": False,
                    "redraw_reason": "supplied raster image; no structured data rows supplied",
                    "vision_status": "not_inspected",
                }
                try:
                    from PIL import Image
                    with Image.open(path) as im:
                        entry["pixel_size"] = [im.width, im.height]
                except Exception:
                    pass
                images.append(entry)
                figures.append(entry)
            elif kind == "json":
                payload = read_json(path)
                if payload is not None:
                    text = norm_text(json.dumps(payload, ensure_ascii=False))[:4000]
                    units.append(
                        {
                            "id": f"E-{sid}-J001",
                            "source_id": sid,
                            "page": None,
                            "section": path.stem,
                            "kind": "data_json",
                            "text": text,
                            "chars": len(text),
                            "numbers": [n["norm"] for n in extract_numbers(text)],
                            "label": None,
                        }
                    )
        except Exception as exc:
            exceptions.append(
                exception(
                    "SOURCE_INDEX_FAILED",
                    f"Failed to index {path.name}: {exc}",
                    severity="warning",
                    effect="This source contributes partial or no evidence.",
                    mitigation="Other sources remain indexed; check the file format.",
                    where=f"evidence:{path.name}",
                )
            )

    # metadata unit (title/authors/year/venue) for citations like the paper year
    meta_bits: list[str] = []
    material = brief.get("material", {}).get("raw") or {}
    case = brief.get("case", {}).get("raw") or {}
    for label, payload in (("material", material), ("case", case)):
        if isinstance(payload, dict):
            for key in ("title", "paper_title", "authors", "author", "year", "date", "venue", "journal", "conference", "doi", "citation"):
                value = payload.get(key)
                if isinstance(value, (str, int, float)) and str(value).strip():
                    meta_bits.append(f"{key}: {str(value).strip()}")
    if brief.get("title"):
        meta_bits.append(f"title: {brief['title']}")
    if meta_bits:
        text = norm_text(" | ".join(dict.fromkeys(meta_bits)))[:2000]
        units.insert(
            0,
            {
                "id": "E-META-01",
                "source_id": "META",
                "page": None,
                "section": "Metadata",
                "kind": "metadata",
                "text": text,
                "chars": len(text),
                "numbers": [n["norm"] for n in extract_numbers(text)],
                "label": None,
            },
        )
        source_meta["META"] = {"id": "META", "path": "case.json/material.json metadata", "kind": "metadata"}

    # stats
    number_vocab = sorted({n for u in units for n in u.get("numbers", [])})
    stats = {
        "sources": len(brief.get("sources", [])),
        "units": len(units),
        "numbers_distinct": len(number_vocab),
        "figures": sum(1 for f in figures if f.get("label")),
        "supplied_images": len(images),
        "pdf_tables": len(tables),
        "data_tables": len(data_tables),
        "sections": sorted({u["section"] for u in units if u.get("kind") == "heading"}),
    }
    index = {
        "schema": "evidence-index/v1",
        "generated_at": now_iso(),
        "case_id": brief.get("case_id"),
        "sources": [source_meta[k] for k in source_meta],
        "units": units,
        "stats": stats,
        "exceptions": exceptions,
    }
    figure_index = {
        "schema": "figure-index/v1",
        "generated_at": now_iso(),
        "case_id": brief.get("case_id"),
        "figures": figures,
        "tables": tables,
        "data_tables": data_tables,
        "images": images,
    }
    write_json(work_root / "evidence_index.json", index)
    write_json(work_root / "figure_index.json", figure_index)
    outline = build_outline(brief, index, figure_index)
    write_text(work_root / "outline.md", outline)
    return {"index": index, "figures": figure_index, "outline_path": str(work_root / "outline.md")}


def build_outline(brief: dict[str, Any], index: dict[str, Any], figure_index: dict[str, Any]) -> str:
    lines: list[str] = []
    lines.append(f"# Source outline — case {brief.get('case_id')}")
    lines.append("")
    lines.append("Auto-generated navigation aid from the actual input files. Read evidence units (`find-evidence`, `evidence`) for exact wording before quoting numbers.")
    lines.append("")
    lines.append("## Requested contract")
    lines.append(f"- mode: {brief.get('mode')} ({brief.get('mode_source')})")
    lines.append(f"- requested slide count: {brief.get('requested_slide_count')} ({brief.get('slide_count_source')})")
    lines.append(f"- language: {brief.get('language')} | audience: {brief.get('audience') or 'n/a'}")
    lines.append(f"- template: {brief.get('template', {}).get('path') or 'MISSING → fallback default template'}")
    lines.append(f"- starting deck: {brief.get('starting_deck', {}).get('path') or 'n/a'}")
    lines.append("")

    for src in index.get("sources", []):
        sid = src["id"]
        lines.append(f"## Source {sid}: {Path(src['path']).name} [{src.get('kind')}]")
        if src.get("kind") == "pdf":
            lines.append(f"- pages: {src.get('pages')} | text chars: {src.get('text_chars')} | metadata: {json.dumps(src.get('metadata', {}), ensure_ascii=False)[:220]}")
        units = [u for u in index.get("units", []) if u.get("source_id") == sid]
        headings = [u for u in units if u.get("kind") == "heading"]
        if headings:
            lines.append("- sections:")
            for h in headings[:40]:
                loc = f"p.{h['page']}" if h.get("page") else f"L{h.get('line_start')}"
                lines.append(f"  - {loc}: {truncate(h['text'], 90)}")
        caps = [u for u in units if u.get("kind") == "caption"]
        if caps:
            lines.append("- captions:")
            for c in caps[:40]:
                loc = f"p.{c['page']}" if c.get("page") else f"L{c.get('line_start')}"
                lines.append(f"  - [{c['id']}] {loc} {c.get('label')}: {truncate(c['text'], 150)}")
        abstract_units = [u for u in units if u.get("kind") == "paragraph" and re.search(r"abstract|摘要", u.get("section", ""), re.IGNORECASE)]
        if abstract_units:
            lines.append("- abstract excerpt:")
            lines.append(f"  - [{abstract_units[0]['id']}] {truncate(abstract_units[0]['text'], 600)}")
        lines.append("")

    figs = figure_index.get("figures", [])
    if figs:
        lines.append("## Figure assets (extracted from real sources)")
        for f in figs:
            lines.append(f"- {f['id']} | {f.get('label')} | {Path(f.get('file') or '').name} | pixel {f.get('pixel_size')} | method {f.get('method')} | page {f.get('page')} | redrawable={f.get('redrawable')}")
            if f.get("caption"):
                lines.append(f"    caption: {truncate(f['caption'], 200)}")
        lines.append("")
    tabs = figure_index.get("tables", [])
    if tabs:
        lines.append("## Table captions (PDF)")
        for t in tabs:
            lines.append(f"- {t['id']} | {t.get('label')} | page {t.get('page')} | structured={t.get('structured')} | caption: {truncate(t.get('caption', ''), 160)}")
        lines.append("")
    dts = figure_index.get("data_tables", [])
    if dts:
        lines.append("## Data tables (CSV/XLSX)")
        for d in dts:
            lines.append(f"- {d['id']} | {d['name']} | {d['n_rows']} rows × {d['n_cols']} cols | headers: {', '.join(d['headers'][:12])}")
        lines.append("")

    # key numbers by frequency across distinct units
    counts: dict[str, dict[str, Any]] = {}
    for u in index.get("units", []):
        for token in u.get("numbers", []):
            if is_year_like(token):
                continue
            digits = re.sub(r"[^0-9]", "", token)
            if not any(c in token for c in "%×.") and len(digits) <= 2 and int(digits or 0) <= 9:
                continue
            entry = counts.setdefault(token, {"count": 0, "examples": []})
            entry["count"] += 1
            if len(entry["examples"]) < 2:
                entry["examples"].append({"id": u["id"], "page": u.get("page"), "context": truncate(_number_context(u["text"], token), 90)})
    top_numbers = sorted(counts.items(), key=lambda kv: (-kv[1]["count"], -len(kv[0]), kv[0]))[:18]
    if top_numbers:
        lines.append("## Key numeric tokens (frequency across units — verify context before use)")
        for token, entry in top_numbers:
            ex = entry["examples"][0]
            lines.append(f"- `{token}` ×{entry['count']}  e.g. [{ex['id']}] p.{ex['page']}: …{ex['context']}…")
        lines.append("")
    lines.append("## Next step")
    lines.append("Write `slide_plan.json` from `slide_plan.template.json`; cite exact evidence IDs; run `validate-plan`.")
    return "\n".join(lines) + "\n"


def _number_context(text: str, token: str) -> str:
    idx = text.find(token)
    if idx < 0:
        return truncate(text, 90)
    start = max(0, idx - 45)
    end = min(len(text), idx + len(token) + 45)
    return ("…" if start > 0 else "") + norm_text(text[start:end]) + ("…" if end < len(text) else "")


# ---------------------------------------------------------------------------
# Lookup helpers used by CLI / plan validation / finalize
# ---------------------------------------------------------------------------

def index_units_by_id(index: dict[str, Any]) -> dict[str, dict[str, Any]]:
    return {u["id"]: u for u in index.get("units", [])}


def locator_string(unit: dict[str, Any]) -> str:
    if unit.get("page"):
        base = f"p.{unit['page']}"
    elif unit.get("line_start"):
        base = f"L{unit['line_start']}"
    elif unit.get("locator"):
        loc = unit["locator"]
        if isinstance(loc, dict) and loc.get("table"):
            return f"table {loc['table']} row {loc.get('row')}"
        return str(loc)
    else:
        base = unit.get("source_id", "?")
    section = unit.get("section")
    return f"{base}, {section}" if section and section != "Front matter" else base


def _query_tokens(query: str) -> list[str]:
    tokens = re.findall(r"[A-Za-z0-9_.%+-]+|[\u4e00-\u9fff]+", query.lower())
    out: list[str] = []
    for tok in tokens:
        if re.fullmatch(r"[\u4e00-\u9fff]+", tok):
            if len(tok) <= 2:
                out.append(tok)
            else:
                out.extend(tok[i : i + 2] for i in range(len(tok) - 1))
        else:
            out.append(tok)
    return [t for t in out if len(t) >= 2 or t.isdigit()]


def find_evidence(index: dict[str, Any], query: str, top: int = 6, kind: str | None = None, numbers_only: bool = False) -> list[dict[str, Any]]:
    q = norm_text(query)
    qlow = q.lower()
    q_numbers = [n["norm"] for n in extract_numbers(q)]
    tokens = _query_tokens(q)
    scored: list[tuple[float, dict[str, Any]]] = []
    for unit in index.get("units", []):
        if kind and unit.get("kind") != kind:
            continue
        text_low = unit.get("text", "").lower()
        score = 0.0
        if numbers_only and not q_numbers:
            score += 0.0
        for qn in q_numbers:
            if qn in unit.get("numbers", []) or qn in text_low:
                score += 6.0
        if qlow and len(qlow) >= 3 and qlow in text_low:
            score += 5.0
        for tok in tokens:
            if tok in text_low:
                score += 1.5 if not tok.isdigit() else 3.0
        if score > 0:
            scored.append((score, unit))
    scored.sort(key=lambda item: (-item[0], item[1].get("page") or 0, item[1].get("id", "")))
    results = []
    for score, unit in scored[: max(1, top)]:
        results.append(
            {
                "score": round(score, 2),
                "id": unit["id"],
                "source_id": unit.get("source_id"),
                "locator": locator_string(unit),
                "page": unit.get("page"),
                "section": unit.get("section"),
                "kind": unit.get("kind"),
                "label": unit.get("label"),
                "numbers": unit.get("numbers", [])[:10],
                "snippet": truncate(unit.get("text", ""), 220),
                "text": unit.get("text", ""),
            }
        )
    return results


def format_find_results(results: list[dict[str, Any]], query: str) -> str:
    if not results:
        return f"No evidence matched query: {query!r}. Try fewer words, a number, or `slideskill.py outline`."
    lines = [f"Top {len(results)} evidence matches for {query!r} (cite the ID; use `evidence --ids` for full text):"]
    for r in results:
        lines.append(
            f"- [{r['id']}] {r['locator']} · {r['kind']}"
            + (f" · {r['label']}" if r.get("label") else "")
            + f" · score={r['score']}"
        )
        lines.append(f"    {r['snippet']}")
        if r.get("numbers"):
            lines.append(f"    numbers: {', '.join(r['numbers'])}")
    return "\n".join(lines)
