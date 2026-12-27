"""Export PPTX → PDF via LibreOffice, render PNG previews, and inspect the PDF
(page geometry, text blocks, fonts, images) for post-export compliance checks.
"""
from __future__ import annotations

import math
import re
import shutil
import time
from pathlib import Path
from typing import Any

from .core import (
    exception,
    find_soffice,
    norm_text,
    now_iso,
    run_cmd,
    sha256_file,
    which_any,
)

try:
    try:
        import pymupdf as fitz  # PyMuPDF >= 1.24
    except Exception:
        import fitz  # PyMuPDF legacy
except Exception:  # pragma: no cover
    fitz = None  # type: ignore


SUBSET_PREFIX_RE = re.compile(r"^[A-Z]{6}\+")


def _strip_subset(name: str) -> str:
    return SUBSET_PREFIX_RE.sub("", str(name or ""))


def export_pdf(pptx_path: str | Path, pdf_path: str | Path, work_dir: str | Path) -> dict[str, Any]:
    pptx = Path(pptx_path)
    pdf = Path(pdf_path)
    work = Path(work_dir)
    work.mkdir(parents=True, exist_ok=True)
    pdf.parent.mkdir(parents=True, exist_ok=True)
    result: dict[str, Any] = {
        "ok": False,
        "engine": None,
        "soffice": None,
        "pdf_path": str(pdf),
        "command": None,
        "duration_s": None,
        "stderr_tail": "",
        "exceptions": [],
    }
    if not pptx.is_file():
        result["exceptions"].append(
            exception("EXPORT_PPTX_MISSING", "presentation.pptx not found; cannot export PDF.", severity="error", effect="No PDF export.", mitigation="Run build first.", where="render.export_pdf")
        )
        return result
    soffice = find_soffice()
    if not soffice:
        hint = "Install LibreOffice (office-renderer) or set OFFICE_BIN to the soffice binary; then rerun `slideskill.py export`."
        other = which_any(["office-renderer", "office_renderer"])
        if other:
            hint += f" An office-renderer CLI was found at {other}: if it converts pptx to pdf, point OFFICE_BIN at it (or at its soffice)."
        result["exceptions"].append(
            exception(
                "EXPORT_TOOL_MISSING",
                "LibreOffice/soffice was not found on PATH or in common install locations." + (f" (office-renderer CLI detected: {other})" if other else ""),
                severity="error",
                effect="No PDF export and no rendered previews were produced; export_artifact is null and render checks are skipped.",
                mitigation=hint,
                where="render.export_pdf",
            )
        )
        return result
    outdir = work / "_soffice_out"
    if outdir.exists():
        shutil.rmtree(outdir, ignore_errors=True)
    outdir.mkdir(parents=True, exist_ok=True)
    profile_dir = work / "lo_profile"
    profile_dir.mkdir(parents=True, exist_ok=True)
    try:
        profile_uri = profile_dir.resolve().as_uri()
    except Exception:
        profile_uri = "file://" + str(profile_dir.resolve()).replace("\\", "/")
    cmd = [
        soffice,
        f"-env:UserInstallation={profile_uri}",
        "--headless",
        "--nologo",
        "--nofirststartwizard",
        "--norestore",
        "--convert-to",
        "pdf",
        "--outdir",
        str(outdir),
        str(pptx),
    ]
    run = run_cmd(cmd, timeout=240)
    result["command"] = cmd
    result["duration_s"] = run.get("duration_s")
    result["stderr_tail"] = (run.get("stderr") or "")[-600:]
    produced = outdir / f"{pptx.stem}.pdf"
    if not produced.is_file():
        candidates = sorted(outdir.glob("*.pdf"))
        produced = candidates[0] if candidates else None
    if produced is None or not produced.is_file() or produced.stat().st_size < 500:
        result["exceptions"].append(
            exception(
                "EXPORT_FAILED",
                f"LibreOffice did not produce a usable PDF (exit {run.get('returncode')}).",
                severity="error",
                effect="No PDF export; export_artifact is null.",
                mitigation="Check soffice stderr; retry export or open the PPTX manually.",
                where="render.export_pdf",
            )
        )
        return result
    shutil.copy2(produced, pdf)
    result.update(
        {
            "ok": True,
            "engine": f"libreoffice:{Path(soffice).name}",
            "soffice": soffice,
            "pdf_path": str(pdf),
            "bytes": pdf.stat().st_size,
            "sha256": sha256_file(pdf),
            "command_ok": bool(run.get("ok")),
            "returncode": run.get("returncode"),
        }
    )
    return result


def render_previews(pdf_path: str | Path, preview_dir: str | Path, max_width: int = 1280, columns: int = 4) -> dict[str, Any]:
    pdf = Path(pdf_path)
    out = Path(preview_dir)
    out.mkdir(parents=True, exist_ok=True)
    for pattern in ("slide-*.png", "montage.png"):
        for old in out.glob(pattern):
            try:
                old.unlink()
            except Exception:
                pass
    result: dict[str, Any] = {"ok": False, "renderer": None, "engine": None, "slides": [], "montage": None, "count": 0, "exceptions": []}
    if not pdf.is_file():
        result["exceptions"].append(exception("PREVIEW_NO_PDF", "PDF not found; cannot render previews.", severity="error", effect="No PNG previews.", mitigation="Run export first.", where="render.render_previews"))
        return result
    pages: list[Path] = []
    if fitz is not None:
        try:
            doc = fitz.open(str(pdf))
            for i in range(doc.page_count):
                page = doc[i]
                zoom = min(2.2, max(0.5, max_width / max(1.0, page.rect.width)))
                pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                target = out / f"slide-{i + 1:02d}.png"
                pix.save(str(target))
                pages.append(target)
            doc.close()
            result["renderer"] = "pymupdf"
        except Exception as exc:
            result["exceptions"].append(exception("PREVIEW_RENDER_FAILED", f"PyMuPDF preview render failed: {exc}", severity="warning", effect="Falling back to pdftoppm.", mitigation="", where="render.render_previews"))
            pages = []
    if not pages:
        pdftoppm = which_any(["pdftoppm"])
        if pdftoppm:
            prefix = out / "pg"
            run = run_cmd([pdftoppm, "-png", "-scale-to-x", str(max_width), "-scale-to-y", "-1", str(pdf), str(prefix)], timeout=240)
            if run.get("ok"):
                raw = sorted(out.glob("pg-*.png"))
                for i, f in enumerate(raw, start=1):
                    target = out / f"slide-{i:02d}.png"
                    f.replace(target)
                    pages.append(target)
                result["renderer"] = "pdftoppm"
            else:
                result["exceptions"].append(exception("PREVIEW_PDFTOPPM_FAILED", f"pdftoppm failed (exit {run.get('returncode')}).", severity="warning", effect="No PNG previews.", mitigation="Install poppler-utils.", where="render.render_previews"))
        else:
            result["exceptions"].append(exception("PREVIEW_TOOL_MISSING", "Neither PyMuPDF nor pdftoppm is available for previews.", severity="warning", effect="No PNG previews.", mitigation="Install poppler-utils or PyMuPDF.", where="render.render_previews"))
    if not pages:
        return result
    result["slides"] = [str(p) for p in pages]
    result["count"] = len(pages)
    result["ok"] = True
    result["engine"] = f"{result['renderer']} → PNG @ ≤{max_width}px wide"
    # montage
    try:
        from PIL import Image, ImageDraw, ImageOps

        images = [Image.open(p).convert("RGB") for p in pages]
        thumb_w = 420
        thumb_h = int(round(thumb_w * images[0].height / images[0].width))
        gutter = 18
        label_h = 26
        cols = max(1, columns)
        rows = math.ceil(len(images) / cols)
        canvas = Image.new("RGB", (cols * thumb_w + (cols + 1) * gutter, rows * (thumb_h + label_h) + (rows + 1) * gutter), "white")
        draw = ImageDraw.Draw(canvas)
        for idx, img in enumerate(images):
            fitted = ImageOps.contain(img, (thumb_w, thumb_h))
            x = gutter + (idx % cols) * (thumb_w + gutter)
            y = gutter + (idx // cols) * (thumb_h + label_h + gutter)
            canvas.paste(fitted, (x, y))
            draw.text((x + 2, y + thumb_h + 5), f"Slide {idx + 1}", fill=(60, 60, 60))
        montage = out / "montage.png"
        canvas.save(montage)
        result["montage"] = str(montage)
    except Exception as exc:
        result["exceptions"].append(exception("MONTAGE_FAILED", f"Montage not created: {exc}", severity="info", effect="No montage preview; per-slide PNGs still available.", mitigation="", where="render.render_previews"))
    return result


def _fitz_inspect(pdf: Path) -> dict[str, Any]:
    doc = fitz.open(str(pdf))
    pages: list[dict[str, Any]] = []
    all_fonts: set[str] = set()
    for i in range(doc.page_count):
        page = doc[i]
        text = page.get_text("text") or ""
        blocks: list[dict[str, Any]] = []
        try:
            for b in page.get_text("blocks"):
                if b[6] != 0:
                    continue
                t = norm_text(b[4])
                if not t:
                    continue
                blocks.append({"bbox": [round(float(v), 1) for v in b[:4]], "text": t})
        except Exception:
            pass
        fonts: list[str] = []
        try:
            for f in page.get_fonts(full=True):
                name = _strip_subset(f[3] or f[4] or "")
                if name and name not in fonts:
                    fonts.append(name)
                if name:
                    all_fonts.add(name)
        except Exception:
            pass
        image_count = 0
        try:
            image_count = len(page.get_images(full=True))
        except Exception:
            pass
        drawing_count = 0
        try:
            drawing_count = len(page.get_drawings())
        except Exception:
            pass
        pages.append(
            {
                "page": i + 1,
                "width_pt": round(float(page.rect.width), 2),
                "height_pt": round(float(page.rect.height), 2),
                "text": text,
                "text_chars": len(text),
                "blocks": blocks,
                "fonts": sorted(fonts),
                "image_count": image_count,
                "drawing_count": drawing_count,
            }
        )
    meta = {}
    try:
        meta = {k: v for k, v in (doc.metadata or {}).items() if v}
    except Exception:
        pass
    doc.close()
    return {"engine": "pymupdf", "page_count": len(pages), "pages": pages, "fonts": sorted(all_fonts), "metadata": meta}


def _poppler_inspect(pdf: Path) -> dict[str, Any]:
    pdftotext = which_any(["pdftotext"])
    if not pdftotext:
        return {"engine": "none", "page_count": 0, "pages": [], "fonts": [], "metadata": {}, "error": "no pdf inspection tool (PyMuPDF/pdftotext) available"}
    run = run_cmd([pdftotext, "-layout", str(pdf), "-"], timeout=120)
    text = run.get("stdout", "") if run.get("ok") else ""
    page_texts = text.split("\f")
    if page_texts and not page_texts[-1].strip():
        page_texts = page_texts[:-1]
    pages = [{"page": i + 1, "width_pt": None, "height_pt": None, "text": t, "text_chars": len(t), "blocks": [], "fonts": [], "image_count": None, "drawing_count": None} for i, t in enumerate(page_texts)]
    fonts: list[str] = []
    pdffonts = which_any(["pdffonts"])
    if pdffonts:
        fr = run_cmd([pdffonts, str(pdf)], timeout=60)
        if fr.get("ok"):
            for line in fr.get("stdout", "").splitlines()[2:]:
                parts = line.split()
                if len(parts) >= 3:
                    name = _strip_subset(parts[0])
                    if name and name not in fonts:
                        fonts.append(name)
    return {"engine": "poppler", "page_count": len(pages), "pages": pages, "fonts": fonts, "metadata": {}, "note": "page size and image counts unavailable without PyMuPDF"}


def inspect_pdf(pdf_path: str | Path) -> dict[str, Any]:
    pdf = Path(pdf_path)
    if not pdf.is_file():
        return {"ok": False, "engine": None, "page_count": 0, "pages": [], "fonts": [], "metadata": {}, "error": "pdf not found"}
    try:
        if fitz is not None:
            data = _fitz_inspect(pdf)
        else:
            data = _poppler_inspect(pdf)
        data["ok"] = True
        data["path"] = str(pdf)
        data["bytes"] = pdf.stat().st_size
        data["sha256"] = sha256_file(pdf)
        return data
    except Exception as exc:
        return {"ok": False, "engine": None, "page_count": 0, "pages": [], "fonts": [], "metadata": {}, "error": str(exc), "path": str(pdf)}


def adopt_pdf(pdf_source: str | Path, output_dir: str | Path, pptx_path: str | Path | None = None) -> dict[str, Any]:
    """Adopt an externally rendered PDF (e.g. produced by a runtime office-renderer tool).

    The file is copied to <out>/presentation.pdf and inspected exactly like a LibreOffice
    export; the report records ``engine: external:adopted`` and the source path so the
    provenance is explicit (the deck itself still comes from the PPTX build).
    """
    out = Path(output_dir)
    src = Path(pdf_source)
    pptx = Path(pptx_path) if pptx_path else out / "presentation.pptx"
    pdf_path = out / "presentation.pdf"
    result: dict[str, Any] = {
        "ok": False,
        "engine": "external:adopted",
        "adopted": True,
        "source": str(src),
        "pdf_path": str(pdf_path),
        "command": None,
        "exceptions": [],
    }
    if not src.is_file():
        result["exceptions"].append(
            exception(
                "ADOPT_PDF_MISSING",
                f"External PDF not found: {src}",
                severity="error",
                effect="No PDF export.",
                mitigation="Convert presentation.pptx with the runtime office tool, then pass the PDF path to `export --pdf-source`.",
                where="render.adopt_pdf",
            )
        )
        return result
    if not pptx.is_file():
        result["exceptions"].append(
            exception("EXPORT_PPTX_MISSING", "presentation.pptx not found; cannot adopt a PDF for it.", severity="error", effect="No PDF export.", mitigation="Run build first.", where="render.adopt_pdf")
        )
        return result
    try:
        pdf_path.parent.mkdir(parents=True, exist_ok=True)
        if src.resolve() != pdf_path.resolve():
            shutil.copy2(src, pdf_path)
    except Exception as exc:
        result["exceptions"].append(
            exception("ADOPT_PDF_FAILED", f"Could not copy external PDF: {exc}", severity="error", effect="No PDF export.", mitigation="Check permissions and retry.", where="render.adopt_pdf")
        )
        return result
    result.update({"ok": True, "bytes": pdf_path.stat().st_size, "sha256": sha256_file(pdf_path)})
    return result


def export_and_render(
    pptx_path: str | Path,
    output_dir: str | Path,
    work_dir: str | Path,
    pdf_source: str | Path | None = None,
) -> dict[str, Any]:
    """Convenience wrapper: export PDF + previews + inspect, writing work/render_report.json.

    With ``pdf_source`` an externally rendered PDF is adopted instead of running LibreOffice.
    """
    from .core import write_json

    out = Path(output_dir)
    work = Path(work_dir)
    pptx = Path(pptx_path)
    pdf_path = out / "presentation.pdf"
    report: dict[str, Any] = {"schema": "render-report/v1", "generated_at": now_iso(), "pptx": str(pptx), "pptx_sha256": sha256_file(pptx), "exceptions": []}
    if pdf_source:
        export = adopt_pdf(pdf_source, out, pptx)
    else:
        export = export_pdf(pptx, pdf_path, work)
    report["export"] = export
    report["exceptions"].extend(export.get("exceptions", []))
    if export.get("ok"):
        previews = render_previews(pdf_path, out / "preview")
        report["previews"] = previews
        report["exceptions"].extend(previews.get("exceptions", []))
        info = inspect_pdf(pdf_path)
        report["pdf"] = {
            "ok": info.get("ok"),
            "engine": info.get("engine"),
            "page_count": info.get("page_count"),
            "fonts": info.get("fonts"),
            "metadata": info.get("metadata"),
            "pages": [
                {
                    "page": p.get("page"),
                    "width_pt": p.get("width_pt"),
                    "height_pt": p.get("height_pt"),
                    "text": p.get("text"),
                    "text_chars": p.get("text_chars"),
                    "blocks": p.get("blocks"),
                    "fonts": p.get("fonts"),
                    "image_count": p.get("image_count"),
                    "drawing_count": p.get("drawing_count"),
                }
                for p in info.get("pages", [])
            ],
            "sha256": info.get("sha256"),
            "bytes": info.get("bytes"),
        }
    else:
        report["previews"] = {"ok": False, "slides": [], "count": 0, "montage": None}
        report["pdf"] = {"ok": False, "page_count": 0, "pages": [], "fonts": []}
    write_json(work / "render_report.json", report)
    return report
