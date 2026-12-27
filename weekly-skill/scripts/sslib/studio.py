"""Studio renderer for new build-mode decks.

High-level, source-grounded slide compositions using native PowerPoint shapes.
The deck plan remains the source of truth; this module only controls presentation.
"""
from __future__ import annotations

import re
import math
from pathlib import Path
from typing import Any

from .core import norm_text, text_units
from .plan import claim_visible, effective_bullets
from . import deck as d

if d.Presentation is not None:
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Emu, Inches, Pt


SECTION_ZH = {
    "gap": "研究问题", "question": "研究问题", "background": "研究问题", "objective": "研究问题",
    "method": "方法机制", "figure": "方法机制", "result": "实验证据", "table": "实验证据",
    "comparison": "讨论与边界", "discussion": "讨论与边界", "limitation": "讨论与边界",
    "conclusion": "结论与讨论", "content": "研究进展", "references": "参考文献", "agenda": "汇报主线",
}


def _palette(profile: dict[str, Any]) -> dict[str, str]:
    navy = d._theme_color(profile, "dk2", "1F497D")
    blue = d._theme_color(profile, "accent1", "4F81BD")
    red = d._theme_color(profile, "accent2", "C0504D")
    green = d._theme_color(profile, "accent3", "9BBB59")
    purple = d._theme_color(profile, "accent4", "8064A2")
    cyan = d._theme_color(profile, "accent5", "4BACC6")
    orange = d._theme_color(profile, "accent6", "F79646")
    return {
        "navy": navy, "blue": blue, "red": red, "green": green, "purple": purple,
        "cyan": cyan, "orange": orange, "ink": "172B3A", "muted": "5E6C76",
        "white": "FFFFFF", "paper": "F5F7FA", "grid": "D8E2EA", "light": "FAFBFC",
        "pale_blue": d._blend_hex("FFFFFF", blue, 0.10),
        "pale_cyan": d._blend_hex("FFFFFF", cyan, 0.10),
        "pale_green": d._blend_hex("FFFFFF", green, 0.10),
        "pale_orange": d._blend_hex("FFFFFF", orange, 0.12),
        "pale_red": d._blend_hex("FFFFFF", red, 0.09),
        "cream": d._theme_color(profile, "lt2", "EEECE1"),
    }


def _shape(slide, rect, fill: str, line: str | None = None, rounded: bool = True, name: str = "STUDIO_SHAPE"):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(kind, *[Emu(int(v)) for v in rect])
    shp.fill.solid()
    shp.fill.fore_color.rgb = RGBColor.from_string(fill)
    if line:
        shp.line.color.rgb = RGBColor.from_string(line)
        shp.line.width = Pt(0.8)
    else:
        shp.line.fill.background()
    d._set_name(shp, name)
    return shp


def _line(slide, x1, y1, x2, y2, color: str, width: float = 1.0):
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Emu(int(x1)), Emu(int(y1)), Emu(int(x2)), Emu(int(y2)))
    ln.line.color.rgb = RGBColor.from_string(color)
    ln.line.width = Pt(width)
    return ln


def build_studio_slide(slide, entry, plan, profile, layout_info, figure_index, units_by_id, page_no, page_total, events):
    """Compose one slide and return the legacy event envelope expected by finalize."""
    W, H = int(plan["_studio_slide_width"]), int(plan["_studio_slide_height"])
    c = _palette(profile)
    font_scale = max(0.78, min(1.0, (W / H) / (16 / 9)))
    font = "Microsoft YaHei"
    counters = {"shape": 0}

    def R(x, y, w, h):
        return [int(x / 13.333 * W), int(y / 7.5 * H), int(w / 13.333 * W), int(h / 7.5 * H)]

    def unique(prefix):
        counters["shape"] += 1
        return f"{prefix}_{counters['shape']:02d}"

    def text(x, y, w, h, value, size=15, color="ink", bold=False, align="left", anchor="top", name="TEXT", min_size=9.0, line_spacing=1.05):
        value = norm_text(value)
        if not value:
            return None
        width_pt = max(30.0, R(x, y, w, h)[2] / d.EMU_PER_PT - 10)
        height_pt = max(12.0, R(x, y, w, h)[3] / d.EMU_PER_PT - 5)
        actual = float(size * font_scale)
        while actual > min_size:
            lines = max(1, d.estimate_lines(value, width_pt, actual))
            if lines * actual * 1.16 <= height_pt:
                break
            actual -= 0.5
        paragraphs = [{"text": part, "size": actual, "bold": bold, "color": c.get(color, color), "align": align, "font": font if re.search(r"[\u3400-\u9fff]", value) else (d._theme_font(profile) or "Calibri"), "line_spacing": line_spacing, "space_after": 0} for part in value.split("\n")]
        return d._add_textbox(slide, R(x, y, w, h), unique(name), paragraphs, anchor=anchor, margins_in=(0.02, 0.01, 0.02, 0.01))

    def rect(x, y, w, h, fill="white", line=None, rounded=True, name="PANEL"):
        return _shape(slide, R(x, y, w, h), c.get(fill, fill), c.get(line, line) if line else None, rounded, unique(name))

    def connector(x1, y1, x2, y2, color="grid", width=1.0):
        a, b = R(x1, y1, 0, 0)[:2], R(x2, y2, 0, 0)[:2]
        return _line(slide, a[0], a[1], b[0], b[1], c.get(color, color), width)

    def circle(x, y, diameter, fill="blue", name="NODE"):
        shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, *R(x, y, diameter, diameter))
        shp.fill.solid(); shp.fill.fore_color.rgb = RGBColor.from_string(c.get(fill, fill)); shp.line.fill.background()
        d._set_name(shp, unique(name))
        return shp

    def card(x, y, w, h, title, body="", accent="blue", fill="white", title_size=15, body_size=12.5, index=None):
        rect(x, y, w, h, fill, "grid", True, "CARD")
        rect(x, y, 0.055, h, accent, None, False, "ACCENT")
        tx = x + 0.20
        if index is not None:
            rect(tx, y + 0.14, 0.40, 0.30, accent, None, True, "INDEX")
            text(tx, y + 0.15, 0.40, 0.25, str(index), 10, "white", True, "center", "middle", "INDEX_TEXT")
            tx += 0.52
        text(tx, y + 0.13, w - (tx - x) - 0.16, 0.38, title, title_size, accent, True, name="CARD_TITLE", min_size=10)
        if body:
            text(x + 0.20, y + 0.60, w - 0.36, h - 0.70, body, body_size, "ink", False, name="CARD_BODY", min_size=9.5, line_spacing=1.08, anchor="middle")

    def split_label(value):
        value = norm_text(value)
        m = re.match(r"^([^：:]{1,24})[：:]\s*(.+)$", value)
        return ((m.group(1) + ("：" if "：" in value else ":")), m.group(2)) if m else ("", value)

    def source_footer(dark=False):
        color = "white" if dark else "muted"
        source = norm_text(entry.get("source_anchor") or "")
        if source:
            text(0.58, 7.08, 11.6, 0.27, "来源｜" + source.replace("\n", " "), 8.2, color, name="SOURCE", min_size=7.5)
        text(12.15, 7.06, 0.62, 0.24, f"{page_no:02d} / {page_total:02d}", 9, "cyan" if dark else "blue", True, "right", name="PAGE_NUMBER")

    def base_slide():
        slide.background.fill.solid(); slide.background.fill.fore_color.rgb = RGBColor.from_string(c["paper"])
        rect(0, 0, 13.333, 0.07, "blue", None, False, "TOP_RULE")
        role = entry.get("role") or "content"
        section = SECTION_ZH.get(role, "研究进展") if str(plan.get("language", "zh")).startswith("zh") else role.replace("_", " ").upper()
        text(0.56, 0.22, 4.8, 0.24, section, 10, "blue", True, name="SECTION")
        title_size = 25 if len(norm_text(entry.get("title"))) < 38 else 22
        text(0.56, 0.52, 12.2, 0.60, entry.get("title") or "", title_size, "navy", True, anchor="middle", name="TITLE_STUDIO", min_size=17)
        has_claim = claim_visible(entry, plan)
        if has_claim:
            text(0.58, 1.12, 12.0, 0.32, entry.get("claim") or "", 12.3, "muted", name="CLAIM_STUDIO", min_size=10.5)
        connector(0.56, 1.48, 12.78, 1.48, "grid", 0.8)
        source_footer()
        return 1.67

    def callout_band(y, value=None, dark=True, h=0.62):
        co = value or ((entry.get("callout") or {}).get("text") if isinstance(entry.get("callout"), dict) else entry.get("callout"))
        if not co:
            return y
        rect(0.58, y, 12.18, h, "navy" if dark else "cream", None, True, "CALLOUT")
        text(0.82, y + 0.10, 11.70, h - 0.18, co, 16 if len(norm_text(co)) < 65 else 13.5, "white" if dark else "navy", True, "center", "middle", "CALLOUT_TEXT", min_size=11)
        return y + h

    def add_native_table(x, y, w, h, rows, caption="", highlight_values=None):
        if not rows:
            return
        rows = [[norm_text(cell) for cell in row] for row in rows]
        nr, nc = len(rows), max(len(row) for row in rows)
        cap_h = 0.34 if caption else 0.0
        if caption:
            text(x, y, w, cap_h, caption, 9.2, "muted", name="CAPTION_TABLE", min_size=8)
        top = y + cap_h
        shape = slide.shapes.add_table(nr, nc, *R(x, top, w, h - cap_h))
        d._set_name(shape, "TABLE_" + norm_text((entry.get("table") or {}).get("id") or "INLINE")[:24])
        tbl = shape.table
        tbl.first_row = True
        row_h = int(R(x, top, w, h - cap_h)[3] / nr)
        widths = [0.30] + [(0.70 / max(1, nc - 1))] * (nc - 1) if nc > 1 else [1.0]
        if nc >= 5:
            widths = [0.18] + [(0.82 / (nc - 1))] * (nc - 1)
        for j in range(nc):
            tbl.columns[j].width = Emu(int(R(x, top, w, h)[2] * widths[j]))
        max_units = max((text_units(cell) for row in rows for cell in row), default=1)
        size = max(9.5, min(14.5, 17.0 - nr * 0.45 - max(0, max_units - 18) * 0.10)) * font_scale
        for i, row in enumerate(rows):
            tbl.rows[i].height = Emu(row_h)
            row_text = " ".join(row)
            highlight = bool(highlight_values and any(v and v in row_text for v in highlight_values))
            for j in range(nc):
                cell = tbl.cell(i, j)
                cell.text = row[j] if j < len(row) else ""
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.margin_left = cell.margin_right = Inches(0.035)
                cell.margin_top = cell.margin_bottom = Inches(0.015)
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string(c["navy"] if i == 0 else (c["pale_orange"] if highlight else (c["white"] if i % 2 else c["pale_blue"])))
                for p in cell.text_frame.paragraphs:
                    p.alignment = PP_ALIGN.CENTER if j else PP_ALIGN.LEFT
                    for run in p.runs:
                        run.font.name = font if re.search(r"[\u3400-\u9fff]", cell.text) else (d._theme_font(profile) or "Calibri"); run.font.size = Pt(size); run.font.bold = i == 0 or highlight
                        run.font.color.rgb = RGBColor.from_string(c["white"] if i == 0 else c["ink"])
        return shape

    def table_rows():
        cfg = entry.get("table")
        if not isinstance(cfg, dict):
            return [], ""
        rows, meta, info = d._resolve_data_table(cfg, figure_index)
        if info.get("truncated"):
            warning = f"Table shows the first {len(rows) - 1 if rows else 0} of {info.get('total_rows')} data rows; disclose the selection or split the table."
            slide_events["warnings"].append(warning)
            events.append({"kind": "table_truncated", "slide": page_no, "table": cfg.get("id") or "inline", "total_rows": info.get("total_rows")})
        caption = d._caption_with_source(cfg.get("caption") or "", cfg.get("source_note") or "")
        return rows, caption

    def figure_asset():
        cfg = entry.get("figure")
        if not isinstance(cfg, dict) or not cfg.get("id"):
            return None
        finfo = next((f for f in figure_index.get("figures", []) if f.get("id") == cfg.get("id")), None)
        if not finfo or not finfo.get("file") or not Path(finfo["file"]).is_file():
            warning = f"Figure {cfg.get('id')} is missing or has no readable extracted file; it was not placed. Replace the reference or supply source-backed content."
            slide_events["warnings"].append(warning)
            events.append({"kind": "figure_missing", "slide": page_no, "figure": cfg.get("id"), "reason": "missing_asset"})
            return None
        reason = d._blank_figure_reason(finfo["file"])
        if reason:
            warning = f"Figure {cfg['id']} is blank/near-blank ({reason}); it was not placed. Replace it with source-backed text/table or a verified figure."
            slide_events["warnings"].append(warning)
            events.append({"kind": "figure_blank", "slide": page_no, "figure": cfg.get("id"), "reason": reason})
            return None
        return cfg, finfo

    def add_figure(x, y, w, h):
        asset = figure_asset()
        if not asset:
            return False
        cfg, finfo = asset
        rect(x, y, w, h, "white", "grid", True, "FIGURE_PANEL")
        caption = d._caption_with_source(cfg.get("caption") or finfo.get("caption") or "", cfg.get("source_note") or (f"p.{finfo.get('page')}" if finfo.get("page") else ""))
        cap_h = 0.42 if caption else 0.10
        px, py, _, _ = R(x + 0.16, y + 0.12, w - 0.32, h - cap_h - 0.20)
        pw, ph = R(0, 0, w - 0.32, h - cap_h - 0.20)[2:]
        iw, ih = d._figure_dims(finfo)
        if iw <= 0 or ih <= 0:
            iw, ih = 1, 1
        scale = min(pw / iw, ph / ih)
        dw, dh = int(iw * scale), int(ih * scale)
        left, top = px + (pw - dw) // 2, py + (ph - dh) // 2
        pic = slide.shapes.add_picture(str(finfo["file"]), Emu(left), Emu(top), width=Emu(dw), height=Emu(dh))
        d._set_name(pic, "FIGURE_" + str(cfg.get("id")))
        if caption:
            text(x + 0.14, y + h - cap_h + 0.03, w - 0.28, cap_h - 0.05, caption, 8.5, "muted", align="center", name="CAPTION_FIGURE", min_size=7.5)
        return True

    def metric_panel(x, y, w, h, value, label, detail=""):
        rect(x, y, w, h, "navy", None, True, "METRIC_PANEL")
        text(x + 0.18, y + 0.20, w - 0.36, 0.52, value, 29, "white", True, "center", "middle", "METRIC_VALUE", min_size=21)
        text(x + 0.18, y + 0.79, w - 0.36, 0.34, label, 11, "cyan", True, "center", name="METRIC_LABEL", min_size=9)
        if detail:
            text(x + 0.20, y + 1.18, w - 0.40, min(h - 1.30, 1.20 if h > 4.0 else 0.65), detail, 10.5, "white", False, "center", name="METRIC_DETAIL", min_size=8.5)

    def numeric_chart(rows):
        cfg = entry.get("chart") if isinstance(entry.get("chart"), dict) else {}
        if not rows or len(rows) < 4 or len(rows) > 9:
            return None
        data = rows[1:]
        nc = max(len(r) for r in rows)
        numeric_cols = []
        for j in range(nc):
            vals = []
            for row in data:
                cell = norm_text(row[j] if j < len(row) else "").replace(",", "")
                m = re.fullmatch(r"(-?\d+(?:\.\d+)?)\s*(%|pp)?", cell, re.I)
                vals.append(float(m.group(1)) if m else None)
            if sum(v is not None for v in vals) >= max(2, int(len(data) * 0.75)):
                numeric_cols.append((j, vals))
        if not numeric_cols:
            return None
        if cfg:
            try:
                value_col = int(cfg.get("value_column", numeric_cols[0][0]))
                label_col = int(cfg.get("label_column", 0))
            except (TypeError, ValueError):
                return None
            found = next((item for item in numeric_cols if item[0] == value_col), None)
            if not found or not (0 <= label_col < nc):
                return None
            value_col, values = found
        elif len(numeric_cols) == 1 and role in {"result", "table"}:
            value_col, values = numeric_cols[0]
            label_col = next((j for j in range(nc) if j != value_col and all(not re.fullmatch(r"-?[\d.,]+%?", norm_text(r[j] if j < len(r) else "")) for r in data)), 0)
        else:
            return None
        if any(v is None or v < 0 or not math.isfinite(v) for v in values):
            return None
        if not cfg and all(float(v).is_integer() and 1900 <= v <= 2100 for v in values):
            return None
        suffixes = set()
        for row in data:
            cell = norm_text(row[value_col] if value_col < len(row) else "").replace(",", "")
            match = re.fullmatch(r"(-?\d+(?:\.\d+)?)\s*(%|pp)?", cell, re.I)
            if match:
                suffixes.add((match.group(2) or "").lower())
        if len(suffixes) > 1:
            return None
        labels = [norm_text(r[label_col] if label_col < len(r) else "") for r in data]
        raw_values = [norm_text(r[value_col] if value_col < len(r) else "") for r in data]
        data_max = max(values) or 1.0
        axis_max = data_max
        try:
            requested_max = float(cfg.get("axis_max")) if cfg.get("axis_max") is not None else None
        except (TypeError, ValueError):
            requested_max = None
        if requested_max is not None and math.isfinite(requested_max) and requested_max >= max(values) and requested_max > 0:
            axis_max = requested_max
        elif max(values) > 0:
            magnitude = 1.0
            while data_max / magnitude > 10:
                magnitude *= 10.0
            while data_max / magnitude < 1:
                magnitude /= 10.0
            scaled = data_max / magnitude
            axis_max = next((step * magnitude for step in (1, 1.5, 2, 2.5, 3, 4, 5, 7.5, 10) if scaled <= step + 1e-12), data_max)
        return {"labels": labels, "values": values, "raw": raw_values, "max": axis_max, "data_max": max(values), "label_column": label_col, "value_column": value_col}

    def add_bar_chart(x, y, w, h, chart):
        rows = list(zip(chart["labels"], chart["values"], chart["raw"]))
        best = max(v for _, v, _ in rows)
        label_w = min(2.35, w * 0.30)
        value_w = 0.72
        bar_w = w - label_w - value_w - 0.35
        plot_h = h - 0.42
        row_h = plot_h / len(rows)
        for i, (label, value, raw) in enumerate(rows):
            yy = y + i * row_h
            text(x, yy + 0.03, label_w - 0.08, row_h - 0.06, label, 10.5, "ink", value == best, anchor="middle", name="CHART_LABEL", min_size=8.5)
            rect(x + label_w, yy + row_h * 0.29, bar_w, row_h * 0.32, "grid", None, False, "CHART_TRACK")
            if value > 0:
                width = max(0.03, bar_w * value / chart["max"])
                rect(x + label_w, yy + row_h * 0.29, width, row_h * 0.32, "orange" if value == best else "blue", None, False, "CHART_BAR")
            text(x + label_w + bar_w + 0.08, yy + 0.03, value_w, row_h - 0.06, raw, 10.5, "navy", value == best, "right", "middle", "CHART_VALUE", min_size=8.5)
        axis_y = y + plot_h + 0.08
        connector(x + label_w, axis_y, x + label_w + bar_w, axis_y, "muted", 0.7)
        def tick(v):
            return str(int(round(v))) if abs(v - round(v)) < 1e-9 else f"{v:.2f}".rstrip("0").rstrip(".")
        for fraction, align in ((0.0, "left"), (0.5, "center"), (1.0, "right")):
            tx = x + label_w + bar_w * fraction
            text(tx - (0 if fraction == 0 else 0.50 if fraction == 0.5 else 0.70), axis_y + 0.07, 0.70, 0.20, tick(chart["max"] * fraction), 8.2, "muted", align=align, name="CHART_AXIS", min_size=7.5)

    slide_events = {"index": page_no, "role": entry.get("role"), "fields": [], "warnings": [], "autofit": []}
    role = entry.get("role") or "content"

    if role == "cover":
        slide.background.fill.solid(); slide.background.fill.fore_color.rgb = RGBColor.from_string(c["navy"])
        rect(0, 0, 0.10, 7.5, "cyan", None, False, "COVER_RULE")
        text(0.72, 0.55, 5.8, 0.28, "PAPER READING  /  RESEARCH BRIEF", 10.5, "cyan", True, name="COVER_KICKER")
        text(0.72, 1.15, 7.55, 0.90, entry.get("title") or plan.get("title") or "", 30, "white", True, name="TITLE_STUDIO", min_size=23)
        text(0.74, 2.15, 7.25, 0.90, entry.get("subtitle") or plan.get("subtitle") or "", 22, "white", True, name="COVER_SUBTITLE", min_size=16)
        story = plan.get("story") or {}
        question = norm_text(story.get("question"))
        if question:
            rect(0.74, 3.30, 7.15, 0.98, "blue", None, True, "COVER_QUESTION")
            text(0.98, 3.48, 1.0, 0.25, "核心问题", 11, "orange", True, name="COVER_QUESTION_LABEL")
            text(2.02, 3.42, 5.55, 0.55, question, 14.5, "white", True, anchor="middle", name="COVER_QUESTION_TEXT", min_size=11)
        meta = list(entry.get("meta_lines") or (plan.get("cover") or {}).get("meta_lines") or [])
        cover_metrics = [m for m in (entry.get("metrics") or []) if isinstance(m, dict) and norm_text(m.get("value"))]
        if cover_metrics:
            count = len(cover_metrics); gap = 0.16; mw = (7.15 - gap * (count - 1)) / count
            for i, metric in enumerate(cover_metrics):
                mx = 0.74 + i * (mw + gap)
                rect(mx, 4.62, mw, 1.02, "white", None, True, "COVER_METRIC")
                text(mx + 0.12, 4.76, mw - 0.24, 0.38, metric.get("value"), 19, "navy", True, "center", name="METRIC_VALUE", min_size=14)
                text(mx + 0.12, 5.22, mw - 0.24, 0.28, metric.get("label"), 8.8, "muted", False, "center", name="METRIC_LABEL", min_size=7.5)
        for i, line in enumerate(meta[:3]):
            text(0.76, (5.94 if cover_metrics else 4.70) + i * 0.34, 7.0, 0.28, line, 11.5, "white", name="COVER_META")
        # Generic visual argument map, derived only from the story contract.
        nodes = [("问题", "研究缺口与待答问题", "cyan"), ("方法", "主线与关键机制", "blue"), ("证据", "结果、对比与边界", "orange")]
        for i, (lab, desc, col) in enumerate(nodes):
            yy = 1.35 + i * 1.45
            circle(8.65, yy, 0.48, col, "COVER_NODE")
            text(9.38, yy - 0.01, 2.95, 0.30, f"0{i+1}  {lab}", 13, col, True, name="COVER_NODE_TITLE")
            text(9.38, yy + 0.39, 2.95, 0.55, desc, 10.5, "white", name="COVER_NODE_BODY", min_size=8.5)
            if i < 2:
                connector(8.89, yy + 0.50, 8.89, yy + 1.40, "cyan", 1.2)
        evidence = list(story.get("key_evidence") or [])[:4]
        if evidence:
            text(8.65, 5.86, 3.6, 0.28, "关键证据｜" + " · ".join(str(x) for x in evidence), 9.5, "cyan", name="COVER_EVIDENCE", min_size=8)
        source_footer(dark=True)
        slide_events["fields"].extend(["title", "subtitle", "cover_story"])
    elif role in {"closing", "section"}:
        slide.background.fill.solid(); slide.background.fill.fore_color.rgb = RGBColor.from_string(c["navy"])
        rect(0, 0, 13.333, 0.10, "orange", None, False, "SECTION_RULE")
        text(0.75, 0.72, 4.5, 0.30, "SECTION" if role == "section" else "DISCUSSION", 11, "cyan", True, name="SECTION_KICKER")
        text(0.75, 2.15, 11.85, 1.05, entry.get("title") or "", 31, "white", True, anchor="middle", name="TITLE_STUDIO", min_size=23)
        if entry.get("subtitle"):
            text(0.78, 3.48, 11.75, 0.65, entry.get("subtitle"), 17, "cyan", anchor="middle", name="SECTION_SUBTITLE", min_size=13)
        connector(0.78, 4.55, 6.10, 4.55, "cyan", 1.8)
        source_footer(dark=True)
        slide_events["fields"].extend(["title", "section_page"])
    else:
        top = base_slide()
        bullets = [b for b in effective_bullets(entry) if norm_text(b.get("text"))]
        cards = [x for x in (entry.get("cards") or []) if isinstance(x, dict) and norm_text(x.get("title") or x.get("text"))]
        metrics = [x for x in (entry.get("metrics") or []) if isinstance(x, dict) and norm_text(x.get("value"))]
        rows, caption = table_rows()
        fig_cfg = entry.get("figure") if isinstance(entry.get("figure"), dict) else None

        if metrics:
            count = len(metrics); gap = 0.18; w = (12.18 - gap * (count - 1)) / count
            for i, metric in enumerate(metrics):
                x = 0.58 + i * (w + gap)
                rect(x, top, w, 0.92, "white", "grid", True, "METRIC_CARD")
                text(x + 0.14, top + 0.10, w - 0.28, 0.38, metric.get("value"), 21, "navy", True, "center", name="METRIC_VALUE")
                text(x + 0.14, top + 0.54, w - 0.28, 0.24, metric.get("label"), 9.5, "muted", False, "center", name="METRIC_LABEL")
            top += 1.10
            slide_events["fields"].append("metrics")

        fig_h = ((4.20 if entry.get("callout") else 5.12) if top < 2.0 else (3.10 if entry.get("callout") else 4.15))
        if fig_cfg and add_figure(0.58, top, 5.20, fig_h):
            right_x, right_w = 6.05, 6.70
            items = bullets + cards
            if items:
                n = len(items); available = fig_h - 0.23
                hh = min(1.35, (available - 0.16 * (n - 1)) / max(1, n))
                for i, item in enumerate(items):
                    if isinstance(item, dict) and item.get("title"):
                        ttl, body = item.get("title"), item.get("text") or item.get("body") or ""
                    else:
                        ttl, body = split_label(item.get("text") if isinstance(item, dict) else str(item))
                    card(right_x, top + i * (hh + 0.16), right_w, hh, ttl or f"要点 {i+1}", body, ["blue", "cyan", "green", "orange"][i % 4], "white", 14, 11.5, i + 1)
            if entry.get("callout"):
                callout_band(6.10, h=0.58)
            slide_events["fields"].append("figure")
        elif rows:
            chart = numeric_chart(rows)
            chart_cfg = entry.get("chart") if isinstance(entry.get("chart"), dict) else {}
            if chart:
                best_raw = chart["raw"][chart["values"].index(max(chart["values"]))]
                metric_detail = "原表数值；条形从零开始按统一线性刻度绘制"
                panel_h = 4.30 if top < 2.0 else 3.30
                metric_panel(0.58, top, 3.25, panel_h, best_raw, chart_cfg.get("metric_label") or "本页最高报告值", metric_detail)
                co = (entry.get("callout") or {}).get("text") if isinstance(entry.get("callout"), dict) else None
                if co:
                    divider_y = top + (2.62 if top < 2.0 else 2.05)
                    connector(0.86, divider_y, 3.55, divider_y, "blue", 1.0)
                    text(0.84, divider_y + 0.18, 2.73, 0.90, co, 13, "white", True, "center", "middle", "CALLOUT_TEXT", min_size=10.5)
                header_line = " / ".join(norm_text(rows[0][j]) for j in (chart["label_column"], chart["value_column"]) if j < len(rows[0]))
                text(4.22, top, 8.50, 0.40, (caption + "｜" if caption else "") + header_line, 9.3, "muted", name="CAPTION_TABLE", min_size=8)
                add_bar_chart(4.22, top + 0.58, 8.50, 3.62 if top < 2.0 else 2.62, chart)
                events.append({"kind": "chart_rendered", "slide": page_no, "label_column": chart["label_column"], "value_column": chart["value_column"], "row_count": len(chart["labels"])})
                slide_events["fields"].extend(["table", "native_bar_chart"])
            else:
                side_items = bullets + cards
                if side_items:
                    add_native_table(0.58, top, 8.25, 4.20, rows, caption)
                    n = len(side_items); hh = min(1.25, 4.20 / n - 0.12)
                    for i, item in enumerate(side_items):
                        if isinstance(item, dict) and item.get("title"):
                            ttl, body = item.get("title"), item.get("text") or item.get("body") or ""
                        else:
                            ttl, body = split_label(item.get("text") if isinstance(item, dict) else str(item))
                        card(9.08, top + i * (hh + 0.16), 3.68, hh, ttl or f"读表 {i+1}", body, ["blue", "cyan", "orange"][i % 3], "white", 13.5, 11)
                else:
                    add_native_table(0.58, top, 12.18, 4.20, rows, caption)
                callout_band(6.08, h=0.60)
                slide_events["fields"].append("table")
        elif role == "conclusion":
            items = bullets + cards
            n = len(items)
            if n:
                gap = 0.30; w = (12.18 - gap * (n - 1)) / n
                for i, item in enumerate(items):
                    if isinstance(item, dict) and item.get("title"):
                        ttl, body = item.get("title"), item.get("text") or item.get("body") or ""
                    else:
                        ttl, body = split_label(item.get("text") if isinstance(item, dict) else str(item))
                    x = 0.58 + i * (w + gap)
                    card(x, top + 0.35, w, 2.10, ttl or f"结论 {i+1}", body, ["blue", "cyan", "green", "orange"][i % 4], "white", 15, 12.5, i + 1)
                    if i < n - 1:
                        text(x + w + 0.03, top + 1.15, 0.24, 0.35, "›", 25, "muted", True, "center", name="FLOW_ARROW")
            main_claim = norm_text((plan.get("story") or {}).get("main_claim"))
            if main_claim and main_claim != norm_text(entry.get("claim")):
                rect(0.58, top + 2.85, 12.18, 0.92, "pale_blue", None, True, "SYNTHESIS")
                text(0.82, top + 3.02, 11.70, 0.55, main_claim, 14, "navy", True, "center", "middle", "SYNTHESIS_TEXT", min_size=11)
            callout_band(6.08, h=0.62)
            slide_events["fields"].append("conclusion_cards")
        else:
            items = bullets if bullets else cards
            extra_cards = cards if bullets else []
            is_process = role == "method" and len(bullets) >= 2
            if items:
                n = min(4, len(items))
                if is_process:
                    gap = 0.28; w = (12.18 - gap * (n - 1)) / n
                    for i, item in enumerate(items[:n]):
                        if isinstance(item, dict) and item.get("title"):
                            ttl, body = item.get("title"), item.get("text") or item.get("body") or ""
                        else:
                            ttl, body = split_label(item.get("text") if isinstance(item, dict) else str(item))
                        x = 0.58 + i * (w + gap)
                        card(x, top + 0.35, w, 2.12, ttl or f"步骤 {i+1}", body, ["blue", "cyan", "green", "orange"][i], "white", 14.5, 12.2, i + 1)
                        if i < n - 1:
                            text(x + w + 0.02, top + 1.12, 0.24, 0.34, "›", 24, "muted", True, "center", name="FLOW_ARROW")
                    if entry.get("callout"):
                        callout_band(top + (2.65 if extra_cards else 3.45), h=0.76 if extra_cards else 0.90)
                    if extra_cards:
                        m = len(extra_cards); gap2 = 0.22; w2 = (12.18 - gap2 * (m - 1)) / m
                        for j, item in enumerate(extra_cards):
                            card(0.58 + j * (w2 + gap2), top + 3.62, w2, 1.10, item.get("title") or f"解释 {j+1}", item.get("text") or "", ["purple", "orange", "cyan"][j % 3], "white", 12.5, 10.5)
                    remaining = items[4:]
                    if remaining and not extra_cards:
                        card(0.58, top + 4.55, 12.18, 0.72, "补充", "；".join(norm_text(x.get("text")) for x in remaining), "purple", "white", 12, 10)
                else:
                    n = len(items)
                    ncols = 2 if n in {2, 4} else min(3, n)
                    nrows = (n + ncols - 1) // ncols
                    gap_x, gap_y = 0.22, 0.24
                    w = (12.18 - gap_x * (ncols - 1)) / ncols
                    hh = min(2.35, (3.95 - gap_y * (nrows - 1)) / nrows)
                    for i, item in enumerate(items):
                        if isinstance(item, dict) and item.get("title"):
                            ttl, body = item.get("title"), item.get("text") or item.get("body") or ""
                        else:
                            ttl, body = split_label(item.get("text") if isinstance(item, dict) else str(item))
                        row, col = divmod(i, ncols)
                        card(0.58 + col * (w + gap_x), top + 0.25 + row * (hh + gap_y), w, hh, ttl or f"要点 {i+1}", body, ["blue", "cyan", "green", "orange"][i % 4], "white", 15, 12.8, i + 1)
                    if entry.get("callout"):
                        callout_band(5.70 if nrows == 1 else 6.05, h=0.62)
            elif entry.get("callout"):
                callout_band(top + 0.65, h=1.05)
            slide_events["fields"].append("native_cards")

    notes = d._compose_notes(entry.get("speaker_notes") or "", entry, units_by_id)
    if notes:
        slide.notes_slide.notes_text_frame.text = notes
        slide_events["fields"].append("speaker_notes")
    d._delete_empty_placeholders(slide)
    return slide_events
