"""Deterministic PPTX builder (python-pptx).

Builds new decks on a template (inheriting its master/layouts/theme/footer
geometry) or edits/adapts a starting deck in place. Every new slide is composed
from the plan: claim-style title, optional visible claim, bullets, figure with
contain-fit and caption, native table, callout, footer/page number, and speaker
notes; evidence is kept in separate source-mapping artifacts.
"""
from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from .core import (
    compact_text,
    estimate_paragraph_height,
    estimate_lines,
    norm_text,
    now_iso,
    text_units,
    truncate,
)
from .evidence import index_units_by_id, locator_string
from .intake import profile_template, summarize_deck
from .plan import claim_visible, effective_bullets, notes_talk, normalise_plan, slide_evidence_ids, visible_texts

try:
    from PIL import Image, ImageStat
except Exception:  # pragma: no cover
    Image = None  # type: ignore
    ImageStat = None  # type: ignore

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
    from pptx.oxml.ns import qn
    from pptx.util import Emu, Inches, Pt
except Exception as exc:  # pragma: no cover
    Presentation = None  # type: ignore
    _PPTX_IMPORT_ERROR = str(exc)
else:
    _PPTX_IMPORT_ERROR = None

EMU_PER_INCH = 914400
EMU_PER_PT = 12700

COLOR_DARK = "1F2328"
COLOR_BODY = "222222"
COLOR_MUTED = "666666"
COLOR_CAPTION = "333333"
DEFAULT_FONT_SIZE = 18.0


class DeckBuildError(RuntimeError):
    pass


# ---------------------------------------------------------------------------
# Low-level helpers
# ---------------------------------------------------------------------------

def _require_pptx() -> None:
    if Presentation is None:
        raise DeckBuildError(f"python-pptx is not available: {_PPTX_IMPORT_ERROR}")


def _ph_type(shape) -> str:
    try:
        raw = str(shape.placeholder_format.type)
        return raw.split(" ")[0].split(".")[-1].upper()
    except Exception:
        return ""


def _shape_type_name(shape) -> str:
    try:
        return str(shape.shape_type).split(" ")[0].split(".")[-1]
    except Exception:
        return "UNKNOWN"


def _remove_shape(shape) -> None:
    el = shape._element
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def _set_name(shape, name: str) -> None:
    try:
        shape.name = name[:120]
    except Exception:
        pass


def _blend_hex(hex_a: str, hex_b: str, t: float) -> str:
    a = [int(hex_a[i : i + 2], 16) for i in (0, 2, 4)]
    b = [int(hex_b[i : i + 2], 16) for i in (0, 2, 4)]
    mixed = [int(round(a[i] * (1 - t) + b[i] * t)) for i in range(3)]
    return "".join(f"{v:02X}" for v in mixed)


def _theme_color(profile: dict[str, Any] | None, name: str, default: str) -> str:
    if not profile:
        return default
    colors = (profile.get("theme") or {}).get("colors") or {}
    value = colors.get(name)
    if value and re.fullmatch(r"[0-9A-Fa-f]{6}", str(value)):
        return str(value).upper()
    return default


def _theme_font(profile: dict[str, Any] | None, which: str = "minor") -> str | None:
    if not profile:
        return None
    fonts = (profile.get("theme") or {}).get("fonts") or {}
    return fonts.get(f"{which}_latin")


def _add_bullet_xml(paragraph, level: int, numbered: bool, bullet_char: str = "•") -> None:
    pPr = paragraph._p.get_or_add_pPr()
    marL = 285750 + level * 285750
    pPr.set("marL", str(marL))
    pPr.set("indent", "-285750")
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum", "a:buFont"):
        for node in pPr.findall(qn(tag)):
            pPr.remove(node)
    bu_font = pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"})
    pPr.append(bu_font)
    if numbered:
        bu = pPr.makeelement(qn("a:buAutoNum"), {"type": "arabicPeriod"})
    else:
        bu = pPr.makeelement(qn("a:buChar"), {"char": bullet_char if level == 0 else "–"})
    pPr.append(bu)


def _add_textbox(
    slide,
    rect: list[int] | tuple[int, int, int, int],
    name: str,
    paragraphs: list[dict[str, Any]],
    *,
    anchor: str = "top",
    margins_in: tuple[float, float, float, float] = (0.06, 0.04, 0.06, 0.04),
    angle: int | None = None,
):
    """Add a named text box.

    paragraphs: [{"text": str, "size": float, "bold": bool, "color": hex,
                  "align": "left|center|right", "level": int,
                  "bullet": None|"dot"|"number", "space_after": float,
                  "italic": bool, "font": str|None}]
    """
    left, top, width, height = [int(v) for v in rect]
    box = slide.shapes.add_textbox(Emu(left), Emu(top), Emu(max(1000, width)), Emu(max(1000, height)))
    _set_name(box, name)
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    tf.margin_left = Inches(margins_in[0])
    tf.margin_top = Inches(margins_in[1])
    tf.margin_right = Inches(margins_in[2])
    tf.margin_bottom = Inches(margins_in[3])
    first = True
    for spec in paragraphs:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        text = spec.get("text", "")
        align = spec.get("align", "left")
        p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
        p.space_after = Pt(spec.get("space_after", 4))
        if spec.get("line_spacing"):
            p.line_spacing = spec["line_spacing"]
        bullet = spec.get("bullet")
        level = int(spec.get("level", 0) or 0)
        if bullet:
            _add_bullet_xml(p, level, numbered=(bullet == "number"), bullet_char=spec.get("bullet_char", "•"))
        run = p.add_run()
        run.text = text
        run.font.size = Pt(spec.get("size", 16))
        run.font.bold = bool(spec.get("bold", False))
        run.font.italic = bool(spec.get("italic", False))
        color = spec.get("color") or COLOR_BODY
        if isinstance(color, str):
            run.font.color.rgb = RGBColor.from_string(color.replace("#", "").upper())
        if spec.get("font"):
            run.font.name = spec["font"]
    return box


def _fit_title_size(text: str, box_w_emu: float, box_h_emu: float, base_size: float) -> float:
    """Largest font size <= base_size whose wrapped title fits the title box (CJK-safe)."""
    width_pt = max(60.0, float(box_w_emu) / EMU_PER_PT - 16.0)
    height_pt = max(20.0, float(box_h_emu) / EMU_PER_PT - 8.0)
    size = float(base_size)
    while size > 15.0:
        lines = estimate_lines(text, width_pt, size)
        if lines * size * 1.2 * 1.05 <= height_pt:
            return round(size, 1)
        size -= 1.0
    return 15.0


def _set_title_text(slide, title: str, region: dict[str, Any], profile: dict[str, Any] | None, size_pt: float | None = None) -> Any:
    """Put title text in the title placeholder (preferred) or a new TITLE_ text box."""
    title = norm_text(title)
    for shape in slide.shapes:
        if _ph_type(shape) in {"TITLE", "CENTER_TITLE"}:
            tf = shape.text_frame
            tf.text = title
            try:
                tf.word_wrap = True
            except Exception:
                pass
            _set_name(shape, f"TITLE_{title[:24]}")
            try:
                base = float(size_pt) if size_pt else _base_title_size(profile or {}, {})
                fit = _fit_title_size(title, shape.width, shape.height, base)
                for p in tf.paragraphs:
                    p.font.size = Pt(fit)
            except Exception:
                pass
            return shape
    for shape in list(slide.shapes):
        if shape.name.startswith("TITLE_"):
            shape.text_frame.text = title
            return shape
    size = size_pt or 28.0
    box = _add_textbox(
        slide,
        region["title"],
        f"TITLE_{title[:24]}",
        [{"text": title, "size": size, "bold": True, "color": COLOR_DARK, "align": "left"}],
        anchor="middle",
    )
    return box


def _find_title_text(slide) -> str:
    for shape in slide.shapes:
        if _ph_type(shape) in {"TITLE", "CENTER_TITLE"} and getattr(shape, "has_text_frame", False):
            return norm_text(shape.text_frame.text)
    for shape in slide.shapes:
        if shape.name.startswith("TITLE_") and getattr(shape, "has_text_frame", False):
            return norm_text(shape.text_frame.text)
    return ""


def _delete_empty_placeholders(slide, keep=None) -> None:
    keep = list(keep or [])
    for shape in list(slide.placeholders):
        if any(shape is k for k in keep):
            continue
        if _ph_type(shape) in {"TITLE", "CENTER_TITLE", "SUBTITLE"}:
            if norm_text(getattr(shape, "text_frame", None).text if getattr(shape, "has_text_frame", False) else ""):
                continue
        if getattr(shape, "has_text_frame", False) and norm_text(shape.text_frame.text):
            continue
        try:
            _remove_shape(shape)
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Region / layout helpers
# ---------------------------------------------------------------------------

def _union_box(boxes: list[list[int]]) -> list[int]:
    x0 = min(b[0] for b in boxes)
    y0 = min(b[1] for b in boxes)
    x1 = max(b[0] + b[2] for b in boxes)
    y1 = max(b[1] + b[3] for b in boxes)
    return [x0, y0, x1 - x0, y1 - y0]


def _footer_defaults(profile: dict[str, Any] | None) -> dict[str, list[int] | None]:
    footer_box = None
    number_box = None
    date_box = None
    if profile:
        for layout in profile.get("layouts", []):
            if footer_box is None and layout.get("footer_box"):
                footer_box = layout["footer_box"]
            if number_box is None and layout.get("slide_number_box"):
                number_box = layout["slide_number_box"]
            if date_box is None and layout.get("date_box"):
                date_box = layout["date_box"]
    return {"footer": footer_box, "slide_number": number_box, "date": date_box}


def compute_regions(profile: dict[str, Any], layout_info: dict[str, Any]) -> dict[str, Any]:
    W = int(profile["slide_width_emu"])
    H = int(profile["slide_height_emu"])
    title_box = layout_info.get("title_box") or [int(0.06 * W), int(0.035 * H), int(0.88 * W), int(0.12 * H)]
    subtitle_box = layout_info.get("subtitle_box")
    footer_box = layout_info.get("footer_box")
    number_box = layout_info.get("slide_number_box")
    date_box = layout_info.get("date_box")
    if not (footer_box or number_box):
        defaults = _footer_defaults(profile)
        footer_box = footer_box or defaults["footer"]
        number_box = number_box or defaults["slide_number"]
        date_box = date_box or defaults["date"]
    foot_top = min([b[1] for b in (footer_box, number_box, date_box) if b], default=H - int(0.06 * H))
    body_boxes = [
        b for b in (layout_info.get("body_boxes") or [])
        if b and b[2] > int(0.12 * W) and b[3] > int(0.14 * H)
    ]
    content: list[int] | None = None
    if body_boxes:
        union = _union_box(body_boxes)
        bottom = min(union[1] + union[3], foot_top - int(0.015 * H))
        if bottom - union[1] > int(0.22 * H):
            content = [union[0], union[1], union[2], bottom - union[1]]
    if content is None:
        margin_x = int(0.055 * W)
        gap = int(0.02 * H)
        cy = title_box[1] + title_box[3] + gap
        ch = max(int(0.30 * H), foot_top - gap - cy)
        content = [margin_x, cy, W - 2 * margin_x, ch]
    return {
        "title": title_box,
        "subtitle": subtitle_box,
        "content": content,
        "footer": footer_box,
        "slide_number": number_box,
        "date": date_box,
        "has_footer": bool(layout_info.get("footer_box")),
        "has_slide_number": bool(layout_info.get("slide_number_box")),
        "W": W,
        "H": H,
    }


def _layout_by_name(profile: dict[str, Any], name_or_index: Any) -> dict[str, Any] | None:
    layouts = profile.get("layouts", [])
    if isinstance(name_or_index, (int, float)) and not isinstance(name_or_index, bool):
        idx = int(name_or_index)
        for l in layouts:
            if int(l["index"]) == idx:
                return l
        return None
    key = str(name_or_index).strip().lower()
    for l in layouts:
        if str(l["name"]).strip().lower() == key:
            return l
    for l in layouts:
        if key in str(l["name"]).lower():
            return l
    return None


def choose_layout(profile: dict[str, Any], entry: dict[str, Any], needs_figure: bool = False) -> dict[str, Any]:
    layouts = profile.get("layouts", [])
    if not layouts:
        raise DeckBuildError("template profile has no layouts")
    explicit = entry.get("layout")
    if explicit not in (None, "auto", ""):
        hit = _layout_by_name(profile, explicit)
        if hit:
            return hit
    role = entry.get("role") or "content"
    if profile.get("slide_count", 0) and False:  # placeholder for future heuristics
        pass

    def score(layout: dict[str, Any]) -> tuple[float, int]:
        s = 0.0
        name = str(layout.get("name", "")).lower()
        if role == "cover":
            if layout.get("is_cover"):
                s += 10
            if layout.get("has_title"):
                s += 2
            if layout.get("subtitle_box"):
                s += 1
            return s, -int(layout["index"])
        if layout.get("is_cover"):
            s -= 6
        if role in {"section", "closing"} and layout.get("is_section"):
            s += 6
        if layout.get("has_title"):
            s += 3
        slots = int(layout.get("body_slot_count") or 0)
        if slots == 1:
            s += 3
        elif slots > 1:
            s += 1.5
        if needs_figure and layout.get("has_picture"):
            s += 1
        if "title and content" in name or "标题和内容" in name:
            s += 2
        if "blank" in name or "空白" in name:
            s -= 2
        if "vertical" in name or "竖排" in name:
            s -= 5
        return s, -int(layout["index"])

    return max(layouts, key=score)


def _fit_rect(src_w: float, src_h: float, box: list[int]) -> list[int]:
    if not src_w or not src_h:
        return list(box)
    bx, by, bw, bh = box
    scale = min(bw / src_w, bh / src_h)
    w = max(1, int(round(src_w * scale)))
    h = max(1, int(round(src_h * scale)))
    return [bx + (bw - w) // 2, by + (bh - h) // 2, w, h]


def _base_body_size(profile: dict[str, Any], layout_info: dict[str, Any]) -> float:
    size = layout_info.get("body_size_pt")
    if size and 10 <= float(size) <= 48:
        return float(size)
    H = profile.get("slide_height_emu") or 6858000
    return 20.0 if H >= 6000000 else 18.0


def _base_title_size(profile: dict[str, Any], layout_info: dict[str, Any]) -> float:
    size = layout_info.get("title_size_pt")
    if size and 16 <= float(size) <= 60:
        return float(size)
    return 28.0


def fit_bullets(bullets: list[dict[str, Any]], box_w_emu: int, box_h_emu: int, base_pt: float, min_pt: float | None = None) -> dict[str, Any]:
    """Pick the largest font size (≤ base) that fits the box; report overflow."""
    min_size = float(min_pt if min_pt is not None else max(12.0, round(base_pt * 0.74)))
    usable_w = max(40.0, box_w_emu / EMU_PER_PT - 22)
    usable_h = max(30.0, box_h_emu / EMU_PER_PT - 16)
    texts = [("• " + b["text"]) if b.get("level", 0) == 0 else ("– " + b["text"]) for b in bullets]
    size = float(base_pt)
    overflow = True
    while size >= min_size - 0.01:
        total = 0.0
        for t in texts:
            total += estimate_paragraph_height(t, usable_w, size, line_spacing=1.08, space_after_pt=size * 0.45)
        if total <= usable_h:
            overflow = False
            break
        size -= 1.0
    if overflow:
        size = min_size
    return {"size_pt": round(size, 1), "overflow": overflow, "base_pt": base_pt, "shrunk": round(base_pt - size, 1)}


def _render_cards(
    slide,
    bullets: list[dict[str, Any]],
    rect: list[int],
    accent: str,
    dark: str,
    base_pt: float,
    lead_word: str,
    H: int,
) -> dict[str, Any]:
    """Role-specific layout: 2-4 editable cards with a numbered lead label and the bullet text.

    Method slides use cards as process steps (with arrows between them), conclusion slides as
    takeaways. The font grows to fill the area (≤ 22pt), the card height hugs its text and the row
    is vertically centred, so a two-step method never renders as two mostly-empty boxes. Text stays
    native (editable, audited); only the container geometry changes.
    """
    n = len(bullets)
    arrows = lead_word == "STEP" and 2 <= n <= 4
    gap = int((0.042 if arrows else 0.02) * rect[2])
    card_w = int((rect[2] - gap * (n - 1)) / max(1, n))
    if card_w < int(0.12 * rect[2]) or rect[3] < int(0.14 * H):
        return {"rendered": False, "size_pt": base_pt, "overflow": False}
    pad_x = int(0.016 * rect[2] / max(1, n) + 0.006 * rect[2])
    usable_w = max(40.0, (card_w - 2 * pad_x) / EMU_PER_PT - 22)
    avail_h = rect[3]

    def measure(size: float) -> tuple[float, int]:
        label_size = max(10.5, min(13.5, size * 0.72))
        text_h = 0.0
        for b in bullets:
            text_h = max(text_h, estimate_paragraph_height(norm_text(b["text"]), usable_w, size, line_spacing=1.08))
        needed_pt = label_size * 1.2 + 6 + text_h + 0.9 * size
        return label_size, int(needed_pt * EMU_PER_PT)

    chosen: tuple[float, float, int] | None = None
    hi = min(max(base_pt * 1.25, base_pt + 2.0), 22.0)
    steps = int(round((hi - 11.5) * 2)) + 1
    for k in range(steps):
        size = round(hi - k * 0.5, 1)
        label_size, card_h = measure(size)
        if card_h <= avail_h:
            chosen = (size, label_size, card_h)
            break
    overflow = chosen is None
    if chosen is None:
        label_size, _ = measure(11.5)
        chosen = (11.5, label_size, avail_h)
    size, label_size, card_h = chosen
    card_h = min(avail_h, max(card_h, int(0.22 * H)))
    top = rect[1] + max(0, int((avail_h - card_h) * 0.42))
    tint = _blend_hex(accent, "FFFFFF", 0.90)
    for i, b in enumerate(bullets):
        x = rect[0] + i * (card_w + gap)
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Emu(x), Emu(top), Emu(card_w), Emu(card_h))
        _set_name(card, f"CARD_{i + 1}")
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor.from_string(tint)
        card.line.fill.background()
        try:
            card.shadow.inherit = False
            card.adjustments[0] = 0.06
        except Exception:
            pass
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(x), Emu(top), Emu(card_w), Emu(max(3, int(0.010 * H))))
        _set_name(bar, f"CARD_BAR_{i + 1}")
        bar.fill.solid()
        bar.fill.fore_color.rgb = RGBColor.from_string(accent)
        bar.line.fill.background()
        try:
            bar.shadow.inherit = False
        except Exception:
            pass
        _add_textbox(
            slide,
            [x + pad_x, top + int(0.04 * card_h), card_w - 2 * pad_x, card_h - int(0.06 * card_h)],
            f"CARD_TEXT_{i + 1}",
            [
                {"text": f"{lead_word} {i + 1}", "size": label_size, "bold": True, "color": accent, "align": "left", "space_after": 4, "line_spacing": 1.0},
                {"text": norm_text(b["text"]), "size": size, "bold": False, "color": dark, "align": "left", "line_spacing": 1.08},
            ],
            anchor="top",
            margins_in=(0.03, 0.02, 0.03, 0.02),
        )
        if arrows and i < n - 1:
            aw = int(gap * 0.62)
            ah = int(max(0.018 * H, min(0.045 * H, card_h * 0.22)))
            ax = x + card_w + int((gap - aw) / 2)
            ay = top + (card_h - ah) // 2
            arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Emu(ax), Emu(ay), Emu(aw), Emu(ah))
            _set_name(arrow, f"CARD_ARROW_{i + 1}")
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = RGBColor.from_string(accent)
            arrow.line.fill.background()
            try:
                arrow.shadow.inherit = False
            except Exception:
                pass
    return {"rendered": True, "size_pt": size, "overflow": overflow, "cards": n, "arrows": bool(arrows)}


# ---------------------------------------------------------------------------
# Default fallback template (16:9) — only used when no template is supplied
# ---------------------------------------------------------------------------

def make_default_template(path: str | Path) -> Path:
    _require_pptx()
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    prs = Presentation()
    old_w, old_h = int(prs.slide_width), int(prs.slide_height)
    new_w, new_h = 12192000, 6858000  # 13.333 x 7.5 in
    sx, sy = new_w / old_w, new_h / old_h
    prs.slide_width = new_w
    prs.slide_height = new_h
    seen = set()
    for master in prs.slide_masters:
        containers = [(master, master.shapes)]
        for layout in master.slide_layouts:
            containers.append((layout, layout.shapes))
        for _owner, shapes in containers:
            for shape in shapes:
                if id(shape._element) in seen:
                    continue
                seen.add(id(shape._element))
                try:
                    shape.left = int(round((shape.left or 0) * sx))
                    shape.top = int(round((shape.top or 0) * sy))
                    shape.width = int(round((shape.width or 0) * sx))
                    shape.height = int(round((shape.height or 0) * sy))
                except Exception:
                    continue
    try:
        prs.core_properties.title = "Academic Slides default template (16:9)"
        prs.core_properties.author = "academic-slides skill"
    except Exception:
        pass
    prs.save(str(target))
    return target


# ---------------------------------------------------------------------------
# Slide composition
# ---------------------------------------------------------------------------

def _caption_with_source(caption_text: str, source_note: str) -> str:
    """Caption + source note, with a readable 'Source: p.5' / '来源：p.5' suffix."""
    caption_text = norm_text(caption_text)
    note = norm_text(source_note)
    if note and note not in caption_text:
        if not re.match(r"^(?:source|from|来源)\s*[:：]?", note, re.IGNORECASE):
            note = ("来源：" if re.search(r"[\u4e00-\u9fff]", caption_text) else "Source: ") + note
        caption_text = (caption_text + "  " + note).strip()
    return caption_text


def _compose_notes(base_notes: str, entry: dict[str, Any], units_by_id: dict[str, dict[str, Any]]) -> str:
    """Keep speaker notes as a clean talk track; evidence lives in claim_source_map."""
    base = norm_text(base_notes or "")
    marker = "—— 证据与定位 ——"
    if marker in base:
        base = base.split(marker)[0].strip()
    return base


def _add_footer_and_page_number(slide, config: dict[str, Any], regions: dict[str, Any], profile: dict[str, Any], page_no: int, page_total: int) -> list[str]:
    added: list[str] = []
    footer_cfg = config.get("footer_cfg") or {}
    if footer_cfg.get("enabled") is False:
        return added
    force = bool(footer_cfg.get("force", False))
    text = norm_text(footer_cfg.get("text", ""))
    show_numbers = footer_cfg.get("page_numbers", True)
    fmt = footer_cfg.get("format") or "{n}"
    show_total = bool(footer_cfg.get("show_total", False))
    color = COLOR_MUTED
    size = 10.5
    if text and (regions.get("footer") or force):
        box = regions.get("footer") or [int(0.25 * regions["W"]), regions["H"] - int(0.045 * regions["H"]), int(0.5 * regions["W"]), int(0.035 * regions["H"])]
        _add_textbox(slide, box, "FOOTER_" + text[:20], [{"text": text, "size": size, "color": color, "align": "center"}], anchor="middle", margins_in=(0.02, 0.01, 0.02, 0.01))
        added.append("footer")
    if show_numbers and (regions.get("slide_number") or regions.get("footer") or force):
        try:
            number_text = fmt.format(n=page_no, total=page_total)
        except Exception:
            number_text = f"{page_no}"
        if show_total and "{total}" not in fmt:
            number_text = f"{page_no} / {page_total}"
        box = regions.get("slide_number") or [regions["W"] - int(0.16 * regions["W"]), regions["H"] - int(0.045 * regions["H"]), int(0.13 * regions["W"]), int(0.035 * regions["H"])]
        _add_textbox(slide, box, "PAGE_NUMBER_", [{"text": number_text, "size": size, "color": color, "align": "right"}], anchor="middle", margins_in=(0.02, 0.01, 0.02, 0.01))
        added.append("page_number")
    return added


def _resolve_data_table(table_cfg: dict[str, Any], figure_index: dict[str, Any]) -> tuple[list[list[str]], dict[str, Any] | None, dict[str, Any]]:
    """Return (rows incl. header, data_table_meta, info)."""
    headers: list[str] = []
    rows: list[list[str]] = []
    meta = None
    info: dict[str, Any] = {"truncated": False, "total_rows": None}
    tid = table_cfg.get("id")
    if tid:
        for dt in figure_index.get("data_tables", []):
            if dt["id"] == tid:
                meta = dt
                headers = list(dt.get("headers") or [])
                rows = [list(r) for r in dt.get("rows") or []]
                info["total_rows"] = len(rows)
                break
        if meta is None:
            for t in figure_index.get("tables", []):
                if t["id"] == tid and t.get("rows"):
                    meta = t
                    rows = [list(r) for r in t["rows"]]
                    info["total_rows"] = len(rows)
                    max_cols = max(len(r) for r in rows)
                    rows = [r + [""] * (max_cols - len(r)) for r in rows]
                    headers = rows[0] if rows else []
                    rows = rows[1:]
                    break
    if not rows and table_cfg.get("rows"):
        rows = [list(map(str, r)) for r in table_cfg["rows"]]
        info["total_rows"] = len(rows)
        if table_cfg.get("headers"):
            headers = list(map(str, table_cfg["headers"]))
        else:
            headers = []
    max_rows = int(table_cfg.get("max_rows") or 7)
    if len(rows) > max_rows:
        rows = rows[:max_rows]
        info["truncated"] = True
    if headers:
        rows = [headers] + rows
    max_cols = max((len(r) for r in rows), default=0)
    rows = [r + [""] * (max_cols - len(r)) for r in rows]
    return rows, meta, info


def _figure_dims(finfo: dict[str, Any]) -> tuple[float, float]:
    size = finfo.get("pixel_size") or [0, 0]
    try:
        return float(size[0]), float(size[1])
    except Exception:
        return 1.0, 1.0


def _blank_figure_reason(path: str | Path) -> str | None:
    """Conservative near-blank raster check; extraction failures never block a build."""
    if Image is None or ImageStat is None:
        return None
    try:
        with Image.open(path) as raw:
            im = raw.convert("RGBA")
            background = Image.new("RGBA", im.size, "white")
            im = Image.alpha_composite(background, im).convert("L")
            im.thumbnail((256, 256))
            stat = ImageStat.Stat(im)
            stddev = float(stat.stddev[0])
            lo, hi = im.getextrema()
            pixels = max(1, im.width * im.height)
            nonwhite = sum(im.histogram()[:245]) / pixels
            if stddev < 1.5 and hi - lo < 8:
                return f"near-uniform raster (stddev={stddev:.2f}, range={lo}..{hi})"
            if nonwhite < 0.0005 and stddev < 4.0:
                return f"almost-white raster (non-white pixels={nonwhite:.4%})"
    except Exception:
        return None
    return None


def build_slide_content(
    slide,
    entry: dict[str, Any],
    plan: dict[str, Any],
    profile: dict[str, Any],
    layout_info: dict[str, Any],
    figure_index: dict[str, Any],
    units_by_id: dict[str, dict[str, Any]],
    page_no: int,
    page_total: int,
    events: list[dict[str, Any]],
) -> dict[str, Any]:
    """Compose one new slide (build mode, or a new slide in edit/adapt mode)."""
    regions = compute_regions(profile, layout_info)
    W, H = regions["W"], regions["H"]
    content = list(regions["content"])
    body_size = _base_body_size(profile, layout_info)
    title_size = _base_title_size(profile, layout_info)
    role = entry.get("role") or "content"
    accent = _theme_color(profile, "accent1", "2F5597")
    dark = _theme_color(profile, "dk1", COLOR_DARK)
    slide_events: dict[str, Any] = {"index": page_no, "role": role, "autofit": [], "warnings": [], "fields": []}

    title = norm_text(entry.get("title"))
    _set_title_text(slide, title, regions, profile, size_pt=title_size if not any(_ph_type(s) in {"TITLE", "CENTER_TITLE"} for s in slide.shapes) else None)

    if role == "cover":
        # title already set in center-title/title placeholder; subtitle + meta lines
        subtitle_texts: list[str] = []
        if entry.get("subtitle"):
            subtitle_texts.append(norm_text(entry["subtitle"]))
        meta_lines = [norm_text(x) for x in (entry.get("meta_lines") or (plan.get("cover") or {}).get("meta_lines") or []) if norm_text(x)]
        if not subtitle_texts and entry.get("claim"):
            subtitle_texts.append(norm_text(entry["claim"]))
        sub_ph = next((s for s in slide.shapes if _ph_type(s) == "SUBTITLE"), None)
        if sub_ph is not None:
            sub_text = "\n".join(subtitle_texts + meta_lines)
            if sub_text:
                sub_ph.text_frame.text = sub_text
                _set_name(sub_ph, "SUBTITLE_cover")
                slide_events["fields"].append("subtitle")
            else:
                _remove_shape(sub_ph)
        elif subtitle_texts or meta_lines:
            sbox = regions.get("subtitle") or [int(0.15 * W), regions["title"][1] + regions["title"][3] + int(0.02 * H), int(0.7 * W), int(0.14 * H)]
            paras = [{"text": t, "size": max(14.0, body_size * 0.95), "color": COLOR_BODY, "align": "center", "space_after": 6} for t in subtitle_texts]
            paras += [{"text": t, "size": 13.0, "color": COLOR_MUTED, "align": "center", "space_after": 3} for t in meta_lines]
            _add_textbox(slide, sbox, "SUBTITLE_cover", paras, anchor="middle")
            slide_events["fields"].append("subtitle")
        _delete_empty_placeholders(slide)
        notes = _compose_notes(entry.get("speaker_notes") or "", entry, units_by_id)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
            slide_events["fields"].append("speaker_notes")
        return slide_events

    # ---------- content slides ----------
    # 1) reserve claim band (visible claim distinct from title)
    show_claim = claim_visible(entry, plan)
    claim_band_h = 0
    if show_claim:
        claim_text = norm_text(entry["claim"])
        claim_pt = max(12.5, min(body_size * 0.88, title_size * 0.56))
        claim_band_h = int(min(0.13 * H, max(0.062 * H, 0.05 * H * estimate_lines(claim_text, (content[2] / EMU_PER_PT) * 0.82, claim_pt))))
        claim_rect = [content[0], content[1], content[2], claim_band_h]
        bar_w = max(4, int(0.006 * W))
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(claim_rect[0]), Emu(claim_rect[1]), Emu(bar_w), Emu(claim_band_h))
        _set_name(bar, "CLAIM_BAR")
        bar.fill.solid()
        bar.fill.fore_color.rgb = RGBColor.from_string(accent)
        bar.line.fill.background()
        try:
            bar.shadow.inherit = False
        except Exception:
            pass
        _add_textbox(
            slide,
            [claim_rect[0] + bar_w + int(0.008 * W), claim_rect[1], claim_rect[2] - bar_w - int(0.008 * W), claim_band_h],
            "CLAIM_key_message",
            [{"text": claim_text, "size": claim_pt, "bold": True, "color": accent, "align": "left", "line_spacing": 1.0}],
            anchor="middle",
        )
        content = [content[0], content[1] + claim_band_h + int(0.008 * H), content[2], content[3] - claim_band_h - int(0.008 * H)]
        slide_events["fields"].append("claim")

    # 2) reserve callout band at the bottom
    callout = entry.get("callout") if isinstance(entry.get("callout"), dict) else None
    callout_band_h = 0
    if callout and callout.get("text"):
        callout_text = norm_text(callout["text"])
        # short key number -> bold headline; sentence (limit, next step, takeaway) -> regular note
        callout_sentence = text_units(callout_text) > 36
        callout_size = max(12.0, body_size * (0.82 if callout_sentence else 0.95))
        callout_band_h = int(min(0.14 * H, max(0.06 * H, 0.048 * H * estimate_lines(callout_text, (content[2] / EMU_PER_PT) * 0.9, callout_size))))
        callout_rect = [content[0], content[1] + content[3] - callout_band_h, content[2], callout_band_h]
        tint = _blend_hex(accent, "FFFFFF", 0.86)
        band = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Emu(callout_rect[0]), Emu(callout_rect[1]), Emu(callout_rect[2]), Emu(callout_band_h))
        _set_name(band, "CALLOUT_band")
        band.fill.solid()
        band.fill.fore_color.rgb = RGBColor.from_string(tint)
        band.line.fill.background()
        try:
            band.shadow.inherit = False
            band.adjustments[0] = 0.08
        except Exception:
            pass
        _add_textbox(
            slide,
            [callout_rect[0] + int(0.01 * W), callout_rect[1], callout_rect[2] - int(0.02 * W), callout_band_h],
            "CALLOUT_key_number",
            [{"text": callout_text, "size": callout_size, "bold": not callout_sentence, "color": dark, "align": "left"}],
            anchor="middle",
        )
        content = [content[0], content[1], content[2], content[3] - callout_band_h - int(0.008 * H)]
        slide_events["fields"].append("callout")

    bullets = effective_bullets(entry)
    fig_cfg = entry.get("figure") if isinstance(entry.get("figure"), dict) else None
    tab_cfg = entry.get("table") if isinstance(entry.get("table"), dict) else None
    gap = int(0.016 * W)

    # 3) split content area between text and figure/table
    text_rect = list(content)
    media_rect: list[int] | None = None
    media_kind = None
    blank_figure_reason = None
    if fig_cfg and fig_cfg.get("id"):
        finfo = next((f for f in figure_index.get("figures", []) if f["id"] == fig_cfg["id"]), None)
        if finfo and finfo.get("file") and Path(finfo["file"]).is_file():
            blank_figure_reason = _blank_figure_reason(finfo["file"])
        if blank_figure_reason:
            warning = f"Figure {fig_cfg['id']} is blank/near-blank ({blank_figure_reason}); it was not placed. Replace it with source-backed text/table or a different verified figure."
            slide_events["warnings"].append(warning)
            events.append({"kind": "figure_blank", "slide": page_no, "figure": fig_cfg.get("id"), "reason": blank_figure_reason})
    if fig_cfg and fig_cfg.get("id") and not blank_figure_reason:
        media_kind = "figure"
    elif tab_cfg and (tab_cfg.get("id") or tab_cfg.get("rows")):
        media_kind = "table"

    placement = "right"
    if fig_cfg:
        placement = fig_cfg.get("placement") or "right"
    if media_kind and bullets:
        if placement in {"left"}:
            w_left = int((content[2] - gap) * 0.48)
            text_rect = [content[0] + w_left + gap, content[1], content[2] - w_left - gap, content[3]]
            media_rect = [content[0], content[1], w_left, content[3]]
        elif placement in {"top", "bottom"}:
            h_media = int((content[3] - gap) * 0.52)
            if placement == "top":
                media_rect = [content[0], content[1], content[2], h_media]
                text_rect = [content[0], content[1] + h_media + gap, content[2], content[3] - h_media - gap]
            else:
                text_rect = [content[0], content[1], content[2], content[3] - h_media - gap]
                media_rect = [content[0], content[1] + content[3] - h_media, content[2], h_media]
        else:  # right (default) or full with bullets -> right fallback
            # result/figure/table slides give the exhibit more room (62/38 split); other slides 52/48
            split = 0.62 if role in {"result", "figure", "table"} else 0.52
            if role in {"result", "figure", "table"} and len(bullets) > 2:
                split = 0.58
            w_media = int((content[2] - gap) * split)
            text_rect = [content[0], content[1], content[2] - w_media - gap, content[3]]
            media_rect = [content[0] + content[2] - w_media, content[1], w_media, content[3]]
    elif media_kind and not bullets:
        media_rect = list(content)
        text_rect = [content[0], content[1], content[2], 0]

    # 4) bullets text box (method / conclusion slides with 2-4 text-only bullets use role cards)
    body_placeholder = next((s for s in slide.shapes if _ph_type(s) in {"OBJECT", "BODY", "TEXT"}), None)
    cards_used = False
    if role in {"method", "conclusion"} and media_kind is None and 2 <= len(bullets) <= 4 and text_rect[3] > int(0.16 * H):
        res = _render_cards(
            slide,
            bullets,
            text_rect,
            accent,
            dark,
            body_size,
            "STEP" if role == "method" else "KEY",
            H,
        )
        if res.get("rendered"):
            cards_used = True
            slide_events["autofit"].append({"field": "bullets", "layout": "cards", "cards": res.get("cards"), "size_pt": res.get("size_pt")})
            if res.get("overflow"):
                slide_events["warnings"].append(f"Card text still exceeds its card at {res.get('size_pt')}pt; shorten bullets or split the slide.")
                events.append({"kind": "text_overflow_risk", "slide": page_no, "field": "bullets", "size_pt": res.get("size_pt")})
            slide_events["fields"].append("bullets")
            slide_events["fields"].append("role_cards")
    if not cards_used and bullets and bullets[0].get("text") is not None and text_rect[3] > int(0.1 * H):
        numbered = role == "agenda"
        fit = fit_bullets(bullets, text_rect[2], text_rect[3], body_size)
        if fit["overflow"]:
            slide_events["autofit"].append({"field": "bullets", "size_pt": fit["size_pt"], "base_pt": fit["base_pt"], "overflow": True})
            slide_events["warnings"].append(f"Bullet text still exceeds box at {fit['size_pt']}pt; shorten bullets or split the slide.")
            events.append({"kind": "text_overflow_risk", "slide": page_no, "field": "bullets", "size_pt": fit["size_pt"]})
        elif fit["shrunk"] > 0:
            slide_events["autofit"].append({"field": "bullets", "size_pt": fit["size_pt"], "base_pt": fit["base_pt"], "overflow": False})
            events.append({"kind": "text_autoshrink", "slide": page_no, "field": "bullets", "from_pt": fit["base_pt"], "to_pt": fit["size_pt"]})
        paras = []
        for b in bullets:
            paras.append(
                {
                    "text": b["text"],
                    "size": fit["size_pt"],
                    "color": dark if b.get("level", 0) == 0 else COLOR_BODY,
                    "bullet": "number" if numbered else "dot",
                    "level": int(b.get("level", 0) or 0),
                    "space_after": fit["size_pt"] * 0.5,
                    "line_spacing": 1.06,
                }
            )
        if body_placeholder is not None:
            # reuse the placeholder, moved onto the computed text region (it may sit below the claim/callout bands or beside media)
            tf = body_placeholder.text_frame
            tf.text = ""
            tf.word_wrap = True
            try:
                body_placeholder.left = Emu(text_rect[0])
                body_placeholder.top = Emu(text_rect[1])
                body_placeholder.width = Emu(text_rect[2])
                body_placeholder.height = Emu(text_rect[3])
            except Exception:
                pass
            # move paragraphs
            for i, spec in enumerate(paras):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.alignment = PP_ALIGN.LEFT
                p.space_after = Pt(spec["space_after"])
                p.line_spacing = spec["line_spacing"]
                _add_bullet_xml(p, spec["level"], numbered=(spec["bullet"] == "number"))
                run = p.add_run()
                run.text = spec["text"]
                run.font.size = Pt(spec["size"])
                run.font.bold = False
                run.font.color.rgb = RGBColor.from_string(spec["color"])
            _set_name(body_placeholder, "BODY_" + (title[:20] if title else "content"))
        else:
            _add_textbox(slide, text_rect, "BODY_" + (title[:20] if title else "content"), paras)
        slide_events["fields"].append("bullets")

    # 5) figure
    if media_kind == "figure" and fig_cfg.get("id"):
        finfo = next((f for f in figure_index.get("figures", []) if f["id"] == fig_cfg["id"]), None)
        if finfo and finfo.get("file") and Path(finfo["file"]).is_file():
            caption_text = _caption_with_source(fig_cfg.get("caption") or finfo.get("label") or "", fig_cfg.get("source_note") or "")
            cap_h = 0
            if caption_text:
                cap_h = int(min(0.11 * H, max(0.045 * H, 0.036 * H * estimate_lines(caption_text, (media_rect[2] / EMU_PER_PT) * 0.95, 11.0))))
            img_rect = [media_rect[0], media_rect[1], media_rect[2], max(int(0.12 * H), media_rect[3] - cap_h)]
            sw, sh = _figure_dims(finfo)
            draw_rect = _fit_rect(sw, sh, img_rect)
            pic = slide.shapes.add_picture(str(finfo["file"]), Emu(draw_rect[0]), Emu(draw_rect[1]), width=Emu(draw_rect[2]), height=Emu(draw_rect[3]))
            _set_name(pic, f"FIGURE_{finfo['id']}")
            try:
                pic._element.nvPicPr.cNvPr.set("descr", caption_text or finfo.get("label") or finfo["id"])
            except Exception:
                pass
            # alt text fallback for non-picture names
            if draw_rect[2] < int(0.25 * W) or draw_rect[3] < int(0.22 * H):
                slide_events["warnings"].append(f"Figure {finfo['id']} is rendered small ({draw_rect[2] / EMU_PER_INCH:.2f}x{draw_rect[3] / EMU_PER_INCH:.2f} in); consider a dedicated slide.")
            if caption_text:
                cap_rect = [media_rect[0], draw_rect[1] + draw_rect[3] + int(0.004 * H), media_rect[2], cap_h]
                _add_textbox(
                    slide,
                    cap_rect,
                    "CAPTION_" + (finfo.get("label") or finfo["id"]),
                    [{"text": caption_text, "size": 11.0, "color": COLOR_CAPTION, "align": "center", "line_spacing": 1.0}],
                    anchor="top",
                    margins_in=(0.02, 0.01, 0.02, 0.01),
                )
            slide_events["fields"].append("figure")
        else:
            slide_events["warnings"].append(f"Figure {fig_cfg.get('id')} has no usable image file; nothing placed.")
            events.append({"kind": "figure_missing_file", "slide": page_no, "figure": fig_cfg.get("id")})

    # 6) table
    if media_kind == "table" and tab_cfg:
        rows, meta, tinfo = _resolve_data_table(tab_cfg, figure_index)
        if rows and len(rows) >= 2 and len(rows[0]) >= 1:
            caption_text = _caption_with_source(tab_cfg.get("caption") or "", tab_cfg.get("source_note") or "")
            cap_h = 0
            if caption_text:
                cap_h = int(min(0.09 * H, max(0.04 * H, 0.034 * H * estimate_lines(caption_text, (media_rect[2] / EMU_PER_PT) * 0.95, 11.0))))
            table_top = media_rect[1] + cap_h
            table_h = max(int(0.15 * H), media_rect[3] - cap_h)
            n_rows, n_cols = len(rows), len(rows[0])
            row_h = int(min(0.09 * H, table_h / n_rows))
            table = slide.shapes.add_table(n_rows, n_cols, Emu(media_rect[0]), Emu(table_top), Emu(media_rect[2]), Emu(row_h * n_rows))
            _set_name(table, f"TABLE_{(tab_cfg.get('id') or 'inline')[:24]}")
            tbl = table.table
            try:
                tbl.first_row = True
            except Exception:
                pass
            col_w = int(media_rect[2] / max(1, n_cols))
            for j in range(n_cols):
                try:
                    tbl.columns[j].width = Emu(col_w)
                except Exception:
                    pass
            # choose font size to fit longest cell
            max_cell_units = 0.0
            for r in rows:
                for c in r:
                    max_cell_units = max(max_cell_units, text_units(str(c)))
            per_col_units = max(4.0, col_w / EMU_PER_PT / 10.0)
            est_lines = max(1.0, max_cell_units / per_col_units)
            cell_size = max(8.0, min(15.5, (row_h / EMU_PER_PT / est_lines) * 0.62))
            for i, r in enumerate(rows):
                try:
                    tbl.rows[i].height = Emu(row_h)
                except Exception:
                    pass
                for j in range(n_cols):
                    cell = tbl.cell(i, j)
                    cell.text = str(r[j]) if j < len(r) else ""
                    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                    for p in cell.text_frame.paragraphs:
                        for run in p.runs:
                            run.font.size = Pt(cell_size)
                            run.font.bold = i == 0
                            run.font.color.rgb = RGBColor.from_string(dark if i > 0 else "FFFFFF")
                    try:
                        cell.margin_left = Inches(0.04)
                        cell.margin_right = Inches(0.04)
                        cell.margin_top = Inches(0.02)
                        cell.margin_bottom = Inches(0.02)
                    except Exception:
                        pass
            if caption_text:
                cap_rect = [media_rect[0], media_rect[1], media_rect[2], cap_h]
                _add_textbox(
                    slide,
                    cap_rect,
                    "CAPTION_" + (tab_cfg.get("id") or "table"),
                    [{"text": caption_text, "size": 11.0, "color": COLOR_CAPTION, "align": "left", "line_spacing": 1.0}],
                    anchor="middle",
                    margins_in=(0.02, 0.01, 0.02, 0.01),
                )
            if tinfo.get("truncated"):
                slide_events["warnings"].append(f"Table shows first {len(rows) - (1 if rows else 0)} of {tinfo.get('total_rows')} rows; disclose truncation in notes.")
                events.append({"kind": "table_rows_truncated", "slide": page_no, "shown": len(rows) - 1, "total": tinfo.get("total_rows")})
            slide_events["fields"].append("table")
        else:
            slide_events["warnings"].append(f"Table {tab_cfg.get('id')} resolved no rows; nothing placed.")
            events.append({"kind": "table_empty", "slide": page_no, "table": tab_cfg.get("id")})

    # remove unused placeholders (empty body/picture placeholders)
    _delete_empty_placeholders(slide)

    # 7) footer / page number
    config = {"footer_cfg": plan.get("footer") if isinstance(plan.get("footer"), dict) else {}}
    added = _add_footer_and_page_number(slide, config, regions, profile, page_no, page_total)
    if added:
        slide_events["fields"].extend(added)

    # 8) speaker notes
    notes = _compose_notes(entry.get("speaker_notes") or "", entry, units_by_id)
    if notes:
        slide.notes_slide.notes_text_frame.text = notes
        slide_events["fields"].append("speaker_notes")
    return slide_events


# ---------------------------------------------------------------------------
# Edit-mode mutation helpers
# ---------------------------------------------------------------------------

def _iter_text_shapes(slide):
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False):
            yield shape
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    if getattr(cell, "has_text_frame", False):
                        yield cell


def _replace_text_in_slide(slide, find: str, replace: str, scope: str | None = None) -> int:
    count = 0
    name_filter = None
    if scope and scope.startswith("shape:"):
        name_filter = scope.split(":", 1)[1]
    if scope == "notes":
        if slide.has_notes_slide:
            tf = slide.notes_slide.notes_text_frame
            if find in tf.text:
                tf.text = tf.text.replace(find, replace)
                count += 1
        return count
    for shape in _iter_text_shapes(slide):
        if name_filter and getattr(shape, "name", "") != name_filter:
            continue
        try:
            tf = shape.text_frame
        except Exception:
            continue
        for p in tf.paragraphs:
            changed = _replace_in_paragraph(p, find, replace)
            if changed:
                count += changed
    return count


def _replace_in_paragraph(p, find: str, replace: str) -> int:
    """Replace all occurrences of ``find`` in a paragraph while keeping the runs outside the
    match intact (their bold/colour/link formatting is preserved)."""
    if not find:
        return 0
    count = 0
    guard = 0
    while guard < 200:
        guard += 1
        runs = list(p.runs)
        if not runs:
            return count
        texts = [r.text or "" for r in runs]
        full = "".join(texts)
        start = full.find(find)
        if start < 0:
            return count
        end = start + len(find)
        starts: list[int] = []
        pos = 0
        for t in texts:
            starts.append(pos)
            pos += len(t)
        i = next((k for k, t in enumerate(texts) if starts[k] <= start < starts[k] + len(t)), None)
        j = next((k for k, t in enumerate(texts) if starts[k] <= end - 1 < starts[k] + len(t)), None)
        if i is None or j is None:
            return count
        if i == j:
            off = start - starts[i]
            runs[i].text = texts[i][:off] + replace + texts[i][off + len(find):]
        else:
            runs[i].text = texts[i][: start - starts[i]] + replace
            runs[j].text = texts[j][end - starts[j]:]
            for k in range(i + 1, j):
                runs[k].text = ""
        count += 1
        if find in replace:
            return count
    return count


def _find_body_shape(slide):
    for shape in slide.shapes:
        if _ph_type(shape) in {"OBJECT", "BODY", "TEXT"} and getattr(shape, "has_text_frame", False):
            return shape
    for shape in slide.shapes:
        if shape.name.startswith("BODY_") and getattr(shape, "has_text_frame", False):
            return shape
    return None


def _rewrite_bullets(slide, bullets: list[dict[str, Any]], plan: dict[str, Any], profile: dict[str, Any], layout_info: dict[str, Any], entry_role: str) -> str | None:
    regions = compute_regions(profile, layout_info)
    base_size = _base_body_size(profile, layout_info)
    shape = _find_body_shape(slide)
    if shape is None:
        rect = regions["content"]
        # keep clear of claim/callout bands by simple bottom margin
        if claim_visible({"claim": "__x__", "title": ""}, {}) and False:
            pass
        rect = [rect[0], rect[1], rect[2], int(rect[3] * 0.86)]
        box = _add_textbox(slide, rect, "BODY_" + (entry_role or "content"), [])
        shape = box
    tf = shape.text_frame
    # inherit size from existing first run if present
    existing_sizes = [r.font.size.pt for p in tf.paragraphs for r in p.runs if r.font.size is not None]
    if existing_sizes:
        base_size = max(12.0, min(32.0, existing_sizes[0]))
    # size the box for fitting
    try:
        box_w = int(shape.width); box_h = int(shape.height)
    except Exception:
        box_w, box_h = regions["content"][2], regions["content"][3]
    fit = fit_bullets(bullets, box_w, box_h, base_size)
    tf.clear()
    tf.word_wrap = True
    numbered = entry_role == "agenda"
    for i, b in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(fit["size_pt"] * 0.5)
        p.line_spacing = 1.06
        _add_bullet_xml(p, int(b.get("level", 0) or 0), numbered=numbered)
        run = p.add_run()
        run.text = b["text"]
        run.font.size = Pt(fit["size_pt"])
        run.font.color.rgb = RGBColor.from_string(COLOR_BODY)
    _set_name(shape, "BODY_" + (norm_text(slide.shapes.title.text if slide.shapes.title is not None else "content")[:20] or "content"))
    return None if not fit["overflow"] else "bullets still overflow at minimum size"


def _set_or_update_claim(slide, text: str, plan: dict[str, Any], profile: dict[str, Any], layout_info: dict[str, Any], remove: bool = False) -> bool:
    regions = compute_regions(profile, layout_info)
    content = regions["content"]
    W, H = regions["W"], regions["H"]
    accent = _theme_color(profile, "accent1", "2F5597")
    existing = next((s for s in slide.shapes if s.name.startswith("CLAIM_key_message") and getattr(s, "has_text_frame", False)), None)
    if remove:
        for s in list(slide.shapes):
            if s.name.startswith("CLAIM_"):
                _remove_shape(s)
        return True
    text = norm_text(text)
    if existing is not None:
        existing.text_frame.text = text
        return True
    if not text:
        return False
    body_size = _base_body_size(profile, layout_info)
    band_h = int(min(0.13 * H, max(0.062 * H, 0.05 * H * estimate_lines(text, (content[2] / EMU_PER_PT) * 0.82, max(13.0, body_size * 0.92)))))
    bar_w = max(4, int(0.006 * W))
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(content[0]), Emu(content[1]), Emu(bar_w), Emu(band_h))
    _set_name(bar, "CLAIM_BAR")
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor.from_string(accent)
    bar.line.fill.background()
    _add_textbox(
        slide,
        [content[0] + bar_w + int(0.008 * W), content[1], content[2] - bar_w - int(0.008 * W), band_h],
        "CLAIM_key_message",
        [{"text": text, "size": max(13.0, body_size * 0.92), "bold": True, "color": accent, "align": "left"}],
        anchor="middle",
    )
    return True


def _set_callout(slide, text: str | None, plan: dict[str, Any], profile: dict[str, Any], layout_info: dict[str, Any]) -> bool:
    regions = compute_regions(profile, layout_info)
    content = regions["content"]
    W, H = regions["W"], regions["H"]
    accent = _theme_color(profile, "accent1", "2F5597")
    dark = _theme_color(profile, "dk1", COLOR_DARK)
    existing_band = next((s for s in slide.shapes if s.name.startswith("CALLOUT_band")), None)
    existing_text = next((s for s in slide.shapes if s.name.startswith("CALLOUT_key_number") and getattr(s, "has_text_frame", False)), None)
    if not text:
        for s in list(slide.shapes):
            if s.name.startswith("CALLOUT_"):
                _remove_shape(s)
        return True
    text = norm_text(text)
    body_size = _base_body_size(profile, layout_info)
    # a short key number ("91.4% · +19.4 pp") is a bold headline; a sentence (limit, next step,
    # takeaway) is a regular-weight note so it never overflows the band
    units = text_units(text)
    sentence = units > 36
    size = max(12.0, body_size * (0.82 if sentence else 0.95))
    band_h = int(min(0.14 * H, max(0.06 * H, 0.048 * H * estimate_lines(text, (content[2] / EMU_PER_PT) * 0.9, size))))
    rect = [content[0], content[1] + content[3] - band_h, content[2], band_h]
    if existing_text is not None:
        existing_text.text_frame.text = text
        return True
    tint = _blend_hex(accent, "FFFFFF", 0.86)
    band = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Emu(rect[0]), Emu(rect[1]), Emu(rect[2]), Emu(rect[3]))
    _set_name(band, "CALLOUT_band")
    band.fill.solid()
    band.fill.fore_color.rgb = RGBColor.from_string(tint)
    band.line.fill.background()
    try:
        band.shadow.inherit = False
        band.adjustments[0] = 0.08
    except Exception:
        pass
    _add_textbox(
        slide,
        [rect[0] + int(0.01 * W), rect[1], rect[2] - int(0.02 * W), band_h],
        "CALLOUT_key_number",
        [{"text": text, "size": size, "bold": not sentence, "color": dark, "align": "left"}],
        anchor="middle",
    )
    return True


def _largest_picture(slide):
    pics = [s for s in slide.shapes if _shape_type_name(s) == "PICTURE"]
    if not pics:
        return None
    return max(pics, key=lambda s: int(s.width or 0) * int(s.height or 0))


def _remove_figure(slide) -> bool:
    """Remove the skill's FIGURE_ shapes and the slide's largest plain picture."""
    changed = False
    named = [s for s in slide.shapes if s.name.startswith("FIGURE_")]
    targets = list(named)
    if not named:
        big = _largest_picture(slide)
        if big is not None:
            targets.append(big)
    targets.extend(s for s in slide.shapes if s.name.startswith("CAPTION_Fig") or s.name.startswith("CAPTION_图"))
    seen = set()
    for s in targets:
        if id(s) in seen:
            continue
        seen.add(id(s))
        _remove_shape(s)
        changed = True
    return changed


def _set_figure(slide, fig_cfg: dict[str, Any], figure_index: dict[str, Any], profile: dict[str, Any], layout_info: dict[str, Any], entry_role: str) -> tuple[bool, str | None]:
    """Replace or add a figure in an existing slide."""
    regions = compute_regions(profile, layout_info)
    content = regions["content"]
    H = regions["H"]
    finfo = next((f for f in figure_index.get("figures", []) if f["id"] == fig_cfg.get("id")), None)
    if not finfo or not finfo.get("file") or not Path(finfo["file"]).is_file():
        return False, f"Figure {fig_cfg.get('id')} has no usable image file"
    named_old = [s for s in slide.shapes if s.name.startswith("FIGURE_")]
    plain_big = _largest_picture(slide)
    old_pics = named_old or ([plain_big] if plain_big is not None else [])
    target_rect = None
    if old_pics:
        p = old_pics[0]
        target_rect = [int(p.left), int(p.top), int(p.width), int(p.height)]
        for s in list(slide.shapes):
            if s.name.startswith("FIGURE_") or s.name.startswith("CAPTION_") or (not named_old and s is plain_big):
                _remove_shape(s)
    if target_rect is None:
        # place on the right half of the content area
        if entry_role in {"figure", "result", "table"}:
            w_media = int(content[2] * 0.52)
            target_rect = [content[0] + content[2] - w_media, content[1], w_media, content[3]]
        else:
            target_rect = list(content)
    caption_text = _caption_with_source(fig_cfg.get("caption") or finfo.get("label") or "", fig_cfg.get("source_note") or "")
    cap_h = int(min(0.11 * H, max(0.045 * H, 0.036 * H * estimate_lines(caption_text, (target_rect[2] / EMU_PER_PT) * 0.95, 11.0)))) if caption_text else 0
    img_rect = [target_rect[0], target_rect[1], target_rect[2], max(int(0.12 * H), target_rect[3] - cap_h)]
    draw_rect = _fit_rect(*_figure_dims(finfo), img_rect)
    pic = slide.shapes.add_picture(str(finfo["file"]), Emu(draw_rect[0]), Emu(draw_rect[1]), width=Emu(draw_rect[2]), height=Emu(draw_rect[3]))
    _set_name(pic, f"FIGURE_{finfo['id']}")
    try:
        pic._element.nvPicPr.cNvPr.set("descr", caption_text or finfo.get("label") or finfo["id"])
    except Exception:
        pass
    if caption_text:
        cap_rect = [target_rect[0], draw_rect[1] + draw_rect[3] + int(0.004 * H), target_rect[2], cap_h]
        _add_textbox(
            slide,
            cap_rect,
            "CAPTION_" + (finfo.get("label") or finfo["id"]),
            [{"text": caption_text, "size": 11.0, "color": COLOR_CAPTION, "align": "center"}],
            anchor="top",
            margins_in=(0.02, 0.01, 0.02, 0.01),
        )
    return True, None


def _apply_edit_ops(slide, ops: list[dict[str, Any]], entry: dict[str, Any], plan: dict[str, Any], profile: dict[str, Any], layout_info: dict[str, Any], figure_index: dict[str, Any], events: list[dict[str, Any]], page_no: int) -> list[str]:
    applied: list[str] = []
    for op in ops or []:
        name = str(op.get("op", "")).lower()
        if name == "replace_text":
            scope = op.get("scope") or ("all" if not op.get("name") else f"shape:{op['name']}")
            count = _replace_text_in_slide(slide, str(op.get("find", "")), str(op.get("replace", "")), scope)
            applied.append(f"replace_text×{count}")
        elif name == "set_title":
            _set_title_text(slide, op.get("text", ""), compute_regions(profile, layout_info), profile)
            applied.append("set_title")
        elif name == "set_bullets":
            bullets = [b if isinstance(b, dict) else {"text": norm_text(b), "level": 0, "evidence": []} for b in (op.get("bullets") or [])]
            warning = _rewrite_bullets(slide, bullets, plan, profile, layout_info, entry.get("role"))
            if warning:
                events.append({"kind": "text_overflow_risk", "slide": page_no, "field": "bullets"})
            applied.append("set_bullets")
        elif name == "set_notes":
            text = norm_text(op.get("text", ""))
            slide.notes_slide.notes_text_frame.text = text
            applied.append("set_notes")
        elif name == "delete_shape":
            target = op.get("name") or op.get("shape")
            removed = 0
            for s in list(slide.shapes):
                if s.name == target:
                    _remove_shape(s)
                    removed += 1
            applied.append(f"delete_shape×{removed}")
        elif name == "set_callout":
            _set_callout(slide, op.get("text", ""), plan, profile, layout_info)
            applied.append("set_callout")
        elif name == "replace_picture":
            ok, err = _set_figure(slide, {"id": op.get("figure"), "caption": op.get("caption", ""), "source_note": op.get("source_note", "")}, figure_index, profile, layout_info, entry.get("role") or "content")
            applied.append("replace_picture" if ok else f"replace_picture_failed:{err}")
    return applied


def mutate_existing_slide(
    slide,
    entry: dict[str, Any],
    plan: dict[str, Any],
    profile: dict[str, Any],
    layout_info: dict[str, Any],
    figure_index: dict[str, Any],
    units_by_id: dict[str, dict[str, Any]],
    page_no: int,
    events: list[dict[str, Any]],
) -> dict[str, Any]:
    """Apply a plan entry onto an existing starting-deck slide (field-level diff)."""
    provided = set(entry.get("_provided") or [])
    edit = entry.get("edit") or {}
    role = entry.get("role") or "content"
    events_slide: dict[str, Any] = {"index": page_no, "role": role, "autofit": [], "warnings": [], "fields": []}
    if str(edit.get("action")) == "keep":
        return events_slide
    # 1) explicit ops
    if edit.get("ops"):
        applied = _apply_edit_ops(slide, edit["ops"], entry, plan, profile, layout_info, figure_index, events, page_no)
        events_slide["fields"].extend(applied)
    regions = compute_regions(profile, layout_info)
    # 2) field-level updates only for keys explicitly provided
    if "title" in provided and entry.get("title") is not None and norm_text(entry["title"]) != _find_title_text(slide):
        _set_title_text(slide, entry["title"], regions, profile)
        events_slide["fields"].append("title")
    if "subtitle" in provided and entry.get("subtitle") is not None:
        sub_ph = next((s for s in slide.shapes if _ph_type(s) == "SUBTITLE"), None)
        if sub_ph is not None:
            sub_ph.text_frame.text = norm_text(entry["subtitle"])
            events_slide["fields"].append("subtitle")
    if "claim" in provided and entry.get("claim") is not None:
        show = entry.get("show_claim")
        if show is False or norm_text(entry.get("claim")) == norm_text(_find_title_text(slide)):
            _set_or_update_claim(slide, "", plan, profile, layout_info, remove=True)
        else:
            _set_or_update_claim(slide, entry.get("claim") or "", plan, profile, layout_info)
            events_slide["fields"].append("claim")
    if "bullets" in provided and entry.get("bullets") is not None:
        warning = _rewrite_bullets(slide, entry["bullets"], plan, profile, layout_info, role)
        if warning:
            events_slide["warnings"].append(warning)
            events.append({"kind": "text_overflow_risk", "slide": page_no, "field": "bullets"})
        events_slide["fields"].append("bullets")
    if "callout" in provided:
        callout = entry.get("callout")
        _set_callout(slide, callout.get("text") if isinstance(callout, dict) else None, plan, profile, layout_info)
        events_slide["fields"].append("callout")
    if "figure" in provided:
        fig = entry.get("figure")
        if fig is None:
            if _remove_figure(slide):
                events_slide["fields"].append("figure_removed")
        elif isinstance(fig, dict) and fig.get("id"):
            ok, err = _set_figure(slide, fig, figure_index, profile, layout_info, role)
            if ok:
                events_slide["fields"].append("figure")
            else:
                events_slide["warnings"].append(err or "figure update failed")
    if "speaker_notes" in provided and entry.get("speaker_notes") is not None:
        slide.notes_slide.notes_text_frame.text = _compose_notes(entry.get("speaker_notes") or "", entry, units_by_id)
        events_slide["fields"].append("speaker_notes")
    return events_slide


# ---------------------------------------------------------------------------
# Deck-level build
# ---------------------------------------------------------------------------

def _slide_texts_simple(slide) -> tuple[str, list[str], str]:
    """(title, body lines, notes) of a starting-deck slide, for adapt-to-template seeding."""
    title = ""
    body: list[str] = []
    for s in slide.shapes:
        if not getattr(s, "has_text_frame", False):
            continue
        nm = getattr(s, "name", "") or ""
        if nm.startswith(("CLAIM_", "CALLOUT_", "CAPTION_", "FOOTER_", "PAGE_NUMBER_", "CARD_")):
            continue
        txt = norm_text(s.text_frame.text)
        if not txt:
            continue
        pht = _ph_type(s)
        lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
        if pht in {"TITLE", "CENTER_TITLE"}:
            if not title and lines:
                title = lines[0]
                body.extend(lines[1:])
        elif pht in {"BODY", "OBJECT", "SUBTITLE"}:
            body.extend(lines)
        elif pht in {"", "NONE"} and len(txt) >= 8:
            body.extend(lines)
    notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
    return title, body, notes


def _slide_subtitle_simple(slide) -> str:
    for s in slide.shapes:
        if getattr(s, "has_text_frame", False) and _ph_type(s) == "SUBTITLE":
            return norm_text(s.text_frame.text).replace("\n", " ").strip()
    return ""


_EVIDENCE_ID_RE = re.compile(r"\b(?:E-[A-Z0-9]+-[A-Za-z0-9]+-\d+[a-z]?|DATA-[A-Za-z0-9_-]+|FIG-[A-Za-z0-9_-]+|TAB-[A-Za-z0-9_-]+)\b")


def _slide_claim_simple(slide) -> str:
    """Claim text of a skill-built slide (named CLAIM_*); empty when absent."""
    for s in slide.shapes:
        nm = getattr(s, "name", "") or ""
        if nm.startswith("CLAIM_") and getattr(s, "has_text_frame", False):
            txt = norm_text(s.text_frame.text)
            if txt:
                return txt
    return ""


def _infer_role_from_slide(title: str, has_figure: bool, idx: int, total: int) -> str:
    t = (title or "").lower()
    if idx == 1:
        return "cover"
    if any(k in t for k in ("谢谢", "thank", "q&a", "discussion", "讨论", "contact")):
        return "closing"
    if any(k in t for k in ("目录", "提纲", "agenda", "outline", "overview", "汇报结构")) and not has_figure:
        return "agenda"
    if any(k in t for k in ("局限", "limit", "caveat")):
        return "discussion"
    if any(k in t for k in ("结论", "conclusion", "summary", "takeaway", "总结")):
        return "conclusion"
    if has_figure or any(k in t for k in ("结果", "result", "accuracy", "perform", "evaluat", "experiment", "robust", "cost", "准确率", "效果")):
        return "result"
    if any(k in t for k in ("方法", "method", "approach", "framework", "pipeline", "architecture", "流程")):
        return "method"
    if total >= 5 and idx == total - 1:
        return "conclusion"
    return "content"


def _largest_picture_shape(slide):
    pics = [s for s in slide.shapes if _shape_type_name(s) == "PICTURE"]
    if not pics:
        return None
    named = [s for s in pics if getattr(s, "name", "").startswith("FIGURE_")]
    pool = named or pics

    def _area(sh):
        try:
            return abs(int(sh.width)) * abs(int(sh.height))
        except Exception:
            return 0

    return max(pool, key=_area)


def _seed_from_starting_deck(
    slides_plan: list[dict[str, Any]],
    starting_path: str,
    plan: dict[str, Any],
    figure_index: dict[str, Any] | None = None,
    work_dir: str | Path | None = None,
    units_by_id: dict[str, dict[str, Any]] | None = None,
) -> list[dict[str, Any]]:
    """Adapt-to-template seeding: fill fields the plan left empty from the starting deck.

    Text, claim, speaker notes, role and the slide's picture are carried over so adapt does not
    silently drop them; pictures are re-registered in the figure index as ADAPT-FIG-*."""
    base_slides = list(Presentation(str(starting_path)).slides)
    total = len(base_slides)
    figs = figure_index.setdefault("figures", []) if isinstance(figure_index, dict) else []
    existing_ids = {f.get("id") for f in figs}
    fig_dir = (Path(work_dir) / "figures") if work_dir else None
    seeded: list[dict[str, Any]] = []
    for entry in slides_plan:
        if str((entry.get("edit") or {}).get("action")) == "remove":
            continue
        e2 = dict(entry)
        src = (e2.get("edit") or {}).get("source_slide")
        if src and 1 <= int(src) <= len(base_slides):
            # rebuilt on the target template: content is carried over, not untouched
            e2["edit"] = dict(e2.get("edit") or {})
            if e2["edit"].get("action") == "keep":
                e2["edit"]["action"] = "adapt_rebuild"
            slide = base_slides[int(src) - 1]
            t0, body0, notes0 = _slide_texts_simple(slide)
            claim0 = _slide_claim_simple(slide)
            sub0 = _slide_subtitle_simple(slide)
            notes_ids = [e for e in dict.fromkeys(_EVIDENCE_ID_RE.findall(notes0 or "")) if not units_by_id or e in units_by_id]
            ev_ids = list(dict.fromkeys([str(x) for x in (e2.get("evidence") or [])] + notes_ids))
            if not ev_ids and (int(src) == 1) and units_by_id and "E-META-01" in units_by_id:
                ev_ids = ["E-META-01"]
            if ev_ids:
                e2["evidence"] = ev_ids
            is_cover = int(src) == 1 or (e2.get("role") == "cover")
            if not norm_text(e2.get("title")) and t0:
                e2["title"] = t0
            if is_cover:
                if not e2.get("subtitle") and sub0:
                    e2["subtitle"] = sub0
                e2["bullets"] = []
            elif not e2.get("claim") and claim0:
                e2["claim"] = claim0
                e2["show_claim"] = True
            if not is_cover and not e2.get("bullets") and body0:
                e2["bullets"] = [{"text": norm_text(b)[:200], "level": 0, "evidence": ev_ids} for b in body0[:5]]
            if not e2.get("speaker_notes") and notes0:
                e2["speaker_notes"] = notes0
            pic = _largest_picture_shape(slide)
            role0 = _infer_role_from_slide(e2.get("title") or "", bool(pic), int(src), total)
            if (e2.get("role") in {None, "", "content", "custom"}) and role0 != "content":
                e2["role"] = role0
            if not e2.get("figure") and pic is not None and fig_dir is not None:
                try:
                    ext = (pic.image.ext or "png").lower()
                    fig_dir.mkdir(parents=True, exist_ok=True)
                    fid = f"ADAPT-FIG-{int(src)}"
                    out_path = fig_dir / f"{fid}.{ext}"
                    out_path.write_bytes(pic.image.blob)
                    w_px, h_px = pic.image.size if pic.image.size else (0, 0)
                    if fid not in existing_ids:
                        figs.append(
                            {
                                "id": fid,
                                "type": "figure",
                                "label": f"Figure from starting slide {int(src)}",
                                "caption": "",
                                "page": None,
                                "file": str(out_path),
                                "pixel_size": [int(w_px), int(h_px)],
                                "method": "carried_over_from_starting_deck",
                                "redrawable": False,
                                "redraw_reason": "inherited from the starting deck",
                            }
                        )
                        existing_ids.add(fid)
                    e2["figure"] = {
                        "id": fid,
                        "caption": f"Figure carried over from starting slide {int(src)}",
                        "placement": "right",
                        "source_note": f"starting slide {int(src)}",
                        "evidence": [str(x) for x in (e2.get("evidence") or [])],
                    }
                except Exception:
                    pass
        seeded.append(e2)
    return seeded


def _drop_slide(prs, slide) -> None:
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        if int(sldId.get("id")) == int(slide.slide_id):
            rId = sldId.get(qn("r:id"))
            sldIdLst.remove(sldId)
            try:
                prs.part.drop_rel(rId)
            except Exception:
                pass
            return


def _reorder_slides(prs, ordered_slides: list) -> None:
    sldIdLst = prs.slides._sldIdLst
    by_id = {int(el.get("id")): el for el in list(sldIdLst)}
    desired_ids = [int(s.slide_id) for s in ordered_slides]
    remaining = [int(el.get("id")) for el in list(sldIdLst) if int(el.get("id")) not in desired_ids]
    for el in list(sldIdLst):
        sldIdLst.remove(el)
    for sid in desired_ids + remaining:
        if sid in by_id:
            sldIdLst.append(by_id[sid])


def _resolve_template_profile(brief: dict[str, Any], work_dir: str | Path, template_path: str | None) -> tuple[dict[str, Any], str]:
    """Return (profile, actual_template_path) for build mode."""
    work = Path(work_dir)
    if template_path and Path(template_path).is_file():
        cached = work / "template_profile.json"
        prof = None
        if cached.is_file():
            try:
                import json as _json
                prof = _json.loads(cached.read_text(encoding="utf-8"))
            except Exception:
                prof = None
        if not prof or prof.get("sha256") != _sha256_quick(template_path):
            prof = profile_template(template_path)
            from .core import write_json
            write_json(cached, prof)
        return prof, str(template_path)
    fallback = work / "default_template.pptx"
    make_default_template(fallback)
    prof = profile_template(fallback)
    from .core import write_json
    write_json(work / "default_template_profile.json", prof)
    return prof, str(fallback)


def _sha256_quick(path: str | Path) -> str | None:
    from .core import sha256_file
    return sha256_file(path)


def build_deck(
    plan: dict[str, Any],
    brief: dict[str, Any],
    evidence_index: dict[str, Any],
    figure_index: dict[str, Any],
    work_dir: str | Path,
    output_dir: str | Path,
    *,
    label: str = "initial",
    reason: str = "",
) -> dict[str, Any]:
    """Build or edit the deck and write <output>/presentation.pptx.

    Returns a result dict with events, exceptions, per-slide records and the
    template profile/fingerprint for compliance checks.
    """
    _require_pptx()
    plan = normalise_plan(plan, brief)
    work = Path(work_dir)
    out = Path(output_dir)
    out.mkdir(parents=True, exist_ok=True)
    units_by_id = index_units_by_id(evidence_index)
    events: list[dict[str, Any]] = []
    exceptions: list[dict[str, Any]] = []
    slide_events: list[dict[str, Any]] = []

    mode = plan.get("mode") or brief.get("mode") or "build"
    slides_plan = plan.get("slides") or []
    locked = {int(x) for x in (plan.get("locked_slides") or brief.get("workorder", {}).get("interpreted", {}).get("locked_slides") or [])}
    target_template = plan.get("template") or (brief.get("template") or {}).get("path")
    starting_deck_path = plan.get("starting_deck") or (brief.get("starting_deck") or {}).get("path")
    # adapt mode with a distinct supplied target template: rebuild every slide on the
    # target template, seeding text that the plan left empty from the starting deck.
    adapt_to_template = bool(
        mode == "adapt"
        and target_template
        and Path(target_template).is_file()
        and starting_deck_path
        and Path(starting_deck_path).is_file()
        and Path(target_template).resolve() != Path(starting_deck_path).resolve()
    )
    build_mode = mode
    if adapt_to_template:
        slides_plan = _seed_from_starting_deck(slides_plan, str(starting_deck_path), plan, figure_index=figure_index, work_dir=work, units_by_id=units_by_id)
        build_mode = "build"

    if build_mode in {"edit", "adapt"}:
        starting_path = plan.get("starting_deck") or (brief.get("starting_deck") or {}).get("path")
        if not starting_path or not Path(starting_path).is_file():
            raise DeckBuildError(f"edit/adapt mode requires an existing starting deck; got {starting_path!r}")
        profile = profile_template(starting_path)
        from .core import write_json
        write_json(work / "build_template_profile.json", profile)
        build_template_path = str(starting_path)
        prs = Presentation(str(starting_path))
        base_slides = list(prs.slides)
        base_count = len(base_slides)
        layouts = list(prs.slide_layouts)
        layout_infos = {l["index"]: l for l in profile.get("layouts", [])}
        source_to_obj = {i + 1: base_slides[i] for i in range(base_count)}

        referenced = {}
        for entry in slides_plan:
            edit = entry.get("edit") or {}
            src = edit.get("source_slide")
            if src and edit.get("action") != "remove":
                referenced[int(src)] = entry
        drop_unreferenced = bool(plan.get("drop_unreferenced"))
        # 1) mutate referenced slides
        ordered: list[tuple[dict[str, Any] | None, Any]] = []
        for entry in slides_plan:
            edit = entry.get("edit") or {}
            action = str(edit.get("action") or "update")
            src = edit.get("source_slide")
            if action == "remove":
                continue
            if src:
                src = int(src)
                slide_obj = source_to_obj.get(src)
                if slide_obj is None:
                    exceptions.append({"code": "EDIT_SOURCE_SLIDE_MISSING", "severity": "error", "message": f"edit.source_slide={src} not found in starting deck ({base_count} slides).", "effect": "Slide skipped.", "mitigation": "Fix plan source_slide mapping.", "where": f"build:slide{entry.get('index')}"})
                    continue
                layout_name = slide_obj.slide_layout.name if slide_obj.slide_layout is not None else ""
                layout_info = next((l for l in profile.get("layouts", []) if l["name"] == layout_name), None) or layout_infos.get(0)
                if src not in locked:
                    ev = mutate_existing_slide(slide_obj, entry, plan, profile, layout_info, figure_index, units_by_id, entry.get("index"), events)
                    ev["source_slide"] = src
                    ev["changed"] = bool(ev.get("fields"))
                    slide_events.append(ev)
                else:
                    slide_events.append({"index": entry.get("index"), "role": entry.get("role"), "source_slide": src, "changed": False, "fields": ["locked_keep"], "autofit": [], "warnings": []})
                ordered.append((entry, slide_obj))
            else:
                ordered.append((entry, None))
        # 2) new slides
        page_total_preview = len(ordered) + (0 if drop_unreferenced else max(0, base_count - len(referenced)))
        for pos, (entry, slide_obj) in enumerate(ordered):
            if slide_obj is None:
                needs_fig = bool(entry.get("figure"))
                layout_info = choose_layout(profile, entry, needs_fig)
                layout_obj = layouts[int(layout_info["index"])]
                new_slide = prs.slides.add_slide(layout_obj)
                ev = build_slide_content(new_slide, entry, plan, profile, layout_info, figure_index, units_by_id, entry.get("index") or (pos + 1), page_total_preview, events)
                ev["source_slide"] = None
                ev["changed"] = True
                slide_events.append(ev)
                ordered[pos] = (entry, new_slide)
        # 3) unreferenced starting slides
        if not drop_unreferenced:
            for src in range(1, base_count + 1):
                if src in referenced:
                    continue
                slide_obj = source_to_obj[src]
                ordered.append((None, slide_obj))
                slide_events.append({"index": None, "role": "untouched", "source_slide": src, "changed": False, "fields": [], "autofit": [], "warnings": []})
        # 4) reorder and drop unreferenced
        ordered_slides = [s for _, s in ordered]
        for src, slide_obj in source_to_obj.items():
            if src not in referenced and drop_unreferenced:
                _drop_slide(prs, slide_obj)
        _reorder_slides(prs, ordered_slides)
        if drop_unreferenced:
            dropped = [src for src in range(1, base_count + 1) if src not in referenced]
            if dropped:
                events.append({"kind": "slides_dropped", "source_slides": dropped})
        final_slide_count = len(ordered_slides)
        # attach output indices
        for i, ev in enumerate(slide_events, start=1):
            ev["index"] = i
    else:
        template_path = plan.get("template") or (brief.get("template") or {}).get("path")
        profile, actual_template = _resolve_template_profile(brief, work, template_path)
        from .core import write_json as _write_json
        _write_json(work / "build_template_profile.json", profile)
        build_template_path = str(actual_template)
        if adapt_to_template:
            events.append({"kind": "adapt_on_target_template", "template": str(actual_template), "starting_deck": str(starting_deck_path)})
            exceptions.append(
                {
                    "code": "ADAPT_ON_TARGET_TEMPLATE",
                    "severity": "info",
                    "message": f"Adapt mode rebuilt {len(slides_plan)} slide(s) on the target template {Path(actual_template).name}; empty plan fields were seeded from the starting deck.",
                    "effect": "Deck inherits the target template master/layouts/theme; original slide mapping is kept in edit.source_slide.",
                    "mitigation": "Verify seeded text and evidence ids in content_map before delivery.",
                    "where": "build",
                }
            )
        prs = Presentation(str(actual_template))
        layouts = list(prs.slide_layouts)
        # remove slides that came with the template (they are sample pages, not content)
        template_slide_count = len(prs.slides)
        for slide in list(prs.slides):
            _drop_slide(prs, slide)
        if template_slide_count:
            events.append({"kind": "template_slides_removed", "count": template_slide_count})
            exceptions.append({"code": "TEMPLATE_SAMPLE_SLIDES_REMOVED", "severity": "info", "message": f"Template contained {template_slide_count} pre-existing slide(s); they were removed so the deck contains only the planned slides.", "effect": "Template master/layouts/theme are kept.", "mitigation": "If a template page had to be kept, add it to the plan or supply a clean template.", "where": "build"})
        total = len(slides_plan)
        use_studio = build_mode == "build" and not adapt_to_template and str(plan.get("visual_engine") or "studio").lower() == "studio"
        if use_studio:
            from .studio import build_studio_slide
            plan["_studio_slide_width"] = int(prs.slide_width)
            plan["_studio_slide_height"] = int(prs.slide_height)
            events.append({"kind": "visual_engine", "engine": "studio-v4"})
        for i, entry in enumerate(slides_plan, start=1):
            needs_fig = bool(entry.get("figure"))
            layout_info = choose_layout(profile, entry, needs_fig)
            layout_obj = layouts[int(layout_info["index"])]
            slide = prs.slides.add_slide(layout_obj)
            if use_studio:
                ev = build_studio_slide(slide, entry, plan, profile, layout_info, figure_index, units_by_id, i, total, events)
            else:
                ev = build_slide_content(slide, entry, plan, profile, layout_info, figure_index, units_by_id, i, total, events)
            ev["source_slide"] = (entry.get("edit") or {}).get("source_slide") if adapt_to_template else None
            ev["changed"] = True
            slide_events.append(ev)
        final_slide_count = len(list(prs.slides))

    # ---- save & record -----------------------------------------------------
    target = out / "presentation.pptx"
    tmp_target = out / ".presentation.building.pptx"
    prs.save(str(tmp_target))
    import os
    os.replace(tmp_target, target)

    # post-build exceptions from autofit/overflow warnings
    for ev in slide_events:
        for w in ev.get("warnings", []):
            mitigation = "Replace the blank figure with source-backed text/table or a verified figure, then rebuild." if "blank/near-blank" in w else "Shorten text, rebalance the exhibit and text, or split the slide, then rebuild."
            exceptions.append({"code": "LAYOUT_WARNING", "severity": "warning", "message": w, "effect": "Layout may be crowded or an exhibit unusable on this slide.", "mitigation": mitigation, "where": f"slide {ev.get('index')}"})
        for af in ev.get("autofit", []):
            if af.get("shrunk"):
                exceptions.append({"code": "FONT_AUTOSHRINK", "severity": "info", "message": f"Bullets shrank from {af.get('base_pt')}pt to {af.get('size_pt')}pt to fit the box on slide {ev.get('index')}.", "effect": "Body text is smaller than the template body size on this slide.", "mitigation": "Shorten bullets to keep the template size.", "where": f"slide {ev.get('index')}"})

    return {
        "pptx_path": str(target),
        "mode": mode,
        "label": label,
        "reason": reason,
        "built_at": now_iso(),
        "slide_count": final_slide_count,
        "slide_events": slide_events,
        "events": events,
        "exceptions": exceptions,
        "template_profile": profile,
        "template_fingerprint": profile.get("fingerprint") if profile else None,
        "build_template_path": build_template_path,
        "locked_slides": sorted(locked),
        "effective_plan": (dict(plan, slides=slides_plan) if adapt_to_template else plan),
    }
