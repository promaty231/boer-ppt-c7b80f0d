#!/usr/bin/env python3
"""Template-preserving & starting-deck-aware editable Academic PPTX builder.

Supports:
1. Primary engine: python-pptx (preserves full slide masters, layouts, theme
   colors/fonts, logos, footers, and supports surgical starting-deck editing).
2. Pure-stdlib OOXML fallback engine (produces valid, editable .pptx with
   native text frames, native tables, embedded images, and speaker notes even
   when python-pptx is unavailable).

Also emits deterministic companion artifacts:
- evidence_map.json / evidence_map.md
- speaker_notes.md
- build_manifest.json
"""

from __future__ import annotations

import argparse
import io
import json
import math
import re
import struct
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.sax.saxutils import escape as xml_escape

EMU_PER_INCH = 914400
EMU_PER_PT = 12700

DEFAULT_PALETTE = {
    "primary": "#1B365D",     # Deep academic navy
    "secondary": "#2B6CB0",   # Crisp slate blue
    "accent": "#C05621",      # Warm highlight terracotta
    "bg": "#FFFFFF",
    "surface": "#F4F7FA",
    "border": "#D5DFE8",
    "text": "#1A202C",
    "muted": "#4A5568",
    "table_alt": "#F7FAFC",
    "highlight_bg": "#EBF4FF",
}


def visual_char_units(text: str) -> float:
    """Estimate character width in em-units (CJK full-width=1.0, Latin=0.54)."""
    units = 0.0
    for ch in text:
        code = ord(ch)
        if (
            0x4E00 <= code <= 0x9FFF
            or 0x3000 <= code <= 0x303F
            or 0xFF00 <= code <= 0xFFEF
            or 0x3400 <= code <= 0x4DBF
        ):
            units += 1.0
        elif ch.isupper():
            units += 0.62
        elif ch in "il1.,:;!|'\" ":
            units += 0.34
        else:
            units += 0.54
    return units


def estimate_wrapped_lines(text: str, width_in: float, font_pt: float) -> int:
    if not text.strip():
        return 1
    usable_pt = max(width_in * 72.0 - 12.0, 36.0)
    max_units = max(usable_pt / max(font_pt, 8.0), 4.0)
    total_lines = 0
    for para in text.splitlines():
        units = visual_char_units(para)
        total_lines += max(1, math.ceil(units / max_units))
    return total_lines


def fit_title_font_pt(title: str, width_in: float, max_lines: int = 2, start_pt: float = 24.0, min_pt: float = 18.0) -> float:
    pt = start_pt
    while pt > min_pt and estimate_wrapped_lines(title, width_in, pt) > max_lines:
        pt -= 1.0
    return pt


def fit_bullets_font_pt(bullets: List[Dict[str, Any]], width_in: float, height_in: float, start_pt: float = 16.0, min_pt: float = 12.5) -> float:
    pt = start_pt
    while pt >= min_pt:
        total_pt_h = 0.0
        for b in bullets:
            main_txt = (b.get("bold_prefix", "") + " " + b.get("text", "")).strip()
            lines = estimate_wrapped_lines(main_txt, width_in - 0.25, pt)
            total_pt_h += lines * (pt * 1.28) + 7.0
            for sub in b.get("subpoints", []):
                sub_pt = max(pt - 1.5, 11.5)
                slines = estimate_wrapped_lines(str(sub), width_in - 0.55, sub_pt)
                total_pt_h += slines * (sub_pt * 1.25) + 4.0
        if total_pt_h <= height_in * 72.0 * 0.94:
            return pt
        pt -= 0.5
    return min_pt


def normalize_bullets(raw_bullets: Any) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    if not raw_bullets:
        return out
    for item in raw_bullets:
        if isinstance(item, str):
            out.append({"bold_prefix": "", "text": item.strip(), "subpoints": []})
        elif isinstance(item, dict):
            out.append({
                "bold_prefix": str(item.get("bold_prefix", "")).strip(),
                "text": str(item.get("text", "")).strip(),
                "subpoints": [str(s).strip() for s in item.get("subpoints", []) if str(s).strip()],
            })
    return out


def format_speaker_notes(notes_obj: Any) -> Tuple[str, int]:
    if isinstance(notes_obj, str):
        return notes_obj.strip(), 0
    if not isinstance(notes_obj, dict):
        return "", 0
    parts: List[str] = []
    sec = int(notes_obj.get("time_budget_sec", 0) or 0)
    if notes_obj.get("transition"):
        parts.append(f"[Transition] {notes_obj['transition'].strip()}")
    if notes_obj.get("emphasis_and_conditions"):
        parts.append(f"[Key Emphasis & Conditions] {notes_obj['emphasis_and_conditions'].strip()}")
    if notes_obj.get("narrative"):
        parts.append(f"[Narrative] {notes_obj['narrative'].strip()}")
    if sec > 0:
        parts.append(f"[Time Budget] ~{sec}s ({sec / 60.0:.1f} min)")
    if notes_obj.get("qa_backup"):
        parts.append(f"[Q&A Backup Evidence] {notes_obj['qa_backup'].strip()}")
    return "\n\n".join(parts), sec


def format_provenance_footer(slide: Dict[str, Any]) -> str:
    if slide.get("provenance_footer"):
        return str(slide["provenance_footer"]).strip()
    evs = slide.get("evidence_mapping", [])
    if not evs:
        return ""
    refs: List[str] = []
    for ev in evs[:4]:
        chunks = []
        if ev.get("section"):
            chunks.append(str(ev["section"]))
        if ev.get("figure_or_table_id"):
            chunks.append(str(ev["figure_or_table_id"]))
        if ev.get("page") is not None:
            chunks.append(f"p.{ev['page']}")
        if chunks:
            refs.append(" ".join(chunks))
    return "Source: " + "; ".join(refs) if refs else ""


def get_image_size(path: Path) -> Tuple[int, int]:
    """Read PNG or JPEG pixel dimensions without requiring external libs."""
    try:
        from PIL import Image  # type: ignore
        with Image.open(path) as im:
            return im.size
    except Exception:
        pass
    data = path.read_bytes()
    if data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) >= 24:
        w, h = struct.unpack(">II", data[16:24])
        return int(w), int(h)
    if data[:2] == b"\xff\xd8":
        i = 2
        while i + 9 < len(data):
            if data[i] != 0xFF:
                break
            marker = data[i + 1]
            length = struct.unpack(">H", data[i + 2 : i + 4])[0]
            if marker in (0xC0, 0xC1, 0xC2):
                h, w = struct.unpack(">HH", data[i + 5 : i + 9])
                return int(w), int(h)
            i += 2 + length
    return 800, 600


def fit_rect_aspect(box_l: float, box_t: float, box_w: float, box_h: float, img_w: int, img_h: int) -> Tuple[float, float, float, float]:
    if img_w <= 0 or img_h <= 0:
        return box_l, box_t, box_w, box_h
    aspect = img_w / float(img_h)
    box_aspect = box_w / max(box_h, 0.01)
    if aspect >= box_aspect:
        w = box_w
        h = w / aspect
    else:
        h = box_h
        w = h * aspect
    l = box_l + (box_w - w) / 2.0
    t = box_t + (box_h - h) / 2.0
    return l, t, w, h


def hex_to_rgb_tuple(hex_color: str) -> Tuple[int, int, int]:
    h = hex_color.lstrip("#")
    if len(h) != 6:
        return (27, 54, 93)
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def resolve_palette(plan: Dict[str, Any], template_spec: Optional[Dict[str, Any]]) -> Dict[str, str]:
    pal = dict(DEFAULT_PALETTE)
    if template_spec:
        tinfo = template_spec.get("template") or template_spec.get("starting_deck") or {}
        tc = tinfo.get("theme_colors", {})
        if tc.get("dk2"):
            pal["primary"] = tc["dk2"]
        elif tc.get("accent1"):
            pal["primary"] = tc["accent1"]
        if tc.get("accent1"):
            pal["secondary"] = tc["accent1"]
        if tc.get("accent2"):
            pal["accent"] = tc["accent2"]
        if tc.get("dk1"):
            pal["text"] = tc["dk1"]
        if tc.get("lt2"):
            pal["surface"] = tc["lt2"]
    for k, v in (plan.get("theme_override") or {}).items():
        if isinstance(v, str) and re.fullmatch(r"#[0-9A-Fa-f]{6}", v):
            pal[k] = v
    return pal


def resolve_font_name(plan: Dict[str, Any], template_spec: Optional[Dict[str, Any]]) -> Tuple[str, List[Dict[str, Any]]]:
    subs: List[Dict[str, Any]] = []
    if plan.get("font_family"):
        return str(plan["font_family"]), subs
    lang = str(plan.get("language", "en")).lower()
    if template_spec:
        tinfo = template_spec.get("template") or template_spec.get("starting_deck") or {}
        fr = tinfo.get("font_resolution", {})
        if lang.startswith("zh") and fr.get("cjk_recommended"):
            rec = fr["cjk_recommended"]
            if rec.get("substituted"):
                subs.append(rec)
            return rec.get("resolved", "Noto Sans CJK SC"), subs
        if fr.get("latin_minor"):
            rec = fr["latin_minor"]
            if rec.get("substituted"):
                subs.append(rec)
            return rec.get("resolved", "DejaVu Sans"), subs
        fb = template_spec.get("fallback_default", {}).get("recommended_font")
        if fb:
            if fb.get("substituted"):
                subs.append(fb)
            return fb.get("resolved", "DejaVu Sans"), subs
    return ("Noto Sans CJK SC" if lang.startswith("zh") else "DejaVu Sans"), subs


# ---------------------------------------------------------------------------
# Primary Engine: python-pptx (template-preserving + starting-deck surgical edit)
# ---------------------------------------------------------------------------

def build_with_python_pptx(
    plan: Dict[str, Any],
    output_pptx: Path,
    template_path: Optional[Path],
    starting_deck_path: Optional[Path],
    template_spec: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    from pptx import Presentation  # type: ignore
    from pptx.dml.color import RGBColor  # type: ignore
    from pptx.enum.shapes import MSO_SHAPE  # type: ignore
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore

    palette = resolve_palette(plan, template_spec)
    font_name, font_subs = resolve_font_name(plan, template_spec)
    change_records: List[Dict[str, Any]] = list(plan.get("change_records") or [])

    def rgb(hex_c: str):
        r, g, b = hex_to_rgb_tuple(hex_c)
        return RGBColor(r, g, b)

    is_starting_deck = bool(starting_deck_path and starting_deck_path.exists())
    if is_starting_deck:
        prs = Presentation(str(starting_deck_path))
        mode = "adapt_starting_deck"
    elif template_path and template_path.exists():
        prs = Presentation(str(template_path))
        mode = "create_from_template"
        # Cleanly remove template sample slides while keeping masters/layouts/theme
        sld_id_lst = prs.slides._sldIdLst
        for sld_id in list(sld_id_lst):
            r_id = sld_id.rId
            prs.part.drop_rel(r_id)
            sld_id_lst.remove(sld_id)
        change_records.append({
            "action": "template_initialized",
            "detail": f"Loaded template {template_path.name} preserving slide masters/layouts/theme; cleared sample slides.",
        })
    else:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        mode = "create_fresh"

    slide_w_in = prs.slide_width / float(EMU_PER_INCH)
    slide_h_in = prs.slide_height / float(EMU_PER_INCH)
    footer_top_in = slide_h_in - 0.50

    def pick_layout(slide_cfg: Dict[str, Any]):
        if slide_cfg.get("layout_index") is not None:
            idx = int(slide_cfg["layout_index"])
            if 0 <= idx < len(prs.slide_layouts):
                return prs.slide_layouts[idx]
        if slide_cfg.get("layout_name"):
            target = str(slide_cfg["layout_name"]).lower()
            for lay in prs.slide_layouts:
                if lay.name.lower() == target:
                    return lay
        role = str(slide_cfg.get("role", "")).lower()
        if role == "title":
            for lay in prs.slide_layouts:
                if "title slide" in lay.name.lower() or "cover" in lay.name.lower() or "封面" in lay.name:
                    return lay
            return prs.slide_layouts[0]
        # Prefer Blank or Title Only for precise non-overlapping academic layouts while preserving master footer/theme
        for kw in ["title only", "仅标题", "blank", "空白"]:
            for lay in prs.slide_layouts:
                if kw in lay.name.lower():
                    return lay
        return prs.slide_layouts[min(1, len(prs.slide_layouts) - 1)]

    def set_run_style(run, pt: float, bold: bool = False, color_hex: Optional[str] = None, italic: bool = False):
        run.font.name = font_name
        run.font.size = Pt(pt)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = rgb(color_hex or palette["text"])

    def add_textbox(slide, l: float, t: float, w: float, h: float):
        tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.06)
        tf.margin_right = Inches(0.06)
        tf.margin_top = Inches(0.04)
        tf.margin_bottom = Inches(0.04)
        return tb, tf

    def render_visual(slide, visual: Dict[str, Any], l: float, t: float, w: float, h: float):
        vtype = str(visual.get("type", "none")).lower()
        caption_h = 0.42 if (visual.get("caption") or visual.get("source_ref")) else 0.0
        body_h = max(h - caption_h - 0.05, 1.0)

        if vtype == "image" and visual.get("path") and Path(visual["path"]).exists():
            img_path = Path(visual["path"])
            iw, ih = get_image_size(img_path)
            il, it, iw_in, ih_in = fit_rect_aspect(l, t, w, body_h, iw, ih)
            slide.shapes.add_picture(str(img_path), Inches(il), Inches(it), width=Inches(iw_in), height=Inches(ih_in))
        elif vtype == "image":
            # Honest placeholder if image missing
            box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(body_h))
            box.fill.solid()
            box.fill.fore_color.rgb = rgb(palette["surface"])
            box.line.color.rgb = rgb(palette["border"])
            tf = box.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = f"[Figure unavailable for direct extraction: {visual.get('source_ref', 'see paper')}]"
            set_run_style(r, 12.0, italic=True, color_hex=palette["muted"])
        elif vtype == "table":
            headers = [str(c) for c in visual.get("headers", [])]
            rows = [[str(c) for c in r] for r in visual.get("rows", [])]
            if headers and rows:
                nrows = len(rows) + 1
                ncols = len(headers)
                tbl_shape = slide.shapes.add_table(nrows, ncols, Inches(l), Inches(t), Inches(w), Inches(min(body_h, 0.42 * nrows + 0.15)))
                tbl = tbl_shape.table
                # Proportional column widths
                col_weights = []
                for ci in range(ncols):
                    max_u = max([visual_char_units(headers[ci])] + [visual_char_units(r[ci]) if ci < len(r) else 2.0 for r in rows])
                    col_weights.append(max(max_u, 4.0))
                total_w = sum(col_weights)
                for ci, cw in enumerate(col_weights):
                    tbl.columns[ci].width = Inches(w * (cw / total_w))

                cell_pt = 11.5 if ncols <= 5 and nrows <= 6 else 10.5
                hl_rows = set(int(x) for x in visual.get("highlight_rows", []))
                for ci, htxt in enumerate(headers):
                    cell = tbl.cell(0, ci)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = rgb(palette["primary"])
                    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                    p = cell.text_frame.paragraphs[0]
                    p.alignment = PP_ALIGN.CENTER if ci > 0 else PP_ALIGN.LEFT
                    r = p.add_run()
                    r.text = htxt
                    set_run_style(r, cell_pt, bold=True, color_hex="#FFFFFF")
                for ri, row in enumerate(rows):
                    is_hl = ri in hl_rows
                    bg_hex = palette["highlight_bg"] if is_hl else (palette["table_alt"] if ri % 2 == 1 else "#FFFFFF")
                    for ci in range(ncols):
                        val = row[ci] if ci < len(row) else ""
                        cell = tbl.cell(ri + 1, ci)
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = rgb(bg_hex)
                        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                        p = cell.text_frame.paragraphs[0]
                        p.alignment = PP_ALIGN.CENTER if ci > 0 else PP_ALIGN.LEFT
                        r = p.add_run()
                        r.text = val
                        set_run_style(r, cell_pt, bold=is_hl, color_hex=palette["primary"] if is_hl else palette["text"])
        elif vtype == "metric_cards":
            cards = visual.get("cards", [])[:4]
            if cards:
                gap = 0.14
                ch = (body_h - gap * (len(cards) - 1)) / len(cards)
                for idx, card in enumerate(cards):
                    ct = t + idx * (ch + gap)
                    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(l), Inches(ct), Inches(w), Inches(ch))
                    sh.fill.solid()
                    sh.fill.fore_color.rgb = rgb(palette["surface"])
                    sh.line.color.rgb = rgb(palette["secondary"])
                    tf = sh.text_frame
                    tf.word_wrap = True
                    p0 = tf.paragraphs[0]
                    r0 = p0.add_run()
                    r0.text = f"{card.get('value', '')}  "
                    set_run_style(r0, 18.0, bold=True, color_hex=palette["primary"])
                    r1 = p0.add_run()
                    r1.text = str(card.get("label", ""))
                    set_run_style(r1, 13.0, bold=True, color_hex=palette["text"])
                    if card.get("detail"):
                        p1 = tf.add_paragraph()
                        r2 = p1.add_run()
                        r2.text = str(card["detail"])
                        set_run_style(r2, 11.5, color_hex=palette["muted"])
        elif vtype == "pipeline_steps":
            steps = visual.get("steps", [])[:5]
            if steps:
                gap = 0.12
                sh_h = (body_h - gap * (len(steps) - 1)) / len(steps)
                for idx, st in enumerate(steps):
                    st_t = t + idx * (sh_h + gap)
                    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(l), Inches(st_t), Inches(w), Inches(sh_h))
                    box.fill.solid()
                    box.fill.fore_color.rgb = rgb(palette["surface"])
                    box.line.color.rgb = rgb(palette["primary"])
                    tf = box.text_frame
                    tf.word_wrap = True
                    p = tf.paragraphs[0]
                    r0 = p.add_run()
                    r0.text = f"Step {st.get('step', idx + 1)} · {st.get('title', '')}: "
                    set_run_style(r0, 12.5, bold=True, color_hex=palette["primary"])
                    r1 = p.add_run()
                    r1.text = str(st.get("detail", ""))
                    set_run_style(r1, 11.5, color_hex=palette["text"])
        elif vtype == "two_column_compare":
            col_gap = 0.20
            col_w = (w - col_gap) / 2.0
            for ci, (tk, pk, border_c) in enumerate([
                ("left_title", "left_points", palette["muted"]),
                ("right_title", "right_points", palette["secondary"]),
            ]):
                cl = l + ci * (col_w + col_gap)
                box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cl), Inches(t), Inches(col_w), Inches(body_h))
                box.fill.solid()
                box.fill.fore_color.rgb = rgb(palette["surface"])
                box.line.color.rgb = rgb(border_c)
                tf = box.text_frame
                tf.word_wrap = True
                p0 = tf.paragraphs[0]
                r0 = p0.add_run()
                r0.text = str(visual.get(tk, ""))
                set_run_style(r0, 14.0, bold=True, color_hex=palette["primary"])
                for pt_txt in visual.get(pk, [])[:5]:
                    pp = tf.add_paragraph()
                    pp.space_before = Pt(4)
                    rr = pp.add_run()
                    rr.text = f"• {pt_txt}"
                    set_run_style(rr, 12.5, color_hex=palette["text"])

        # Caption & Evidence-Type Tag
        if caption_h > 0:
            ev_tag = visual.get("evidence_type", "")
            if vtype == "pipeline_steps" and not ev_tag:
                ev_tag = "conceptual_diagram_from_text"
            tag_str = f"[{ev_tag.replace('_', ' ')}] " if ev_tag else ""
            src_str = f"{visual.get('source_ref', '')}: " if visual.get("source_ref") else ""
            unit_str = f" ({visual['unit_note']})" if visual.get("unit_note") else ""
            cap_text = f"{tag_str}{src_str}{visual.get('caption', '')}{unit_str}".strip()
            _, ctf = add_textbox(slide, l, t + body_h + 0.04, w, caption_h)
            cp = ctf.paragraphs[0]
            cr = cp.add_run()
            cr.text = cap_text[:220]
            set_run_style(cr, 10.5, italic=True, color_hex=palette["muted"])

    def populate_slide_content(slide, slide_cfg: Dict[str, Any], clear_existing: bool = False):
        if clear_existing:
            for sh in list(slide.shapes):
                if not sh.is_placeholder:
                    sp = sh._element
                    sp.getparent().remove(sp)

        role = str(slide_cfg.get("role", "content")).lower()
        margin_x = 0.60
        usable_w = slide_w_in - 2 * margin_x

        if role == "title":
            # Accent top bar (only if fresh deck without template master branding)
            if mode == "create_fresh":
                bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(slide_w_in), Inches(0.18))
                bar.fill.solid()
                bar.fill.fore_color.rgb = rgb(palette["primary"])
                bar.line.fill.background()

            title_txt = str(slide_cfg.get("action_title") or plan.get("deck_title", "Academic Presentation"))
            sub_txt = str(slide_cfg.get("subtitle") or plan.get("subtitle", ""))
            meta_parts = [p for p in [plan.get("authors"), plan.get("affiliation"), plan.get("venue_or_date")] if p]
            meta_txt = str(slide_cfg.get("meta") or " | ".join(meta_parts))

            # Use template title/subtitle placeholders when available
            used_title_ph = False
            used_sub_ph = False
            if slide.shapes.title:
                slide.shapes.title.text_frame.clear()
                p = slide.shapes.title.text_frame.paragraphs[0]
                r = p.add_run()
                r.text = title_txt
                set_run_style(r, fit_title_font_pt(title_txt, usable_w, max_lines=3, start_pt=30.0, min_pt=22.0), bold=True, color_hex=palette["primary"])
                used_title_ph = True
            for ph in slide.placeholders:
                if ph.placeholder_format.idx == 1 and not used_sub_ph:
                    ph.text_frame.clear()
                    p = ph.text_frame.paragraphs[0]
                    r = p.add_run()
                    r.text = "\n".join(x for x in [sub_txt, meta_txt] if x)
                    set_run_style(r, 15.0, color_hex=palette["muted"])
                    used_sub_ph = True

            if not used_title_ph:
                _, ttf = add_textbox(slide, margin_x, 1.55, usable_w, 1.85)
                p = ttf.paragraphs[0]
                r = p.add_run()
                r.text = title_txt
                set_run_style(r, fit_title_font_pt(title_txt, usable_w, max_lines=3, start_pt=30.0, min_pt=22.0), bold=True, color_hex=palette["primary"])
            if not used_sub_ph and (sub_txt or meta_txt):
                _, stf = add_textbox(slide, margin_x, 3.60, usable_w, 1.60)
                if sub_txt:
                    p0 = stf.paragraphs[0]
                    r0 = p0.add_run()
                    r0.text = sub_txt
                    set_run_style(r0, 17.0, color_hex=palette["secondary"])
                if meta_txt:
                    p1 = stf.add_paragraph() if sub_txt else stf.paragraphs[0]
                    p1.space_before = Pt(12)
                    r1 = p1.add_run()
                    r1.text = meta_txt
                    set_run_style(r1, 13.5, color_hex=palette["muted"])
        else:
            # Content slide header
            top_y = 0.30
            if slide_cfg.get("kicker"):
                _, ktf = add_textbox(slide, margin_x, top_y, usable_w, 0.28)
                kp = ktf.paragraphs[0]
                kr = kp.add_run()
                kr.text = str(slide_cfg["kicker"]).upper()
                set_run_style(kr, 10.5, bold=True, color_hex=palette["secondary"])
                top_y += 0.26

            title_txt = str(slide_cfg.get("action_title", ""))
            t_pt = fit_title_font_pt(title_txt, usable_w, max_lines=2, start_pt=23.0, min_pt=18.0)
            t_lines = estimate_wrapped_lines(title_txt, usable_w, t_pt)
            title_h = 0.52 if t_lines == 1 else 0.86

            if slide.shapes.title and slide.shapes.title.top / EMU_PER_INCH < 1.2:
                slide.shapes.title.text_frame.clear()
                tp = slide.shapes.title.text_frame.paragraphs[0]
                tr = tp.add_run()
                tr.text = title_txt
                set_run_style(tr, t_pt, bold=True, color_hex=palette["primary"])
                body_top = max(top_y + title_h + 0.14, (slide.shapes.title.top + slide.shapes.title.height) / EMU_PER_INCH + 0.12)
            else:
                _, ttf = add_textbox(slide, margin_x, top_y, usable_w, title_h)
                tp = ttf.paragraphs[0]
                tr = tp.add_run()
                tr.text = title_txt
                set_run_style(tr, t_pt, bold=True, color_hex=palette["primary"])
                body_top = top_y + title_h + 0.14

            # Subtle divider rule for fresh decks
            if mode == "create_fresh":
                rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(margin_x), Inches(body_top - 0.08), Inches(usable_w), Inches(0.025))
                rule.fill.solid()
                rule.fill.fore_color.rgb = rgb(palette["border"])
                rule.line.fill.background()

            # Reserve provenance footer strip safely above template footer
            prov_text = format_provenance_footer(slide_cfg)
            prov_h = 0.30 if prov_text else 0.0
            content_bottom = footer_top_in - prov_h - 0.08
            content_h = max(content_bottom - body_top, 2.2)

            bullets = normalize_bullets(slide_cfg.get("bullets"))
            visual = slide_cfg.get("visual") or {}
            visual2 = slide_cfg.get("visual_secondary") or {}
            has_v1 = bool(visual and str(visual.get("type", "none")).lower() != "none")
            has_v2 = bool(visual2 and str(visual2.get("type", "none")).lower() != "none")

            if has_v1 and has_v2:
                # Two-visual layout (optional compact top bullets)
                vis_top = body_top
                vis_h = content_h
                if bullets:
                    bul_h = min(1.35, content_h * 0.30)
                    _, btf = add_textbox(slide, margin_x, body_top, usable_w, bul_h)
                    b_pt = fit_bullets_font_pt(bullets, usable_w, bul_h, start_pt=14.0, min_pt=12.0)
                    for bi, b in enumerate(bullets):
                        p = btf.paragraphs[0] if bi == 0 else btf.add_paragraph()
                        p.space_after = Pt(4)
                        if b["bold_prefix"]:
                            rb = p.add_run()
                            rb.text = f"▪ {b['bold_prefix']} "
                            set_run_style(rb, b_pt, bold=True, color_hex=palette["primary"])
                            rt = p.add_run()
                            rt.text = b["text"]
                            set_run_style(rt, b_pt, color_hex=palette["text"])
                        else:
                            rt = p.add_run()
                            rt.text = f"▪ {b['text']}"
                            set_run_style(rt, b_pt, color_hex=palette["text"])
                    vis_top = body_top + bul_h + 0.12
                    vis_h = max(content_bottom - vis_top, 1.8)
                half_w = (usable_w - 0.25) / 2.0
                render_visual(slide, visual, margin_x, vis_top, half_w, vis_h)
                render_visual(slide, visual2, margin_x + half_w + 0.25, vis_top, half_w, vis_h)
            elif has_v1 and bullets:
                # Classic academic split: Left claim/bullets (44%), Right evidence visual (53%)
                gap = 0.28
                left_w = usable_w * 0.44
                right_w = usable_w - left_w - gap
                _, btf = add_textbox(slide, margin_x, body_top, left_w, content_h)
                b_pt = fit_bullets_font_pt(bullets, left_w, content_h, start_pt=15.5, min_pt=12.5)
                for bi, b in enumerate(bullets):
                    p = btf.paragraphs[0] if bi == 0 else btf.add_paragraph()
                    p.space_after = Pt(6)
                    if b["bold_prefix"]:
                        rb = p.add_run()
                        rb.text = f"▪ {b['bold_prefix']} "
                        set_run_style(rb, b_pt, bold=True, color_hex=palette["primary"])
                        rt = p.add_run()
                        rt.text = b["text"]
                        set_run_style(rt, b_pt, color_hex=palette["text"])
                    else:
                        rt = p.add_run()
                        rt.text = f"▪ {b['text']}"
                        set_run_style(rt, b_pt, color_hex=palette["text"])
                    for sub in b["subpoints"]:
                        sp = btf.add_paragraph()
                        sp.level = 1
                        sp.space_after = Pt(3)
                        sr = sp.add_run()
                        sr.text = f"  – {sub}"
                        set_run_style(sr, max(b_pt - 1.5, 11.5), color_hex=palette["muted"])
                render_visual(slide, visual, margin_x + left_w + gap, body_top, right_w, content_h)
            elif has_v1:
                render_visual(slide, visual, margin_x, body_top, usable_w, content_h)
            elif bullets:
                _, btf = add_textbox(slide, margin_x, body_top, usable_w, content_h)
                b_pt = fit_bullets_font_pt(bullets, usable_w, content_h, start_pt=17.0, min_pt=13.0)
                for bi, b in enumerate(bullets):
                    p = btf.paragraphs[0] if bi == 0 else btf.add_paragraph()
                    p.space_after = Pt(8)
                    if b["bold_prefix"]:
                        rb = p.add_run()
                        rb.text = f"▪ {b['bold_prefix']} "
                        set_run_style(rb, b_pt, bold=True, color_hex=palette["primary"])
                        rt = p.add_run()
                        rt.text = b["text"]
                        set_run_style(rt, b_pt, color_hex=palette["text"])
                    else:
                        rt = p.add_run()
                        rt.text = f"▪ {b['text']}"
                        set_run_style(rt, b_pt, color_hex=palette["text"])
                    for sub in b["subpoints"]:
                        sp = btf.add_paragraph()
                        sp.level = 1
                        sp.space_after = Pt(4)
                        sr = sp.add_run()
                        sr.text = f"  – {sub}"
                        set_run_style(sr, max(b_pt - 1.5, 12.0), color_hex=palette["muted"])

            if prov_text:
                _, ptf = add_textbox(slide, margin_x, footer_top_in - prov_h, usable_w - 0.8, prov_h)
                pp = ptf.paragraphs[0]
                pr = pp.add_run()
                pr.text = prov_text[:180]
                set_run_style(pr, 9.5, italic=True, color_hex=palette["muted"])

            if mode == "create_fresh":
                _, ntf = add_textbox(slide, slide_w_in - 1.15, footer_top_in - 0.04, 0.55, 0.30)
                np_ = ntf.paragraphs[0]
                np_.alignment = PP_ALIGN.RIGHT
                nr = np_.add_run()
                nr.text = str(slide_cfg.get("slide_index", ""))
                set_run_style(nr, 10.0, color_hex=palette["muted"])

        # Speaker notes
        notes_text, _ = format_speaker_notes(slide_cfg.get("speaker_notes"))
        if notes_text:
            ns = slide.notes_slide
            ntf = ns.notes_text_frame
            ntf.clear()
            ntf.text = notes_text

    # Execute slide creation / starting-deck adaptation
    slides_plan = plan.get("slides", [])
    if is_starting_deck:
        # Handle drops first in descending order
        drop_indices = sorted(
            [int(s["source_slide_index"]) for s in slides_plan if str(s.get("operation", "")).lower() == "drop" and s.get("source_slide_index")],
            reverse=True,
        )
        for d_idx in drop_indices:
            if 1 <= d_idx <= len(prs.slides):
                sld_id = prs.slides._sldIdLst[d_idx - 1]
                prs.part.drop_rel(sld_id.rId)
                prs.slides._sldIdLst.remove(sld_id)
                change_records.append({"action": "drop_slide", "source_slide_index": d_idx, "detail": "Removed redundant/out-of-scope slide."})

        for s_cfg in slides_plan:
            op = str(s_cfg.get("operation", "create")).lower()
            if op == "drop":
                continue
            src_idx = s_cfg.get("source_slide_index")
            if op == "keep" and src_idx and 1 <= int(src_idx) <= len(prs.slides):
                sl = prs.slides[int(src_idx) - 1]
                notes_text, _ = format_speaker_notes(s_cfg.get("speaker_notes"))
                if notes_text:
                    sl.notes_slide.notes_text_frame.text = notes_text
                change_records.append({"action": "keep_slide", "source_slide_index": int(src_idx), "detail": "Retained slide; updated speaker notes if specified."})
            elif op in {"edit", "replace"} and src_idx and 1 <= int(src_idx) <= len(prs.slides):
                sl = prs.slides[int(src_idx) - 1]
                populate_slide_content(sl, s_cfg, clear_existing=(op == "replace"))
                change_records.append({"action": f"{op}_slide", "source_slide_index": int(src_idx), "detail": f"Updated slide '{s_cfg.get('action_title', '')[:60]}'."})
            else:
                lay = pick_layout(s_cfg)
                sl = prs.slides.add_slide(lay)
                populate_slide_content(sl, s_cfg, clear_existing=False)
                change_records.append({"action": "add_slide", "slide_index": len(prs.slides), "detail": f"Added slide '{s_cfg.get('action_title', '')[:60]}'."})
    else:
        for s_cfg in slides_plan:
            if str(s_cfg.get("operation", "")).lower() == "drop":
                continue
            lay = pick_layout(s_cfg)
            sl = prs.slides.add_slide(lay)
            populate_slide_content(sl, s_cfg, clear_existing=False)

    output_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_pptx))
    return {
        "engine": "python-pptx",
        "mode": mode,
        "slide_count": len(prs.slides),
        "width_in": round(slide_w_in, 3),
        "height_in": round(slide_h_in, 3),
        "font_family": font_name,
        "font_substitutions": font_subs,
        "palette": palette,
        "change_records": change_records,
    }


# ---------------------------------------------------------------------------
# Pure-Stdlib OOXML Fallback Engine (100% valid editable PPTX with zero deps)
# ---------------------------------------------------------------------------

def _emu(inches: float) -> int:
    return int(round(inches * EMU_PER_INCH))


def _hex(c: str) -> str:
    return c.lstrip("#").upper()


def _make_paragraph_xml(runs: List[Tuple[str, float, bool, str, bool]], font_name: str, align: str = "l", space_after_pt: float = 4.0) -> str:
    runs_xml = []
    for txt, pt, bold, color_hex, italic in runs:
        sz = int(round(pt * 100))
        b_attr = ' b="1"' if bold else ' b="0"'
        i_attr = ' i="1"' if italic else ' i="0"'
        fn = xml_escape(font_name)
        runs_xml.append(
            f'<a:r><a:rPr lang="en-US" sz="{sz}"{b_attr}{i_attr} dirty="0">'
            f'<a:solidFill><a:srgbClr val="{_hex(color_hex)}"/></a:solidFill>'
            f'<a:latin typeface="{fn}"/><a:ea typeface="{fn}"/><a:cs typeface="{fn}"/>'
            f'</a:rPr><a:t>{xml_escape(txt)}</a:t></a:r>'
        )
    spc = int(round(space_after_pt * 100))
    return f'<a:p><a:pPr algn="{align}"><a:spcAft><a:spcPts val="{spc}"/></a:spcAft></a:pPr>{"".join(runs_xml)}</a:p>'


def _make_textbox_xml(sp_id: int, name: str, l: float, t: float, w: float, h: float, paragraphs_xml: str, fill_hex: Optional[str] = None, border_hex: Optional[str] = None, rounded: bool = False) -> str:
    prst = "roundRect" if rounded else "rect"
    fill_xml = f'<a:solidFill><a:srgbClr val="{_hex(fill_hex)}"/></a:solidFill>' if fill_hex else "<a:noFill/>"
    ln_xml = f'<a:ln w="12700"><a:solidFill><a:srgbClr val="{_hex(border_hex)}"/></a:solidFill></a:ln>' if border_hex else "<a:ln><a:noFill/></a:ln>"
    return (
        f'<p:sp>'
        f'<p:nvSpPr><p:cNvPr id="{sp_id}" name="{xml_escape(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{_emu(l)}" y="{_emu(t)}"/><a:ext cx="{_emu(w)}" cy="{_emu(h)}"/></a:xfrm>'
        f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{fill_xml}{ln_xml}</p:spPr>'
        f'<p:txBody><a:bodyPr wrap="square" lIns="54000" tIns="36000" rIns="54000" bIns="36000"/><a:lstStyle/>{paragraphs_xml}</p:txBody>'
        f'</p:sp>'
    )


def _make_table_xml(sp_id: int, l: float, t: float, w: float, h: float, headers: List[str], rows: List[List[str]], highlight_rows: List[int], palette: Dict[str, str], font_name: str) -> str:
    ncols = len(headers)
    nrows = len(rows) + 1
    col_weights = []
    for ci in range(ncols):
        max_u = max([visual_char_units(headers[ci])] + [visual_char_units(r[ci]) if ci < len(r) else 2.0 for r in rows])
        col_weights.append(max(max_u, 4.0))
    total_w = sum(col_weights)
    col_emus = [_emu(w * (cw / total_w)) for cw in col_weights]
    row_emu = _emu(min(0.42, h / max(nrows, 1)))
    cell_pt = 11.5 if ncols <= 5 and nrows <= 6 else 10.5
    hl_set = set(int(x) for x in highlight_rows)

    grid_xml = "".join(f'<a:gridCol w="{cw}"/>' for cw in col_emus)
    tr_list = []

    def build_row(cells: List[str], bg_hex: str, fg_hex: str, bold: bool) -> str:
        tcs = []
        for ci in range(ncols):
            txt = cells[ci] if ci < len(cells) else ""
            algn = "ctr" if ci > 0 else "l"
            pxml = _make_paragraph_xml([(txt, cell_pt, bold, fg_hex, False)], font_name, align=algn, space_after_pt=0)
            tcs.append(
                f'<a:tc><a:txBody><a:bodyPr wrap="square" anchor="ctr" lIns="45000" rIns="45000" tIns="25000" bIns="25000"/><a:lstStyle/>{pxml}</a:txBody>'
                f'<a:tcPr anchor="ctr"><a:lnL w="6350"><a:solidFill><a:srgbClr val="{_hex(palette["border"])}"/></a:solidFill></a:lnL>'
                f'<a:lnR w="6350"><a:solidFill><a:srgbClr val="{_hex(palette["border"])}"/></a:solidFill></a:lnR>'
                f'<a:lnT w="6350"><a:solidFill><a:srgbClr val="{_hex(palette["border"])}"/></a:solidFill></a:lnT>'
                f'<a:lnB w="6350"><a:solidFill><a:srgbClr val="{_hex(palette["border"])}"/></a:solidFill></a:lnB>'
                f'<a:solidFill><a:srgbClr val="{_hex(bg_hex)}"/></a:solidFill></a:tcPr></a:tc>'
            )
        return f'<a:tr h="{row_emu}">{"".join(tcs)}</a:tr>'

    tr_list.append(build_row(headers, palette["primary"], "#FFFFFF", True))
    for ri, row in enumerate(rows):
        is_hl = ri in hl_set
        bg = palette["highlight_bg"] if is_hl else (palette["table_alt"] if ri % 2 == 1 else "#FFFFFF")
        fg = palette["primary"] if is_hl else palette["text"]
        tr_list.append(build_row(row, bg, fg, is_hl))

    actual_h = row_emu * nrows
    return (
        f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{sp_id}" name="Table_{sp_id}"/>'
        f'<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{_emu(l)}" y="{_emu(t)}"/><a:ext cx="{_emu(w)}" cy="{actual_h}"/></p:xfrm>'
        f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f'<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>{grid_xml}</a:tblGrid>{"".join(tr_list)}</a:tbl>'
        f'</a:graphicData></a:graphic></p:graphicFrame>'
    )


def _make_picture_xml(sp_id: int, rel_id: str, name: str, l: float, t: float, w: float, h: float) -> str:
    return (
        f'<p:pic><p:nvPicPr><p:cNvPr id="{sp_id}" name="{xml_escape(name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{rel_id}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        f'<p:spPr><a:xfrm><a:off x="{_emu(l)}" y="{_emu(t)}"/><a:ext cx="{_emu(w)}" cy="{_emu(h)}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
    )


def build_with_stdlib_ooxml(
    plan: Dict[str, Any],
    output_pptx: Path,
    template_path: Optional[Path],
    starting_deck_path: Optional[Path],
    template_spec: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    palette = resolve_palette(plan, template_spec)
    font_name, font_subs = resolve_font_name(plan, template_spec)
    change_records = list(plan.get("change_records") or [])

    tinfo = (template_spec or {}).get("template") or (template_spec or {}).get("starting_deck") or {}
    slide_w_in = float(tinfo.get("width_in", 13.333))
    slide_h_in = float(tinfo.get("height_in", 7.5))
    footer_top_in = slide_h_in - 0.50

    slides_cfg = [s for s in plan.get("slides", []) if str(s.get("operation", "")).lower() != "drop"]
    media_files: Dict[str, bytes] = {}
    media_counter = 1

    output_pptx.parent.mkdir(parents=True, exist_ok=True)
    slide_xml_map: Dict[int, str] = {}
    slide_rels_map: Dict[int, List[Tuple[str, str, str]]] = {}
    notes_xml_map: Dict[int, str] = {}

    for s_idx, s_cfg in enumerate(slides_cfg, start=1):
        shapes_xml: List[str] = []
        rels: List[Tuple[str, str, str]] = [
            ("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout", "../slideLayouts/slideLayout1.xml"),
            ("rId2", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide", f"../notesSlides/notesSlide{s_idx}.xml"),
        ]
        sp_id = 2
        rel_seq = 3
        margin_x = 0.60
        usable_w = slide_w_in - 2 * margin_x
        role = str(s_cfg.get("role", "content")).lower()

        def emit_visual(visual: Dict[str, Any], l: float, t: float, w: float, h: float):
            nonlocal sp_id, rel_seq, media_counter
            vtype = str(visual.get("type", "none")).lower()
            cap_h = 0.42 if (visual.get("caption") or visual.get("source_ref")) else 0.0
            body_h = max(h - cap_h - 0.05, 1.0)

            if vtype == "image" and visual.get("path") and Path(visual["path"]).exists():
                ip = Path(visual["path"])
                iw, ih = get_image_size(ip)
                il, it, iw_in, ih_in = fit_rect_aspect(l, t, w, body_h, iw, ih)
                ext = ip.suffix.lower().lstrip(".") or "png"
                if ext == "jpg":
                    ext = "jpeg"
                mname = f"image{media_counter}.{ext}"
                media_counter += 1
                media_files[f"ppt/media/{mname}"] = ip.read_bytes()
                rid = f"rId{rel_seq}"
                rel_seq += 1
                rels.append((rid, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", f"../media/{mname}"))
                shapes_xml.append(_make_picture_xml(sp_id, rid, mname, il, it, iw_in, ih_in))
                sp_id += 1
            elif vtype == "image":
                px = _make_paragraph_xml([(f"[Figure unavailable: {visual.get('source_ref', 'see paper')}]", 12.0, False, palette["muted"], True)], font_name, align="ctr")
                shapes_xml.append(_make_textbox_xml(sp_id, "FigPlaceholder", l, t, w, body_h, px, fill_hex=palette["surface"], border_hex=palette["border"], rounded=True))
                sp_id += 1
            elif vtype == "table":
                headers = [str(c) for c in visual.get("headers", [])]
                rows = [[str(c) for c in r] for r in visual.get("rows", [])]
                if headers and rows:
                    shapes_xml.append(_make_table_xml(sp_id, l, t, w, body_h, headers, rows, visual.get("highlight_rows", []), palette, font_name))
                    sp_id += 1
            elif vtype == "metric_cards":
                cards = visual.get("cards", [])[:4]
                if cards:
                    gap = 0.14
                    ch = (body_h - gap * (len(cards) - 1)) / len(cards)
                    for idx, card in enumerate(cards):
                        ct = t + idx * (ch + gap)
                        p0 = _make_paragraph_xml([
                            (f"{card.get('value', '')}  ", 18.0, True, palette["primary"], False),
                            (str(card.get("label", "")), 13.0, True, palette["text"], False),
                        ], font_name, space_after_pt=3.0)
                        p1 = _make_paragraph_xml([(str(card.get("detail", "")), 11.5, False, palette["muted"], False)], font_name, space_after_pt=0) if card.get("detail") else ""
                        shapes_xml.append(_make_textbox_xml(sp_id, f"Card_{idx}", l, ct, w, ch, p0 + p1, fill_hex=palette["surface"], border_hex=palette["secondary"], rounded=True))
                        sp_id += 1
            elif vtype == "pipeline_steps":
                steps = visual.get("steps", [])[:5]
                if steps:
                    gap = 0.12
                    sh_h = (body_h - gap * (len(steps) - 1)) / len(steps)
                    for idx, st in enumerate(steps):
                        st_t = t + idx * (sh_h + gap)
                        px = _make_paragraph_xml([
                            (f"Step {st.get('step', idx + 1)} · {st.get('title', '')}: ", 12.5, True, palette["primary"], False),
                            (str(st.get("detail", "")), 11.5, False, palette["text"], False),
                        ], font_name, space_after_pt=0)
                        shapes_xml.append(_make_textbox_xml(sp_id, f"Step_{idx}", l, st_t, w, sh_h, px, fill_hex=palette["surface"], border_hex=palette["primary"], rounded=True))
                        sp_id += 1
            elif vtype == "two_column_compare":
                col_gap = 0.20
                col_w = (w - col_gap) / 2.0
                for ci, (tk, pk, bc) in enumerate([
                    ("left_title", "left_points", palette["muted"]),
                    ("right_title", "right_points", palette["secondary"]),
                ]):
                    cl = l + ci * (col_w + col_gap)
                    ps = [_make_paragraph_xml([(str(visual.get(tk, "")), 14.0, True, palette["primary"], False)], font_name, space_after_pt=5.0)]
                    for pt_txt in visual.get(pk, [])[:5]:
                        ps.append(_make_paragraph_xml([(f"• {pt_txt}", 12.5, False, palette["text"], False)], font_name, space_after_pt=4.0))
                    shapes_xml.append(_make_textbox_xml(sp_id, f"Compare_{ci}", cl, t, col_w, body_h, "".join(ps), fill_hex=palette["surface"], border_hex=bc, rounded=True))
                    sp_id += 1

            if cap_h > 0:
                ev_tag = visual.get("evidence_type", "")
                if vtype == "pipeline_steps" and not ev_tag:
                    ev_tag = "conceptual_diagram_from_text"
                tag_str = f"[{ev_tag.replace('_', ' ')}] " if ev_tag else ""
                src_str = f"{visual.get('source_ref', '')}: " if visual.get("source_ref") else ""
                unit_str = f" ({visual['unit_note']})" if visual.get("unit_note") else ""
                cap_text = f"{tag_str}{src_str}{visual.get('caption', '')}{unit_str}".strip()[:220]
                cpx = _make_paragraph_xml([(cap_text, 10.5, False, palette["muted"], True)], font_name, space_after_pt=0)
                shapes_xml.append(_make_textbox_xml(sp_id, "Caption", l, t + body_h + 0.04, w, cap_h, cpx))
                sp_id += 1

        if role == "title":
            shapes_xml.append(_make_textbox_xml(sp_id, "TopBar", 0.0, 0.0, slide_w_in, 0.18, _make_paragraph_xml([(" ", 6.0, False, palette["primary"], False)], font_name), fill_hex=palette["primary"]))
            sp_id += 1
            title_txt = str(s_cfg.get("action_title") or plan.get("deck_title", "Academic Presentation"))
            t_pt = fit_title_font_pt(title_txt, usable_w, max_lines=3, start_pt=30.0, min_pt=22.0)
            shapes_xml.append(_make_textbox_xml(sp_id, "Title", margin_x, 1.55, usable_w, 1.90, _make_paragraph_xml([(title_txt, t_pt, True, palette["primary"], False)], font_name)))
            sp_id += 1
            sub_txt = str(s_cfg.get("subtitle") or plan.get("subtitle", ""))
            meta_parts = [p for p in [plan.get("authors"), plan.get("affiliation"), plan.get("venue_or_date")] if p]
            meta_txt = str(s_cfg.get("meta") or " | ".join(meta_parts))
            sub_ps = []
            if sub_txt:
                sub_ps.append(_make_paragraph_xml([(sub_txt, 17.0, False, palette["secondary"], False)], font_name, space_after_pt=10.0))
            if meta_txt:
                sub_ps.append(_make_paragraph_xml([(meta_txt, 13.5, False, palette["muted"], False)], font_name, space_after_pt=0))
            if sub_ps:
                shapes_xml.append(_make_textbox_xml(sp_id, "Subtitle", margin_x, 3.65, usable_w, 1.65, "".join(sub_ps)))
                sp_id += 1
        else:
            top_y = 0.30
            if s_cfg.get("kicker"):
                kpx = _make_paragraph_xml([(str(s_cfg["kicker"]).upper(), 10.5, True, palette["secondary"], False)], font_name, space_after_pt=0)
                shapes_xml.append(_make_textbox_xml(sp_id, "Kicker", margin_x, top_y, usable_w, 0.28, kpx))
                sp_id += 1
                top_y += 0.26

            title_txt = str(s_cfg.get("action_title", ""))
            t_pt = fit_title_font_pt(title_txt, usable_w, max_lines=2, start_pt=23.0, min_pt=18.0)
            t_lines = estimate_wrapped_lines(title_txt, usable_w, t_pt)
            title_h = 0.52 if t_lines == 1 else 0.86
            shapes_xml.append(_make_textbox_xml(sp_id, "ActionTitle", margin_x, top_y, usable_w, title_h, _make_paragraph_xml([(title_txt, t_pt, True, palette["primary"], False)], font_name, space_after_pt=0)))
            sp_id += 1
            body_top = top_y + title_h + 0.14

            shapes_xml.append(_make_textbox_xml(sp_id, "Divider", margin_x, body_top - 0.08, usable_w, 0.025, _make_paragraph_xml([(" ", 2.0, False, palette["border"], False)], font_name), fill_hex=palette["border"]))
            sp_id += 1

            prov_text = format_provenance_footer(s_cfg)
            prov_h = 0.30 if prov_text else 0.0
            content_bottom = footer_top_in - prov_h - 0.08
            content_h = max(content_bottom - body_top, 2.2)

            bullets = normalize_bullets(s_cfg.get("bullets"))
            visual = s_cfg.get("visual") or {}
            visual2 = s_cfg.get("visual_secondary") or {}
            has_v1 = bool(visual and str(visual.get("type", "none")).lower() != "none")
            has_v2 = bool(visual2 and str(visual2.get("type", "none")).lower() != "none")

            def build_bullets_xml(buls: List[Dict[str, Any]], bw: float, bh: float, start_pt: float) -> str:
                b_pt = fit_bullets_font_pt(buls, bw, bh, start_pt=start_pt, min_pt=12.5)
                ps = []
                for b in buls:
                    if b["bold_prefix"]:
                        ps.append(_make_paragraph_xml([
                            (f"▪ {b['bold_prefix']} ", b_pt, True, palette["primary"], False),
                            (b["text"], b_pt, False, palette["text"], False),
                        ], font_name, space_after_pt=6.0))
                    else:
                        ps.append(_make_paragraph_xml([(f"▪ {b['text']}", b_pt, False, palette["text"], False)], font_name, space_after_pt=6.0))
                    for sub in b["subpoints"]:
                        ps.append(_make_paragraph_xml([(f"   – {sub}", max(b_pt - 1.5, 11.5), False, palette["muted"], False)], font_name, space_after_pt=3.0))
                return "".join(ps)

            if has_v1 and has_v2:
                vis_top, vis_h = body_top, content_h
                if bullets:
                    bul_h = min(1.35, content_h * 0.30)
                    shapes_xml.append(_make_textbox_xml(sp_id, "Bullets", margin_x, body_top, usable_w, bul_h, build_bullets_xml(bullets, usable_w, bul_h, 14.0)))
                    sp_id += 1
                    vis_top = body_top + bul_h + 0.12
                    vis_h = max(content_bottom - vis_top, 1.8)
                half_w = (usable_w - 0.25) / 2.0
                emit_visual(visual, margin_x, vis_top, half_w, vis_h)
                emit_visual(visual2, margin_x + half_w + 0.25, vis_top, half_w, vis_h)
            elif has_v1 and bullets:
                gap = 0.28
                left_w = usable_w * 0.44
                right_w = usable_w - left_w - gap
                shapes_xml.append(_make_textbox_xml(sp_id, "Bullets", margin_x, body_top, left_w, content_h, build_bullets_xml(bullets, left_w, content_h, 15.5)))
                sp_id += 1
                emit_visual(visual, margin_x + left_w + gap, body_top, right_w, content_h)
            elif has_v1:
                emit_visual(visual, margin_x, body_top, usable_w, content_h)
            elif bullets:
                shapes_xml.append(_make_textbox_xml(sp_id, "Bullets", margin_x, body_top, usable_w, content_h, build_bullets_xml(bullets, usable_w, content_h, 17.0)))
                sp_id += 1

            if prov_text:
                ppx = _make_paragraph_xml([(prov_text[:180], 9.5, False, palette["muted"], True)], font_name, space_after_pt=0)
                shapes_xml.append(_make_textbox_xml(sp_id, "Provenance", margin_x, footer_top_in - prov_h, usable_w - 0.8, prov_h, ppx))
                sp_id += 1

            npx = _make_paragraph_xml([(str(s_idx), 10.0, False, palette["muted"], False)], font_name, align="r", space_after_pt=0)
            shapes_xml.append(_make_textbox_xml(sp_id, "SlideNum", slide_w_in - 1.15, footer_top_in - 0.04, 0.55, 0.30, npx))
            sp_id += 1

        slide_xml_map[s_idx] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
            f'<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            f'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            f'{"".join(shapes_xml)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
        )
        slide_rels_map[s_idx] = rels

        notes_text, _ = format_speaker_notes(s_cfg.get("speaker_notes"))
        notes_ps = "".join(_make_paragraph_xml([(ln, 12.0, False, "#000000", False)], font_name, space_after_pt=4.0) for ln in (notes_text.splitlines() or [""]))
        notes_xml_map[s_idx] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/>{notes_ps}</p:txBody></p:sp>'
            '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>'
        )

    # Assemble complete OOXML package
    n_slides = len(slides_cfg)
    overrides = [
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    ]
    for i in range(1, n_slides + 1):
        overrides.append(f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>')
        overrides.append(f'<Override PartName="/ppt/notesSlides/notesSlide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>')

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        '<Default Extension="jpeg" ContentType="image/jpeg"/>'
        '<Default Extension="jpg" ContentType="image/jpeg"/>'
        f'{"".join(overrides)}</Types>'
    )
    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
        '</Relationships>'
    )
    pres_rels = ['<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>']
    sld_ids = []
    for i in range(1, n_slides + 1):
        rid = f"rId{i + 1}"
        pres_rels.append(f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>')
        sld_ids.append(f'<p:sldId id="{255 + i}" r:id="{rid}"/>')

    pres_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f'<p:sldIdLst>{"".join(sld_ids)}</p:sldIdLst>'
        f'<p:sldSz cx="{_emu(slide_w_in)}" cy="{_emu(slide_h_in)}"/>'
        '<p:notesSz cx="6858000" cy="9144000"/></p:presentation>'
    )
    pres_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{"".join(pres_rels)}</Relationships>'
    )
    master_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '</p:spTree></p:cSld>'
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>'
    )
    master_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
        '</Relationships>'
    )
    layout_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">'
        '<p:cSld name="Academic Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'
    )
    layout_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
        '</Relationships>'
    )
    fn_esc = xml_escape(font_name)
    theme_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="AcademicTheme">'
        '<a:themeElements><a:clrScheme name="Academic">'
        f'<a:dk1><a:srgbClr val="{_hex(palette["text"])}"/></a:dk1>'
        '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
        f'<a:dk2><a:srgbClr val="{_hex(palette["primary"])}"/></a:dk2>'
        f'<a:lt2><a:srgbClr val="{_hex(palette["surface"])}"/></a:lt2>'
        f'<a:accent1><a:srgbClr val="{_hex(palette["secondary"])}"/></a:accent1>'
        f'<a:accent2><a:srgbClr val="{_hex(palette["accent"])}"/></a:accent2>'
        '<a:accent3><a:srgbClr val="2F855A"/></a:accent3><a:accent4><a:srgbClr val="6B46C1"/></a:accent4>'
        '<a:accent5><a:srgbClr val="B7791F"/></a:accent5><a:accent6><a:srgbClr val="4A5568"/></a:accent6>'
        '<a:hlink><a:srgbClr val="2B6CB0"/></a:hlink><a:folHlink><a:srgbClr val="553C9A"/></a:folHlink>'
        '</a:clrScheme>'
        f'<a:fontScheme name="AcademicFonts"><a:majorFont><a:latin typeface="{fn_esc}"/><a:ea typeface="{fn_esc}"/><a:cs typeface="{fn_esc}"/></a:majorFont>'
        f'<a:minorFont><a:latin typeface="{fn_esc}"/><a:ea typeface="{fn_esc}"/><a:cs typeface="{fn_esc}"/></a:minorFont></a:fontScheme>'
        '<a:fmtScheme name="AcademicFmt"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
        '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
        '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
        '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>'
        '</a:themeElements></a:theme>'
    )

    with zipfile.ZipFile(output_pptx, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("ppt/presentation.xml", pres_xml)
        zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels_xml)
        zf.writestr("ppt/slideMasters/slideMaster1.xml", master_xml)
        zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", master_rels_xml)
        zf.writestr("ppt/slideLayouts/slideLayout1.xml", layout_xml)
        zf.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", layout_rels_xml)
        zf.writestr("ppt/theme/theme1.xml", theme_xml)
        for mpath, mbytes in media_files.items():
            zf.writestr(mpath, mbytes)
        for i in range(1, n_slides + 1):
            zf.writestr(f"ppt/slides/slide{i}.xml", slide_xml_map[i])
            srels_items = "".join(f'<Relationship Id="{rid}" Type="{rtype}" Target="{tgt}"/>' for rid, rtype, tgt in slide_rels_map[i])
            zf.writestr(
                f"ppt/slides/_rels/slide{i}.xml.rels",
                f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{srels_items}</Relationships>',
            )
            zf.writestr(f"ppt/notesSlides/notesSlide{i}.xml", notes_xml_map[i])
            zf.writestr(
                f"ppt/notesSlides/_rels/notesSlide{i}.xml.rels",
                f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide{i}.xml"/></Relationships>',
            )

    if template_path or starting_deck_path:
        change_records.append({
            "action": "stdlib_ooxml_fallback",
            "detail": "python-pptx unavailable; generated editable OOXML deck inheriting template dimensions, theme colors, and safe fonts.",
        })

    return {
        "engine": "stdlib_ooxml",
        "mode": "stdlib_fallback",
        "slide_count": n_slides,
        "width_in": round(slide_w_in, 3),
        "height_in": round(slide_h_in, 3),
        "font_family": font_name,
        "font_substitutions": font_subs,
        "palette": palette,
        "change_records": change_records,
    }


def write_companion_artifacts(plan: Dict[str, Any], out_dir: Path, build_meta: Dict[str, Any]) -> Dict[str, str]:
    out_dir.mkdir(parents=True, exist_ok=True)
    slides = [s for s in plan.get("slides", []) if str(s.get("operation", "")).lower() != "drop"]

    ev_records = []
    md_lines = [
        f"# Page-Level Evidence Traceability Map — {plan.get('deck_title', '')}",
        "",
        f"- **Case ID**: `{plan.get('case_id', 'unknown')}`",
        f"- **Audience**: {plan.get('audience', 'Academic audience')} | **Duration**: {plan.get('duration_minutes', 'N/A')} min | **Slides**: {len(slides)}",
        "",
        "| Slide | Role | Action Title / Core Claim | Source Location (File / Section / Page) | Figure / Table ID | Evidence Type | Attribution | Verbatim / Numeric Grounding |",
        "|---:|---|---|---|---|---|---|---|",
    ]
    notes_lines = [
        f"# Speaker Notes & Pacing Script — {plan.get('deck_title', '')}",
        "",
    ]
    total_sec = 0

    for idx, s in enumerate(slides, start=1):
        evs = s.get("evidence_mapping", [])
        ev_records.append({
            "slide_index": idx,
            "role": s.get("role", ""),
            "action_title": s.get("action_title", ""),
            "core_claim": s.get("core_claim", s.get("action_title", "")),
            "evidence_mapping": evs,
            "uncertainty": s.get("uncertainty", ""),
        })
        if not evs:
            md_lines.append(f"| {idx} | {s.get('role', '')} | {s.get('action_title', '').replace('|', '/')} | (title/framing) | — | — | — | — |")
        else:
            for ev in evs:
                loc = " / ".join(str(x) for x in [Path(ev["source_file"]).name if ev.get("source_file") else "", ev.get("section", ""), f"p.{ev['page']}" if ev.get("page") is not None else ""] if x)
                md_lines.append(
                    f"| {idx} | {s.get('role', '')} | {str(s.get('core_claim') or s.get('action_title', '')).replace('|', '/')[:90]} | {loc.replace('|', '/')} | {str(ev.get('figure_or_table_id', '—'))} | {str(ev.get('evidence_type', 'text_claim'))} | {str(ev.get('attribution', 'this_work'))} | {str(ev.get('verbatim_evidence', '')).replace('|', '/')[:100]} |"
                )

        ntxt, sec = format_speaker_notes(s.get("speaker_notes"))
        total_sec += sec
        notes_lines.append(f"## Slide {idx}: {s.get('action_title', '')}")
        notes_lines.append("")
        notes_lines.append(ntxt or "(No speaker notes provided)")
        notes_lines.append("")

    notes_lines.insert(2, f"- **Total Timed Pacing**: ~{total_sec}s ({total_sec / 60.0:.1f} min) vs target {plan.get('duration_minutes', 'N/A')} min")
    notes_lines.insert(3, "")

    ev_json_path = out_dir / "evidence_map.json"
    ev_md_path = out_dir / "evidence_map.md"
    notes_md_path = out_dir / "speaker_notes.md"
    manifest_path = out_dir / "build_manifest.json"

    ev_json_path.write_text(json.dumps({
        "case_id": plan.get("case_id", ""),
        "deck_title": plan.get("deck_title", ""),
        "slide_count": len(slides),
        "slides": ev_records,
    }, ensure_ascii=False, indent=2), encoding="utf-8")
    ev_md_path.write_text("\n".join(md_lines) + "\n", encoding="utf-8")
    notes_md_path.write_text("\n".join(notes_lines) + "\n", encoding="utf-8")

    build_meta["built_at_utc"] = datetime.now(timezone.utc).isoformat()
    build_meta["total_speaker_notes_sec"] = total_sec
    manifest_path.write_text(json.dumps(build_meta, ensure_ascii=False, indent=2), encoding="utf-8")

    return {
        "evidence_map_json": str(ev_json_path),
        "evidence_map_md": str(ev_md_path),
        "speaker_notes_md": str(notes_md_path),
        "build_manifest_json": str(manifest_path),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Build editable academic PPTX + evidence map + speaker notes from slide_plan.json.")
    parser.add_argument("--plan", required=True, help="Path to slide_plan.json")
    parser.add_argument("--output", required=True, help="Output .pptx path (e.g. /app/output/presentation.pptx)")
    parser.add_argument("--template", default=None, help="Optional .pptx/.potx template path")
    parser.add_argument("--starting-deck", default=None, help="Optional starting .pptx deck path to edit/adapt")
    parser.add_argument("--template-spec", default=None, help="Optional template_spec.json from extract_paper.py")
    parser.add_argument("--evidence-dir", default=None, help="Directory for evidence_map/speaker_notes/manifest (defaults to output parent)")
    parser.add_argument("--force-stdlib", action="store_true", help="Force stdlib OOXML builder (useful for testing fallback)")
    args = parser.parse_args()

    plan_path = Path(args.plan)
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    out_pptx = Path(args.output)
    ev_dir = Path(args.evidence_dir) if args.evidence_dir else out_pptx.parent
    tpl_path = Path(args.template) if args.template else None
    start_path = Path(args.starting_deck) if args.starting_deck else None
    tpl_spec = json.loads(Path(args.template_spec).read_text(encoding="utf-8")) if args.template_spec and Path(args.template_spec).exists() else None

    use_pptx = not args.force_stdlib
    if use_pptx:
        try:
            import pptx  # type: ignore  # noqa: F401
        except Exception:
            use_pptx = False

    if use_pptx:
        meta = build_with_python_pptx(plan, out_pptx, tpl_path, start_path, tpl_spec)
    else:
        meta = build_with_stdlib_ooxml(plan, out_pptx, tpl_path, start_path, tpl_spec)

    meta["output_pptx"] = str(out_pptx)
    meta["template_used"] = str(tpl_path) if tpl_path else None
    meta["starting_deck_used"] = str(start_path) if start_path else None
    companions = write_companion_artifacts(plan, ev_dir, meta)
    meta["companions"] = companions

    print(json.dumps(meta, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
