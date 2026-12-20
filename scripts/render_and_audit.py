#!/usr/bin/env python3
"""Render editable PPTX to PDF/PNG previews and execute the 8-Gate Quality & Grounding Audit.

Gates:
1. Narrative spine & task constraint compliance (slide count, roles, assertion titles, pacing)
2. OOXML package integrity & editability (real text runs, native tables, valid media)
3. Geometry, bounds, pairwise collision & template dimension preservation
4. Typography, CJK/Latin wrapped-line overflow estimation & density (anti-paragraph-paste)
5. Figure/table citation registry alignment, provenance completeness & schematic-as-data detection
6. Numeric & unit grounding verification against extracted source paper text
7. Speaker notes presence, structure & anti-duplication overlap check
8. Real LibreOffice PDF + PNG rendering & pixel-level blank/edge-clipping inspection
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

EMU_PER_INCH = 914400.0
NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

GENERIC_TITLES = {
    "introduction", "background", "motivation", "method", "methodology", "methods",
    "approach", "experiments", "experiment", "results", "result", "evaluation",
    "discussion", "conclusion", "conclusions", "summary", "limitations", "outline",
    "overview", "related work", "future work", "ablation",
    "引言", "背景", "动机", "方法", "研究方法", "实验", "实验设置", "实验结果", "结果",
    "讨论", "结论", "总结", "局限性", "目录", "概述", "相关工作", "展望", "消融实验",
}


def visual_char_units(text: str) -> float:
    units = 0.0
    for ch in text:
        code = ord(ch)
        if 0x4E00 <= code <= 0x9FFF or 0x3000 <= code <= 0x303F or 0xFF00 <= code <= 0xFFEF:
            units += 1.0
        elif ch.isupper():
            units += 0.62
        elif ch in "il1.,:;!|'\" ":
            units += 0.34
        else:
            units += 0.54
    return units


def normalize_fig_id(raw: str) -> str:
    s = re.sub(r"\s+", " ", raw.strip())
    s = re.sub(r"^Figure\b", "Fig.", s, flags=re.I)
    s = re.sub(r"^Fig\b(?!\.)", "Fig.", s, flags=re.I)
    s = re.sub(r"^Tab\.?\b", "Table", s, flags=re.I)
    s = re.sub(r"^Equation\b", "Eq.", s, flags=re.I)
    s = re.sub(r"^Eq\b(?!\.)", "Eq.", s, flags=re.I)
    return s


def extract_fig_refs(text: str) -> List[str]:
    pat = re.compile(
        r"\b((?:Figure|Fig\.?|Table|Tab\.?)\s*[A-Za-z]?\d+(?:\.\d+)?)\b|((?:图|表)\s*[A-Za-z]?\d+(?:\.\d+)?)"
    )
    refs = []
    for m in pat.finditer(text or ""):
        raw = (m.group(1) or m.group(2) or "").strip()
        if raw:
            refs.append(normalize_fig_id(raw))
    return sorted(set(refs))


def tokenize_for_overlap(text: str) -> Set[str]:
    """Mixed Latin word + CJK bigram tokenizer for anti-duplication speaker-note checks."""
    low = (text or "").lower()
    latin_words = {w for w in re.findall(r"[a-z0-9]{3,}", low) if w not in {"the", "and", "for", "with", "that", "this", "from", "are", "was", "our"}}
    cjk_seq = "".join(re.findall(r"[\u4e00-\u9fff]", low))
    cjk_bigrams = {cjk_seq[i : i + 2] for i in range(max(0, len(cjk_seq) - 1))}
    return latin_words | cjk_bigrams


def extract_quantitative_claims(text: str) -> List[Tuple[str, str, str]]:
    """Extract (raw_match, numeric_core, unit) from slide text, ignoring years/sections/fig-ids."""
    # Remove Fig. N / Table N / Sec. N.M / p. N / Step N / Slide N tokens first
    cleaned = re.sub(
        r"\b(?:Figure|Fig\.?|Table|Tab\.?|Sec\.?|Section|Eq\.?|Equation|Step|Slide|p\.|pp\.)\s*\(?[A-Za-z]?\d+(?:\.\d+)*\)?",
        " ",
        text or "",
        flags=re.I,
    )
    cleaned = re.sub(r"(?:图|表|第|页|公式|式)\s*\d+(?:\.\d+)*", " ", cleaned)
    # Match decimals, percentages, numbers with units, multipliers
    pat = re.compile(
        r"(?<![A-Za-z0-9_.])([+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?)\s*(%|pp|ms|µs|us|ns|s|min|Hz|kHz|MHz|GHz|KB|MB|GB|TB|nm|µm|um|mm|cm|m|km|mg|g|kg|K|°C|eV|meV|W|mW|V|mV|Pa|kPa|MPa|GPa|x|×|dB)?(?![A-Za-z0-9_])"
    )
    results: List[Tuple[str, str, str]] = []
    for m in pat.finditer(cleaned):
        num = m.group(1)
        unit = m.group(2) or ""
        raw = m.group(0).strip()
        # Keep only meaningful quantitative claims: has unit/%, OR has decimal point, OR >= 3 digits (non-year)
        if not unit and "." not in num:
            digits = num.replace(",", "").lstrip("+-")
            if len(digits) < 3:
                continue
            if re.fullmatch(r"(?:19|20)\d{2}", digits):
                continue
        results.append((raw, num.replace(",", ""), unit))
    return results


def parse_pptx_for_audit(pptx_path: Path) -> Dict[str, Any]:
    """Parse PPTX directly via OOXML to inspect structure, geometry, fonts, text, tables, images, and notes."""
    out: Dict[str, Any] = {
        "valid_zip": False,
        "xml_errors": [],
        "width_in": 13.333,
        "height_in": 7.5,
        "slides": [],
        "media_files": [],
        "broken_media_refs": [],
        "has_slide_master": False,
    }
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            out["valid_zip"] = True
            names = set(zf.namelist())
            out["media_files"] = sorted(n for n in names if n.startswith("ppt/media/"))
            out["has_slide_master"] = any(n.startswith("ppt/slideMasters/slideMaster") and n.endswith(".xml") for n in names)

            if "ppt/presentation.xml" not in names:
                out["xml_errors"].append("Missing ppt/presentation.xml")
                return out

            proot = ET.fromstring(zf.read("ppt/presentation.xml"))
            sld_sz = proot.find(".//p:sldSz", NS)
            if sld_sz is not None:
                out["width_in"] = round(int(sld_sz.attrib.get("cx", int(13.333 * EMU_PER_INCH))) / EMU_PER_INCH, 3)
                out["height_in"] = round(int(sld_sz.attrib.get("cy", int(7.5 * EMU_PER_INCH))) / EMU_PER_INCH, 3)

            # Determine ordered slides from presentation.xml.rels
            pres_rels_map: Dict[str, str] = {}
            if "ppt/_rels/presentation.xml.rels" in names:
                pr = ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
                for rel in pr:
                    pres_rels_map[rel.attrib.get("Id", "")] = rel.attrib.get("Target", "")

            ordered_slide_paths: List[str] = []
            for sld_id in proot.findall(".//p:sldIdLst/p:sldId", NS):
                rid = sld_id.attrib.get(f"{{{NS['r']}}}id", "")
                tgt = pres_rels_map.get(rid, "")
                if tgt:
                    norm_t = "ppt/" + tgt.lstrip("/") if not tgt.startswith("ppt/") else tgt
                    if norm_t in names:
                        ordered_slide_paths.append(norm_t)

            if not ordered_slide_paths:
                ordered_slide_paths = sorted(
                    (n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
                    key=lambda x: int(re.search(r"(\d+)", x).group(1)),
                )

            for s_idx, spath in enumerate(ordered_slide_paths, start=1):
                try:
                    sroot = ET.fromstring(zf.read(spath))
                except Exception as exc:
                    out["xml_errors"].append(f"{spath}: {exc}")
                    continue

                # Parse slide rels for media & notes
                rels_path = f"ppt/slides/_rels/{Path(spath).name}.rels"
                notes_path = None
                if rels_path in names:
                    sr = ET.fromstring(zf.read(rels_path))
                    for rel in sr:
                        rtype = rel.attrib.get("Type", "")
                        tgt = rel.attrib.get("Target", "")
                        if "image" in rtype:
                            resolved = os.path.normpath(os.path.join("ppt/slides", tgt)).replace("\\", "/")
                            if resolved not in names:
                                out["broken_media_refs"].append({"slide": s_idx, "target": tgt})
                        elif "notesSlide" in rtype:
                            resolved = os.path.normpath(os.path.join("ppt/slides", tgt)).replace("\\", "/")
                            if resolved in names:
                                notes_path = resolved

                notes_text = ""
                if notes_path:
                    try:
                        nroot = ET.fromstring(zf.read(notes_path))
                        notes_text = "\n".join(
                            "".join(t.text or "" for t in p.findall(".//a:t", NS)).strip()
                            for p in nroot.findall(".//a:p", NS)
                        ).strip()
                    except Exception as exc:
                        out["xml_errors"].append(f"{notes_path}: {exc}")

                shapes_info = []
                all_texts = []
                table_count = 0
                pic_count = 0

                sp_tree = sroot.find(".//p:cSld/p:spTree", NS)
                if sp_tree is not None:
                    for elem in sp_tree:
                        tag = elem.tag.split("}")[-1]
                        if tag not in {"sp", "pic", "graphicFrame"}:
                            continue
                        cnv = elem.find(".//p:cNvPr", NS)
                        sname = cnv.attrib.get("name", tag) if cnv is not None else tag
                        xfrm = elem.find("p:spPr/a:xfrm", NS) if tag != "graphicFrame" else elem.find("p:xfrm", NS)
                        bbox = None
                        if xfrm is not None:
                            off = xfrm.find("a:off", NS)
                            ext = xfrm.find("a:ext", NS)
                            if off is not None and ext is not None:
                                l = int(off.attrib.get("x", 0)) / EMU_PER_INCH
                                t = int(off.attrib.get("y", 0)) / EMU_PER_INCH
                                w = int(ext.attrib.get("cx", 0)) / EMU_PER_INCH
                                h = int(ext.attrib.get("cy", 0)) / EMU_PER_INCH
                                bbox = {"left": round(l, 3), "top": round(t, 3), "width": round(w, 3), "height": round(h, 3)}

                        paras = []
                        font_sizes = []
                        for p_el in elem.findall(".//a:p", NS):
                            ptxt = "".join(t.text or "" for t in p_el.findall(".//a:t", NS)).strip()
                            p_szs = []
                            for rpr in p_el.findall(".//a:rPr", NS):
                                if "sz" in rpr.attrib and rpr.attrib["sz"].isdigit():
                                    sz_pt = int(rpr.attrib["sz"]) / 100.0
                                    p_szs.append(sz_pt)
                                    font_sizes.append(sz_pt)
                            if ptxt:
                                paras.append({"text": ptxt, "max_pt": max(p_szs) if p_szs else 14.0})
                                all_texts.append(ptxt)

                        is_table = elem.find(".//a:tbl", NS) is not None
                        if is_table:
                            table_count += 1
                        if tag == "pic":
                            pic_count += 1

                        shapes_info.append({
                            "tag": tag,
                            "name": sname,
                            "is_table": is_table,
                            "is_placeholder": elem.find(".//p:ph", NS) is not None,
                            "bbox": bbox,
                            "paragraphs": paras,
                            "min_font_pt": min(font_sizes) if font_sizes else None,
                            "max_font_pt": max(font_sizes) if font_sizes else None,
                        })

                out["slides"].append({
                    "slide_index": s_idx,
                    "path": spath,
                    "shape_count": len(shapes_info),
                    "table_count": table_count,
                    "pic_count": pic_count,
                    "shapes": shapes_info,
                    "full_text": "\n".join(all_texts),
                    "notes_text": notes_text,
                })
    except Exception as exc:
        out["xml_errors"].append(f"ZIP open failed: {exc}")
    return out


def render_pptx_to_pdf_and_png(pptx_path: Path, output_dir: Path) -> Dict[str, Any]:
    """Render .pptx -> .pdf via LibreOffice and .pdf -> per-slide .png previews."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    pdftoppm = shutil.which("pdftoppm")
    report: Dict[str, Any] = {
        "rendered_at_utc": datetime.now(timezone.utc).isoformat(),
        "source_pptx": str(pptx_path),
        "libreoffice_path": soffice,
        "libreoffice_version": None,
        "pdf_path": None,
        "preview_pngs": [],
        "render_status": "not_attempted",
        "font_warnings": [],
        "visual_checks": [],
    }

    output_dir.mkdir(parents=True, exist_ok=True)
    previews_dir = output_dir / "previews"
    previews_dir.mkdir(parents=True, exist_ok=True)

    if not soffice:
        report["render_status"] = "tool_unavailable"
        report["detail"] = "LibreOffice (soffice) is not installed in this environment; PDF/PNG rendering skipped honestly."
        return report

    try:
        ver = subprocess.check_output([soffice, "--version"], stderr=subprocess.STDOUT, text=True, timeout=15).strip()
        report["libreoffice_version"] = ver
    except Exception:
        pass

    with tempfile.TemporaryDirectory(prefix="lo_profile_") as tmp_prof:
        prof_uri = Path(tmp_prof).as_uri()
        cmd = [
            soffice,
            "--headless",
            "--norestore",
            f"-env:UserInstallation={prof_uri}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(output_dir),
            str(pptx_path),
        ]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
            stderr_lines = [ln.strip() for ln in (proc.stderr or "").splitlines() if ln.strip()]
            report["font_warnings"] = [ln for ln in stderr_lines if any(k in ln.lower() for k in ["font", "substit", "missing", "fallback"])]
            expected_pdf = output_dir / (pptx_path.stem + ".pdf")
            if proc.returncode == 0 and expected_pdf.exists():
                report["pdf_path"] = str(expected_pdf)
                report["render_status"] = "pdf_rendered"
            else:
                report["render_status"] = "render_failed"
                report["detail"] = f"LibreOffice exited {proc.returncode}: {(proc.stderr or proc.stdout)[:400]}"
                return report
        except Exception as exc:
            report["render_status"] = "render_failed"
            report["detail"] = str(exc)
            return report

    pdf_path = Path(report["pdf_path"])
    # Render PDF pages to PNG previews
    png_paths: List[Path] = []
    if pdftoppm:
        try:
            prefix = previews_dir / "slide"
            subprocess.run([pdftoppm, "-png", "-r", "150", str(pdf_path), str(prefix)], check=True, capture_output=True, timeout=90)
            png_paths = sorted(previews_dir.glob("slide-*.png"))
        except Exception:
            png_paths = []

    if not png_paths:
        # Fallback to PyMuPDF for PDF -> PNG
        try:
            try:
                import pymupdf as fitz_mod  # type: ignore
            except Exception:
                import fitz as fitz_mod  # type: ignore
            doc = fitz_mod.open(str(pdf_path))
            for i, pg in enumerate(doc, start=1):
                pix = pg.get_pixmap(dpi=150)
                out_p = previews_dir / f"slide_{i:02d}.png"
                pix.save(str(out_p))
                png_paths.append(out_p)
            doc.close()
        except Exception as exc:
            report["png_warning"] = f"PNG preview rendering failed: {exc}"

    report["preview_pngs"] = [str(p) for p in png_paths]
    if png_paths:
        report["render_status"] = "rendered_pdf_and_png"

    # Pixel-level visual checks via PIL
    try:
        from PIL import Image, ImageStat  # type: ignore
        for idx, p in enumerate(png_paths, start=1):
            with Image.open(p).convert("RGB") as im:
                w, h = im.size
                stat = ImageStat.Stat(im)
                avg_std = sum(stat.stddev) / 3.0
                # Check extreme outer 3px left/right/bottom border for text/shape clipping
                # (ignore top 20px where cover top accent bar may intentionally sit)
                border_dark_ratio = 0.0
                px = im.load()
                border_samples = 0
                dark_hits = 0
                for y in range(int(h * 0.08), h - 2, 4):
                    for x in [1, w - 2]:
                        r, g, b = px[x, y]
                        border_samples += 1
                        if (r + g + b) / 3.0 < 210:
                            dark_hits += 1
                for x in range(10, w - 10, 6):
                    r, g, b = px[x, h - 2]
                    border_samples += 1
                    if (r + g + b) / 3.0 < 210:
                        dark_hits += 1
                if border_samples > 0:
                    border_dark_ratio = round(dark_hits / border_samples, 4)

                report["visual_checks"].append({
                    "slide_index": idx,
                    "png_path": str(p),
                    "width_px": w,
                    "height_px": h,
                    "is_blank_suspect": avg_std < 3.0,
                    "edge_ink_ratio": border_dark_ratio,
                    "edge_clip_suspect": border_dark_ratio > 0.18,
                })
    except Exception:
        pass

    return report


def run_8_gate_audit(
    pptx_path: Path,
    plan: Dict[str, Any],
    paper_extract: Optional[Dict[str, Any]],
    case_brief: Optional[Dict[str, Any]],
    template_spec: Optional[Dict[str, Any]],
    render_report: Dict[str, Any],
) -> Dict[str, Any]:
    findings: List[Dict[str, Any]] = []

    def add_finding(gate: str, severity: str, slide: Optional[int], code: str, message: str, fix_hint: str = ""):
        findings.append({
            "gate": gate,
            "severity": severity,  # CRITICAL | WARNING | INFO
            "slide": slide,
            "code": code,
            "message": message,
            "fix_hint": fix_hint,
        })

    parsed = parse_pptx_for_audit(pptx_path)
    plan_slides = [s for s in plan.get("slides", []) if str(s.get("operation", "")).lower() != "drop"]
    actual_slides = parsed["slides"]

    # ---------------- Gate 1: Narrative Spine & Constraints ----------------
    constraints = (case_brief or {}).get("constraints", {})
    n_slides = len(actual_slides)
    min_s = constraints.get("min_slides")
    max_s = constraints.get("max_slides")
    target_s = constraints.get("target_slides") or constraints.get("slide_count")
    if isinstance(target_s, int):
        if abs(n_slides - target_s) > 0:
            sev = "CRITICAL" if abs(n_slides - target_s) > 2 else "WARNING"
            add_finding("G1_SPINE", sev, None, "SLIDE_COUNT_MISMATCH", f"Deck has {n_slides} slides vs target {target_s}.", "Adjust slide_plan.json to match required slide count.")
    if isinstance(min_s, int) and n_slides < min_s:
        add_finding("G1_SPINE", "CRITICAL", None, "SLIDE_COUNT_UNDER", f"Deck has {n_slides} slides, below minimum {min_s}.", "Expand core evidence or method detail slide.")
    if isinstance(max_s, int) and n_slides > max_s:
        add_finding("G1_SPINE", "CRITICAL", None, "SLIDE_COUNT_OVER", f"Deck has {n_slides} slides, exceeding maximum {max_s}.", "Merge secondary details and move backup items to speaker notes.")

    roles_present = {str(s.get("role", "")).lower() for s in plan_slides}
    required_buckets = {
        "title": {"title", "cover"},
        "problem": {"motivation", "problem", "problem_gap", "gap", "background", "research_question"},
        "method": {"method", "method_overview", "method_detail", "approach", "framework", "architecture"},
        "results": {"main_results", "results", "evidence", "experiments", "ablation", "evaluation", "analysis"},
        "conclusion": {"conclusion", "limitations", "limitations_future", "takeaways", "summary", "discussion"},
    }
    for bucket, synonyms in required_buckets.items():
        if not (roles_present & synonyms):
            add_finding("G1_SPINE", "WARNING", None, f"MISSING_SPINE_{bucket.upper()}", f"Narrative spine appears to lack a '{bucket}' slide role.", f"Ensure paper {bucket} is explicitly covered in the slide plan.")

    total_notes_sec = 0
    for idx, s in enumerate(plan_slides, start=1):
        at = str(s.get("action_title", "")).strip()
        role = str(s.get("role", "")).lower()
        if not at:
            add_finding("G1_SPINE", "CRITICAL", idx, "EMPTY_TITLE", f"Slide {idx} has an empty action_title.", "Provide a concise assertion title summarizing the slide's claim.")
        elif role != "title" and at.lower() in GENERIC_TITLES:
            add_finding("G1_SPINE", "WARNING", idx, "GENERIC_TITLE", f"Slide {idx} uses generic label title '{at}' instead of an assertion claim.", "Rewrite title as a 1-line scientific takeaway.")
        sn = s.get("speaker_notes")
        if isinstance(sn, dict) and sn.get("time_budget_sec"):
            total_notes_sec += int(sn["time_budget_sec"])

    dur_min = constraints.get("duration_minutes") or plan.get("duration_minutes")
    if isinstance(dur_min, (int, float)) and dur_min > 0 and total_notes_sec > 0:
        target_sec = dur_min * 60
        ratio = total_notes_sec / float(target_sec)
        if ratio < 0.70 or ratio > 1.25:
            add_finding("G1_SPINE", "WARNING", None, "PACING_DRIFT", f"Speaker notes pacing sums to {total_notes_sec}s vs target {int(target_sec)}s ({dur_min} min).", "Rebalance time_budget_sec across slides.")

    # ---------------- Gate 2: OOXML Integrity & Editability ----------------
    if not parsed["valid_zip"] or parsed["xml_errors"]:
        add_finding("G2_OOXML", "CRITICAL", None, "OOXML_INVALID", f"PPTX ZIP/XML errors: {parsed['xml_errors']}", "Rebuild PPTX cleanly.")
    if parsed["broken_media_refs"]:
        add_finding("G2_OOXML", "CRITICAL", None, "BROKEN_MEDIA_REF", f"Broken image relationships: {parsed['broken_media_refs']}", "Verify image paths exist before running build_pptx.py.")
    if len(actual_slides) != len(plan_slides):
        add_finding("G2_OOXML", "WARNING", None, "PLAN_VS_PPTX_COUNT", f"Built PPTX has {len(actual_slides)} slides vs {len(plan_slides)} active slides in plan.", "Verify starting-deck operations or re-run build_pptx.py.")
    for sl in actual_slides:
        if len(sl["full_text"].strip()) < 10:
            add_finding("G2_OOXML", "CRITICAL", sl["slide_index"], "NON_EDITABLE_OR_EMPTY_SLIDE", f"Slide {sl['slide_index']} has almost no editable text runs.", "Ensure text is authored as editable PPTX text frames, not flattened images.")

    # ---------------- Gate 3: Geometry, Bounds, Collisions & Template ----------------
    sw, sh = parsed["width_in"], parsed["height_in"]
    footer_top = sh - 0.50
    if template_spec:
        tinfo = template_spec.get("template") or template_spec.get("starting_deck")
        if tinfo:
            tw, th = float(tinfo.get("width_in", sw)), float(tinfo.get("height_in", sh))
            if abs(tw - sw) > 0.05 or abs(th - sh) > 0.05:
                add_finding("G3_LAYOUT", "CRITICAL", None, "TEMPLATE_SIZE_MISMATCH", f"PPTX size ({sw}x{sh} in) does not match template ({tw}x{th} in).", "Pass --template to build_pptx.py so slide dimensions match.")
            footer_top = float(tinfo.get("footer_reserved_top_in", sh - 0.50))

    for sl in actual_slides:
        sidx = sl["slide_index"]
        content_boxes: List[Tuple[str, float, float, float, float]] = []
        for sh_obj in sl["shapes"]:
            bb = sh_obj.get("bbox")
            if not bb:
                continue
            l, t, w, h = bb["left"], bb["top"], bb["width"], bb["height"]
            r, b = l + w, t + h
            sname = sh_obj["name"]
            # Ignore thin decorative bars/dividers
            is_decor = (h < 0.22 and not sh_obj["paragraphs"]) or sname in {"TopBar", "Divider"}
            if l < -0.05 or t < -0.05 or r > sw + 0.05 or b > sh + 0.05:
                add_finding("G3_LAYOUT", "CRITICAL", sidx, "OUT_OF_BOUNDS", f"Shape '{sname}' extends outside slide ({l:.2f},{t:.2f} -> {r:.2f},{b:.2f} vs {sw}x{sh} in).", "Reduce width/height or adjust coordinates inside margins.")
            if not is_decor and sname not in {"Provenance", "SlideNum"} and not sh_obj["is_placeholder"]:
                if b > footer_top + 0.05:
                    add_finding("G3_LAYOUT", "WARNING", sidx, "FOOTER_ZONE_OVERLAP", f"Shape '{sname}' reaches y={b:.2f} in, intruding into reserved footer zone (y>{footer_top:.2f} in).", "Trim bullets or shorten visual box height.")
            if not is_decor and w > 0.2 and h > 0.2:
                content_boxes.append((sname, l, t, r, b))

        # Pairwise collision check
        for i in range(len(content_boxes)):
            n1, l1, t1, r1, b1 = content_boxes[i]
            a1 = (r1 - l1) * (b1 - t1)
            for j in range(i + 1, len(content_boxes)):
                n2, l2, t2, r2, b2 = content_boxes[j]
                ix = max(0.0, min(r1, r2) - max(l1, l2))
                iy = max(0.0, min(b1, b2) - max(t1, t2))
                inter = ix * iy
                a2 = (r2 - l2) * (b2 - t2)
                if inter > 0.15 and inter / max(min(a1, a2), 0.01) > 0.10:
                    add_finding("G3_LAYOUT", "CRITICAL", sidx, "SHAPE_COLLISION", f"Shapes '{n1}' and '{n2}' overlap by {inter:.2f} sq in on Slide {sidx}.", "Use non-overlapping split layout or shorten content.")

    # ---------------- Gate 4: Typography, Overflow & Density ----------------
    for sl in actual_slides:
        sidx = sl["slide_index"]
        plan_s = plan_slides[sidx - 1] if sidx <= len(plan_slides) else {}
        role = str(plan_s.get("role", "")).lower()

        body_words = 0
        body_cjk = 0
        for sh_obj in sl["shapes"]:
            bb = sh_obj.get("bbox")
            sname = sh_obj["name"]
            if sh_obj["is_table"] or not sh_obj["paragraphs"]:
                if sh_obj["is_table"] and sh_obj["min_font_pt"] and sh_obj["min_font_pt"] < 9.0:
                    add_finding("G4_TYPO", "WARNING", sidx, "TINY_TABLE_FONT", f"Table on Slide {sidx} uses font {sh_obj['min_font_pt']}pt (< 9pt).", "Reduce columns or split table across slides.")
                continue

            if sname not in {"Provenance", "SlideNum", "Kicker", "Caption"}:
                if sh_obj["min_font_pt"] and sh_obj["min_font_pt"] < 11.5:
                    add_finding("G4_TYPO", "WARNING", sidx, "TINY_BODY_FONT", f"Shape '{sname}' on Slide {sidx} has font {sh_obj['min_font_pt']}pt (< 11.5pt).", "Condense text so body font remains >= 12.5pt.")
                if sname not in {"ActionTitle", "Title", "Subtitle"}:
                    for p in sh_obj["paragraphs"]:
                        body_words += len(re.findall(r"[A-Za-z0-9]+", p["text"]))
                        body_cjk += len(re.findall(r"[\u4e00-\u9fff]", p["text"]))

            if bb and bb["height"] > 0.35 and sname not in {"TopBar", "Divider"}:
                usable_w_pt = max(bb["width"] * 72.0 - 12.0, 36.0)
                est_h_pt = 0.0
                for p in sh_obj["paragraphs"]:
                    pt = p["max_pt"] or 14.0
                    max_u = max(usable_w_pt / max(pt, 8.0), 4.0)
                    lines = max(1, math.ceil(visual_char_units(p["text"]) / max_u))
                    est_h_pt += lines * (pt * 1.26) + 4.5
                box_h_pt = bb["height"] * 72.0
                if est_h_pt > box_h_pt * 1.10:
                    add_finding("G4_TYPO", "CRITICAL", sidx, "TEXT_OVERFLOW_RISK", f"Shape '{sname}' on Slide {sidx} estimated height {est_h_pt:.0f}pt exceeds box {box_h_pt:.0f}pt.", "Shorten bullets/title or reduce bullet count so text fits with margin.")

        if role != "title" and (body_words > 125 or body_cjk > 250):
            add_finding("G4_TYPO", "WARNING", sidx, "HIGH_TEXT_DENSITY", f"Slide {sidx} body density is high ({body_words} words, {body_cjk} CJK chars); risks paragraph-pasting.", "Distill into <= 5 concise talkable phrases and move detail into speaker notes.")

    # ---------------- Gate 5: Citation, Registry & Schematic-as-Data ----------------
    registry = {item["id"].lower(): item for item in (paper_extract or {}).get("figures_and_tables", [])}
    for idx, sl in enumerate(actual_slides, start=1):
        plan_s = plan_slides[idx - 1] if idx <= len(plan_slides) else {}
        role = str(plan_s.get("role", "")).lower()
        evs = plan_s.get("evidence_mapping", [])

        if role != "title" and not evs:
            add_finding("G5_PROVENANCE", "CRITICAL", idx, "MISSING_EVIDENCE_MAPPING", f"Content Slide {idx} has no evidence_mapping entries.", "Add page/section/figure/table evidence_mapping grounded in the source paper.")

        # Check all Fig/Table references on the slide and in evidence_mapping
        cited_refs = set(extract_fig_refs(sl["full_text"]))
        for ev in evs:
            fid = ev.get("figure_or_table_id")
            if fid:
                cited_refs.update(extract_fig_refs(str(fid)))

        if registry:
            for ref in sorted(cited_refs):
                if ref.lower() not in registry:
                    add_finding("G5_PROVENANCE", "CRITICAL", idx, "GHOST_CITATION", f"Slide {idx} cites '{ref}', which was NOT found in the paper's Figure/Table registry ({sorted(v['id'] for v in registry.values())[:10]}).", "Fix the figure/table number to match the actual paper caption.")
                else:
                    reg_item = registry[ref.lower()]
                    # Schematic-as-data check!
                    if reg_item.get("evidence_type") == "schematic_or_architecture":
                        claimed_as_exp = any(
                            normalize_fig_id(str(ev.get("figure_or_table_id", ""))).lower() == ref.lower()
                            and str(ev.get("evidence_type", "")).lower() in {"experimental_data", "experimental_table", "quantitative_result"}
                            for ev in evs
                        )
                        vis = plan_s.get("visual") or {}
                        if str(vis.get("evidence_type", "")).lower() == "experimental_data" and ref.lower() in normalize_fig_id(str(vis.get("source_ref", ""))).lower():
                            claimed_as_exp = True
                        if claimed_as_exp:
                            add_finding("G5_PROVENANCE", "CRITICAL", idx, "SCHEMATIC_AS_DATA", f"Slide {idx} labels '{ref}' as experimental_data, but paper caption classifies it as schematic_or_architecture ('{reg_item['caption'][:80]}').", "Relabel evidence_type to schematic_or_architecture and cite actual experimental figure/table for quantitative claims.")

        # Attribution check: prior_work evidence should not be presented solely as "our method"
        for ev in evs:
            if str(ev.get("attribution", "")).lower() == "prior_work":
                low_txt = sl["full_text"].lower()
                if not any(k in low_txt for k in ["baseline", "prior", "previous", "sota", "et al", "compared", "existing", "基线", "已有", "对比", "前人"]):
                    add_finding("G5_PROVENANCE", "WARNING", idx, "PRIOR_WORK_ATTRIBUTION_UNCLEAR", f"Slide {idx} uses prior_work evidence ({ev.get('figure_or_table_id', '')}) without explicit baseline/prior-work framing on slide.", "Explicitly distinguish prior-work baselines from this paper's results.")

    # ---------------- Gate 6: Numeric & Unit Grounding ----------------
    if paper_extract and paper_extract.get("pages"):
        raw_paper_text = "\n".join(p.get("text", "") for p in paper_extract["pages"])
        norm_paper_text = re.sub(r"(\d),(\d{3})", r"\1\2", raw_paper_text)
        norm_paper_compact = re.sub(r"\s+", "", norm_paper_text).lower().replace("×", "x")

        for idx, sl in enumerate(actual_slides, start=1):
            plan_s = plan_slides[idx - 1] if idx <= len(plan_slides) else {}
            if str(plan_s.get("role", "")).lower() == "title":
                continue
            claims = extract_quantitative_claims(sl["full_text"])
            ungrounded = []
            for raw, num_core, unit in claims:
                num_abs = num_core.lstrip("+-")
                # Exact or compact check (handles "-37.0%" matching "reduces by 37.0%")
                if unit:
                    compact_q = f"{num_abs}{unit}".lower().replace("×", "x")
                    if compact_q in norm_paper_compact:
                        continue
                    # Allow same number within short window of exact standalone unit token (e.g. "28.4 to 16.7 ms")
                    unit_re = r"[x×]" if unit.lower() in {"x", "×"} else re.escape(unit)
                    near_pat = rf"(?<![0-9.]){re.escape(num_abs)}(?![0-9.])[^.\n]{{0,24}}(?<![A-Za-z]){unit_re}(?![A-Za-z])"
                    if re.search(near_pat, norm_paper_text, flags=re.I):
                        continue
                    if re.search(rf"(?<![0-9.]){re.escape(num_abs)}(?![0-9.])", norm_paper_text):
                        ungrounded.append(f"{raw} (unit '{unit}' not matched near {num_abs} in paper)")
                    else:
                        ungrounded.append(raw)
                else:
                    if not re.search(rf"(?<![0-9.]){re.escape(num_abs)}(?![0-9.])", norm_paper_text):
                        ungrounded.append(raw)
            if ungrounded:
                uniq = sorted(set(ungrounded))[:8]
                sev = "CRITICAL" if len(uniq) >= 2 else "WARNING"
                add_finding(
                    "G6_NUMERICS",
                    sev,
                    idx,
                    "UNGROUNDED_NUMBERS",
                    f"Slide {idx} contains quantitative value(s) not matched verbatim in extracted paper text: {uniq}.",
                    "Verify exact numbers & units against paper_extract.json (or note rounding/derived calculation explicitly in speaker notes & uncertainty).",
                )

    # ---------------- Gate 7: Speaker Notes Separation & Quality ----------------
    for idx, sl in enumerate(actual_slides, start=1):
        plan_s = plan_slides[idx - 1] if idx <= len(plan_slides) else {}
        role = str(plan_s.get("role", "")).lower()
        notes = sl["notes_text"].strip()
        words = len(re.findall(r"[A-Za-z0-9]+", notes))
        cjk = len(re.findall(r"[\u4e00-\u9fff]", notes))
        if not notes or (role != "title" and words < 18 and cjk < 35):
            add_finding("G7_NOTES", "CRITICAL" if not notes else "WARNING", idx, "MISSING_OR_STUB_NOTES", f"Slide {idx} speaker notes are missing or too brief ({words} words, {cjk} CJK chars).", "Add transition, key conditions/emphasis, pacing, and Q&A backup evidence.")
            continue
        if role != "title":
            slide_toks = tokenize_for_overlap(sl["full_text"])
            note_toks = tokenize_for_overlap(notes)
            if len(slide_toks) >= 6 and len(note_toks) >= 6:
                overlap = len(slide_toks & note_toks) / float(min(len(slide_toks), len(note_toks)))
                if overlap > 0.68:
                    add_finding("G7_NOTES", "WARNING", idx, "NOTES_DUPLICATE_SLIDE", f"Slide {idx} speaker notes overlap {overlap:.0%} with on-slide text (copy-paste risk).", "Rewrite speaker notes to explain transitions, experimental caveats, and Q&A evidence rather than repeating bullets.")

    # ---------------- Gate 8: Render & Pixel Inspection ----------------
    rstat = render_report.get("render_status", "not_attempted")
    if rstat == "render_failed":
        add_finding("G8_RENDER", "CRITICAL", None, "RENDER_FAILED", f"LibreOffice PDF render failed: {render_report.get('detail', '')}", "Inspect PPTX XML and font availability.")
    elif rstat == "tool_unavailable":
        add_finding("G8_RENDER", "INFO", None, "RENDER_TOOL_UNAVAILABLE", "LibreOffice not installed in local environment; PDF/PNG inspection deferred.", "Run inside Harbor container or environment with soffice + pdftoppm.")
    else:
        pngs = render_report.get("preview_pngs", [])
        if pngs and len(pngs) != n_slides:
            add_finding("G8_RENDER", "CRITICAL", None, "RENDER_PAGE_COUNT_MISMATCH", f"Rendered PDF/PNG count ({len(pngs)}) != PPTX slide count ({n_slides}).", "Check for overflow pages or corrupted slide XML.")
        for vc in render_report.get("visual_checks", []):
            if vc.get("is_blank_suspect"):
                add_finding("G8_RENDER", "CRITICAL", vc["slide_index"], "BLANK_RENDERED_SLIDE", f"Rendered Slide {vc['slide_index']} appears nearly blank.", "Inspect slide shapes and colors.")
            if vc.get("edge_clip_suspect"):
                add_finding("G8_RENDER", "WARNING", vc["slide_index"], "EDGE_CLIP_SUSPECT", f"Rendered Slide {vc['slide_index']} has ink near outer border (ratio={vc['edge_ink_ratio']}).", "Inspect preview PNG and widen outer margins.")

    crit_count = sum(1 for f in findings if f["severity"] == "CRITICAL")
    warn_count = sum(1 for f in findings if f["severity"] == "WARNING")
    info_count = sum(1 for f in findings if f["severity"] == "INFO")

    return {
        "audited_at_utc": datetime.now(timezone.utc).isoformat(),
        "pptx_path": str(pptx_path),
        "slide_count": n_slides,
        "dimensions_in": [sw, sh],
        "overall_pass": crit_count == 0,
        "counts": {"CRITICAL": crit_count, "WARNING": warn_count, "INFO": info_count},
        "render_status": rstat,
        "findings": findings,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Render PPTX to PDF/PNG and run 8-Gate quality & grounding audit.")
    parser.add_argument("--pptx", required=True, help="Path to built .pptx")
    parser.add_argument("--plan", required=True, help="Path to slide_plan.json")
    parser.add_argument("--paper-extract", default=None, help="Path to paper_extract.json")
    parser.add_argument("--case-brief", default=None, help="Path to case_brief.json")
    parser.add_argument("--template-spec", default=None, help="Path to template_spec.json")
    parser.add_argument("--output-dir", required=True, help="Directory for PDF, previews/, and render_report.json (e.g. /app/output)")
    parser.add_argument("--audit-out", required=True, help="Output path for audit_report.json (e.g. /app/work/audit_report.json)")
    parser.add_argument("--skip-render", action="store_true", help="Skip LibreOffice rendering (audit OOXML only)")
    args = parser.parse_args()

    pptx_path = Path(args.pptx)
    out_dir = Path(args.output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    plan = json.loads(Path(args.plan).read_text(encoding="utf-8"))
    paper_extract = json.loads(Path(args.paper_extract).read_text(encoding="utf-8")) if args.paper_extract and Path(args.paper_extract).exists() else None
    case_brief = json.loads(Path(args.case_brief).read_text(encoding="utf-8")) if args.case_brief and Path(args.case_brief).exists() else None
    template_spec = json.loads(Path(args.template_spec).read_text(encoding="utf-8")) if args.template_spec and Path(args.template_spec).exists() else None

    if args.skip_render:
        render_report = {
            "rendered_at_utc": datetime.now(timezone.utc).isoformat(),
            "source_pptx": str(pptx_path),
            "render_status": "skipped_by_flag",
            "pdf_path": None,
            "preview_pngs": [],
            "font_warnings": [],
            "visual_checks": [],
        }
    else:
        render_report = render_pptx_to_pdf_and_png(pptx_path, out_dir)

    audit_report = run_8_gate_audit(pptx_path, plan, paper_extract, case_brief, template_spec, render_report)

    render_report["audit_summary"] = audit_report["counts"]
    render_report["audit_overall_pass"] = audit_report["overall_pass"]
    (out_dir / "render_report.json").write_text(json.dumps(render_report, ensure_ascii=False, indent=2), encoding="utf-8")

    audit_out = Path(args.audit_out)
    audit_out.parent.mkdir(parents=True, exist_ok=True)
    audit_out.write_text(json.dumps(audit_report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps({
        "overall_pass": audit_report["overall_pass"],
        "counts": audit_report["counts"],
        "render_status": render_report["render_status"],
        "pdf_path": render_report.get("pdf_path"),
        "preview_count": len(render_report.get("preview_pngs", [])),
        "audit_report": str(audit_out),
        "render_report": str(out_dir / "render_report.json"),
        "critical_findings": [f for f in audit_report["findings"] if f["severity"] == "CRITICAL"],
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
