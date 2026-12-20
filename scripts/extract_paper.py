#!/usr/bin/env python3
"""Unified case, paper, figure/table, template, starting-deck, and font extractor.

Extracts grounded facts directly from actual input files (PDF, TeX, Markdown,
text, CSV/JSON, PPTX templates/starting decks) without assuming content from
metadata labels. Produces structured JSON artifacts under --work-dir for
downstream slide planning, PPTX building, and grounding audits.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

EMU_PER_INCH = 914400.0

# Evidence classification keyword banks (English + Chinese)
SCHEMATIC_CUES = [
    "overview", "architecture", "pipeline", "framework", "workflow", "schematic",
    "illustration", "diagram", "flowchart", "concept", "structure of", "design of",
    "system model", "block diagram", "graphical abstract", "mechanism",
    "示意图", "架构", "框架", "流程", "原理图", "系统框图", "结构图", "概念图",
]
QUALITATIVE_CUES = [
    "qualitative", "visualization", "case study", "example", "micrograph",
    "snapshot", "visual comparison", "attention map", "t-sne", "umap",
    "可视化", "示例", "定性", "案例", "显微", "热力图",
]
EXPERIMENTAL_CUES = [
    "accuracy", "precision", "recall", "f1", "auc", "rmse", "mae", "mse", "loss",
    "throughput", "latency", "runtime", "speedup", "ablation", "benchmark",
    "performance", "evaluation", "comparison", "scaling", "sensitivity", "error",
    "convergence", "curve", "distribution", "efficiency", "gain", "score",
    "实验结果", "消融", "对比", "性能", "准确率", "误差", "收敛", "耗时", "基准", "效率",
]
PRIOR_WORK_CUES = [
    "baseline", "state-of-the-art", "sota", "prior work", "previous", "existing",
    "compared with", "comparison with", "literature", "related work",
    "基线", "已有方法", "现有方法", "前人", "对比方法",
]

FONT_FALLBACK_MAP = {
    "calibri": ["Carlito", "Liberation Sans", "Noto Sans", "DejaVu Sans"],
    "cambria": ["Caladea", "Liberation Serif", "Noto Serif", "DejaVu Serif"],
    "arial": ["Liberation Sans", "Arimo", "Noto Sans", "DejaVu Sans"],
    "helvetica": ["Liberation Sans", "Nimbus Sans", "Noto Sans", "DejaVu Sans"],
    "times new roman": ["Liberation Serif", "Tinos", "Noto Serif", "DejaVu Serif"],
    "georgia": ["Liberation Serif", "DejaVu Serif", "Noto Serif"],
    "consolas": ["Liberation Mono", "DejaVu Sans Mono", "Noto Sans Mono"],
    "microsoft yahei": ["Noto Sans CJK SC", "Source Han Sans SC", "WenQuanYi Zen Hei", "Droid Sans Fallback"],
    "微软雅黑": ["Noto Sans CJK SC", "Source Han Sans SC", "WenQuanYi Zen Hei", "Droid Sans Fallback"],
    "simhei": ["Noto Sans CJK SC", "WenQuanYi Zen Hei", "Source Han Sans SC"],
    "黑体": ["Noto Sans CJK SC", "WenQuanYi Zen Hei", "Source Han Sans SC"],
    "simsun": ["Noto Serif CJK SC", "AR PL UMing CN", "Noto Sans CJK SC"],
    "宋体": ["Noto Serif CJK SC", "AR PL UMing CN", "Noto Sans CJK SC"],
    "pingfang sc": ["Noto Sans CJK SC", "Source Han Sans SC", "WenQuanYi Zen Hei"],
}


def sha256_short(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()[:16]


def load_pymupdf():
    try:
        import pymupdf  # type: ignore
        return pymupdf
    except Exception:
        try:
            import fitz  # type: ignore
            return fitz
        except Exception:
            return None


def detect_environment() -> Dict[str, Any]:
    tools = {}
    for name, candidates in {
        "libreoffice": ["soffice", "libreoffice"],
        "pdftoppm": ["pdftoppm"],
        "pdftotext": ["pdftotext"],
        "pdfinfo": ["pdfinfo"],
        "tesseract": ["tesseract"],
        "fc_list": ["fc-list"],
        "pdflatex": ["pdflatex", "xelatex"],
    }.items():
        found = None
        for cmd in candidates:
            p = shutil.which(cmd)
            if p:
                found = p
                break
        tools[name] = found

    py_mods = {}
    for mod in ["pptx", "pymupdf", "fitz", "pypdf", "pdfplumber", "PIL", "lxml", "yaml", "matplotlib"]:
        try:
            __import__(mod)
            py_mods[mod] = True
        except Exception:
            py_mods[mod] = False

    installed_fonts: List[str] = []
    if tools["fc_list"]:
        try:
            out = subprocess.check_output(
                [tools["fc_list"], ":", "family"],
                stderr=subprocess.DEVNULL,
                text=True,
                timeout=15,
            )
            fams = set()
            for line in out.splitlines():
                for part in line.split(","):
                    part = part.strip()
                    if part:
                        fams.add(part)
            installed_fonts = sorted(fams)
        except Exception:
            installed_fonts = []

    cjk_fonts = [
        f for f in installed_fonts
        if any(k in f.lower() for k in ["cjk", "han", "wenquanyi", "wqy", "yahei", "simhei", "simsun", "hei", "song", "kai", "ming", "pingfang", "droid sans fallback", "noto sans sc"])
    ]
    latin_sans = [
        f for f in installed_fonts
        if any(k in f.lower() for k in ["carlito", "liberation sans", "dejavu sans", "noto sans", "arimo", "inter", "roboto", "arial", "calibri"])
    ]

    return {
        "python_version": sys.version.split()[0],
        "tools": tools,
        "python_modules": py_mods,
        "installed_font_count": len(installed_fonts),
        "cjk_fonts": cjk_fonts[:20],
        "latin_sans_fonts": latin_sans[:20],
        "installed_fonts_sample": installed_fonts[:60],
        "_all_fonts_lower": {f.lower(): f for f in installed_fonts},
    }


def resolve_safe_font(requested: Optional[str], env: Dict[str, Any], prefer_cjk: bool = False) -> Dict[str, Any]:
    all_lower = env.get("_all_fonts_lower", {})
    req = (requested or "").strip()
    if req and req.lower() in all_lower:
        return {"requested": req, "resolved": all_lower[req.lower()], "substituted": False}

    # Try curated fallback chain
    if req and req.lower() in FONT_FALLBACK_MAP:
        for cand in FONT_FALLBACK_MAP[req.lower()]:
            if cand.lower() in all_lower:
                return {"requested": req, "resolved": all_lower[cand.lower()], "substituted": True}

    if prefer_cjk and env.get("cjk_fonts"):
        return {"requested": req or "(default)", "resolved": env["cjk_fonts"][0], "substituted": bool(req)}
    if env.get("latin_sans_fonts"):
        return {"requested": req or "(default)", "resolved": env["latin_sans_fonts"][0], "substituted": bool(req)}
    fallback = "Noto Sans CJK SC" if prefer_cjk else "DejaVu Sans"
    return {
        "requested": req or "(default)",
        "resolved": req or fallback,
        "substituted": False,
        "note": "Font availability could not be verified via fc-list; verify in LibreOffice export.",
    }


def classify_evidence_type(label: str, caption: str) -> str:
    low = f"{label} {caption}".lower()
    is_table = any(label.lower().startswith(p) for p in ["table", "tab", "表"])
    has_schematic = any(c in low for c in SCHEMATIC_CUES)
    has_qual = any(c in low for c in QUALITATIVE_CUES)
    has_exp = any(c in low for c in EXPERIMENTAL_CUES)

    if is_table:
        if any(k in low for k in ["hyperparameter", "setting", "dataset", "statistic", "notation", "超参", "数据集", "符号"]):
            return "table_setup_or_metadata"
        if any(k in low for k in PRIOR_WORK_CUES) or has_exp:
            return "experimental_table"
        return "table_summary"

    if has_schematic and not has_exp:
        return "schematic_or_architecture"
    if has_schematic and has_exp:
        return "mixed_schematic_and_data"
    if has_exp:
        return "experimental_data"
    if has_qual:
        return "qualitative_example"
    return "figure_unclassified"


def extract_figures_and_tables(pages: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Scan page text for Figure/Table/Equation captions and cross-references."""
    caption_pat = re.compile(
        r"(?m)^[ \t]*((?:Figure|Fig\.?|Table|Tab\.?|图|表)\s*[A-Za-z]?\d+(?:\.\d+)?)\s*[:：.\-–—]\s*(.+)$"
    )
    inline_ref_pat = re.compile(
        r"\b((?:Figure|Fig\.?|Table|Tab\.?|Eq\.?|Equation)\s*\(?[A-Za-z]?\d+(?:\.\d+)?\)?)\b|((?:图|表|公式|式)\s*\(?[A-Za-z]?\d+(?:\.\d+)?\)?)"
    )

    registry: Dict[str, Dict[str, Any]] = {}

    def normalize_id(raw: str) -> str:
        s = re.sub(r"\s+", " ", raw.strip())
        s = re.sub(r"^Figure\b", "Fig.", s, flags=re.I)
        s = re.sub(r"^Fig\b(?!\.)", "Fig.", s, flags=re.I)
        s = re.sub(r"^Tab\.?\b", "Table", s, flags=re.I)
        s = re.sub(r"^Equation\b", "Eq.", s, flags=re.I)
        s = re.sub(r"^Eq\b(?!\.)", "Eq.", s, flags=re.I)
        return s

    for page_obj in pages:
        pno = page_obj["page"]
        text = page_obj.get("text", "")
        lines = text.splitlines()
        for idx, line in enumerate(lines):
            m = caption_pat.match(line)
            if m:
                raw_label = m.group(1).strip()
                cap_lines = [m.group(2).strip()]
                # Join up to 3 continuation lines if they look like caption continuation
                for nxt in lines[idx + 1 : idx + 4]:
                    stripped = nxt.strip()
                    if not stripped:
                        break
                    if caption_pat.match(nxt) or re.match(r"^(?:\d+\.?\s+[A-Z]|#{1,4}\s)", stripped):
                        break
                    if len(stripped) > 140 and cap_lines[-1].endswith((".", "。", "!", "?")):
                        break
                    cap_lines.append(stripped)
                    if stripped.endswith((".", "。")) and len(" ".join(cap_lines)) > 80:
                        break
                caption = re.sub(r"\s+", " ", " ".join(cap_lines)).strip()
                norm = normalize_id(raw_label)
                if norm not in registry or len(caption) > len(registry[norm]["caption"]):
                    registry[norm] = {
                        "id": norm,
                        "raw_label": raw_label,
                        "page": pno,
                        "caption": caption[:600],
                        "evidence_type": classify_evidence_type(norm, caption),
                        "mentions_prior_work": any(c in caption.lower() for c in PRIOR_WORK_CUES),
                        "referenced_on_pages": [],
                        "cropped_image_path": None,
                    }

    # Collect inline references across all pages
    ref_pages: Dict[str, set] = {}
    for page_obj in pages:
        pno = page_obj["page"]
        for m in inline_ref_pat.finditer(page_obj.get("text", "")):
            raw = (m.group(1) or m.group(2) or "").strip()
            if not raw:
                continue
            norm = normalize_id(raw)
            ref_pages.setdefault(norm, set()).add(pno)
            if norm not in registry and not norm.startswith(("Eq.", "公式", "式")):
                # Referenced in text even if caption wasn't matched cleanly (e.g., rotated/image caption)
                registry[norm] = {
                    "id": norm,
                    "raw_label": raw,
                    "page": pno,
                    "caption": "(Caption not cleanly parsed from text; inspect PDF page visually before citing.)",
                    "evidence_type": "figure_unclassified" if norm.startswith(("Fig.", "图")) else "table_summary",
                    "mentions_prior_work": False,
                    "referenced_on_pages": [],
                    "cropped_image_path": None,
                    "caption_missing_warning": True,
                }

    for norm, item in registry.items():
        item["referenced_on_pages"] = sorted(ref_pages.get(norm, set()))

    def sort_key(item: Dict[str, Any]) -> Tuple[int, int, str]:
        prefix_rank = 0 if item["id"].startswith(("Fig.", "图")) else (1 if item["id"].startswith(("Table", "表")) else 2)
        num_m = re.search(r"(\d+)", item["id"])
        num = int(num_m.group(1)) if num_m else 999
        return (prefix_rank, num, item["id"])

    return sorted(registry.values(), key=sort_key)


def extract_sections(pages: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    sec_pat = re.compile(
        r"(?m)^[ \t]*(?:(#{1,4})\s+(.+)|(\d+(?:\.\d+){0,2})\.?\s+([A-Z\u4e00-\u9fff][^\n]{2,90})|(Abstract|Introduction|Related Work|Method(?:ology|s)?|Experiments?|Results?|Discussion|Limitations?|Conclusion(?:s)?|References|摘要|引言|方法|实验|结果|讨论|局限性|结论))\s*$"
    )
    sections: List[Dict[str, Any]] = []
    seen = set()
    for page_obj in pages:
        pno = page_obj["page"]
        for m in sec_pat.finditer(page_obj.get("text", "")):
            if m.group(2):
                title = m.group(2).strip()
                num = m.group(1)
            elif m.group(4):
                num = m.group(3)
                title = m.group(4).strip()
            else:
                num = ""
                title = (m.group(5) or "").strip()
            if not title or len(title) > 100:
                continue
            # Filter false positives like table rows starting with a number
            if num and num[0].isdigit() and re.search(r"\d+\.\d+\s+\d+\.\d+", title):
                continue
            key = (pno, num, title.lower())
            if key in seen:
                continue
            seen.add(key)
            sections.append({"number": num, "title": title, "page": pno})
    return sections[:80]


def extract_numeric_index(pages: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Index quantitative values + units with page numbers and context for audit verification."""
    num_pat = re.compile(
        r"(?<![A-Za-z0-9_])([+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?(?:\s*(?:×|x|\*)\s*10\^?[+-]?\d+)?\s*(?:%|pp|ms|µs|us|ns|s|min|h|Hz|kHz|MHz|GHz|KB|MB|GB|TB|nm|µm|um|mm|cm|m|km|mg|g|kg|K|°C|eV|meV|W|mW|V|mV|A|mA|Pa|kPa|MPa|GPa|M|B|K|x|×|dB)?)(?![A-Za-z0-9_])"
    )
    items: List[Dict[str, Any]] = []
    seen = set()
    for page_obj in pages:
        pno = page_obj["page"]
        text = page_obj.get("text", "")
        for m in num_pat.finditer(text):
            val = m.group(1).strip()
            # Keep meaningful numbers: decimals, numbers with units/%, or >= 2 digits (skip bare single digits)
            if re.fullmatch(r"\d", val):
                continue
            # Skip likely years only if standalone and no unit
            if re.fullmatch(r"(?:19|20)\d{2}", val):
                continue
            start = max(0, m.start() - 55)
            end = min(len(text), m.end() + 55)
            snippet = re.sub(r"\s+", " ", text[start:end]).strip()
            key = (val, pno)
            if key in seen:
                continue
            seen.add(key)
            items.append({"value": val, "page": pno, "context": snippet})
            if len(items) >= 500:
                return items
    return items


def extract_pdf(pdf_path: Path, figures_dir: Path, env: Dict[str, Any]) -> Dict[str, Any]:
    pages: List[Dict[str, Any]] = []
    anomalies: List[Dict[str, Any]] = []
    extracted_images: List[Dict[str, Any]] = []
    backend_used = None
    page_count = 0

    pymupdf = load_pymupdf()
    if pymupdf is not None:
        try:
            doc = pymupdf.open(str(pdf_path))
            if doc.is_encrypted:
                anomalies.append({
                    "type": "encrypted_pdf",
                    "severity": "CRITICAL",
                    "detail": f"PDF {pdf_path.name} is encrypted/password-protected and cannot be read without credentials.",
                })
                return {
                    "source_file": str(pdf_path),
                    "backend": "pymupdf",
                    "encrypted": True,
                    "page_count": 0,
                    "pages": [],
                    "anomalies": anomalies,
                    "extracted_images": [],
                }
            backend_used = "pymupdf"
            page_count = len(doc)
            figures_dir.mkdir(parents=True, exist_ok=True)

            for i, page in enumerate(doc):
                pno = i + 1
                text = page.get_text("text") or ""
                img_list = page.get_images(full=True)
                ocr_used = False

                # Check for scanned / image-only page
                if len(text.strip()) < 40 and len(img_list) > 0:
                    anomalies.append({
                        "type": "scanned_or_image_page",
                        "severity": "WARNING",
                        "page": pno,
                        "detail": f"Page {pno} has very little extractable text ({len(text.strip())} chars) with {len(img_list)} embedded image(s).",
                    })
                    if env["tools"].get("tesseract"):
                        try:
                            pix = page.get_pixmap(dpi=200)
                            tmp_png = figures_dir / f"_ocr_page_{pno:02d}.png"
                            pix.save(str(tmp_png))
                            ocr_text = subprocess.check_output(
                                [env["tools"]["tesseract"], str(tmp_png), "stdout"],
                                stderr=subprocess.DEVNULL,
                                text=True,
                                timeout=30,
                            )
                            if len(ocr_text.strip()) > len(text.strip()):
                                text = ocr_text
                                ocr_used = True
                            tmp_png.unlink(missing_ok=True)
                        except Exception:
                            pass

                # Extract meaningful embedded raster images (>= 120x80)
                for img_idx, img_info in enumerate(img_list[:8]):
                    xref = img_info[0]
                    try:
                        base = doc.extract_image(xref)
                        w, h = base.get("width", 0), base.get("height", 0)
                        if w >= 120 and h >= 80:
                            ext = base.get("ext", "png")
                            out_name = f"p{pno:02d}_img{img_idx + 1}.{ext}"
                            out_path = figures_dir / out_name
                            out_path.write_bytes(base["image"])
                            extracted_images.append({
                                "path": str(out_path),
                                "page": pno,
                                "width": w,
                                "height": h,
                                "method": "embedded_raster",
                                "nearest_caption_id": None,
                            })
                        elif 40 <= w < 220 and 18 <= h < 70:
                            # Potential formula-as-image cue
                            anomalies.append({
                                "type": "possible_formula_as_image",
                                "severity": "INFO",
                                "page": pno,
                                "detail": f"Small inline image ({w}x{h}px) on page {pno}; may be an equation or symbol rendered as an image.",
                            })
                    except Exception:
                        continue

                # Caption-anchored figure region crop (captures vector PDF figures!)
                blocks = page.get_text("blocks")
                cap_re = re.compile(r"^\s*((?:Figure|Fig\.?|图)\s*[A-Za-z]?\d+(?:\.\d+)?)\s*[:：.\-–—]", re.I)
                page_rect = page.rect
                for b_idx, blk in enumerate(blocks):
                    bx0, by0, bx1, by1, btext = blk[0], blk[1], blk[2], blk[3], blk[4]
                    cm = cap_re.match(btext or "")
                    if not cm:
                        continue
                    raw_id = re.sub(r"\s+", "_", cm.group(1).strip().replace(".", ""))
                    # Heuristic: figures usually sit above their caption
                    # Find nearest text block above caption (with >= 60 chars) to bound top of figure
                    top_limit = max(page_rect.y0 + 28, by0 - page_rect.height * 0.48)
                    for other in blocks:
                        ox0, oy0, ox1, oy1, otext = other[0], other[1], other[2], other[3], other[4]
                        if oy1 < by0 - 10 and oy1 > top_limit and len((otext or "").strip()) > 90:
                            # Check horizontal overlap
                            if min(ox1, bx1) - max(ox0, bx0) > 40:
                                top_limit = max(top_limit, oy1 + 4)
                    crop_h = by0 - top_limit
                    if crop_h >= 60:
                        left_x = max(page_rect.x0 + 18, min(bx0 - 12, page_rect.x0 + 36))
                        right_x = min(page_rect.x1 - 18, max(bx1 + 12, page_rect.x1 - 36))
                        clip = pymupdf.Rect(left_x, top_limit, right_x, min(page_rect.y1 - 10, by0 - 2))
                        if clip.width >= 100 and clip.height >= 60:
                            try:
                                pix = page.get_pixmap(clip=clip, dpi=180)
                                crop_path = figures_dir / f"p{pno:02d}_{raw_id}_crop.png"
                                pix.save(str(crop_path))
                                extracted_images.append({
                                    "path": str(crop_path),
                                    "page": pno,
                                    "width": pix.width,
                                    "height": pix.height,
                                    "method": "caption_region_crop",
                                    "nearest_caption_id": cm.group(1).strip(),
                                })
                            except Exception:
                                pass

                pages.append({
                    "page": pno,
                    "char_count": len(text),
                    "ocr_used": ocr_used,
                    "text": text,
                })
            doc.close()
        except Exception as exc:
            anomalies.append({
                "type": "pymupdf_error",
                "severity": "WARNING",
                "detail": f"PyMuPDF failed on {pdf_path.name}: {exc}",
            })

    # Fallback 1: pypdf
    if not pages and env["python_modules"].get("pypdf"):
        try:
            from pypdf import PdfReader  # type: ignore
            reader = PdfReader(str(pdf_path))
            if reader.is_encrypted:
                anomalies.append({
                    "type": "encrypted_pdf",
                    "severity": "CRITICAL",
                    "detail": f"PDF {pdf_path.name} is encrypted.",
                })
                return {
                    "source_file": str(pdf_path),
                    "backend": "pypdf",
                    "encrypted": True,
                    "page_count": 0,
                    "pages": [],
                    "anomalies": anomalies,
                    "extracted_images": [],
                }
            backend_used = "pypdf"
            page_count = len(reader.pages)
            for i, page in enumerate(reader.pages):
                txt = page.extract_text() or ""
                pages.append({"page": i + 1, "char_count": len(txt), "ocr_used": False, "text": txt})
        except Exception as exc:
            anomalies.append({"type": "pypdf_error", "severity": "WARNING", "detail": str(exc)})

    # Fallback 2: pdftotext
    if not pages and env["tools"].get("pdftotext"):
        try:
            raw = subprocess.check_output(
                [env["tools"]["pdftotext"], "-layout", str(pdf_path), "-"],
                stderr=subprocess.PIPE,
                text=True,
                timeout=30,
            )
            backend_used = "pdftotext"
            raw_pages = raw.split("\f")
            if raw_pages and not raw_pages[-1].strip():
                raw_pages = raw_pages[:-1]
            page_count = len(raw_pages)
            for i, txt in enumerate(raw_pages):
                pages.append({"page": i + 1, "char_count": len(txt), "ocr_used": False, "text": txt})
        except Exception as exc:
            anomalies.append({"type": "pdftotext_error", "severity": "CRITICAL", "detail": str(exc)})

    return {
        "source_file": str(pdf_path),
        "backend": backend_used or "none",
        "encrypted": False,
        "page_count": page_count,
        "pages": pages,
        "anomalies": anomalies,
        "extracted_images": extracted_images,
    }


def extract_text_source(path: Path) -> Dict[str, Any]:
    text = path.read_text(encoding="utf-8", errors="replace")
    # Split long markdown/tex into pseudo-pages by formfeed or ~3500 chars for citation granularity
    if "\f" in text:
        chunks = [c for c in text.split("\f") if c.strip()]
    else:
        chunks = [text[i : i + 3500] for i in range(0, max(len(text), 1), 3500)]
    pages = [{"page": i + 1, "char_count": len(c), "ocr_used": False, "text": c} for i, c in enumerate(chunks)]
    return {
        "source_file": str(path),
        "backend": f"text_{path.suffix.lstrip('.') or 'plain'}",
        "encrypted": False,
        "page_count": len(pages),
        "pages": pages,
        "anomalies": [],
        "extracted_images": [],
    }


def inspect_pptx_stdlib(pptx_path: Path) -> Dict[str, Any]:
    """Inspect PPTX dimensions, layouts, theme colors/fonts, and existing slides via stdlib zipfile+XML."""
    ns = {
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    }
    info: Dict[str, Any] = {
        "path": str(pptx_path),
        "inspector": "stdlib_ooxml",
        "width_in": 13.333,
        "height_in": 7.5,
        "theme_colors": {},
        "theme_fonts": {},
        "layouts": [],
        "existing_slides": [],
        "footer_reserved_top_in": 6.95,
    }
    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = set(zf.namelist())
        if "ppt/presentation.xml" in names:
            root = ET.fromstring(zf.read("ppt/presentation.xml"))
            sld_sz = root.find(".//p:sldSz", ns)
            if sld_sz is not None:
                cx = int(sld_sz.attrib.get("cx", int(13.333 * EMU_PER_INCH)))
                cy = int(sld_sz.attrib.get("cy", int(7.5 * EMU_PER_INCH)))
                info["width_in"] = round(cx / EMU_PER_INCH, 3)
                info["height_in"] = round(cy / EMU_PER_INCH, 3)
                info["footer_reserved_top_in"] = round(info["height_in"] - 0.52, 3)

        # Theme colors and fonts
        theme_files = sorted(n for n in names if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
        if theme_files:
            troot = ET.fromstring(zf.read(theme_files[0]))
            clr_scheme = troot.find(".//a:clrScheme", ns)
            if clr_scheme is not None:
                for child in clr_scheme:
                    tag = child.tag.split("}")[-1]
                    srgb = child.find("a:srgbClr", ns)
                    sysclr = child.find("a:sysClr", ns)
                    if srgb is not None and "val" in srgb.attrib:
                        info["theme_colors"][tag] = "#" + srgb.attrib["val"]
                    elif sysclr is not None and "lastClr" in sysclr.attrib:
                        info["theme_colors"][tag] = "#" + sysclr.attrib["lastClr"]
            for font_role in ["majorFont", "minorFont"]:
                fe = troot.find(f".//a:{font_role}/a:latin", ns)
                ea = troot.find(f".//a:{font_role}/a:ea", ns)
                if fe is not None:
                    info["theme_fonts"][font_role] = fe.attrib.get("typeface", "")
                if ea is not None and ea.attrib.get("typeface"):
                    info["theme_fonts"][f"{font_role}_ea"] = ea.attrib.get("typeface", "")

        # Layouts
        layout_files = sorted(
            (n for n in names if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", n)),
            key=lambda x: int(re.search(r"(\d+)", x).group(1)),
        )
        for idx, lf in enumerate(layout_files):
            lroot = ET.fromstring(zf.read(lf))
            csld = lroot.find("p:cSld", ns)
            lname = csld.attrib.get("name", f"Layout_{idx}") if csld is not None else f"Layout_{idx}"
            phs = []
            for sp in lroot.findall(".//p:sp", ns):
                ph = sp.find(".//p:ph", ns)
                if ph is None:
                    continue
                cnv = sp.find(".//p:cNvPr", ns)
                xfrm = sp.find(".//a:xfrm", ns)
                bbox = {}
                if xfrm is not None:
                    off = xfrm.find("a:off", ns)
                    ext = xfrm.find("a:ext", ns)
                    if off is not None and ext is not None:
                        bbox = {
                            "left_in": round(int(off.attrib.get("x", 0)) / EMU_PER_INCH, 3),
                            "top_in": round(int(off.attrib.get("y", 0)) / EMU_PER_INCH, 3),
                            "width_in": round(int(ext.attrib.get("cx", 0)) / EMU_PER_INCH, 3),
                            "height_in": round(int(ext.attrib.get("cy", 0)) / EMU_PER_INCH, 3),
                        }
                phs.append({
                    "idx": int(ph.attrib.get("idx", 0)) if ph.attrib.get("idx", "").isdigit() else ph.attrib.get("idx", 0),
                    "type": ph.attrib.get("type", "body"),
                    "name": cnv.attrib.get("name", "") if cnv is not None else "",
                    **bbox,
                })
            info["layouts"].append({"index": idx, "name": lname, "placeholders": phs})

        # Existing slides
        slide_files = sorted(
            (n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
            key=lambda x: int(re.search(r"(\d+)", x).group(1)),
        )
        for s_idx, sf in enumerate(slide_files, start=1):
            sroot = ET.fromstring(zf.read(sf))
            texts = [t.text for t in sroot.findall(".//a:t", ns) if t.text and t.text.strip()]
            tbl_count = len(sroot.findall(".//a:tbl", ns))
            pic_count = len(sroot.findall(".//p:pic", ns))
            notes_path = f"ppt/notesSlides/notesSlide{s_idx}.xml"
            notes_text = ""
            if notes_path in names:
                nroot = ET.fromstring(zf.read(notes_path))
                notes_text = " ".join(t.text.strip() for t in nroot.findall(".//a:t", ns) if t.text and t.text.strip())
            info["existing_slides"].append({
                "slide_index": s_idx,
                "title_guess": texts[0][:120] if texts else "",
                "text_preview": " | ".join(texts)[:500],
                "table_count": tbl_count,
                "image_count": pic_count,
                "notes_preview": notes_text[:300],
            })
    return info


def inspect_pptx(pptx_path: Path, env: Dict[str, Any]) -> Dict[str, Any]:
    base = inspect_pptx_stdlib(pptx_path)
    if env["python_modules"].get("pptx"):
        try:
            from pptx import Presentation  # type: ignore
            prs = Presentation(str(pptx_path))
            base["inspector"] = "python-pptx+ooxml"
            base["width_in"] = round(prs.slide_width / EMU_PER_INCH, 3)
            base["height_in"] = round(prs.slide_height / EMU_PER_INCH, 3)
            layouts = []
            for idx, lay in enumerate(prs.slide_layouts):
                phs = []
                for ph in lay.placeholders:
                    phs.append({
                        "idx": ph.placeholder_format.idx,
                        "type": str(ph.placeholder_format.type),
                        "name": ph.name,
                        "left_in": round(ph.left / EMU_PER_INCH, 3),
                        "top_in": round(ph.top / EMU_PER_INCH, 3),
                        "width_in": round(ph.width / EMU_PER_INCH, 3),
                        "height_in": round(ph.height / EMU_PER_INCH, 3),
                    })
                layouts.append({"index": idx, "name": lay.name, "placeholders": phs})
            base["layouts"] = layouts
            slides_out = []
            for s_idx, sl in enumerate(prs.slides, start=1):
                title_txt = ""
                try:
                    if sl.shapes.title and sl.shapes.title.text:
                        title_txt = sl.shapes.title.text.strip()
                except Exception:
                    pass
                all_txt = []
                tbl_c, pic_c = 0, 0
                for sh in sl.shapes:
                    if sh.has_text_frame:
                        t = sh.text_frame.text.strip()
                        if t:
                            all_txt.append(t)
                    if sh.has_table:
                        tbl_c += 1
                    if sh.shape_type == 13:  # PICTURE
                        pic_c += 1
                notes_txt = ""
                try:
                    if sl.has_notes_slide and sl.notes_slide.notes_text_frame:
                        notes_txt = sl.notes_slide.notes_text_frame.text.strip()
                except Exception:
                    pass
                slides_out.append({
                    "slide_index": s_idx,
                    "layout_name": sl.slide_layout.name,
                    "title_guess": title_txt or (all_txt[0][:120] if all_txt else ""),
                    "text_preview": " | ".join(all_txt)[:600],
                    "table_count": tbl_c,
                    "image_count": pic_c,
                    "notes_preview": notes_txt[:350],
                })
            base["existing_slides"] = slides_out
        except Exception as exc:
            base["python_pptx_warning"] = str(exc)

    # Check font availability for template declared fonts
    declared_fonts = [v for v in base.get("theme_fonts", {}).values() if v]
    base["font_resolution"] = {
        "latin_major": resolve_safe_font(base.get("theme_fonts", {}).get("majorFont"), env, prefer_cjk=False),
        "latin_minor": resolve_safe_font(base.get("theme_fonts", {}).get("minorFont"), env, prefer_cjk=False),
        "cjk_recommended": resolve_safe_font(base.get("theme_fonts", {}).get("minorFont_ea") or "Microsoft YaHei", env, prefer_cjk=True),
        "declared_fonts": declared_fonts,
    }
    return base


def parse_constraints_from_text(text: str) -> Dict[str, Any]:
    constraints: Dict[str, Any] = {}
    # Slide count patterns: "8-12 slides", "10 slides", "8至12页", "10页"
    m_range = re.search(r"(\d{1,2})\s*[-–~至到]\s*(\d{1,2})\s*(?:slides?|pages?|页)", text, re.I)
    if m_range:
        constraints["min_slides"] = int(m_range.group(1))
        constraints["max_slides"] = int(m_range.group(2))
    else:
        m_exact = re.search(r"(?:exactly|target|total|共|限制|不超过|最多|约)?\s*(\d{1,2})\s*(?:slides?|页)", text, re.I)
        if m_exact:
            n = int(m_exact.group(1))
            if 3 <= n <= 40:
                constraints["target_slides"] = n
    # Duration patterns: "10 minutes", "15-minute", "10分钟"
    m_dur = re.search(r"(\d{1,2})\s*(?:-?\s*minutes?|mins?|分钟)", text, re.I)
    if m_dur:
        constraints["duration_minutes"] = int(m_dur.group(1))
    return constraints


def discover_case_inputs(case_dir: Optional[Path], args: argparse.Namespace) -> Dict[str, Any]:
    inventory: List[Dict[str, Any]] = []
    case_json_path: Optional[Path] = Path(args.case_json) if args.case_json else None
    task_md_path: Optional[Path] = Path(args.task_md) if args.task_md else None
    paper_paths: List[Path] = [Path(p) for p in (args.paper or [])]
    template_path: Optional[Path] = Path(args.template) if args.template else None
    starting_deck_path: Optional[Path] = Path(args.starting_deck) if args.starting_deck else None

    if case_dir and case_dir.exists():
        for p in sorted(case_dir.rglob("*")):
            if not p.is_file():
                continue
            rel = str(p.relative_to(case_dir)).replace("\\", "/")
            inventory.append({
                "path": str(p),
                "relative_path": rel,
                "ext": p.suffix.lower(),
                "size_bytes": p.stat().st_size,
                "sha256_short": sha256_short(p),
            })
            low = rel.lower()
            if case_json_path is None and p.name.lower() == "case.json":
                case_json_path = p
            if task_md_path is None and p.name.lower() == "task.md":
                task_md_path = p
            if p.suffix.lower() in {".pptx", ".potx"}:
                if any(k in low for k in ["start", "draft", "existing", "initial", "adapt", "edit", "base_deck"]):
                    if starting_deck_path is None:
                        starting_deck_path = p
                elif any(k in low for k in ["template", "master", "theme", "模板"]):
                    if template_path is None:
                        template_path = p
                elif template_path is None:
                    template_path = p
                elif starting_deck_path is None:
                    starting_deck_path = p

    case_data: Dict[str, Any] = {}
    if case_json_path and case_json_path.exists():
        try:
            case_data = json.loads(case_json_path.read_text(encoding="utf-8"))
        except Exception as exc:
            case_data = {"_parse_error": str(exc)}

    # Resolve explicit paths mentioned in case.json
    def resolve_ref(val: Any) -> Optional[Path]:
        if not isinstance(val, str) or not val.strip():
            return None
        cand = Path(val)
        if cand.exists():
            return cand
        if case_dir:
            cand2 = case_dir / val.lstrip("/")
            if cand2.exists():
                return cand2
        return None

    for key in ["template", "template_path", "pptx_template"]:
        p = resolve_ref(case_data.get(key))
        if p and template_path is None:
            template_path = p
    for key in ["starting_deck", "starting_deck_path", "initial_deck", "draft_deck"]:
        p = resolve_ref(case_data.get(key))
        if p and starting_deck_path is None:
            starting_deck_path = p
    for key in ["paper", "paper_path", "pdf", "pdf_path", "source_paper"]:
        p = resolve_ref(case_data.get(key))
        if p and p not in paper_paths:
            paper_paths.append(p)

    # Auto-collect paper PDFs/TeX/MD if none explicitly passed
    if not paper_paths and case_dir and case_dir.exists():
        for item in inventory:
            p = Path(item["path"])
            if p == case_json_path or p == task_md_path:
                continue
            if p.suffix.lower() in {".pdf", ".tex", ".md", ".txt"}:
                paper_paths.append(p)

    task_md_text = ""
    if task_md_path and task_md_path.exists():
        task_md_text = task_md_path.read_text(encoding="utf-8", errors="replace")

    inferred_constraints = parse_constraints_from_text(task_md_text + "\n" + json.dumps(case_data, ensure_ascii=False))
    # Merge explicit case_data constraints
    for k in ["case_id", "audience", "duration_minutes", "slide_count", "min_slides", "max_slides", "language", "output_contract"]:
        if k in case_data and case_data[k] is not None:
            inferred_constraints[k] = case_data[k]

    task_mode = "create_fresh"
    if starting_deck_path:
        task_mode = "adapt_starting_deck"
    elif template_path:
        task_mode = "create_from_template"

    return {
        "case_id": case_data.get("case_id", case_dir.name if case_dir else "local_case"),
        "task_mode": task_mode,
        "case_json_path": str(case_json_path) if case_json_path else None,
        "task_md_path": str(task_md_path) if task_md_path else None,
        "paper_paths": [str(p) for p in paper_paths],
        "template_path": str(template_path) if template_path else None,
        "starting_deck_path": str(starting_deck_path) if starting_deck_path else None,
        "constraints": inferred_constraints,
        "output_contract": case_data.get("output_contract"),
        "raw_case_json": case_data,
        "task_md_excerpt": task_md_text[:4000],
        "inventory": inventory,
        "grounding_warning": "Always verify all scientific claims, numbers, units, and figure labels directly against the extracted paper text and images; never rely on metadata or domain labels alone.",
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract grounded paper, figure/table registry, template, and environment specs.")
    parser.add_argument("--case-dir", type=str, default=None, help="Input case directory (e.g. /input)")
    parser.add_argument("--work-dir", type=str, required=True, help="Working directory for extracted artifacts (e.g. /app/work)")
    parser.add_argument("--paper", action="append", default=[], help="Explicit paper PDF/TeX/MD path (repeatable)")
    parser.add_argument("--template", type=str, default=None, help="Explicit PPTX template path")
    parser.add_argument("--starting-deck", type=str, default=None, help="Explicit starting PPTX deck path to adapt/edit")
    parser.add_argument("--case-json", type=str, default=None, help="Explicit case.json path")
    parser.add_argument("--task-md", type=str, default=None, help="Explicit task.md path")
    args = parser.parse_args()

    work_dir = Path(args.work_dir)
    work_dir.mkdir(parents=True, exist_ok=True)
    figures_dir = work_dir / "figures"
    figures_dir.mkdir(parents=True, exist_ok=True)

    env = detect_environment()
    case_dir = Path(args.case_dir) if args.case_dir else None
    brief = discover_case_inputs(case_dir, args)

    # Extract all paper sources
    documents: List[Dict[str, Any]] = []
    all_pages: List[Dict[str, Any]] = []
    all_anomalies: List[Dict[str, Any]] = []
    all_images: List[Dict[str, Any]] = []

    for p_str in brief["paper_paths"]:
        p = Path(p_str)
        if not p.exists():
            all_anomalies.append({"type": "missing_source_file", "severity": "CRITICAL", "detail": f"File not found: {p}"})
            continue
        if p.suffix.lower() == ".pdf":
            doc_res = extract_pdf(p, figures_dir, env)
        else:
            doc_res = extract_text_source(p)
        documents.append({
            "source_file": doc_res["source_file"],
            "backend": doc_res["backend"],
            "encrypted": doc_res["encrypted"],
            "page_count": doc_res["page_count"],
            "sha256_short": sha256_short(p),
        })
        for pg in doc_res["pages"]:
            pg["source_file"] = doc_res["source_file"]
            all_pages.append(pg)
        all_anomalies.extend(doc_res["anomalies"])
        all_images.extend(doc_res["extracted_images"])

    fig_table_registry = extract_figures_and_tables(all_pages)
    sections = extract_sections(all_pages)
    numeric_index = extract_numeric_index(all_pages)

    # Link cropped images to figure registry items
    for img in all_images:
        cid = img.get("nearest_caption_id")
        if cid:
            norm_cid = re.sub(r"^Figure\b", "Fig.", cid, flags=re.I)
            norm_cid = re.sub(r"^Fig\b(?!\.)", "Fig.", norm_cid, flags=re.I)
            for item in fig_table_registry:
                if item["id"].lower() == norm_cid.lower() and not item["cropped_image_path"]:
                    item["cropped_image_path"] = img["path"]

    # Detect dominant language (CJK vs English)
    full_sample = " ".join(pg["text"][:1500] for pg in all_pages[:5])
    cjk_chars = len(re.findall(r"[\u4e00-\u9fff]", full_sample))
    detected_language = "zh" if cjk_chars > 80 else "en"

    # Inspect template & starting deck
    template_spec: Dict[str, Any] = {"has_template": False, "has_starting_deck": False}
    if brief["template_path"] and Path(brief["template_path"]).exists():
        template_spec["has_template"] = True
        template_spec["template"] = inspect_pptx(Path(brief["template_path"]), env)
    if brief["starting_deck_path"] and Path(brief["starting_deck_path"]).exists():
        template_spec["has_starting_deck"] = True
        template_spec["starting_deck"] = inspect_pptx(Path(brief["starting_deck_path"]), env)
    if not template_spec["has_template"] and not template_spec["has_starting_deck"]:
        template_spec["fallback_default"] = {
            "width_in": 13.333,
            "height_in": 7.5,
            "recommended_font": resolve_safe_font(None, env, prefer_cjk=(detected_language == "zh")),
        }

    # Remove internal helper dict before JSON serialization
    env_public = {k: v for k, v in env.items() if not k.startswith("_")}

    paper_extract = {
        "case_id": brief["case_id"],
        "detected_language": detected_language,
        "documents": documents,
        "total_pages": len(all_pages),
        "sections": sections,
        "figures_and_tables": fig_table_registry,
        "extracted_images": all_images,
        "numeric_index_count": len(numeric_index),
        "numeric_index": numeric_index,
        "anomalies": all_anomalies,
        "pages": all_pages,
    }

    (work_dir / "case_brief.json").write_text(json.dumps(brief, ensure_ascii=False, indent=2), encoding="utf-8")
    (work_dir / "paper_extract.json").write_text(json.dumps(paper_extract, ensure_ascii=False, indent=2), encoding="utf-8")
    (work_dir / "template_spec.json").write_text(json.dumps(template_spec, ensure_ascii=False, indent=2), encoding="utf-8")
    (work_dir / "env_info.json").write_text(json.dumps(env_public, ensure_ascii=False, indent=2), encoding="utf-8")

    # Compact console summary for fast agent reading
    summary = {
        "case_id": brief["case_id"],
        "task_mode": brief["task_mode"],
        "detected_language": detected_language,
        "documents": len(documents),
        "total_pages": len(all_pages),
        "sections_found": len(sections),
        "figures_and_tables_found": len(fig_table_registry),
        "extracted_images": len(all_images),
        "numeric_claims_indexed": len(numeric_index),
        "anomalies": all_anomalies,
        "has_template": template_spec["has_template"],
        "has_starting_deck": template_spec["has_starting_deck"],
        "constraints": brief["constraints"],
        "tools_available": {k: bool(v) for k, v in env_public["tools"].items()},
        "outputs_written": [
            str(work_dir / "case_brief.json"),
            str(work_dir / "paper_extract.json"),
            str(work_dir / "template_spec.json"),
            str(work_dir / "env_info.json"),
        ],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
