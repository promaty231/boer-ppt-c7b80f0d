#!/usr/bin/env python3
"""Package final Harbor-compliant /app/output/result.json with dynamic output_contract binding.

Verifies every referenced deliverable exists on disk, derives honest status,
aggregates full provenance/sources/uncertainty/change_records, and populates
all fields required by case.json's output_contract.
"""

from __future__ import annotations

import argparse
import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional


def load_json_opt(path_str: Optional[str]) -> Dict[str, Any]:
    if not path_str:
        return {}
    p = Path(path_str)
    if not p.exists():
        return {}
    return json.loads(p.read_text(encoding="utf-8"))


def rel_or_str(path_str: Optional[str], base: Path) -> Optional[str]:
    if not path_str:
        return None
    p = Path(path_str)
    if not p.exists():
        return None
    try:
        return str(p.relative_to(base)).replace("\\", "/")
    except ValueError:
        return str(p)


def collect_output_contract_keys(contract: Any) -> List[str]:
    if isinstance(contract, list):
        return [str(x) for x in contract if isinstance(x, str)]
    if isinstance(contract, dict):
        if isinstance(contract.get("required"), list):
            return [str(x) for x in contract["required"]]
        if isinstance(contract.get("properties"), dict):
            return list(contract["properties"].keys())
        if isinstance(contract.get("fields"), list):
            return [str(x.get("name", x)) if isinstance(x, dict) else str(x) for x in contract["fields"]]
        if isinstance(contract.get("fields"), dict):
            return list(contract["fields"].keys())
        return [k for k in contract.keys() if not k.startswith("_")]
    return []


def main() -> int:
    parser = argparse.ArgumentParser(description="Package verified Harbor result.json matching case output_contract.")
    parser.add_argument("--output-dir", required=True, help="Final output directory (e.g. /app/output)")
    parser.add_argument("--plan", required=True, help="Path to slide_plan.json")
    parser.add_argument("--pptx", required=True, help="Path to final editable .pptx")
    parser.add_argument("--case-brief", default=None, help="Path to case_brief.json")
    parser.add_argument("--paper-extract", default=None, help="Path to paper_extract.json")
    parser.add_argument("--audit-report", default=None, help="Path to audit_report.json")
    parser.add_argument("--render-report", default=None, help="Path to render_report.json")
    parser.add_argument("--build-manifest", default=None, help="Path to build_manifest.json")
    parser.add_argument("--extra-json", default=None, help="Optional JSON file with extra case-specific contract fields")
    args = parser.parse_args()

    out_dir = Path(args.output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    pptx_path = Path(args.pptx)

    plan = load_json_opt(args.plan)
    brief = load_json_opt(args.case_brief)
    paper = load_json_opt(args.paper_extract)
    audit = load_json_opt(args.audit_report)
    render = load_json_opt(args.render_report or str(out_dir / "render_report.json"))
    manifest = load_json_opt(args.build_manifest or str(out_dir / "build_manifest.json"))
    ev_map = load_json_opt(str(out_dir / "evidence_map.json"))
    extra = load_json_opt(args.extra_json)

    case_id = brief.get("case_id") or plan.get("case_id") or "unknown_case"

    # Verify deliverables on disk
    pdf_path = render.get("pdf_path")
    if pdf_path and not Path(pdf_path).exists():
        pdf_path = None
    pngs = [p for p in render.get("preview_pngs", []) if Path(p).exists()]

    deliverables = {
        "editable_pptx": rel_or_str(str(pptx_path), out_dir),
        "editable_pptx_exists": pptx_path.exists(),
        "rendered_pdf": rel_or_str(pdf_path, out_dir),
        "preview_pngs": [rel_or_str(p, out_dir) for p in pngs],
        "evidence_map_json": rel_or_str(str(out_dir / "evidence_map.json"), out_dir),
        "evidence_map_md": rel_or_str(str(out_dir / "evidence_map.md"), out_dir),
        "speaker_notes_md": rel_or_str(str(out_dir / "speaker_notes.md"), out_dir),
        "render_report_json": rel_or_str(str(out_dir / "render_report.json"), out_dir),
    }

    # Build narrative spine summary
    active_slides = [s for s in plan.get("slides", []) if str(s.get("operation", "")).lower() != "drop"]
    narrative_spine = [
        {
            "slide_index": idx,
            "role": s.get("role", ""),
            "action_title": s.get("action_title", ""),
            "core_claim": s.get("core_claim", s.get("action_title", "")),
            "time_budget_sec": (s.get("speaker_notes") or {}).get("time_budget_sec") if isinstance(s.get("speaker_notes"), dict) else None,
        }
        for idx, s in enumerate(active_slides, start=1)
    ]

    # Aggregate honest sources
    sources: List[Dict[str, Any]] = []
    for doc in paper.get("documents", []):
        sources.append({
            "file": doc.get("source_file"),
            "backend": doc.get("backend"),
            "page_count": doc.get("page_count"),
            "sha256_short": doc.get("sha256_short"),
            "encrypted": doc.get("encrypted", False),
        })
    for key, role in [("template_path", "template_pptx"), ("starting_deck_path", "starting_deck_pptx")]:
        if brief.get(key):
            sources.append({"file": brief[key], "role": role})

    # Aggregate honest uncertainty / limitations
    uncertainty: List[Dict[str, Any]] = []
    for anom in paper.get("anomalies", []):
        uncertainty.append({"source": "paper_extraction", **anom})
    for sub in manifest.get("font_substitutions", []):
        uncertainty.append({
            "source": "font_resolution",
            "severity": "INFO",
            "detail": f"Font '{sub.get('requested')}' substituted with installed font '{sub.get('resolved')}' to preserve PDF render stability.",
        })
    for fw in render.get("font_warnings", []):
        uncertainty.append({"source": "libreoffice_render", "severity": "WARNING", "detail": fw})
    if render.get("render_status") not in {"rendered_pdf_and_png", "pdf_rendered"}:
        uncertainty.append({
            "source": "render",
            "severity": "WARNING",
            "detail": f"Render status is '{render.get('render_status', 'unknown')}': {render.get('detail', 'PDF/PNG preview not generated.')}",
        })
    for idx, s in enumerate(active_slides, start=1):
        if s.get("uncertainty"):
            uncertainty.append({"source": f"slide_{idx}", "severity": "INFO", "detail": str(s["uncertainty"])})
    for f in audit.get("findings", []):
        if f.get("severity") in {"CRITICAL", "WARNING"}:
            uncertainty.append({
                "source": f"audit_{f.get('gate')}",
                "severity": f.get("severity"),
                "slide": f.get("slide"),
                "code": f.get("code"),
                "detail": f.get("message"),
            })

    # Derive honest overall status
    crit_n = int((audit.get("counts") or {}).get("CRITICAL", 0))
    encrypted_all = bool(paper.get("documents")) and all(d.get("encrypted") for d in paper.get("documents", []))
    if not pptx_path.exists() or encrypted_all:
        status = "failed"
    elif crit_n > 0 or render.get("render_status") in {"render_failed", "tool_unavailable"}:
        status = "partial"
    else:
        status = "completed"

    render_and_version_record = {
        "source_pptx": deliverables["editable_pptx"],
        "exported_pdf": deliverables["rendered_pdf"],
        "preview_pngs": deliverables["preview_pngs"],
        "render_status": render.get("render_status", "unknown"),
        "build_engine": manifest.get("engine"),
        "task_mode": manifest.get("mode") or brief.get("task_mode"),
        "template_used": manifest.get("template_used"),
        "starting_deck_used": manifest.get("starting_deck_used"),
        "dimensions_in": [manifest.get("width_in"), manifest.get("height_in")],
        "font_family_used": manifest.get("font_family"),
        "font_substitutions": manifest.get("font_substitutions", []),
        "libreoffice_version": render.get("libreoffice_version"),
        "audit_pass": audit.get("overall_pass"),
        "audit_counts": audit.get("counts", {}),
    }

    change_records = list(manifest.get("change_records") or [])
    if not change_records:
        change_records.append({
            "action": "initial_build",
            "timestamp_utc": manifest.get("built_at_utc") or datetime.now(timezone.utc).isoformat(),
            "detail": f"Built {len(active_slides)}-slide editable academic presentation from source paper.",
        })

    result: Dict[str, Any] = {
        "case_id": case_id,
        "status": status,
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "deck_title": plan.get("deck_title", ""),
        "audience": plan.get("audience") or (brief.get("constraints") or {}).get("audience", "Academic audience"),
        "duration_minutes": plan.get("duration_minutes") or (brief.get("constraints") or {}).get("duration_minutes"),
        "slide_count": len(active_slides),
        "summary": (
            f"Generated {len(active_slides)}-slide editable academic presentation for '{plan.get('deck_title', case_id)}' "
            f"with page-level paper evidence mapping, separated speaker notes, and 8-gate audit "
            f"(CRITICAL={crit_n}, WARNING={(audit.get('counts') or {}).get('WARNING', 0)}, render={render.get('render_status')})."
        ),
        "deliverables": deliverables,
        "narrative_spine": narrative_spine,
        "slide_evidence_map": ev_map.get("slides", []),
        "render_and_version_record": render_and_version_record,
        "sources": sources,
        "uncertainty": uncertainty,
        "change_records": change_records,
    }

    # Dynamic alias binding for any case-specific output_contract fields
    alias_pool: Dict[str, Any] = {
        "case_id": case_id,
        "status": status,
        "pptx_path": deliverables["editable_pptx"],
        "presentation_path": deliverables["editable_pptx"],
        "presentation_file": deliverables["editable_pptx"],
        "deck_path": deliverables["editable_pptx"],
        "editable_deck": deliverables["editable_pptx"],
        "pdf_path": deliverables["rendered_pdf"],
        "rendered_pdf": deliverables["rendered_pdf"],
        "preview_images": deliverables["preview_pngs"],
        "previews": deliverables["preview_pngs"],
        "evidence_map": ev_map.get("slides", []),
        "evidence_mapping": ev_map.get("slides", []),
        "evidence_map_path": deliverables["evidence_map_json"],
        "speaker_notes": deliverables["speaker_notes_md"],
        "speaker_notes_path": deliverables["speaker_notes_md"],
        "slides": narrative_spine,
        "slide_outline": narrative_spine,
        "outline": narrative_spine,
        "render_record": render_and_version_record,
        "version_record": render_and_version_record,
        "render_report": deliverables["render_report_json"],
        "sources": sources,
        "uncertainties": uncertainty,
        "uncertainty": uncertainty,
        "limitations": uncertainty,
        "change_records": change_records,
        "change_log": change_records,
        "modifications": change_records,
        "summary": result["summary"],
        "main_result": {
            "editable_pptx": deliverables["editable_pptx"],
            "rendered_pdf": deliverables["rendered_pdf"],
            "slide_count": len(active_slides),
            "narrative_spine": narrative_spine,
        },
        "artifacts": deliverables,
    }

    contract_keys = collect_output_contract_keys(brief.get("output_contract"))
    unmapped_keys: List[str] = []
    for k in contract_keys:
        if k in result:
            continue
        if k in extra:
            result[k] = extra[k]
        elif k in alias_pool:
            result[k] = alias_pool[k]
        else:
            unmapped_keys.append(k)

    # Merge any remaining explicit extra fields
    for k, v in extra.items():
        if k not in result:
            result[k] = v

    if unmapped_keys:
        result["_contract_unmapped_keys"] = unmapped_keys

    res_path = out_dir / "result.json"
    res_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps({
        "result_json": str(res_path),
        "case_id": case_id,
        "status": status,
        "slide_count": len(active_slides),
        "deliverables": deliverables,
        "contract_keys_checked": contract_keys,
        "unmapped_contract_keys": unmapped_keys,
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
