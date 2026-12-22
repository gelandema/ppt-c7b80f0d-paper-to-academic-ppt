#!/usr/bin/env python3
"""Bind the actual result to the official case contract and write an honest final result.

Usage:
  python finalize_result.py --case /input/case.json --task /input/task.md --out /app/output
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

from p2d_common import contains_token, deep_find_values, dump_json, load_json, notes_to_text, sha256

METADATA_KEYS = {"title", "description", "type", "version", "$schema", "additionalproperties", "required"}


def contract_spec(contract):
    """Return [(field_name, schema_or_None)] from common contract shapes."""
    if contract is None:
        return []
    if isinstance(contract, list):
        out = []
        for item in contract:
            if isinstance(item, str) and item.strip():
                out.append((item.strip(), None))
            elif isinstance(item, dict):
                name = item.get("name") or item.get("field") or item.get("key")
                if isinstance(name, str) and name.strip():
                    out.append((name.strip(), item if "type" in item else None))
        return out
    if isinstance(contract, dict):
        for key in ("fields", "output_contract_fields", "required_fields", "required", "outputs"):
            if key in contract:
                return contract_spec(contract[key])
        if isinstance(contract.get("properties"), dict):
            return [(str(k), v if isinstance(v, (dict, str)) else None) for k, v in contract["properties"].items()]
        out = []
        for k, v in contract.items():
            if str(k).lower() in METADATA_KEYS:
                continue
            if isinstance(v, (dict, str, type(None))):
                out.append((str(k), v if isinstance(v, (dict, str)) else None))
            elif isinstance(v, list):
                out.append((str(k), None))
        return out
    return []


def find_contract(case):
    for _, value in deep_find_values(case, {"output_contract"}):
        if isinstance(value, (dict, list)):
            return value
    # Some cases nest under task_spec/result_contract/artifact_contract.
    for key in ("output_contract", "output_contract_fields", "result_contract", "artifact_contract"):
        def walk(node):
            if isinstance(node, dict):
                if key in node and isinstance(node[key], (dict, list)):
                    return node[key]
                for v in node.values():
                    found = walk(v)
                    if found is not None:
                        return found
            elif isinstance(node, list):
                for v in node:
                    found = walk(v)
                    if found is not None:
                        return found
            return None
        found = walk(case)
        if found is not None:
            return found
    return None


def expected_type(schema):
    if isinstance(schema, dict):
        t = schema.get("type")
        if isinstance(t, list):
            t = next((x for x in t if x in {"array", "object", "boolean", "integer", "number", "string"}), None)
        if t in {"array", "object", "boolean", "integer", "number", "string"}:
            return t
    if isinstance(schema, str) and schema in {"array", "object", "boolean", "integer", "number", "string"}:
        return schema
    return "string"


def inventory(input_dir):
    root = Path(input_dir)
    records = []
    if not root.is_dir():
        return records
    for path in sorted(p for p in root.rglob("*") if p.is_file() and not p.is_symlink()):
        try:
            raw = path.read_bytes()
        except OSError:
            continue
        records.append({"path": str(path), "relative_path": path.relative_to(root).as_posix(),
                        "bytes": len(raw), "sha256": hashlib.sha256(raw).hexdigest()})
    return records


def write_speaker_notes(output_dir, outline, evidence_map):
    lines = ["# Speaker notes", ""]
    slides = outline.get("slides", [])
    ev_slides = evidence_map.get("slides", [])
    for i, slide in enumerate(slides, 1):
        lines.append("## Slide %d — %s" % (i, slide.get("title", "")))
        if slide.get("claim"):
            lines.append("")
            lines.append("**Claim:** " + str(slide.get("claim")))
        lines.append("")
        lines.append(notes_to_text(slide.get("notes")))
        ev = ev_slides[i - 1].get("evidence", []) if i - 1 < len(ev_slides) else []
        if ev:
            lines.append("")
            lines.append("**Evidence anchors:** " + "; ".join(
                "p.%s%s%s" % (x.get("page"), (" · " + str(x.get("figure") or x.get("table"))) if (x.get("figure") or x.get("table")) else "",
                              (" · " + str(x.get("section"))) if x.get("section") else "") for x in ev if isinstance(x, dict)))
        lines.append("")
    (output_dir / "speaker-notes.md").write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")


def resolve_value(name, schema, ctx):
    norm = re.sub(r"[^a-z0-9]+", "_", str(name).strip().lower()).strip("_")
    kind = expected_type(schema)
    output_dir = ctx["output_dir"]

    def file_value(*names):
        for candidate in names:
            if (output_dir / candidate).is_file():
                return candidate
        return None

    def object_or_path(filename, data=None, fallback=None):
        path = output_dir / filename
        if kind == "object":
            if data is not None:
                return data
            return load_json(path) if path.is_file() else fallback
        if kind == "array":
            if isinstance(data, list):
                return data
            if path.is_file():
                loaded = load_json(path)
                return loaded if isinstance(loaded, list) else [loaded]
            return None
        return filename if path.is_file() else None

    if norm in {"case_id", "task_id"}:
        return ctx["case_id"]
    if norm in {"status", "result_status"}:
        return ctx["result"].get("status")
    if norm in {"pipeline_status", "completion_status", "state"}:
        return ctx["result"].get("pipeline_status")
    if norm in {"slide_count", "slides_count", "page_count", "pages_count", "number_of_slides", "actual_slide_count", "n_slides", "total_slides"}:
        return ctx["slide_count"]
    if norm in {"language", "talk_language", "locale"}:
        return ctx["outline"].get("language")
    if norm in {"audience", "target_audience"}:
        return ctx["outline"].get("audience")
    if norm in {"duration_minutes", "time_minutes", "minutes", "duration_min"}:
        return ctx["outline"].get("time_minutes")
    if norm in {"duration_seconds", "time_seconds"}:
        value = ctx["outline"].get("time_minutes")
        return int(round(float(value) * 60)) if isinstance(value, (int, float)) else None
    if norm in {"title", "paper_title", "source_title"}:
        return ctx["source"].get("paper", {}).get("metadata", {}).get("title")
    if norm in {"template_preserved", "template_ok"}:
        return ctx["template_preserved"]
    if norm in {"exact_slide_count"}:
        return ctx["outline"].get("target_slide_count")
    if norm in {"contract_complete", "outputs_complete"}:
        return ctx["contract_complete"]
    # Presentation / editable output.
    presentation_keys = {
        "presentation", "presentation_path", "presentation_file", "pptx", "pptx_path",
        "deck", "deck_path", "editable_presentation", "editable_deck", "editable_source",
        "editable_file", "editable_pptx", "output_presentation", "output_deck",
        "artifact", "artifact_path", "output_artifact", "file", "output_file", "deliverable",
        "slides_pptx", "ppt", "ppt_path",
    }
    if norm in presentation_keys:
        value = file_value("presentation.pptx")
        if value and kind == "object":
            return {"path": value, "sha256": sha256(output_dir / value), "bytes": (output_dir / value).stat().st_size,
                    "slide_count": ctx["slide_count"], "editable": True}
        return value
    if norm in {"slides", "pages", "slide_list"}:
        if kind == "array":
            return ctx["slide_plan"].get("slides") if isinstance(ctx["slide_plan"], dict) else ctx["evidence_map"].get("slides")
        if "pdf" in str(schema or "").lower():
            return file_value("rendered/presentation.pdf")
        return file_value("rendered/presentation.pdf") or file_value("presentation.pptx")
    # PDF / rendered exports.
    if norm in {"rendered_pdf", "export_pdf", "export_artifact", "pdf", "pdf_path", "output_pdf",
                "presentation_pdf", "preview_pdf", "deck_pdf"} or (
            "pdf" in norm and not any(x in norm for x in ("source", "input", "original"))):
        value = file_value("rendered/presentation.pdf")
        if value and kind == "object":
            return {"path": value, "sha256": sha256(output_dir / value), "pages": ctx["render_report"].get("page_count") or ctx["slide_count"],
                    "renderer": ctx["render_report"].get("renderer")}
        return value
    if norm in {"source_pdf", "paper_pdf", "input_pdf", "original_pdf"}:
        return ctx["outline"].get("source_pdf")
    if any(tok in norm for tok in ("preview", "png", "slide_image", "page_image", "thumbnail", "screenshot", "rendered_page")):
        pngs = ctx["pngs"]
        contact = file_value("rendered/contact-sheet.png")
        if kind == "array":
            return pngs or None
        if kind == "object":
            return {"contact_sheet": contact, "pages": pngs} if (contact or pngs) else None
        if norm in {"preview_sheet", "contact_sheet", "visual_preview", "preview_image", "rendered_preview"}:
            return contact
        return contact or (pngs[0] if pngs else None)
    if norm in {"evidence_map", "evidence_mapping", "evidence_map_path", "evidence_report", "page_evidence", "page_evidence_map",
                "evidence", "content_map", "content_evidence_map", "slide_evidence_map"} or (
            "evidence" in norm and any(t in norm for t in ("map", "report", "json", "path"))):
        data = ctx["evidence_map"]
        if norm in {"evidence", "content_map", "slide_evidence_map"}:
            if kind == "array":
                return data.get("slides", [])
            if kind == "object":
                return data
        return object_or_path("evidence-map.json", data if kind == "object" else None)
    if norm in {"slide_plan", "slide_plan_path", "plan", "plan_path", "outline", "outline_path", "deck_outline"}:
        return object_or_path("slide-plan.json", ctx["slide_plan"] if kind == "object" else None)
    if norm in {"deck_spec", "deck_spec_path", "spec", "spec_path", "frozen_spec"}:
        return object_or_path("deck_spec.json", ctx["outline"] if kind == "object" else None)
    if norm in {"font_template", "font_template_path", "fonts", "font_report", "template_report", "theme_report"}:
        return object_or_path("font-template.json", ctx["font_template"] if kind == "object" else None)
    if norm in {"changes", "change_log", "change_log_path", "changes_path", "modifications", "revision_log", "history"}:
        return object_or_path("changes.json", ctx["changes"] if kind == "object" else None)
    if norm in {"run", "run_log", "run_log_path", "run_report", "execution_log", "execution_record"}:
        return object_or_path("run.json", ctx["run"] if kind == "object" else None)
    if norm in {"verification", "verification_report", "verification_path", "qa", "qa_report", "audit", "audit_report",
                "quality_report", "quality_check", "technical_verification"}:
        return object_or_path("verification.json", ctx["verification"] if kind == "object" else None)
    if norm in {"render_report", "render_report_path", "render_result", "render_log", "rendering", "rendered"}:
        return object_or_path("render-report.json", ctx["render_report"] if kind == "object" else None)
    if norm in {"visual_review", "visual_review_path", "visual_review_report", "visual_inspection", "visual_check",
                "review", "review_report", "inspection"}:
        data = ctx["visual_review"]
        if kind == "boolean":
            return bool(ctx["visual_all"])
        return object_or_path("visual-review.json", data if kind == "object" else None)
    if norm in {"visual_reviewed", "visual_review_complete", "all_pages_reviewed", "visual_review_passed"}:
        return bool(ctx["visual_all"])
    if norm in {"speaker_notes", "speaker_notes_path", "notes", "notes_path", "narration", "presenter_notes"}:
        if kind == "array":
            return [slide.get("notes") for slide in ctx["outline"].get("slides", [])]
        if kind == "object":
            return {"path": "speaker-notes.md", "slides": ctx["outline"].get("slides", [])}
        return "speaker-notes.md" if (output_dir / "speaker-notes.md").is_file() else None
    if norm in {"sources", "source_files", "source_artifacts", "inputs", "provenance", "input_provenance"}:
        if kind == "object":
            return ctx["result"].get("input_provenance")
        return ctx["result"].get("sources")
    if norm in {"uncertainty", "uncertainties", "limitations", "exceptions", "warnings", "issues", "unresolved"}:
        if kind == "string":
            return "; ".join(str(x) for x in (ctx["result"].get("exceptions") or [])) or None
        return ctx["result"].get("exceptions") or ctx["result"].get("limitations") or []
    if norm in {"compliance_checks", "compliance", "checks", "quality_checks", "validation_checks"}:
        return ctx["result"].get("compliance_checks")
    if norm in {"output_contract", "contract", "output_contract_fields"}:
        return ctx["output_contract"]
    if norm in {"artifacts", "outputs", "deliverables", "files"}:
        return ctx["result"].get("artifacts")
    if norm in {"evidence_verified", "quotes_verified", "citation_verified"}:
        return bool(ctx["verification"].get("status") == "passed")
    if norm in {"rendered", "render_verified", "office_verified", "pdf_verified"}:
        if kind == "boolean":
            return bool(ctx["render_report"].get("status") in {"passed", "ok", "rendered"} and ctx["render_report"].get("pdf"))
        return object_or_path("render-report.json", ctx["render_report"] if kind == "object" else None)
    if norm in {"input_sha256", "case_sha256"}:
        return sha256(ctx["case_path"])
    if norm in {"task_sha256"}:
        return sha256(ctx["task_path"])
    if norm in {"timing", "time_log", "time_record", "timing_report", "timing_path"}:
        return object_or_path("timing.json", load_json(output_dir / "timing.json") if (output_dir / "timing.json").is_file() else None,
                              ctx["result"].get("timing"))
    if norm in {"generated_utc", "created_utc", "timestamp"}:
        return ctx["result"].get("finalized_utc")
    if norm in {"result_json", "result_path"}:
        return "result.json"
    # Generic artifact binding by exact field-derived filename.
    if isinstance(ctx["result"].get(name), str) and (output_dir / ctx["result"][name]).is_file():
        return ctx["result"][name]
    stems = [name]
    for suffix in ("_path", "_file", "_output", "_artifact", "_json", "_report", "_md"):
        if name.endswith(suffix):
            stems.append(name[:-len(suffix)])
    for stem in stems:
        safe = re.sub(r"[^A-Za-z0-9_.-]+", "_", stem)
        for ext in (".json", ".pptx", ".pdf", ".png", ".md", ".txt"):
            candidate = output_dir / (safe + ext)
            if candidate.is_file() and candidate.name != "result.json":
                return candidate.name
    return None


def finalize(case_path, task_path, out_dir):
    case_path, task_path, out_dir = Path(case_path).resolve(), Path(task_path).resolve(), Path(out_dir).resolve()
    case = load_json(case_path)
    result_path = out_dir / "result.json"
    result = load_json(result_path) if result_path.is_file() else {}
    case_id = str(case.get("case_id", case.get("id", "")))
    if not case_id:
        raise ValueError("case.json has no case_id/id")
    if result.get("case_id") and str(result["case_id"]) != case_id:
        result.setdefault("exceptions", []).append("Overrode mismatched result.case_id with the actual case_id.")
    result["case_id"] = case_id
    outline = load_json(out_dir / "deck_spec.json") if (out_dir / "deck_spec.json").is_file() else {}
    if not outline and (out_dir.parent / "outline.json").is_file():
        outline = load_json(out_dir.parent / "outline.json")
    verification = load_json(out_dir / "verification.json") if (out_dir / "verification.json").is_file() else {}
    render_report = load_json(out_dir / "render-report.json") if (out_dir / "render-report.json").is_file() else {}
    evidence_map = load_json(out_dir / "evidence-map.json") if (out_dir / "evidence-map.json").is_file() else {}
    slide_plan = load_json(out_dir / "slide-plan.json") if (out_dir / "slide-plan.json").is_file() else {}
    changes = load_json(out_dir / "changes.json") if (out_dir / "changes.json").is_file() else {}
    run_record = load_json(out_dir / "run.json") if (out_dir / "run.json").is_file() else {}
    font_template = load_json(out_dir / "font-template.json") if (out_dir / "font-template.json").is_file() else {}
    visual_review = load_json(out_dir / "visual-review.json") if (out_dir / "visual-review.json").is_file() else {}
    source = {}
    source_file = out_dir / "source.json"
    if source_file.is_file():
        source = load_json(source_file)
    else:
        candidates = [out_dir.parent / "source.json", out_dir.parent / "source" / "source.json"]
        source = next((load_json(p) for p in candidates if p.is_file()), {})
    # Speaker notes artifact.
    if outline:
        write_speaker_notes(out_dir, outline, evidence_map)
    deck_path = out_dir / "presentation.pptx"
    slide_count = 0
    if deck_path.is_file():
        try:
            from pptx import Presentation
            slide_count = len(Presentation(str(deck_path)).slides)
        except Exception as exc:  # noqa: BLE001
            result.setdefault("exceptions", []).append("PPTX reopen failed during finalization: " + str(exc))
    if not slide_count and isinstance(outline.get("slides"), list):
        slide_count = len(outline["slides"])
    pngs = ["rendered/slide-%03d.png" % i for i in range(1, slide_count + 1) if (out_dir / "rendered" / ("slide-%03d.png" % i)).is_file()]
    visual_pages = visual_review.get("pages_reviewed") or []
    visual_all = bool(visual_review.get("status") == "reviewed" and visual_review.get("all_pages_opened")
                      and slide_count and len(visual_pages) == slide_count)
    template_preserved = not any(i.get("code") in {"theme_preserved", "page_size", "master_relation"} and i.get("severity") == "failed"
                                 for i in verification.get("issues", []))
    # Compliance record: measured values, not adjectives.
    quote_total = quote_ok = 0
    numeric_total = numeric_ok = 0
    for slide_rec in evidence_map.get("slides", []):
        for ev in slide_rec.get("evidence", []):
            quote_total += 1
            quote_ok += bool(ev.get("quote_verified"))
    for item in evidence_map.get("numeric_audit", []):
        numeric_total += 1
        numeric_ok += bool(item.get("on_cited_page"))
    render_pages = render_report.get("page_count") if isinstance(render_report.get("page_count"), int) else len(render_report.get("pages", []) or [])
    issues = verification.get("issues", []) or []
    partial_issues = [i for i in issues if i.get("severity") == "partial"]
    failed_issues = [i for i in issues if i.get("severity") == "failed"]
    candidate_assets = []
    for slide_rec in evidence_map.get("slides", []):
        for asset in slide_rec.get("assets", []):
            if asset.get("review_status") == "candidate_visual" or asset.get("candidate_needs_review") and asset.get("review_status") != "verified_visual":
                candidate_assets.append({"slide": slide_rec.get("slide"), "figure_id": asset.get("figure_id"), "label": asset.get("label")})
    contract = find_contract(case)
    fields = contract_spec(contract)
    # Populate base result before resolving unknown fields.
    result.update({
        "status": result.get("status") or "partial",
        "checkpoint": "finalized",
        "presentation_path": "presentation.pptx" if deck_path.is_file() else None,
        "editable_presentation": "presentation.pptx" if deck_path.is_file() else None,
        "presentation_sha256": sha256(deck_path) if deck_path.is_file() else None,
        "slide_count": slide_count,
        "page_count": slide_count,
        "rendered_pdf": "rendered/presentation.pdf" if (out_dir / "rendered" / "presentation.pdf").is_file() else None,
        "preview_contact_sheet": "rendered/contact-sheet.png" if (out_dir / "rendered" / "contact-sheet.png").is_file() else None,
        "preview_pages": pngs,
        "evidence_map": "evidence-map.json" if (out_dir / "evidence-map.json").is_file() else None,
        "slide_plan": "slide-plan.json" if (out_dir / "slide-plan.json").is_file() else None,
        "font_template": "font-template.json" if (out_dir / "font-template.json").is_file() else None,
        "changes": "changes.json" if (out_dir / "changes.json").is_file() else None,
        "run": "run.json" if (out_dir / "run.json").is_file() else None,
        "verification": "verification.json" if (out_dir / "verification.json").is_file() else None,
        "render_report": "render-report.json" if (out_dir / "render-report.json").is_file() else None,
        "visual_review": "visual-review.json" if (out_dir / "visual-review.json").is_file() else None,
        "speaker_notes": "speaker-notes.md" if (out_dir / "speaker-notes.md").is_file() else None,
        "output_contract": contract,
        "contract_fields": [name for name, _ in fields],
    })
    # Input/source record.
    sources = []
    for path_str in [outline.get("source_pdf"), outline.get("template"), outline.get("starting_deck")]:
        if path_str and Path(path_str).is_file():
            p = Path(path_str)
            sources.append({"path": str(p), "role": "paper" if str(outline.get("source_pdf")) == str(path_str) else ("template" if str(outline.get("template")) == str(path_str) else "starting_deck"),
                            "sha256": sha256(p), "bytes": p.stat().st_size})
    result["sources"] = sources
    result["input_provenance"] = {
        "case_sha256": sha256(case_path), "task_sha256": sha256(task_path),
        "inputs": inventory(case_path.parent),
    }
    result["content_map"] = evidence_map.get("slides", [])
    result["evidence"] = evidence_map.get("slides", [])
    checks = [
        {"name": "editable_deck_exists", "passed": deck_path.is_file(), "measured": deck_path.stat().st_size if deck_path.is_file() else 0},
        {"name": "slide_count_matches_target", "passed": slide_count == outline.get("target_slide_count") and slide_count > 0,
         "measured": slide_count, "expected": outline.get("target_slide_count")},
        {"name": "technical_issues", "passed": not failed_issues, "measured": len(failed_issues), "partial_count": len(partial_issues)},
        {"name": "page_quotes_verified", "passed": quote_ok == quote_total and quote_total > 0,
         "measured": quote_ok, "total": quote_total},
        {"name": "numbers_on_cited_pages", "passed": numeric_ok == numeric_total and numeric_total >= 0,
         "measured": numeric_ok, "total": numeric_total},
        {"name": "pdf_render_pages", "passed": render_pages == slide_count and bool(render_report.get("pdf")),
         "measured": render_pages, "expected": slide_count},
        {"name": "visual_review", "passed": visual_all, "measured": len(visual_pages), "total": slide_count},
        {"name": "template_preserved", "passed": template_preserved, "measured": template_preserved},
        {"name": "unresolved_candidate_assets", "passed": not candidate_assets, "measured": len(candidate_assets),
         "items": candidate_assets},
    ]
    result["compliance_checks"] = checks
    # Contract field resolution.
    ctx = {
        "case": case, "case_path": case_path, "task_path": task_path, "output_dir": out_dir,
        "case_id": case_id, "result": result, "outline": outline, "source": source,
        "verification": verification, "render_report": render_report, "visual_review": visual_review,
        "evidence_map": evidence_map, "slide_plan": slide_plan, "changes": changes,
        "run": run_record, "font_template": font_template, "pngs": pngs, "slide_count": slide_count,
        "visual_all": visual_all, "template_preserved": template_preserved,
        "output_contract": contract, "contract_complete": False,
    }
    unresolved = []
    for name, schema in fields:
        current = result.get(name)
        kind = expected_type(schema)
        # If a contract explicitly asks for an object/array and the base value is a JSON
        # artifact path, bind the parsed object rather than leaving a path string.
        if isinstance(current, str) and kind in {"object", "array"} and current.endswith(".json"):
            json_path = out_dir / current
            if json_path.is_file():
                loaded = load_json(json_path)
                if kind == "array":
                    if isinstance(loaded, list):
                        result[name] = loaded
                    elif isinstance(loaded, dict) and name in {"evidence_map", "content_map"}:
                        result[name] = loaded.get("slides", [loaded])
                    else:
                        result[name] = [loaded]
                else:
                    result[name] = loaded
                continue
        if current is None or (isinstance(current, (str, list, dict)) and not current):
            value = resolve_value(name, schema, ctx)
            if value is not None and value != "" and value != []:
                result[name] = value
            else:
                result[name] = None
                unresolved.append(name)
        elif name not in result:
            result[name] = None
            unresolved.append(name)
    result["output_contract_fields"] = [name for name, _ in fields]
    result["unresolved_contract_fields"] = unresolved
    result["contract_complete"] = not unresolved
    ctx["contract_complete"] = not unresolved
    # Determine honest final status. Advisory gaps (candidate visuals, unrecorded visual
    # review, partial sub-checks) stay visible as exceptions but do not hide a delivered
    # deck that passed structure/render/contract; hard failures and missing contract fields
    # still downgrade honestly.
    deck_ok = deck_path.is_file() and slide_count > 0 and not failed_issues
    render_ok = bool(render_report.get("pdf")) and render_pages == slide_count
    visual_missing = not visual_all
    if not deck_ok:
        status = "failed"
    elif unresolved or not render_ok:
        status = "partial"
    else:
        status = "ok"
    exceptions = []
    for item in issues:
        if item.get("severity") in {"partial", "failed"}:
            exceptions.append(str(item.get("detail")))
    for warning in evidence_map.get("warnings", []) or []:
        if warning not in exceptions:
            exceptions.append(str(warning))
    if visual_missing:
        exceptions.append("Visual inspection of the actual rendered pages was not recorded for all pages; run record_review.py after opening the contact sheet or every PNG.")
    if unresolved:
        exceptions.append("Unresolved official output_contract fields: " + ", ".join(unresolved))
    if candidate_assets and not visual_missing:
        exceptions.append("Some displayed figures remain unreviewed candidates: " + ", ".join(
            "%s (slide %s)" % (x.get("figure_id") or x.get("label"), x.get("slide")) for x in candidate_assets))
    result["exceptions"] = list(dict.fromkeys(exceptions))
    result["uncertainty"] = result["exceptions"]
    result["limitations"] = [
        "Technical checks do not certify scientific correctness or presentation aesthetics.",
        "Page clips preserve source pixels; figures are not redrawn or numerically digitised.",
    ] + ([x for x in result["exceptions"][:6]])
    result["status"] = status
    parts = []
    parts.append("technical verification " + str(verification.get("status") or "missing"))
    parts.append("PDF/PNG render %s/%s pages" % (render_pages, slide_count))
    parts.append("visual review %s/%s pages" % (len(visual_pages), slide_count))
    parts.append("contract %s" % ("complete" if not unresolved else "with %d unresolved field(s)" % len(unresolved)))
    result["pipeline_status"] = "; ".join(parts)
    result["finalized_utc"] = datetime.now(timezone.utc).isoformat()
    # Record only timestamps actually written by the run; no invented phase durations.
    def parse_ts(value):
        if not value:
            return None
        try:
            from datetime import datetime as _dt
            return _dt.fromisoformat(str(value).replace("Z", "+00:00"))
        except Exception:
            return None
    t0 = parse_ts(run_record.get("created_utc"))
    t1 = parse_ts(result["finalized_utc"])
    timing = {
        "schema": "p2d-timing/2",
        "build_created_utc": run_record.get("created_utc"),
        "verification_checked_utc": verification.get("checked_utc"),
        "visual_reviewed_utc": visual_review.get("reviewed_utc"),
        "finalized_utc": result["finalized_utc"],
        "wall_seconds_from_build_to_finalize": round((t1 - t0).total_seconds(), 2) if (t0 and t1) else None,
        "note": "Observed timestamps only; prepare time and model-request time are recorded by the platform trace.",
    }
    dump_json(out_dir / "timing.json", timing)
    result["timing"] = "timing.json"
    result["scientific_quality"] = "not assessed by this technical workflow; author and visual review remain required"
    result["change_log"] = changes
    result["output_contract_binding"] = {"fields": result["contract_fields"], "unresolved": unresolved, "complete": not unresolved}
    # Update contract check after resolution.
    for check in result["compliance_checks"]:
        if check["name"] == "unresolved_candidate_assets":
            check["passed"] = not candidate_assets
    # Artifact inventory (after all files exist).
    files = sorted(p for p in out_dir.rglob("*") if p.is_file() and not p.is_symlink())
    result["artifacts"] = [{"path": p.relative_to(out_dir).as_posix(), "bytes": p.stat().st_size,
                            "sha256": sha256(p)} for p in files if p.name != "result.json"]
    result["artifact_count"] = len(result["artifacts"])
    # Put the final result on disk.
    dump_json(result_path, result)
    print(json.dumps({"case_id": case_id, "status": status, "contract_complete": not unresolved,
                      "unresolved": unresolved, "artifacts": len(result["artifacts"]),
                      "slides": slide_count, "visual_pages": len(visual_pages),
                      "render_pages": render_pages}, ensure_ascii=False))
    return 0 if status in {"ok", "partial"} else 1


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--case", required=True, type=Path)
    ap.add_argument("--task", required=True, type=Path)
    ap.add_argument("--out", required=True, type=Path)
    args = ap.parse_args()
    try:
        return finalize(args.case, args.task, args.out)
    except Exception as exc:  # noqa: BLE001
        print("FINALIZE FAILED: " + str(exc), file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
