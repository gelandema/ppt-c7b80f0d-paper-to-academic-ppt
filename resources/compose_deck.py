#!/usr/bin/env python3
"""Validate an authored outline and build an editable deck in the real template.

Usage:
  python compose_deck.py --outline /app/work/outline.json --out /app/output \
      [--source /app/work/source.json] [--work /app/work]
"""
from __future__ import annotations

import argparse
import ast
import copy
import json
import math
import operator
import re
import shutil
import sys
import tempfile
from datetime import datetime, timezone
from pathlib import Path

import pymupdf
from pptx import Presentation
from pptx.util import Inches

from p2d_common import (
    CAPTION_RE, clean_space, compact, contains_token, deep_copy_json, dump_json,
    ensure_list, load_json, norm, notes_overlap, notes_to_text, numeric_tokens,
    resolve_path, sha256, sha256_bytes, truncate, unique_preserve, relative_luminance,
)
from deck_design import DeckDesigner, BuildError, _in_emu
from p2d_common import find_layout


def fail(message):
    raise BuildError(message)


def remove_all_slides(prs):
    sld_id_list = prs.slides._sldIdLst
    for slide_id in list(sld_id_list):
        r_id = slide_id.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        prs.part.drop_rel(r_id)
        sld_id_list.remove(slide_id)


def clean_starting_slide(slide):
    removed = 0
    retained = []
    for shape in list(slide.shapes):
        if getattr(shape, "is_placeholder", False):
            retained.append(shape.name)
            continue
        name = (shape.name or "").lower()
        if any(token in name for token in ("logo", "emblem", "brand", "watermark", "footer", "page number", "slide number", "date")):
            retained.append(shape.name)
            continue
        el = shape.element
        el.getparent().remove(el)
        removed += 1
    return retained, removed


def source_page_texts(source):
    pages = {}
    for page in source.get("paper", {}).get("pages", []):
        pages[int(page.get("page"))] = page.get("text", "") or ""
    return pages


def evidence_page_texts(evidence, page_texts):
    out = []
    for ev in evidence or []:
        if not isinstance(ev, dict):
            continue
        page = ev.get("page")
        if isinstance(page, int) and page in page_texts:
            out.append(page_texts[page])
        if ev.get("transcription"):
            out.append(str(ev["transcription"]))
    return " \n".join(out)


def _words(text):
    return re.findall(r"[a-zA-Z0-9_]+|[\u4e00-\u9fff]", str(text or "").lower())


def safe_eval_expression(expression, allowed_numbers):
    """Evaluate only + - * / and parentheses; return None when unsupported."""
    try:
        tree = ast.parse(str(expression), mode="eval")
    except Exception:
        return None

    def ev(node):
        if isinstance(node, ast.Expression):
            return ev(node.body)
        if isinstance(node, ast.Constant):
            if isinstance(node.value, (int, float)) and not isinstance(node.value, bool):
                return float(node.value)
            raise ValueError("non-numeric constant")
        if isinstance(node, ast.BinOp):
            left, right = ev(node.left), ev(node.right)
            if isinstance(node.op, ast.Add):
                return left + right
            if isinstance(node.op, ast.Sub):
                return left - right
            if isinstance(node.op, ast.Mult):
                return left * right
            if isinstance(node.op, ast.Div):
                return left / right
            raise ValueError("operator")
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
            val = ev(node.operand)
            return val if isinstance(node.op, ast.UAdd) else -val
        raise ValueError("unsupported")

    try:
        return ev(tree)
    except Exception:
        return None


def validate_derivations(slide, evidence_text, full_text, warnings, slide_no):
    allowed = set()
    for text in (evidence_text, full_text):
        for token in numeric_tokens(text):
            m = re.search(r"[-+]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][-+]?\d+)?", token)
            if m:
                try:
                    allowed.add(float(m.group(0)))
                except ValueError:
                    pass
    derivations = slide.get("derivations") or []
    derived_values = []
    for item in derivations if isinstance(derivations, list) else []:
        if not isinstance(item, dict):
            continue
        value = str(item.get("value", "")).strip()
        expr = str(item.get("expression", "")).strip()
        result = safe_eval_expression(expr, allowed)
        if result is None:
            fail("slide %d has an unsupported derivation expression: %r" % (slide_no, expr))
        # Every explicit numeric literal in the expression must be present in the cited evidence/full paper.
        literals = [float(m.group(0)) for m in re.finditer(r"[-+]?(?:\d+(?:\.\d+)?|\.\d+)", expr)]
        missing_literals = [v for v in literals if allowed and not any(abs(v - a) < 1e-9 for a in allowed)]
        if missing_literals:
            fail("slide %d derivation uses numbers not found in source text: %s" % (slide_no, missing_literals))
        target = re.search(r"[-+]?(?:\d+(?:\.\d+)?|\.\d+)", value)
        if not target:
            fail("slide %d derivation value is not numeric: %r" % (slide_no, value))
        target_val = float(target.group(0))
        # Accept rounding at the precision shown in the value.
        decimals = len(target.group(0).split(".")[1]) if "." in target.group(0) else 0
        tolerance = max(10 ** (-decimals), 0.0001) * 0.6 + 1e-9
        if abs(result - target_val) > tolerance:
            fail("slide %d derivation %r = %.6g does not match %r" % (slide_no, expr, result, value))
        derived_values.append(value)
        warnings.append("slide %d uses a checked derivation %s = %s" % (slide_no, value, expr))
    return derived_values


def label_key(label):
    text = norm(label)
    m = re.match(r"^\s*(fig(?:ure)?|table|图|表)\s*([A-Za-z]?\d+[A-Za-z]?(?:[.\-]\d+[A-Za-z]?)*|[IVXLC]+)", text, re.I)
    if not m:
        return None
    kind = "table" if re.match(r"(?i)^table|^表", m.group(1)) else "figure"
    return kind, m.group(2).upper().replace("–", "-")


def page_label_keys(page_text):
    keys = set()
    for m in re.finditer(r"(?i)\b(fig(?:ure)?\.?|table)\s*([A-Za-z]?\d+[A-Za-z]?(?:[.\-]\d+[A-Za-z]?)*|[IVXLC]+)", page_text or ""):
        keys.add(("table" if m.group(1).lower().startswith("table") else "figure", m.group(2).upper()))
    for m in re.finditer(r"(图|表)\s*([A-Za-z]?\d+[A-Za-z]?(?:[.\-]\d+[A-Za-z]?)*|[IVXLC]+)", page_text or ""):
        keys.add(("table" if m.group(1) == "表" else "figure", m.group(2).upper()))
    return keys


def validate_outline(outline, source):
    slides = outline.get("slides")
    target = outline.get("target_slide_count", outline.get("slide_count"))
    if not isinstance(slides, list) or not slides:
        fail("outline.slides must be a non-empty list")
    if not isinstance(target, int) or target != len(slides):
        fail("target_slide_count (%r) must equal the number of slide specs (%d)" % (target, len(slides)))
    if not str(outline.get("audience") or "").strip():
        fail("outline.audience is required")
    if not str(outline.get("language") or "").strip():
        fail("outline.language is required")
    if outline.get("time_minutes") in (None, ""):
        fail("outline.time_minutes is required")
    if not outline.get("source_pdf"):
        fail("outline.source_pdf is required")
    policy = outline.get("font_policy") or {}
    title_min = float(policy.get("title_min_pt", 26))
    body_min = float(policy.get("body_min_pt", 18))
    if float(policy.get("title_pt", 30)) < title_min:
        fail("font_policy.title_pt is below title_min_pt")
    if float(policy.get("body_pt", 20)) < body_min:
        fail("font_policy.body_pt is below body_min_pt")
    if float(policy.get("caption_pt", 11)) < float(policy.get("caption_min_pt", 9)):
        fail("font_policy.caption_pt is below caption_min_pt")
    for i, slide in enumerate(slides, 1):
        if not isinstance(slide, dict):
            fail("slide %d is not an object" % i)
        if not str(slide.get("title") or "").strip():
            fail("slide %d has no title" % i)
        bullets = slide.get("bullets")
        if bullets is not None and not isinstance(bullets, list):
            fail("slide %d bullets must be a list" % i)
        if len(bullets or []) > 6:
            fail("slide %d has %d bullets; the hard guard is 6" % (i, len(bullets)))
        is_cover = str(slide.get("role") or "").lower() in {"title", "cover"} or str(slide.get("layout") or "").lower() == "cover"
        if not is_cover and not (slide.get("evidence") or []):
            fail("slide %d has no evidence; every content page needs page-level evidence" % i)
        if not is_cover and not any(str(b).strip() for b in (bullets or [])) and not any(
                slide.get(k) for k in ("assets", "figures", "metrics", "steps", "compare", "table")):
            fail("slide %d has no visible content block" % i)
        notes = slide.get("notes")
        if isinstance(notes, dict):
            if not str(notes.get("transition") or "").strip() and not str(notes.get("emphasis") or "").strip():
                fail("slide %d notes need transition/emphasis" % i)
        elif not str(notes or "").strip():
            fail("slide %d has no presenter notes" % i)
    return policy, title_min, body_min


def classify_visual(caption, kind):
    text = (caption or "").lower()
    if re.search(r"schematic|diagram|illustration|concept|workflow|framework|overview|pipeline|architecture", text):
        return "schematic"
    if re.search(r"synthetic|simulated|mock|toy|illustrative", text):
        return "synthetic_data"
    if kind == "table" or re.search(r"result|performance|comparison|measured|experiment|benchmark|accuracy|loss|latency|curve|distribution|evaluation", text):
        return "experimental_data"
    return "other_source_visual"


def prepare_assets(slide, slide_no, source, pdf_doc, output_dir, warnings):
    """Resolve and validate every displayed source clip; render the actual PDF clip."""
    figures = {f["id"]: f for f in source.get("figures", [])}
    evidence = slide.get("evidence") or []
    assets = slide.get("assets", slide.get("figures", [])) or []
    prepared = []
    for ai, asset in enumerate(assets):
        if not isinstance(asset, dict):
            fail("slide %d asset %d is not an object" % (slide_no, ai))
        ei = asset.get("evidence_index", 0)
        if not isinstance(ei, int) or ei < 0 or ei >= len(evidence):
            fail("slide %d asset %d evidence_index is invalid" % (slide_no, ai))
        ev = evidence[ei]
        fig = figures.get(asset.get("figure_id") or ev.get("figure_id"))
        if fig:
            if isinstance(ev.get("page"), int) and ev["page"] != fig["page"]:
                fail("slide %d asset %d evidence page %s disagrees with figure candidate p.%s" % (slide_no, ai, ev.get("page"), fig["page"]))
            page = fig["page"]
            bbox = asset.get("crop_bbox") or asset.get("bbox") or ev.get("source_bbox") or fig["bbox"]
            label = ev.get("figure") or ev.get("table") or fig["label"]
            visual_kind = asset.get("kind") or classify_visual(fig.get("caption", ""), fig.get("kind", "figure"))
            if fig.get("needs_review") and ev.get("status") == "verified_visual":
                # The author's status is authoritative for review state; record that the candidate was promoted.
                warnings.append("slide %d asset %d promoted candidate %s to verified_visual by author" % (slide_no, ai, fig["id"]))
        else:
            page = ev.get("page")
            bbox = asset.get("crop_bbox") or asset.get("bbox") or ev.get("source_bbox")
            label = ev.get("figure") or ev.get("table") or asset.get("label")
            visual_kind = asset.get("kind") or classify_visual(ev.get("verbatim_quote", ""), ev.get("kind", "figure"))
        if not isinstance(page, int) or page < 1 or page > len(pdf_doc):
            fail("slide %d asset %d has an invalid page" % (slide_no, ai))
        if not (isinstance(bbox, (list, tuple)) and len(bbox) == 4):
            fail("slide %d asset %d needs crop_bbox/source_bbox" % (slide_no, ai))
        rect = pymupdf.Rect(*[float(v) for v in bbox])
        page_obj = pdf_doc[page - 1]
        if rect.is_empty or rect.width < 24 or rect.height < 24:
            fail("slide %d asset %d crop box is empty" % (slide_no, ai))
        if not (rect.x0 >= -1 and rect.y0 >= -1 and rect.x1 <= page_obj.rect.width + 1 and rect.y1 <= page_obj.rect.height + 1):
            fail("slide %d asset %d crop box lies outside page %d" % (slide_no, ai, page))
        clipped = page_obj.get_text("text", clip=rect, sort=True)
        quote = ev.get("verbatim_quote") or ""
        if quote and compact(quote) not in compact(clipped):
            fail("slide %d asset %d crop does not contain its quoted caption/label" % (slide_no, ai))
        if label:
            key = label_key(label)
            if key and not any(k == key for k in page_label_keys(clipped)):
                fail("slide %d asset %d crop does not contain its declared label %r" % (slide_no, ai, label))
        pix = page_obj.get_pixmap(clip=rect, dpi=300, alpha=False)
        asset_dir = output_dir / "assets"
        asset_dir.mkdir(parents=True, exist_ok=True)
        img_path = asset_dir / ("slide-%03d-source-%02d.png" % (slide_no, ai + 1))
        pix.save(img_path)
        status = "candidate_visual" if ev.get("status") == "candidate_visual" else (
            "verified_visual" if ev.get("status") == "verified_visual" else "unreviewed")
        if status == "unreviewed":
            warnings.append("slide %d asset %d has unreviewed visual status" % (slide_no, ai))
        prepared.append({
            "evidence_index": ei, "figure_id": fig.get("id") if fig else ev.get("figure_id"),
            "page": page, "bbox": [round(float(x), 3) for x in rect],
            "label": label or "Source visual", "kind": visual_kind,
            "pixel_width": pix.width, "pixel_height": pix.height,
            "image_path": str(img_path), "review_status": status,
            "candidate_needs_review": bool(fig.get("needs_review")) if fig else True,
        })
    return prepared


def build(outline_path, out_dir, source_path=None):
    outline_path = Path(outline_path).resolve()
    outline = load_json(outline_path)
    base = outline_path.parent
    if source_path:
        source_path = Path(source_path).resolve()
    else:
        candidates = [base / "source.json", base.parent / "source.json",
                      base / "source" / "source.json", base.parent / "source" / "source.json"]
        source_path = next((p for p in candidates if p.is_file()), None)
    source = load_json(source_path) if source_path else {"paper": {"pages": []}, "figures": [], "constraints": {}}
    policy, title_min, body_min = validate_outline(outline, source)
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = resolve_path(outline.get("source_pdf"), [base, Path.cwd()])
    if not pdf_path or pdf_path.suffix.lower() != ".pdf":
        fail("outline.source_pdf must point to the actual PDF")
    pdf_doc = pymupdf.open(pdf_path)
    page_texts = source_page_texts(source)
    if not page_texts:
        for i in range(len(pdf_doc)):
            page_texts[i + 1] = pdf_doc[i].get_text("text", sort=True)
    full_text = "\n".join(page_texts.values())
    # Open template/starting deck.  A missing template gets a neutral 16:9 academic deck.
    starting_path = resolve_path(outline.get("starting_deck"), [base, Path.cwd()])
    template_path = resolve_path(outline.get("template"), [base, Path.cwd()])
    if starting_path and starting_path.suffix.lower() not in {".pptx", ".pptm", ".potx"}:
        fail("starting_deck must be a real PPTX/POTX")
    if template_path and template_path.suffix.lower() not in {".pptx", ".pptm", ".potx"}:
        fail("template must be a real PPTX/POTX")
    base_path = starting_path or template_path
    neutral_theme = base_path is None
    if base_path:
        try:
            prs = Presentation(str(base_path))
        except Exception as exc:  # noqa: BLE001
            fail("template/starting deck could not be opened: " + str(exc))
    else:
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    if template_path and starting_path and template_path != starting_path:
        # Keep a record; slides are edited from the starting deck, which normally derives from this template.
        pass
    original_slide_count = len(prs.slides)
    original_masters = len(prs.slide_masters)
    original_size = [prs.slide_width, prs.slide_height]
    rewrite = starting_path is not None and original_slide_count == len(outline["slides"])
    if not rewrite:
        remove_all_slides(prs)
    # Re-check inputs did not change before we edit.
    input_hashes = {}
    for p in [pdf_path, starting_path, template_path]:
        if p:
            input_hashes[str(p)] = sha256(p)
    changes = {
        "operation": "rewrite_starting_slides_by_index" if rewrite else (
            "create_slides_from_starting_deck_layouts" if starting_path else (
                "create_slides_from_template_layouts" if template_path else "create_neutral_16x9_academic_deck")),
        "source_inputs_unmodified": True,
        "starting_slide_count_before": original_slide_count,
        "slide_count_target": len(outline["slides"]),
        "neutral_theme": neutral_theme,
        "slides": [],
        "input_sha256": input_hashes,
    }
    designer = DeckDesigner(prs, policy, language=outline.get("language", "en"), source=source)
    warnings = list(source.get("warnings", []))
    evidence_map = []
    numeric_audit = []
    for i, spec in enumerate(outline["slides"]):
        slide_no = i + 1
        designer.page_number = slide_no
        role = str(spec.get("role") or "").lower()
        semantic = str(spec.get("layout") or "").lower()
        is_cover = role in {"title", "cover"} or semantic == "cover" or (
            i == 0 and bool(str(spec.get("title", "")).strip()) and len(spec.get("bullets") or []) == 0
            and not spec.get("assets") and not spec.get("table") and not spec.get("metrics")
            and not spec.get("steps") and not spec.get("compare") and not spec.get("assets", spec.get("figures")))
        is_section = role in {"section"} or semantic in {"section", "divider"}
        kind = "cover" if is_cover else ("section" if is_section else "content")
        if rewrite:
            slide = prs.slides[i]
            retained, removed = clean_starting_slide(slide)
            if kind == "content" and slide.slide_layout.name and spec.get("layout") in {"bullets", "figure", "metrics", "pipeline", "compare", "table"}:
                # Keep the starting slide's real layout; the designer draws inside its content region.
                pass
            changes["slides"].append({"slide": slide_no, "action": "rewritten_by_index",
                                      "layout": slide.slide_layout.name, "retained_placeholders": retained,
                                      "removed_old_shapes": removed})
        else:
            layout = find_layout(prs, kind if kind != "content" else "content")
            slide = prs.slides.add_slide(layout)
            changes["slides"].append({"slide": slide_no, "action": "added_in_output_copy", "layout": layout.name})
        # Prepare assets before validation / build so page clips are real.
        assets = prepare_assets(spec, slide_no, source, pdf_doc, out_dir, warnings)
        # Evidence validation.
        ev_records = []
        canonical_evidence = []
        for ei, ev in enumerate(spec.get("evidence") or []):
            if not isinstance(ev, dict):
                fail("slide %d evidence %d is not an object" % (slide_no, ei))
            page = ev.get("page")
            if not isinstance(page, int) or page < 1 or page > len(pdf_doc):
                if ev.get("status") == "unavailable":
                    ev_records.append({"index": ei, "page": page, "quote_verified": False,
                                       "status": "unavailable", "note": "Author explicitly marked evidence unavailable."})
                    canonical_evidence.append(ev)
                    continue
                fail("slide %d evidence %d has invalid page %r" % (slide_no, ei, page))
            page_text = page_texts.get(page, "")
            quote = ev.get("verbatim_quote") or ""
            quote_verified = bool(quote.strip()) and compact(quote) in compact(page_text) or (
                "transcription" in ev and bool(str(ev.get("transcription", "")).strip()) and ev.get("status") == "candidate_visual")
            if not quote.strip() and ev.get("status") != "unavailable":
                fail("slide %d evidence %d has no verbatim_quote" % (slide_no, ei))
            if quote.strip() and compact(quote) not in compact(page_text):
                # Figure captions may be split across blocks; accept if the declared crop contains it.
                if not ev.get("source_bbox"):
                    fail("slide %d evidence %d quote is not on cited PDF page %d" % (slide_no, ei, page))
            label = ev.get("figure") or ev.get("table")
            label_ok = True
            if label:
                key = label_key(label)
                label_ok = bool(key and (key in page_label_keys(page_text) or key in page_label_keys(
                    pdf_doc[page - 1].get_text("text", sort=True))))
                if not label_ok:
                    fail("slide %d evidence %d cites %r but that label is not present on PDF page %d" % (slide_no, ei, label, page))
            record = dict(ev)
            record.update({"index": ei, "quote_verified": bool(quote_verified), "label_verified": bool(label_ok),
                           "page_text_sha256": sha256_bytes(str(page_text).encode("utf-8"))})
            ev_records.append(record)
            canonical_evidence.append(ev)
        # Validate numeric values on the slide against cited pages; allow checked derivations.
        slide_texts = [spec.get("title", ""), spec.get("claim", "")]
        slide_texts.extend(str(x) for x in (spec.get("bullets") or []))
        if isinstance(spec.get("metrics"), list):
            for item in spec["metrics"]:
                if isinstance(item, dict):
                    slide_texts.extend([str(item.get("value", "")), str(item.get("label", ""))])
                else:
                    slide_texts.append(str(item))
        if isinstance(spec.get("steps"), list):
            for item in spec["steps"]:
                if isinstance(item, dict):
                    slide_texts.extend([str(item.get("title", "")), str(item.get("detail", ""))])
                else:
                    slide_texts.append(str(item))
        if isinstance(spec.get("compare"), dict):
            for side in ("left", "right"):
                col = spec["compare"].get(side)
                if isinstance(col, dict):
                    slide_texts.append(str(col.get("heading", "")))
                    slide_texts.extend(str(x) for x in (col.get("items") or []))
        if isinstance(spec.get("table"), dict):
            slide_texts.extend(str(x) for x in (spec["table"].get("headers") or []))
            for row in spec["table"].get("rows") or []:
                slide_texts.extend(str(x) for x in row)
        visible_text = " ".join(x for x in slide_texts if x)
        page_bundle = evidence_page_texts(spec.get("evidence") or [], page_texts)
        derivation_values = validate_derivations(spec, page_bundle, full_text, warnings, slide_no)
        allowed_text = page_bundle + " \n" + " ".join(derivation_values)
        for token in numeric_tokens(visible_text):
            found_cited = contains_token(allowed_text, token)
            found_anywhere = contains_token(full_text, token) or any(contains_token(str(ev.get("transcription", "")), token)
                                                                     for ev in (spec.get("evidence") or []))
            if not found_cited:
                if found_anywhere:
                    warnings.append("slide %d number %r is not on a cited page but exists elsewhere in the paper" % (slide_no, token))
                else:
                    fail("slide %d number/unit %r cannot be located in cited source text or a declared transcription/derivation" % (slide_no, token))
            numeric_audit.append({"slide": slide_no, "token": token, "on_cited_page": bool(found_cited),
                                  "anywhere_in_paper": bool(found_anywhere)})
        # Notes validation.
        notes_full = notes_to_text(spec.get("notes"))
        if not notes_full.strip() or len(notes_full) < 40:
            fail("slide %d presenter notes are missing or too short" % slide_no)
        overlap = notes_overlap(visible_text, notes_full)
        if overlap > 0.62:
            fail("slide %d notes repeat the visible page (%.0f%% 4-gram overlap)" % (slide_no, overlap * 100))
        # Draw the page.
        try:
            if kind == "cover":
                designer.render_cover(slide, spec)
            elif kind == "section":
                designer.render_section(slide, spec)
            else:
                # Normalize layout field to what will actually be drawn.
                draw_spec = dict(spec)
                if assets:
                    draw_spec["layout"] = "figure"
                elif spec.get("metrics"):
                    draw_spec["layout"] = "metrics"
                elif spec.get("steps"):
                    draw_spec["layout"] = "pipeline"
                elif spec.get("compare"):
                    draw_spec["layout"] = "compare"
                elif spec.get("table"):
                    draw_spec["layout"] = "table"
                elif not draw_spec.get("layout") or draw_spec.get("layout") in {"figure", "metrics", "pipeline", "compare", "table"}:
                    draw_spec["layout"] = "bullets"
                designer.render_content(slide, draw_spec, assets)
        except BuildError:
            raise
        except Exception as exc:  # noqa: BLE001
            fail("slide %d layout failed: %s" % (slide_no, exc))
        evidence_map.append({
            "slide": slide_no, "title": spec.get("title"), "claim": spec.get("claim"),
            "role": spec.get("role"), "layout": spec.get("layout"),
            "evidence": ev_records, "assets": [{k: v for k, v in a.items() if k != "image_path"} for a in assets],
            "notes": spec.get("notes"), "render_text": visible_text,
            "notes_overlap_4gram": round(overlap, 4),
        })
    if len(prs.slides) != len(outline["slides"]):
        fail("internal slide count mismatch; refusing to delete content")
    if [prs.slide_width, prs.slide_height] != original_size:
        fail("slide size changed unexpectedly")
    if len(prs.slide_masters) != original_masters:
        fail("master count changed unexpectedly")
    deck_path = out_dir / "presentation.pptx"
    prs.save(deck_path)
    pdf_doc.close()
    # Inputs must remain byte-for-byte unchanged.
    for path_str, old_hash in input_hashes.items():
        if sha256(path_str) != old_hash:
            fail("a source input changed during build: " + path_str)
    # Freeze the spec with resolved paths.
    frozen = deep_copy_json(outline)
    frozen["source_pdf"] = str(pdf_path)
    frozen["template"] = str(template_path) if template_path else None
    frozen["starting_deck"] = str(starting_path) if starting_path else None
    if source_path:
        frozen["_source_json"] = str(source_path)
    dump_json(out_dir / "deck_spec.json", frozen)
    dump_json(out_dir / "evidence-map.json", {
        "schema": "p2d-evidence-map/2", "source_pdf": str(pdf_path), "source_pdf_sha256": sha256(pdf_path),
        "slides": evidence_map, "numeric_audit": numeric_audit,
        "warnings": unique_preserve(warnings),
        "scientific_quality": "not assessed by this technical builder; author/visual review required",
    })
    dump_json(out_dir / "slide-plan.json", {
        "language": outline.get("language"), "audience": outline.get("audience"),
        "time_minutes": outline.get("time_minutes"), "target_slide_count": len(outline["slides"]),
        "slides": [{"slide": i + 1, "id": s.get("id"), "role": s.get("role"), "title": s.get("title"),
                    "claim": s.get("claim"), "seconds": s.get("seconds"),
                    "layout": s.get("layout"), "bullet_count": len(s.get("bullets") or []),
                    "asset_count": len(s.get("assets", s.get("figures", [])) or []),
                    "evidence_pages": [ev.get("page") for ev in (s.get("evidence") or []) if isinstance(ev, dict)]}
                   for i, s in enumerate(outline["slides"])],
    })
    dump_json(out_dir / "font-template.json", {
        "font_policy": policy, "title_min_pt": title_min, "body_min_pt": body_min,
        "auto_shrink": False, "page_size_emu": {"width": prs.slide_width, "height": prs.slide_height},
        "base_presentation": str(base_path) if base_path else None,
        "template": str(template_path) if template_path else None,
        "starting_deck": str(starting_path) if starting_path else None,
        "masters": original_masters,
        "theme": {k: v for k, v in designer.theme.items() if k != "colors"} | {"colors": {k: list(v) for k, v in designer.theme.get("colors", {}).items()}},
        "theme_preserved_by_editing_input_copy": bool(base_path),
        "layouts": [{"index": i, "name": layout.name} for master in prs.slide_masters for i, layout in enumerate(master.slide_layouts)],
    })
    dump_json(out_dir / "changes.json", changes)
    try:
        from importlib.metadata import version
        versions = {"python": sys.version, "python-pptx": version("python-pptx"),
                    "PyMuPDF": version("PyMuPDF"), "Pillow": version("Pillow")}
    except Exception:
        versions = {"python": sys.version}
    run_record = {
        "status": "built_pending_verification", "created_utc": datetime.now(timezone.utc).isoformat(),
        "outline_sha256": sha256(outline_path), "deck_sha256": sha256(deck_path),
        "frozen_spec_sha256": sha256(out_dir / "deck_spec.json"),
        "inputs": input_hashes, "versions": versions,
        "command": "python resources/compose_deck.py --outline OUTLINE --out OUTPUT_DIR",
        "warnings": unique_preserve(warnings), "slide_count": len(outline["slides"]),
        "template_layouts_used": [{"slide": i + 1, "layout": rec.get("layout")} for i, rec in enumerate(changes["slides"])],
    }
    dump_json(out_dir / "run.json", run_record)
    # Initial honest result; finalize_result.py will bind dynamic official fields.
    result = {
        "case_id": str(outline.get("case_id", "")), "status": "partial",
        "pipeline_status": "deck built; independent rendering verification pending",
        "presentation_path": "presentation.pptx", "editable_presentation": "presentation.pptx",
        "evidence_map": "evidence-map.json", "slide_plan": "slide-plan.json",
        "font_template": "font-template.json", "changes": "changes.json", "run": "run.json",
        "sources": [{"path": str(pdf_path), "sha256": sha256(pdf_path)}],
        "uncertainty": unique_preserve(warnings),
        "output_contract": outline.get("output_contract"),
        "scientific_quality": "not assessed; technical checks do not certify scientific quality",
    }
    dump_json(out_dir / "result.json", result)
    (out_dir / "rerun.py").write_text(
        "#!/usr/bin/env python3\nimport argparse, os, subprocess, sys\nfrom pathlib import Path\n"
        "p=argparse.ArgumentParser(); p.add_argument('--skill-dir', default=os.environ.get('PPT_SKILL_DIR','/skills/weekly-skill')); p.add_argument('--out', default='rebuilt'); a=p.parse_args()\n"
        "script=Path(a.skill_dir)/'resources'/'compose_deck.py'\n"
        "raise SystemExit(subprocess.run([sys.executable,str(script),'--outline',str(Path(__file__).parent/'deck_spec.json'),'--out',a.out,'--source',str(Path(__file__).parent/'source.json')]).returncode)\n",
        encoding="utf-8")
    pdf_doc = None
    print(json.dumps({"status": "built", "slides": len(outline["slides"]), "deck": str(deck_path),
                      "operation": changes["operation"], "warnings": len(warnings)}, ensure_ascii=False))
    return 0


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--outline", required=True, type=Path)
    ap.add_argument("--out", required=True, type=Path)
    ap.add_argument("--source", type=Path)
    args = ap.parse_args()
    try:
        return build(args.outline, args.out, args.source)
    except (BuildError, json.JSONDecodeError) as exc:
        print("BUILD REJECTED: " + str(exc), file=sys.stderr)
        return 2
    except Exception as exc:  # noqa: BLE001
        print("BUILD FAILED: " + str(exc), file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
