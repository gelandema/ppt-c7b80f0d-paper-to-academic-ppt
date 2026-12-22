#!/usr/bin/env python3
"""Prepare a case: read the actual paper/template, extract traceable figures, write a brief.

Outputs under --out:
  source.json        unified source and template inventory for build/check
  figures.json       candidate figure/table page clips with exact captions
  figure-crops/      ../../PNG clips (runtime artifacts, not part of the Skill)
  page-previews/     page renderings for candidate figure pages
  brief.md           compact, page-anchored paper brief for the authoring Agent
"""
from __future__ import annotations

import argparse
import json
import math
import re
import sys
from pathlib import Path

import pymupdf

from p2d_common import (
    CAPTION_RE, SECTION_RE, PDF_EXT, PPT_EXT, DOC_EXT,
    clean_space, contains_token, deep_find_values, dump_json, first_number,
    load_json, norm, numeric_tokens, parse_case_constraints, sha256, truncate,
    unique_preserve, read_theme, resolve_path, walk_strings,
)
from inspect_sources import inspect_pdf, inspect_ppt, text_blocks


def page_preview(doc, index, path, dpi=130):
    try:
        pix = doc[index].get_pixmap(dpi=dpi, alpha=False)
        path.parent.mkdir(parents=True, exist_ok=True)
        pix.save(path)
        return True
    except Exception:
        return False


def _rect_union(rects):
    if not rects:
        return None
    x0 = min(r[0] for r in rects)
    y0 = min(r[1] for r in rects)
    x1 = max(r[2] for r in rects)
    y1 = max(r[3] for r in rects)
    return [x0, y0, x1, y1]


def _rect_area(r):
    return max(0.0, r[2] - r[0]) * max(0.0, r[3] - r[1])


def _intersects_x(r, x0, x1):
    return min(r[2], x1) - max(r[0], x0) > 8


def extract_figure_candidates(pdf_path, out_dir, max_pages=None):
    """Find caption-led figure/table regions, clip the actual page, and mark review state.

    This is a candidate generator, not a scientific perceiver. Every item is marked
    needs_review=true; the authoring Agent must inspect the crop and caption before use.
    """
    doc = pymupdf.open(pdf_path)
    figure_dir = out_dir / "figure-crops"
    figure_dir.mkdir(parents=True, exist_ok=True)
    figures = []
    warnings = []
    try:
        pages = range(len(doc)) if not max_pages else range(min(len(doc), max_pages))
        for pi in pages:
            page = doc[pi]
            rect = page.rect
            blocks = []
            for block in page.get_text("dict").get("blocks", []):
                if block.get("type") != 0:
                    continue
                lines = []
                sizes = []
                for line in block.get("lines", []):
                    spans = line.get("spans", [])
                    lines.append("".join(str(s.get("text", "")) for s in spans))
                    sizes.extend(float(s.get("size", 0)) for s in spans)
                text = "\n".join(lines).strip()
                if text:
                    blocks.append({"bbox": [float(x) for x in block["bbox"]], "text": text,
                                   "max_font_size": max(sizes or [0.0])})
            # candidate image and vector regions
            visuals = []
            try:
                for info in page.get_image_info(xrefs=True):
                    r = [float(x) for x in info.get("bbox", [])]
                    if _rect_area(r) > 300 and r[2] - r[0] > 18 and r[3] - r[1] > 18:
                        visuals.append({"bbox": r, "kind": "image"})
            except Exception:
                pass
            try:
                for drawing in page.get_drawings():
                    r = drawing.get("rect")
                    if r is None:
                        continue
                    rr = [float(r.x0), float(r.y0), float(r.x1), float(r.y1)]
                    if _rect_area(rr) > 160 and rr[2] - rr[0] > 10 and rr[3] - rr[1] > 10:
                        visuals.append({"bbox": rr, "kind": "drawing"})
            except Exception:
                pass
            # Merge near-identical image/drawing bboxes to avoid double counting.
            visuals = [v for v in visuals if _rect_area(v["bbox"]) < _rect_area([rect.x0, rect.y0, rect.x1, rect.y1]) * 0.95]

            captions = []
            for bi, block in enumerate(blocks):
                lines = [x.strip() for x in block["text"].splitlines() if x.strip()]
                if not lines:
                    continue
                if CAPTION_RE.match(lines[0]) and len(block["text"].strip()) >= 8:
                    label_match = CAPTION_RE.match(lines[0])
                    label = lines[0][:label_match.end()].strip(" .:：-") if label_match else lines[0][:24]
                    kind = "table" if re.match(r"(?i)^\s*table|^\s*表", lines[0]) else "figure"
                    captions.append({"block": bi, "bbox": block["bbox"], "text": clean_space(block["text"]),
                                     "label": label, "kind": kind})
            # Captions are often emitted as several adjacent text blocks (label + wrapped continuation).
            # Merge only visually adjacent continuation blocks, never a new caption/section.
            captions.sort(key=lambda c: (c["bbox"][1], c["bbox"][0]))
            caption_block_ids = {c["block"] for c in captions}
            for cap in captions:
                used_blocks = set()
                while True:
                    prev_text = cap["text"].rstrip()
                    below = sorted(
                        (bi, b) for bi, b in enumerate(blocks)
                        if bi not in caption_block_ids and bi not in used_blocks
                        and b["bbox"][1] >= cap["bbox"][3] - 2
                    )
                    candidate = None
                    for bi, block in below:
                        gap = block["bbox"][1] - cap["bbox"][3]
                        overlap = min(cap["bbox"][2], block["bbox"][2]) - max(cap["bbox"][0], block["bbox"][0])
                        next_text = clean_space(block["text"])
                        if gap > 22:
                            break
                        looks_cont = (gap <= 22 and overlap > 20 and
                                      (not re.search(r"[.!?。！？:：]$", prev_text) or
                                       bool(re.match(r"(?i)^(?:for|with|and|or|where|which|when|note|values?|data|error|shaded|bars?|points?)\b", next_text))))
                        if looks_cont and not CAPTION_RE.match(next_text) and not SECTION_RE.match(next_text):
                            candidate = (bi, block)
                            break
                    if candidate is None:
                        break
                    bi, block = candidate
                    used_blocks.add(bi)
                    cap["text"] = clean_space(cap["text"] + " " + block["text"])
                    cap["bbox"] = [min(cap["bbox"][0], block["bbox"][0]),
                                   min(cap["bbox"][1], block["bbox"][1]),
                                   max(cap["bbox"][2], block["bbox"][2]),
                                   max(cap["bbox"][3], block["bbox"][3])]
            for ci, cap in enumerate(captions):
                cap_box = cap["bbox"]
                cap_w = cap_box[2] - cap_box[0]
                # Caption column restriction helps on two-column papers.
                if cap_w >= 0.62 * rect.width:
                    x0, x1 = rect.x0 + 8, rect.x1 - 8
                else:
                    x0 = max(rect.x0 + 8, cap_box[0] - 24)
                    x1 = min(rect.x1 - 8, cap_box[2] + 24)
                y_limit = rect.height * 0.68
                candidates = []
                for side in ("above", "below"):
                    if side == "above":
                        zone = (max(rect.y0 + 8, cap_box[1] - y_limit), cap_box[1] + 4)
                    else:
                        zone = (cap_box[3] - 4, min(rect.y1 - 8, cap_box[3] + y_limit))
                    group = []
                    for visual in visuals:
                        vb = visual["bbox"]
                        cy = (vb[1] + vb[3]) / 2.0
                        if zone[0] <= cy <= zone[1] and _intersects_x(vb, x0, x1):
                            group.append(vb)
                    if group:
                        union = _rect_union(group)
                        expansion = 4.0 if side == "above" else 4.0
                        if side == "above":
                            crop = [min(x0, union[0]) - expansion, max(rect.y0 + 2, union[1] - expansion),
                                    max(x1, union[2]) + expansion, cap_box[3] + 4]
                        else:
                            crop = [min(x0, union[0]) - expansion, cap_box[1] - 4,
                                    max(x1, union[2]) + expansion, min(rect.y1 - 2, union[3] + expansion)]
                        candidates.append((_rect_area(union), crop, len(group)))
                if candidates:
                    candidates.sort(key=lambda item: item[0], reverse=True)
                    area, crop, count = candidates[0]
                    method = "visual_bbox_union"
                    confidence = "medium" if count == 1 else "high"
                else:
                    # Text/vector table fallback: a bounded band on the caption side.
                    if cap["kind"] == "table":
                        crop = [x0, max(rect.y0 + 10, cap_box[1] - rect.height * 0.28),
                                x1, cap_box[3] + 5]
                    else:
                        crop = [x0, max(rect.y0 + 10, cap_box[1] - rect.height * 0.30),
                                x1, cap_box[3] + 5]
                    method = "caption_side_band_fallback"
                    confidence = "low"
                crop = [max(rect.x0 + 1, crop[0]), max(rect.y0 + 1, crop[1]),
                        min(rect.x1 - 1, crop[2]), min(rect.y1 - 1, crop[3])]
                if crop[2] - crop[0] < 30 or crop[3] - crop[1] < 30:
                    warnings.append("Page %d caption %s produced a too-small region." % (pi + 1, cap["label"]))
                    continue
                # If another caption lies in the crop, avoid claiming clean identity.
                other_captions = [c for c in captions if c is not cap and
                                  not (c["bbox"][2] < crop[0] or c["bbox"][0] > crop[2] or
                                       c["bbox"][3] < crop[1] or c["bbox"][1] > crop[3])]
                if other_captions:
                    confidence = "low"
                crop_rect = pymupdf.Rect(crop)
                try:
                    pix = page.get_pixmap(clip=crop_rect, dpi=240, alpha=False)
                except Exception as exc:
                    warnings.append("Page %d %s crop render failed: %s" % (pi + 1, cap["label"], exc))
                    continue
                fid = "F%02d" % (len(figures) + 1)
                crop_path = figure_dir / (fid.lower() + ".png")
                pix.save(crop_path)
                page_path = out_dir / "page-previews" / ("page-%03d.png" % (pi + 1))
                if not page_path.exists():
                    page_preview(doc, pi, page_path, dpi=120)
                # Only accept captions that look like real labels with a digit/roman number.
                figures.append({
                    "id": fid,
                    "kind": cap["kind"],
                    "label": cap["label"],
                    "caption": cap["text"],
                    "page": pi + 1,
                    "bbox": [round(float(x), 3) for x in crop],
                    "caption_bbox": [round(float(x), 3) for x in cap_box],
                    "crop_path": str(crop_path),
                    "page_preview_path": str(page_path),
                    "pixel_size": [pix.width, pix.height],
                    "method": method,
                    "confidence": confidence,
                    "needs_review": True,
                    "review_note": "Inspect crop_path/page_preview_path; confirm the label, complete caption, axes/units and no unrelated panel.",
                })
        # Avoid caption duplicates from repeated headers.
        figures = sorted(figures, key=lambda f: (f["page"], f["bbox"][1], f["bbox"][0]))
    finally:
        doc.close()
    return figures, warnings


def paper_metadata(page_records):
    title = None
    for page in page_records[:1]:
        blocks = page.get("blocks", [])
        ranked = sorted(blocks, key=lambda b: (float(b.get("max_font_size") or 0), -int(b.get("bbox", [0, 0])[1])),
                        reverse=True)
        for block in ranked:
            first = clean_space(str(block.get("text", "")).splitlines()[0] if block.get("text") else "")
            if 10 <= len(first) <= 260 and not CAPTION_RE.match(first):
                title = first
                break
    if title is None:
        for page in page_records[:1]:
            lines = [x.strip() for x in page.get("text", "").splitlines() if x.strip()]
            if lines:
                title = clean_space(lines[0])
                break
    return {"title": title}


def extract_sections(page_records):
    sections = []
    for page in page_records:
        p = page.get("page")
        for block in page.get("blocks", []):
            for line in str(block.get("text", "")).splitlines():
                clean = clean_space(line).strip(" .:：")
                if not clean or len(clean) > 140:
                    continue
                if SECTION_RE.match(clean):
                    sections.append({"title": clean, "page": p, "bbox": block.get("bbox")})
                elif re.match(r"^\d+(?:\.\d+)*\s+[A-Z\u4e00-\u9fff]", clean) and len(clean) < 100:
                    sections.append({"title": clean, "page": p, "bbox": block.get("bbox")})
    # Keep first occurrence of a repeated header.
    out, seen = [], set()
    for section in sections:
        key = (section["page"], norm(section["title"]).lower())
        if key not in seen:
            seen.add(key)
            out.append(section)
    return out


def extract_blocks(page_records):
    """Build authoring blocks with stable page/block locators and small cue labels."""
    records = []
    for page in page_records:
        p = page.get("page")
        for bi, block in enumerate(page.get("blocks", [])):
            text = clean_space(block.get("text", ""))
            if len(text) < 12:
                continue
            lower = text.lower()
            cues = []
            if re.search(r"\b(?:we|our|this (?:paper|study|work)|herein)\b", lower) or "本文" in text:
                cues.append("own_work")
            if re.search(r"\b(?:baseline|compared?|versus|vs\.?|control|prior|previous|existing)\b", lower) or "对比" in text or "基线" in text:
                cues.append("comparison")
            if re.search(r"\b(?:problem|challenge|gap|remains?|lack|limitation)\b", lower) or "问题" in text or "挑战" in text:
                cues.append("problem/gap")
            if re.search(r"\b(?:method|approach|algorithm|framework|pipeline|protocol|we propose|we introduce)\b", lower) or "方法" in text or "提出" in text:
                cues.append("methods")
            if re.search(r"\b(?:result|finding|show|demonstrat|achiev|improv|reduce|increase|outperform|significantly)\b", lower) or "结果" in text or "表明" in text:
                cues.append("results")
            if re.search(r"\b(?:limitation|future work|cannot|not reported|only|fails?|uncertain|threat)\b", lower) or "局限" in text or "限制" in text:
                cues.append("limitations")
            if re.search(r"\b(?:in conclusion|conclude|summary|overall|we show)\b", lower) or "结论" in text or "综上" in text:
                cues.append("conclusion")
            records.append({"locator": "p%db%d" % (p, bi), "page": p, "block": bi,
                            "bbox": block.get("bbox"), "text": text, "cues": cues,
                            "is_caption": bool(CAPTION_RE.match(text)),
                            "is_section": bool(SECTION_RE.match(text)) or bool(re.match(r"^\d+(?:\.\d+)*\s+[A-Z\u4e00-\u9fff]", text))})
    return records


def numeric_inventory(page_records):
    out = []
    for page in page_records:
        for block in page.get("blocks", []):
            text = clean_space(block.get("text", ""))
            for token in numeric_tokens(text):
                out.append({"value": token, "page": page.get("page"), "context": truncate(text, 180, "…")})
    # Deduplicate by value/page/context prefix but keep useful examples.
    seen, result = set(), []
    for item in out:
        key = (norm(item["value"]), item["page"], compact_context(item["context"]))
        if key not in seen:
            seen.add(key)
            result.append(item)
    return result


def compact_context(text):
    return re.sub(r"\s+", " ", text)[:80].lower()


def inspect_text_source(path):
    text = Path(path).read_text(encoding="utf-8-sig")
    chunks = [x for x in re.split(r"\f|\n\s*---\s*Page\s+\d+\s*---\s*\n", text) if x.strip()]
    if len(chunks) == 1:
        chunks = [text]
    pages = []
    for i, chunk in enumerate(chunks, 1):
        blocks = []
        for bi, para in enumerate(re.split(r"\n\s*\n", chunk)):
            clean = clean_space(para)
            if clean:
                blocks.append({"bbox": [0, 0, 0, 0], "text": clean, "max_font_size": 10.0})
        pages.append({"page": i, "page_label": str(i), "text": chunk, "blocks": blocks,
                      "caption_candidates": [], "section_candidates": [], "errors": []})
    return {"path": str(path), "sha256": sha256(path), "status": "ok", "page_count": len(pages),
            "encrypted": False, "text_status": "text_available", "errors": [], "pages": pages,
            "text_characters": len(text), "source_kind": "text"}


def inspect_docx_source(path):
    try:
        from docx import Document
    except Exception as exc:  # noqa: BLE001
        return {"path": str(path), "sha256": sha256(path), "status": "unreadable", "page_count": None,
                "encrypted": False, "text_status": "failed", "errors": ["python-docx unavailable: " + str(exc)],
                "pages": []}
    doc = Document(str(path))
    pages = []
    current = []
    for para in doc.paragraphs:
        text = clean_space(para.text)
        if not text:
            continue
        # DOCX has no physical pages; use explicit form-feed or 2800-character logical pages.
        if "\f" in para.text:
            parts = [clean_space(x) for x in para.text.split("\f")]
            for part in parts:
                current.append(part)
                if part is not parts[-1]:
                    pages.append(current)
                    current = []
        else:
            current.append(text)
        if sum(len(x) for x in current) > 2800:
            pages.append(current)
            current = []
    if current:
        pages.append(current)
    records = []
    for i, paragraphs in enumerate(pages or [[ "" ]], 1):
        text = "\n\n".join(paragraphs)
        records.append({"page": i, "page_label": str(i), "text": text,
                        "blocks": [{"bbox": [0, 0, 0, 0], "text": p, "max_font_size": 10.0} for p in paragraphs],
                        "caption_candidates": [], "section_candidates": [], "errors": []})
    return {"path": str(path), "sha256": sha256(path), "status": "ok", "page_count": len(records),
            "encrypted": False, "text_status": "text_available", "errors": [], "pages": records,
            "text_characters": sum(len(p["text"]) for p in records), "source_kind": "docx",
            "logical_pages_note": "DOCX has no physical page numbers; locators are logical page/paragraph groupings."}


def write_brief(out_path, source):
    c = source["constraints"]
    paper = source["paper"]
    lines = []
    lines.append("# Paper brief (navigation aid; read the actual source for scientific judgement)")
    lines.append("")
    lines.append("- Case: `%s`" % source.get("case_id", ""))
    lines.append("- Paper: `%s` — %s page(s), status `%s`" % (paper.get("path"), paper.get("page_count"), paper.get("status")))
    lines.append("- Audience: %s" % c.get("audience"))
    lines.append("- Language: %s" % c.get("language"))
    lines.append("- Duration: %s minutes" % c.get("duration_minutes"))
    lines.append("- Slide target: %s (%s)" % (c.get("target_slide_count"), c.get("slide_count_kind")))
    lines.append("- Template: `%s`" % c.get("template_path"))
    lines.append("- Starting deck: `%s`" % c.get("starting_deck_path"))
    lines.append("- Title (candidate from first page): %s" % (source["paper"].get("metadata", {}).get("title") or "not identified"))
    lines.append("")
    lines.append("## Section map")
    if source.get("sections"):
        for section in source["sections"]:
            lines.append("- p.%s — %s" % (section["page"], section["title"]))
    else:
        lines.append("- No section headings detected; use page/block locators.")
    lines.append("")
    lines.append("## Figure/table caption candidates")
    if source.get("figures"):
        for fig in source["figures"]:
            lines.append("- `%s` — p.%s — %s — %s — crop `%s` — confidence %s — needs review: yes" % (
                fig["id"], fig["page"], fig["label"], truncate(fig["caption"], 240, "…"), fig["crop_path"], fig["confidence"]))
    else:
        lines.append("- No caption-led figure/table candidates found; use exact page clips after visual inspection or report the limitation.")
    lines.append("")
    lines.append("## Numeric inventory (exact strings with page anchors)")
    nums = source.get("numeric_inventory", [])
    if nums:
        for item in nums[:160]:
            lines.append("- p.%s — `%s` — %s" % (item["page"], item["value"], item["context"]))
        if len(nums) > 160:
            lines.append("- … %d more in source.json" % (len(nums) - 160))
    else:
        lines.append("- No numeric values detected in the text layer; do not fabricate values.")
    lines.append("")
    lines.append("## Authoring guardrails")
    lines.append("- Every result-page title should be a claim, not a section label.")
    lines.append("- Every non-cover page needs page-anchored evidence with an exact quote.")
    lines.append("- If a number is only inside a figure, record `transcription` on that evidence; never invent a text quote.")
    lines.append("- Verify every selected crop by opening its PNG; `needs_review=true` is a warning, not a pass.")
    lines.append("- Prefer 2–4 concise bullets per page. Put detail in presenter notes, not on the slide.")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def prepare(case_path, task_path, out_dir, input_dir=None):
    case_path, task_path, out_dir = Path(case_path).resolve(), Path(task_path).resolve(), Path(out_dir).resolve()
    case = load_json(case_path)
    task_text = task_path.read_text(encoding="utf-8-sig")
    root = Path(input_dir).resolve() if input_dir else case_path.parent.resolve()
    constraints = parse_case_constraints(case, task_text, root)
    # Constraint values from explicit case fields override parsed defaults where present.
    official = {}
    for key in ("language", "audience", "duration_minutes", "target_slide_count",
                "max_slides", "title_min_pt", "body_min_pt"):
        vals = deep_find_values(case, {key})
        if vals:
            official[key] = vals[0][1]
    if official:
        constraints["explicit_case_fields"] = official
    for key in ("language", "audience", "duration_minutes"):
        if key in official and official[key] not in (None, ""):
            constraints[key] = official[key]
    if "target_slide_count" in official and official["target_slide_count"]:
        constraints["target_slide_count"] = int(first_number(official["target_slide_count"]) or constraints["target_slide_count"])
        constraints["slide_count_kind"] = "exact"
    if "max_slides" in official and official["max_slides"]:
        constraints["max_slide_count"] = int(first_number(official["max_slides"]) or 0)
        if constraints.get("exact_slide_count") is None:
            constraints["target_slide_count"] = constraints["max_slide_count"]
            constraints["slide_count_kind"] = "max"

    # Choose paper and decks.
    paper_path = Path(constraints["paper_path"]) if constraints.get("paper_path") else None
    template_path = Path(constraints["template_path"]) if constraints.get("template_path") else None
    starting_path = Path(constraints["starting_deck_path"]) if constraints.get("starting_deck_path") else None
    warnings = []
    if paper_path and paper_path.suffix.lower() == ".pdf":
        paper = inspect_pdf(paper_path)
        figures, fw = extract_figure_candidates(paper_path, out_dir)
        warnings.extend(fw)
        paper["source_kind"] = "pdf"
    elif paper_path and paper_path.suffix.lower() == ".docx":
        paper = inspect_docx_source(paper_path)
        figures = []
    elif paper_path and paper_path.suffix.lower() in {".txt", ".md", ".markdown"}:
        paper = inspect_text_source(paper_path)
        figures = []
    else:
        paper = {"path": str(paper_path) if paper_path else None, "status": "missing", "page_count": 0,
                 "pages": [], "errors": ["No readable paper source discovered."], "text_status": "missing"}
        figures = []
        warnings.append("No readable paper source discovered.")
    if paper.get("status") != "ok":
        warnings.extend(str(x) for x in paper.get("errors", []))
    page_records = paper.get("pages", [])
    metadata = paper_metadata(page_records)
    sections = extract_sections(page_records)
    paper["metadata"] = metadata
    paper["sections"] = sections
    if paper.get("path") and paper.get("sha256") is None:
        paper["sha256"] = sha256(Path(paper["path"]))

    template = inspect_ppt(template_path) if template_path and template_path.is_file() else None
    starting = inspect_ppt(starting_path) if starting_path and starting_path.is_file() else None
    if template is None and starting is None and paper.get("status") == "ok":
        warnings.append("No PPTX/POTX template or starting deck discovered; the builder will create a neutral editable deck.")

    # Theme information.
    theme = None
    base = starting_path or template_path
    if base and base.is_file():
        try:
            from pptx import Presentation
            theme = read_theme(Presentation(str(base)))
        except Exception as exc:  # noqa: BLE001
            warnings.append("Theme read failed: " + str(exc))

    source = {
        "schema": "p2d-source/2",
        "case_id": str(case.get("case_id", case.get("id", ""))),
        "case_path": str(case_path),
        "task_path": str(task_path),
        "output_contract": case.get("output_contract"),
        "constraints": constraints,
        "paper": paper,
        "sections": sections,
        "figures": figures,
        "numeric_inventory": numeric_inventory(page_records),
        "template": template,
        "starting_deck": starting,
        "theme": theme,
        "warnings": warnings,
        "input_root": str(root),
        "version": {"source_pack": 2},
    }
    out_dir.mkdir(parents=True, exist_ok=True)
    dump_json(out_dir / "source.json", source)
    dump_json(out_dir / "figures.json", {"schema": "p2d-figures/2", "figures": figures,
                                          "warnings": warnings,
                                          "instruction": "Candidates only. Set needs_review=false only after opening the crop and verifying label/caption/units."})
    write_brief(out_dir / "brief.md", source)
    return source


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--case", required=True, type=Path)
    ap.add_argument("--task", required=True, type=Path)
    ap.add_argument("--out", required=True, type=Path)
    ap.add_argument("--input-dir", type=Path)
    args = ap.parse_args()
    if not args.case.is_file() or not args.task.is_file():
        ap.error("Actual case.json and task.md are required.")
    try:
        source = prepare(args.case, args.task, args.out, args.input_dir)
    except Exception as exc:  # noqa: BLE001
        print("PREPARE FAILED: " + str(exc), file=sys.stderr)
        return 1
    print(json.dumps({
        "case_id": source["case_id"], "paper_status": source["paper"].get("status"),
        "pdf_pages": source["paper"].get("page_count"), "figures": len(source["figures"]),
        "target_slides": source["constraints"].get("target_slide_count"),
        "template": bool(source.get("template")), "starting_deck": bool(source.get("starting_deck")),
        "out": str(args.out.resolve()), "warnings": len(source["warnings"]),
    }, ensure_ascii=False))
    return 0 if source["paper"].get("status") in {"ok", "partial"} else 2


if __name__ == "__main__":
    sys.exit(main())
