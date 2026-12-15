#!/usr/bin/env python3
"""Build an editable, template-based deck from an agent-authored evidence spec."""
import argparse
import copy
import hashlib
import importlib.metadata
import json
import math
import os
import re
import sys
import unicodedata
from datetime import datetime, timezone
from pathlib import Path

import pymupdf
from PIL import Image, ImageStat
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.util import Inches, Pt

NON_TEXT = {"figure", "table", "equation", "schematic", "experimental_data", "image", "chart"}
VISUAL_STATES = {"verified_visual", "partial", "unavailable"}
NUMBER = r"[-+]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][-+]?\d+)?"
UNIT = r"(?:%|‰|ppm|ppb|-?fold|times|°[CFK]|(?!(?:in|of|from|to|and|or|than|with|without|was|were|is|are|at|on|for|by|as|into|across|between|lower|higher|more|less|compared|via|per|the|a|an)\b)[A-Za-zµμΩ°][A-Za-z0-9µμΩ°·*+\-]{0,24}(?:\s*(?:/|\^)\s*[-+]?(?:\d+|[A-Za-z][A-Za-z0-9]*))?)"
MEASURE_RE = re.compile(r"(?<![\w.])(" + NUMBER + r"\s*" + UNIT + r")(?![\w])")
NUMBER_RE = re.compile(r"(?<![\w.])(" + NUMBER + r")(?![\w.])")


class SpecError(ValueError):
    pass


def dump(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def norm(text):
    text = unicodedata.normalize("NFKC", str(text or "")).replace("\u00ad", "")
    return re.sub(r"\s+", " ", text).strip()


def compact(text):
    return re.sub(r"\s+", "", norm(text))


def resolve(base, value, required=True):
    if not value:
        if required:
            raise SpecError("Missing source path in deck_spec.")
        return None
    p = Path(value)
    p = p if p.is_absolute() else base / p
    p = p.resolve()
    if required and not p.is_file():
        raise SpecError("Input file does not exist: " + str(p))
    return p


def validate_notes(notes, title, claim, bullets):
    if not isinstance(notes, dict):
        raise SpecError("Each slide needs notes.transition, notes.emphasis and notes.supplemental_evidence.")
    values = []
    for key in ("transition", "emphasis", "supplemental_evidence"):
        value = notes.get(key)
        if not isinstance(value, str) or not value.strip():
            raise SpecError("Missing notes." + key)
        values.append(value.strip())
    joined = "\n".join(values)
    page = " ".join([title, claim] + list(bullets))
    if compact(joined) == compact(page) or (len(compact(page)) > 20 and compact(page) in compact(joined)):
        raise SpecError("Notes must add transitions/emphasis/supplemental evidence, not copy the page.")
    for value in values:
        if len(compact(value)) >= 12 and compact(value) in compact(page):
            raise SpecError("A notes field duplicates page wording rather than adding presenter guidance.")
    return joined, {"transition": values[0], "emphasis": values[1], "supplemental_evidence": values[2]}


def numeric_tokens(text):
    measures, spans = [], []
    for match in MEASURE_RE.finditer(text):
        measures.append(norm(match.group(1)))
        spans.append(match.span(1))
    numbers = []
    for match in NUMBER_RE.finditer(text):
        if any(a <= match.start(1) and match.end(1) <= b for a, b in spans):
            continue
        numbers.append(match.group(1))
    return measures + numbers


def all_layouts(prs):
    return [layout for master in prs.slide_masters for layout in master.slide_layouts]


def choose_layout(prs, spec):
    layouts = all_layouts(prs)
    if not layouts:
        raise SpecError("Template has no slide layouts.")
    if not spec:
        return layouts[0]
    if isinstance(spec, int):
        index = spec
    elif isinstance(spec, dict):
        index = spec.get("index")
        name = spec.get("name")
        if name is not None:
            matches = [x for x in layouts if x.name == name]
            if not matches:
                raise SpecError("Requested layout name not found: " + str(name))
            if index is not None and (index < 0 or index >= len(layouts) or layouts[index].name != name):
                raise SpecError("Layout name/index disagree: " + str(spec))
            return matches[0]
    else:
        index = None
    if index is None:
        return layouts[0]
    if not isinstance(index, int) or index < 0 or index >= len(layouts):
        raise SpecError("Layout index out of range: " + str(index))
    return layouts[index]


def placeholder(shape_set, title=False):
    candidates = []
    for shape in shape_set.placeholders:
        try:
            ptype = shape.placeholder_format.type
        except Exception:
            continue
        if title and ptype in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
            return shape
        if not title and ptype in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT):
            candidates.append(shape)
    return candidates[0] if candidates else None


def remove_all_slides(prs):
    for slide_id in list(prs.slides._sldIdLst):
        prs.part.drop_rel(slide_id.rId)
        prs.slides._sldIdLst.remove(slide_id)


def clean_starting_slide(slide):
    retained, removed = [], []
    for shape in list(slide.shapes):
        if shape.is_placeholder:
            ptype = shape.placeholder_format.type
            if getattr(shape, "has_text_frame", False) and ptype not in (PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER):
                shape.text_frame.clear()
            retained.append(shape.name)
        else:
            removed.append(shape.name)
            shape._element.getparent().remove(shape._element)
    return retained, removed


def set_text(shape, text, size, family, bold=False, color=None):
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    p = tf.paragraphs[0]
    p.text = text
    for run in p.runs:
        run.font.name = family
        run.font.size = Pt(size)
        run.font.bold = bold
        if color:
            run.font.color.rgb = RGBColor(*color)
    return tf


def set_bullets(shape, bullets, size, family):
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    for i, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = bullet
        p.level = 0
        p.space_after = Pt(max(4, size * 0.25))
        for run in p.runs:
            run.font.name = family
            run.font.size = Pt(size)
    return tf


def text_width(text, pt):
    width = 0.0
    for char in text:
        code = ord(char)
        factor = 1.0 if unicodedata.east_asian_width(char) in "WF" else (0.28 if char.isspace() else 0.56)
        width += factor * pt
    return width


def needed_lines(text, width_pt, pt):
    if not text:
        return 1
    total, current, lines = 0.0, 0.0, 1
    for char in text:
        if char == "\n":
            lines += 1
            current = 0
            continue
        w = text_width(char, pt)
        if current + w > width_pt and current:
            lines += 1
            current = w
        else:
            current += w
        total += w
    return lines


def fit_or_fail(shape, text, pt, role, slide_no):
    width = max(1, (shape.width - Inches(0.16)) / 12700)
    height = max(1, (shape.height - Inches(0.12)) / 12700)
    paragraphs = str(text).split("\n")
    lines = sum(needed_lines(p, width, pt) for p in paragraphs)
    needed = lines * pt * 1.22 + (len(paragraphs) - 1) * pt * 0.25
    if needed > height:
        raise SpecError("Slide %d %s overflows its placeholder: needs %.1f pt, has %.1f pt; split the slide or revise the layout without deleting content." %
                        (slide_no, role, needed, height))


def bbox_valid(bbox, rect):
    if not isinstance(bbox, list) or len(bbox) != 4:
        return False
    try:
        box = pymupdf.Rect(bbox)
        return not box.is_empty and all(math.isfinite(float(v)) for v in bbox) and box.x0 >= rect.x0 - 0.1 and box.y0 >= rect.y0 - 0.1 and box.x1 <= rect.x1 + 0.1 and box.y1 <= rect.y1 + 0.1
    except Exception:
        return False


def validate_pdf_and_slides(pdf_path, slides):
    try:
        doc = pymupdf.open(pdf_path)
        if doc.needs_pass:
            raise SpecError("Source PDF is encrypted/password protected.")
        if len(doc) < 1:
            raise SpecError("Source PDF has no pages.")
    except SpecError:
        raise
    except Exception as exc:
        raise SpecError("Cannot open source PDF: " + str(exc))
    page_text = []
    for page in doc:
        try:
            page_text.append(page.get_text("text", sort=True))
        except Exception as exc:
            raise SpecError("PDF page text extraction failed: " + str(exc))
    if not any(t.strip() for t in page_text):
        doc.close()
        raise SpecError("Source PDF has no extractable text; exact evidence cannot be established.")
    evidence_map, warnings = [], []
    for si, slide in enumerate(slides, 1):
        for key in ("title", "claim"):
            if not isinstance(slide.get(key), str) or not slide[key].strip():
                raise SpecError("Slide %d requires one nonempty %s." % (si, key))
        bullets = slide.get("bullets")
        if not isinstance(bullets, list) or not bullets or len(bullets) > 8 or any(not isinstance(x, str) or not x.strip() for x in bullets):
            raise SpecError("Slide %d needs 1–8 nonempty concise bullets; split additional content instead of truncating it." % si)
        notes_text, notes = validate_notes(slide.get("notes"), slide["title"], slide["claim"], bullets)
        evidence = slide.get("evidence")
        if not isinstance(evidence, list) or not evidence:
            raise SpecError("Slide %d has no evidence array." % si)
        records, supported_pages = [], []
        for ei, item in enumerate(evidence):
            if not isinstance(item, dict):
                raise SpecError("Slide %d evidence %d is not an object." % (si, ei))
            page, kind, quote = item.get("page"), item.get("kind", "text"), item.get("verbatim_quote")
            if not isinstance(page, int) or page < 1 or page > len(doc):
                raise SpecError("Slide %d evidence %d has an invalid source page." % (si, ei))
            if kind not in {"text", "section", "data"} | NON_TEXT:
                raise SpecError("Unknown evidence kind: " + str(kind))
            if not isinstance(quote, str) or not norm(quote) or norm(quote) not in norm(page_text[page - 1]):
                raise SpecError("Slide %d evidence %d quote is not an exact normalized quote on PDF page %d." % (si, ei, page))
            status = item.get("status", "text_verified" if kind not in NON_TEXT else None)
            if kind in NON_TEXT and status not in VISUAL_STATES:
                raise SpecError("Nontext evidence requires status verified_visual, partial or unavailable.")
            if status == "unavailable":
                warnings.append("Slide %d evidence %d is explicitly unavailable; no visual was inferred." % (si, ei))
            bbox = item.get("source_bbox", item.get("crop_bbox"))
            if kind in NON_TEXT and status == "verified_visual":
                if not bbox_valid(bbox, doc[page - 1].rect):
                    raise SpecError("Verified visual evidence needs a valid source_bbox within its PDF page.")
            record = copy.deepcopy(item)
            record.update({"evidence_index": ei, "kind": kind, "status": status, "quote_validated": True,
                           "page_text_sha256": hashlib.sha256(norm(page_text[page - 1]).encode()).hexdigest(),
                           "source_bbox": bbox})
            records.append(record)
            supported_pages.append(page)
        visible = [slide["title"], slide["claim"]] + bullets
        locators = []
        for text in visible:
            for token in numeric_tokens(text):
                pages = [p for p in supported_pages if norm(token) in norm(page_text[p - 1])]
                if not pages:
                    raise SpecError("Slide %d number/unit %r is not locatable on any cited evidence page." % (si, token))
                locators.append({"value": token, "pages": sorted(set(pages)), "basis": "exact normalized page-text match"})
        assets = slide.get("assets", slide.get("figures", []))
        if not isinstance(assets, list):
            raise SpecError("Slide %d assets must be a list." % si)
        for ai, asset in enumerate(assets):
            if not isinstance(asset, dict) or not isinstance(asset.get("evidence_index"), int):
                raise SpecError("Slide %d asset %d needs evidence_index." % (si, ai))
            idx = asset["evidence_index"]
            if idx < 0 or idx >= len(evidence) or evidence[idx].get("kind") not in NON_TEXT:
                raise SpecError("Slide %d asset must reference figure/table/nontext evidence." % si)
            if evidence[idx].get("status") != "verified_visual":
                raise SpecError("Unavailable/partial visual evidence cannot be turned into an asserted figure.")
            visual_class = asset.get("kind")
            if visual_class not in {"experimental_data", "schematic", "synthetic_data", "other_source_visual"}:
                raise SpecError("Slide %d asset must explicitly classify kind as experimental_data, schematic, synthetic_data or other_source_visual." % si)
            source_kind = evidence[idx].get("kind")
            if (source_kind == "schematic" and visual_class == "experimental_data") or (source_kind == "experimental_data" and visual_class == "schematic"):
                raise SpecError("Schematics and experimental data must not be relabelled as one another.")
            bbox = asset.get("crop_bbox", asset.get("bbox", evidence[idx].get("source_bbox")))
            evidence_bbox = evidence[idx].get("source_bbox")
            if evidence_bbox is not None and (not isinstance(bbox, list) or len(bbox) != 4 or any(abs(float(a) - float(b)) > 0.01 for a, b in zip(bbox, evidence_bbox))):
                raise SpecError("Slide %d asset crop_bbox must equal validated evidence source_bbox." % si)
            page = evidence[idx]["page"]
            if not bbox_valid(bbox, doc[page - 1].rect):
                raise SpecError("Slide %d asset crop is outside the source page." % si)
            expected = evidence[idx].get("figure") or evidence[idx].get("table") or asset.get("label")
            clipped = doc[page - 1].get_text("text", clip=pymupdf.Rect(bbox), sort=True)
            if not expected or compact(expected) not in compact(clipped) or compact(evidence[idx]["verbatim_quote"]) not in compact(clipped):
                raise SpecError("Slide %d figure/table crop does not contain its declared number and complete quoted caption; include both in the real clip." % si)
            if clip_blank(doc[page - 1], bbox):
                raise SpecError("Slide %d asset crop is blank." % si)
            asset["crop_bbox"] = bbox
        evidence_map.append({"slide": si, "title": slide["title"], "claim": slide["claim"], "evidence": records,
                             "numeric_unit_locators": locators, "notes": notes})
    return doc, page_text, evidence_map, warnings


def clip_blank(page, bbox):
    try:
        pix = page.get_pixmap(clip=pymupdf.Rect(bbox), matrix=pymupdf.Matrix(0.5, 0.5), colorspace=pymupdf.csGRAY, alpha=False)
        image = Image.frombytes("L", (pix.width, pix.height), pix.samples)
        return ImageStat.Stat(image).stddev[0] < 1.0
    except Exception:
        return True


def add_source_label(slide, text, family, size, prs):
    box = slide.shapes.add_textbox(Inches(0.35), prs.slide_height - Inches(0.48), prs.slide_width - Inches(0.7), Inches(0.44))
    box.name = "Editable evidence locator"
    box.text_frame.margin_left = box.text_frame.margin_right = 0
    box.text_frame.margin_top = box.text_frame.margin_bottom = 0
    set_text(box, text, size, family)
    return box


def build(spec_path, out):
    spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    base = spec_path.parent
    pdf_path = resolve(base, spec.get("source_pdf"))
    starting_path = resolve(base, spec.get("starting_deck"), required=False)
    presentation_path = resolve(base, spec.get("presentation"), required=False)
    template_path = resolve(base, spec.get("template") or presentation_path, required=starting_path is None)
    source_path = starting_path or template_path
    slides = spec.get("slides")
    target = spec.get("target_slide_count", spec.get("slide_count"))
    if not isinstance(target, int) or target < 1 or not isinstance(slides, list) or len(slides) != target:
        raise SpecError("target_slide_count must exactly equal the number of slide specifications.")
    for key in ("language", "audience"):
        if not str(spec.get(key, "")).strip():
            raise SpecError("language and audience are required.")
    if not str(spec.get("time_minutes", spec.get("time", ""))).strip():
        raise SpecError("Presentation time is required (time_minutes or time).")
    policy = spec.get("font_policy", {})
    official = spec.get("official_font_rules", {})
    title_min = float(official.get("title_min_pt", 26))
    body_min = float(official.get("body_min_pt", 18))
    title_pt = float(policy.get("title_pt", 30))
    body_pt = float(policy.get("body_pt", 20))
    caption_pt = float(policy.get("caption_pt", 18))
    family = policy.get("font_family", "Arial")
    if title_pt < title_min or body_pt < body_min or caption_pt < body_min:
        raise SpecError("Font sizes violate official/default minima; content will not be auto-shrunk.")
    doc, page_text, evidence_map, warnings = validate_pdf_and_slides(pdf_path, slides)
    try:
        prs = Presentation(str(source_path))
    except Exception as exc:
        doc.close()
        raise SpecError("Template/starting deck is damaged or unsupported: " + str(exc))
    if len(prs.slide_masters) < 1 or not all_layouts(prs):
        raise SpecError("Template has no usable master/layout.")
    rewrite = starting_path is not None and len(prs.slides) == target
    changes = {"operation": "rewrite starting slides by index" if rewrite else "create slides from real template/layouts",
               "source_inputs_unmodified": True, "starting_slide_count_before": len(prs.slides), "slides": [],
               "source_sha256": {str(p): sha(p) for p in {pdf_path, source_path, template_path} if p}}
    original_size = [prs.slide_width, prs.slide_height]
    if not rewrite:
        remove_all_slides(prs)
    asset_dir = out / "assets"
    out.mkdir(parents=True, exist_ok=True)
    asset_dir.mkdir(parents=True, exist_ok=True)
    for i, slide_spec in enumerate(slides):
        slide_no = i + 1
        if rewrite:
            slide = prs.slides[i]
            requested = slide_spec.get("layout")
            if requested:
                requested_layout = choose_layout(prs, requested)
                if slide.slide_layout.name != requested_layout.name:
                    raise SpecError("Starting slide %d layout %s does not match requested %s." % (slide_no, slide.slide_layout.name, requested_layout.name))
            retained, removed = clean_starting_slide(slide)
            changes["slides"].append({"slide": slide_no, "action": "rewritten_by_index", "layout": slide.slide_layout.name,
                                      "retained_placeholders": retained, "removed_old_slide_shapes": removed})
        else:
            layout = choose_layout(prs, slide_spec.get("layout"))
            slide = prs.slides.add_slide(layout)
            changes["slides"].append({"slide": slide_no, "action": "added_in_output_copy", "layout": layout.name})
        title_shape = placeholder(slide.shapes, title=True)
        body_shape = placeholder(slide.shapes, title=False)
        if title_shape is None or body_shape is None:
            raise SpecError("Slide %d layout lacks required editable title/body placeholders; choose an adequate real layout." % slide_no)
        if prs.slide_width != original_size[0] or prs.slide_height != original_size[1]:
            raise SpecError("Slide size changed unexpectedly.")
        set_text(title_shape, slide_spec["title"], title_pt, family, bold=True)
        assets = slide_spec.get("assets", slide_spec.get("figures", []))
        source_label_y = prs.slide_height - Inches(0.52)
        # Materialize inherited placeholder geometry before changing one axis;
        # python-pptx otherwise initializes the other inherited axis to zero.
        body_box = [body_shape.left, body_shape.top, body_shape.width, body_shape.height]
        if min(body_box[2:]) <= 0:
            raise SpecError("Slide %d body placeholder has no usable geometry." % slide_no)
        body_shape.left, body_shape.top, body_shape.width, body_shape.height = body_box
        body_shape.height = max(Inches(0.4), source_label_y - body_shape.top - Inches(0.08))
        if assets:
            full_left, full_width = body_shape.left, body_shape.width
            body_shape.width = int(full_width * 0.46)
        for bullet in slide_spec["bullets"]:
            fit_or_fail(body_shape, bullet, body_pt, "bullet " + bullet[:40], slide_no)
        total_needed = sum(needed_lines(x, max(1, (body_shape.width - Inches(0.16)) / 12700), body_pt) * body_pt * 1.45 for x in slide_spec["bullets"])
        available = (body_shape.height - Inches(0.12)) / 12700
        if total_needed > available:
            raise SpecError("Slide %d bullets overflow (%.1f pt needed, %.1f pt available); no content was discarded." % (slide_no, total_needed, available))
        fit_or_fail(title_shape, slide_spec["title"], title_pt, "title", slide_no)
        set_bullets(body_shape, slide_spec["bullets"], body_pt, family)
        for ai, asset in enumerate(assets):
            ev = slide_spec["evidence"][asset["evidence_index"]]
            bbox = asset["crop_bbox"]
            pix = doc[ev["page"] - 1].get_pixmap(clip=pymupdf.Rect(bbox), dpi=300, alpha=False)
            image_path = asset_dir / ("slide-%03d-source-%02d.png" % (slide_no, ai + 1))
            pix.save(image_path)
            x = body_shape.left + body_shape.width + Inches(0.18)
            right = full_left + full_width
            max_w = max(Inches(0.5), right - x)
            descriptor = "%s · %s · PDF p. %d" % (ev.get("figure") or ev.get("table") or "Visual", asset["kind"], ev["page"])
            label_lines = needed_lines(descriptor, max(1, (max_w - Inches(0.08)) / 12700), caption_pt)
            if label_lines > 2:
                raise SpecError("Slide %d editable figure locator needs %d lines; revise the layout instead of shrinking it." % (slide_no, label_lines))
            label_h = Pt(label_lines * caption_pt * 1.22 + 4)
            slot_h = int(body_shape.height / len(assets))
            slot_top = body_shape.top + ai * slot_h
            max_h = slot_h - label_h - Inches(0.08)
            if max_h < Inches(0.5):
                raise SpecError("Slide %d has insufficient height for source figure %d plus its editable locator; reduce visuals or report the fixed-page conflict." % (slide_no, ai + 1))
            ratio = pix.width / pix.height
            w, h = max_w, int(max_w / ratio)
            if h > max_h:
                h, w = max_h, int(max_h * ratio)
            y = slot_top + int((max_h - h) / 2)
            pic = slide.shapes.add_picture(str(image_path), x, y, width=w, height=h)
            pic.name = "Source clip: " + str(ev.get("figure") or ev.get("table") or "visual evidence")
            label = slide.shapes.add_textbox(x, slot_top + max_h + Inches(0.02), max_w, label_h)
            label.name = "Editable source figure label"
            label.text_frame.margin_left = label.text_frame.margin_right = 0
            set_text(label, descriptor, caption_pt, family)
        refs = sorted({(e["page"], e.get("figure") or e.get("table") or e.get("section") or e["kind"]) for e in slide_spec["evidence"]})
        source_text = "Evidence: " + "; ".join("p. %s · %s" % (p, label) for p, label in refs)
        source_shape = add_source_label(slide, source_text, family, caption_pt, prs)
        fit_or_fail(source_shape, source_text, caption_pt, "evidence locator", slide_no)
        notes_text, _ = validate_notes(slide_spec.get("notes"), slide_spec["title"], slide_spec["claim"], slide_spec["bullets"])
        slide.notes_slide.notes_text_frame.text = "TRANSITION\n" + slide_spec["notes"]["transition"] + "\nEMPHASIS\n" + slide_spec["notes"]["emphasis"] + "\nSUPPLEMENTAL EVIDENCE\n" + slide_spec["notes"]["supplemental_evidence"]
    if len(prs.slides) != target:
        raise SpecError("Internal slide count mismatch; refusing to delete content automatically.")
    deck_path = out / "presentation.pptx"
    prs.save(deck_path)
    doc.close()
    for p in (pdf_path, source_path, template_path):
        if p and changes["source_sha256"].get(str(p)) != sha(p):
            raise SpecError("A source input changed during build.")
    dump(out / "evidence-map.json", {"source_pdf": str(pdf_path), "source_pdf_sha256": sha(pdf_path), "slides": evidence_map, "warnings": warnings,
                                     "scientific_quality_review": "not assessed by this technical builder"})
    dump(out / "slide-plan.json", {"language": spec["language"], "audience": spec["audience"],
        "time": spec.get("time_minutes", spec.get("time")), "target_slide_count": target,
        "slides": [{"slide": i + 1, "title": s["title"], "claim": s["claim"], "layout": s.get("layout"),
                    "bullet_count": len(s["bullets"]), "asset_count": len(s.get("assets", s.get("figures", [])))} for i, s in enumerate(slides)]})
    font_record = {"font_family": family, "title_pt": title_pt, "body_pt": body_pt, "caption_pt": caption_pt,
                   "official_minima": {"title_pt": title_min, "body_pt": body_min}, "auto_shrink": False,
                   "page_size_emu": {"width": prs.slide_width, "height": prs.slide_height},
                   "template_or_starting_deck": str(source_path), "masters": len(prs.slide_masters),
                   "layouts": [{"index": i, "name": x.name} for i, x in enumerate(all_layouts(prs))], "theme_preserved_by_editing_input_copy": True}
    dump(out / "font-template.json", font_record)
    dump(out / "changes.json", changes)
    frozen = copy.deepcopy(spec)
    # Freeze resolved input identities: relative paths in an authored spec must
    # not silently change meaning when the frozen spec lives in the output dir.
    frozen["source_pdf"] = str(pdf_path)
    if template_path:
        frozen["template"] = str(template_path)
    if starting_path:
        frozen["starting_deck"] = str(starting_path)
    if presentation_path:
        frozen["presentation"] = str(presentation_path)
    dump(out / "deck_spec.json", frozen)
    (out / "rerun.py").write_text("""#!/usr/bin/env python3
import argparse, os, subprocess, sys
from pathlib import Path
p=argparse.ArgumentParser(); p.add_argument('--skill-dir', default=os.environ.get('PPT_SKILL_DIR','/skills/weekly-skill')); p.add_argument('--out', default='rebuilt'); a=p.parse_args()
script=Path(a.skill_dir)/'resources'/'build_deck.py'
raise SystemExit(subprocess.run([sys.executable,str(script),'--spec',str(Path(__file__).parent/'deck_spec.json'),'--out',a.out]).returncode)
""", encoding="utf-8")
    run = {"status": "built_pending_verification", "created_utc": datetime.now(timezone.utc).isoformat(),
           "spec_sha256": sha(spec_path), "frozen_spec_sha256": sha(out / "deck_spec.json"),
           "inputs": {str(p): sha(p) for p in {pdf_path, source_path, template_path} if p},
           "outputs": {p.name: sha(p) for p in [deck_path, out / "evidence-map.json", out / "slide-plan.json"]},
           "versions": {"python": sys.version, "python-pptx": importlib.metadata.version("python-pptx"),
                        "PyMuPDF": importlib.metadata.version("PyMuPDF"), "Pillow": importlib.metadata.version("Pillow")},
           "command": "python resources/build_deck.py --spec deck_spec.json --out OUTPUT_DIR", "warnings": warnings}
    dump(out / "run.json", run)
    contract = spec.get("output_contract", {})
    result = {"case_id": str(spec.get("case_id", "")), "status": "partial", "pipeline_status": "deck built; independent rendering verification pending",
              "presentation_path": "presentation.pptx", "editable_presentation": "presentation.pptx", "evidence_map": "evidence-map.json",
              "slide_plan": "slide-plan.json", "font_template": "font-template.json", "changes": "changes.json", "run": "run.json",
              "sources": [{"path": str(pdf_path), "sha256": sha(pdf_path)}], "uncertainty": warnings,
              "output_contract": contract, "scientific_quality": "not assessed; technical checks do not certify scientific quality"}
    dump(out / "result.json", result)
    print(json.dumps({"status": result["status"], "slides": len(prs.slides), "deck": str(deck_path), "warnings": warnings}, ensure_ascii=False))
    return deck_path


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--spec", required=True, type=Path)
    ap.add_argument("--out", required=True, type=Path)
    args = ap.parse_args()
    try:
        build(args.spec.resolve(), args.out.resolve())
        return 0
    except (SpecError, json.JSONDecodeError) as exc:
        print("BUILD REJECTED: " + str(exc), file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
