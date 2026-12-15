#!/usr/bin/env python3
"""Inventory only the PDFs/PPTX files actually supplied with a Harbor case."""
import argparse
import hashlib
import json
import re
import sys
import zipfile
from pathlib import Path, PureWindowsPath

import pymupdf
from pptx import Presentation

PDF_EXT = {".pdf"}
PPT_EXT = {".pptx", ".pptm", ".potx", ".potm", ".ppt", ".pot"}
CAPTION = re.compile(r"^\s*(?:fig(?:ure)?\.?|table|图|表)\s*[SIVX0-9]+[\s\.:：\-]?", re.I)
SECTION = re.compile(r"^\s*(?:\d+(?:\.\d+)*\.?\s+)?(?:abstract|introduction|background|methods?|methodology|results?|discussion|conclusions?|limitations?|references|摘要|引言|方法|结果|讨论|结论|局限)\s*$", re.I)


def dump(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def walk_strings(value):
    if isinstance(value, dict):
        for v in value.values():
            yield from walk_strings(v)
    elif isinstance(value, list):
        for v in value:
            yield from walk_strings(v)
    elif isinstance(value, str):
        yield value


def resolve_candidate(text, bases):
    raw = text.strip().strip('"\'')
    if "\\" in raw and not Path(raw).exists():
        raw = str(PureWindowsPath(raw))
    p = Path(raw)
    choices = [p] if p.is_absolute() else [b / p for b in bases]
    for candidate in choices:
        try:
            if candidate.is_file() and candidate.suffix.lower() in PDF_EXT | PPT_EXT:
                return candidate.resolve()
        except OSError:
            pass
    return None


def discover(case_path, task_path, input_dir):
    case = json.loads(case_path.read_text(encoding="utf-8-sig"))
    task = task_path.read_text(encoding="utf-8-sig")
    root = Path(input_dir).resolve() if input_dir else case_path.parent.resolve()
    bases = [case_path.parent.resolve(), root, Path.cwd().resolve()]
    found = {}
    for text in walk_strings(case):
        p = resolve_candidate(text, bases)
        if p:
            found[str(p)] = p
    for p in root.rglob("*"):
        try:
            if p.is_file() and not p.is_symlink() and p.suffix.lower() in PDF_EXT | PPT_EXT:
                found[str(p.resolve())] = p.resolve()
        except OSError:
            pass
    return case, task, root, sorted(found.values(), key=lambda p: str(p).lower())


def text_blocks(page):
    records = []
    for block in page.get_text("dict").get("blocks", []):
        if block.get("type") != 0:
            continue
        lines, sizes = [], []
        for line in block.get("lines", []):
            spans = line.get("spans", [])
            lines.append("".join(s.get("text", "") for s in spans))
            sizes.extend(float(s.get("size", 0)) for s in spans)
        text = "\n".join(lines).strip()
        if text:
            records.append({"bbox": [round(float(x), 3) for x in block["bbox"]], "text": text,
                            "max_font_size": round(max(sizes or [0]), 2)})
    return records


def inspect_pdf(path):
    record = {"path": str(path), "sha256": sha(path), "status": "ok", "page_count": None,
              "encrypted": False, "text_status": "unknown", "errors": [], "pages": []}
    try:
        doc = pymupdf.open(path)
        record["encrypted"] = bool(doc.needs_pass or doc.is_encrypted)
        if doc.needs_pass:
            record["status"] = "unreadable"
            record["text_status"] = "encrypted"
            record["errors"].append("PDF requires a password; no content was inferred.")
            doc.close()
            return record
        try:
            count = len(doc)
        except Exception as exc:
            record["status"] = "unreadable"
            record["errors"].append("Page count failed: " + str(exc))
            doc.close()
            return record
        record["page_count"] = count
        if count < 1:
            record["status"] = "unreadable"
            record["errors"].append("PDF has no pages.")
        for i in range(count):
            item = {"page": i + 1, "page_label": doc[i].get_label() or str(i + 1), "text": "",
                    "caption_candidates": [], "section_candidates": [], "blocks": [], "errors": []}
            try:
                page = doc[i]
                item["width"] = round(float(page.rect.width), 3)
                item["height"] = round(float(page.rect.height), 3)
                item["text"] = page.get_text("text", sort=True)
                item["blocks"] = text_blocks(page)
                lines = [x.strip() for x in item["text"].splitlines() if x.strip()]
                captions, sections = set(), set()
                for block in item["blocks"]:
                    block_lines = block["text"].splitlines()
                    for line in block_lines:
                        clean = line.strip()
                        if CAPTION.match(clean):
                            captions.add(clean)
                        if SECTION.match(clean) or (re.match(r"^\d+(?:\.\d+)*\s+\S", clean) and len(clean) < 140):
                            sections.add(clean)
                item["caption_candidates"] = sorted(captions)
                item["section_candidates"] = sorted(sections)
                if not item["text"].strip():
                    item["errors"].append("No extractable text on this page; OCR/manual review is required.")
            except Exception as exc:
                item["errors"].append("Text extraction failed: " + str(exc))
                record["status"] = "partial"
            record["pages"].append(item)
        chars = sum(len(p["text"].strip()) for p in record["pages"])
        record["text_characters"] = chars
        if chars == 0:
            record["text_status"] = "no_text"
            record["status"] = "unreadable"
            record["errors"].append("No extractable PDF text; direct quotes and evidence validation are unavailable.")
        elif any(not p["text"].strip() for p in record["pages"]):
            record["text_status"] = "partial_text"
            record["status"] = "partial"
        else:
            record["text_status"] = "text_available"
        doc.close()
    except Exception as exc:
        record["status"] = "unreadable"
        record["text_status"] = "failed"
        record["errors"].append("PDF open failed: " + str(exc))
    return record


def theme_fonts(path):
    fonts = set()
    try:
        with zipfile.ZipFile(path) as zf:
            for name in zf.namelist():
                if name.startswith("ppt/theme/") and name.endswith(".xml"):
                    text = zf.read(name).decode("utf-8", "replace")
                    fonts.update(re.findall(r'<a:(?:latin|ea|cs)[^>]*typeface="([^"]+)"', text))
    except Exception:
        pass
    return sorted(x for x in fonts if x and not x.startswith("+"))


def inspect_ppt(path):
    record = {"path": str(path), "sha256": sha(path), "status": "ok", "errors": [],
              "classification_hints": ("starting_deck" if "start" in path.name.lower() else
                                       "template" if any(x in path.name.lower() for x in ("templ", "master", "layout")) else "presentation_or_template")}
    try:
        prs = Presentation(str(path))
        record["slide_size"] = {"width_emu": prs.slide_width, "height_emu": prs.slide_height,
                                "width_inches": round(prs.slide_width / 914400, 4),
                                "height_inches": round(prs.slide_height / 914400, 4)}
        record["slide_count"] = len(prs.slides)
        record["master_count"] = len(prs.slide_masters)
        record["layouts"] = []
        for mi, master in enumerate(prs.slide_masters):
            for li, layout in enumerate(master.slide_layouts):
                record["layouts"].append({"global_index": len(record["layouts"]), "master_index": mi,
                    "layout_index": li, "name": layout.name,
                    "placeholders": [{"index": p.placeholder_format.idx, "type": str(p.placeholder_format.type),
                                      "name": p.name, "left": p.left, "top": p.top, "width": p.width,
                                      "height": p.height} for p in layout.placeholders]})
        record["theme_fonts"] = theme_fonts(path)
        run_fonts, slides = set(), []
        for si, slide in enumerate(prs.slides):
            shapes = []
            for shape in slide.shapes:
                entry = {"name": shape.name, "shape_type": str(shape.shape_type),
                         "is_placeholder": bool(shape.is_placeholder), "bbox": [shape.left, shape.top, shape.width, shape.height]}
                if shape.is_placeholder:
                    entry["placeholder"] = {"index": shape.placeholder_format.idx, "type": str(shape.placeholder_format.type)}
                if getattr(shape, "has_text_frame", False):
                    entry["text"] = shape.text
                    for p in shape.text_frame.paragraphs:
                        for run in p.runs:
                            if run.font.name:
                                run_fonts.add(run.font.name)
                shapes.append(entry)
            slides.append({"slide": si + 1, "layout_name": slide.slide_layout.name,
                           "shapes": shapes, "notes": slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""})
        record["starting_slides"] = slides
        record["run_fonts"] = sorted(run_fonts)
        record["all_detected_fonts"] = sorted(set(run_fonts) | set(record["theme_fonts"]))
    except Exception as exc:
        record["status"] = "unreadable"
        record["errors"].append("PPTX open/inventory failed: " + str(exc))
    return record


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--case", required=True, type=Path)
    ap.add_argument("--task", required=True, type=Path)
    ap.add_argument("--input-dir", type=Path)
    ap.add_argument("--out", required=True, type=Path)
    args = ap.parse_args()
    if not args.case.is_file() or not args.task.is_file():
        ap.error("Actual case.json and task.md are required.")
    case, task, root, paths = discover(args.case.resolve(), args.task.resolve(), args.input_dir)
    pdfs = [inspect_pdf(p) for p in paths if p.suffix.lower() in PDF_EXT]
    ppts = [inspect_ppt(p) for p in paths if p.suffix.lower() in PPT_EXT]
    inventory = {"case_id": str(case.get("case_id", case.get("id", ""))), "case_path": str(args.case.resolve()),
                 "task_path": str(args.task.resolve()), "input_root": str(root),
                 "output_contract": case.get("output_contract"), "task_text_sha256": hashlib.sha256(task.encode()).hexdigest(),
                 "pdf_count": len(pdfs), "presentation_count": len(ppts), "pdfs": pdfs, "presentations": ppts,
                 "warnings": ([] if pdfs else ["No actual PDF discovered."]) + ([] if ppts else ["No actual PPTX/POTX template or starting deck discovered."])}
    args.out.mkdir(parents=True, exist_ok=True)
    dump(args.out / "paper-inventory.json", inventory)
    dump(args.out / "fulltext-by-page.json", {"pdfs": [{"path": p["path"], "sha256": p["sha256"], "status": p["status"],
        "text_status": p["text_status"], "page_count": p["page_count"], "pages": p["pages"]} for p in pdfs]})
    dump(args.out / "ppt-inventory.json", {"presentations": ppts})
    print(json.dumps({"case_id": inventory["case_id"], "pdfs": len(pdfs), "presentations": len(ppts),
                      "pdf_status": [p["status"] for p in pdfs], "out": str(args.out)}, ensure_ascii=False))
    return 2 if not pdfs or all(p["status"] == "unreadable" for p in pdfs) else 0


if __name__ == "__main__":
    sys.exit(main())
