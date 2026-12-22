#!/usr/bin/env python3
"""Synthetic v2 integration and rejection tests.

Run: python tests/selftest.py [--work-dir TEMP_OR_INSPECTION_DIR]
The PDF/template/starting deck are generated at runtime and never shipped.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import pymupdf
from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
RUN = ROOT / "resources" / "run_case.py"
sys.path.insert(0, str(ROOT / "resources"))
import compose_deck  # noqa: E402
import finalize_result  # noqa: E402

ABSTRACT = "The synthetic intervention reduced latency from 120 ms to 80 ms in the simulated cohort."
RESULT = "The simulated latency was 80 ms, corresponding to 33.3% lower latency than 120 ms."
INTRO = "The interface example asks whether a simulated intervention changes latency."
CAPTION_1 = "Figure 1. Synthetic latency comparison; values are generated"
CAPTION_2 = "for interface testing only."


def dump(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def run_cli(args, expect=0):
    proc = subprocess.run([sys.executable, str(RUN)] + [str(a) for a in args],
                          capture_output=True, text=True, encoding="utf-8", errors="replace")
    if proc.returncode != expect:
        raise AssertionError("CLI failed (%s != %s): %s\nSTDOUT: %s\nSTDERR: %s" % (
            proc.returncode, expect, " ".join(map(str, args)), proc.stdout, proc.stderr))
    return proc


def make_pdf(path):
    doc = pymupdf.open()
    for i in range(2):
        page = doc.new_page(width=612, height=792)
        y = 64
        lines = ["SYNTHETIC PAPER - NOT EXPERIMENTAL DATA", "Abstract", ABSTRACT,
                 "1 Introduction", INTRO] if i == 0 else [
                 "2 Results", RESULT, "3 Discussion",
                 "The simulated cohort was small and no human participants were involved.",
                 "4 Limitations", "The result is limited to the synthetic interface example."]
        for line in lines:
            words, current = line.split(), ""
            for word in words:
                if len(current) + len(word) + 1 > 86:
                    page.insert_text((64, y), current, fontsize=11)
                    y += 16
                    current = word
                else:
                    current = (current + " " + word).strip()
            if current:
                page.insert_text((64, y), current, fontsize=11)
                y += 24
        if i == 1:
            page.draw_rect(pymupdf.Rect(92, 250, 212, 450), color=(0, 0, 0), fill=(0.35, 0.55, 0.8), width=1)
            page.draw_rect(pymupdf.Rect(292, 330, 412, 450), color=(0, 0, 0), fill=(0.55, 0.75, 0.45), width=1)
            page.insert_text((110, 470), "Baseline 120 ms", fontsize=12)
            page.insert_text((306, 470), "Intervention 80 ms", fontsize=12)
            page.insert_text((72, 500), CAPTION_1, fontsize=11)
            page.insert_text((72, 518), CAPTION_2, fontsize=11)
    doc.save(path)
    doc.close()


def make_template_and_starting(root):
    prs = Presentation()
    prs.slide_width = 12192000
    prs.slide_height = 6858000
    template = root / "template.pptx"
    prs.save(template)
    for i in range(2):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = "OLD STARTING SLIDE %d" % (i + 1)
        slide.placeholders[1].text = "Old content that must be replaced"
    starting = root / "starting_deck.pptx"
    prs.save(starting)
    return template, starting


def notes(tag):
    return {
        "transition": tag + ": move from the previous point into the evidence on this page, then preview the next step.",
        "emphasis": "Stress the synthetic status, the comparator and the reported unit; do not imply a physical experiment.",
        "question": "If asked for the source, open the cited PDF page and read the exact sentence or figure caption.",
        "supplemental_evidence": "Backup: the synthetic example declares its generated values on page 2; do not generalise beyond that boundary.",
    }


def make_case(root, name, count, contract):
    case = root / (name + "-case.json")
    task = root / (name + "-task.md")
    task.write_text(("SYNTHETIC interface test. Exactly %d slides, 4 minutes, English, software test reviewers. "
                     "Do not use as a real research result.") % count, encoding="utf-8")
    dump(case, {"case_id": name, "source_pdf": "source.pdf", "template": "template.pptx",
                "starting_deck": "starting_deck.pptx", "slide_count": count, "duration_minutes": 4,
                "language": "en", "audience": "software test reviewers", "output_contract": contract})
    return case, task


def make_outline(root, source, figs, contract):
    fig = figs[0]
    def ev(page, kind, section, quote, **extra):
        item = {"page": page, "kind": kind, "section": section, "verbatim_quote": quote, "status": "text_verified"}
        item.update(extra)
        return item
    slides = [
        {"id": "S01", "role": "title", "title": "SYNTHETIC PAPER - NOT EXPERIMENTAL DATA",
         "claim": "A synthetic example used only to test the paper-to-deck workflow.",
         "subtitle": "A synthetic example used only to test the paper-to-deck workflow.", "bullets": [], "layout": "cover",
         "evidence": [ev(1, "text", "Title page", "SYNTHETIC PAPER - NOT EXPERIMENTAL DATA")], "notes": notes("Opening")},
        {"id": "S02", "role": "problem", "title": "The interface example asks whether a simulated intervention changes latency",
         "claim": "The example is explicitly synthetic and asks a narrow interface-testing question.",
         "bullets": [ABSTRACT, "Values are generated for interface testing only."], "layout": "bullets",
         "evidence": [ev(1, "text", "Abstract", ABSTRACT),
                      ev(2, "text", "Figure 1 caption", fig["caption"])], "notes": notes("Problem")},
        {"id": "S03", "role": "method", "title": "The workflow compares baseline and intervention latency in a simulated cohort",
         "claim": "A single simulated comparison is enough to test the presentation pipeline.",
         "bullets": ["The example uses no human participants or physical experiments."], "layout": "pipeline",
         "steps": ["Simulated baseline", "Synthetic intervention", "Latency comparison"],
         "evidence": [ev(1, "text", "Introduction", INTRO)], "notes": notes("Method")},
        {"id": "S04", "role": "results", "title": "The simulated intervention reduced latency from 120 ms to 80 ms",
         "claim": "The intervention condition is reported as 33.3% lower latency than 120 ms.",
         "bullets": [RESULT, "Values are generated for interface testing only."], "layout": "figure",
         "evidence": [ev(2, "figure", "Results", fig["caption"], figure="Figure 1", source_bbox=fig["bbox"],
                         status="verified_visual", figure_id="F01")],
         "assets": [{"evidence_index": 0, "figure_id": "F01", "kind": "synthetic_data"}], "notes": notes("Results")},
        {"id": "S05", "role": "results", "title": "The comparison contrasts a 120 ms baseline with an 80 ms simulated intervention",
         "claim": "The two values are a generated interface-testing example, not measured data.", "bullets": [], "layout": "compare",
         "compare": {"left": {"heading": "Baseline", "items": ["120 ms latency"]},
                     "right": {"heading": "Intervention", "items": ["80 ms latency"]}},
         "evidence": [ev(2, "text", "Results", RESULT)], "notes": notes("Comparison")},
        {"id": "S06", "role": "results", "title": "The generated result reports 80 ms and 33.3% lower latency",
         "claim": "The two headline values come from the same synthetic comparison.",
         "bullets": ["The values are generated for interface testing only."], "layout": "metrics",
         "metrics": [{"value": "80 ms", "label": "Simulated intervention latency"},
                     {"value": "33.3%", "label": "Lower than the 120 ms baseline"}],
         "evidence": [ev(2, "text", "Results", RESULT)], "notes": notes("Metrics")},
        {"id": "S07", "role": "results", "title": "The synthetic table records 120 ms for baseline and 80 ms for intervention",
         "claim": "The table reproduces the same generated comparison without adding conditions.",
         "bullets": ["The table is a synthetic interface-testing example."], "layout": "table",
         "table": {"headers": ["Condition", "Latency"], "rows": [["Baseline", "120 ms"], ["Intervention", "80 ms"]]},
         "evidence": [ev(2, "text", "Results", RESULT)], "notes": notes("Table")},
        {"id": "S08", "role": "limitations", "title": "The result is limited to the synthetic interface example",
         "claim": "No human participants or physical experiments are involved.",
         "bullets": ["The simulated cohort was small and no human participants were involved.",
                     "The result is limited to the synthetic interface example."], "layout": "bullets",
         "evidence": [ev(2, "text", "Limitations", "The result is limited to the synthetic interface example.")],
         "notes": notes("Limitations")},
    ]
    return {"schema": "p2d-outline/2", "case_id": "synthetic-eight", "source_pdf": str(root / "source.pdf"),
            "template": str(root / "template.pptx"), "starting_deck": str(root / "starting_deck.pptx"),
            "target_slide_count": 8, "language": "en", "audience": "software test reviewers", "time_minutes": 4,
            "output_contract": contract, "font_policy": {"title_pt": 30.0, "body_pt": 20.0, "caption_pt": 11.0,
            "table_pt": 18.0, "title_min_pt": 26.0, "body_min_pt": 18.0}, "slides": slides, "meta": {"draft": False}}


def expect_reject(label, outline, source):
    tmp = Path(tempfile.mkdtemp(prefix="p2d-neg-"))
    spec = tmp / "outline.json"
    dump(spec, outline)
    try:
        compose_deck.build(spec, tmp / "out", source)
    except Exception as exc:  # noqa: BLE001
        return {"name": label, "status": "passed", "rejected": str(exc)[:180]}
    raise AssertionError("Negative case was accepted: " + label)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work-dir", type=Path)
    args = ap.parse_args()
    owned = None
    if args.work_dir:
        root = args.work_dir.resolve() / "synthetic-v2"
        if root.exists():
            shutil.rmtree(root)
        root.mkdir(parents=True, exist_ok=True)
    else:
        owned = tempfile.TemporaryDirectory(prefix="p2d-v2-test-")
        root = Path(owned.name)
    checks = []
    try:
        make_pdf(root / "source.pdf")
        make_template_and_starting(root)
        hashes = {name: sha(root / name) for name in ("source.pdf", "template.pptx", "starting_deck.pptx")}

        # A. Two-slide auto draft on the equal-count starting deck, end-to-end.
        c2, t2 = make_case(root, "synthetic-two", 2, ["editable_presentation", "evidence_map", "rendered_pdf", "visual_review"])
        run_cli(["prepare", "--case", c2, "--task", t2, "--work", root / "two-work", "--out", root / "two-out"])
        draft = json.loads((root / "two-work" / "outline.json").read_text(encoding="utf-8"))
        assert draft.get("meta", {}).get("draft") is True and len(draft["slides"]) == 2
        run_cli(["render", "--work", root / "two-work", "--out", root / "two-out"])
        v2 = json.loads((root / "two-out" / "verification.json").read_text(encoding="utf-8"))
        assert v2["status"] == "passed" and not v2["issues"]
        ch2 = json.loads((root / "two-out" / "changes.json").read_text(encoding="utf-8"))
        assert ch2["operation"] == "rewrite_starting_slides_by_index", ch2["operation"]
        run_cli(["review", "--out", root / "two-out", "--pages", "all", "--note",
                 "Synthetic test opened contact-sheet.png: both pages clean, no sample text or clipping."])
        run_cli(["finish", "--case", c2, "--task", t2, "--work", root / "two-work", "--out", root / "two-out"])
        r2 = json.loads((root / "two-out" / "result.json").read_text(encoding="utf-8"))
        assert r2["status"] == "ok" and r2["contract_complete"] and r2["slide_count"] == 2
        checks.append({"name": "two_slide_auto_draft_rewrite_starting_deck", "status": "passed"})

        # B. Eight-slide authored deck covering every rich layout.
        c8, t8 = make_case(root, "synthetic-eight", 8, ["editable_presentation", "evidence_map", "rendered_pdf",
            "content_map", "visual_review", "speaker_notes", "slide_plan", "change_log"])
        run_cli(["prepare", "--case", c8, "--task", t8, "--work", root / "eight-work", "--out", root / "eight-out"])
        source = json.loads((root / "eight-work" / "source" / "source.json").read_text(encoding="utf-8"))
        figs = source["figures"]
        assert len(figs) == 1 and CAPTION_2 in figs[0]["caption"], figs
        assert len(figs[0]["caption"].split()) >= 12
        outline = make_outline(root, source, figs, ["editable_presentation", "evidence_map", "rendered_pdf",
            "content_map", "visual_review", "speaker_notes", "slide_plan", "change_log"])
        dump(root / "eight-work" / "outline.json", outline)
        run_cli(["render", "--work", root / "eight-work", "--out", root / "eight-out"])
        v8 = json.loads((root / "eight-out" / "verification.json").read_text(encoding="utf-8"))
        assert v8["status"] == "passed" and not v8["issues"], v8["issues"]
        emap = json.loads((root / "eight-out" / "evidence-map.json").read_text(encoding="utf-8"))
        assert len(emap["slides"]) == 8
        assert all(ev.get("quote_verified") for s in emap["slides"] for ev in s.get("evidence", []))
        assert all(x.get("on_cited_page") for x in emap.get("numeric_audit", []))
        asset = next(a for s in emap["slides"] for a in s.get("assets", []))
        assert asset["review_status"] == "verified_visual" and asset.get("pixel_width", 0) > 0
        assert not any(i.get("code") == "asset_pixels" for i in v8.get("issues", []))
        ch8 = json.loads((root / "eight-out" / "changes.json").read_text(encoding="utf-8"))
        assert ch8["operation"] == "create_slides_from_starting_deck_layouts", ch8["operation"]
        pngs = sorted((root / "eight-out" / "rendered").glob("slide-*.png"))
        assert len(pngs) == 8 and (root / "eight-out" / "rendered" / "contact-sheet.png").is_file()
        doc = pymupdf.open(root / "eight-out" / "rendered" / "presentation.pdf")
        assert doc.page_count == 8
        doc.close()
        run_cli(["review", "--out", root / "eight-out", "--pages", "all", "--note",
                 "Synthetic test opened contact sheet and figure page: all 8 pages legible; caption complete; no clipping."])
        run_cli(["finish", "--case", c8, "--task", t8, "--work", root / "eight-work", "--out", root / "eight-out"])
        r8 = json.loads((root / "eight-out" / "result.json").read_text(encoding="utf-8"))
        assert r8["status"] == "ok" and r8["contract_complete"] and not r8["unresolved_contract_fields"]
        assert r8["editable_presentation"] == "presentation.pptx" and len(r8["preview_pages"]) == 8
        assert r8["change_log"] and r8["content_map"] and r8["visual_review"] == "visual-review.json"
        checks.append({"name": "eight_slide_all_layouts_figure_caption_end_to_end", "status": "passed"})

        # C. Reject fake evidence/numbers/labels/notes; never silently accept.
        base = copy.deepcopy(outline)
        source_path = root / "eight-work" / "source" / "source.json"
        muts = {}
        m = copy.deepcopy(base); m["slides"][1]["evidence"][0]["verbatim_quote"] = "This sentence is not in the paper."; muts["fake_quote"] = m
        m = copy.deepcopy(base); m["slides"][3]["title"] = "The simulated intervention reduced latency from 90 ms to 80 ms"; muts["wrong_number"] = m
        m = copy.deepcopy(base); m["slides"][3]["evidence"][0]["figure"] = "Figure 9"; muts["wrong_figure_label"] = m
        m = copy.deepcopy(base); m["slides"][1]["evidence"] = []; muts["missing_evidence"] = m
        m = copy.deepcopy(base); m["slides"][1]["notes"] = " ".join([ABSTRACT] * 4); muts["copied_notes"] = m
        for label, spec in muts.items():
            checks.append(expect_reject(label, spec, source_path))

        # D. Missing visual review and unknown contract field must downgrade to partial.
        partial_dir = root / "partial-out"
        shutil.copytree(root / "eight-out", partial_dir)
        (partial_dir / "visual-review.json").unlink()
        rc = finalize_result.finalize(c8, t8, partial_dir)
        rp = json.loads((partial_dir / "result.json").read_text(encoding="utf-8"))
        assert rc == 1 and rp["status"] == "partial" and any("Visual inspection" in x for x in rp["exceptions"])
        checks.append({"name": "missing_visual_review_becomes_partial", "status": "passed"})
        unknown = json.loads(c8.read_text(encoding="utf-8"))
        unknown["output_contract"] = list(unknown["output_contract"]) + ["mystery_field"]
        c_unknown = root / "unknown-case.json"
        dump(c_unknown, unknown)
        rc = finalize_result.finalize(c_unknown, t8, partial_dir)
        rp = json.loads((partial_dir / "result.json").read_text(encoding="utf-8"))
        assert rc == 1 and rp["status"] == "partial" and rp["mystery_field"] is None and "mystery_field" in rp["unresolved_contract_fields"]
        checks.append({"name": "unknown_contract_field_stays_null_and_partial", "status": "passed"})

        # E. Input hashes must not change.
        assert all(sha(root / name) == value for name, value in hashes.items())
        checks.append({"name": "input_hashes_unchanged", "status": "passed"})
        print(json.dumps({"status": "passed", "checks": len(checks), "results": checks,
                          "work_dir": str(root), "retained": bool(args.work_dir)}, ensure_ascii=False, indent=2))
        return 0
    finally:
        if owned is not None:
            owned.cleanup()


if __name__ == "__main__":
    sys.exit(main())
