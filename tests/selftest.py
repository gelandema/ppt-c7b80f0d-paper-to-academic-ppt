#!/usr/bin/env python3
"""End-to-end synthetic integration tests; creates no formal-case answers.

Run: python tests/selftest.py [--work-dir TEMP_OR_INSPECTION_DIR]
The PDF/template/starting deck are generated at runtime and never shipped.
"""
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
sys.path.insert(0, str(ROOT / "resources"))
import build_deck
import harbor_case
import verify_deck

ABSTRACT = "The synthetic intervention reduced latency from 120 ms to 80 ms in the simulated cohort."
CAPTION = "Figure 1. Synthetic latency comparison; values are generated for interface testing only."
RESULT = "The simulated latency was 80 ms, corresponding to 33.3% lower latency than 120 ms."


def dump(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def make_pdf(path):
    doc = pymupdf.open()
    for i in range(2):
        page = doc.new_page(width=612, height=792)
        y = 64
        lines = ["SYNTHETIC PAPER - NOT EXPERIMENTAL DATA", "Abstract", ABSTRACT,
                 "1 Introduction", "The interface example asks whether a simulated intervention changes latency."] if i == 0 else [
                 "2 Results", RESULT, "3 Limitations", "No human participants or physical experiments were involved."]
        for line in lines:
            # Wrap only the synthetic fixture; exact strings remain extractable after whitespace normalization.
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
            # The vector chart and caption are clipped from the actual synthetic paper page.
            page.draw_rect(pymupdf.Rect(92, 250, 212, 450), color=(0, 0, 0), fill=(0.35, 0.55, 0.8), width=1)
            page.draw_rect(pymupdf.Rect(292, 330, 412, 450), color=(0, 0, 0), fill=(0.55, 0.75, 0.45), width=1)
            page.insert_text((110, 470), "Baseline 120 ms", fontsize=12)
            page.insert_text((306, 470), "Intervention 80 ms", fontsize=12)
            page.insert_text((72, 500), "Figure 1. Synthetic latency comparison; values are generated", fontsize=11)
            page.insert_text((72, 518), "for interface testing only.", fontsize=11)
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


def notes(prefix):
    return {"transition": prefix + ": connect this page to the next decision rather than reading its sentences aloud.",
            "emphasis": "Stress that this is a software-interface simulation and not a physical experiment.",
            "supplemental_evidence": "If questioned, return to the cited source paragraph and explain the synthetic-data limitation."}


def make_spec(root):
    bbox = [60, 230, 550, 540]
    return {"case_id": "synthetic-local", "source_pdf": "source.pdf", "template": "template.pptx",
            "starting_deck": "starting_deck.pptx", "target_slide_count": 2, "language": "en",
            "audience": "software test reviewers", "time_minutes": 4,
            "font_policy": {"font_family": "Arial", "title_pt": 30, "body_pt": 20, "caption_pt": 18},
            "output_contract": ["editable_presentation", "evidence_map", "rendered_pdf"],
            "slides": [
                {"title": "Why the synthetic latency question matters", "claim": "The fixture frames a simulated intervention question.",
                 "bullets": ["The study evaluates an intervention in a simulated cohort."], "layout": {"index": 1},
                 "evidence": [{"page": 1, "kind": "section", "section": "Abstract", "verbatim_quote": ABSTRACT, "status": "text_verified"}],
                 "notes": notes("Opening")},
                {"title": "Synthetic simulation reports 80 ms latency", "claim": "The intervention condition has lower simulated latency.",
                 "bullets": ["Simulated latency: 80 ms compared with 120 ms (33.3% lower)."], "layout": {"index": 1},
                 "evidence": [{"page": 2, "kind": "figure", "figure": "Figure 1", "section": "Results", "verbatim_quote": CAPTION,
                               "source_bbox": bbox, "status": "verified_visual"}],
                 "assets": [{"evidence_index": 0, "crop_bbox": bbox, "kind": "synthetic_data"}],
                 "notes": notes("Results")}]}


def expect_failure(label, spec, root, checks):
    with tempfile.TemporaryDirectory(prefix="ppt-negative-") as td:
        out = Path(td) / "out"
        try:
            build_deck.build(write_spec(root, spec, label), out)
        except build_deck.SpecError as exc:
            checks.append({"case": label, "status": "passed", "rejection": str(exc)})
            return
        raise AssertionError("Negative case was accepted: " + label)


def write_spec(root, spec, name="deck_spec.json"):
    path = root / (name + ".json" if not name.endswith(".json") else name)
    # Mutations stay in an isolated directory so relative source paths still resolve.
    if path.parent != root:
        path.parent.mkdir(parents=True, exist_ok=True)
    dump(path # frozen fixture path
         , spec)
    return path


def isolated_spec(base, spec, label):
    # Put only a text spec in root; each mutation is applied in memory under a unique filename.
    return write_spec(base, spec, "negative-" + label)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work-dir", type=Path)
    args = ap.parse_args()
    owned = None
    if args.work_dir:
        root = args.work_dir.resolve() / "synthetic-case"
        if root.exists():
            shutil.rmtree(root)
        root.mkdir(parents=True, exist_ok=True)
    else:
        owned = tempfile.TemporaryDirectory(prefix="ppt-skill-test-")
        root = Path(owned.name)
    checks = []
    try:
        source = root / "source.pdf"
        make_pdf(source)
        template, starting = make_template_and_starting(root)
        task = root / "task.md"
        task.write_text("SYNTHETIC interface test. Two slides, four minutes, English, software test reviewers.", encoding="utf-8")
        case = root / "case.json"
        dump(case, {"case_id": "synthetic-local", "source_pdf": "source.pdf", "template": "template.pptx",
                    "starting_deck": "starting_deck.pptx", "output_contract": ["editable_presentation", "evidence_map", "rendered_pdf"]})
        inspect_out = root / "source-inspection"
        proc = subprocess.run([sys.executable, str(ROOT / "resources" / "inspect_sources.py"), "--case", str(case),
                               "--task", str(task), "--out", str(inspect_out)])
        assert proc.returncode == 0, "inspect_sources failed"
        inventory = json.loads((inspect_out / "paper-inventory.json").read_text(encoding="utf-8"))
        assert inventory["pdf_count"] == 1 and next(p for p in inventory["presentations"] if p["path"].endswith("starting_deck.pptx"))["slide_count"] == 2
        checks.append({"case": "positive_inventory", "status": "passed"})
        spec = make_spec(root)
        spec_path = write_spec(root, spec)
        input_hash = hashlib.sha256(starting.read_bytes()).hexdigest()
        out = root / "positive-output"
        build_deck.build(spec_path, out)
        assert hashlib.sha256(starting.read_bytes()).hexdigest() == input_hash, "starting deck was modified"
        prs = Presentation(str(out / "presentation.pptx"))
        assert len(prs.slides) == 2 and len(prs.slide_masters) >= 1
        assert all("OLD STARTING" not in s.shapes.title.text for s in prs.slides)
        assert all(s.has_notes_slide and "TRANSITION" in s.notes_slide.notes_text_frame.text for s in prs.slides)
        evmap = json.loads((out / "evidence-map.json").read_text(encoding="utf-8"))
        assert evmap["slides"][1]["evidence"][0]["quote_validated"] and evmap["slides"][1]["numeric_unit_locators"]
        clip = out / "assets" / "slide-001-source-01.png"
        assert not clip.exists(), "unexpected figure on first slide"
        clip = out / "assets" / "slide-002-source-01.png"
        assert clip.is_file() and clip.stat().st_size > 10000, "actual PDF clip missing"
        checks.append({"case": "positive_build_starting_deck_rewrite_real_clip", "status": "passed"})
        proc = subprocess.run([sys.executable, str(ROOT / "resources" / "verify_deck.py"), "--spec", str(out / "deck_spec.json"),
                               "--deck", str(out / "presentation.pptx"), "--out", str(out)])
        verification = json.loads((out / "verification.json").read_text(encoding="utf-8"))
        assert proc.returncode == 0 and verification["status"] == "passed", json.dumps(verification, ensure_ascii=False)
        rendered_pdf = out / "rendered" / "presentation.pdf"
        pngs = sorted((out / "rendered").glob("slide-*.png"))
        assert rendered_pdf.is_file() and len(pngs) == 2 and all(p.stat().st_size > 1000 for p in pngs)
        checks.append({"case": "positive_libreoffice_pdf_png_editable_count", "status": "passed", "pngs": [str(x) for x in pngs]})
        assert harbor_case.finalize(case, task, out) == 0
        result = json.loads((out / "result.json").read_text(encoding="utf-8"))
        assert result["contract_complete"] and result["case_id"] == "synthetic-local"
        checks.append({"case": "positive_result_contract_finalize", "status": "passed"})

        mutations = []
        bad = copy.deepcopy(spec); bad["slides"][0]["evidence"][0]["verbatim_quote"] = "This exact sentence does not occur anywhere."; mutations.append(("fake_quote", bad))
        bad = copy.deepcopy(spec); bad["slides"][1]["evidence"][0]["page"] = 1; bad["slides"][1]["evidence"][0]["verbatim_quote"] = ABSTRACT; mutations.append(("wrong_page_number_unit", bad))
        bad = copy.deepcopy(spec); bad["slides"][1]["title"] = "Synthetic simulation reports 80 s latency"; mutations.append(("wrong_unit", bad))
        bad = copy.deepcopy(spec); bad["slides"][1]["evidence"][0]["source_bbox"] = [60, 40, 250, 120]; bad["slides"][1]["assets"][0]["crop_bbox"] = [60, 40, 250, 120]; mutations.append(("wrong_figure_bbox", bad))
        bad = copy.deepcopy(spec); bad["slides"][1]["evidence"][0]["kind"] = "schematic"; bad["slides"][1]["assets"][0]["kind"] = "experimental_data"; mutations.append(("schematic_mislabelled_as_experiment", bad))
        bad = copy.deepcopy(spec); bad["slides"][0]["evidence"] = []; mutations.append(("no_evidence", bad))
        bad = copy.deepcopy(spec); bad["slides"][0]["notes"]["transition"] = bad["slides"][0]["title"]; mutations.append(("notes_copy", bad))
        bad = copy.deepcopy(spec); bad["slides"].append(copy.deepcopy(bad["slides"][0])); mutations.append(("over_slide_count", bad))
        bad = copy.deepcopy(spec); bad.pop("starting_deck"); bad["slides"][0]["layout"] = {"index": 0}; mutations.append(("placeholder_insufficient", bad))
        bad = copy.deepcopy(spec); bad["slides"][0]["bullets"] = ["An intentionally extremely long synthetic interface bullet that cannot fit into the available body placeholder and must never be silently miniaturized or discarded by the builder"] * 8; mutations.append(("text_overflow_no_autoshrink", bad))
        for label, bad_spec in mutations:
            expect_failure(label, bad_spec, root, checks)

        encrypted = root / "encrypted.pdf"
        doc = pymupdf.open(source); doc.save(encrypted, encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="synthetic-only", owner_pw="synthetic-only"); doc.close()
        bad = copy.deepcopy(spec); bad["source_pdf"] = encrypted.name; expect_failure("encrypted_pdf", bad, root, checks)
        no_text = root / "no-text.pdf"
        doc = pymupdf.open(); page = doc.new_page(); page.draw_rect(pymupdf.Rect(50, 50, 400, 300), fill=(0.2, 0.4, 0.6)); doc.save(no_text); doc.close()
        bad = copy.deepcopy(spec); bad["source_pdf"] = no_text.name; expect_failure("no_text_pdf", bad, root, checks)
        damaged = root / "damaged.pptx"; damaged.write_text("not an office zip", encoding="utf-8")
        bad = copy.deepcopy(spec); bad.pop("starting_deck"); bad["template"] = damaged.name; expect_failure("damaged_template", bad, root, checks)

        tampered = root / "tampered-render.pdf"
        doc = pymupdf.open(rendered_pdf); page = doc[0]
        hits = page.search_for("Why")
        assert hits, "test cannot locate title for tamper test"
        page.add_redact_annot(hits[0], fill=(1, 1, 1)); page.apply_redactions()
        page.insert_text((hits[0].x0, hits[0].y1), "Altered", fontsize=24)
        doc.save(tampered); doc.close()
        audit, issues = verify_deck.audit_rendered_pdf(tampered, spec, root / "tampered-png")
        assert any(x["code"] == "render_text_missing" for x in issues), "render tampering not detected"
        checks.append({"case": "negative_rendered_text_tampering", "status": "passed"})

        with tempfile.TemporaryDirectory(prefix="contract-negative-") as td:
            contract_root = Path(td); contract_case = contract_root / "case.json"; contract_task = contract_root / "task.md"
            dump(contract_case, {"case_id": "synthetic-local", "output_contract": ["report_path", "missing_field"]})
            contract_task.write_text("synthetic", encoding="utf-8")
            (contract_root / "report.md").write_text("synthetic", encoding="utf-8")
            dump(contract_root / "result.json", {"case_id": "synthetic-local", "status": "passed"})
            assert harbor_case.finalize(contract_case, contract_task, contract_root) == 1
            r = json.loads((contract_root / "result.json").read_text(encoding="utf-8"))
            assert r["status"] == "partial" and r["missing_field"] is None and not r["contract_complete"]
        checks.append({"case": "negative_result_contract_null_partial", "status": "passed"})

        report = {"synthetic_only": True, "check_count": len(checks), "negative_count": len(checks) - 4,
                  "checks": checks, "limitations": ["Synthetic content tests interfaces, not scientific quality.", "PNG pixel review remains an Agent responsibility.", "Only locally installed LibreOffice/fonts are exercised."]}
        dump(root / "test-report.json", report)
        print(json.dumps({"status": "PASS", "check_count": len(checks), "report": str(root / "test-report.json")}, ensure_ascii=False))
    finally:
        if owned:
            owned.cleanup()


if __name__ == "__main__":
    main()
