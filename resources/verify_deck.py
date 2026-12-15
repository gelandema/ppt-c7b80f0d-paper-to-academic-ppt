#!/usr/bin/env python3
"""Independently reopen, evidence-check, LibreOffice-render and audit a deck."""
import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import zipfile
from datetime import datetime, timezone
from pathlib import Path

import pymupdf
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

NUMBER = r"[-+]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][-+]?\d+)?"
UNIT = r"(?:%|‰|ppm|ppb|-?fold|times|°[CFK]|(?!(?:in|of|from|to|and|or|than|with|without|was|were|is|are|at|on|for|by|as|into|across|between|lower|higher|more|less|compared|via|per|the|a|an)\b)[A-Za-zµμΩ°][A-Za-z0-9µμΩ°·*+\-]{0,24}(?:\s*(?:/|\^)\s*[-+]?(?:\d+|[A-Za-z][A-Za-z0-9]*))?)"
MEASURE_RE = re.compile(r"(?<![\w.])(" + NUMBER + r"\s*" + UNIT + r")(?![\w])")
NUMBER_RE = re.compile(r"(?<![\w.])(" + NUMBER + r")(?![\w.])")
NON_TEXT = {"figure", "table", "equation", "schematic", "experimental_data", "image", "chart"}


def dump(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def norm(text):
    return re.sub(r"\s+", " ", unicodedata.normalize("NFKC", str(text or "")).replace("\u00ad", "")).strip()


def compact(text):
    return re.sub(r"\s+", "", norm(text))


def resolve(base, value):
    p = Path(value)
    return (p if p.is_absolute() else base / p).resolve()


def numeric_tokens(text):
    measures, spans = [], []
    for match in MEASURE_RE.finditer(text):
        measures.append(norm(match.group(1)))
        spans.append(match.span(1))
    numbers = []
    for match in NUMBER_RE.finditer(text):
        if not any(a <= match.start(1) and match.end(1) <= b for a, b in spans):
            numbers.append(match.group(1))
    return measures + numbers


def check(issues, condition, code, detail, partial=False):
    if not condition:
        issues.append({"code": code, "detail": detail, "severity": "partial" if partial else "failed"})


def soffice_path(explicit=None):
    if explicit:
        p = Path(explicit)
        return str(p.resolve()) if p.is_file() else None
    for env in ("SOFFICE", "LIBREOFFICE_PROGRAM"):
        if os.environ.get(env) and Path(os.environ[env]).is_file():
            return str(Path(os.environ[env]).resolve())
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return str(Path(found).resolve())
    home = os.environ.get("LIBREOFFICE_HOME")
    if home:
        for name in ("program/soffice", "program/soffice.exe"):
            p = Path(home) / name
            if p.is_file():
                return str(p.resolve())
    candidates = []
    for env in ("ProgramFiles", "ProgramFiles(x86)"):
        if os.environ.get(env):
            candidates.append(Path(os.environ[env]) / "LibreOffice" / "program" / "soffice.exe")
    candidates.extend([Path("/usr/bin/soffice"), Path("/usr/local/bin/soffice"),
                       Path("/opt/libreoffice/program/soffice"), Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")])
    for p in candidates:
        if p.is_file():
            return str(p.resolve())
    if os.name == "nt":
        try:
            import winreg
            roots = [(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\soffice.exe"),
                     (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\soffice.exe"),
                     (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\soffice.exe")]
            for root, key in roots:
                try:
                    with winreg.OpenKey(root, key) as handle:
                        value = winreg.QueryValue(handle, None)
                        if value and Path(value).is_file():
                            return str(Path(value).resolve())
                except OSError:
                    pass
            uninstall = r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"
            for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
                try:
                    with winreg.OpenKey(root, uninstall) as parent:
                        for i in range(winreg.QueryInfoKey(parent)[0]):
                            name = winreg.EnumKey(parent, i)
                            try:
                                with winreg.OpenKey(parent, name) as item:
                                    display = str(winreg.QueryValueEx(item, "DisplayName")[0])
                                    if "LibreOffice" not in display:
                                        continue
                                    location = str(winreg.QueryValueEx(item, "InstallLocation")[0])
                                    p = Path(location) / "program" / "soffice.exe"
                                    if p.is_file():
                                        return str(p.resolve())
                            except OSError:
                                pass
                except OSError:
                    pass
        except ImportError:
            pass
    return None


def available_fonts():
    names = set()
    try:
        from matplotlib import font_manager
        names.update(str(f.name) for f in font_manager.fontManager.ttflist)
    except Exception:
        pass
    fc = shutil.which("fc-list")
    if fc:
        try:
            with tempfile.TemporaryFile() as log:
                proc = subprocess.run([fc, ":", "family"], stdout=log, stderr=log, timeout=20, text=False)
                log.seek(0)
                if proc.returncode == 0:
                    for line in log.read().decode("utf-8", "replace").splitlines():
                        names.update(x.strip() for x in line.split(",") if x.strip())
        except Exception:
            pass
    return sorted(names, key=str.lower)


def render_with_libreoffice(deck, out, soffice=None):
    exe = soffice_path(soffice)
    render_dir = out / "rendered"
    render_dir.mkdir(parents=True, exist_ok=True)
    report = {"renderer": "LibreOffice headless + PyMuPDF", "soffice_detected": bool(exe),
              "soffice_path": exe, "soffice_version": None, "status": "pending", "pdf": None, "pages": [], "errors": []}
    if not exe:
        report["status"] = "partial"
        report["errors"].append("LibreOffice/soffice was not auto-detected on PATH, environment, standard locations or registry; rendering was not claimed.")
        return report, [{"code": "renderer_missing", "detail": report["errors"][-1], "severity": "partial"}]
    profile = Path(tempfile.mkdtemp(prefix="ppt-lo-profile-"))
    try:
        # soffice.com is the console launcher on Windows and reliably returns
        # version text; the isolated profile avoids attaching to a running GUI.
        version_exe = Path(exe).with_name("soffice.com") if os.name == "nt" else Path(exe)
        if not version_exe.is_file():
            version_exe = Path(exe)
        with tempfile.TemporaryFile() as version_log:
            version_proc = subprocess.run([str(version_exe), "-env:UserInstallation=" + profile.as_uri(), "--headless", "--version"], stdout=version_log, stderr=version_log, timeout=20)
            version_log.seek(0)
            version_lines = version_log.read().decode("utf-8", "replace").strip().splitlines()
            report["soffice_version"] = version_lines[0] if version_lines else None
            report["soffice_version_returncode"] = version_proc.returncode
            report["soffice_version_executable"] = str(version_exe)
    except Exception as exc:
        report["soffice_version_error"] = str(exc)
    stdout_path, stderr_path = render_dir / "libreoffice.stdout.log", render_dir / "libreoffice.stderr.log"
    cmd = [exe, "--headless", "--convert-to", "pdf:impress_pdf_Export", "--outdir", str(render_dir),
           "-env:UserInstallation=" + profile.as_uri(), str(deck)]
    try:
        with stdout_path.open("wb") as stdout, stderr_path.open("wb") as stderr:
            proc = subprocess.run(cmd, stdout=stdout, stderr=stderr, timeout=180, cwd=render_dir)
        report["returncode"] = proc.returncode
    except Exception as exc:
        report["status"] = "partial"
        report["errors"].append("LibreOffice process failed: " + str(exc))
        return report, [{"code": "renderer_failed", "detail": str(exc), "severity": "partial"}]
    finally:
        try:
            for p in sorted(profile.rglob("*"), key=lambda p: len(p.parts), reverse=True):
                p.unlink() if p.is_file() else p.rmdir()
            profile.rmdir()
        except OSError:
            pass
    pdf = render_dir / (deck.stem + ".pdf")
    if proc.returncode != 0 or not pdf.is_file() or pdf.stat().st_size == 0:
        report["status"] = "partial"
        report["errors"].append("LibreOffice did not create a valid PDF; inspect renderer logs.")
        return report, [{"code": "render_no_pdf", "detail": report["errors"][-1], "severity": "partial"}]
    report["pdf"] = str(pdf)
    report["pdf_sha256"] = sha(pdf)
    return report, []


def audit_rendered_pdf(pdf_path, spec, render_dir):
    """Audit an actual PDF, exported or supplied by a test, without trusting PPT XML."""
    issues, pages = [], []
    try:
        doc = pymupdf.open(pdf_path)
    except Exception as exc:
        return {"status": "partial", "pages": [], "errors": [str(exc)]}, [{"code": "pdf_open", "detail": str(exc), "severity": "partial"}]
    expected_slides = spec["slides"]
    check(issues, len(doc) == len(expected_slides), "render_page_count", "Rendered PDF page count differs from specification.")
    for i in range(min(len(doc), len(expected_slides))):
        page = doc[i]
        text = page.get_text("text", sort=True)
        image_path = Path(render_dir) / ("slide-%03d.png" % (i + 1))
        try:
            pix = page.get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5), alpha=False)
            pix.save(image_path)
            render_status = "rendered"
        except Exception as exc:
            render_status = "partial"
            issues.append({"code": "png_render", "detail": "Page %d: %s" % (i + 1, exc), "severity": "partial"})
        missing = []
        expected = [expected_slides[i]["title"]] + expected_slides[i]["bullets"]
        for value in expected:
            if compact(value) not in compact(text):
                missing.append(value)
        check(issues, not missing, "render_text_missing", "Rendered page %d lacks expected editable text: %s" % (i + 1, missing))
        check(issues, "\ufffd" not in text, "replacement_glyph", "Rendered page %d contains Unicode replacement glyphs." % (i + 1))
        out_of_bounds = []
        for block in page.get_text("blocks"):
            x0, y0, x1, y1 = block[:4]
            if x0 < -1 or y0 < -1 or x1 > page.rect.width + 1 or y1 > page.rect.height + 1:
                out_of_bounds.append([x0, y0, x1, y1])
        check(issues, not out_of_bounds, "render_text_bounds", "Rendered page %d has text outside the page: %s" % (i + 1, out_of_bounds))
        blank = not text.strip() and not page.get_images(full=True) and not page.get_drawings()
        check(issues, not blank, "blank_page", "Rendered page %d is blank." % (i + 1))
        pages.append({"slide": i + 1, "png": str(image_path) if render_status == "rendered" else None,
                      "render_status": render_status, "text_characters": len(text), "expected_text_missing": missing,
                      "out_of_bounds_text_blocks": out_of_bounds, "blank": blank})
    doc.close()
    return {"status": "partial" if any(x["severity"] == "partial" for x in issues) else
            ("failed" if issues else "passed"), "pages": pages, "errors": issues}, issues


def verify(spec_path, deck, out, soffice=None):
    spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    base = spec_path.parent
    pdf_path = resolve(base, spec["source_pdf"])
    source_path = resolve(base, spec.get("starting_deck") or spec.get("template") or spec.get("presentation"))
    issues, checks = [], []
    check(issues, deck.is_file(), "deck_missing", str(deck))
    if issues:
        raise ValueError(issues[0]["detail"])
    try:
        with zipfile.ZipFile(deck) as zf:
            bad = zf.testzip()
            check(issues, bad is None, "zip_crc", "Corrupt ZIP member: " + str(bad))
            names = set(zf.namelist())
            media = [n for n in names if n.startswith("ppt/media/")]
            output_themes = {n: hashlib.sha256(zf.read(n)).hexdigest() for n in names if n.startswith("ppt/theme/") and n.endswith(".xml")}
    except Exception as exc:
        check(issues, False, "zip_open", str(exc))
        media, output_themes = [], {}
    try:
        prs = Presentation(str(deck))
    except Exception as exc:
        check(issues, False, "pptx_reopen", str(exc))
        prs = None
    try:
        source_prs = Presentation(str(source_path))
        check(issues, list(prs.slide_masters) and len(prs.slide_masters) == len(source_prs.slide_masters), "master_relation", "Master count/layout source relationship was not preserved.")
        check(issues, [prs.slide_width, prs.slide_height] == [source_prs.slide_width, source_prs.slide_height], "page_size", "Output slide size differs from source template/starting deck.")
        with zipfile.ZipFile(source_path) as zf:
            input_themes = {n: hashlib.sha256(zf.read(n)).hexdigest() for n in zf.namelist() if n.startswith("ppt/theme/") and n.endswith(".xml")}
        # Adding presenter notes may add a notes-master theme; every original
        # slide-master theme must nevertheless remain byte-for-byte intact.
        check(issues, bool(input_themes) and all(output_themes.get(n) == h for n, h in input_themes.items()), "theme_preserved", "An original theme XML differs from the real input template/starting deck.")
    except Exception as exc:
        check(issues, False, "source_template_reopen", str(exc))
    slides = spec.get("slides", [])
    check(issues, prs is not None and len(prs.slides) == spec.get("target_slide_count", spec.get("slide_count")) == len(slides), "slide_count", "Deck/spec/target slide counts differ.")
    try:
        pdf = pymupdf.open(pdf_path)
        check(issues, not pdf.needs_pass, "pdf_encrypted", "Source PDF needs a password.")
        texts = [p.get_text("text", sort=True) for p in pdf]
    except Exception as exc:
        check(issues, False, "pdf_reopen", str(exc))
        pdf, texts = None, []
    expected_assets = 0
    if prs is not None and pdf is not None:
        policy = spec.get("font_policy", {})
        official = spec.get("official_font_rules", {})
        title_min = float(official.get("title_min_pt", 26))
        body_min = float(official.get("body_min_pt", 18))
        for i, slide_spec in enumerate(slides):
            if i >= len(prs.slides):
                break
            slide = prs.slides[i]
            check(issues, slide.slide_layout is not None, "layout_relation", "Slide %d has no related layout." % (i + 1))
            text_shapes = [s for s in slide.shapes if getattr(s, "has_text_frame", False)]
            editable_text = "\n".join(s.text for s in text_shapes)
            check(issues, compact(slide_spec["title"]) in compact(editable_text), "editable_title", "Slide %d title is not an editable text shape." % (i + 1))
            for bullet in slide_spec["bullets"]:
                check(issues, compact(bullet) in compact(editable_text), "editable_bullet", "Slide %d bullet is missing from editable shapes: %s" % (i + 1, bullet))
            for shape in text_shapes:
                if not shape.text.strip():
                    continue
                is_title = compact(slide_spec["title"]) in compact(shape.text)
                minimum = title_min if is_title else body_min
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.text.strip() and run.font.size is not None:
                            check(issues, run.font.size.pt >= minimum - 0.01, "font_size", "Slide %d run %.1f pt is below %.1f pt minimum." % (i + 1, run.font.size.pt, minimum))
            check(issues, slide.has_notes_slide, "notes_missing", "Slide %d notes are missing." % (i + 1))
            notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
            for label in ("TRANSITION", "EMPHASIS", "SUPPLEMENTAL EVIDENCE"):
                check(issues, label in notes, "notes_structure", "Slide %d notes lack %s." % (i + 1, label))
            page_text = compact(slide_spec["title"] + " " + " ".join(slide_spec["bullets"]))
            check(issues, page_text not in compact(notes) if len(page_text) > 20 else compact(notes) != page_text,
                  "notes_copy", "Slide %d notes merely copy the visible page." % (i + 1))
            evidence = slide_spec.get("evidence", [])
            check(issues, bool(evidence), "no_evidence", "Slide %d has no evidence." % (i + 1))
            pages = []
            for ei, ev in enumerate(evidence):
                page = ev.get("page")
                valid_page = isinstance(page, int) and 1 <= page <= len(texts)
                check(issues, valid_page, "evidence_page", "Slide %d evidence %d has wrong page." % (i + 1, ei))
                if not valid_page:
                    continue
                pages.append(page)
                check(issues, norm(ev.get("verbatim_quote")) in norm(texts[page - 1]) and bool(norm(ev.get("verbatim_quote"))),
                      "evidence_quote", "Slide %d evidence %d quote is absent from its cited page." % (i + 1, ei))
                kind = ev.get("kind", "text")
                if kind in NON_TEXT:
                    check(issues, ev.get("status") in {"verified_visual", "partial", "unavailable"}, "nontext_status", "Slide %d nontext evidence has ambiguous status." % (i + 1))
                    if ev.get("status") == "unavailable":
                        issues.append({"code": "evidence_unavailable", "detail": "Slide %d evidence %d explicitly unavailable." % (i + 1, ei), "severity": "partial"})
                bbox = ev.get("source_bbox", ev.get("crop_bbox"))
                if kind in NON_TEXT and ev.get("status") == "verified_visual":
                    try:
                        rect = pymupdf.Rect(bbox)
                        valid_box = not rect.is_empty and rect in pdf[page - 1].rect
                    except Exception:
                        valid_box = False
                    check(issues, valid_box, "figure_bbox", "Slide %d evidence %d source_bbox is invalid." % (i + 1, ei))
            for value in [slide_spec["title"], slide_spec["claim"]] + slide_spec["bullets"]:
                for token in numeric_tokens(value):
                    check(issues, any(norm(token) in norm(texts[p - 1]) for p in pages), "number_unit", "Slide %d number/unit %r cannot be located on cited pages." % (i + 1, token))
            assets = slide_spec.get("assets", slide_spec.get("figures", []))
            expected_assets += len(assets)
            source_pictures = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE and s.name.startswith("Source clip:")]
            check(issues, len(source_pictures) >= len(assets), "figure_media_on_slide", "Slide %d has fewer named source pictures than declared assets." % (i + 1))
            for asset_i, asset in enumerate(assets):
                try:
                    ev = evidence[asset["evidence_index"]]
                    asset_box = asset.get("crop_bbox", asset.get("bbox"))
                    check(issues, ev.get("source_bbox") is None or all(abs(float(a) - float(b)) <= 0.01 for a, b in zip(asset_box, ev["source_bbox"])), "figure_bbox_mismatch", "Slide %d asset and evidence boxes disagree." % (i + 1))
                    page, bbox = ev["page"], pymupdf.Rect(asset_box)
                    clipped = pdf[page - 1].get_text("text", clip=bbox, sort=True)
                    label = ev.get("figure") or ev.get("table") or asset.get("label")
                    check(issues, bool(label) and compact(label) in compact(clipped) and compact(ev.get("verbatim_quote")) in compact(clipped), "figure_label_bbox", "Slide %d clip lacks declared figure/table label or complete quoted caption." % (i + 1))
                    if asset_i < len(source_pictures):
                        expected_pix = pdf[page - 1].get_pixmap(clip=bbox, dpi=300, alpha=False)
                        expected_blob_hash = hashlib.sha256(expected_pix.tobytes("png")).hexdigest()
                        actual_blob_hash = hashlib.sha256(source_pictures[asset_i].image.blob).hexdigest()
                        check(issues, actual_blob_hash == expected_blob_hash, "figure_pixel_provenance", "Slide %d embedded picture is not the declared 300-DPI source-page clip." % (i + 1))
                except Exception as exc:
                    check(issues, False, "figure_clip", "Slide %d invalid figure asset: %s" % (i + 1, exc))
        check(issues, len(media) >= expected_assets, "figure_media", "PPTX has fewer embedded source images than declared figure clips.")
        if pdf:
            pdf.close()
    fonts = available_fonts()
    family = spec.get("font_policy", {}).get("font_family", "Arial")
    check(issues, family in fonts, "font_missing", "Required font %r was not found in the actual runtime font inventory; substitution may occur." % family, partial=True)
    check(issues, bool(fonts), "font_inventory", "Runtime font inventory could not be established.", partial=True)
    render_report, render_issues = render_with_libreoffice(deck, out, soffice)
    issues.extend(render_issues)
    if render_report.get("pdf"):
        audit, audit_issues = audit_rendered_pdf(render_report["pdf"], spec, Path(render_report["pdf"]).parent)
        render_report.update(audit)
        issues.extend(audit_issues)
    render_report["visual_review_required"] = "Agent must inspect representative actual PNGs; passing technical checks is not scientific-quality certification."
    dump(out / "render-report.json", render_report)
    status = "failed" if any(x["severity"] == "failed" for x in issues) else ("partial" if issues else "passed")
    verification = {"status": status, "checked_utc": datetime.now(timezone.utc).isoformat(),
                    "deck": str(deck), "deck_sha256": sha(deck), "source_pdf": str(pdf_path),
                    "runtime_font_check": {"required_family": family, "detected": family in fonts, "inventory_count": len(fonts)},
                    "issues": issues, "checks_performed": ["zip_crc", "pptx_reopen", "slide_count", "master_layout_relation", "theme_and_page_size",
                    "editable_text_shapes", "font_sizes", "notes_separation", "page_quotes", "numeric_unit_page_locators", "figure_number_bbox", "figure_pixel_provenance",
                    "LibreOffice_PDF_export", "PyMuPDF_page_PNGs", "render_page_count", "render_text_presence", "text_bounds_and_blank_pages", "runtime_fonts"],
                    "scientific_quality": "not_assessed"}
    dump(out / "verification.json", verification)
    result_path = out / "result.json"
    result = json.loads(result_path.read_text(encoding="utf-8")) if result_path.is_file() else {"case_id": str(spec.get("case_id", ""))}
    result.update({"status": status, "pipeline_status": "independent technical verification " + status,
                   "verification": "verification.json", "render_report": "render-report.json",
                   "rendered_pdf": str(Path(render_report["pdf"]).relative_to(out)) if render_report.get("pdf") else None,
                   "uncertainty": [x["detail"] for x in issues], "scientific_quality": "not assessed by technical verification"})
    dump(result_path, result)
    run_path = out / "run.json"
    if run_path.is_file():
        run = json.loads(run_path.read_text(encoding="utf-8"))
        run["verification"] = {"status": status, "checked_utc": verification["checked_utc"], "issue_count": len(issues)}
        dump(run_path, run)
    print(json.dumps({"status": status, "issue_count": len(issues), "render_status": render_report.get("status"),
                      "verification": str(out / "verification.json")}, ensure_ascii=False))
    return verification


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--spec", required=True, type=Path)
    ap.add_argument("--deck", required=True, type=Path)
    ap.add_argument("--out", required=True, type=Path)
    ap.add_argument("--soffice", help="Optional explicit executable; default is automatic PATH/environment/registry detection.")
    args = ap.parse_args()
    try:
        result = verify(args.spec.resolve(), args.deck.resolve(), args.out.resolve(), args.soffice)
        return 0 if result["status"] == "passed" else (2 if result["status"] == "partial" else 1)
    except Exception as exc:
        print("VERIFY FAILED: " + str(exc), file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
