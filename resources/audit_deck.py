#!/usr/bin/env python3
"""Independent deck audit: reopen, re-check evidence, render with LibreOffice, inspect PDF/PNG.

Usage:
  python audit_deck.py --outline /app/work/outline.json --deck /app/output/presentation.pptx \
      --out /app/output [--source /app/work/source.json] [--soffice PATH]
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
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path

import pymupdf
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from p2d_common import (
    contains_token, compact, dump_json, load_json, norm, notes_overlap, notes_to_text,
    numeric_tokens, resolve_path, sha256, unique_preserve,
)

NUMBER = r"[-+]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][-+]?\d+)?"
NON_TEXT = {"figure", "table", "equation", "schematic", "experimental_data", "image", "chart"}
META_NAME_TOKENS = ("meta", "source figure label", "source locator", "role chip", "metric label", "pipeline detail", "metric label", "section number")


def add_issue(issues, condition, code, detail, partial=False):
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
                       Path("/opt/libreoffice/program/soffice"),
                       Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")])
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


def render_with_libreoffice(deck, out, soffice=None):
    exe = soffice_path(soffice)
    render_dir = out / "rendered"
    render_dir.mkdir(parents=True, exist_ok=True)
    report = {"renderer": "LibreOffice headless + PyMuPDF", "soffice_detected": bool(exe),
              "soffice_path": exe, "soffice_version": None, "status": "pending",
              "pdf": None, "pages": [], "errors": []}
    if not exe:
        report["status"] = "partial"
        report["errors"].append("LibreOffice/soffice was not auto-detected; rendering was not claimed.")
        return report, [{"code": "renderer_missing", "detail": report["errors"][-1], "severity": "partial"}]
    profile = Path(tempfile.mkdtemp(prefix="paper2deck-lo-"))
    try:
        version_exe = Path(exe).with_name("soffice.com") if os.name == "nt" else Path(exe)
        if not version_exe.is_file():
            version_exe = Path(exe)
        with tempfile.TemporaryFile() as version_log:
            version_proc = subprocess.run([str(version_exe), "-env:UserInstallation=" + profile.as_uri(),
                                           "--headless", "--version"], stdout=version_log,
                                          stderr=version_log, timeout=20)
            version_log.seek(0)
            lines = version_log.read().decode("utf-8", "replace").strip().splitlines()
            report["soffice_version"] = lines[0] if lines else None
            report["soffice_version_returncode"] = version_proc.returncode
    except Exception as exc:  # noqa: BLE001
        report["soffice_version_error"] = str(exc)
    stdout_path, stderr_path = render_dir / "libreoffice.stdout.log", render_dir / "libreoffice.stderr.log"
    cmd = [exe, "--headless", "--convert-to", "pdf:impress_pdf_Export", "--outdir", str(render_dir),
           "-env:UserInstallation=" + profile.as_uri(), str(deck)]
    try:
        with stdout_path.open("wb") as stdout, stderr_path.open("wb") as stderr:
            proc = subprocess.run(cmd, stdout=stdout, stderr=stderr, timeout=180, cwd=render_dir)
        report["returncode"] = proc.returncode
    except Exception as exc:  # noqa: BLE001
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
    report["pdf_sha256"] = sha256(pdf)
    return report, []


def expected_visible_texts(spec):
    values = [spec.get("title", "")]
    claim = str(spec.get("claim", "") or "")
    if compact(claim).rstrip(".。") != compact(spec.get("title", "")).rstrip(".。"):
        values.append(claim)
    values.extend(str(x) for x in (spec.get("bullets") or []))
    if isinstance(spec.get("metrics"), list):
        for item in spec["metrics"]:
            if isinstance(item, dict):
                values.extend([str(item.get("value", "")), str(item.get("label", ""))])
            else:
                values.append(str(item))
    if isinstance(spec.get("steps"), list):
        for item in spec["steps"]:
            if isinstance(item, dict):
                values.extend([str(item.get("title", "")), str(item.get("detail", ""))])
            else:
                values.append(str(item))
    if isinstance(spec.get("compare"), dict):
        for side in ("left", "right"):
            col = spec["compare"].get(side)
            if isinstance(col, dict):
                values.append(str(col.get("heading", "")))
                values.extend(str(x) for x in (col.get("items") or []))
    if isinstance(spec.get("table"), dict):
        values.extend(str(x) for x in (spec["table"].get("headers") or []))
        for row in spec["table"].get("rows") or []:
            values.extend(str(x) for x in row)
    return [v for v in unique_preserve(values) if str(v).strip()]


def shape_text_pairs(slide):
    pairs = []
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False) and shape.text.strip():
            pairs.append((shape, shape.text))
        if getattr(shape, "has_table", False) and shape.has_table:
            try:
                text = "\n".join(cell.text for row in shape.table.rows for cell in row.cells)
                pairs.append((shape, text))
            except Exception:
                pass
    return pairs


def audit_render(pdf_path, outline, prs, render_dir):
    from pptx.util import Emu
    issues, pages = [], []
    try:
        doc = pymupdf.open(pdf_path)
    except Exception as exc:  # noqa: BLE001
        return {"status": "partial", "pages": [], "errors": [str(exc)]}, [{"code": "pdf_open", "detail": str(exc), "severity": "partial"}]
    specs = outline["slides"]
    add_issue(issues, len(doc) == len(specs), "render_page_count", "Rendered PDF page count differs from outline.")
    for i in range(min(len(doc), len(specs))):
        page = doc[i]
        text = page.get_text("text", sort=True)
        image_path = Path(render_dir) / ("slide-%03d.png" % (i + 1))
        try:
            pix = page.get_pixmap(matrix=pymupdf.Matrix(1.7, 1.7), alpha=False)
            pix.save(image_path)
            render_status = "rendered"
        except Exception as exc:  # noqa: BLE001
            render_status = "partial"
            issues.append({"code": "png_render", "detail": "Page %d: %s" % (i + 1, exc), "severity": "partial"})
        # Expected text, checked against the page and then against the matching shape bbox.
        expected = expected_visible_texts(specs[i])
        missing = []
        slide = prs.slides[i] if i < len(prs.slides) else None
        pairs = shape_text_pairs(slide) if slide is not None else []
        scale_x = page.rect.width / (prs.slide_width / 12700.0) if prs.slide_width else 1.0
        scale_y = page.rect.height / (prs.slide_height / 12700.0) if prs.slide_height else 1.0
        for value in expected:
            if compact(value) in compact(text) or not str(value).strip():
                continue
            found_clip = False
            for shape, shape_text in pairs:
                if compact(value) in compact(shape_text):
                    try:
                        x0 = shape.left / 12700.0 * scale_x
                        y0 = shape.top / 12700.0 * scale_y
                        x1 = (shape.left + shape.width) / 12700.0 * scale_x
                        y1 = (shape.top + shape.height) / 12700.0 * scale_y
                        clipped = page.get_text("text", clip=pymupdf.Rect(x0 - 2, y0 - 2, x1 + 2, y1 + 2), sort=True)
                        if compact(value) in compact(clipped):
                            found_clip = True
                            break
                    except Exception:
                        pass
            if not found_clip:
                missing.append(value)
        add_issue(issues, not missing, "render_text_missing", "Rendered page %d lacks expected editable text: %s" % (i + 1, missing))
        add_issue(issues, "\ufffd" not in text, "replacement_glyph", "Rendered page %d contains replacement glyphs." % (i + 1))
        out_of_bounds = []
        for block in page.get_text("blocks"):
            x0, y0, x1, y1 = block[:4]
            if x0 < -1 or y0 < -1 or x1 > page.rect.width + 1 or y1 > page.rect.height + 1:
                out_of_bounds.append([x0, y0, x1, y1])
        add_issue(issues, not out_of_bounds, "render_text_bounds", "Rendered page %d has text outside the page: %s" % (i + 1, out_of_bounds))
        blank = not text.strip() and not page.get_images(full=True) and not page.get_drawings()
        add_issue(issues, not blank, "blank_page", "Rendered page %d is blank." % (i + 1))
        pages.append({"slide": i + 1, "png": str(image_path) if render_status == "rendered" else None,
                      "render_status": render_status, "text_characters": len(text),
                      "expected_text_missing": missing, "out_of_bounds_text_blocks": out_of_bounds,
                      "blank": blank})
    fonts = []
    try:
        for i in range(len(doc)):
            for f in doc[i].get_fonts(full=True):
                entry = {"page": i + 1, "xref": f[0], "name": f[3], "type": f[2]}
                if entry not in fonts:
                    fonts.append(entry)
    except Exception:
        pass
    try:
        doc.close()
    except Exception:
        pass
    return {"status": "partial" if any(x["severity"] == "partial" for x in issues) else ("failed" if issues else "passed"),
            "pages": pages, "fonts": fonts, "errors": issues}, issues


def contact_sheet(png_paths, out_path, columns=3, width=520, margin=18):
    try:
        from PIL import Image, ImageDraw, ImageFont
    except Exception:
        return None
    if not png_paths:
        return None
    images = []
    for path in png_paths:
        try:
            with Image.open(path) as im:
                im = im.convert("RGB")
                ratio = width / float(im.width)
                images.append(im.resize((width, int(im.height * ratio)), Image.LANCZOS))
        except Exception:
            continue
    if not images:
        return None
    cell_h = max(im.height for im in images) + 30
    rows = (len(images) + columns - 1) // columns
    sheet = Image.new("RGB", (columns * width + (columns + 1) * margin, rows * cell_h + (rows + 1) * margin), "white")
    draw = ImageDraw.Draw(sheet)
    try:
        font = ImageFont.load_default()
    except Exception:
        font = None
    for i, im in enumerate(images):
        c, r = i % columns, i // columns
        x = margin + c * (width + margin)
        y = margin + r * (cell_h + margin)
        try:
            draw.text((x, y), "Page %d" % (i + 1), fill=(30, 40, 60), font=font)
        except Exception:
            pass
        sheet.paste(im, (x, y + 22))
    out_path.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out_path)
    return str(out_path)


def verify(outline_path, deck_path, out_dir, source_path=None, soffice=None):
    outline_path, deck_path, out_dir = Path(outline_path).resolve(), Path(deck_path).resolve(), Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    outline = load_json(outline_path)
    base = outline_path.parent
    pdf_path = resolve_path(outline.get("source_pdf"), [base, Path.cwd()])
    source_candidates = [base / "source.json", base.parent / "source.json", out_dir / "source.json"]
    source = load_json(source_path) if source_path else (
        load_json(next((p for p in source_candidates if p.is_file()), source_candidates[0])) if any(p.is_file() for p in source_candidates) else {})
    issues = []
    add_issue(issues, deck_path.is_file(), "deck_missing", str(deck_path))
    if issues:
        raise ValueError(issues[0]["detail"])
    # ZIP/package integrity.
    try:
        with zipfile.ZipFile(deck_path) as zf:
            bad = zf.testzip()
            add_issue(issues, bad is None, "zip_crc", "Corrupt ZIP member: " + str(bad))
            names = set(zf.namelist())
            media = [n for n in names if n.startswith("ppt/media/")]
            output_themes = {n: hashlib.sha256(zf.read(n)).hexdigest() for n in names if n.startswith("ppt/theme/") and n.endswith(".xml")}
    except Exception as exc:  # noqa: BLE001
        add_issue(issues, False, "zip_open", str(exc))
        names, media, output_themes = set(), [], {}
    try:
        prs = Presentation(str(deck_path))
    except Exception as exc:  # noqa: BLE001
        add_issue(issues, False, "pptx_reopen", str(exc))
        prs = None
    base_path = resolve_path(outline.get("starting_deck"), [base, Path.cwd()]) or resolve_path(outline.get("template"), [base, Path.cwd()])
    if base_path:
        try:
            src_prs = Presentation(str(base_path))
            add_issue(issues, prs is not None and len(prs.slide_masters) == len(src_prs.slide_masters),
                      "master_relation", "Master count differs from template/starting deck.")
            add_issue(issues, prs is not None and [prs.slide_width, prs.slide_height] == [src_prs.slide_width, src_prs.slide_height],
                      "page_size", "Output slide size differs from template/starting deck.")
            with zipfile.ZipFile(base_path) as zf:
                input_themes = {n: hashlib.sha256(zf.read(n)).hexdigest()
                                for n in zf.namelist() if n.startswith("ppt/theme/") and n.endswith(".xml")}
            # Notes master may add a theme; every original theme must remain intact.
            add_issue(issues, bool(input_themes) and all(output_themes.get(n) == h for n, h in input_themes.items()),
                      "theme_preserved", "An original theme XML differs from the real template/starting deck.")
        except Exception as exc:  # noqa: BLE001
            add_issue(issues, False, "source_template", "Template/starting deck reopen failed: " + str(exc))
    specs = outline.get("slides", [])
    add_issue(issues, prs is not None and len(prs.slides) == outline.get("target_slide_count", outline.get("slide_count")) == len(specs),
              "slide_count", "Deck/spec/target slide counts differ.")
    # Load source PDF text independently.
    try:
        pdf = pymupdf.open(pdf_path)
        add_issue(issues, not pdf.needs_pass, "pdf_encrypted", "Source PDF needs a password.")
        page_texts = [p.get_text("text", sort=True) for p in pdf]
    except Exception as exc:  # noqa: BLE001
        add_issue(issues, False, "pdf_open", str(exc))
        pdf, page_texts = None, []
    if prs is not None:
        title_min = float(outline.get("font_policy", {}).get("title_min_pt", 26))
        body_min = float(outline.get("font_policy", {}).get("body_min_pt", 18))
        caption_min = float(outline.get("font_policy", {}).get("caption_min_pt", 9))
        for i, spec in enumerate(specs):
            if i >= len(prs.slides):
                break
            slide = prs.slides[i]
            add_issue(issues, slide.slide_layout is not None, "layout_relation", "Slide %d has no layout relationship." % (i + 1))
            text_shapes = [s for s in slide.shapes if getattr(s, "has_text_frame", False) and s.text.strip()]
            editable_text = "\n".join(s.text for s in text_shapes)
            add_issue(issues, compact(spec.get("title", "")) in compact(editable_text), "editable_title",
                      "Slide %d title is not present in an editable text shape." % (i + 1))
            for bullet in spec.get("bullets") or []:
                add_issue(issues, compact(bullet) in compact(editable_text), "editable_bullet",
                          "Slide %d bullet is missing from editable shapes: %s" % (i + 1, str(bullet)[:80]))
            if spec.get("claim") and compact(spec["claim"]).rstrip(".。") not in compact(spec.get("title", "")).rstrip(".。"):
                add_issue(issues, compact(spec["claim"]) in compact(editable_text) or
                          compact(spec["claim"]).rstrip(".。") in compact(editable_text), "editable_claim",
                          "Slide %d claim is not visible in an editable shape." % (i + 1))
            try:
                title_shape = slide.shapes.title
            except Exception:
                title_shape = None
            for shape in text_shapes:
                name = (shape.name or "").lower()
                is_title = (title_shape is not None and shape.element is title_shape.element) or (
                    title_shape is None and compact(shape.text) == compact(spec.get("title", "")))
                is_meta = any(tok in name for tok in META_NAME_TOKENS)
                if is_title:
                    minimum = title_min
                elif is_meta:
                    minimum = caption_min
                else:
                    minimum = body_min
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.text.strip() and run.font.size is not None:
                            add_issue(issues, run.font.size.pt >= minimum - 0.01, "font_size",
                                      "Slide %d shape %r run %.1f pt is below %.1f pt minimum." % (
                                          i + 1, shape.name, run.font.size.pt, minimum))
            add_issue(issues, slide.has_notes_slide, "notes_missing", "Slide %d notes are missing." % (i + 1))
            notes_text = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
            add_issue(issues, "TRANSITION" in notes_text and ("EMPHASIS" in notes_text or "ANTICIPATED QUESTION" in notes_text or len(notes_text) >= 180),
                      "notes_structure", "Slide %d notes lack structured presenter guidance." % (i + 1))
            vis = "\n".join([spec.get("title", ""), spec.get("claim", "")] + [str(x) for x in (spec.get("bullets") or [])])
            add_issue(issues, notes_overlap(vis, notes_text) <= 0.62, "notes_copy",
                      "Slide %d notes repeat the visible page too closely." % (i + 1))
            evidence = spec.get("evidence") or []
            if str(spec.get("role") or "").lower() not in {"title", "cover"} and str(spec.get("layout") or "").lower() != "cover":
                add_issue(issues, bool(evidence), "no_evidence", "Slide %d has no evidence." % (i + 1))
            cited_pages = []
            for ei, ev in enumerate(evidence):
                if not isinstance(ev, dict):
                    add_issue(issues, False, "evidence_object", "Slide %d evidence %d is not an object." % (i + 1, ei))
                    continue
                page = ev.get("page")
                valid_page = isinstance(page, int) and 1 <= page <= len(page_texts)
                add_issue(issues, valid_page or ev.get("status") == "unavailable", "evidence_page",
                          "Slide %d evidence %d has wrong page." % (i + 1, ei))
                if not valid_page:
                    continue
                cited_pages.append(page)
                quote = norm(ev.get("verbatim_quote"))
                if quote:
                    add_issue(issues, compact(quote) in compact(page_texts[page - 1]), "evidence_quote",
                              "Slide %d evidence %d quote is absent from cited page %d." % (i + 1, ei, page))
                kind = str(ev.get("kind") or "text")
                if kind in NON_TEXT:
                    add_issue(issues, ev.get("status") in {"verified_visual", "candidate_visual", "partial", "unavailable"},
                              "nontext_status", "Slide %d nontext evidence has ambiguous status." % (i + 1))
                    if ev.get("status") in {"partial", "unavailable", "candidate_visual"}:
                        issues.append({"code": "evidence_" + str(ev.get("status")),
                                       "detail": "Slide %d evidence %d is %s; review before claiming completion." % (i + 1, ei, ev.get("status")),
                                       "severity": "partial"})
                    bbox = ev.get("source_bbox", ev.get("crop_bbox"))
                    if ev.get("status") in {"verified_visual", "candidate_visual"} and bbox:
                        try:
                            rect = pymupdf.Rect(bbox)
                            add_issue(issues, not rect.is_empty and rect in pdf[page - 1].rect, "figure_bbox",
                                      "Slide %d evidence %d source_bbox is invalid." % (i + 1, ei))
                        except Exception:
                            add_issue(issues, False, "figure_bbox", "Slide %d evidence %d bbox is invalid." % (i + 1, ei))
                label = ev.get("figure") or ev.get("table")
                if label:
                    key = re.sub(r"(?i)^fig(?:ure)?\.?\s*", "", str(label)).strip()
                    label_ok = bool(key) and compact(key) in compact(page_texts[page - 1])
                    # Accept shortened "Figure 1" against page text "Fig. 1" via digit extraction.
                    if not label_ok:
                        digits = re.search(r"([A-Za-z]?\d+[A-Za-z]?(?:[.\-]\d+)?)", str(label))
                        table_like = str(label).strip().lower().startswith(("table", "表"))
                        if digits:
                            prefix = r"(?:table|表)" if table_like else r"(?:fig(?:ure)?\.?|图)"
                            pattern = prefix + r"\s*" + re.escape(digits.group(1))
                            label_ok = bool(re.search(pattern, page_texts[page - 1], re.I))
                    add_issue(issues, label_ok, "evidence_label",
                              "Slide %d evidence %d label %r not found on page %d." % (i + 1, ei, label, page))
            # Numeric audit (transcriptions/derivations allowed only when declared).
            derivation_values = [str(x.get("value", "")) for x in (spec.get("derivations") or []) if isinstance(x, dict)]
            transcription = " ".join(str(ev.get("transcription", "")) for ev in evidence if isinstance(ev, dict))
            for value in expected_visible_texts(spec):
                for token in numeric_tokens(value):
                    hay = " ".join(page_texts[p - 1] for p in set(cited_pages)) + " " + transcription
                    if any(contains_token(str(v), token) for v in derivation_values):
                        continue
                    add_issue(issues, contains_token(hay, token), "number_unit",
                              "Slide %d number/unit %r is not on any cited page or declared transcription." % (i + 1, token))
            assets = spec.get("assets", spec.get("figures", [])) or []
            source_pictures = [s for s in slide.shapes if getattr(s, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE and s.name.startswith("Source clip:")]
            add_issue(issues, len(source_pictures) >= len(assets), "figure_media_on_slide",
                      "Slide %d has fewer named source pictures than declared assets." % (i + 1))
            if pdf is not None and assets:
                expected_hashes = set()
                for ai, asset in enumerate(assets):
                    if not isinstance(asset, dict):
                        continue
                    ev = evidence[asset.get("evidence_index", 0)] if asset.get("evidence_index", 0) < len(evidence) else None
                    if not ev or not (asset.get("crop_bbox") or ev.get("source_bbox")):
                        add_issue(issues, False, "figure_clip", "Slide %d asset %d has no crop box." % (i + 1, ai))
                        continue
                    bbox = asset.get("crop_bbox") or ev.get("source_bbox")
                    try:
                        rect = pymupdf.Rect(bbox)
                        pix = pdf[ev["page"] - 1].get_pixmap(clip=rect, dpi=300, alpha=False)
                        expected_hashes.add(hashlib.sha256(pix.tobytes("png")).hexdigest())
                    except Exception as exc:  # noqa: BLE001
                        add_issue(issues, False, "figure_clip", "Slide %d asset %d: %s" % (i + 1, ai, exc))
                actual_hashes = set()
                for pic in source_pictures:
                    try:
                        actual_hashes.add(hashlib.sha256(pic.image.blob).hexdigest())
                    except Exception:
                        pass
                add_issue(issues, expected_hashes <= actual_hashes, "figure_pixel_provenance",
                          "Slide %d embedded source picture(s) do not match the declared 300-DPI PDF clips." % (i + 1))
        add_issue(issues, len(media) >= sum(len(s.get("assets", s.get("figures", [])) or []) for s in specs),
                  "figure_media", "PPTX has fewer embedded source images than declared assets.")
    # Actual renderer.
    render_report, render_issues = render_with_libreoffice(deck_path, out_dir, soffice)
    issues.extend(render_issues)
    if render_report.get("pdf"):
        audit, audit_issues = audit_render(render_report["pdf"], outline, prs, out_dir / "rendered")
        render_report.update(audit)
        issues.extend(audit_issues)
        pngs = [item["png"] for item in render_report.get("pages", []) if item.get("png")]
        sheet = contact_sheet(pngs, out_dir / "rendered" / "contact-sheet.png")
        if sheet:
            render_report["contact_sheet"] = str(sheet)
    render_report["visual_review_required"] = (
        "Open rendered/contact-sheet.png (or individual slide PNGs), check clipping/overlap/figure identity/units, "
        "then run record_review.py. Technical checks are not scientific-quality certification.")
    dump_json(out_dir / "render-report.json", render_report)
    status = "failed" if any(x["severity"] == "failed" for x in issues) else ("partial" if issues else "passed")
    verification = {
        "status": status, "checked_utc": datetime.now(timezone.utc).isoformat(),
        "deck": str(deck_path), "deck_sha256": sha256(deck_path),
        "outline": str(outline_path), "outline_sha256": sha256(outline_path),
        "source_pdf": str(pdf_path) if pdf_path else None,
        "issues": issues,
        "checks_performed": ["zip_crc", "pptx_reopen", "slide_count", "master_layout_relation",
                             "theme_and_page_size", "editable_title_claim_bullets", "font_minima",
                             "notes_separation", "page_quotes", "figure_label", "numeric_token_locator",
                             "figure_pixel_provenance", "LibreOffice_PDF_export", "PyMuPDF_page_PNGs",
                             "render_page_count", "render_text_presence", "text_bounds_blank_pages"],
        "scientific_quality": "not_assessed_by_technical_verifier",
    }
    dump_json(out_dir / "verification.json", verification)
    # Keep an honest result until finalization.
    result_path = out_dir / "result.json"
    result = load_json(result_path) if result_path.is_file() else {"case_id": str(outline.get("case_id", ""))}
    result.update({
        "status": status, "pipeline_status": "independent technical audit " + status,
        "verification": "verification.json", "render_report": "render-report.json",
        "rendered_pdf": "rendered/presentation.pdf" if render_report.get("pdf") else None,
        "preview_contact_sheet": "rendered/contact-sheet.png" if render_report.get("contact_sheet") else None,
        "uncertainty": unique_preserve([x["detail"] for x in issues] + list(result.get("uncertainty") or [])),
        "scientific_quality": "not assessed by technical audit; visually inspect rendered pages",
    })
    dump_json(result_path, result)
    run_path = out_dir / "run.json"
    if run_path.is_file():
        run = load_json(run_path)
        run["audit"] = {"status": status, "checked_utc": verification["checked_utc"], "issue_count": len(issues),
                        "render_status": render_report.get("status")}
        dump_json(run_path, run)
    print(json.dumps({"status": status, "issue_count": len(issues),
                      "render_status": render_report.get("status"),
                      "preview": "rendered/contact-sheet.png" if render_report.get("contact_sheet") else None,
                      "verification": str(out_dir / "verification.json")}, ensure_ascii=False))
    return verification


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--outline", required=True, type=Path)
    ap.add_argument("--deck", required=True, type=Path)
    ap.add_argument("--out", required=True, type=Path)
    ap.add_argument("--source", type=Path)
    ap.add_argument("--soffice")
    args = ap.parse_args()
    try:
        result = verify(args.outline, args.deck, args.out, args.source, args.soffice)
        return 0 if result["status"] == "passed" else (2 if result["status"] == "partial" else 1)
    except Exception as exc:  # noqa: BLE001
        print("AUDIT FAILED: " + str(exc), file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
