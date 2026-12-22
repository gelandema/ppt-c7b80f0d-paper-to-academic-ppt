#!/usr/bin/env python3
"""Record the Agent's visual inspection of the actual rendered pages.

This command records a review; it cannot observe whether the Agent opened the image.
Only run it after opening `rendered/contact-sheet.png` or the individual slide PNGs.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

from p2d_common import dump_json, load_json, sha256


def record(out_dir, pages="all", note="", reviewer="authoring Agent", findings=None):
    out_dir = Path(out_dir).resolve()
    render_report = load_json(out_dir / "render-report.json")
    page_records = render_report.get("pages", [])
    total = len(page_records)
    if total < 1:
        raise ValueError("render-report.json has no rendered pages")
    if str(pages).strip().lower() in {"all", "*"}:
        selected = list(range(1, total + 1))
    else:
        selected = []
        for part in re.split(r"[,\s]+", str(pages).strip()):
            if not part:
                continue
            if "-" in part:
                a, b = part.split("-", 1)
                selected.extend(range(int(a), int(b) + 1))
            else:
                selected.append(int(part))
        selected = sorted(set(selected))
    if not selected or any(p < 1 or p > total for p in selected):
        raise ValueError("review pages must be within 1..%d" % total)
    all_pages = set(selected) == set(range(1, total + 1))
    sheet = Path(render_report.get("contact_sheet") or (out_dir / "rendered" / "contact-sheet.png"))
    sheet_exists = sheet.is_file()
    if all_pages and not sheet_exists:
        # Individual pages may still be valid; record the exact PNG set rather than invent a sheet hash.
        sheet_hash = None
    else:
        sheet_hash = sha256(sheet) if sheet_exists else None
    png_paths = [out_dir / "rendered" / ("slide-%03d.png" % i) for i in range(1, total + 1)]
    missing_files = [str(p) for p in png_paths if not p.is_file()]
    record_value = {
        "schema": "p2d-visual-review/2",
        "status": "reviewed" if all_pages and not missing_files else "partial",
        "reviewed_utc": datetime.now(timezone.utc).isoformat(),
        "reviewer": reviewer,
        "pages_total": total,
        "pages_reviewed": selected,
        "all_pages_opened": bool(all_pages),
        "contact_sheet": str(sheet.relative_to(out_dir)) if sheet_exists else None,
        "contact_sheet_sha256": sheet_hash,
        "page_pngs": [{"page": i, "path": "rendered/slide-%03d.png" % i,
                       "sha256": sha256(png_paths[i - 1]) if png_paths[i - 1].is_file() else None}
                      for i in range(1, total + 1)],
        "deck_sha256": sha256(out_dir / "presentation.pptx") if (out_dir / "presentation.pptx").is_file() else None,
        "render_pdf_sha256": sha256(out_dir / "rendered" / "presentation.pdf") if (out_dir / "rendered" / "presentation.pdf").is_file() else None,
        "note": str(note).strip(),
        "findings": findings or [],
        "completion_rule": "Only mark reviewed after actually opening the contact sheet or every individual PNG; technical checks do not certify visual quality.",
    }
    if not record_value["note"]:
        raise ValueError("provide a short visual-review note describing what was actually checked")
    dump_json(out_dir / "visual-review.json", record_value)
    return record_value


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--out", required=True, type=Path)
    ap.add_argument("--pages", default="all")
    ap.add_argument("--note", required=True)
    ap.add_argument("--reviewer", default="authoring Agent")
    args = ap.parse_args()
    try:
        rec = record(args.out, args.pages, args.note, args.reviewer)
    except Exception as exc:  # noqa: BLE001
        print("REVIEW RECORD FAILED: " + str(exc), file=sys.stderr)
        return 2
    print(json.dumps({"status": rec["status"], "pages_reviewed": len(rec["pages_reviewed"]),
                      "all_pages_opened": rec["all_pages_opened"],
                      "out": str(args.out.resolve() / "visual-review.json")}, ensure_ascii=False))
    return 0 if rec["status"] == "reviewed" else 2


if __name__ == "__main__":
    sys.exit(main())
