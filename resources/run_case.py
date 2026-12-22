#!/usr/bin/env python3
"""One entry point for the paper-to-deck workflow.

  run_case.py prepare  --case /input/case.json --task /input/task.md --work /app/work --out /app/output
  # Agent rewrites /app/work/outline.json, then:
  run_case.py render   --work /app/work --out /app/output
  # Agent opens rendered/contact-sheet.png (or every slide PNG), then:
  run_case.py review   --out /app/output --pages all --note "checked ..."
  run_case.py finish   --case /input/case.json --task /input/task.md --work /app/work --out /app/output
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from p2d_common import dump_json, load_json


def cmd_prepare(args):
    from source_pack import prepare
    from draft_outline import make_draft
    work = Path(args.work).resolve()
    out = Path(args.out).resolve()
    work.mkdir(parents=True, exist_ok=True)
    out.mkdir(parents=True, exist_ok=True)
    source_dir = work / "source"
    source = prepare(args.case, args.task, source_dir, args.input_dir)
    outline_path = work / "outline.json"
    if outline_path.exists() and not args.force:
        status = "kept_existing_outline"
    else:
        outline = make_draft(source)
        dump_json(outline_path, outline)
        status = "draft_written"
    # Seed a minimal result early so a timeout still leaves an honest record.
    result_path = out / "result.json"
    if not result_path.exists():
        dump_json(result_path, {
            "case_id": source.get("case_id", ""), "status": "partial",
            "pipeline_status": "source prepared; deck not built yet",
            "presentation_path": None,
            "sources": [{"path": source.get("paper", {}).get("path"),
                         "sha256": source.get("paper", {}).get("sha256")}],
            "uncertainty": source.get("warnings", [])[:10],
            "output_contract": source.get("output_contract"),
        })
    # Build the evidence-grounded baseline immediately (no Office render yet). This gives
    # the Agent an early editable deliverable even if later authoring is interrupted.
    draft_build = None
    try:
        from compose_deck import build as build_deck
        draft_build = build_deck(outline_path, out, source_dir / "source.json")
    except Exception as exc:  # noqa: BLE001
        source.setdefault("warnings", []).append("draft build failed: " + str(exc))
        dump_json(source_dir / "source.json", source)
        draft_build = {"status": "failed", "error": str(exc)[:300]}
    print(json.dumps({
        "status": status, "case_id": source.get("case_id"), "paper_status": source.get("paper", {}).get("status"),
        "pages": source.get("paper", {}).get("page_count"),
        "target_slides": source.get("constraints", {}).get("target_slide_count"),
        "figures": len(source.get("figures", [])), "outline": str(outline_path),
        "source": str(source_dir / "source.json"), "brief": str(source_dir / "brief.md"),
        "draft_build": draft_build,
        "next": "Read brief.md/source.json, rewrite outline.json (remove meta.draft), then run render.",
    }, ensure_ascii=False))
    return 0 if source.get("paper", {}).get("status") in {"ok", "partial"} else 2


def _paths(args):
    work = Path(args.work).resolve() if getattr(args, "work", None) else Path("/app/work")
    out = Path(args.out).resolve()
    outline = Path(getattr(args, "outline", None) or (work / "outline.json")).resolve()
    source = Path(getattr(args, "source", None) or (work / "source" / "source.json")).resolve()
    return work, out, outline, source


def cmd_render(args):
    from compose_deck import build
    from audit_deck import verify
    work, out, outline, source = _paths(args)
    if not outline.is_file():
        print("OUTLINE MISSING: " + str(outline), file=sys.stderr)
        return 2
    try:
        build(outline, out, source if source.is_file() else None)
    except Exception as exc:  # noqa: BLE001
        print("BUILD FAILED: " + str(exc), file=sys.stderr)
        return 2
    try:
        v = verify(outline, out / "presentation.pptx", out, source if source.is_file() else None, args.soffice)
    except Exception as exc:  # noqa: BLE001
        print("AUDIT FAILED: " + str(exc), file=sys.stderr)
        return 1
    # A partial audit is still a usable deliverable with concrete warnings; keep the CLI
    # success-like so an agent can proceed to review/finalize instead of treating it as fatal.
    return 0 if v.get("status") in {"passed", "partial"} else 1


def cmd_review(args):
    from record_review import record
    rec = record(args.out, args.pages, args.note, args.reviewer)
    print(json.dumps({"status": rec["status"], "pages": len(rec["pages_reviewed"]),
                      "out": str(Path(args.out).resolve() / "visual-review.json")}, ensure_ascii=False))
    return 0 if rec["status"] == "reviewed" else 2


def cmd_finish(args):
    from finalize_result import finalize
    return finalize(args.case, args.task, args.out)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="command", required=True)
    p = sub.add_parser("prepare")
    p.add_argument("--case", required=True, type=Path)
    p.add_argument("--task", required=True, type=Path)
    p.add_argument("--work", default=Path("/app/work"), type=Path)
    p.add_argument("--out", default=Path("/app/output"), type=Path)
    p.add_argument("--input-dir", type=Path)
    p.add_argument("--force", action="store_true")
    p.set_defaults(func=cmd_prepare)
    p = sub.add_parser("render")
    p.add_argument("--work", default=Path("/app/work"), type=Path)
    p.add_argument("--out", default=Path("/app/output"), type=Path)
    p.add_argument("--outline", type=Path)
    p.add_argument("--source", type=Path)
    p.add_argument("--soffice")
    p.set_defaults(func=cmd_render)
    p = sub.add_parser("review")
    p.add_argument("--out", default=Path("/app/output"), type=Path)
    p.add_argument("--pages", default="all")
    p.add_argument("--note", required=True)
    p.add_argument("--reviewer", default="authoring Agent")
    p.set_defaults(func=cmd_review)
    p = sub.add_parser("finish")
    p.add_argument("--case", required=True, type=Path)
    p.add_argument("--task", required=True, type=Path)
    p.add_argument("--work", default=Path("/app/work"), type=Path)
    p.add_argument("--out", default=Path("/app/output"), type=Path)
    p.set_defaults(func=cmd_finish)
    args = ap.parse_args()
    try:
        return int(args.func(args))
    except Exception as exc:  # noqa: BLE001
        print("RUN CASE FAILED: " + str(exc), file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
