# Evidence-traceable Paper → Academic PPT Skill (v2)

A local Harbor Skill that turns an **actual research paper plus the organizer's real template/starting deck** into an editable academic presentation. The Agent authors the narrative; deterministic scripts handle page-anchored evidence, template inheritance, numeric/unit checks, real Office rendering, visual-review records and dynamic contract binding.

The submitted package contains text code, specifications and synthetic examples only: **no paper binary, template, source figure, prepared formal answer, formal result, credential or benchmark score**.

## Install and dependencies

Install this directory as `/skills/weekly-skill` (it carries `name: weekly-skill` in `SKILL.md` frontmatter). Inputs are read from `/input`, work is in `/app/work`, deliverables go to `/app/output`.

- Python 3.10+;
- `python-pptx` (tested 1.0.x), `PyMuPDF` (tested 1.2x), Pillow;
- `python-docx` only when the source is DOCX;
- LibreOffice Impress (`soffice`) for real PDF/PNG rendering.

`soffice` is auto-detected through `PATH`, `SOFFICE`, `LIBREOFFICE_PROGRAM`, `LIBREOFFICE_HOME`, standard locations and the Windows registry. If rendering is unavailable, the PPTX is still produced, but the result is reported as `partial`; no preview PNG is fabricated.

## Four-step workflow

```bash
python3 /skills/weekly-skill/resources/run_case.py prepare \
  --case /input/case.json --task /input/task.md \
  --work /app/work --out /app/output

# Agent reads brief.md / source.json / figures.json and rewrites /app/work/outline.json
python3 /skills/weekly-skill/resources/run_case.py render --work /app/work --out /app/output

# Agent opens rendered/contact-sheet.png or every rendered/slide-*.png
python3 /skills/weekly-skill/resources/run_case.py review --out /app/output --pages all \
  --note "checked every rendered page ..."

python3 /skills/weekly-skill/resources/run_case.py finish \
  --case /input/case.json --task /input/task.md --work /app/work --out /app/output
```

`prepare` writes an evidence-grounded, buildable draft (`meta.draft=true`); this gives a safe baseline but is **not** the delivered narrative. Between `prepare` and `render`, the Agent must rewrite page titles/claims/bullets/notes from the full paper. Between `render` and `finish`, the Agent must actually inspect the rendered pages. See [SKILL.md](SKILL.md) and [the outline/evidence specification](resources/spec-guide.md).

## What the stages do

### 1. Source pack and candidate figures

- Inventories actual PDF/PPTX/POTX/DOCX/TXT inputs with SHA-256 and reports encrypted/unreadable/no-text status.
- Extracts per-page text, text-block boxes, caption/section candidates and a numeric inventory with physical page anchors.
- Detects caption-led figure/table regions, unions image/vector drawing boxes, merges wrapped caption continuation blocks, clips the actual page at 240 DPI and writes `figures.json` plus page previews. Every candidate carries `needs_review=true`.
- Inspects real template/starting-deck masters, layouts, placeholders, page size, theme fonts/colors and existing slides.
- Writes `source.json`, `brief.md`, `figures.json` and a deterministic `outline.json` baseline.

### 2. Evidence-grounded draft

The draft uses exact page text only, assigns a sensible role sequence for the target count, selects candidate evidence/figures, and writes non-copy notes templates. It keeps `meta.draft=true` so the Agent knows to rewrite it. Missing evidence is never filled with invented text.

### 3. Deck composition

The Agent-authored `outline.json` drives native, editable PowerPoint content. The builder:

- validates exact page count, one claim per content page, page-level evidence, verbatim page quotes, real figure/table labels, numeric/unit provenance, safe derived arithmetic, notes overlap and input hashes;
- keeps the real master/layout/theme/page size/footer placeholders; rewrites an equal-count starting deck by index (clearing sample content) or creates slides from its real layouts; falls back to a neutral 16:9 theme only when no usable template exists;
- creates editable title text, role chip, claim band, bullet/card content, metric cards, pipeline arrows, comparison panels, native tables, figure captions and source locators; figures remain real page crops;
- re-rasterizes each declared crop at 300 DPI, verifies its declared label and caption in the crop text, records whether the crop needs visual confirmation, and fails rather than emitting a wrong figure;
- refuses to shrink below title/body minima: overflow returns `BUILD REJECTED` with the page and field to edit;
- writes `presentation.pptx`, `evidence-map.json`, `slide-plan.json`, `font-template.json`, `changes.json`, `deck_spec.json`, `rerun.py`, `run.json` and an initial `result.json`.

### 4. Independent audit, real render and review

`audit_deck.py` does not trust the builder. It reopens the ZIP/PPTX and original PDF, then checks slide count, master/layout/theme/page size, editable title/claim/bullets, font minima, notes separation/overlap, evidence quotes and labels, numeric tokens/units on cited pages, crop-pixel provenance, and actual page images.

LibreOffice exports a real PDF; PyMuPDF rasterizes every page into `rendered/slide-NNN.png`; the audit checks page count, expected editable text in the render, replacement glyphs, page bounds, blank pages and builds `rendered/contact-sheet.png`. `visual-review.json` remains absent/partial until the Agent records that the actual contact sheet or every PNG was opened.

`finalize_result.py` binds all original `output_contract` fields from the actual outputs, records unresolved fields as `null`, includes input provenance and artifact hashes. It writes `ok` when the deck structure/page count, real rendering and contract binding are complete; candidate visuals, unrecorded visual review and partial sub-checks remain explicit in `exceptions`/warnings without hiding a usable deck. Hard failures, missing rendered pages or unresolved contract fields downgrade to `partial`/`failed`. It never invents a score, baseline comparison or efficiency number.

## Runtime outputs

| File | Purpose |
|---|---|
| `presentation.pptx` | Editable deck using actual template/layout/theme |
| `rendered/presentation.pdf`, `rendered/slide-*.png`, `rendered/contact-sheet.png` | Actual LibreOffice render and page previews |
| `evidence-map.json` | Per-slide claims, evidence, quote/label status, asset provenance, numeric/unit audit |
| `slide-plan.json` / `deck_spec.json` | Ordered slide plan and frozen resolved outline |
| `font-template.json` | Font minima, page size, master/layout/theme record |
| `changes.json` | Input hashes, starting-deck rewrite/create operation and per-slide change log |
| `verification.json` / `render-report.json` | Independent technical findings and actual renderer diagnostics |
| `visual-review.json` | Author-recorded page review, PNG/contact-sheet hashes |
| `speaker-notes.md` | Full presenter notes with evidence anchors |
| `timing.json` / `run.json` / `rerun.py` | Observed timestamps, run record, reproduction entry |
| `result.json` | Dynamic official contract, sources, exceptions, limitations, artifact hashes |

`candidate_visual` or `needs_review` assets are warnings, not silent passes: they remain listed in `result.json` exceptions until the Agent opens the actual crop and promotes it to `verified_visual` (or replaces/removes it), but do not block an otherwise technically valid, rendered deck from being delivered as `ok`.

## Synthetic example and self-test

- [`examples/synthetic_source.txt`](examples/synthetic_source.txt) is explicitly **SYNTHETIC — NOT EXPERIMENTAL DATA**.
- [`examples/outline.example.json`](examples/outline.example.json) illustrates the full outline/evidence interface; it is illustrative, not a formal answer or usable PDF evidence.
- `tests/selftest.py` generates the synthetic PDF, 16:9 template and starting deck at runtime in a temporary directory, then exercises prepare → author → render → audit → review → finish, all rich layouts, and negative evidence cases.

```bash
python3 /skills/weekly-skill/tests/selftest.py
python3 /skills/weekly-skill/tests/selftest.py --work-dir /tmp/p2d-selftest   # retain synthetic outputs for inspection
```

Retained binaries are written only to the requested temporary directory, never into the Skill package. The self-test does not compare against a base Agent, certify science or predict Harbor scores.

## Scope and limitations

- Quote checks establish page location, not whether the Agent's interpretation is correct.
- Encrypted/scanned/no-text inputs cannot yield exact quotes; the correct result is `partial`/`failed`, not invented text.
- Figure values read visually require explicit `transcription`; they are not silently treated as text.
- Text-fit estimation plus rendered-PDF checks cannot catch every aesthetic defect; actual PNG viewing is mandatory.
- Conflicting official constraints should produce an explicit error/partial record rather than silent content loss.
- No formal/hidden case outputs, baseline comparisons or benchmark scores are shipped.
