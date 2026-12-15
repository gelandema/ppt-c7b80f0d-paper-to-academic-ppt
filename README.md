# Evidence-traceable Paper → Academic PPT Skill

A local Harbor Skill that turns an **actual research PDF plus a real organizer-provided template/starting deck** into an editable academic presentation. It separates narrative authoring (the Agent's job) from deterministic evidence, template, packaging and rendering checks (the scripts' job).

The submission contains text code/specification documentation only. It contains no paper binary, PowerPoint template, source figure, prepared formal answer, formal result, account credential or repository dependency.

## Install

Install the directory as `/skills/weekly-skill`; its `SKILL.md` has the required `name: weekly-skill` frontmatter. Work in `/app/work`, write case deliverables to `/app/output`, and read actual case inputs from `/input` under the Harbor contract.

Runtime dependencies:

- Python 3.10+;
- `python-pptx` (tested with 1.0.2), `PyMuPDF` (tested with 2.2), Pillow and Matplotlib;
- LibreOffice Impress with `soffice`, used for actual PDF export.

The renderer auto-detects `soffice` through `PATH`, `SOFFICE`, `LIBREOFFICE_PROGRAM`, `LIBREOFFICE_HOME`, standard application locations and Windows registry entries. No author-specific application path is embedded. An explicit `--soffice EXECUTABLE` is available for an unusual local installation; missing detection/rendering is reported as partial, not simulated.

## Four-command workflow

Always read the official task/case/output contract first.

```bash
python /skills/weekly-skill/resources/inspect_sources.py \
  --case /input/case.json --task /input/task.md \
  --out /app/work/source-inventory

python /skills/weekly-skill/resources/build_deck.py \
  --spec /app/work/deck_spec.json --out /app/output

python /skills/weekly-skill/resources/verify_deck.py \
  --spec /app/output/deck_spec.json \
  --deck /app/output/presentation.pptx --out /app/output

python /skills/weekly-skill/resources/harbor_case.py finalize \
  --case /input/case.json --task /input/task.md --output-dir /app/output
```

Between commands 1 and 2, the Agent reads the full paper and writes `deck_spec.json`; it does not copy paragraph blocks into slides. Between 3 and 4, the Agent opens actual rendered PNGs and reviews both layout and scientific fidelity. See [SKILL.md](SKILL.md) and [the specification guide](resources/spec-guide.md).

## What the stages do

### Source inspection

Recursively inventories actual PDF/PPTX/POTX inputs, calculates hashes, and records:

- encrypted/unreadable/page-count/text-extraction status explicitly;
- per-page text, physical page numbers, text block boxes, caption candidates and section candidates;
- slide size, masters and global layout indices, placeholder types/geometry, theme fonts, run fonts, starting-slide content and notes.

Outputs: `paper-inventory.json`, `fulltext-by-page.json`, and `ppt-inventory.json`. Caption/section candidates are navigation aids, not pre-interpreted answers.

### Deterministic deck construction

The Agent-authored `deck_spec.json` controls language, audience, time, exact slide count, font minima, layouts, one claim per page, concise bullets, exact evidence and non-repetitive presenter notes.

The builder:

- validates every normalized verbatim quote against its cited physical PDF page;
- requires page-level locators for every displayed number and associated unit;
- requires explicit nontext status and distinguishes experimental data from schematics/synthetic examples;
- clips only declared, nonblank, correctly labelled source regions at 300 DPI, including their actual number/caption;
- rewrites an equal-count starting deck by index, or creates output-only slides from real layouts; original input hashes must remain unchanged;
- retains real masters/layouts/theme/page size and footer placeholders, using editable title/body placeholders and labels;
- raises an overflow/placeholder error rather than shrinking below the official/default font minima or deleting content.

### Independent verification and rendering

The verifier does not trust the builder's evidence map. It reopens the PPTX and original PDF and checks ZIP integrity, exact slide count, source master/layout/theme relationship, editable shapes, notes separation, evidence quotes/pages, numeric/unit locators, figure numbers/boxes and embedded media.

`soffice --headless` exports a real PDF. PyMuPDF then rasterizes every PDF page into `slide-NNN.png`, checking page count, expected visible text, replacement glyphs, text blocks outside page bounds and blank pages. Runtime font availability and LibreOffice version are recorded. Conversion/font/rendering failures yield partial or failed status.

These are technical checks, **not scientific peer review or a quality score**. The Agent still has to inspect the rendered PNGs and compare narrative/attribution/limitations with the full source.

### Contract finalization

The reused Harbor adapter restores `case_id`, binds all original `output_contract` fields, records input provenance and artifact hashes, and changes incomplete success-like results to `partial` with null unresolved fields. No benchmark score or comparison is invented.

## Runtime outputs

| File | Purpose |
|---|---|
| `presentation.pptx` | Editable source deck using actual template/layouts |
| `evidence-map.json` | Per-slide claims, exact evidence, quote status, visual status and numeric/unit locators |
| `slide-plan.json` | Audience/language/time/count and ordered claims/layouts |
| `font-template.json` | Font policy, no-shrink status, page size, master/layout/template record |
| `changes.json` | Input hashes and indexed slide rewrite/addition changes |
| `deck_spec.json`, `rerun.py`, `run.json` | Frozen resolved spec, reproduction entry point, versions/hashes/timing/status |
| `verification.json` | Independent technical findings and honest status |
| `render-report.json` | Actual renderer/version, PDF hash, per-page PNG/render/text/bounds diagnostics |
| `rendered/presentation.pdf`, `rendered/slide-*.png` | Actual export and page previews |
| `result.json` | Dynamic official contract, sources, uncertainties, artifact links and scientific-quality disclaimer |

`status: passed` means the implemented technical checks passed only. `partial` records unresolved evidence/fonts/render/contract limits; `failed` records deterministic structural/evidence failures. Source figure clips remain raster even though all generated titles/body/labels are editable PowerPoint shapes.

## Synthetic example and tests

- [`examples/synthetic_source.txt`](examples/synthetic_source.txt) is explicitly **SYNTHETIC — NOT EXPERIMENTAL DATA**.
- [`examples/deck_spec.example.json`](examples/deck_spec.example.json) illustrates the full interface with generated paths; it is not a formal case or usable PDF evidence by itself.
- [`tests/selftest.py`](tests/selftest.py) generates the synthetic PDF, theme/master/layout template and starting deck at runtime in a temporary directory.

```bash
python /skills/weekly-skill/tests/selftest.py
# Optional local retention for visual inspection:
python /skills/weekly-skill/tests/selftest.py --work-dir /app/work/inspection
```

The suite has **19 checks: 4 positive integration checks and 15 negative rejection/audit checks**. Positive coverage includes indexed starting-deck rewrite, a real 300-DPI page clip, exact evidence/numeric map, separate notes, editability, exact page count, headless PDF plus both PNGs, and final dynamic contract completion. Negative coverage includes fake quote, wrong-page numbers, wrong unit, wrong figure bbox, schematic/data relabelling, missing evidence, copied notes, excess slides, missing placeholders, overflow, encrypted/textless PDF, corrupt template, tampered rendered text and unresolved result contract.

Retention writes synthetic binaries only to the requested inspection directory, never into the Skill package. The test does not compare against a base Agent, certify science or predict formal Harbor scores.

## Scope and limitations

- Quote checks establish location, not whether an Agent's interpretation is scientifically valid.
- Exact text extraction is unavailable for encrypted/textless inputs; the scripts do not pretend OCR is exact source text. Such cases remain partial/unreadable.
- Image-only equations or chart values require manual verification/limitation; they are not reconstructed or made data-editable.
- Text-fit estimation plus rendered-PDF checks cannot identify every aesthetic defect. Actual PNG viewing is mandatory.
- Complex official constraints may be mutually incompatible; the correct result is an explicit error/partial report, not silent content loss.
- Only a local synthetic integration run is supplied by the author. No formal cases, hidden whiteboards, base-Agent comparisons or benchmark scores are included.
