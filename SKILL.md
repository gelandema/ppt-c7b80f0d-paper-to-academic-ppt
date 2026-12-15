---
name: weekly-skill
description: Convert an actual research PDF and organizer-supplied PowerPoint master/layout or starting deck into an editable academic presentation with a clear narrative, exact page-level evidence, presenter notes, and real LibreOffice PDF/PNG verification. Use for paper-to-PPT, scholarly slide, template-based presentation, figure provenance, and evidence-map tasks.
---

# Paper → evidence-traceable academic PPT

## Non-negotiable inputs

1. Read the official `task.md`, actual `case.json`, **all** `output_contract` fields, and referenced materials before designing slides. Organizer requirements override examples and defaults.
2. Obey the official slide count exactly, and use its language, audience, time, template/start-deck edit rule, font rules, footer and output names. Do not infer missing scientific content.
3. Never treat bundled examples as case answers. Never embed case PDFs, paper passages, PPT/POTX binaries, images, or prebuilt results into this Skill.
4. Keep actual deliverables under `/app/output`; working inventory/specification under `/app/work`. The installed Skill is `/skills/weekly-skill`.

## Four normal commands

Run these in order. Paths below follow the Harbor contract; replace them only when the official runtime differs.

### 1. Inspect actual sources

```bash
python /skills/weekly-skill/resources/inspect_sources.py --case /input/case.json --task /input/task.md --out /app/work/source-inventory
```

Read `paper-inventory.json`, `fulltext-by-page.json`, and `ppt-inventory.json`. They record actual PDF status/page text/caption and section candidates, plus real masters, layouts, placeholders, slide size, themes, fonts and starting slides. A candidate caption is not proof of figure identity.
Encrypted, textless, partially extractable, corrupt or missing sources require an honest partial/failure record; do not invent quotes or visuals. OCR may assist reading, but an OCR guess is not an exact source quote.

### 2. Build from an agent-authored specification

First read `resources/spec-guide.md` and `examples/deck_spec.example.json`. Read the **whole relevant paper**, including limitations, and reorganize it around research problem → method/design → decisive evidence → limitations/conclusion appropriate to the requested audience and time. Do not merely partition paragraphs or mirror section order.

Write `/app/work/deck_spec.json`. Every slide needs:
- one central `claim`, a concise `title`, a small set of concise bullets, and a real layout name/index;
- exact 1-based PDF page, section/figure/table identity and verbatim quote for every evidence item;
- numeric values **with units** copied exactly and locatable on a cited page;
- explicit nontext status, and an exact PDF-point crop when displaying a source visual;
- distinct presenter scaffolding: transition, emphasis and supplemental evidence;
- explicit visual class: experimental data, schematic, synthetic example, or other source visual.

For a displayed figure/table, include its real number and full caption in the crop. Use `fulltext-by-page.json` block boxes and inspect/render the actual PDF page to choose coordinates; do not guess a crop. Crop the source page, never redraw a “matching” result. Equations/images that cannot be extracted remain explicitly partial.

```bash
python /skills/weekly-skill/resources/build_deck.py --spec /app/work/deck_spec.json --out /app/output
```

The builder edits a copy of the real starting deck/template. Equal-count starting decks are rewritten by slide index; otherwise additions/deletions occur only in the output copy. It preserves masters, layouts, theme, page size and footer placeholders, and uses editable title/body placeholders. It does not paint a fake background template or auto-shrink text.
A rejection means fix the spec/layout or report the constraint—never silently delete content, reduce fonts, bypass evidence, or exceed the slide limit.

### 3. Independently verify and actually look

```bash
python /skills/weekly-skill/resources/verify_deck.py --spec /app/output/deck_spec.json --deck /app/output/presentation.pptx --out /app/output
```

The verifier independently reopens the PPTX and PDF, checks ZIP/package, slide count, master/layout/theme/size, editable text, font minima, notes separation, evidence quotes/pages, numbers/units, figure labels/boxes and embedded media. It auto-detects `soffice` from PATH/environment/standard locations/registry (or accepts `--soffice`), exports a real PDF, then rasterizes every page with PyMuPDF.

Read `verification.json` and `render-report.json`. **Open the actual rendered PNGs with an image/view tool—at least all complex/figure slides and preferably every slide.** Check clipping, tiny source captions, garbled glyphs, overlap, blank areas, figure identity, units and whether the slide visually communicates its claim. Record an honest visual review in `run.json` or a small output note; fix and rerun build+verify after changes.
Missing LibreOffice, failed conversion, unavailable fonts or unrenderable pages make the result partial/failed, never a claimed render success. Technical checks are not scientific-quality certification: personally recheck narrative fidelity, figure semantics, attribution and limitations against the full paper.

### 4. Finalize the dynamic official contract

Ensure `/app/output/result.json` identifies sources, uncertainties, presentation/evidence/render paths and truthful status. Then run:

```bash
python /skills/weekly-skill/resources/harbor_case.py finalize --case /input/case.json --task /input/task.md --output-dir /app/output
```

This restores `case_id`, binds every original `output_contract` field, inventories artifacts/provenance and forces unresolved fields to null/partial. Do not invent a contract field, score, comparison or successful state.

## Output checklist

- `presentation.pptx`: exact page count, real template/layouts, editable title/body/labels, source clips, separate notes.
- `evidence-map.json` and `slide-plan.json`: page claims, source locations, exact quotes, numeric/unit locators and visual status.
- `font-template.json`, `changes.json`, `run.json`, `deck_spec.json`, `rerun.py`: versions, input/output hashes, frozen resolved inputs and reproduction route.
- `verification.json`, `render-report.json`, `rendered/presentation.pdf`, `rendered/slide-*.png`: actual verification/render artifacts.
- `result.json`: dynamic official contract plus scientific uncertainty and honest partial limits.

## Failure triage

- **Wrong quote/page/unit or crop label:** correct the evidence, never weaken validation.
- **Overflow/missing placeholder:** reorganize within the official page count or choose another real layout; report an impossible constraint.
- **No text/encrypted PDF:** mark exact evidence unavailable; do not fabricate OCR certainty or figures.
- **Unavailable visual:** retain textual evidence and an explicit partial limitation, not a fake figure.
- **Damaged PPTX:** report the actual open error; do not substitute a blank deck while claiming template compliance.
- **Rendering/font failure:** keep the editable source and diagnostics, set partial/failed, and describe what remains unverified.

Run `python /skills/weekly-skill/tests/selftest.py` for synthetic interface tests only. They do not supply formal-case answers or scientific-quality evidence.
