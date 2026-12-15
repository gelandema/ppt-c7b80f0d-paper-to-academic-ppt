# deck_spec.json contract

The specification is authored by the Agent **after** reading the actual task and full extracted paper. `examples/deck_spec.example.json` is a schema illustration, not scientific content.

## Required top-level fields

| Field | Meaning |
|---|---|
| `case_id` | Actual case identifier; do not invent one when the official case is available. |
| `source_pdf` | Actual source PDF path, relative to the authored spec or absolute. |
| `template` / `presentation` | Real PPTX/POTX template path. `template` is the normal key. |
| `starting_deck` | Actual starting deck when supplied. If present, it is the editing base; equal target/source slide counts enable index-by-index rewrite. |
| `target_slide_count` | Exact official slide count (`slide_count` is accepted as an alias). Must equal `len(slides)`. |
| `language`, `audience`, `time_minutes` | Official communication constraints (`time` is an alias). These guide selection and are recorded in the plan. |
| `font_policy` | `font_family`, `title_pt`, `body_pt`, `caption_pt`. Defaults: Arial, 30, 20, 18. |
| `official_font_rules` | Optional official `title_min_pt` and `body_min_pt`; defaults are 26 and 18. No automatic shrink occurs. |
| `output_contract` | Copy the actual dynamic contract object/list when available. Finalization still reads the original case directly. |
| `slides` | Exactly the requested number of slide objects. |

Relative paths are resolved against the authored spec. The builder freezes resolved paths and hashes in output `deck_spec.json`/`run.json`, so verification and reruns do not accidentally resolve against the output directory.

## Slide object

```json
{
  "title": "A concise claim-bearing title",
  "claim": "One explicit central claim; not a list of unrelated claims",
  "bullets": ["Short support 1", "Short support 2"],
  "layout": {"index": 1, "name": "Title and Content"},
  "evidence": [],
  "assets": [],
  "notes": {
    "transition": "How the previous page leads here and where the talk goes next",
    "emphasis": "What to stress, qualify or distinguish aloud",
    "supplemental_evidence": "Additional source detail for likely questions"
  }
}
```

- `title`, `claim`, `language`, audience and time are not decorations: select and sequence slides around one research problem, its method, strongest evidence and limitations.
- One to eight nonempty bullets are allowed. Eight is a hard guard, not a target. Length/height estimation rejects overflow; it never deletes content or miniaturizes text.
- `layout.index` is the global zero-based layout index in master order reported by inspection. `name` may disambiguate and must agree with `index`.
- Equal-count starting-deck rewrites must request the layout already related to each indexed slide. New slides may choose any real inventoried layout with title and body/object placeholders.
- All notes fields are required. Copying visible wording is rejected. Notes are not counted as visible slide content.
- `figures` is accepted as an alias for `assets`.

## Evidence object

Every slide must have at least one evidence object, and every evidence object needs an exact quote.

```json
{
  "page": 2,
  "kind": "figure",
  "section": "Results",
  "figure": "Figure 1",
  "table": null,
  "verbatim_quote": "Figure 1. The complete original caption copied from this page.",
  "source_bbox": [60, 230, 550, 540],
  "status": "verified_visual"
}
```

- `page`: 1-based physical PDF page index, not a printed Roman/Arabic label. Exact quotes are checked on this page.
- `kind`: `text`, `section`, `data`, `figure`, `table`, `equation`, `schematic`, `experimental_data`, `image` or `chart`.
- Identity: include the applicable `section`, `figure`, and/or `table`. Do not cite a figure number inferred only from a caption candidate.
- `verbatim_quote`: contiguous original text from the cited page. NFKC normalization and whitespace collapsing are allowed; wording, digits, signs and units are not changed.
- `source_bbox`: `[x0, y0, x1, y1]` in PDF points, origin at the page's top left. Use actual page/block inspection and a rendered source page. It must lie inside the page.
- Text evidence normally uses `status: text_verified`. Nontext evidence requires one of:
  - `verified_visual`: you inspected the real region and provide a valid bbox; an asset may reference it.
  - `partial`: some visual identity/content is unresolved; no asserted asset is allowed.
  - `unavailable`: visual cannot be extracted/verified; the run stays partial and no replacement image is invented.

For displayed source figures/tables, the crop must include the declared figure/table number and real full caption, not just a visually similar plot. Blank regions and wrong-number regions are rejected. A single asset is one contiguous page clip. Clips are rendered at 300 DPI and embedded without changing source pixels.

## Asset object and visual semantics

```json
{
  "evidence_index": 0,
  "crop_bbox": [60, 230, 550, 540],
  "kind": "experimental_data"
}
```

- `evidence_index` indexes this slide's `evidence` array and must refer to verified nontext evidence.
- `kind` is mandatory and must be `experimental_data`, `schematic`, `synthetic_data`, or `other_source_visual`.
- A schematic cannot be relabelled experimental data, or experimental evidence relabelled a schematic. `synthetic_data` is reserved for explicitly synthetic examples, never a real paper result.
- If both evidence and asset boxes are supplied, use the same actual crop. Multiple assets are stacked in the available source-visual column; insufficient height is an error rather than overlap or clipping.
- Original figure pixels are necessarily raster; titles, bullets and editable source/classification labels are real PowerPoint text shapes. The builder does not make source chart data editable or redraw diagrams.

## Numeric and unit audit

Every numeric token in title, claim and bullets must have an exact normalized match on at least one cited evidence page. Recognized measurements additionally require the number-unit string to match, including examples such as `80 ms`, `33.3%`, `2.5 °C`, `10 mg`, `5 eV`, and `20 kg`. Source figure numbers printed on a slide come from the evidence record; they are not independent scientific values.

This is deliberately strict: if a value exists only inside an unsearchable image, mark the limitation and do not claim a validated textual locator. Do not paraphrase `80 ms` as `0.08 s`, change rounding, or infer a percentage that is absent from the source.

## Build and verification products

The builder writes `presentation.pptx`, `evidence-map.json`, `slide-plan.json`, `font-template.json`, `changes.json`, initial `result.json`, `run.json`, frozen `deck_spec.json`, `rerun.py`, and only real source clips under `assets/`.

Rerun from a different output directory:

```bash
python OUTPUT_DIR/rerun.py --skill-dir /skills/weekly-skill --out REBUILT_DIR
```

The verifier must be run after every rebuild. OCR prose, theme preservation, evidence presence and successful package export do not establish scientific quality. Visual PNG inspection and a full-paper scientific review remain required.
