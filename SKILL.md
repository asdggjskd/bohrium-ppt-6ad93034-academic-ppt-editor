---
name: academic-ppt-editor
description: Use when asked to generate, adapt, compress, retarget, translate, or reorder an editable academic slide deck from supplied papers, research materials, a template, or a starting PPTX. Preserves page-level evidence, speaker notes, localized diffs, rollback versions, and rendered previews. Not for standalone literature reviews or unsupported scientific illustration.
---

# Evidence-bound academic presentation

## Workflow
1. Read `/input/case.json`, `/input/task.md`, and every actual input file. Never infer scientific content from a filename, domain label, or prior knowledge. Run `python3 /skills/weekly-skill/run.py --case /input/case.json --out /app/output --work /app/work --stage prepare` once; this writes `probe.json`, source text/inventory, starting-deck pages when present, and `layout_map.json`.
2. Read `/app/work/source_text.json`, `/app/work/case_context.json`, `/app/work/figure_map.json`, `/app/work/source_previews.json`, `/app/work/starting_pages.json` if present, and `/app/output/layout_map.json`. `figure_map.json` gives real PDF point rectangles, raster/vector kind and nearby caption text per page; `source_pages/` holds rendered original pages. Inspect both before choosing a crop, and when notation, table layout, or template roles need visual confirmation.
3. Replace `/app/work/pages.json` with a scientific narrative following `schema/pages.schema.json`. Give each page one claim, a narrative role, concise slots, non-empty speaker notes with transitions, and verbatim evidence. Preserve the exact audience, language, time, and slide-count constraints. The automatically written extractive draft is only a fallback, not an adequate final synthesis.
4. Every content page needs evidence `{file,page|slide|row|line|field,quote}`; the quote must occur at that locator. Every displayed number must occur in that page's evidence quotes. Distinguish results, limitations, and uncertainty; never round or complete missing values.
5. Use `source_figure` with a real PDF file/page and an optional `rect` in PDF points taken from `figure_map.json` (verified against the rendered page), or an existing image. Use native `chart` only with source-bound categories, series values, and `source` mappings. Never use generated imagery, placeholders, invented curves, or decorative substitutes for missing results.
6. For an existing deck, start from `starting_pages.json`, retain its template/layout names, and express edits as operations in a JSON file: `update_page`, `insert_page`, `delete_page`, `move_page`, `replace_pages`, or `set_meta`. Edit only page-source JSON, never the PPTX or master directly.
7. Mirror every original `output_contract` key. Semantic deck fields are inferred; write any additional case-specific values to `/app/work/contract_values.json` as an exact key/value object. Unknown required values must remain `missing_information`.
8. Finalize with `python3 /skills/weekly-skill/run.py --case /input/case.json --out /app/output --work /app/work --stage finalize --operations <operations.json> --reason "<reason>"`; omit `--operations` for initial generation. Inspect all PNG pages, `result.json`, `evidence_map.json`, `diff.json`, and `render.json`. Correct only `pages.json` or operations and rerun.
9. To roll back, run the same entry point with `--stage rollback --version N --reason "<reason>"`; this restores that page source and creates a new auditable rendering. Save partial outputs early and stop before the case budget is exhausted.

## Validation
- `result.json` contains `case_id`, all original contract keys at the root, separate `parse.status` and `case_status`, honest sources, uncertainty, and change records.
- At least five evidence items across a normal deck; every quote matches its locator and every displayed measured number occurs in that page's evidence quotes. Figure, table, and page labels are locators, not claims. Every page has notes; roles, order, and slide count satisfy the task.
- `deck.pptx` opens and remains editable; `pages.json` is the sole content source. `outline.json`, `data_map.json`, `layout_map.json`, and per-version diffs support independent review.
- LibreOffice export yields `deck.pdf` plus non-blank per-page PNGs. Check clipping, overflow, image aspect, fonts, footers, and page numbers. Do not enable auto-fit or alter the master.
- Only actual checks determine `complete`; renderer absence, unresolved contract fields, missing evidence, or failed layout checks produce an honest partial/blocked result.

## Failure modes
- Missing required input or unreadable source: record `missing_information`, set blocked, and preserve other usable artifacts.
- Missing figure or bitmap-only values: cite the original figure without inventing data; record any unavailable requested redraw.
- Font missing: use a discovered metric-compatible font and record substitution; do not override an inherited template theme unnecessarily.
- Renderer unavailable: retain PPTX and labeled page-source previews, but leave PPTX fidelity incomplete.
- Budget: 900 seconds and 64 model requests per case; one case per process, incremental saves, no external APIs.
