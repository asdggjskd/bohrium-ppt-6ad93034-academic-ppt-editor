---
name: academic-ppt-editor
description: Use when asked to generate, adapt, compress, retarget, translate, or reorder an editable academic slide deck from supplied papers, research materials, a template, or a starting PPTX. Preserves page-level evidence, speaker notes, localized diffs, rollback versions, and rendered previews. Not for standalone literature reviews or unsupported scientific illustration.
---

# Evidence-bound academic presentation

One process handles one case. `pages.json` is the only content source; the renderer fills the real template, writes notes, exports previews, and checks evidence. Never edit the PPTX or master directly.

## Run this sequence
1. Read `/input/task.md` and `/input/case.json`, then run once:
   `python3 /skills/weekly-skill/run.py --case /input/case.json --out /app/output --work /app/work --stage prepare`
2. Read `/app/work/pages.json` (evidence-bound draft), `/app/work/source_text.json`, `/app/work/case_context.json`, `/app/work/figure_map.json`, and `/app/output/layout_map.json`. For PDF sources, `figure_map.json` lists real figure rectangles in PDF points with nearby caption text, and `/app/work/source_pages/` holds rendered original pages for visual confirmation.
3. Improve the draft in place; do not restart from an empty outline. Keep its page ids, evidence locators and same-page figure bindings unless you have a source-based reason to change them. Follow `schema/pages.schema.json` and the per-role skeletons in `templates/page_archetypes.json`.
4. Write `/app/work/contract_values.json` for any `output_contract` key whose value is not a deck artifact (exact key/value object). Unknown values stay in `missing_information`.
5. Finalize:
   `python3 /skills/weekly-skill/run.py --case /input/case.json --out /app/output --work /app/work --stage finalize --reason "<reason>"`
6. Read `/app/output/result.json` and the PNG previews. For every failed `evidence`, `number`, `visual`, `text_overflow`, `layout_*` or `slide_count` check, fix `pages.json` (or an operations file) and rerun step 5. Two repair passes are usually enough; delete or downgrade an unverifiable claim rather than inventing support for it.
7. For an existing deck, start from `/app/work/starting_pages.json`, keep its layout names, and pass edits with `--operations ops.json` using `update_page`, `insert_page`, `delete_page`, `move_page`, `replace_pages`, `set_meta`. Rollback: `--stage rollback --version N --reason "<reason>"` creates a new auditable version. Complete command sequences are in `examples/WORKFLOWS.md`; `RUBRIC.md` maps each requested output to its verification evidence.

## Page quality the renderer cannot decide for you
- One claim per page; title states the claim or the section, not "Slide 3". Keep the arc: problem, method, results, limitations, conclusions; add only roles the source supports.
- Condense source sentences into 3-5 short bullets (target <= 25 words each) instead of pasting paragraphs. Keep every measured value, unit, condition and qualifier verbatim; never round, extrapolate or merge unequal conditions.
- Order results by the question they answer, and say in the notes why the next page follows. Notes are spoken narration plus limits of the evidence, not a copy of the bullets.
- Prefer an original `source_figure` for microscopy, spectra, model diagrams and annotated plots. Redraw as `chart` only when categories and every series value are literally present in the cited table/text; bitmap-only values must stay as the original figure and be recorded as not redrawable.
- The draft already derives an editable column chart when several sentences state the same metric in the same unit under different conditions. Verify those values against the quotes and keep the chart only if it answers the page's question; otherwise delete it. Never widen a derived series with values from elsewhere.
- Auto-placed visuals are assigned separate slots. If you declare `left/top/width/height` yourself, keep boxes and caption bands disjoint: `layout_visual_overlap` fails when two visuals cover each other.
- Keep the requested language, audience, slide count and template. If the template lacks a slot, put the content in the body instead of creating a new master.
- Evidence per content page: `{file,page|slide|row|line|field,quote}` with a quote that occurs at that locator. Every displayed measured number must occur in that page's own evidence quotes; figure/table/page labels are locators, not measurements.

## Validation and honest status
- Deliverables: editable `deck.pptx`, `deck.pdf` plus per-page PNGs (or explicitly labeled non-PPTX-fidelity previews when no Office renderer exists), `pages.json`, `outline.json` (with per-page `planned_seconds` when a talk duration is requested), `evidence_map.json`, `data_map.json`, `layout_map.json`, `figure_map.json`, `diff.json`, `versions/`, `change_log.json`, `probe.json`, `run_log.json`, `result.json`.
- `run_log.json` records the exact invocation and the package SHA-256; use it to prove which Skill version produced a result. `verification_summary` and `evidence_coverage` in `result.json` provide a compact review index without changing the underlying checks.
- `result.json` mirrors every original `output_contract` key at the root and keeps `parse.status` separate from `case_status`. Only real checks yield `complete`; renderer absence, unresolved contract fields, missing evidence or failed layout checks give an honest `incomplete`/`blocked` result with reasons.
- Rerunning finalize with unchanged `pages.json` reuses the version; a changed page source creates a new version with a per-page diff.

## Failure modes
- Missing input or unreadable source: record `missing_information`, keep other artifacts, report `blocked`.
- Missing figure, bitmap-only data, insufficient slots, missing font, slide-count overflow or export failure: state the limitation and the fallback used; never substitute generated imagery or guessed values.
- Budget: 900 seconds and 64 model requests per case. Save early, keep reading passes short, and reserve time for one finalize plus repairs.
