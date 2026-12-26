# Failure diagnostics and recovery

## Diagnosis order

1. `result.json` missing or lacking `output_contract` keys → run `python scripts/contract.py --case /input/case.json --out /app/output` first.
2. `status=blocked` → inspect `/app/work/materials_index.json`: if `template_path` is null, the input package has no recognizable `.potx`/`.pptx` template. Check `case.json` / `task.md` for explicit paths; the Skill never guesses from parent directory names alone.
3. `template_parts_identical=false` → `presentation.pptx` canonical master/layout/theme XML hashes differ from the template. Do not hand-edit the PPTX package; rebuild via `scripts/build.py` on the original template. C14N is used so harmless `<a:t/>` vs `<a:t></a:t>` serialization differences do not create false positives.
4. `font_below_floor` / `title_lines_exceeded` → condense bullets or split the page in `deck_plan_agent.json`. Never lower `hard_min_body_pt` (14) or `hard_min_caption_pt` (10) to hide overflow.
5. `image_aspect_distortion` → confirm `images[].path` exists and is a real image; `build.py` uses `_contain_fit` with source pixel ratio. Do not resize by setting both width and height manually.
6. `footer_missing` or `batch_footer_rect_not_uniform` → confirm the layout's `dt`/`ftr`/`sldNum` placeholders were restored (`layout_log.json` → `chrome_restored`); avoid mixing template footer placeholders with manual footer textboxes on only some pages.
7. `render.status=no_renderer` → LibreOffice/soffice is absent in this environment. Keep `presentation.pptx`, `verification.json`, `consistency_report.json` and `result.json`; set `status=partial` and record `run_failed`. Never fabricate a PDF or pass an SVG off as a render.
8. `visible_text_audit.missing` → the PDF text layer lacks a planned title. Inspect `rendered/slide-*.png` for tofu boxes, clipped text or missing fonts; switch to an installed CJK font only if the theme lacks one, and record the deviation.

## Known OOXML pitfalls avoided by this implementation

- `python-pptx` `slides.add_slide(layout)` omits `dt`, `ftr` and `sldNum` placeholders. `_restore_chrome` deep-copies them from the layout with native `a:fld type="slidenum"`.
- New shape `cNvPr` ids must be unique across ALL descendants of `spTree` (including the root `cNvPr id=1`), otherwise LibreOffice refuses to load the file.
- Template sample slides are preserved and `template_sample_slides` is recorded as an offset; planned slides align to `output_slide_no = offset + plan_no`.
- Output directory keeps exactly one `.pptx`; comparison baselines are written to `/app/work/baseline.pptx`.
- Auto-size is disabled; overflow is resolved by the font ladder plus moving bullets to speaker notes, with explicit deviation records.

## Recovery without losing evidence

Re-running `scripts/run.py` is idempotent: it reuses the skeleton, rebuilds `presentation.pptx` from the original template, regenerates every report from the actual output, and never overwrites input material. If an Agent-authored plan fails validation, delete `/app/work/deck_plan_agent.json` and re-run to restore the conservative auto-plan.
