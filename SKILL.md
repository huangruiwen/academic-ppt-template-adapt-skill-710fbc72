---
name: academic-ppt-template-adapt
description: Adapt an academic paper or existing slide deck into a target PowerPoint template with real master/layout/theme inheritance, evidence-bound page claims and speaker notes, a conservative font/spacing ladder, aspect-preserving figures, whole-deck batch consistency, and real PDF/PNG export checks. Use when asked to apply or adapt an academic PPT template, migrate slides to a new template, fix overflow/font/colour/figure/footer consistency across a deck, or verify that a template was genuinely applied. Not for decorative slides, scientific figure redrawing, or rewriting a paper.
---

# Academic PPT Template & Format Adaptation

The evaluator checks three things: **the specified template is genuinely applied** (master/layout/theme/placeholder inheritance is verifiable), **each page's content and figures match the source material**, and **the whole deck plus its export can be reproduced and checked page by page**. This Skill produces a real editable `.pptx` plus evidence and verification records; it does not fabricate scientific data, substitute prepared answers, or redraw paper figures.

Runtime contract: `/input/case.json` and `/input/task.md` are the inputs; work in `/app/work`; final editable artifacts, previews and `result.json` belong in `/app/output`. The Skill is installed at `/skills/weekly-skill`. Budget: 64 model requests / 900 s / 16384 tokens per response.

## Execution protocol (highest priority)

1. **First response**: read `/input/case.json` and copy every `output_contract` field name verbatim together with `case_id`. Never rename or drop a field.
2. **Immediately run the single-entry pipeline** (it writes the contract-shaped `result.json` skeleton BEFORE any heavy work):
   ```bash
   export SKILL=/skills/weekly-skill
   export PYTHONUTF8=1
   mkdir -p /app/work /app/output
   find /input -maxdepth 4 -type f -print
   python "$SKILL/scripts/run.py" --input /input --out /app/output --work /app/work \
       --deadline-seconds 700
   ```
3. **Breadth first, then mandatory content refinement**: the first run already yields a full low-spec deck, `result.json`, evidence map, audit and render. **Do not stop there**: read `/app/work/materials_index.json`, `/app/work/template_report.json`, `/app/work/figures_index.json` and `/app/work/deck_plan.json`, author `/app/work/deck_plan_agent.json` with an evidence-grounded main line and page-level claims (verbatim `quote`/`locator`/`source`, figure/table bindings, non-repetitive speaker notes), then re-run `run.py --agent-plan /app/work/deck_plan_agent.json`. Only skip refinement if the budget circuit breaker triggers. Do not perfect one page before completing the deck.
4. **Budget circuit breaker**: at 48 requests or 700 s, stop new work, keep the current `presentation.pptx` and `result.json`, and set status honestly to `partial`. A complete 80%-quality deliverable beats an unfinished 40% one.
5. **Write validation**: before and after any manual edit of `result.json`, verify it parses with Python `json.load` and that every `output_contract` field is still present.
6. **Failure still writes result.json**: missing material, unreadable template, missing renderer and script errors are recorded separately in `uncertainty` (`material_missing` / `cannot_judge` / `run_failed`) with a truthful `status` (`complete` / `partial` / `blocked` / `failed`).

## Linear workflow (what `run.py` does, and what you must verify)

### Step 1 — Contract & input discovery
`scripts/contract.py` writes the skeleton with all original `output_contract` fields. `scripts/inputs.py` discovers files by **filename + content** (not by path substring), distinguishes target template (`.potx`/`.pptx`), starting deck, papers (`.pdf`/`.md`/`.txt`/`.docx`) and figures, and writes `/app/work/materials_index.json` and `/app/work/source_text.txt` with verbatim locators (PDF page, line range, slide number) and SHA-256 hashes. Read the actual files; do not assume content from labels.

### Step 2 — Template probe & figure extraction
`scripts/template_probe.py` reads the real master/layout/placeholder structure, slide size, theme fonts (`majorFont`/`minorFont` × latin/ea/cs), theme colour scheme, `dt`/`ftr`/`sldNum` placeholders, sample slides and role-to-layout recommendations into `/app/work/template_report.json` (copied to `/app/output/template_catalog.json`). Every adaptation decision must cite these **measured** values; never invent template rules. `scripts/extract_figures.py` renders real source PDF pages around detected `Figure/Fig./图` captions (cropping with PyMuPDF when available, otherwise `figure_mode=page_render`) into `/app/work/figures_index.json` with `page`, `figure_ref`, `caption` and SHA-256; extracted figures are bound to result/method slides with contain-fit and caption evidence. Never draw a replacement chart or invent data.

### Step 3 — Evidence-bound page plan (Agent refines content)
`scripts/plan.py` builds a conservative page plan (title → problem → method → results → limitations → conclusion, or one slide per starting-deck slide) and attaches a machine-generated `rule_map` to **every** page: `template_original` (copied from `template_report.json`), `applied`, `rationale`, `inheritance`. It also emits `font_color_layout_mapping`, `claim_evidence`, `claims[]` and `attribution`. Each page carries at least one `{eid, quote, locator, source}` evidence entry; numbers and figure/table labels must appear verbatim in the cited source.

**Mandatory Agent refinement**: write `/app/work/deck_plan_agent.json` containing `{"title": ..., "slides": [{"id": "s01", "role": "title|problem|method|results|limitations|conclusion", "title": ..., "claim": ..., "claim_evidence": {"eid": "e1", "quote": "...", "locator": "...", "source": "..."}, "bullets": [...], "claims": [{"eid": "c1", "kind": "qualitative|quantitative", "text": "...", "evidence": {...}, "asset_refs": ["Fig. 1"]}], "table": {"columns": [...], "rows": [...]}, "images": [{"path": ..., "caption": ..., "figure_ref": "Fig. 1"}], "evidence": [...], "notes": {"transition": ..., "emphasis": ..., "backup": ..., "limits": ...}}]}`. Use only verified quotes from `/app/work/source_text.txt` and real image paths from `/app/work/figures_index.json` or `/app/work/deck-images/`; never invent numbers; `run.py` fills missing `rule_map` and `template_layout` from the probe report. Respect `max_slides` and audience/time from `case.json`/`task.md`; cut method detail before cutting results or limitations. Each page has ONE primary claim distinct from its title, supported by a verbatim quote, and speaker notes add transitions/emphasis/limits rather than repeating slide text.

### Step 4 — Build with real inheritance
`scripts/build.py` opens a copy of the target template as the base package so master/layout/theme parts remain canonically XML-identical (C14N), adds slides on real layouts via `slides.add_slide(layout)`, restores `dt`/`ftr`/`sldNum` placeholders that python-pptx drops (with collision-free `cNvPr` ids and native slide-number fields), fills placeholders, and adds native tables, contain-fit pictures and non-repetitive speaker notes carrying full evidence locators. Theme fonts/colours are **inherited** (no explicit run font name) unless the template declares none. Font ladder: 32/28/24/20/18/16/14/12/10 pt; body floor **14 pt**, caption floor **10 pt**, title ≤2 lines, contrast ≥4.5:1. Overflow steps down the ladder to the floor, then moves remaining bullets to speaker notes and logs `overflow_moved_to_notes`; auto-shrink is disabled. Only `presentation.pptx` is kept in `/app/output` (any baseline deck stays in `/app/work`).

### Step 5 — Independent read-back, render, finalize
`scripts/audit.py` re-opens the produced PPTX and writes `verification.json`, `consistency_report.json`, `deviations.json/.md`, `page_evidence_mapping.json`, `speaker-notes.md`, `evidence-map.md`, `audit_evidence.json` and `gain.json` (same-plan no-template baseline in `/app/work`). It checks template part hashes, per-slide inheritance chains, rule_map agreement, numeric/figure grounding, font floor, image aspect ratio (≤3% error), title/footer batch uniformity and speaker notes. `scripts/render.py` exports real PDF and per-slide PNG with LibreOffice headless, audits page count, PDF-visible text and embedded fonts (`pdffonts`), and records `no_renderer` honestly when the backend is absent. Finally `scripts/contract.py` writes `/app/output/result.json` with `case_id`, `status`, all original `output_contract` fields, embedded `template_rule_map`, `font_color_layout_mapping`, `evidence_map`, `render`, `verification`, `audit_evidence`, `fit_match_rate`, `gain`, `sources`, `uncertainty` and `change_records`.

## Exception handling

| Situation | Handling |
|---|---|
| Template missing / corrupt | Probe error recorded; standalone academic layout fallback; `status=blocked` or `partial`; `uncertainty` states template unavailable |
| Layout or placeholder missing | Textbox fallback at template title/body band; `inheritance=real_plus_textbox_fallback`; never claim real inheritance |
| Text overflow | Step down font ladder to 14 pt floor, then move bullets to notes; never shrink below floor or clip silently |
| CJK/Latin font missing or PDF substitution | Theme fonts inherited; `pdffonts` audit records substitution; if PNG shows tofu boxes, switch to an installed CJK font and record the change |
| Figure source unusable | Render the source PDF page as an image with `page_render` mode; never substitute a placeholder chart |
| Figure/table overlap or distortion | Contain-fit with aspect ratio preserved; figure above table; audit flags any >3% ratio error |
| Footer/date/page number lost | Restored from layout/master with native `a:fld type="slidenum"`; batch check verifies uniform rectangles |
| Export backend absent | `render.status=no_renderer`, `status=partial`; PPTX and all audits remain valid |
| Dependency missing | `python-pptx==1.0.2` + `Pillow` + `lxml` (stdlib otherwise); record `run_failed` and keep skeleton |

## Minimal synthetic example (illustrative, not an official case)

See `examples/synthetic/` for a synthetic `case.json` and `source.md` (explicitly non-empirical). Run the pipeline against them to check installation:

```bash
python "$SKILL/scripts/run.py" --input "$SKILL/examples/synthetic" \
    --out /app/work/example-out --work /app/work/example-work
```

The example output is illustrative only; official three-case results and baseline comparisons are generated by the platform. Technical checks (hash identity, font floor, aspect ratio, batch geometry) do not certify scientific correctness.

## Self-check before finishing

- [ ] `result.json` parses, has `case_id` and every `output_contract` field; no unexplained nulls
- [ ] `/app/output` contains exactly one `.pptx` (`presentation.pptx`), plus real PDF/PNG when a renderer exists
- [ ] `template_parts_identical=true` and every generated slide's `rule_map`/`inheritance` cites real probe values
- [ ] `verification.json`, `consistency_report.json`, `deviations.json`, `page_evidence_mapping.json`, `speaker-notes.md`, `office-render.json` exist
- [ ] Numeric/figure grounding gate passes; `status`, `uncertainty` and `change_records` reflect actual runs
