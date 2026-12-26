# Runtime contract, page schema and evidence rules

## Runtime paths

| Path | Role |
|---|---|
| `/input/case.json` | Authoritative case object: `case_id`, `task_instruction`, `output_contract`, optional constraints and material hints |
| `/input/task.md` | Human-readable task brief, audience/time/slide constraints |
| `/app/work` | Read-only scratch plus intermediate JSON/PDF/PNG; baseline deck lives here |
| `/app/output` | Final deliverables: `presentation.pptx`, `presentation.pdf`, `rendered/slide-*.png`, `result.json`, `verification.json`, `consistency_report.json`, `deviations.json/.md`, `page_evidence_mapping.json`, `speaker-notes.md`, `evidence-map.md`, `template_catalog.json`, `layout_log.json`, `audit_evidence.json`, `gain.json`, `office-render.json` |
| `/skills/weekly-skill` | Installed Skill root (`SKILL.md`, `scripts/`, `assets/`, `references/`, `examples/`) |

## `result.json` contract discipline

`scripts/contract.py` mirrors `output_contract` (dict, list of strings, or list of `{name,type}` objects, plus `outputContract` alias) at the TOP level of `result.json`. `case_id` is taken from `case_id` / `caseId` / `id` / `caseID` (including nested `case` / `metadata` / `meta` / `input`); it is never guessed from filenames. Every field is either bound to a produced artifact or given a type-preserving placeholder with an entry in `null_reasons` and `output_contract_unmapped`. The skeleton is written before any material processing, so an interrupted run still leaves a parseable, contract-shaped result.

Status values: `complete` (template parts identical, all checks pass, real PDF/PNG render), `partial` (usable pptx but render unavailable or advisory warnings), `blocked` (required input/template missing so no valid deck can be built), `failed` (exception before usable deliverable). Advisory findings such as ungrounded numbers or font substitution are recorded in `uncertainty` and `deviations` rather than silently inflating status.

`uncertainty` entries use exactly three categories: `material_missing` (inputs absent/unreadable/no case_id), `cannot_judge` (degradable ambiguity such as missing layout, font, overflow moved to notes, numeric not grounded), `run_failed` (dependency/script/export failure).

## Agent page-plan schema (`/app/work/deck_plan_agent.json`)

```json
{
  "title": "Presentation title from source",
  "audience": "research audience",
  "duration_minutes": 10,
  "max_slides": 10,
  "slides": [
    {
      "id": "s01",
      "role": "title|problem|method|results|limitations|conclusion|backup",
      "title": "Page title (<= 2 lines)",
      "claim": "One primary claim supported by this page's evidence",
      "bullets": ["Short verbatim or faithful point", "Another point"],
      "table": {"columns": ["Metric", "Value"], "rows": [["Accuracy", "0.91"]]},
      "images": [{"path": "/app/work/deck-images/s03_abc123.png",
                  "caption": "Figure 1 from source paper",
                  "figure_ref": "Fig. 1"}],
      "evidence": [{"eid": "e1", "quote": "verbatim source sentence",
                    "locator": "page 3 / lines 42-45 / starting deck slide 3",
                    "source": "paper.pdf"}],
      "notes": {"transition": "why this page follows the previous one",
                "emphasis": "what to stress while speaking",
                "limits": "scope boundary of this claim"}
    }
  ]
}
```

`template_layout` and `rule_map` may be omitted: `scripts/plan.py` fills them from `template_report.json` so `template_original` always comes from measured probe values. Optional `claim_evidence` (`{eid, quote, locator, source}`) binds the primary claim; `claims[]` may carry `{eid, kind, text|label/value/display/unit, evidence, asset_refs}`; `attribution` states source ownership. `images[].path` must be an existing image file: for paper-only cases use `/app/work/figures_index.json` entries extracted from real PDF pages (`figure_mode=page_render` or `caption_crop`); for starting-deck migration use the exact `image.path` written by `inputs.py`, whose SHA-256 is preserved. `notes` must not duplicate whole slide paragraphs; full verbatim evidence is appended to PPTX speaker notes automatically.

## Page-level `rule_map` (per slide, embedded in result.json)

```json
{
  "no": 3, "role": "results", "layout": "Two Content",
  "placeholders_used": [{"idx": 0, "type": "TITLE"}, {"idx": 1, "type": "BODY"}],
  "template_original": {"slide_layout": "Two Content", "slide_size_in": {"width": 13.333, "height": 7.5},
    "title_placeholder": {"idx": 0, "type": "TITLE", "rect_in": {...}},
    "content_placeholders": [...], "theme_font_major": {"latin": "...", "ea": "..."},
    "theme_accent1": "#...", "footer_inherited": true},
  "applied": {"title": "...", "body": "...", "figure": "...", "fonts": "...", "colors": "...", "footer": "..."},
  "rationale": "Layout chosen from template_report.json for role ...",
  "inheritance": "real|real_plus_textbox_fallback|standalone_fallback"
}
```

`scripts/audit.py` independently re-reads the final PPTX and compares `slide_layout`, placeholder geometry, theme inheritance, font sizes, image ratio and footer uniformity against this map; mismatches become `deviations`.

## Grounding rules

Every numeric token and figure/table label (`Fig. 3`, `Table 2`, `图 1`, `表 2`) appearing in generated slide text must appear verbatim in that page's evidence quotes or the extracted source text. `audit.py` reports per-slide `grounding.gate` (`pass` / `warn_not_found`) plus `ungrounded_numbers` and `ungrounded_captions`. Template chrome (`DATE`, `FOOTER`, `SLIDE_NUMBER`) is excluded from content checks so page numbers and template dates never cause false positives.
