# Synthetic installation example (illustrative only)

`case.json` and `source.md` in this directory are **synthetic, non-empirical interface fixtures**. Their numbers are invented solely to test parsing, evidence binding and packaging; they are NOT official cases, NOT answers, NOT whiteboards and NOT benchmark results.

Because the submission package is text-only, this directory does not ship a binary `.pptx` template. To smoke-test the full pipeline locally, place any `.pptx` template in this directory (or pass `--template` to `scripts/build.py`), then run:

```bash
python "$SKILL/scripts/run.py" --input "$SKILL/examples/synthetic" \
    --out /app/work/example-out --work /app/work/example-work
```

Expected illustrative outputs: `presentation.pptx`, `result.json`, `verification.json`, `consistency_report.json`, `deviations.json`, `page_evidence_mapping.json`, `speaker-notes.md` and (when LibreOffice is installed) `presentation.pdf` + `rendered/slide-*.png`.

The real three-case evidence and baseline comparison are produced by the platform at evaluation time from the actual submitted Skill.
