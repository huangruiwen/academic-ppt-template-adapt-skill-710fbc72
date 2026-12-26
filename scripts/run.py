#!/usr/bin/env python3
"""Single-entry deterministic pipeline for academic PPT template adaptation.

Writes the contract-shaped result.json skeleton FIRST, then discovers inputs,
probes the template, builds an evidence-bound plan (merging an optional
Agent-authored deck_plan_agent.json), builds the real-inheritance PPTX,
audits by independent read-back, renders PDF/PNG, and finalizes result.json.
Any exception still leaves an honest, contract-shaped result.json.

Usage:
  python scripts/run.py --input /input --out /app/output --work /app/work
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(HERE))

import audit as AUDIT  # noqa: E402
import build as BUILD  # noqa: E402
import contract as C  # noqa: E402
import extract_figures as FIG  # noqa: E402
import inputs as INP  # noqa: E402
import plan as PLAN  # noqa: E402
import render as RENDER  # noqa: E402
import template_probe as PROBE  # noqa: E402
from common import load_json, now_iso, save_json  # noqa: E402


def _copy_reports(work: Path, out: Path) -> None:
    names = ["verification.json", "consistency_report.json", "deviations.json",
             "deviations.md", "page_evidence_mapping.json", "speaker-notes.md",
             "evidence-map.md", "template_catalog.json", "layout_log.json",
             "gain.json", "audit_evidence.json", "template_report.json",
             "materials_index.json", "deck_plan.json", "render_report.json",
             "figures_index.json"]
    for n in names:
        src = work / n
        if src.is_file():
            shutil.copyfile(src, out / n)


def _enforce_single_pptx(out: Path, keep: Path) -> list[str]:
    removed = []
    for p in sorted(out.glob("*.pptx")):
        if p.resolve() != keep.resolve():
            p.unlink()
            removed.append(str(p))
    return removed


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--input", default="/input")
    ap.add_argument("--case", default=None)
    ap.add_argument("--task", default=None)
    ap.add_argument("--out", default="/app/output")
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--agent-plan", default=None)
    ap.add_argument("--policy", default=None)
    ap.add_argument("--deadline-seconds", type=float, default=0.0,
                    help="absolute wall-clock budget guard; 0 disables")
    ap.add_argument("--skip-baseline", action="store_true")
    args = ap.parse_args()
    t0 = time.time()
    inp, out, work = Path(args.input), Path(args.out), Path(args.work)
    case_path = Path(args.case) if args.case else inp / "case.json"
    task_path = Path(args.task) if args.task else inp / "task.md"
    out.mkdir(parents=True, exist_ok=True)
    work.mkdir(parents=True, exist_ok=True)
    case = load_json(case_path, {}) or {}
    task_text = task_path.read_text(encoding="utf-8", errors="replace") if task_path.is_file() else ""
    # 1. Skeleton FIRST
    C.skeleton(case, out)
    state = {
        "case_id": C.extract_case_id(case), "status": "in_progress",
        "sources": [], "uncertainty": [], "change_records": [],
        "budget": {"start": now_iso(), "deadline_seconds": args.deadline_seconds},
    }
    uncertainty: list[dict] = state["uncertainty"]
    changes: list[dict] = state["change_records"]

    def step(name, detail=None):
        changes.append({"time": now_iso(), "step": name, "detail": detail or {}})
        save_json(work / "pipeline_state.json", state)

    def time_left() -> float | None:
        if not args.deadline_seconds:
            return None
        return max(0.0, args.deadline_seconds - (time.time() - t0))

    def finalize(status: str):
        state["status"] = status
        state["budget"]["elapsed_seconds"] = round(time.time() - t0, 2)
        state["change_records"] = changes
        state["uncertainty"] = uncertainty
        C.finalize(case, state, out)
        save_json(work / "pipeline_state.json", state)

    try:
        policy = load_json(args.policy) or load_json(ROOT / "assets" / "layout-policy.json") or {}
        step("discover_inputs")
        idx = INP.build_index(inp, case, work)
        sources = []
        for p in idx.get("papers", []):
            sources.append({"path": p["path"], "sha256": p["sha256"], "role": "paper"})
        if idx.get("template_path"):
            sources.append({"path": idx["template_path"], "sha256": PROBE.probe(Path(idx["template_path"])).get("sha256"),
                            "role": "target_template"})
        if idx.get("starting_deck_path"):
            sources.append({"path": idx["starting_deck_path"], "sha256":
                            (idx.get("starting_deck") or {}).get("sha256"), "role": "starting_deck"})
        for f in idx.get("figures", []):
            sources.append({"path": f["path"], "sha256": f["sha256"], "role": "figure"})
        state["sources"] = sources
        for g in idx.get("gaps", []):
            uncertainty.append({"category": "material_missing", "note": g})

        # 2. Template probe
        tpl = {"status": "error", "layouts": [], "fonts": {}, "colors": {}, "gaps": ["no template"]}
        if idx.get("template_path"):
            tpl = PROBE.probe(Path(idx["template_path"]))
            save_json(work / "template_report.json", tpl)
            save_json(out / "template_catalog.json", tpl)
            for g in tpl.get("gaps", []):
                cat = "cannot_judge" if "unreadable" in g or "layout" in g else "run_failed"
                uncertainty.append({"category": cat, "note": "template probe: " + g})
        else:
            uncertainty.append({"category": "material_missing",
                                "note": "target template file not found; standalone academic layout used"})
        step("template_probe", {"status": tpl.get("status"), "layouts": len(tpl.get("layouts", []))})

        # 2b. Extract real figures from source PDFs (never synthesised)
        figs = FIG.extract(idx, work)
        for f in figs.get("figures", []):
            sources.append({"path": f["path"], "sha256": f["sha256"],
                            "role": "extracted_figure", "source": f["source"],
                            "locator": f["locator"], "figure_ref": f["figure_ref"]})
        for g in figs.get("gaps", []):
            uncertainty.append({"category": "run_failed", "note": "figure extraction: " + g})
        step("extract_figures", {"figures": len(figs.get("figures", []))})

        # 3. Plan (auto + optional agent plan merge)
        agent_plan = load_json(args.agent_plan) if args.agent_plan else load_json(work / "deck_plan_agent.json")
        plan = PLAN.build_plan(idx, tpl, policy, case, task_text, work, agent_plan, figs)
        step("plan", {"slides": len(plan["slides"]), "source_mode": plan["source_mode"],
                      "agent_plan_merged": bool(agent_plan and agent_plan.get("slides")),
                      "figures_bound": sum(len(s.get("images") or []) for s in plan["slides"])})
        if not plan["slides"]:
            uncertainty.append({"category": "material_missing",
                                "note": "no slide plan could be derived from the supplied materials"})
            finalize("blocked")
            return 2

        # 4. Build PPTX
        pptx_path = out / "presentation.pptx"
        log = BUILD.build(plan, idx.get("template_path"), pptx_path, policy, work / "layout_log.json")
        for w in log.get("warnings", []):
            uncertainty.append({"category": "run_failed", "note": "build: " + w})
        moved = [s["overflow_moved_to_notes"] for s in log["slides"] if s.get("overflow_moved_to_notes")]
        if moved:
            uncertainty.append({"category": "cannot_judge",
                                "note": "%d slide(s) had overflow bullets moved to speaker notes without shrinking below floor" % len(moved)})
        removed = _enforce_single_pptx(out, pptx_path)
        if removed:
            uncertainty.append({"category": "run_failed", "note": "removed extra pptx from output: %s" % removed})
        step("build", {"pptx": str(pptx_path), "slides": log["generated_slides"],
                       "template_sample_slides": log["template_sample_slides"]})
        state["editable_source"] = {"path": "presentation.pptx",
                                    "sha256": log["pptx_sha256"],
                                    "slides": log["generated_slides"],
                                    "template_sample_slides": log["template_sample_slides"]}
        state["exported_artifacts"] = {"pptx": "presentation.pptx"}
        state["template_rule_map"] = [s.get("rule_map") for s in plan.get("slides", [])]
        state["font_color_layout_mapping"] = plan.get("font_color_layout_mapping", {})
        state["slide_summaries"] = [{"no": s.get("no"), "title": s.get("title"),
                                     "role": s.get("role"), "layout": s.get("template_layout"),
                                     "evidence_count": len(s.get("evidence") or [])}
                                    for s in plan["slides"]]
        state["page_evidence_mapping"] = {"path": "page_evidence_mapping.json",
                                          "pages": len(plan["slides"])}
        state["evidence_map"] = [{"no": s.get("no"), "title": s.get("title"),
                                  "evidence": s.get("evidence", [])} for s in plan["slides"]]

        # 5. Independent read-back audit
        source_text = (work / "source_text.txt").read_text(encoding="utf-8", errors="replace") \
            if (work / "source_text.txt").is_file() else ""
        aud = AUDIT.audit(pptx_path, plan, tpl, log, policy, source_text, work)
        if not args.skip_baseline and (time_left() is None or time_left() > 90):
            gain = AUDIT.baseline_gain(plan, aud["fit_match_rate"], policy, work, tpl)
        else:
            gain = {"status": "skipped_budget", "reason": "baseline deferred by budget guard"}
        save_json(work / "gain.json", gain)
        state["audit_evidence"] = {"path": "audit_evidence.json",
                                   "status": aud["status"],
                                   "fit_match_rate": aud["fit_match_rate"],
                                   "template_parts_identical": aud["template_parts_identical"],
                                   "checks": aud["checks"]}
        state["fit_match_rate"] = aud["fit_match_rate"]
        state["gain"] = gain
        state["verification_report"] = {"path": "verification.json",
                                        "status": aud["status"], "checks": aud["checks"]}
        state["consistency_report"] = {"path": "consistency_report.json"}
        state["deviations"] = {"path": "deviations.json", "count": len(aud["deviations"])}
        state["speaker_notes"] = {"path": "speaker-notes.md"}
        for d in aud["deviations"]:
            if d.get("severity") == "error":
                uncertainty.append({"category": "run_failed", "note": "audit: %s: %s" % (d["code"], d["detail"])})
            elif d.get("code") in ("ungrounded", "font_below_floor", "caption_below_floor",
                                   "title_lines_exceeded", "image_aspect_distortion", "footer_missing"):
                uncertainty.append({"category": "cannot_judge", "note": "audit: %s: %s" % (d["code"], d["detail"])})
        step("audit", {"status": aud["status"], "fit_match_rate": aud["fit_match_rate"],
                       "template_parts_identical": aud["template_parts_identical"]})

        # 6. Real render
        rep = {"status": "no_renderer", "pdf": None, "pngs": [], "page_count": None}
        if time_left() is None or time_left() > 30:
            rep = RENDER.render_deck(pptx_path, plan, out, tpl)
            save_json(work / "render_report.json", rep)
            save_json(out / "office-render.json", rep)
        state["render"] = rep
        state["rendered_preview"] = {"pdf": "presentation.pdf" if rep.get("pdf") else None,
                                     "pngs": [str(Path(p).relative_to(out)).replace("\\", "/")
                                              for p in rep.get("pngs", [])],
                                     "status": rep["status"]}
        if rep.get("pdf"):
            state["exported_artifacts"]["pdf"] = "presentation.pdf"
        if rep.get("status") in ("no_renderer", "export_failed", "pdf_only_no_png"):
            uncertainty.append({"category": "run_failed",
                                "note": "office render: %s; %s" % (rep["status"], "; ".join(rep.get("notes", [])))})
        if rep.get("visible_text_audit", {}).get("missing"):
            uncertainty.append({"category": "cannot_judge",
                                "note": "rendered PDF text audit flagged %d page(s)" %
                                        len(rep["visible_text_audit"]["missing"])})
        step("render", {"status": rep["status"], "page_count": rep.get("page_count"),
                        "png_count": len(rep.get("pngs", []))})

        _copy_reports(work, out)
        critical = (aud["checks"].get("template_parts_identical") is True and
                    aud["checks"].get("expected_slide_count") is True and
                    not any(d.get("severity") == "error" for d in aud["deviations"]))
        status = ("complete" if critical and rep.get("status") == "ok" and
                  aud["checks"].get("numeric_grounding_pass") else "partial")
        finalize(status)
        print(json.dumps({"status": status, "pptx": str(pptx_path),
                          "slides": log["generated_slides"],
                          "fit_match_rate": aud["fit_match_rate"],
                          "render_status": rep["status"],
                          "uncertainty_count": len(uncertainty)}, ensure_ascii=False, indent=2))
        return 0
    except Exception as e:
        import traceback
        traceback.print_exc()
        uncertainty.append({"category": "run_failed",
                            "note": "pipeline exception %s: %s" % (type(e).__name__, e)})
        step("exception", {"type": type(e).__name__, "message": str(e)})
        finalize("failed")
        print(json.dumps({"status": "failed", "error": "%s: %s" % (type(e).__name__, e)},
                         ensure_ascii=False), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
