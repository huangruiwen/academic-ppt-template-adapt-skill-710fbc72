#!/usr/bin/env python3
"""Independent read-back audit of the produced PPTX.

Re-opens the actual PPTX, checks template part integrity and per-slide
inheritance, compares applied values against the probe-derived rule_map,
grounds numeric/figure tokens in evidence quotes, checks batch consistency,
and writes machine-readable verification, consistency, deviation and evidence
files.  A no-template baseline in /app/work provides a same-run gain contrast.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import (  # noqa: E402
    caption_tokens, emu_to_in, estimate_lines, load_json, numeric_tokens,
    save_json, save_text, sha256_file,
)
from build import _norm_type, _ph_type, _rect  # noqa: E402

CHROME_TYPES = {"FTR", "DT", "SLD_NUM"}


def _zip_hashes(path: str | Path) -> dict:
    """Canonical XML hashes of master/layout/theme parts (C14N)."""
    from lxml import etree
    out = {}
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if re.fullmatch(r"ppt/(slideMasters|slideLayouts|theme)/[^/]+\.xml", name):
                raw = z.read(name)
                try:
                    canonical = etree.tostring(etree.fromstring(raw), method="c14n")
                except Exception:
                    canonical = raw
                out[name] = hashlib.sha256(canonical).hexdigest()
    return out


def _slide_text(slide, exclude_chrome: bool = True) -> tuple[str, list[dict]]:
    chunks, boxes = [], []
    for sh in slide.shapes:
        if not getattr(sh, "has_text_frame", False):
            continue
        txt = sh.text_frame.text.strip()
        if not txt:
            continue
        ptype = _ph_type(sh)
        if exclude_chrome and ptype in CHROME_TYPES:
            continue
        chunks.append(txt)
        sizes, names, colors = set(), set(), set()
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                if r.font.size:
                    sizes.add(round(r.font.size.pt, 1))
                if r.font.name:
                    names.add(r.font.name)
                try:
                    if r.font.color and r.font.color.rgb:
                        colors.add(str(r.font.color.rgb))
                except Exception:
                    pass
        boxes.append({"type": ptype or "textbox", "idx": None if ptype is None else _ph_idx_safe(sh),
                      "rect_in": _rect(sh), "text": txt[:160],
                      "font_sizes": sorted(sizes), "font_names": sorted(names),
                      "colors": sorted(colors)})
    return "\n".join(chunks), boxes


def _ph_idx_safe(sh):
    try:
        return sh.placeholder_format.idx
    except Exception:
        return None


def _chain(slide, theme_hashes: dict) -> dict:
    lay = slide.slide_layout
    master = lay.slide_master if lay else None
    layout_part = str(getattr(getattr(lay, "part", None), "partname", ""))
    master_part = str(getattr(getattr(master, "part", None), "partname", ""))
    theme_part = None
    try:
        for rel in master.part.rels.values():
            if "theme" in str(rel.reltype):
                theme_part = str(rel.target_part.partname)
                break
    except Exception:
        pass
    return {"slide_layout": lay.name if lay else None, "layout_part": layout_part,
            "master": master.name if master else None, "master_part": master_part,
            "theme_part": theme_part,
            "theme_sha256": theme_hashes.get(theme_part.lstrip("/")) if theme_part else None}


def _grounding(text: str, evidence: list[dict], source_text: str) -> dict:
    quote_blob = "\n".join(str(e.get("quote", "")) for e in evidence)
    check_blob = quote_blob + "\n" + source_text
    nums = numeric_tokens(text)
    caps = caption_tokens(text)
    ungrounded_nums = sorted({n for n in nums if n not in check_blob})
    ungrounded_caps = sorted({c for c in caps if c.lower() not in check_blob.lower()})
    return {
        "gate": "pass" if not ungrounded_nums and not ungrounded_caps else "warn_not_found",
        "checked_numbers": len(set(nums)), "checked_captions": len(set(caps)),
        "ungrounded_numbers": ungrounded_nums, "ungrounded_captions": ungrounded_caps,
        "note": "Numbers and figure/table labels must appear verbatim in page evidence or source text.",
    }


def audit(pptx_path: str | Path, plan: dict, tpl_report: dict, layout_log: dict,
          policy: dict, source_text: str, work_dir: str | Path) -> dict:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    pptx_path, work_dir = Path(pptx_path), Path(work_dir)
    prs = Presentation(str(pptx_path))
    offset = int(layout_log.get("template_sample_slides", 0))
    out_hashes = _zip_hashes(pptx_path)
    tpl_hashes = tpl_report.get("part_hashes") or {}
    template_used = bool(layout_log.get("template_base"))
    identical_parts = {k: v for k, v in tpl_hashes.items() if out_hashes.get(k) == v}
    template_parts_identical = bool(template_used and identical_parts and
                                    len(identical_parts) == len(tpl_hashes))
    floor = float(policy.get("hard_min_body_pt", 14))
    caption_floor = float(policy.get("hard_min_caption_pt", 10))
    title_max_lines = int(policy.get("title_max_lines", 2))
    max_aspect_err = float(policy.get("max_aspect_error", 0.03))
    checks = {}
    checks["template_parts_identical"] = template_parts_identical
    checks["pptx_readable"] = True
    checks["expected_slide_count"] = len(prs.slides) >= offset + len(plan.get("slides", []))
    checks["speaker_notes_present"] = True
    checks["font_floor_ok"] = True
    checks["image_aspect_ok"] = True
    checks["title_fits"] = True
    checks["batch_footer_uniform"] = True
    checks["batch_title_uniform"] = True
    checks["numeric_grounding_pass"] = True

    format_fit, inheritance, deviations, summaries = [], [], [], []
    footer_rects, title_rects = [], []
    opt = {s.get("plan_no"): s for s in layout_log.get("slides", [])}
    for i, pslide in enumerate(plan.get("slides", []), 1):
        sidx = offset + i - 1
        if sidx >= len(prs.slides):
            deviations.append({"slide": i, "severity": "error", "code": "slide_missing",
                               "detail": "planned slide %d missing from output PPTX" % i})
            checks["expected_slide_count"] = False
            continue
        slide = prs.slides[sidx]
        text, boxes = _slide_text(slide)
        ev = pslide.get("evidence") or []
        grounding = _grounding(text, ev, source_text)
        if grounding["gate"] != "pass":
            checks["numeric_grounding_pass"] = False
        chain = _chain(slide, out_hashes)
        log_entry = opt.get(i, {})
        rule = pslide.get("rule_map") or log_entry.get("rule_map") or {}
        title_box = next((b for b in boxes if b["type"] in ("TITLE", "CTR_TITLE")), None)
        title_text = str(pslide.get("title", ""))
        title_lines = estimate_lines(title_text, (title_box or {}).get("rect_in", {}).get("w", 9) * 72.0,
                                     float((title_box or {}).get("font_sizes", [28])[0]))
        if title_lines > title_max_lines:
            checks["title_fits"] = False
            deviations.append({"slide": i, "severity": "warn", "code": "title_lines_exceeded",
                               "detail": "estimated %d lines (> %d)" % (title_lines, title_max_lines)})
        if title_box:
            title_rects.append(title_box["rect_in"])
        # Body font floor
        body_sizes = [sz for b in boxes if b["type"] in ("BODY", "OBJ", "SUBTITLE", "textbox")
                      and b["rect_in"].get("y", 0) > 0.8 and b["rect_in"].get("y", 0) < 6.7
                      for sz in b["font_sizes"]]
        small = [sz for sz in body_sizes if sz < floor]
        if small:
            checks["font_floor_ok"] = False
            deviations.append({"slide": i, "severity": "warn", "code": "font_below_floor",
                               "detail": "sizes %s below %s pt" % (small, floor)})
        # Captions floor
        cap_small = [sz for b in boxes if any(k in b["text"].lower() for k in ("figure ", "fig.", "table "))
                     for sz in b["font_sizes"] if sz < caption_floor]
        if cap_small:
            deviations.append({"slide": i, "severity": "warn", "code": "caption_below_floor",
                               "detail": "sizes %s below %s pt" % (cap_small, caption_floor)})
        # Image aspect ratio read-back vs recorded fit
        pics = [sh for sh in slide.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]
        pic_checks = []
        for pi, sh in enumerate(pics):
            placed = sh.width / sh.height if sh.height else 0
            expected = None
            if pi < len(log_entry.get("images", [])):
                expected = log_entry["images"][pi].get("pixel_ratio")
            err = abs(placed - expected) / expected if expected else 0.0
            ok = err <= max_aspect_err
            if not ok:
                checks["image_aspect_ok"] = False
                deviations.append({"slide": i, "severity": "warn", "code": "image_aspect_distortion",
                                   "detail": "placed %.4f vs source %.4f (err %.3f)" % (placed, expected, err)})
            short_side_pt = min(emu_to_in(sh.width), emu_to_in(sh.height)) * 72.0
            pic_checks.append({"expected_ratio": expected, "placed_ratio": round(placed, 4),
                               "relative_error": round(err, 4), "short_side_pt": round(short_side_pt, 1),
                               "readable": short_side_pt >= float(policy.get("figure_min_short_side_pt", 144))})
        # Footer uniformity
        ftr = next((b for b in boxes if b["type"] == "FTR"), None)
        if ftr:
            footer_rects.append(ftr["rect_in"])
        elif log_entry.get("footer_text"):
            fb = next((b for b in boxes if log_entry["footer_text"][:30] in b["text"]), None)
            if fb:
                footer_rects.append(fb["rect_in"])
        if not ftr and not log_entry.get("footer_text"):
            deviations.append({"slide": i, "severity": "warn", "code": "footer_missing",
                               "detail": "no source footer found"})
        # Notes
        try:
            notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        except Exception:
            notes = ""
        if not notes:
            checks["speaker_notes_present"] = False
            deviations.append({"slide": i, "severity": "warn", "code": "speaker_notes_empty",
                               "detail": "slide has no speaker notes"})
        layout_match = chain["slide_layout"] == (rule.get("template_original") or {}).get("slide_layout")
        fmt = {
            "slide": i, "output_slide_no": sidx + 1,
            "layout_expected": (rule.get("template_original") or {}).get("slide_layout"),
            "layout_actual": chain["slide_layout"], "layout_match": layout_match,
            "title_placeholder_expected": (rule.get("template_original") or {}).get("title_placeholder"),
            "title_actual": title_box,
            "font_sizes_actual": sorted({sz for b in boxes for sz in b["font_sizes"]}),
            "font_names_actual": sorted({n for b in boxes for n in b["font_names"]}),
            "theme_inherited": not any(b["font_names"] for b in boxes),
            "pictures": pic_checks,
            "grounding": grounding,
            "match": bool(layout_match and checks["font_floor_ok"] and checks["image_aspect_ok"]),
        }
        format_fit.append(fmt)
        eff = ("master_theme_inherited" if template_parts_identical and layout_match and fmt["theme_inherited"]
               else "layout_placeholder" if layout_match else "textbox_fallback")
        inheritance.append({"slide": i, "output_slide_no": sidx + 1, "chain": chain,
                            "effective_level": eff,
                            "chrome_restored": log_entry.get("chrome_restored", []),
                            "placeholders_used": log_entry.get("placeholders_used", [])})
        summaries.append({"no": i, "output_slide_no": sidx + 1, "role": pslide.get("role"),
                          "title": pslide.get("title"), "claim": pslide.get("claim"),
                          "layout": chain["slide_layout"], "evidence_count": len(ev),
                          "notes_chars": len(notes), "numbers_grounded": grounding["gate"] == "pass"})

    def _uniform(rects):
        if len(rects) < 2:
            return True
        first = rects[0]
        return all(abs(r[k] - first[k]) <= 0.03 for r in rects for k in ("x", "y", "w", "h"))
    # Title rectangles are uniform within each template layout; different
    # layouts intentionally carry different title bands.
    by_layout = {}
    for i, fmt in enumerate(format_fit):
        by_layout.setdefault(fmt["layout_actual"], []).append(title_rects[i])
    checks["batch_title_uniform_within_layout"] = all(_uniform(v) for v in by_layout.values())
    checks["batch_title_uniform"] = checks["batch_title_uniform_within_layout"]
    checks["batch_footer_uniform"] = _uniform(footer_rects)
    if not checks["batch_title_uniform"]:
        deviations.append({"slide": "batch", "severity": "warn", "code": "title_rect_not_uniform",
                           "detail": "title rectangles differ within the same template layout"})
    if not checks["batch_footer_uniform"]:
        deviations.append({"slide": "batch", "severity": "warn", "code": "footer_rect_not_uniform",
                           "detail": "source footer rectangles differ across generated slides"})
    if not template_parts_identical and template_used:
        deviations.append({"slide": "batch", "severity": "error", "code": "template_parts_modified",
                           "detail": "master/layout/theme hashes differ from target template"})
    match_slides = sum(1 for f in format_fit if f["match"])
    fit_rate = round(100.0 * match_slides / max(1, len(format_fit)), 2)
    checks["fit_match_rate"] = fit_rate
    result = {
        "status": "pass" if all(v is True for k, v in checks.items() if k != "fit_match_rate") else "warn",
        "pptx": str(pptx_path), "pptx_sha256": sha256_file(pptx_path),
        "template_sha256": tpl_report.get("sha256"),
        "template_parts_identical": template_parts_identical,
        "template_parts_verified": len(identical_parts),
        "template_parts_total": len(tpl_hashes),
        "fit_match_rate": fit_rate,
        "checks": checks, "format_fit": format_fit,
        "inheritance": inheritance, "deviations": deviations,
        "slide_summaries": summaries,
        "rule_map": [ps.get("rule_map") for ps in plan.get("slides", [])],
        "font_color_layout_mapping": plan.get("font_color_layout_mapping", {}),
        "evidence_map": [{"no": ps.get("no"), "slide_id": ps.get("id"), "role": ps.get("role"),
                          "title": ps.get("title"), "claim": ps.get("claim"),
                          "claim_evidence": ps.get("claim_evidence"),
                          "claims": ps.get("claims", []),
                          "evidence": ps.get("evidence", []),
                          "assets": ps.get("images", []),
                          "table": ps.get("table"),
                          "attribution": ps.get("attribution"),
                          "notes": ps.get("notes", {})}
                         for ps in plan.get("slides", [])],
    }
    save_json(work_dir / "audit_evidence.json", result)
    save_json(work_dir / "verification.json", {
        "status": result["status"], "checks": checks,
        "template_parts_identical": template_parts_identical,
        "pptx_sha256": result["pptx_sha256"],
        "fit_match_rate": fit_rate, "deviations": deviations,
        "inheritance": inheritance,
    })
    save_json(work_dir / "consistency_report.json", {
        "status": "pass" if checks["numeric_grounding_pass"] and checks["batch_title_uniform"]
                  and checks["batch_footer_uniform"] else "warn",
        "font_floor_pt": floor, "caption_floor_pt": caption_floor,
        "title_max_lines": title_max_lines,
        "batch_title_uniform": checks["batch_title_uniform"],
        "batch_footer_uniform": checks["batch_footer_uniform"],
        "font_floor_ok": checks["font_floor_ok"],
        "image_aspect_ok": checks["image_aspect_ok"],
        "grounding": [f["grounding"] for f in format_fit],
    })
    save_json(work_dir / "deviations.json", {"deviations": deviations,
                                             "fit_match_rate": fit_rate,
                                             "pptx_sha256": result["pptx_sha256"]})
    md = ["# Page-level deviations and evidence map", "",
          "Generated by independent read-back of the final PPTX; technical checks do not certify scientific validity.", "",
          "## Deviations", ""]
    if not deviations:
        md.append("- None detected.")
    for d in deviations:
        md.append("- slide %s / %s: %s" % (d["slide"], d["code"], d["detail"]))
    md += ["", "## Page evidence", ""]
    for ps in plan.get("slides", []):
        md.append("### %d. %s" % (ps.get("no", 0), ps.get("title", "")))
        md.append("- claim: %s" % ps.get("claim", ""))
        for ev in ps.get("evidence", []):
            md.append("- [%s] `%s` %s: %s" % (ev.get("eid"), ev.get("source"),
                                               ev.get("locator"), str(ev.get("quote", ""))[:300]))
        md.append("")
    save_text(work_dir / "deviations.md", "\n".join(md))
    save_json(work_dir / "page_evidence_mapping.json", {
        "scope": "page-level source map derived from actual supplied material",
        "presentation_title": plan.get("title"),
        "pages": result["evidence_map"],
    })
    notes_md = ["# Speaker notes", ""]
    for ps in plan.get("slides", []):
        notes_md.append("## %d. %s" % (ps.get("no", 0), ps.get("title", "")))
        for k, v in (ps.get("notes") or {}).items():
            if v:
                notes_md.append("- %s: %s" % (k, v))
        for ev in ps.get("evidence", []):
            notes_md.append("- evidence [%s]: %s (%s)" % (ev.get("eid"), ev.get("source"), ev.get("locator")))
        notes_md.append("")
    save_text(work_dir / "speaker-notes.md", "\n".join(notes_md))
    save_text(work_dir / "evidence-map.md", "\n".join(md))
    return result


def baseline_gain(plan: dict, fit_rate: float, policy: dict, work_dir: str | Path,
                  tpl_report: dict | None = None) -> dict:
    """Build a no-template comparison deck in /app/work (never in /app/output)."""
    work_dir = Path(work_dir)
    try:
        from build import build as build_deck
        from pptx import Presentation
    except Exception as e:
        return {"status": "unavailable", "reason": "baseline build unavailable: %s" % e}
    base_path = work_dir / "baseline.pptx"
    try:
        build_deck(plan, None, base_path, policy, work_dir / "baseline_log.json")
        prs = Presentation(str(base_path))
        planned = plan.get("slides", [])
        target_layouts = [ps.get("rule_map", {}).get("template_original", {}).get("slide_layout")
                          for ps in planned]
        matched = sum(1 for i, sl in enumerate(prs.slides)
                      if i < len(target_layouts) and sl.slide_layout.name == target_layouts[i])
        match_rate = round(100.0 * matched / max(1, len(planned)), 2)
    except Exception as e:
        return {"status": "unavailable", "reason": "baseline build failed: %s" % e}
    base_theme_hashes = _zip_hashes(base_path)
    target_themes = (tpl_report or {}).get("theme_parts") or []
    theme_match = bool(target_themes) and any(
        base_theme_hashes.get(t["part"]) == t["sha256"] for t in target_themes)
    return {
        "status": "ok",
        "baseline_file_in_work": str(base_path),
        "baseline_target_layout_match_rate": match_rate,
        "baseline_theme_inherited": theme_match,
        "baseline_footer_restored": False,
        "skill_template_fit_match_rate": fit_rate,
        "skill_theme_inherited": bool(target_themes),
        "fit_rate_gain_pp": round(fit_rate - match_rate, 2),
        "theme_gain": bool(target_themes) and not theme_match,
        "slides_rebuilt_under_target_template": len(plan.get("slides", [])),
        "baseline_note": "Same-plan, no-template reconstruction in /app/work; layout/theme/footer contrast is a same-run relative comparison, not an official benchmark score.",
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("pptx")
    ap.add_argument("--plan", default="/app/work/deck_plan.json")
    ap.add_argument("--template", default="/app/work/template_report.json")
    ap.add_argument("--layout-log", default="/app/work/layout_log.json")
    ap.add_argument("--policy", default=None)
    ap.add_argument("--source-text", default="/app/work/source_text.txt")
    ap.add_argument("--work", default="/app/work")
    args = ap.parse_args()
    here = Path(__file__).resolve().parent.parent
    policy = load_json(args.policy) or load_json(here / "assets" / "layout-policy.json") or {}
    res = audit(args.pptx, load_json(args.plan) or {}, load_json(args.template) or {},
                load_json(args.layout_log) or {}, policy,
                Path(args.source_text).read_text(encoding="utf-8", errors="replace")
                if os.path.isfile(args.source_text) else "",
                args.work)
    gain = baseline_gain(load_json(args.plan) or {}, res["fit_match_rate"], policy, args.work)
    save_json(Path(args.work) / "gain.json", gain)
    print(json.dumps({"status": res["status"], "fit_match_rate": res["fit_match_rate"],
                      "template_parts_identical": res["template_parts_identical"],
                      "checks": res["checks"], "deviations": len(res["deviations"]),
                      "gain": gain}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
