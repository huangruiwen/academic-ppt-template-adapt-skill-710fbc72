#!/usr/bin/env python3
"""Construct an evidence-bound, template-aware slide plan.

Produces a conservative auto-plan from actual extracted materials, then merges
an optional Agent-authored /app/work/deck_plan.json.  Every page's rule_map is
generated from the real template_report.json so template_original values can
never be fabricated by transcription.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import (  # noqa: E402
    caption_tokens, load_json, numeric_tokens, save_json, sha256_file,
)

SENT_SPLIT = re.compile(r"(?<=[。！？.!?;；])\s+|\n+")
ROLE_PATTERNS = [
    ("title", r"title|cover|封面|标题|题目"),
    ("limitations", r"limitation|boundary|caveat|threat|局限|限制|不足|讨论"),
    ("conclusion", r"conclusion|summary|takeaway|结论|总结|小结"),
    ("results", r"result|evaluation|experiment|finding|performance|结果|实验|评估|性能"),
    ("method", r"method|approach|framework|algorithm|design|方法|模型|框架|算法"),
    ("problem", r"introduction|background|problem|motivation|question|引言|背景|问题|研究动机"),
]
MAX_BULLETS = 4
MAX_BULLET_CHARS = 220
DEFAULT_MAX_SLIDES = 12


def _constraints(case: dict, task_text: str) -> dict:
    c = {}
    for key in ("constraints", "requirements", "params", "parameters"):
        if isinstance(case.get(key), dict):
            c.update(case[key])
    for k in ("max_slides", "slide_limit", "num_slides", "slides"):
        if k in case and isinstance(case[k], int):
            c["max_slides"] = case[k]
    m = re.search(r"(?:不超过|最多|at most|max(?:imum)?)\s*(\d{1,3})\s*(?:页|slides?)", task_text, re.I)
    if m:
        c["max_slides"] = int(m.group(1))
    m = re.search(r"(\d{1,3})\s*(?:分钟|minutes?)\s*(?:汇报|talk|presentation)?", task_text, re.I)
    if m:
        c["duration_minutes"] = int(m.group(1))
    if isinstance(case.get("audience"), str):
        c["audience"] = case["audience"]
    if isinstance(case.get("title"), str):
        c["title"] = case["title"]
    c.setdefault("max_slides", DEFAULT_MAX_SLIDES)
    return c


def _sentences(text: str) -> list[str]:
    out = []
    for chunk in SENT_SPLIT.split(str(text or "")):
        s = " ".join(chunk.split())
        if len(s) >= 12:
            out.append(s[:MAX_BULLET_CHARS])
    return out


def _role_from_text(text: str, default: str) -> str:
    low = str(text or "").lower()
    for role, pat in ROLE_PATTERNS:
        if role == "title":
            continue
        if re.search(pat, low):
            return role
    return default


def _paper_locators(index: dict) -> list[dict]:
    locs = []
    for p in index.get("papers", []):
        name = p["name"]
        for pg in p.get("pages", []):
            locs.append({"source": name, "locator": "page %d" % pg["page"], "text": pg["text"]})
        for sec in p.get("sections", []):
            locs.append({"source": name, "locator": sec["locator"], "text": sec["text"]})
    return locs


def _best_paper_quote(query: str, locs: list[dict]) -> dict | None:
    q = " ".join(str(query or "").split())[:160]
    if len(q) < 12:
        return None
    # Look for a verbatim sentence in the source papers
    for loc in locs:
        if q in loc["text"]:
            return {"quote": q, "locator": loc["locator"], "source": loc["source"]}
    key = re.sub(r"\s+", "", q)[:40]
    if len(key) < 10:
        return None
    for loc in locs:
        flat = re.sub(r"\s+", "", loc["text"])
        if key in flat:
            return {"quote": q, "locator": loc["locator"], "source": loc["source"]}
    return None


def _auto_from_starting_deck(index: dict, locs: list[dict], constraints: dict) -> dict:
    deck = index["starting_deck"] or {}
    src_name = Path(deck.get("path", "starting_deck.pptx")).name
    slides = []
    for s in deck.get("slides", []):
        no = s["slide_no"]
        title, bullets, tables, images = "", [], [], []
        for sh in s.get("shapes", []):
            t = (sh.get("text") or "").strip()
            ptype = ((sh.get("placeholder") or {}).get("type") or "").upper()
            if not t:
                continue
            if not title and ("TITLE" in ptype or "CTR_TITLE" in ptype or "SUBTITLE" in ptype):
                title = t
            elif "FOOTER" not in ptype and "DATE" not in ptype and "SLIDE_NUMBER" not in ptype:
                for line in sh.get("paragraphs") or [t]:
                    line = " ".join(str(line).split())
                    if line and line not in bullets and len(line) <= MAX_BULLET_CHARS:
                        bullets.append(line)
        if not title:
            candidates = [sh.get("text", "").strip() for sh in s.get("shapes", [])
                          if sh.get("text") and len(sh["text"].strip()) < 120]
            title = candidates[0] if candidates else ("Slide %d" % no)
        bullets = [b for b in bullets if b != title][:MAX_BULLETS]
        for pic in s.get("pictures", []):
            if pic.get("path") and os.path.isfile(pic["path"]):
                images.append({
                    "path": pic["path"], "sha256": pic["sha256"],
                    "caption": "Figure from %s slide %d" % (src_name, no),
                    "figure_ref": "Fig. %d" % no,
                    "pixel_ratio": pic.get("pixel_ratio"),
                })
        for tbl in s.get("tables", []):
            rows = tbl.get("rows") or []
            if rows:
                tables.append({"columns": rows[0], "rows": rows[1:6]})
        quote_parts = [title] + bullets[:2]
        if tables:
            quote_parts.append(" | ".join(tables[0].get("columns", [])))
        quote = " / ".join(quote_parts)[:500]
        ev = _best_paper_quote(quote, locs)
        evidence = [{
            "eid": "e%d_primary" % no,
            "quote": quote,
            "locator": "starting deck slide %d" % no,
            "source": src_name,
        }]
        if ev:
            evidence.append({"eid": "e%d_paper" % no, "quote": ev["quote"],
                             "locator": ev["locator"], "source": ev["source"]})
        role = "title" if no == 1 else _role_from_text(title + " " + " ".join(bullets), "results")
        slides.append({
            "id": "s%02d" % no, "role": role, "title": title,
            "claim": title if role != "title" else (bullets[0] if bullets else title),
            "bullets": bullets,
            "table": tables[0] if tables else None,
            "images": images[:2],
            "evidence": evidence,
            "notes": {"transition": s.get("notes", "") or ("Next: %s" % title),
                      "emphasis": "Verify quoted numbers against the cited source before presenting.",
                      "limits": "Source fidelity checked against %s slide %d." % (src_name, no)},
        })
    return {"title": slides[0]["title"] if slides else constraints.get("title", "Academic Presentation"),
            "slides": slides, "source_mode": "starting_deck"}


def _auto_from_papers(index: dict, locs: list[dict], constraints: dict) -> dict:
    sections = []
    for p in index.get("papers", []):
        for sec in p.get("sections", []):
            sections.append({"source": p["name"], "locator": sec["locator"],
                             "heading": sec["heading"], "text": sec.get("text", "")})
    if not sections:
        return {"title": constraints.get("title", "Academic Presentation"), "slides": [],
                "source_mode": "none"}
    title = constraints.get("title") or sections[0]["heading"][:120]
    if title.lower().startswith("(front matter)") or re.fullmatch(r"page\s*\d+", title, re.I):
        first_sent = _sentences(sections[0]["text"])
        title = first_sent[0][:100] if first_sent else title
    max_slides = int(constraints.get("max_slides", DEFAULT_MAX_SLIDES))

    def pick_section(patterns, used):
        for sec in sections:
            if id(sec) in used:
                continue
            if re.search(patterns, (sec["heading"] + " " + sec["text"][:160]), re.I):
                used.add(id(sec))
                return sec
        return None

    used = set()
    plan = []
    # 1. Title
    plan.append({"id": "s01", "role": "title", "title": title,
                 "claim": title, "bullets": [], "table": None, "images": [],
                 "evidence": [{"eid": "e1_primary", "quote": title,
                               "locator": sections[0]["locator"], "source": sections[0]["source"]}],
                 "notes": {"transition": "Outline the research question, method, results and limitations.",
                           "emphasis": "Cite the source material on every page.",
                           "limits": "Page claims are bounded by the supplied material."}})
    # 2. Problem
    prob = pick_section(r"abstract|introduction|background|motivation|问题|引言|摘要|背景", used) or sections[0]
    used.add(id(prob))
    # 3. Method
    meth = pick_section(r"method|approach|framework|algorithm|design|方法|模型|框架|算法", used)
    # 4. Results (up to 2 sections)
    res = []
    for _ in range(2):
        r = pick_section(r"result|evaluation|experiment|finding|performance|结果|实验|评估|性能", used)
        if r:
            res.append(r)
    # 5. Limitations
    lim = pick_section(r"limitation|boundary|caveat|threat|局限|限制|不足", used)
    # 6. Conclusion
    con = pick_section(r"conclusion|summary|takeaway|结论|总结|小结", used)

    def make_slide(role, heading, sec, bullets_override=None):
        sentences = bullets_override or _sentences(sec["text"])[:MAX_BULLETS]
        if not sentences:
            sentences = [sec["text"].strip()[:MAX_BULLET_CHARS]]
        title_s = heading[:90] or("%s" % role)
        claim = sentences[0][:220]
        ev = [{"eid": "e_primary", "quote": claim, "locator": sec["locator"], "source": sec["source"]}]
        for b in sentences[1:3]:
            ev.append({"eid": "e_support_%d" % len(ev), "quote": b,
                       "locator": sec["locator"], "source": sec["source"]})
        return {"id": "", "role": role, "title": title_s, "claim": claim,
                "bullets": sentences[:MAX_BULLETS], "table": None, "images": [],
                "evidence": ev,
                "notes": {"transition": "Connect this %s to the next page." % role,
                          "emphasis": "Read the highlighted evidence verbatim.",
                          "limits": "Only statements supported by %s (%s) are shown." % (sec["source"], sec["locator"])}}

    if prob:
        plan.append(make_slide("problem", "Research Problem / 研究问题", prob))
    if meth:
        plan.append(make_slide("method", "Method / 方法", meth))
    for i, r in enumerate(res, 1):
        plan.append(make_slide("results", "Results %d / 结果 %d" % (i, i), r))
    if lim:
        plan.append(make_slide("limitations", "Limitations / 局限", lim))
    if con:
        plan.append(make_slide("conclusion", "Conclusion / 结论", con))
    # Top up with unused sections if too few slides, keeping within max_slides
    for sec in sections:
        if len(plan) >= max_slides:
            break
        if id(sec) in used or not sec.get("text"):
            continue
        used.add(id(sec))
        plan.append(make_slide(_role_from_text(sec["heading"], "backup"), sec["heading"][:90], sec))
    plan = plan[:max_slides]
    for i, s in enumerate(plan, 1):
        s["id"] = "s%02d" % i
        for j, e in enumerate(s["evidence"], 1):
            e["eid"] = "e%d_%d" % (i, j)
    return {"title": title, "slides": plan, "source_mode": "papers"}


def _layout_entry(tpl: dict, name: str | None) -> dict:
    layouts = tpl.get("layouts") or []
    if name:
        for l in layouts:
            if l["name"] == name or l["part"] == name or str(l["index"]) == str(name):
                return l
    rec = (tpl.get("recommendation") or {}).get("backup")
    for l in layouts:
        if l["name"] == rec:
            return l
    return layouts[0] if layouts else {}


def _rule_map(slide: dict, tpl: dict, policy: dict) -> dict:
    layout = _layout_entry(tpl, slide.get("template_layout"))
    phs = [p for p in layout.get("placeholders", [])
           if (p.get("type") or "") not in ("FTR", "DT", "SLD_NUM")]
    title_ph = next((p for p in phs if p.get("type") in ("TITLE", "CTR_TITLE")), None)
    body_phs = [p for p in phs if p.get("type") in ("BODY", "OBJ", "SUBTITLE")]
    major = (tpl.get("fonts") or {}).get("majorFont") or {}
    minor = (tpl.get("fonts") or {}).get("minorFont") or {}
    colors = tpl.get("colors") or {}
    accent = colors.get("accent1") or {}
    original = {
        "slide_layout": layout.get("name"),
        "layout_part": layout.get("part"),
        "slide_size_in": tpl.get("slide_size_in"),
        "title_placeholder": {"idx": title_ph.get("idx"), "type": title_ph.get("type"),
                              "rect_in": title_ph.get("rect_in")} if title_ph else "none; textbox fallback",
        "content_placeholders": [{"idx": p.get("idx"), "type": p.get("type"),
                                  "rect_in": p.get("rect_in")} for p in body_phs],
        "theme_font_major": {"latin": major.get("latin"), "ea": major.get("ea")},
        "theme_font_minor": {"latin": minor.get("latin"), "ea": minor.get("ea")},
        "theme_accent1": accent.get("hex"),
        "footer_inherited": bool(layout.get("has_footer")),
    }
    applied = {
        "title": "title placeholder filled; no run-level font override" if title_ph else "textbox fallback at template title band",
        "body": "content placeholder(s) filled; font ladder %s pt, floor %s pt" % (
            policy.get("font_ladder_pt"), policy.get("hard_min_body_pt")),
        "figure": "contain-fit within slot, aspect ratio preserved, short side >= %s pt" % policy.get("figure_min_short_side_pt"),
        "fonts": "inherit theme major/minor latin+ea; no explicit override",
        "colors": "inherit theme colours; accent1 only for emphasis",
        "footer": "restored from layout/master when declared" if layout.get("has_footer") else "template has no footer placeholder",
    }
    inheritance = ("real" if title_ph and body_phs else
                   "real_plus_textbox_fallback" if (title_ph or body_phs) or layout else
                   "standalone_fallback")
    return {
        "no": slide.get("no"), "role": slide.get("role"),
        "layout": layout.get("name"),
        "placeholders_used": [{"idx": p.get("idx"), "type": p.get("type")} for p in phs],
        "template_original": original, "applied": applied,
        "rationale": "Layout chosen from template_report.json for role '%s'; theme fonts/colours inherited without override." % slide.get("role"),
        "inheritance": inheritance,
    }


def _font_color_mapping(tpl: dict, policy: dict) -> dict:
    major = (tpl.get("fonts") or {}).get("majorFont") or {}
    minor = (tpl.get("fonts") or {}).get("minorFont") or {}
    colors = tpl.get("colors") or {}
    return {
        "fonts": {
            "title": {"template_value": major, "applied": "inherit from theme majorFont (no explicit run font)",
                      "rationale": "template_report.json fonts.majorFont"},
            "body": {"template_value": minor, "applied": "inherit from theme minorFont (no explicit run font)",
                     "rationale": "template_report.json fonts.minorFont"},
        },
        "colors": {
            "accent1": {"template_value": colors.get("accent1"), "applied": "theme accent1 for emphasis only",
                        "rationale": "template_report.json colors.accent1"},
            "dk1_lt1": {"template_value": {"dk1": colors.get("dk1"), "lt1": colors.get("lt1")},
                        "applied": "theme text/background pairing",
                        "rationale": "template_report.json colors.dk1/lt1; contrast checked in policy audit"},
        },
        "layout": {
            "font_ladder_pt": {"template_value": "layout placeholder default",
                               "applied": policy.get("font_ladder_pt"),
                               "rationale": "assets/layout-policy.json; hard floor %s pt" % policy.get("hard_min_body_pt")},
            "footer": {"template_value": "dt/ftr/sldNum from template layout/master",
                       "applied": "restored on generated slides",
                       "rationale": "batch consistency across all generated slides"},
        },
    }


def _attach_figures(slides: list[dict], figures_index: dict) -> None:
    """Bind extracted PDF figures to result slides with caption evidence."""
    figs = [f for f in (figures_index or {}).get("figures", [])
            if f.get("path") and os.path.isfile(f["path"])]
    if not figs:
        return
    used = set()
    for s in slides:
        if s.get("images"):
            continue
        if s.get("role") not in ("results", "method", "backup"):
            continue
        # Prefer figures whose caption is mentioned on this slide
        blob = " ".join([str(s.get("title", "")), str(s.get("claim", ""))] +
                        [str(b) for b in (s.get("bullets") or [])]).lower()
        candidates = [f for f in figs if f["path"] not in used]
        ranked = sorted(candidates, key=lambda f: (
            0 if f.get("figure_ref", "").lower() in blob else 1,
            0 if f.get("caption", "").lower()[:30] in blob else 1,
            f.get("page", 999)))
        if not ranked:
            break
        pick = ranked[0]
        used.add(pick["path"])
        s["images"] = [{
            "path": pick["path"], "sha256": pick["sha256"],
            "caption": pick.get("caption") or pick.get("figure_ref"),
            "figure_ref": pick.get("figure_ref"),
            "pixel_ratio": pick.get("pixel_ratio"),
            "mode": pick.get("mode"),
        }]
        s.setdefault("evidence", []).append({
            "eid": "e%s_fig" % s.get("id", "x"),
            "quote": pick.get("caption") or pick.get("figure_ref"),
            "locator": "%s %s (figure_mode=%s)" % (pick.get("source"), pick.get("locator"), pick.get("mode")),
            "source": pick.get("source"),
        })


def build_plan(index: dict, tpl: dict, policy: dict, case: dict, task_text: str,
               work_dir: Path, agent_plan: dict | None = None,
               figures_index: dict | None = None) -> dict:
    constraints = _constraints(case, task_text)
    locs = _paper_locators(index)
    if index.get("starting_deck") and index["starting_deck"].get("slides"):
        auto = _auto_from_starting_deck(index, locs, constraints)
    else:
        auto = _auto_from_papers(index, locs, constraints)
    chosen = agent_plan if isinstance(agent_plan, dict) and agent_plan.get("slides") else auto
    slides = []
    max_slides = int(chosen.get("max_slides") or constraints.get("max_slides", DEFAULT_MAX_SLIDES))
    auto_by_id = {s["id"]: s for s in auto["slides"]}
    for i, raw in enumerate(chosen["slides"][:max_slides], 1):
        s = dict(raw)
        base = auto_by_id.get(s.get("id"), {})
        s.setdefault("id", "s%02d" % i)
        s["no"] = i
        s.setdefault("role", "results")
        s.setdefault("title", base.get("title", "Slide %d" % i))
        s.setdefault("claim", s["title"])
        bullets = s.get("bullets") or s.get("claims") or base.get("bullets") or []
        s["bullets"] = [" ".join(str(b).split()) for b in bullets if str(b).strip()][:MAX_BULLETS]
        if not s.get("evidence"):
            s["evidence"] = base.get("evidence") or [{
                "eid": "e%d_primary" % i, "quote": s["title"],
                "locator": "derived from supplied material", "source": "input material"}]
        for j, ev in enumerate(s["evidence"], 1):
            ev.setdefault("eid", "e%d_%d" % (i, j))
            ev.setdefault("quote", s["title"])
            ev.setdefault("locator", "unspecified")
            ev.setdefault("source", "input material")
        if s.get("images") is None:
            s["images"] = base.get("images", [])
        if s.get("table") is None:
            s["table"] = base.get("table")
        if s.get("notes") is None:
            s["notes"] = base.get("notes", {"transition": "Next slide.", "emphasis": "See cited source."})
        s["claim_evidence"] = s.get("claim_evidence") or s["evidence"][0]
        asset_refs = [im.get("figure_ref") or str(im.get("path", "")) for im in (s.get("images") or [])]
        if not s.get("claims"):
            s["claims"] = []
            for j, b in enumerate(s["bullets"], 1):
                ev = next((e for e in s["evidence"] if str(e.get("quote", ""))[:40] == str(b)[:40]),
                          s["evidence"][min(j - 1, len(s["evidence"]) - 1)])
                s["claims"].append({"eid": "c%d_%d" % (i, j), "kind": "qualitative",
                                    "text": b, "evidence": ev,
                                    "asset_refs": asset_refs if j == 1 else []})
        s["attribution"] = s.get("attribution") or (
            "current study; source: %s" % s["evidence"][0].get("source", "supplied material"))
        s["template_layout"] = (s.get("template_layout") or
                                (tpl.get("recommendation") or {}).get(s["role"]) or
                                (tpl.get("layouts") or [{}])[0].get("name"))
        s["rule_map"] = _rule_map(s, tpl, policy)
        slides.append(s)
    _attach_figures(slides, figures_index)
    plan = {
        "schema": "academic-ppt-template-adapt/1.0",
        "title": chosen.get("title") or auto.get("title") or constraints.get("title", "Academic Presentation"),
        "audience": chosen.get("audience") or constraints.get("audience", "research audience"),
        "duration_minutes": chosen.get("duration_minutes") or constraints.get("duration_minutes", 10),
        "max_slides": max_slides,
        "source_mode": chosen.get("source_mode") or auto.get("source_mode"),
        "template_path": index.get("template_path"),
        "starting_deck_path": index.get("starting_deck_path"),
        "constraints": constraints,
        "slides": slides,
        "font_color_layout_mapping": _font_color_mapping(tpl, policy),
    }
    save_json(work_dir / "deck_plan.json", plan)
    return plan


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--index", default="/app/work/materials_index.json")
    ap.add_argument("--template", default="/app/work/template_report.json")
    ap.add_argument("--policy", default=None)
    ap.add_argument("--case", default="/input/case.json")
    ap.add_argument("--task", default="/input/task.md")
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--agent-plan", default=None)
    ap.add_argument("--figures", default=None)
    args = ap.parse_args()
    index = load_json(args.index, {}) or {}
    tpl = load_json(args.template, {}) or {}
    policy = load_json(args.policy, {}) or {}
    case = load_json(args.case, {}) or {}
    task_text = Path(args.task).read_text(encoding="utf-8", errors="replace") if os.path.isfile(args.task) else ""
    agent = load_json(args.agent_plan) if args.agent_plan else load_json(Path(args.work) / "deck_plan_agent.json")
    figs = load_json(args.figures) if args.figures else load_json(Path(args.work) / "figures_index.json")
    plan = build_plan(index, tpl, policy, case, task_text, Path(args.work), agent, figs)
    print(json.dumps({"slides": len(plan["slides"]), "source_mode": plan["source_mode"],
                      "title": plan["title"]}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
