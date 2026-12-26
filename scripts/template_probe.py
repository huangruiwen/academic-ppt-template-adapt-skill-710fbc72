#!/usr/bin/env python3
"""Read-only probe of a target PowerPoint template.

Reports slide masters, slide layouts, placeholder idx/type/geometry, theme
fonts (major/minor x latin/ea/cs), theme colours, footer/date/slide-number
placeholders, sample slides and role-to-layout recommendations.  All values
are read from the actual file; nothing is guessed from the filename.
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
from xml.etree import ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import contrast_ratio, emu_to_in, save_json, sha256_file  # noqa: E402

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"a": A_NS, "p": P_NS, "r": R_NS}


def _theme_from_zip(pptx_path: Path) -> dict:
    out = {"fonts": {}, "colors": {}, "theme_parts": []}
    with zipfile.ZipFile(pptx_path) as z:
        for name in sorted(z.namelist()):
            if not re.fullmatch(r"ppt/theme/theme\d+\.xml", name):
                continue
            data = z.read(name)
            out["theme_parts"].append({"part": name, "sha256": hashlib.sha256(data).hexdigest()})
            try:
                root = ET.fromstring(data)
            except ET.ParseError:
                continue
            font_scheme = root.find("a:fontScheme", NS)
            if font_scheme is not None and not out["fonts"]:
                for kind in ("majorFont", "minorFont"):
                    el = font_scheme.find("a:" + kind, NS)
                    if el is None:
                        continue
                    entry = {}
                    for tag in ("latin", "ea", "cs"):
                        sub = el.find("a:" + tag, NS)
                        if sub is not None:
                            entry[tag] = sub.get("typeface")
                    out["fonts"][kind] = entry
            clr = root.find("a:clrScheme", NS)
            if clr is not None and not out["colors"]:
                for child in clr:
                    tag = child.tag.split("}")[-1]
                    for sub in child:
                        st = sub.tag.split("}")[-1]
                        val = sub.get("val") or sub.get("lastClr")
                        if val:
                            out["colors"][tag] = {"type": st, "hex": "#" + val.lstrip("#").upper()}
                            break
    return out


def _part_hashes(pptx_path: Path) -> dict:
    """Canonical XML hashes of master/layout/theme parts (C14N, serialization-independent)."""
    from lxml import etree
    out = {}
    with zipfile.ZipFile(pptx_path) as z:
        for name in z.namelist():
            if re.fullmatch(r"ppt/(slideMasters|slideLayouts|theme)/[^/]+\.xml", name):
                raw = z.read(name)
                try:
                    canonical = etree.tostring(etree.fromstring(raw), method="c14n")
                except Exception:
                    canonical = raw
                out[name] = hashlib.sha256(canonical).hexdigest()
    return out


TYPE_MAP = {
    "TITLE": "TITLE", "CENTER_TITLE": "CTR_TITLE", "CTR_TITLE": "CTR_TITLE",
    "SUBTITLE": "SUBTITLE", "BODY": "BODY", "OBJECT": "OBJ", "OBJ": "OBJ",
    "PICTURE": "PIC", "PIC": "PIC", "CHART": "CHT", "TABLE": "TBL",
    "FOOTER": "FTR", "FTR": "FTR", "DATE": "DT", "DT": "DT",
    "SLIDE_NUMBER": "SLD_NUM", "SLD_NUM": "SLD_NUM",
}


def _norm_type(raw) -> str | None:
    if not raw:
        return None
    key = str(raw).split(" ")[0].upper()
    return TYPE_MAP.get(key, key)


def _ph_info(ph) -> dict:
    info = {"name": ph.name, "idx": None, "type": None,
            "rect_in": {"x": emu_to_in(ph.left), "y": emu_to_in(ph.top),
                        "w": emu_to_in(ph.width), "h": emu_to_in(ph.height)}}
    try:
        info["idx"] = ph.placeholder_format.idx
    except Exception:
        pass
    try:
        info["type"] = _norm_type(ph.placeholder_format.type)
    except Exception:
        pass
    return info


def _recommend(layouts: list[dict]) -> dict:
    """Map page roles to real layout names using placeholder signature."""
    def pick(pred, fallback_idx=0):
        for item in layouts:
            if pred(item):
                return item["name"]
        return layouts[min(fallback_idx, len(layouts) - 1)]["name"] if layouts else None

    def has(item, *types):
        return any((p.get("type") or "") in types for p in item["placeholders"])

    def n_content(item):
        return sum(1 for p in item["placeholders"] if (p.get("type") or "") in ("BODY", "OBJ"))

    def is_title_slide(item):
        nm = str(item.get("name") or "").lower()
        return "title slide" in nm or "封面" in nm or has(item, "CTR_TITLE")

    content = lambda item: has(item, "TITLE") and n_content(item) >= 1 and not is_title_slide(item)
    return {
        "title": pick(lambda i: has(i, "CTR_TITLE") or (has(i, "SUBTITLE") and not n_content(i)), 0),
        "section": pick(lambda i: has(i, "TITLE") and n_content(i) == 0 and not has(i, "SUBTITLE"), 0),
        "problem": pick(content, 1),
        "method": pick(lambda i: n_content(i) >= 2 and has(i, "TITLE"), 1),
        "results": pick(lambda i: n_content(i) >= 2 and has(i, "TITLE"), 1),
        "limitations": pick(content, 1),
        "conclusion": pick(content, 1),
        "backup": pick(content, 1),
    }


def probe(path: Path) -> dict:
    path = Path(path).resolve()
    report = {"status": "ok", "path": str(path), "sha256": sha256_file(path),
              "gaps": [], "fonts": {}, "colors": {}, "layouts": [], "masters": [],
              "existing_slides": [], "theme_parts": [], "part_hashes": {}}
    try:
        from pptx import Presentation
        prs = Presentation(str(path))
    except Exception as e:
        report["status"] = "error"
        report["gaps"].append("template unreadable by python-pptx: %s" % e)
        return report
    try:
        theme = _theme_from_zip(path)
        report["fonts"] = theme["fonts"]
        report["colors"] = theme["colors"]
        report["theme_parts"] = theme["theme_parts"]
        report["part_hashes"] = _part_hashes(path)
    except Exception as e:
        report["gaps"].append("theme/part hash extraction failed: %s" % e)
    report["slide_size_in"] = {"width": emu_to_in(prs.slide_width),
                               "height": emu_to_in(prs.slide_height)}
    report["masters"] = [{"name": m.name, "layout_count": len(m.slide_layouts),
                          "part": str(getattr(getattr(m, "part", None), "partname", ""))}
                         for m in prs.slide_masters]
    layout_sample_count = {}
    for slide in prs.slides:
        part = str(getattr(getattr(slide.slide_layout, "part", None), "partname", ""))
        layout_sample_count[part] = layout_sample_count.get(part, 0) + 1
        txt = []
        for sh in slide.shapes:
            if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
                txt.append(sh.text_frame.text.strip()[:120])
        report["existing_slides"].append({
            "slide_no": len(report["existing_slides"]) + 1,
            "layout": slide.slide_layout.name if slide.slide_layout else None,
            "layout_part": part, "shape_count": len(slide.shapes), "text_heads": txt[:4],
        })
    for idx, lay in enumerate(prs.slide_layouts):
        part = str(getattr(getattr(lay, "part", None), "partname", ""))
        phs = [_ph_info(ph) for ph in lay.placeholders]
        types = [(p["type"] or "").upper() for p in phs]
        report["layouts"].append({
            "index": idx, "name": lay.name, "part": part,
            "placeholders": phs,
            "has_footer": "FTR" in types,
            "has_date": "DT" in types,
            "has_slide_number": "SLD_NUM" in types,
            "free_text_shapes": sum(1 for sh in lay.shapes
                                    if getattr(sh, "has_text_frame", False)
                                    and not sh.is_placeholder and sh.text_frame.text.strip()),
            "sample_slides_using": layout_sample_count.get(part, 0),
        })
    report["recommendation"] = _recommend(report["layouts"])
    # Template compliance checks
    dk = (report["colors"].get("dk1") or {}).get("hex")
    lt = (report["colors"].get("lt1") or {}).get("hex")
    report["policy_checks"] = {
        "theme_contrast": contrast_ratio(dk, lt) if dk and lt else None,
        "has_cjk_theme_font": any(
            any("\u4e00" <= ch <= "\u9fff" for ch in str((v or {}).get("ea", "")))
            for v in report["fonts"].values()),
        "placeholder_layouts": sum(1 for l in report["layouts"] if l["placeholders"]),
        "footer_layouts": sum(1 for l in report["layouts"] if l["has_footer"]),
    }
    if not report["layouts"]:
        report["gaps"].append("template declares no slide layouts")
    return report


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("template")
    ap.add_argument("--out", default="/app/work/template_report.json")
    ap.add_argument("--catalog", default=None)
    args = ap.parse_args()
    rep = probe(Path(args.template))
    save_json(args.out, rep)
    if args.catalog:
        save_json(args.catalog, rep)
    print(json.dumps({
        "status": rep["status"], "layouts": len(rep["layouts"]),
        "masters": len(rep["masters"]), "existing_slides": len(rep["existing_slides"]),
        "fonts": rep["fonts"], "colors": rep["colors"],
        "recommendation": rep.get("recommendation"), "gaps": rep["gaps"],
    }, ensure_ascii=False, indent=2))
    return 0 if rep["status"] == "ok" else 2


if __name__ == "__main__":
    raise SystemExit(main())
