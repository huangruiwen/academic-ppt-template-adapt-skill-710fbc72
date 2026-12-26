#!/usr/bin/env python3
"""Build an editable PPTX that genuinely inherits the target template.

Opens the target template as the base package (master/layout/theme bytes
preserved), adds slides on real layouts, restores dt/ftr/sldNum placeholders,
applies a conservative font ladder without auto-shrink, contain-fits images,
adds native tables and non-repetitive speaker notes with evidence locators.
"""
from __future__ import annotations

import argparse
import copy
import io
import json
import os
import sys
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import (  # noqa: E402
    emu_to_in, estimate_lines, in_to_emu, load_json, save_json, sha256_file,
)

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
    return TYPE_MAP.get(str(raw).split(" ")[0].upper(), str(raw).split(" ")[0].upper())


def _ph_type(shape) -> str | None:
    try:
        return _norm_type(shape.placeholder_format.type)
    except Exception:
        return None


def _ph_idx(shape):
    try:
        return shape.placeholder_format.idx
    except Exception:
        return None


def _rect(shape) -> dict:
    return {"x": emu_to_in(shape.left), "y": emu_to_in(shape.top),
            "w": emu_to_in(shape.width), "h": emu_to_in(shape.height)}


def _set_rect(shape, x: float, y: float, w: float, h: float) -> None:
    shape.left, shape.top = in_to_emu(x), in_to_emu(y)
    shape.width, shape.height = in_to_emu(w), in_to_emu(h)


def _next_cnvid(spTree) -> int:
    """Compute max cNvPr id across ALL descendants (including spTree root)."""
    from pptx.oxml.ns import qn
    ids = [1]
    for el in spTree.iter(qn("p:cNvPr")):
        try:
            ids.append(int(el.get("id", "0")))
        except ValueError:
            pass
    return max(ids) + 1


def _restore_chrome(slide, layout, footer_text: str | None, date_text: str | None) -> list[str]:
    """Clone dt/ftr/sldNum placeholders that python-pptx add_slide() drops."""
    from pptx.oxml.ns import qn
    restored = []
    existing_idx = {_ph_idx(ph) for ph in slide.placeholders}
    spTree = slide.shapes._spTree
    for ph in layout.placeholders:
        ptype = _ph_type(ph)
        idx = _ph_idx(ph)
        if ptype not in ("FTR", "DT", "SLD_NUM") or idx in existing_idx:
            continue
        new_el = copy.deepcopy(ph._element)
        new_id = _next_cnvid(spTree)
        cnv = new_el.find(qn("p:nvSpPr") + "/" + qn("p:cNvPr"))
        if cnv is not None:
            cnv.set("id", str(new_id))
            cnv.set("name", "%s %d" % (ptype, new_id))
        spTree.append(new_el)
        restored.append(ptype)
        # Set text via the newly created placeholder shape when appropriate
        try:
            shape = next((s for s in slide.shapes if _ph_idx(s) == idx and _ph_type(s) == ptype), None)
            if shape is None or not getattr(shape, "has_text_frame", False):
                continue
            if ptype == "FTR" and footer_text:
                tf = shape.text_frame
                tf.clear()
                p = tf.paragraphs[0]
                r = p.add_run()
                r.text = footer_text
            elif ptype == "DT":
                # Remove stale cached date fields from the source template
                tf = shape.text_frame
                tf.clear()
                if date_text:
                    p = tf.paragraphs[0]
                    r = p.add_run()
                    r.text = date_text
            elif ptype == "SLD_NUM":
                # Keep native a:fld type="slidenum"; only refresh cached text
                for fld in shape._element.iter(qn("a:fld")):
                    if fld.get("type") == "slidenum":
                        t = fld.find(qn("a:t"))
                        if t is not None:
                            t.text = str(len(slide.part.package.presentation_part.presentation.slides))
        except Exception:
            pass
    return restored


def _fill_text(shape, lines: list[str], font_pt: float | None, policy: dict,
               is_title: bool = False, italic: bool = False) -> dict:
    from pptx.util import Pt
    from pptx.enum.text import MSO_AUTO_SIZE
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    try:
        tf.auto_size = MSO_AUTO_SIZE.NONE
    except Exception:
        pass
    rect = _rect(shape)
    width_pt = max(40.0, rect["w"] * 72.0)
    height_pt = max(24.0, rect["h"] * 72.0)
    line_h = (font_pt or (policy.get("font_ladder_pt", [28, 18, 16])[0] if is_title
                          else policy.get("font_ladder_pt", [28, 18, 16])[1])) * 1.35
    max_lines = max(1, int(height_pt // line_h))
    used = []
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        try:
            p.space_after = Pt(policy.get("spacing_pt", {}).get("paragraph_after_pt", 6))
        except Exception:
            pass
        r = p.add_run()
        r.text = str(line)
        # Inherit theme font (no explicit run.name) when a template is present
        if font_pt is not None:
            r.font.size = Pt(font_pt)
        if italic:
            r.font.italic = True
        used.append(str(line))
    return {"lines": len(used), "font_pt": font_pt, "width_pt": round(width_pt, 1),
            "height_pt": round(height_pt, 1), "max_lines": max_lines}


def _choose_body_font(lines: list[str], width_pt: float, height_pt: float, policy: dict) -> tuple[float, list[str], list[str]]:
    """Never shrink below the hard floor; move excess bullets to notes instead."""
    ladder = sorted({float(x) for x in policy.get("font_ladder_pt", [28, 18, 16, 14, 12])}, reverse=True)
    body_candidates = [x for x in ladder if x >= float(policy.get("hard_min_body_pt", 14))] or [14.0]
    floor = float(policy.get("hard_min_body_pt", 14))
    for size in body_candidates:
        total = 0
        for line in lines:
            total += max(1, estimate_lines(line, width_pt, size))
        if total * size * 1.35 <= height_pt:
            return size, list(lines), []
    # At floor: keep as many bullets as physically fit, remainder -> notes
    kept, moved = [], []
    for idx, line in enumerate(lines):
        cur = kept + [line]
        total = sum(max(1, estimate_lines(x, width_pt, floor)) for x in cur)
        if total * floor * 1.35 <= height_pt or not kept:
            kept.append(line)
        else:
            moved.extend(lines[idx:])
            break
    return floor, kept, moved


def _find_layout(prs, name: str | None):
    if name:
        for lay in prs.slide_layouts:
            if lay.name == name or str(getattr(lay.part, "partname", "")) == name or str(list(prs.slide_layouts).index(lay)) == str(name):
                return lay
    for lay in prs.slide_layouts:
        if any(_ph_type(p) in ("TITLE", "CTR_TITLE") for p in lay.placeholders):
            return lay
    return prs.slide_layouts[0] if prs.slide_layouts else None


def _add_textbox(slide, x, y, w, h, lines, font_pt, policy, italic=False):
    from pptx.util import Inches
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    info = _fill_text(box, lines, font_pt, policy, italic=italic)
    return box, info


def _contain_fit(pixel_w: int | None, pixel_h: int | None, box: dict) -> dict:
    bw, bh = max(0.2, box["w"]), max(0.2, box["h"])
    if pixel_w and pixel_h:
        ratio = pixel_w / pixel_h
    else:
        ratio = bw / bh
    if bw / bh > ratio:
        h = bh
        w = h * ratio
    else:
        w = bw
        h = w / ratio
    return {"x": box["x"] + (bw - w) / 2, "y": box["y"] + (bh - h) / 2,
            "w": w, "h": h, "ratio": round(ratio, 4)}


def _image_pixel_size(path: str) -> tuple[int | None, int | None]:
    try:
        from PIL import Image
        with Image.open(path) as im:
            return im.size
    except Exception:
        return None, None


def _add_table(slide, table: dict, rect: dict, policy: dict) -> dict:
    from pptx.util import Inches, Pt
    cols = list(table.get("columns") or [])
    rows = list(table.get("rows") or [])
    if not cols or not rows:
        return {"status": "skipped_empty"}
    nrows, ncols = len(rows) + 1, max(1, len(cols))
    shape = slide.shapes.add_table(nrows, ncols, Inches(rect["x"]), Inches(rect["y"]),
                                   Inches(rect["w"]), Inches(rect["h"]))
    tbl = shape.table
    size = float(policy.get("table_font_pt", 12))
    data = [cols] + [list(r)[:ncols] for r in rows[:int(policy.get("max_table_rows", 6))]]
    for ri, row in enumerate(data):
        for ci in range(ncols):
            cell = tbl.cell(ri, ci)
            cell.text = str(row[ci]) if ci < len(row) else ""
            for p in cell.text_frame.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(size)
                    if ri == 0:
                        r.font.bold = True
    return {"status": "ok", "rows": nrows, "cols": ncols, "font_pt": size,
            "rect_in": rect}


def build(deck_plan: dict, template_path: str | None, out_path: str | Path,
          policy: dict, layout_log_path: str | Path | None = None) -> dict:
    from pptx import Presentation
    from pptx.util import Inches
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    used_template = False
    if template_path and os.path.isfile(template_path):
        try:
            prs = Presentation(template_path)
            used_template = True
        except Exception:
            prs = Presentation()
            prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    else:
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    slide_offset = len(prs.slides) if used_template else 0
    W, H = emu_to_in(prs.slide_width), emu_to_in(prs.slide_height)
    margin = float(policy.get("margin_in", 0.6))
    footer_h = float(policy.get("footer_height_in", 0.32))
    title_band = float(policy.get("title_band_in", 1.0))
    content_y = margin + title_band + 0.12
    content_h = max(1.0, H - content_y - margin - footer_h)
    floor = float(policy.get("hard_min_body_pt", 14))
    ladder = sorted({float(x) for x in policy.get("font_ladder_pt", [28, 18, 16, 14, 12])}, reverse=True)
    title_sizes = [x for x in ladder if x >= 24.0] or [28.0]
    caption_size = float(policy.get("hard_min_caption_pt", 10))
    log = {"template_base": template_path if used_template else None,
           "template_sample_slides": slide_offset, "generated_slides": 0,
           "slide_size_in": {"width": W, "height": H},
           "policy": policy, "slides": [], "warnings": []}
    if not used_template:
        log["warnings"].append("no usable template; standalone academic layout used")
    tpl_sha = sha256_file(template_path) if used_template and os.path.isfile(template_path) else None

    for s in deck_plan.get("slides", []):
        layout = _find_layout(prs, s.get("template_layout"))
        slide = prs.slides.add_slide(layout) if layout is not None else prs.slides.add_slide(prs.slide_layouts[0])
        layout_name = layout.name if layout is not None else None
        # Evidence footer text (short, uniform)
        ev0 = (s.get("evidence") or [{}])[0]
        src = Path(str(ev0.get("source", "source material"))).name
        loc = str(ev0.get("locator", ""))
        footer_text = "Source: %s | %s" % (src, loc) if src else None
        master_footer, master_date = None, None
        try:
            master = layout.slide_master if layout is not None else prs.slide_masters[0]
            for ph in master.placeholders:
                if _ph_type(ph) == "FTR" and ph.text_frame.text.strip():
                    master_footer = ph.text_frame.text.strip()
                elif _ph_type(ph) == "DT" and ph.text_frame.text.strip():
                    master_date = ph.text_frame.text.strip()
        except Exception:
            pass
        chrome = _restore_chrome(slide, layout, master_footer or footer_text, None) if layout is not None else []
        # Fill footer placeholder text with source citation when present
        for ph in slide.placeholders:
            if _ph_type(ph) == "FTR" and footer_text:
                _fill_text(ph, [footer_text[:160]], caption_size, policy)
        used_phs = []
        # Title
        title_ph = next((p for p in slide.placeholders if _ph_type(p) in ("TITLE", "CTR_TITLE")), None)
        title_lines = [str(s.get("title") or "")]
        title_box_info = None
        if title_ph is not None:
            rect = _rect(title_ph)
            width_pt = rect["w"] * 72.0
            height_pt = rect["h"] * 72.0
            size = title_sizes[0]
            for cand in title_sizes:
                if max(1, estimate_lines(title_lines[0], width_pt, cand)) <= int(policy.get("title_max_lines", 2)):
                    size = cand
                    break
            else:
                size = title_sizes[-1]
            title_box_info = _fill_text(title_ph, title_lines, size, policy, is_title=True)
            used_phs.append({"idx": _ph_idx(title_ph), "type": _ph_type(title_ph), "role": "title"})
        else:
            _, title_box_info = _add_textbox(slide, margin, margin, W - 2 * margin, title_band - 0.1,
                                             title_lines, title_sizes[0], policy)
        # Body placeholders
        body_phs = [p for p in slide.placeholders if _ph_type(p) in ("BODY", "OBJ", "SUBTITLE")]
        bullets = list(s.get("bullets") or [])
        images = [im for im in (s.get("images") or []) if im.get("path") and os.path.isfile(im["path"])]
        table = s.get("table")
        overflow_moved = []
        image_infos, table_info = [], None
        body_info = None
        if body_phs:
            # Prefer first content placeholder for text (or figure if no bullets)
            text_ph = body_phs[0]
            body_rect = _rect(text_ph)
            if bullets:
                width_pt = body_rect["w"] * 72.0
                height_pt = body_rect["h"] * 72.0
                font_pt, kept, moved = _choose_body_font(bullets, width_pt, height_pt, policy)
                overflow_moved = moved
                body_info = _fill_text(text_ph, kept, font_pt, policy)
                used_phs.append({"idx": _ph_idx(text_ph), "type": _ph_type(text_ph), "role": "body"})
                # If a second content placeholder exists and there is an image, use it
                if len(body_phs) > 1 and images:
                    img_rect = _rect(body_phs[1])
                    _fill_text(body_phs[1], [""], floor, policy)
                    used_phs.append({"idx": _ph_idx(body_phs[1]), "type": _ph_type(body_phs[1]), "role": "figure"})
                    fit = _contain_fit(*_image_pixel_size(images[0]["path"]), img_rect)
                    slide.shapes.add_picture(images[0]["path"], Inches(fit["x"]), Inches(fit["y"]),
                                             Inches(fit["w"]), Inches(fit["h"]))
                    image_infos.append({"path": images[0]["path"], "fit": fit, "pixel_ratio": fit["ratio"]})
                    images = images[1:]
                elif images:
                    # Shrink text placeholder area and place figure alongside
                    half_w = max(1.0, (body_rect["w"] - 0.2) / 2)
                    _set_rect(text_ph, body_rect["x"], body_rect["y"], half_w, body_rect["h"])
                    font_pt, kept, moved = _choose_body_font(bullets, half_w * 72.0, body_rect["h"] * 72.0, policy)
                    overflow_moved = overflow_moved + [x for x in moved if x not in overflow_moved]
                    body_info = _fill_text(text_ph, kept, font_pt, policy)
                    img_rect = {"x": body_rect["x"] + half_w + 0.2, "y": body_rect["y"],
                                "w": body_rect["w"] - half_w - 0.2, "h": body_rect["h"]}
                    fit = _contain_fit(*_image_pixel_size(images[0]["path"]), img_rect)
                    slide.shapes.add_picture(images[0]["path"], Inches(fit["x"]), Inches(fit["y"]),
                                             Inches(fit["w"]), Inches(fit["h"]))
                    image_infos.append({"path": images[0]["path"], "fit": fit, "pixel_ratio": fit["ratio"]})
                    images = images[1:]
            else:
                # Empty body placeholder: use for figure or table
                _fill_text(text_ph, [""], floor, policy)
                used_phs.append({"idx": _ph_idx(text_ph), "type": _ph_type(text_ph), "role": "visual"})
                if images and not table:
                    fit = _contain_fit(*_image_pixel_size(images[0]["path"]), body_rect)
                    slide.shapes.add_picture(images[0]["path"], Inches(fit["x"]), Inches(fit["y"]),
                                             Inches(fit["w"]), Inches(fit["h"]))
                    image_infos.append({"path": images[0]["path"], "fit": fit, "pixel_ratio": fit["ratio"]})
                    images = images[1:]
                elif table:
                    table_info = _add_table(slide, table, body_rect, policy)
        else:
            # Fallback textbox (real template still used for master/layout/theme)
            body_rect = {"x": margin, "y": content_y, "w": W - 2 * margin, "h": content_h}
            if bullets and images:
                tw = max(1.0, (body_rect["w"] - 0.25) * 0.55)
                body_rect["w"] = tw
                img_rect = {"x": margin + tw + 0.25, "y": content_y,
                            "w": W - 2 * margin - tw - 0.25, "h": content_h * 0.8}
                fit = _contain_fit(*_image_pixel_size(images[0]["path"]), img_rect)
                slide.shapes.add_picture(images[0]["path"], Inches(fit["x"]), Inches(fit["y"]),
                                         Inches(fit["w"]), Inches(fit["h"]))
                image_infos.append({"path": images[0]["path"], "fit": fit, "pixel_ratio": fit["ratio"]})
                images = images[1:]
            if bullets:
                font_pt, kept, moved = _choose_body_font(bullets, body_rect["w"] * 72.0,
                                                         body_rect["h"] * 72.0, policy)
                overflow_moved = moved
                _, body_info = _add_textbox(slide, body_rect["x"], body_rect["y"],
                                            body_rect["w"], body_rect["h"], kept, font_pt, policy)
        # Additional images in a horizontal row below existing content (no overlap)
        if images:
            slot_h = max(0.8, min(2.4, content_h * 0.38))
            slot_y = content_y + content_h - slot_h
            slot_w = (W - 2 * margin - 0.2 * (len(images) - 1)) / len(images)
            for i, im in enumerate(images[:2]):
                rect = {"x": margin + i * (slot_w + 0.2), "y": slot_y, "w": slot_w, "h": slot_h - 0.25}
                fit = _contain_fit(*_image_pixel_size(im["path"]), rect)
                slide.shapes.add_picture(im["path"], Inches(fit["x"]), Inches(fit["y"]),
                                         Inches(fit["w"]), Inches(fit["h"]))
                image_infos.append({"path": im["path"], "fit": fit, "pixel_ratio": fit["ratio"]})
                if im.get("caption"):
                    _add_textbox(slide, rect["x"], slot_y + slot_h - 0.22, rect["w"], 0.22,
                                 [str(im["caption"])[:120]], caption_size, policy, italic=True)
        # Table fallback (below bullet area, no overlap with figures)
        if table and table_info is None:
            t_rect = {"x": margin, "y": content_y + content_h * 0.55,
                      "w": W - 2 * margin, "h": content_h * 0.42}
            table_info = _add_table(slide, table, t_rect, policy)
        # Uniform source footer when template declares no footer placeholder
        if "FTR" not in chrome and footer_text:
            _add_textbox(slide, margin, H - margin - footer_h + 0.04,
                         W - 2 * margin, footer_h - 0.04, [footer_text[:160]],
                         caption_size, policy)
        # Speaker notes: cues + evidence locators + overflowed bullets
        notes = s.get("notes") or {}
        note_lines = []
        for key in ("transition", "emphasis", "limits", "backup"):
            if notes.get(key):
                note_lines.append("%s: %s" % (key, notes[key]))
        for ev in s.get("evidence") or []:
            note_lines.append("[%s] %s (%s): %s" % (
                ev.get("eid", "ev"), ev.get("source", "source"),
                ev.get("locator", "?"), str(ev.get("quote", ""))[:400]))
        if overflow_moved:
            note_lines.append("overflow_moved_from_slide: " + " | ".join(overflow_moved))
        try:
            tf = slide.notes_slide.notes_text_frame
            tf.text = "\n".join(note_lines)
        except Exception as e:
            log["warnings"].append("slide %d notes failed: %s" % (s.get("no"), e))
        log["slides"].append({
            "slide_no": slide_offset + s.get("no", 0), "plan_no": s.get("no"),
            "role": s.get("role"), "title": s.get("title"),
            "template_layout": layout_name,
            "placeholders_used": used_phs, "chrome_restored": chrome,
            "title_box": title_box_info, "body_box": body_info,
            "images": image_infos, "table": table_info,
            "footer_text": footer_text,
            "overflow_moved_to_notes": overflow_moved,
            "inheritance": "real" if used_template and used_phs else
                           ("real_plus_textbox_fallback" if used_template else "standalone_fallback"),
            "rule_map": s.get("rule_map"),
        })
    prs.save(str(out_path))
    log["generated_slides"] = len(log["slides"])
    log["output"] = str(out_path)
    log["pptx_sha256"] = sha256_file(out_path)
    log["template_sha256"] = tpl_sha
    if layout_log_path:
        save_json(layout_log_path, log)
    return log


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("plan")
    ap.add_argument("--out", default="/app/output/presentation.pptx")
    ap.add_argument("--template", default=None)
    ap.add_argument("--policy", default=None)
    ap.add_argument("--log", default="/app/work/layout_log.json")
    args = ap.parse_args()
    here = Path(__file__).resolve().parent.parent
    policy = load_json(args.policy) or load_json(here / "assets" / "layout-policy.json") or {}
    plan = load_json(args.plan) or {}
    template = args.template or plan.get("template_path")
    log = build(plan, template, args.out, policy, args.log)
    print(json.dumps({"status": "ok", "generated": log["generated_slides"],
                      "template_sample_slides": log["template_sample_slides"],
                      "inheritance_real": sum(1 for s in log["slides"] if s["inheritance"] == "real"),
                      "warnings": log["warnings"],
                      "pptx_sha256": log["pptx_sha256"]}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
