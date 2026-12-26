#!/usr/bin/env python3
"""Extract verifiable figure images from source PDFs with page/caption locators.

Uses pdftoppm or PyMuPDF to rasterise a real source page. When PyMuPDF is
available, crops the region above/below the detected caption; otherwise keeps
the full page render and labels it figure_mode='page_render' honestly. Never
synthesises a figure or invents data.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import find_tool, load_json, run_cmd, save_json, sha256_file  # noqa: E402

FIG_RE = re.compile(r"(?:Figure|Fig\.|图)\s*(\d+(?:\.[A-Za-z0-9]+)*)", re.IGNORECASE)


def _render_page(pdf: Path, page_no: int, outdir: Path, dpi: int = 160) -> Path | None:
    outdir.mkdir(parents=True, exist_ok=True)
    stem = "%s_p%03d" % (pdf.stem, page_no)
    pdftoppm = find_tool("pdftoppm")
    if pdftoppm:
        prefix = outdir / stem
        r = run_cmd([pdftoppm, "-png", "-r", str(dpi), "-f", str(page_no),
                     "-l", str(page_no), "-singlefile", str(pdf), str(prefix)], timeout=180)
        if r.returncode == 0:
            for cand in (outdir / (stem + ".png"), Path(str(prefix) + ".png")):
                if cand.is_file():
                    return cand
    try:
        import fitz
        with fitz.open(str(pdf)) as doc:
            if page_no <= doc.page_count:
                pix = doc[page_no - 1].get_pixmap(dpi=dpi)
                dest = outdir / (stem + ".png")
                pix.save(str(dest))
                return dest
    except Exception:
        pass
    return None


def _crop_around_caption(pdf: Path, page_no: int, caption_label: str, rendered: Path) -> tuple[Path, str]:
    """Crop to the figure region adjacent to the caption using PyMuPDF bboxes."""
    try:
        import fitz
        from PIL import Image
        with fitz.open(str(pdf)) as doc:
            if page_no > doc.page_count:
                return rendered, "page_render"
            page = doc[page_no - 1]
            rects = page.search_for(caption_label)
            if not rects:
                return rendered, "page_render"
            cap = rects[0]
            pr = page.rect
            with Image.open(rendered) as im:
                sx = im.width / max(1.0, pr.width)
                sy = im.height / max(1.0, pr.height)
                # Figure usually sits above its caption; otherwise below it
                if cap.y0 > pr.height * 0.25:
                    box = (0, 0, im.width, max(10, int(cap.y0 * sy) - 4))
                else:
                    box = (0, min(im.height - 10, int(cap.y1 * sy) + 4), im.width, im.height)
                if (box[2] - box[0]) < 60 or (box[3] - box[1]) < 60:
                    return rendered, "page_render"
                cropped = im.crop(box)
                dest = rendered.with_name(rendered.stem + "_crop.png")
                cropped.save(str(dest))
                return dest, "caption_crop"
    except Exception:
        pass
    return rendered, "page_render"


def extract(index: dict, work_dir: Path, max_figures: int = 12) -> dict:
    work_dir = Path(work_dir)
    fig_dir = work_dir / "extracted-figures"
    records, gaps = [], []
    for paper in index.get("papers", []):
        src = Path(paper.get("path", ""))
        if src.suffix.lower() != ".pdf" or not src.is_file():
            continue
        for pg in paper.get("pages", []):
            if len(records) >= max_figures:
                break
            page_no = int(pg.get("page", 0))
            text = str(pg.get("text", ""))
            matches = list(FIG_RE.finditer(text))
            if not matches:
                continue
            label = "Fig. " + matches[0].group(1)
            rendered = _render_page(src, page_no, fig_dir)
            if not rendered:
                gaps.append("no PDF page renderer available for %s page %d" % (src.name, page_no))
                break
            dest, mode = _crop_around_caption(src, page_no, label, rendered)
            try:
                from PIL import Image
                with Image.open(dest) as im:
                    pw, ph = im.size
            except Exception:
                pw, ph = None, None
            # Locate the caption line containing the figure number
            caption = ""
            for line in text.splitlines():
                if matches[0].group(1) in line and re.search(r"Figure|Fig\.|图", line, re.I):
                    caption = " ".join(line.split())[:180]
                    break
            records.append({
                "path": str(dest), "sha256": sha256_file(dest),
                "source": src.name, "page": page_no,
                "locator": "page %d" % page_no,
                "figure_ref": label, "caption": caption or label,
                "mode": mode, "pixel_size": [pw, ph] if pw else None,
                "pixel_ratio": round(pw / ph, 4) if pw and ph else None,
            })
    out = {"status": "ok" if records else "no_figures",
           "figures": records, "gaps": gaps,
           "note": "Figures derived from actual PDF pages with caption locators; page_render mode is flagged when caption cropping was unavailable."}
    save_json(work_dir / "figures_index.json", out)
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--index", default="/app/work/materials_index.json")
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--max-figures", type=int, default=12)
    args = ap.parse_args()
    res = extract(load_json(args.index, {}) or {}, Path(args.work), args.max_figures)
    print(json.dumps({"status": res["status"], "figures": len(res["figures"]),
                      "gaps": res["gaps"]}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
