#!/usr/bin/env python3
"""Real Office export and rendered-PDF/PNG verification.

Uses LibreOffice headless when available, pdftoppm/PyMuPDF for PNG previews,
and pdfinfo/pdftotext/pdffonts (with pypdf fallback) for page count, visible
text and font-substitution audits.  A missing backend is reported honestly as
no_renderer and never substituted with an SVG or claimed success.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import find_tool, load_json, norm_text, run_cmd, save_json, sha256_file  # noqa: E402


def _pdf_info(pdf: Path) -> dict:
    out = {"pages": None, "backend": None}
    exe = find_tool("pdfinfo")
    if exe:
        r = run_cmd([exe, str(pdf)], timeout=60)
        if r.returncode == 0:
            m = re.search(r"(?m)^Pages:\s+(\d+)", r.stdout.decode("utf-8", errors="replace"))
            if m:
                out["pages"] = int(m.group(1))
                out["backend"] = "pdfinfo"
    if out["pages"] is None:
        try:
            import pypdf
            out["pages"] = len(pypdf.PdfReader(str(pdf)).pages)
            out["backend"] = "pypdf"
        except Exception:
            pass
    return out


def _pdf_text(pdf: Path) -> list[str]:
    exe = find_tool("pdftotext")
    if exe:
        r = run_cmd([exe, "-layout", str(pdf), "-"], timeout=120)
        if r.returncode == 0:
            chunks = r.stdout.decode("utf-8", errors="replace").split("\x0c")
            return [c for c in chunks if c.strip()]
    try:
        import pypdf
        return [p.extract_text() or "" for p in pypdf.PdfReader(str(pdf)).pages]
    except Exception:
        return []


def _pdf_fonts(pdf: Path) -> list[str]:
    exe = find_tool("pdffonts")
    if not exe:
        return []
    r = run_cmd([exe, str(pdf)], timeout=60)
    if r.returncode != 0:
        return []
    lines = r.stdout.decode("utf-8", errors="replace").splitlines()
    fonts = []
    for line in lines[2:]:
        parts = line.split()
        if len(parts) >= 5:
            fonts.append({"name": parts[0], "type": parts[1], "embedded": parts[3] == "yes"})
    return fonts


MAX_PNG_FILES = 24


def _contact_sheets(paths: list[str], outdir: Path) -> list[str]:
    """Cap image count while keeping every page visible for inspection."""
    try:
        from PIL import Image
    except Exception:
        return paths[:MAX_PNG_FILES]
    n = len(paths)
    sheets = min(MAX_PNG_FILES, max(1, (n + 5) // 6))
    per = (n + sheets - 1) // sheets
    cols = min(3, per)
    rows = (per + cols - 1) // cols
    out = []
    for s in range(sheets):
        chunk = paths[s * per:(s + 1) * per]
        if not chunk:
            continue
        ims = [Image.open(p).convert("RGB").resize((480, 270)) for p in chunk]
        canvas = Image.new("RGB", (cols * 480, rows * 270), "white")
        for i, im in enumerate(ims):
            canvas.paste(im, ((i % cols) * 480, (i // cols) * 270))
        dest = outdir / ("contact-sheet-%02d.png" % (s + 1))
        canvas.save(str(dest))
        out.append(str(dest))
    for p in paths:
        try:
            Path(p).unlink()
        except OSError:
            pass
    return out


def _render_pngs(pdf: Path, outdir: Path) -> list[str]:
    outdir.mkdir(parents=True, exist_ok=True)
    pdftoppm = find_tool("pdftoppm")
    paths = []
    if pdftoppm:
        r = run_cmd([pdftoppm, "-png", "-r", "120", str(pdf), str(outdir / "slide")], timeout=300)
        if r.returncode == 0:
            paths = sorted(str(p) for p in outdir.glob("slide-*.png"))
    if not paths:
        try:
            import fitz
            with fitz.open(str(pdf)) as doc:
                for i, page in enumerate(doc, 1):
                    pix = page.get_pixmap(dpi=120)
                    p = outdir / ("slide-%02d.png" % i)
                    pix.save(str(p))
                    paths.append(str(p))
        except Exception:
            return []
    if len(paths) > MAX_PNG_FILES:
        return _contact_sheets(paths, outdir)
    return paths


def render_deck(pptx: Path, plan: dict, out_dir: Path, tpl_report: dict | None = None) -> dict:
    pptx, out_dir = Path(pptx), Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = out_dir / "presentation.pdf"
    report = {"status": "no_renderer", "pptx": str(pptx), "pptx_sha256": sha256_file(pptx),
              "pdf": None, "pngs": [], "page_count": None, "backend": None,
              "visible_text_audit": {"status": "not_run"},
              "font_audit": {"status": "not_run"}, "notes": []}
    office = find_tool("soffice", "SOFFICE_PATH") or find_tool("libreoffice")
    if not office:
        report["notes"].append("no LibreOffice/soffice executable found; PDF/PNG export unavailable")
        return report
    with tempfile.TemporaryDirectory(prefix="ppt_render_") as tmp:
        cmd = [office, "--headless", "--norestore", "--nodefault", "--nofirststartwizard",
               "--convert-to", "pdf", "--outdir", tmp, str(pptx)]
        r = run_cmd(cmd, timeout=300)
        produced = list(Path(tmp).glob("*.pdf"))
        if r.returncode != 0 or not produced:
            report["status"] = "export_failed"
            report["notes"].append("Office export failed: %s" %
                                   r.stderr.decode("utf-8", errors="replace")[:400])
            return report
        pdf_path.write_bytes(produced[0].read_bytes())
    info = _pdf_info(pdf_path)
    pngs = _render_pngs(pdf_path, out_dir / "rendered")
    # Visible text audit: planned titles should be searchable in the PDF text
    pages = _pdf_text(pdf_path)
    plan_slides = plan.get("slides", [])
    offset = max(0, (info["pages"] or 0) - len(plan_slides))
    checked, missing = 0, []
    for i, ps in enumerate(plan_slides):
        idx = offset + i
        if idx >= len(pages):
            missing.append({"slide": i + 1, "reason": "pdf page absent"})
            continue
        hay = norm_text(pages[idx])
        title = norm_text(ps.get("title", ""))
        if title:
            checked += 1
            if title[:24] not in hay:
                missing.append({"slide": i + 1, "title": ps.get("title", ""),
                                "reason": "title not found in rendered PDF text"})
    fonts = _pdf_fonts(pdf_path)
    declared = set()
    if tpl_report:
        for fam in (tpl_report.get("fonts") or {}).values():
            for v in fam.values():
                if v and v not in ("+mn-lt", "+mj-lt", "+mn-ea", "+mj-ea"):
                    declared.add(v)
    embedded = sorted({f["name"] for f in fonts if f["embedded"]})
    report.update({
        "status": "ok" if pngs else "pdf_only_no_png",
        "backend": office, "pdf": str(pdf_path), "pdf_sha256": sha256_file(pdf_path),
        "pngs": pngs, "png_count": len(pngs),
        "page_count": info["pages"], "page_count_backend": info["backend"],
        "visible_text_audit": {"status": "pass" if not missing else "warn",
                               "checked_titles": checked, "missing": missing},
        "font_audit": {"status": "ok" if fonts else "pdffonts_unavailable",
                       "declared_theme_fonts": sorted(declared),
                       "embedded_pdf_fonts": embedded,
                       "fonts": fonts},
    })
    return report


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("pptx")
    ap.add_argument("--plan", default="/app/work/deck_plan.json")
    ap.add_argument("--template", default="/app/work/template_report.json")
    ap.add_argument("--outdir", default="/app/output")
    ap.add_argument("--work", default="/app/work")
    args = ap.parse_args()
    rep = render_deck(Path(args.pptx), load_json(args.plan) or {}, Path(args.outdir),
                      load_json(args.template))
    save_json(Path(args.work) / "render_report.json", rep)
    save_json(Path(args.outdir) / "office-render.json", rep)
    print(json.dumps({"status": rep["status"], "pdf": rep["pdf"],
                      "png_count": rep["png_count"], "page_count": rep["page_count"],
                      "visible_text": rep["visible_text_audit"]["status"],
                      "notes": rep["notes"]}, ensure_ascii=False, indent=2))
    return 0 if rep["status"].startswith("ok") or rep["status"] == "pdf_only_no_png" else 2


if __name__ == "__main__":
    raise SystemExit(main())
