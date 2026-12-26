#!/usr/bin/env python3
"""Read-only input discovery and source material extraction.

Never assumes content from labels: every text chunk carries a real locator
(file, page or line range) and a sha256 of its source file.  Extraction is a
reading aid, not a scientific judgment.
"""
from __future__ import annotations

import argparse
import io
import json
import os
import re
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import (  # noqa: E402
    CAPTION_RE, DOC_EXT, IMG_EXT, PDF_EXT, PRES_EXT, TEXT_EXT,
    caption_tokens, emu_to_in, load_json, run_cmd, save_json, save_text,
    sha256_file,
)

TEMPLATE_WORDS = ("template", "tpl", "模板", "母版", "theme", "master", "style", "标准")
DECK_WORDS = ("start", "deck", "slides", "ppt", "draft", "origin", "input", "起始", "原稿", "演示", "旧版")
PAPER_WORDS = ("paper", "article", "source", "material", "论文", "文献", "正文", "材料")
CASE_META = {"case.json", "config.json", "task.md", "instruction.md", "resources.yaml", "resources.yml"}
MAX_TEXT_CHARS = 6000


def _walk_files(root: Path) -> list[Path]:
    out = []
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if not d.startswith(".") and d not in ("node_modules", "__pycache__")]
        for name in sorted(filenames):
            if name.startswith("."):
                continue
            p = Path(dirpath) / name
            if p.is_file():
                out.append(p)
    return sorted(out, key=lambda p: str(p))


def _path_hints(obj, found: list[str], prefix: str = "") -> None:
    if isinstance(obj, dict):
        for k, v in obj.items():
            key = str(k).lower()
            if isinstance(v, str) and any(ext in v.lower() for ext in (".pptx", ".potx", ".pdf", ".md", ".txt", ".png", ".jpg", ".docx")):
                found.append((key, v))
            elif isinstance(v, (dict, list)):
                _path_hints(v, found, prefix + key + ".")
    elif isinstance(obj, list):
        for item in obj:
            _path_hints(item, found, prefix)


def _resolve_hint(raw: str, root: Path) -> Path | None:
    s = str(raw).strip().strip("`\"'")
    s = s.split("?")[0].split("#")[0]
    for cand in (Path(s), root / s, root / s.lstrip("/"), root / Path(s).name):
        try:
            if cand.is_file():
                return cand.resolve()
        except OSError:
            continue
    return None


def _score_role(path: Path, explicit: dict) -> str:
    name = path.name.lower()
    parent = path.parent.name.lower()
    ext = path.suffix.lower()
    for role, paths in explicit.items():
        if path.resolve() in paths:
            return role
    if ext in (".potx", ".potm"):
        return "template"
    if ext in PRES_EXT:
        score_t = sum(3 for w in TEMPLATE_WORDS if w in name) + sum(1 for w in TEMPLATE_WORDS if w in parent)
        score_d = sum(3 for w in DECK_WORDS if w in name) + sum(1 for w in DECK_WORDS if w in parent)
        if "template" in name and "start" in name:
            score_d += 2
        return "template" if score_t > score_d else "starting_deck"
    if ext in PDF_EXT or ext in TEXT_EXT or ext in DOC_EXT:
        return "paper"
    if ext in IMG_EXT:
        return "figure"
    return "other"


def discover(root: Path, case: dict) -> dict:
    root = Path(root).resolve()
    files = _walk_files(root)
    raw_hints: list[tuple[str, str]] = []
    _path_hints(case, raw_hints)
    task_md = root / "task.md"
    if task_md.is_file():
        text = task_md.read_text(encoding="utf-8", errors="replace")
        for m in re.finditer(r"`([^`\n]+\.(?:pptx|potx|pdf|md|txt|png|jpg|docx))`", text, re.I):
            raw_hints.append(("task.md", m.group(1)))
    explicit = {"template": set(), "starting_deck": set(), "paper": set()}
    for key, raw in raw_hints:
        resolved = _resolve_hint(raw, root)
        if not resolved:
            continue
        if any(w in key for w in ("template", "tpl", "模板", "target", "母版")):
            explicit["template"].add(resolved)
        elif any(w in key for w in ("start", "deck", "base", "origin", "起始", "原稿")):
            explicit["starting_deck"].add(resolved)
        elif any(w in key for w in ("paper", "source", "material", "doc", "论文", "材料")):
            explicit["paper"].add(resolved)
    roles = {"template": [], "starting_deck": [], "paper": [], "figure": [], "other": []}
    for f in files:
        if f.name in CASE_META:
            continue
        role = _score_role(f, explicit)
        roles[role].append(f)
    # If explicit template path given, remove it from other presentation roles
    if explicit["template"]:
        for r in ("starting_deck", "paper", "other"):
            roles[r] = [f for f in roles[r] if f.resolve() not in explicit["template"]]
    # If no explicit starting deck and multiple pptx present, the non-template pptx is the starting deck
    if not roles["starting_deck"] and len(roles["template"]) > 1:
        roles["starting_deck"] = roles["template"][1:]
        roles["template"] = roles["template"][:1]
    return roles


def extract_pdf(path: Path, max_pages: int = 0) -> dict:
    out = {"status": "ok", "backend": None, "page_count": None, "pages": [],
           "sha256": sha256_file(path), "gaps": []}
    try:
        import pypdf
        reader = pypdf.PdfReader(str(path))
        total = len(reader.pages)
        out["page_count"] = total
        out["backend"] = "pypdf"
        limit = total if max_pages <= 0 else min(total, max_pages)
        for i in range(limit):
            try:
                txt = reader.pages[i].extract_text() or ""
            except Exception as e:
                txt = ""
                out["gaps"].append("page %d extraction error: %s" % (i + 1, e))
            truncated = len(txt) > MAX_TEXT_CHARS
            out["pages"].append({
                "page": i + 1, "chars": len(txt),
                "inventory_text_truncated": truncated,
                "text": txt[:MAX_TEXT_CHARS],
                "captions": caption_tokens(txt),
            })
    except Exception as e:
        out["status"] = "error"
        out["backend"] = "pypdf_failed"
        out["gaps"].append("pypdf failed: %s" % e)
        exe = run_cmd(["pdftotext", "-layout", str(path), "-"])
        if exe.returncode == 0:
            chunks = exe.stdout.decode("utf-8", errors="replace").split("\x0c")
            out["status"] = "ok"
            out["backend"] = "pdftotext"
            out["page_count"] = max(1, len(chunks) - 1)
            for i, chunk in enumerate(chunks):
                if not chunk.strip():
                    continue
                out["pages"].append({"page": i + 1, "chars": len(chunk),
                                     "inventory_text_truncated": len(chunk) > MAX_TEXT_CHARS,
                                     "text": chunk[:MAX_TEXT_CHARS],
                                     "captions": caption_tokens(chunk)})
            out["gaps"].append("pypdf unavailable; pdftotext fallback used")
    out["sections"] = [{"heading": "Page %d" % pg["page"], "line": pg["page"],
                        "locator": "page %d" % pg["page"],
                        "text": pg["text"], "truncated": pg["inventory_text_truncated"]}
                       for pg in out["pages"]]
    out["captions"] = [{"label": c, "page": pg["page"], "text": pg["text"][:200]}
                       for pg in out["pages"] for c in pg["captions"]]
    if out["page_count"] and len(out["pages"]) < out["page_count"]:
        out["gaps"].append("only %d/%d pages parsed" % (len(out["pages"]), out["page_count"]))
    return out


def extract_text_file(path: Path) -> dict:
    raw = path.read_text(encoding="utf-8-sig", errors="replace")
    lines = raw.splitlines()
    sections, cur = [], {"heading": "(front matter)", "line": 1, "lines": []}
    captions = []
    for i, line in enumerate(lines, 1):
        m = re.match(r"^(#{1,6})\s+(.*)$", line)
        if m:
            if cur["lines"] or cur["heading"] != "(front matter)":
                sections.append(cur)
            cur = {"heading": m.group(2).strip(), "line": i, "lines": []}
            continue
        cm = CAPTION_RE.match(line.strip())
        if cm and len(cm.group(1)) <= 16:
            captions.append({"label": cm.group(1).strip(), "line": i, "text": line.strip()[:200]})
        cur["lines"].append(line)
    if cur["lines"]:
        sections.append(cur)
    for s in sections:
        start = s["line"]
        s["text"] = "\n".join(s["lines"]).strip()
        s["locator"] = "lines %d-%d" % (start, start + len(s["lines"]) - 1)
        s["truncated"] = len(s["text"]) > MAX_TEXT_CHARS
        s["text"] = s["text"][:MAX_TEXT_CHARS]
        del s["lines"]
    return {"status": "ok", "backend": "text", "sha256": sha256_file(path),
            "sections": sections, "captions": captions, "chars": len(raw)}


def extract_docx(path: Path) -> dict:
    try:
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml").decode("utf-8", errors="replace")
        paras = re.findall(r"<w:p[ >].*?</w:p>", xml, re.S)
        lines = []
        for p in paras:
            txt = "".join(re.findall(r"<w:t[^>]*>(.*?)</w:t>", p, re.S))
            if txt.strip():
                lines.append(txt.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">"))
        return {"status": "ok", "backend": "docx-xml", "sha256": sha256_file(path),
                "sections": [{"heading": "paragraphs", "line": 1,
                              "locator": "paragraphs 1-%d" % len(lines),
                              "text": "\n".join(lines)[:MAX_TEXT_CHARS],
                              "truncated": len("\n".join(lines)) > MAX_TEXT_CHARS}],
                "captions": [{"label": c, "line": i + 1, "text": lines[i][:200]}
                             for i, line in enumerate(lines) for c in caption_tokens(line)],
                "chars": sum(len(x) for x in lines)}
    except Exception as e:
        return {"status": "error", "backend": "docx-xml", "sha256": sha256_file(path),
                "gaps": ["docx extraction failed: %s" % e], "sections": [], "captions": []}


def extract_starting_deck(path: Path, asset_dir: Path | None = None) -> dict:
    """Read-only extraction of an existing PPTX: shapes, tables, notes, images."""
    out = {"status": "ok", "path": str(path), "sha256": sha256_file(path), "slides": [], "gaps": []}
    try:
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE
    except Exception as e:
        out["status"] = "error"
        out["gaps"].append("python-pptx unavailable: %s" % e)
        return out
    if asset_dir:
        asset_dir.mkdir(parents=True, exist_ok=True)
    try:
        prs = Presentation(str(path))
    except Exception as e:
        out["status"] = "error"
        out["gaps"].append("starting deck unreadable: %s" % e)
        return out
    out["slide_size_in"] = {"width": emu_to_in(prs.slide_width), "height": emu_to_in(prs.slide_height)}
    for idx, slide in enumerate(prs.slides, 1):
        shapes, pics, tables = [], [], []
        try:
            notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        except Exception:
            notes = ""
        for sh in slide.shapes:
            entry = {"name": sh.name, "shape_type": str(sh.shape_type),
                     "rect_in": {"x": emu_to_in(sh.left), "y": emu_to_in(sh.top),
                                 "w": emu_to_in(sh.width), "h": emu_to_in(sh.height)}}
            if sh.is_placeholder:
                try:
                    entry["placeholder"] = {"idx": sh.placeholder_format.idx,
                                            "type": str(sh.placeholder_format.type)}
                except Exception:
                    pass
            if getattr(sh, "has_text_frame", False):
                entry["text"] = sh.text_frame.text.strip()
                entry["paragraphs"] = [p.text.strip() for p in sh.text_frame.paragraphs if p.text.strip()]
            if getattr(sh, "has_table", False):
                rows = [[c.text.strip() for c in row.cells] for row in sh.table.rows]
                entry["table"] = rows
                tables.append({"name": sh.name, "rows": rows,
                               "rect_in": entry["rect_in"]})
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    blob = sh.image.blob
                    ext = sh.image.ext or "png"
                    sha = __import__("hashlib").sha256(blob).hexdigest()
                    img_path = None
                    if asset_dir:
                        img_path = asset_dir / ("s%02d_%s.%s" % (idx, sha[:10], ext))
                        if not img_path.exists():
                            img_path.write_bytes(blob)
                    pic = {"name": sh.name, "sha256": sha, "ext": ext,
                           "bytes": len(blob), "path": str(img_path) if img_path else None,
                           "rect_in": entry["rect_in"]}
                    try:
                        from PIL import Image
                        with Image.open(io.BytesIO(blob)) as im:
                            pic["pixel_size"] = list(im.size)
                            pic["pixel_ratio"] = round(im.size[0] / im.size[1], 4)
                    except Exception:
                        pass
                    pics.append(pic)
                    entry["image"] = pic
                except Exception as e:
                    out["gaps"].append("slide %d image extraction failed: %s" % (idx, e))
            shapes.append(entry)
        out["slides"].append({
            "slide_no": idx,
            "layout": slide.slide_layout.name if slide.slide_layout else None,
            "layout_part": str(getattr(getattr(slide.slide_layout, "part", None), "partname", "")),
            "shapes": shapes, "pictures": pics, "tables": tables, "notes": notes,
        })
    return out


def build_index(input_root: Path, case: dict, work_dir: Path, max_pages: int = 0) -> dict:
    input_root, work_dir = Path(input_root).resolve(), Path(work_dir).resolve()
    work_dir.mkdir(parents=True, exist_ok=True)
    roles = discover(input_root, case)
    papers = []
    for f in roles["paper"]:
        ext = f.suffix.lower()
        if ext in PDF_EXT:
            info = extract_pdf(f, max_pages)
        elif ext in DOC_EXT:
            info = extract_docx(f)
        elif ext in TEXT_EXT:
            info = extract_text_file(f)
        else:
            continue
        info["path"] = str(f)
        info["name"] = f.name
        papers.append(info)
    starting = None
    if roles["starting_deck"]:
        starting = extract_starting_deck(roles["starting_deck"][0], work_dir / "deck-images")
    index = {
        "input_root": str(input_root),
        "case_id": __import__("os").path.basename(str(input_root)) if not case.get("case_id") else case.get("case_id"),
        "roles": {k: [str(p) for p in v] for k, v in roles.items()},
        "template_path": str(roles["template"][0]) if roles["template"] else None,
        "starting_deck_path": str(roles["starting_deck"][0]) if roles["starting_deck"] else None,
        "papers": papers,
        "starting_deck": starting,
        "figures": [{"path": str(f), "name": f.name, "sha256": sha256_file(f)} for f in roles["figure"]],
        "gaps": [],
    }
    if not index["template_path"]:
        index["gaps"].append("no target template file found under input")
    if not papers and not starting:
        index["gaps"].append("no readable paper or starting deck found under input")
    for p in papers:
        if p.get("gaps"):
            index["gaps"].extend(["%s: %s" % (p["name"], g) for g in p["gaps"]])
    if starting and starting.get("gaps"):
        index["gaps"].extend(["starting deck: %s" % g for g in starting["gaps"]])
    save_json(work_dir / "materials_index.json", index)
    # Plain source text with locator headers for evidence checking
    lines = []
    for p in papers:
        lines.append("=== SOURCE %s ===" % p["name"])
        for pg in p.get("pages", []):
            lines.append("--- %s page %d ---" % (p["name"], pg["page"]))
            lines.append(pg["text"])
        for sec in p.get("sections", []):
            lines.append("--- %s %s ---" % (p["name"], sec["locator"]))
            lines.append(sec["text"])
    if starting:
        lines.append("=== STARTING DECK %s ===" % Path(starting["path"]).name)
        for s in starting.get("slides", []):
            lines.append("--- slide %d ---" % s["slide_no"])
            for sh in s["shapes"]:
                if sh.get("text"):
                    lines.append(sh["text"])
                if sh.get("table"):
                    for row in sh["table"]:
                        lines.append(" | ".join(row))
    save_text(work_dir / "source_text.txt", "\n".join(lines))
    return index


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--input", default="/input")
    ap.add_argument("--case", default="/input/case.json")
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--max-pages", type=int, default=0)
    args = ap.parse_args()
    case = load_json(args.case, {}) or {}
    idx = build_index(Path(args.input), case, Path(args.work), args.max_pages)
    print(json.dumps({
        "template": idx["template_path"], "starting_deck": idx["starting_deck_path"],
        "papers": len(idx["papers"]), "figures": len(idx["figures"]),
        "gaps": idx["gaps"],
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
