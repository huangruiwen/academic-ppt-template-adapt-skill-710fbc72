#!/usr/bin/env python3
"""Shared helpers for the academic PPT template adaptation skill (stdlib only)."""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import unicodedata
from datetime import datetime, timezone
from pathlib import Path

EMU_PER_INCH = 914400
EMU_PER_PT = 12700
TEXT_EXT = {".txt", ".md", ".markdown", ".rst", ".tex", ".csv", ".json", ".yaml", ".yml"}
DOC_EXT = {".docx", ".doc"}
PDF_EXT = {".pdf"}
PRES_EXT = {".pptx", ".potx", ".pptm", ".potm"}
IMG_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".svg", ".tif", ".tiff"}
CAPTION_RE = re.compile(
    r"((?:Figure|Fig\.|Table|Tab\.|Equation|Eq\.|Algorithm|图|表|式|算法)\s*[A-Za-z0-9]+(?:\.[A-Za-z0-9]+)*)",
    re.IGNORECASE,
)
NUM_RE = re.compile(r"(?<![A-Za-z0-9])\d+(?:[.,]\d+)?%?")


def now_iso() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def sha256_file(path: str | Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def load_json(path: str | Path, default=None):
    if path is None:
        return default
    try:
        with open(path, "r", encoding="utf-8-sig") as f:
            return json.load(f)
    except (OSError, ValueError):
        return default


def save_json(path: str | Path, obj, indent: int = 2) -> None:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(p.suffix + ".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=indent, default=str)
        f.write("\n")
    os.replace(tmp, p)


def save_text(path: str | Path, text: str) -> None:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(text, encoding="utf-8")


def emu_to_in(value) -> float:
    try:
        return round(float(value) / EMU_PER_INCH, 3)
    except (TypeError, ValueError):
        return 0.0


def in_to_emu(value: float) -> int:
    return int(round(float(value) * EMU_PER_INCH))


def slug(text: str, max_len: int = 60) -> str:
    s = re.sub(r"[^\w\u4e00-\u9fff-]+", "_", str(text or "item")).strip("_")
    return (s or "item")[:max_len]


def norm_text(s: str) -> str:
    return "".join((s or "").split()).lower()


def char_width_units(ch: str) -> float:
    if unicodedata.east_asian_width(ch) in ("F", "W"):
        return 2.0
    if ch.isupper():
        return 1.06
    return 1.0


def line_units(text: str) -> float:
    return sum(char_width_units(c) for c in (text or ""))


def capacity_units(width_pt: float, font_pt: float) -> float:
    """Conservative width model for CJK + Latin academic slides."""
    w = max(20.0, float(width_pt) - 14.0)
    return max(8.0, w / max(6.0, float(font_pt)) * 1.72)


def estimate_lines(text: str, width_pt: float, font_pt: float) -> int:
    cap = capacity_units(width_pt, font_pt)
    total = 0
    for para in str(text or "").splitlines():
        total += max(1, int((line_units(para) + cap - 1e-6) // cap))
    return total


def hex_to_rgb(value: str):
    if not value:
        return None
    v = str(value).lstrip("#").strip()
    if len(v) == 3:
        v = "".join(c * 2 for c in v)
    if not re.fullmatch(r"[0-9a-fA-F]{6}", v):
        return None
    return tuple(int(v[i:i + 2], 16) for i in (0, 2, 4))


def luminance(rgb) -> float:
    def f(c):
        x = c / 255.0
        return x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4
    return 0.2126 * f(rgb[0]) + 0.7152 * f(rgb[1]) + 0.0722 * f(rgb[2])


def contrast_ratio(c1: str, c2: str) -> float | None:
    a, b = hex_to_rgb(c1), hex_to_rgb(c2)
    if a is None or b is None:
        return None
    l1, l2 = sorted((luminance(a), luminance(b)), reverse=True)
    return round((l1 + 0.05) / (l2 + 0.05), 2)


def find_tool(name: str, env_var: str | None = None) -> str | None:
    if env_var and os.environ.get(env_var):
        candidate = os.environ[env_var]
        if os.path.isfile(candidate):
            return candidate
    return shutil.which(name)


def run_cmd(cmd: list[str], timeout: int = 120):
    try:
        return subprocess.run(cmd, capture_output=True, timeout=timeout, check=False)
    except (OSError, subprocess.TimeoutExpired) as e:
        return type("R", (), {"returncode": 127, "stdout": b"", "stderr": str(e).encode()})()


def numeric_tokens(text: str) -> list[str]:
    return [m.group(0) for m in NUM_RE.finditer(str(text or ""))]


def caption_tokens(text: str) -> list[str]:
    return [m.group(1) for m in CAPTION_RE.finditer(str(text or ""))]


def safe_rel(path: str | Path, root: str | Path) -> str:
    try:
        return str(Path(path).resolve().relative_to(Path(root).resolve())).replace("\\", "/")
    except ValueError:
        return str(path).replace("\\", "/")
