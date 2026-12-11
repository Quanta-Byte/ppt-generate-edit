#!/usr/bin/env python3
"""Shared utilities for the academic-ppt-engine skill scripts.

All scripts in this directory import this module. It deliberately has no
external dependencies beyond the Python standard library, so that any script
can at least start, detect what is missing, and report a structured error.

Design rules followed across the skill:
  * Prefer real measured facts; never invent numbers.
  * Degrade gracefully when a library or binary is missing; record it in
    ``uncertainty`` instead of crashing the whole pipeline.
  * Non-zero exit code on failure, with a JSON error object on stdout when
    possible.
"""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

# --------------------------------------------------------------------------- #
# Logging
# --------------------------------------------------------------------------- #
def log(msg: str, level: str = "INFO") -> None:
    print(f"[{level}] {msg}", file=sys.stderr, flush=True)


def die(msg: str, code: int = 2) -> "NoReturn":  # noqa: F821
    """Print a JSON error object and exit non-zero."""
    print(json.dumps({"ok": False, "error": msg}, ensure_ascii=False))
    sys.exit(code)


# --------------------------------------------------------------------------- #
# JSON IO (atomic writes)
# --------------------------------------------------------------------------- #
def jload(path, default=None):
    """Load JSON from ``path``; return ``default`` when missing/unparseable."""
    if not path:
        return default
    p = Path(path)
    if not p.exists():
        return default
    try:
        with p.open("r", encoding="utf-8") as fh:
            return json.load(fh)
    except (json.JSONDecodeError, OSError) as exc:
        log(f"cannot parse {p}: {exc}", "WARN")
        return default


def jdump(obj, path) -> None:
    """Atomically write JSON (UTF-8, 2-space indent, trailing newline)."""
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=str(p.parent), prefix=".tmp-", suffix=".json")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            json.dump(obj, fh, ensure_ascii=False, indent=2)
            fh.write("\n")
        os.replace(tmp, p)
    except BaseException:
        try:
            os.unlink(tmp)
        except OSError:
            pass
        raise


# --------------------------------------------------------------------------- #
# Dependency detection
# --------------------------------------------------------------------------- #
def pkg_available(import_name: str) -> bool:
    try:
        __import__(import_name)
        return True
    except Exception:
        return False


def which(binary: str):
    return shutil.which(binary)


def pdf_lib():
    """Return the best available PDF text/render library.

    Order: fitz/pymupdf (text + coordinates + rendering) -> pdfplumber (text +
    tables + coordinates) -> pypdf (text only).
    """
    for name in ("fitz", "pymupdf"):
        try:
            return __import__(name)
        except Exception:
            continue
    try:
        import pdfplumber  # noqa: F401
        return pdfplumber
    except Exception:
        pass
    try:
        import pypdf  # noqa: F401
        return pypdf
    except Exception:
        pass
    return None


def pdf_lib_name() -> str:
    lib = pdf_lib()
    if lib is None:
        return "none"
    mod = lib.__name__
    if mod in ("fitz", "pymupdf"):
        return "fitz"
    if mod == "pdfplumber":
        return "pdfplumber"
    if mod == "pypdf":
        return "pypdf"
    return mod


def env_report() -> dict:
    """Summarise the runtime environment for provenance records."""
    import platform
    return {
        "python": platform.python_version(),
        "platform": platform.platform(),
        "pptx": bool(pkg_available("pptx")),
        "pdf_lib": pdf_lib_name(),
        "matplotlib": bool(pkg_available("matplotlib")),
        "PIL": bool(pkg_available("PIL")),
        "soffice": bool(which("soffice") or which("libreoffice")),
        "pdftoppm": bool(which("pdftoppm")),
        "pdftotext": bool(which("pdftotext")),
        "fc_list": bool(which("fc-list")),
    }


# --------------------------------------------------------------------------- #
# Shell helpers
# --------------------------------------------------------------------------- #
def run(cmd, cwd=None, timeout=240, check=False):
    """Run a command list; return (returncode, stdout, stderr)."""
    try:
        proc = subprocess.run(
            cmd, cwd=cwd, timeout=timeout,
            stdout=subprocess.PIPE, stderr=subprocess.PIPE,
        )
        out = proc.stdout.decode("utf-8", "replace")
        err = proc.stderr.decode("utf-8", "replace")
        if check and proc.returncode != 0:
            log(f"command failed rc={proc.returncode}: {' '.join(cmd)}\n{err}", "WARN")
        return proc.returncode, out, err
    except FileNotFoundError:
        return 127, "", f"binary not found: {cmd[0] if cmd else ''}"
    except subprocess.TimeoutExpired:
        return 124, "", "command timed out"


# --------------------------------------------------------------------------- #
# Text / number helpers
# --------------------------------------------------------------------------- #
NUMBER_RE = re.compile(
    r"(?<![\w.])[-+]?\d{1,3}(?:,\d{3})*(?:\.\d+)?(?:[eE][-+]?\d+)?%?"
)


def extract_numbers(text: str):
    """Return the numeric tokens found in ``text`` (normalised strings)."""
    if not text:
        return []
    out = []
    for m in NUMBER_RE.finditer(text):
        tok = m.group(0).replace(",", "")
        out.append(tok)
    return out


def normalise_number(tok: str) -> str:
    """Normalise a numeric token for cross-comparison (strip trailing '%')."""
    t = tok.strip().rstrip("%")
    try:
        f = float(t)
        return repr(f)
    except ValueError:
        return t


def estimate_overflow(text, box_width_emu, box_height_emu, font_pt=18,
                      chars_per_line=None, line_height_pt=None):
    """Rough overflow estimate for a text block.

    Returns dict with ``estimated_lines``, ``available_lines``, ``overflow``.
    This is a heuristic (no font metrics), used to trigger a shrink warning,
    not to certify exact rendering.
    """
    if not text:
        return {"estimated_lines": 0, "available_lines": 0, "overflow": False}
    # 914400 EMU per inch; approx chars per line = width_in * (rough 1 char /
    # (font_pt * 0.6)). Conservative constant tuned for mixed CJK+Latin text.
    width_in = box_width_emu / 914400.0 if box_width_emu else 0
    height_in = box_height_emu / 914400.0 if box_height_emu else 0
    if width_in <= 0 or height_in <= 0:
        return {"estimated_lines": 0, "available_lines": 0, "overflow": False}
    cpl = chars_per_line or max(1, int(width_in * 96 / (font_pt * 0.62)))
    lh = line_height_pt or (font_pt * 1.35)
    line_h_in = lh / 72.0
    lines_needed = 0
    for para in text.split("\n"):
        lines_needed += max(1, -(-len(para) // cpl))  # ceil division
    avail = max(1, int(height_in / line_h_in))
    return {
        "estimated_lines": lines_needed,
        "available_lines": avail,
        "chars_per_line": cpl,
        "overflow": lines_needed > avail,
    }


def list_fonts() -> set:
    """Set of installed font family names from fc-list (empty if unavailable)."""
    fonts = set()
    rc, out, _ = run(["fc-list", "--format", "%{family}\n"], timeout=60)
    if rc == 0:
        for line in out.splitlines():
            line = line.strip()
            if line:
                # fc-list may emit comma-separated aliases
                for part in line.split(","):
                    part = part.strip()
                    if part:
                        fonts.add(part)
    return fonts


# --------------------------------------------------------------------------- #
# Path safety
# --------------------------------------------------------------------------- #
def ensure_dir(path) -> Path:
    p = Path(path)
    p.mkdir(parents=True, exist_ok=True)
    return p
