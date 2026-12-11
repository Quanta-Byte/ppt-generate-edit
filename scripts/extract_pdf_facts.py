#!/usr/bin/env python3
"""Stage 1 — parse PDF(s) into a verified fact base.

Extracts, page by page:
  * raw text and detected section headings,
  * figure and table captions (Figure/Fig/Table and 图/表 numbering),
  * numeric tokens with their surrounding context (for later cross-checking),
  * table cell data where a parser is available,
  * original figure crops into the assets directory (cite_original_crop).

The output ``source_facts.json`` is the single source of truth the composer
must draw every number, caption and asset reference from. It never invents
data: anything it cannot extract is recorded under ``uncertainty``.

Library preference: PyMuPDF (fitz/pymupdf) -> pdfplumber -> pypdf (+pdftotext).

Usage:
    python3 extract_pdf_facts.py --pdf paper.pdf --work-dir /app/work \
        [--assets-dir /app/work/assets]
"""
from __future__ import annotations

import argparse
import hashlib
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common  # noqa: E402

CAPTION_RE = re.compile(
    r"(?:(?:Fig(?:ure)?|Table|图|表)\s*\.?\s*)([0-9]+[A-Za-z]?(?:\s*[-–,]\s*[0-9]+[A-Za-z]?)*)",
    re.IGNORECASE,
)
FIGURE_KW = re.compile(r"^(fig|figure|图)", re.IGNORECASE)
TABLE_KW = re.compile(r"^(table|表)", re.IGNORECASE)
SECTION_RE = re.compile(
    r"^\s*(\d+(?:\.\d+){0,3})\s+(.{3,80})$",
)


def parse_args():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--pdf", action="append", required=True, help="PDF path (repeatable)")
    ap.add_argument("--work-dir", default="/app/work", help="output directory")
    ap.add_argument("--assets-dir", default=None, help="assets dir (default: work-dir/assets)")
    ap.add_argument("--max-pages", type=int, default=None, help="optional page cap for smoke tests")
    return ap.parse_args()


def sha256_file(path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _span_bbox(spans):
    """Union bbox of a list of dict spans with 'bbox'."""
    xs0, ys0, xs1, ys1 = [], [], [], []
    for s in spans:
        b = s.get("bbox")
        if not b or len(b) != 4:
            continue
        xs0.append(b[0]); ys0.append(b[1]); xs1.append(b[2]); ys1.append(b[3])
    if not xs0:
        return None
    return [min(xs0), min(ys0), max(xs1), max(ys1)]


def _parse_fitz(path, assets_dir, max_pages=None):
    """Full parse using PyMuPDF (text dict + tables + embedded images)."""
    try:
        import fitz
    except Exception:
        try:
            import pymupdf as fitz
        except Exception as exc:
            return None, f"fitz/pymupdf unavailable: {exc}"

    doc = fitz.open(path)
    pages = []
    tables = []
    figures = []
    numbers = []
    sections = []
    uncertainty = []
    n = len(doc)
    if max_pages:
        n = min(n, max_pages)

    for pno in range(n):
        page = doc[pno]
        pd = page.get_text("dict")
        page_text = page.get_text()
        blocks = pd.get("blocks", [])

        # ---- sections (first line-ish, numbered headings) ----
        for line in page_text.splitlines():
            m = SECTION_RE.match(line.strip())
            if m:
                sections.append({"number": m.group(1), "title": m.group(2).strip(),
                                 "page": pno + 1})

        # ---- numbers with context ----
        lines = page_text.splitlines()
        for li, line in enumerate(lines):
            for tok in common.extract_numbers(line):
                numbers.append({
                    "token": tok,
                    "normalised": common.normalise_number(tok),
                    "page": pno + 1,
                    "context": line.strip()[:240],
                })

        # ---- captions + figures ----
        for b in blocks:
            if b.get("type") != 0:  # text blocks only
                continue
            for line in b.get("lines", []):
                spans = line.get("spans", [])
                text = "".join(s.get("text", "") for s in spans).strip()
                m = CAPTION_RE.search(text)
                if not m:
                    continue
                cap = text
                cid = m.group(1)
                kind = "figure" if FIGURE_KW.match(text) else (
                    "table" if TABLE_KW.match(text) else "unknown")
                bbox = _span_bbox(spans)
                rec = {"id": f"{kind[:3].title()} {cid}", "page": pno + 1,
                       "caption": cap, "kind": kind, "bbox": bbox}
                if kind == "figure":
                    figures.append(rec)
                elif kind == "table":
                    tables.append({"id": f"Table {cid}", "page": pno + 1,
                                   "caption": cap, "bbox": bbox,
                                   "extraction": "caption-only"})
                else:
                    uncertainty.append({"topic": "caption", "detail": f"p{pno+1}: {cap}"})

        # ---- tables via fitz.find_tables ----
        try:
            for t in page.find_tables():
                data = t.extract() or []
                tables.append({
                    "id": None, "page": pno + 1, "caption": None,
                    "bbox": list(t.bbox) if getattr(t, "bbox", None) else None,
                    "rows": data, "extraction": "fitz",
                })
        except Exception as exc:
            uncertainty.append({"topic": "table", "detail": f"p{pno+1}: {exc}"})

        # ---- embedded images ----
        try:
            for xref in page.get_images(full=True):
                try:
                    xref_id = xref[0]
                    info = doc.extract_image(xref_id)
                    if info and info.get("image"):
                        ext = info.get("ext", "png")
                        fname = f"img_p{pno+1}_{xref_id}.{ext}"
                        (assets_dir / fname).write_bytes(info["image"])
                        figures.append({
                            "id": None, "page": pno + 1, "caption": None,
                            "asset": str(assets_dir / fname),
                            "strategy": "cite_original_crop",
                            "source": "embedded_image",
                        })
                except Exception:
                    pass
        except Exception as exc:
            uncertainty.append({"topic": "image", "detail": f"p{pno+1}: {exc}"})

        # ---- figure crop: region above a bottom caption ----
        for f in [x for x in figures if x.get("caption") and x.get("bbox") and x.get("kind") == "figure"]:
            x0, y0, x1, y1 = f["bbox"]
            pw = page.rect.width
            # assume caption sits below the figure
            top = max(0.0, y0 - page.rect.height * 0.55)
            clip = fitz.Rect(0, top, pw, y0)
            if clip.height < 20 or clip.width < 20:
                continue
            try:
                pix = page.get_pixmap(clip=clip, dpi=200)
                fname = f"fig_p{f['page']}_{f['id'].replace(' ', '').replace('.', '')}.png"
                pix.save(assets_dir / fname)
                f["asset"] = str(assets_dir / fname)
                f["strategy"] = "cite_original_crop"
            except Exception as exc:
                uncertainty.append({"topic": "crop", "detail": f"{f['id']}: {exc}"})

        pages.append({"page": pno + 1, "text": page_text, "chars": len(page_text)})

    doc.close()
    result = {
        "path": path, "pages": len(pages), "page_list": pages,
        "sections": sections, "tables": tables, "figures": figures,
        "numbers": numbers,
    }
    return result, uncertainty


def _parse_pdfplumber(path, max_pages=None):
    """Fallback parse using pdfplumber (text + tables + coordinates)."""
    try:
        import pdfplumber
    except Exception as exc:
        return None, f"pdfplumber unavailable: {exc}"

    pages, tables, figures, numbers, sections = [], [], [], [], []
    with pdfplumber.open(path) as pdf:
        n = len(pdf.pages)
        if max_pages:
            n = min(n, max_pages)
        for pno in range(n):
            page = pdf.pages[pno]
            text = page.extract_text() or ""
            for line in text.splitlines():
                m = SECTION_RE.match(line.strip())
                if m:
                    sections.append({"number": m.group(1), "title": m.group(2),
                                     "page": pno + 1})
                for tok in common.extract_numbers(line):
                    numbers.append({"token": tok,
                                    "normalised": common.normalise_number(tok),
                                    "page": pno + 1, "context": line.strip()[:240]})
                m2 = CAPTION_RE.search(line)
                if m2:
                    kind = "figure" if FIGURE_KW.match(line) else "table"
                    (figures if kind == "figure" else tables).append({
                        "id": f"{kind.title()} {m2.group(1)}", "page": pno + 1,
                        "caption": line.strip(), "kind": kind, "bbox": None})
            try:
                for t in page.extract_tables():
                    tables.append({"id": None, "page": pno + 1, "caption": None,
                                   "rows": t, "extraction": "pdfplumber"})
            except Exception:
                pass
            pages.append({"page": pno + 1, "text": text, "chars": len(text)})
    return {"path": path, "pages": len(pages), "page_list": pages,
            "sections": sections, "tables": tables, "figures": figures,
            "numbers": numbers}, []


def _parse_pypdf(path, max_pages=None):
    """Text-only fallback using pypdf or pdftotext."""
    pages = []
    text_by_page = {}
    try:
        import pypdf
        r = pypdf.PdfReader(path)
        n = len(r.pages)
        if max_pages:
            n = min(n, max_pages)
        for i in range(n):
            text_by_page[i + 1] = r.pages[i].extract_text() or ""
    except Exception:
        rc, out, _ = common.run(["pdftotext", "-layout", path, "-"], timeout=120)
        if rc == 0:
            for i, chunk in enumerate(out.split("\f"), start=1):
                text_by_page[i] = chunk
        else:
            return None, "no PDF text extractor available"
    sections, numbers, tables, figures = [], [], [], []
    for pno, text in text_by_page.items():
        for line in text.splitlines():
            m = SECTION_RE.match(line.strip())
            if m:
                sections.append({"number": m.group(1), "title": m.group(2), "page": pno})
            for tok in common.extract_numbers(line):
                numbers.append({"token": tok, "normalised": common.normalise_number(tok),
                                "page": pno, "context": line.strip()[:240]})
            m2 = CAPTION_RE.search(line)
            if m2:
                kind = "figure" if FIGURE_KW.match(line) else "table"
                (figures if kind == "figure" else tables).append({
                    "id": f"{kind.title()} {m2.group(1)}", "page": pno,
                    "caption": line.strip(), "kind": kind, "bbox": None})
        pages.append({"page": pno, "text": text, "chars": len(text)})
    return {"path": path, "pages": len(pages), "page_list": pages,
            "sections": sections, "tables": tables, "figures": figures,
            "numbers": numbers}, ["text-only extraction (no coordinates/tables)"]


def main():
    args = parse_args()
    work_dir = common.ensure_dir(args.work_dir)
    assets_dir = common.ensure_dir(args.assets_dir or (work_dir / "assets"))

    pdfs, tables, figures, numbers, sections = [], [], [], [], []
    uncertainty = []
    method = None

    for p in args.pdf:
        path = str(Path(p).resolve())
        try:
            if not Path(path).exists():
                uncertainty.append({"topic": "input", "detail": f"missing pdf: {path}"})
                continue
            if method is None:
                # try fitz first; cache the choice
                parsed, warn = _parse_fitz(path, assets_dir, args.max_pages)
                method = "fitz" if parsed is not None else None
            else:
                parsed, warn = (None, None)
                if method == "fitz":
                    parsed, warn = _parse_fitz(path, assets_dir, args.max_pages)
            if parsed is None:
                parsed, warn = _parse_pdfplumber(path, args.max_pages)
                method = "pdfplumber" if parsed is not None else None
            if parsed is None:
                parsed, warn = _parse_pypdf(path, args.max_pages)
                method = "pypdf" if parsed is not None else None
            if parsed is None:
                uncertainty.append({"topic": "pdf", "detail": f"cannot parse {path}: {warn}"})
                continue

            pdfs.append({
                "path": path, "pages": parsed["pages"],
                "sha256": sha256_file(path),
                "method": method,
            })
            tables.extend(parsed.get("tables", []))
            figures.extend(parsed.get("figures", []))
            numbers.extend(parsed.get("numbers", []))
            sections.extend(parsed.get("sections", []))
            for w in (warn or []):
                if isinstance(w, dict):
                    uncertainty.append(w)
                else:
                    uncertainty.append({"topic": "pdf", "detail": str(w)})
        except Exception as exc:
            uncertainty.append({"topic": "pdf", "detail": f"{path}: {exc}"})

    facts = {
        "pdfs": pdfs,
        "sections": sections,
        "tables": tables,
        "figures": figures,
        "numbers": numbers,
        "extraction_method": method or "none",
        "uncertainty": uncertainty,
    }
    out = work_dir / "source_facts.json"
    common.jdump(facts, out)
    print(json_dump_str({
        "ok": True,
        "source_facts": str(out),
        "assets_dir": str(assets_dir),
        "method": method,
        "counts": {
            "pdfs": len(pdfs), "sections": len(sections), "tables": len(tables),
            "figures": len(figures), "numbers": len(numbers),
            "uncertainty": len(uncertainty),
        },
    }))
    return 0


def json_dump_str(obj):
    import json as _json
    return _json.dumps(obj, ensure_ascii=False, default=str)


if __name__ == "__main__":
    sys.exit(main())
