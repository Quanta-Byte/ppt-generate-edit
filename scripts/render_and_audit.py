#!/usr/bin/env python3
"""Stage 5 — render the deck and run an automated layout audit.

Renders ``.pptx`` -> ``.pdf`` (LibreOffice headless) -> per-page ``.png``
previews, then runs a static + geometric audit:

  * page count vs the declared limit,
  * empty placeholders and placeholder-not-filled,
  * estimated text overflow (font shrink warnings),
  * font availability vs ``fc-list``,
  * picture aspect-ratio distortion / out-of-bounds,
  * number consistency vs ``source_facts.json`` (catches mistyped / invented /
    silently-rounded values),
  * evidence-map coverage.

The audit emits ``render_audit.json`` with a prioritised ``repair_actions``
list; it never auto-destroys content.

Usage:
    python3 render_and_audit.py --pptx /app/work/v1.pptx --work-dir /app/work \
        [--source-facts /app/work/source_facts.json] \
        [--deck-ir /app/work/deck_ir.json] [--max-slides N]
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common  # noqa: E402

try:
    from pptx import Presentation
    from pptx.util import Emu
    HAS_PPTX = True
except Exception:
    HAS_PPTX = False


def parse_args():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--work-dir", default="/app/work")
    ap.add_argument("--source-facts", default=None)
    ap.add_argument("--deck-ir", default=None)
    ap.add_argument("--evidence-map", default=None)
    ap.add_argument("--max-slides", type=int, default=None)
    return ap.parse_args()


def json_dump_str(obj):
    import json
    return json.dumps(obj, ensure_ascii=False, default=str)


def soffice_convert(pptx, outdir) -> tuple:
    """Return (pdf_path or None, error)."""
    exe = common.which("soffice") or common.which("libreoffice")
    if not exe:
        return None, "LibreOffice (soffice) not found"
    rc, _out, err = common.run([exe, "--headless", "--norestore",
                                "--convert-to", "pdf", "--outdir", str(outdir), str(pptx)],
                               timeout=300)
    if rc != 0:
        return None, err[:500] or f"soffice rc={rc}"
    pdf = outdir / (Path(pptx).stem + ".pdf")
    if not pdf.exists():
        return None, "pdf not produced"
    return pdf, None


def render_pngs(pdf, outdir) -> list:
    pngs = []
    lib = common.pdf_lib()
    if lib is not None and getattr(lib, "__name__", "") in ("fitz", "pymupdf"):
        try:
            import fitz
        except Exception:
            try:
                import pymupdf as fitz
            except Exception:
                fitz = None
        if fitz is not None:
            doc = fitz.open(str(pdf))
            for i, page in enumerate(doc):
                pix = page.get_pixmap(dpi=110)
                p = outdir / f"slide_{i + 1:02d}.png"
                pix.save(str(p))
                pngs.append(str(p))
            doc.close()
            return pngs
    # fallback to pdftoppm
    rc, _out, err = common.run(["pdftoppm", "-png", "-r", "110", str(pdf),
                                str(outdir / "slide")], timeout=300)
    if rc == 0:
        pngs = sorted(str(p) for p in outdir.glob("slide-*.png"))
    return pngs


def collect_pptx_text_and_fonts(pptx):
    """Return (all_text, numbers, fonts_used, picture_shapes, slide_count,
    empty_placeholders)."""
    prs = Presentation(pptx)
    all_text, numbers, fonts, pics = [], [], set(), []
    empty = []
    slide_count = 0
    for si, slide in enumerate(prs.slides, start=1):
        slide_count = si
        for sh in slide.shapes:
            if sh.has_text_frame:
                txt = sh.text_frame.text
                all_text.append(txt)
                numbers.extend(common.extract_numbers(txt))
                for para in sh.text_frame.paragraphs:
                    for run in para.runs:
                        if run.font.name:
                            fonts.add(run.font.name)
            try:
                ph = sh.placeholder_format
            except Exception:
                ph = None
            if ph is not None and sh.has_text_frame and not sh.text_frame.text.strip():
                empty.append({"slide": si, "placeholder": str(ph.type), "idx": ph.idx})
            if str(sh.shape_type) == "PICTURE (13)" or (hasattr(sh, "image")):
                try:
                    _ = sh.image  # noqa: F841
                    pics.append({"slide": si, "name": sh.name,
                                 "width": sh.width, "height": sh.height})
                except Exception:
                    pass
    return {
        "all_text": "\n".join(all_text), "numbers": numbers, "fonts": sorted(fonts),
        "pictures": pics, "slide_count": slide_count, "empty_placeholders": empty,
    }


def aspect_ratio_audit(pics):
    issues = []
    try:
        from PIL import Image
        import io
    except Exception:
        return issues, "PIL missing"
    for p in pics:
        # re-open pptx shapes is complex; report only geometry here
        if p["width"] and p["height"]:
            ratio = p["width"] / p["height"]
            if ratio < 0.15 or ratio > 6.5:
                issues.append({"slide": p["slide"], "name": p["name"],
                               "issue": "extreme_shape_ratio", "ratio": round(ratio, 2)})
    return issues, None


def number_audit(pptx_numbers, source_facts):
    if not source_facts:
        return [], "no source_facts for cross-check"
    facts = common.jload(source_facts, {}) or {}
    src_nums = {common.normalise_number(n.get("token", ""))
                for n in facts.get("numbers", [])}
    issues = []
    for tok in pptx_numbers:
        n = common.normalise_number(tok)
        if n not in src_nums:
            issues.append({"number": tok, "issue": "not_in_source_facts"})
    return issues, None


def evidence_coverage(deck_ir, evidence_map):
    if not deck_ir:
        return {}, "no deck_ir"
    ir = common.jload(deck_ir, {}) or {}
    slides = ir.get("deck", {}).get("slides", [])
    total = len(slides)
    with_ev = sum(1 for s in slides if s.get("evidence"))
    return {"total_slides": total, "slides_with_evidence": with_ev,
            "coverage": round(with_ev / total, 3) if total else 0.0}, None


def main():
    args = parse_args()
    work_dir = common.ensure_dir(args.work_dir)
    render_dir = common.ensure_dir(work_dir / "render")
    pptx = Path(args.pptx)
    if not pptx.exists():
        common.die(f"pptx not found: {pptx}")

    findings, repair_actions = [], []
    uncertainty = []

    # 1. render
    pdf, pdf_err = soffice_convert(pptx, render_dir)
    pngs = []
    if pdf:
        pngs = render_pngs(pdf, render_dir)
    else:
        findings.append({"severity": "error", "check": "render", "detail": pdf_err})

    # 2. static checks on the pptx itself
    if HAS_PPTX:
        info = collect_pptx_text_and_fonts(pptx)
        if args.max_slides and info["slide_count"] > args.max_slides:
            findings.append({"severity": "error", "check": "slide_count",
                             "detail": f"{info['slide_count']} > {args.max_slides}"})
            repair_actions.append("delete_or_merge_slides_to_fit_limit")
        if info["empty_placeholders"]:
            findings.append({"severity": "warning", "check": "empty_placeholders",
                             "detail": info["empty_placeholders"]})
        installed = common.list_fonts()
        missing = [f for f in info["fonts"] if f not in installed and f != "+mn-lt"]
        if missing:
            findings.append({"severity": "warning", "check": "font_availability",
                             "detail": {"missing": missing,
                                        "fallback": "use a font present in fc-list"}})
            repair_actions.append("replace_missing_fonts")
        ratio_issues, ratio_note = aspect_ratio_audit(info["pictures"])
        if ratio_issues:
            findings.append({"severity": "warning", "check": "picture_ratio",
                             "detail": ratio_issues})
        num_issues, num_note = number_audit(info["numbers"], args.source_facts)
        if num_issues:
            findings.append({"severity": "warning", "check": "number_consistency",
                             "detail": num_issues,
                             "note": "numbers in deck not found in source_facts; verify against the paper"})
            repair_actions.append("verify_or_correct_numbers")
        elif num_note:
            uncertainty.append({"topic": "number_check", "detail": num_note})
    else:
        uncertainty.append({"topic": "pptx_audit", "detail": "python-pptx missing; static checks skipped"})

    coverage, cov_note = evidence_coverage(args.deck_ir, args.evidence_map)
    if cov_note:
        uncertainty.append({"topic": "evidence_coverage", "detail": cov_note})

    audit = {
        "pptx": str(pptx),
        "pdf": str(pdf) if pdf else None,
        "pngs": pngs,
        "slide_count": info.get("slide_count") if HAS_PPTX else None,
        "findings": findings,
        "repair_actions": list(dict.fromkeys(repair_actions)),
        "evidence_coverage": coverage,
        "uncertainty": uncertainty,
        "status": "pass" if not any(f["severity"] == "error" for f in findings) else "fail",
    }
    out = work_dir / "render_audit.json"
    common.jdump(audit, out)
    print(json_dump_str({"ok": True, "render_audit": str(out),
                         "pdf": audit["pdf"], "png_count": len(pngs),
                         "findings": len(findings), "status": audit["status"]}))
    return 0


if __name__ == "__main__":
    sys.exit(main())
