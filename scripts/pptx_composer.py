#!/usr/bin/env python3
"""Stage 4 — compose a template-faithful deck, or surgically edit one.

Two modes:

  * ``generate`` — build slides from ``deck_ir.json`` onto the template's
    layouts/placeholders. It reuses the template master, theme, fonts and
    footers; it never rebuilds the master. Overflowing text triggers a
    conservative font-size reduction (and an audit note), never a layout
    rebuild.
  * ``edit`` — apply declarative per-slide patches from ``deck_ir.json``
    (``edits`` list) to a starting deck: modify a slide's title/body/notes,
    add/delete/reorder slides, insert a picture. It snapshots the input deck
    to ``v0_baseline.pptx`` before touching anything, and records every change
    with a reason.

Usage:
    python3 pptx_composer.py generate --template t.pptx --deck-ir deck_ir.json \
        --out /app/work/v1.pptx
    python3 pptx_composer.py edit --template start.pptx --deck-ir deck_ir.json \
        --out /app/work/v1.pptx [--snapshot-dir /app/work/versions]
"""
from __future__ import annotations

import argparse
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common  # noqa: E402

try:
    from pptx import Presentation
    from pptx.util import Inches, Emu, Pt
    from pptx.enum.text import PP_ALIGN
    HAS_PPTX = True
except Exception as _e:
    HAS_PPTX = False
    PPTX_ERR = str(_e)


def parse_args():
    ap = argparse.ArgumentParser(description=__doc__)
    sub = ap.add_subparsers(dest="mode", required=True)
    for m in ("generate", "edit"):
        p = sub.add_parser(m)
        p.add_argument("--template", required=True, help="input pptx (template or starting deck)")
        p.add_argument("--deck-ir", required=True, help="deck_ir.json path")
        p.add_argument("--out", required=True, help="output pptx path")
        p.add_argument("--snapshot-dir", default=None,
                       help="directory to save v0_baseline.pptx before editing")
    return ap.parse_args()


def json_dump_str(obj):
    import json
    return json.dumps(obj, ensure_ascii=False, default=str)


# --------------------------------------------------------------------------- #
# Layout / placeholder helpers
# --------------------------------------------------------------------------- #
ROLE_LAYOUT_HINTS = {
    "title": ["title slide", "title"],
    "section": ["section header", "section"],
    "two_column": ["two content", "comparison"],
    "picture": ["picture with caption"],
    "content": ["title and content", "content"],
    "blank": ["blank"],
}


def pick_layout(prs, spec):
    layouts = prs.slide_layouts
    idx = spec.get("layout_index")
    if isinstance(idx, int) and 0 <= idx < len(layouts):
        return layouts[idx]
    name = spec.get("layout")
    if name:
        nl = name.lower()
        for lay in layouts:
            if nl in lay.name.lower():
                return lay
    role = (spec.get("role") or "content").lower()
    for key in ROLE_LAYOUT_HINTS.get(role, []):
        for lay in layouts:
            if key in lay.name.lower():
                return lay
    # sensible defaults
    if role in ("title",):
        return layouts[0] if layouts else None
    return layouts[1] if len(layouts) > 1 else (layouts[0] if layouts else None)


def _type_token(t):
    s = str(t)
    return s.split("(")[0].strip() if "(" in s else s


def _type_category(t):
    """Normalise a placeholder type to a small canonical set.

    The default template uses CENTER_TITLE/SUBTITLE on the title slide and
    OBJECT (7) for the body of a 'Title and Content' slide, so a raw equality
    match against TITLE/BODY fails. This collapses synonyms."""
    s = _type_token(t).upper()
    if s in ("TITLE", "CENTER_TITLE", "TITLE_ONLY"):
        return "TITLE"
    if s in ("BODY", "OBJECT", "CONTENT", "BODY_TEXT"):
        return "BODY"
    if s in ("SUBTITLE",):
        return "SUBTITLE"
    if s in ("PICTURE", "CLIPART", "MEDIA"):
        return "PICTURE"
    return s


def find_placeholder(slide, want):
    """Find a placeholder by idx / type name / name.

    ``want`` is a dict with optional keys: idx, type (e.g. TITLE, BODY),
    name. Returns the first matching placeholder or None.
    """
    want_cat = _type_category(want.get("type")) if want.get("type") else None
    # 1) exact idx
    for ph in slide.placeholders:
        pf = ph.placeholder_format
        if want.get("idx") is not None and pf.idx == int(want["idx"]):
            return ph
    # 2) canonical type category
    if want_cat:
        for ph in slide.placeholders:
            if _type_category(ph.placeholder_format.type) == want_cat:
                return ph
    # 3) name substring
    for ph in slide.placeholders:
        if want.get("name") and want["name"].lower() in ph.name.lower():
            return ph
    return None


def set_placeholder_text(ph, text, fit=None):
    """Set placeholder text with optional overflow-driven font shrink."""
    tf = ph.text_frame
    tf.word_wrap = True
    tf.text = text
    if fit:
        r = common.estimate_overflow(text, ph.width, ph.height,
                                     font_pt=fit.get("base_pt", 18))
        if r.get("overflow"):
            try:
                new_pt = max(fit.get("min_pt", 12), fit.get("base_pt", 18) - 4)
                for para in tf.paragraphs:
                    for run in para.runs:
                        run.font.size = Pt(new_pt)
                fit["_shrank_to"] = new_pt
                fit["_overflow_estimated"] = True
            except Exception:
                pass
    return tf


def set_body_points(ph, points, fit=None):
    """Write bullet points into a body placeholder (first line + bullets)."""
    tf = ph.text_frame
    tf.word_wrap = True
    if not points:
        tf.text = ""
        return tf
    for i, ptxt in enumerate(points):
        if i == 0:
            para = tf.paragraphs[0]
            para.text = ptxt
        else:
            para = tf.add_paragraph()
            para.text = ptxt
        para.level = 0
    if fit:
        joined = "\n".join(points)
        r = common.estimate_overflow(joined, ph.width, ph.height,
                                     font_pt=fit.get("base_pt", 18))
        if r.get("overflow"):
            try:
                new_pt = max(fit.get("min_pt", 12), fit.get("base_pt", 18) - 4)
                for para in tf.paragraphs:
                    for run in para.runs:
                        run.font.size = Pt(new_pt)
                fit["_shrank_to"] = new_pt
                fit["_overflow_estimated"] = True
            except Exception:
                pass
    return tf


def set_notes(slide, text):
    if not text:
        return
    try:
        slide.notes_slide.notes_text_frame.text = text
    except Exception:
        pass


def add_picture(slide, path, spec, pw, ph):
    """Insert a picture into a picture placeholder if present, else at a
    computed position."""
    if not path or not Path(path).exists():
        return False
    # prefer a picture/content placeholder
    for p in slide.placeholders:
        t = _type_token(p.placeholder_format.type)
        if t in ("PICTURE", "CONTENT", "OBJECT", "MEDIA"):
            try:
                p.insert_picture(str(path))
                return True
            except Exception:
                continue
    pos = spec.get("position") or {}
    left = Emu(int(pos.get("left", Inches(0.5))))
    top = Emu(int(pos.get("top", Inches(1.6))))
    width = Emu(int(pos.get("width", pw - Inches(1.0))))
    height = Emu(int(pos.get("height", ph - Inches(2.2))))
    try:
        slide.shapes.add_picture(str(path), left, top, width=width, height=height)
        return True
    except Exception:
        return False


# --------------------------------------------------------------------------- #
# generate mode
# --------------------------------------------------------------------------- #
def compose_generate(template, deck_ir, out):
    prs = Presentation(template)
    slide_w, slide_h = prs.slide_width, prs.slide_height
    audit = []
    deck = deck_ir.get("deck", {})
    slides = deck.get("slides", [])

    for spec in slides:
        layout = pick_layout(prs, spec)
        slide = prs.slides.add_slide(layout)

        # fill slots
        for slot in spec.get("slots", []):
            target = slot.get("target") or {}
            ph = find_placeholder(slide, {
                "idx": slot.get("idx"),
                "type": target.get("type") or slot.get("type"),
                "name": target.get("name") or slot.get("name"),
            })
            if ph is None:
                audit.append({"slide": spec.get("index"), "issue": "placeholder_not_found",
                              "detail": slot})
                continue
            fit = slot.get("fit") or {}
            if slot.get("points") is not None:
                set_body_points(ph, slot["points"], fit)
            elif slot.get("text") is not None:
                set_placeholder_text(ph, slot["text"], fit)
            if fit.get("_overflow_estimated"):
                audit.append({"slide": spec.get("index"), "issue": "possible_overflow",
                              "detail": slot.get("target"), "shrank_to": fit.get("_shrank_to")})

        # pictures
        for fig in spec.get("figures", []):
            asset = fig.get("asset")
            if asset:
                ok = add_picture(slide, asset, fig, slide_w, slide_h)
                if not ok:
                    audit.append({"slide": spec.get("index"), "issue": "picture_failed",
                                  "detail": fig.get("caption") or asset})

        # notes
        notes = spec.get("notes") or ""
        set_notes(slide, notes)

    prs.save(out)
    return audit


# --------------------------------------------------------------------------- #
# edit mode (declarative per-slide patches)
# --------------------------------------------------------------------------- #
def _slide_id_map(prs):
    from pptx.oxml.ns import qn
    sldIdLst = prs.slides._sldIdLst
    mapping = {}
    for i, sldId in enumerate(sldIdLst):
        rId = sldId.get(qn("r:id"))
        mapping[i] = rId
    return sldIdLst, mapping


def _apply_modify(slide, change, audit):
    target = change.get("target")
    if target == "notes":
        set_notes(slide, change.get("text") or change.get("notes"))
        audit.append({"op": "modify", "target": "notes", "reason": change.get("reason")})
        return
    ph = find_placeholder(slide, {
        "idx": change.get("idx"),
        "type": change.get("type"),
        "name": change.get("name") or target,
    })
    if ph is None:
        audit.append({"op": "modify", "target": target, "issue": "placeholder_not_found"})
        return
    fit = change.get("fit") or {}
    if change.get("points") is not None:
        set_body_points(ph, change["points"], fit)
    else:
        set_placeholder_text(ph, change.get("text", ""), fit)
    audit.append({"op": "modify", "target": target or change.get("name"),
                  "reason": change.get("reason"),
                  "overflow": fit.get("_overflow_estimated", False)})


def compose_edit(template, deck_ir, out, snapshot_dir=None):
    change_records = []
    if snapshot_dir:
        sd = common.ensure_dir(snapshot_dir)
        v0 = sd / "v0_baseline.pptx"
        shutil.copy2(template, v0)
        change_records.append({"op": "snapshot", "path": str(v0)})

    prs = Presentation(template)
    edits = deck_ir.get("edits", [])
    slides_list = list(prs.slides)

    for edit in edits:
        op = edit.get("op")
        rec = {"op": op, "reason": edit.get("reason")}
        if op == "modify_slide":
            idx = int(edit.get("slide_index", 0))
            if 0 <= idx < len(slides_list):
                for change in edit.get("changes", []):
                    _apply_modify(slides_list[idx], change, rec.setdefault("changes", []))
            else:
                rec["issue"] = f"slide_index {idx} out of range"
            change_records.append(rec)
        elif op == "add_slide":
            layout = pick_layout(prs, edit.get("slide") or edit)
            slide = prs.slides.add_slide(layout)
            for slot in edit.get("slots", []):
                ph = find_placeholder(slide, {"type": slot.get("type"),
                                              "name": slot.get("name"),
                                              "idx": slot.get("idx")})
                if ph is not None:
                    set_placeholder_text(ph, slot.get("text", ""))
            set_notes(slide, edit.get("notes", ""))
            change_records.append(rec)
        elif op == "delete_slide":
            idx = int(edit.get("slide_index", 0))
            if 0 <= idx < len(slides_list):
                from pptx.oxml.ns import qn
                sldIdLst = prs.slides._sldIdLst
                sldId = list(sldIdLst)[idx]
                prs.part.drop_rel(sldId.get(qn("r:id")))
                sldIdLst.remove(sldId)
                rec["removed"] = idx
            else:
                rec["issue"] = f"slide_index {idx} out of range"
            change_records.append(rec)
        elif op == "move_slide":
            from_idx = int(edit.get("from", edit.get("slide_index", 0)))
            to_idx = int(edit.get("to", 0))
            sldIdLst = prs.slides._sldIdLst
            ids = list(sldIdLst)
            if 0 <= from_idx < len(ids):
                el = ids.pop(from_idx)
                ids.insert(max(0, min(to_idx, len(ids))), el)
                for x in ids:
                    sldIdLst.remove(x)
                for x in ids:
                    sldIdLst.append(x)
                rec["from"], rec["to"] = from_idx, to_idx
            else:
                rec["issue"] = f"from {from_idx} out of range"
            change_records.append(rec)
        elif op == "insert_picture":
            idx = int(edit.get("slide_index", 0))
            if 0 <= idx < len(slides_list):
                ok = add_picture(slides_list[idx], edit.get("asset"),
                                 edit, prs.slide_width, prs.slide_height)
                rec["inserted"] = ok
            else:
                rec["issue"] = f"slide_index {idx} out of range"
            change_records.append(rec)
        else:
            rec["issue"] = f"unknown op {op}"
            change_records.append(rec)

    prs.save(out)
    return change_records


def main():
    if not HAS_PPTX:
        common.die(f"python-pptx is required: {PPTX_ERR}")
    args = parse_args()
    deck_ir = common.jload(args.deck_ir, {}) or {}
    if args.mode == "generate":
        audit = compose_generate(args.template, deck_ir, args.out)
        print(json_dump_str({"ok": True, "mode": "generate", "out": args.out,
                             "audit": audit}))
    elif args.mode == "edit":
        records = compose_edit(args.template, deck_ir, args.out, args.snapshot_dir)
        print(json_dump_str({"ok": True, "mode": "edit", "out": args.out,
                             "change_records": records}))
    return 0


if __name__ == "__main__":
    sys.exit(main())
