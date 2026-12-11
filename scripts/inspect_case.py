#!/usr/bin/env python3
"""Stage 0 — inspect the case, environment, and template.

Reads the challenge inputs (case.json, task.md, environment/resources.yaml)
and any PPTX template / starting deck, then emits two machine-readable
profiles:

  * ``case_profile.json``  — normalised task spec, hard constraints, input
    file map, output contract, environment report, and any uncertainty.
  * ``template_profile.json`` — slide size, layouts, placeholder geometry,
    theme fonts/colors, per-slide structure of the template or starting deck.

Usage:
    python3 inspect_case.py --case-dir /input --work-dir /app/work \
        [--case-json case.json] [--task-md task.md] [--resources-yaml ...]
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common  # noqa: E402


def parse_args():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--case-dir", default="/input", help="directory with case.json, task.md, resources.yaml")
    ap.add_argument("--work-dir", default="/app/work", help="output directory for profiles")
    ap.add_argument("--case-json", default=None, help="case.json path override")
    ap.add_argument("--task-md", default=None, help="task.md path override")
    ap.add_argument("--resources-yaml", default=None, help="resources.yaml path override")
    ap.add_argument("--template", default=None, help="pptx template / starting deck path override")
    return ap.parse_args()


def _find_file(case_dir: Path, names, hint=None):
    if hint:
        p = Path(hint)
        if p.exists():
            return str(p)
    for name in names:
        candidates = [
            case_dir / name,
            case_dir / "resources" / name,
            case_dir.parent / name,
        ]
        for c in candidates:
            if c.exists():
                return str(c)
    # fall back: first file in case dir with a matching suffix
    if names:
        suf = Path(names[0]).suffix
        if suf:
            for c in sorted(case_dir.rglob(f"*{suf}")):
                return str(c)
    return None


def load_yaml_text(path):
    """Minimal YAML reader for the flat key/value resources.yaml files used by
    the platform (no external dependency)."""
    p = Path(path)
    if not p.exists():
        return None, f"missing: {path}"
    try:
        import yaml
        with p.open("r", encoding="utf-8") as fh:
            return yaml.safe_load(fh), None
    except Exception as exc:
        # fallback: line-oriented key: value parsing
        data = {}
        try:
            with p.open("r", encoding="utf-8") as fh:
                for line in fh:
                    line = line.rstrip("\n")
                    if not line or line.lstrip().startswith("#"):
                        continue
                    if ":" in line:
                        k, v = line.split(":", 1)
                        data[k.strip()] = v.strip()
        except Exception as exc2:
            return None, str(exc2)
        return data, f"yaml parse failed ({exc}); used flat key/value fallback"


def detect_task_type(case: dict, task_md: str, files: dict) -> tuple:
    """Return (task_type, confidence, reasons).

    task_type is one of: generate_from_paper | fill_template | edit_existing.
    """
    clues = {
        "generate_from_paper": 0.0,
        "fill_template": 0.0,
        "edit_existing": 0.0,
    }
    reasons = []
    blob = json_ish(case) + " " + (task_md or "")
    low = blob.lower()

    def add(kind, weight, why):
        clues[kind] += weight
        reasons.append(f"{kind}: {why}")

    if files.get("start_pptx"):
        add("edit_existing", 3, "starting deck file present")
    if files.get("template_pptx"):
        add("fill_template", 2, "template pptx present")
    for kw in ("edit", "modify", "revise", "rewrite", "audience", "已有", "起始稿",
               "修改", "改写", "改稿"):
        if kw in low:
            add("edit_existing", 0.5, f"keyword '{kw}'")
    for kw in ("generate", "create", "from paper", "生成", "新建", "从论文"):
        if kw in low:
            add("generate_from_paper", 0.5, f"keyword '{kw}'")
    for kw in ("template", "layout", "master", "母版", "模板", "占位符"):
        if kw in low:
            add("fill_template", 0.5, f"keyword '{kw}'")
    if case.get("mode") in clues:
        add(case["mode"], 5, "explicit mode field")
    if case.get("task_type") in clues:
        add(case["task_type"], 5, "explicit task_type field")

    best = max(clues, key=clues.get)
    if clues[best] == 0:
        best = "generate_from_paper"
        reasons.append("no decisive clue; defaulted")
    return best, clues, reasons


def json_ish(obj) -> str:
    if isinstance(obj, dict):
        return json_dump_str(obj)
    if isinstance(obj, (list, tuple)):
        return " ".join(json_ish(x) for x in obj)
    return str(obj)


def json_dump_str(obj) -> str:
    import json as _json
    return _json.dumps(obj, ensure_ascii=False, default=str)


def _pptx_profile(path) -> dict:
    """Parse a PPTX with python-pptx (if available)."""
    try:
        from pptx import Presentation
        from pptx.util import Emu
    except Exception as exc:
        return {"path": path, "parseable": False, "error": f"python-pptx missing: {exc}"}

    prs = Presentation(path)
    slide_w = prs.slide_width
    slide_h = prs.slide_height

    layouts = []
    for i, layout in enumerate(prs.slide_layouts):
        phs = []
        for ph in layout.placeholders:
            phs.append({
                "idx": ph.placeholder_format.idx,
                "type": str(ph.placeholder_format.type),
                "name": ph.name,
                "left": ph.left, "top": ph.top,
                "width": ph.width, "height": ph.height,
            })
        layouts.append({"idx": i, "name": layout.name, "placeholders": phs})

    # theme font + color hints (XML-level; best effort)
    theme_fonts, theme_colors = [], []
    try:
        from pptx.oxml.ns import qn
        part = prs.slide_masters[0].part
        # theme is referenced by relationship, not always loaded; wrap all.
    except Exception:
        part = None

    slides = []
    for si, slide in enumerate(prs.slides, start=1):
        shapes = []
        for sh in slide.shapes:
            rec = {
                "type": str(sh.shape_type),
                "name": sh.name,
                "has_text": sh.has_text_frame,
            }
            if sh.has_text_frame:
                rec["text"] = sh.text_frame.text[:2000]
            if getattr(sh, "left", None) is not None:
                rec.update(left=sh.left, top=sh.top, width=sh.width, height=sh.height)
            try:
                ph = sh.placeholder_format
            except Exception:
                ph = None
            if ph is not None:
                rec["placeholder_type"] = str(ph.type)
                rec["placeholder_idx"] = ph.idx
            shapes.append(rec)
        notes = ""
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text[:2000]
        slides.append({
            "index": si,
            "layout_name": slide.slide_layout.name,
            "shapes": shapes,
            "notes": notes,
        })

    return {
        "path": path,
        "parseable": True,
        "slide_size": {"width": slide_w, "height": slide_h, "emu": True},
        "layout_count": len(layouts),
        "layouts": layouts,
        "slide_count": len(slides),
        "slides": slides,
        "theme_fonts": theme_fonts,
        "theme_colors": theme_colors,
    }


def main():
    args = parse_args()
    case_dir = Path(args.case_dir)
    work_dir = Path(args.work_dir)
    work_dir.mkdir(parents=True, exist_ok=True)

    case_json = args.case_json or _find_file(case_dir, ["case.json"])
    task_md = args.task_md or _find_file(case_dir, ["task.md"])
    resources_yaml = args.resources_yaml or _find_file(
        case_dir, ["resources.yaml", "environment/resources.yaml"])

    uncertainty = []

    case = common.jload(case_json, {}) or {}
    task_text = ""
    if task_md and Path(task_md).exists():
        task_text = Path(task_md).read_text(encoding="utf-8", errors="replace")

    env_data, yaml_warn = load_yaml_text(resources_yaml) if resources_yaml else (None, "no resources.yaml")
    if yaml_warn and "missing" not in yaml_warn:
        uncertainty.append({"topic": "resources.yaml", "detail": yaml_warn})

    # locate inputs referenced by the case / present on disk
    files = {}
    template_hint = args.template or None
    template_path = template_hint
    if template_path is None:
        template_path = _find_file(case_dir, ["template.pptx", "start.pptx", "deck.pptx", "*.pptx"])
    if template_path:
        files["template_or_start_pptx"] = template_path
        # distinguish template vs starting deck by filename heuristic
        base = Path(template_path).name.lower()
        if any(k in base for k in ("start", "draft", "existing", "v0", "起始", "初稿")):
            files["start_pptx"] = template_path
        else:
            files["template_pptx"] = template_path

    pdfs = []
    for cand in sorted(case_dir.rglob("*.pdf")):
        pdfs.append(str(cand))
    files["pdfs"] = pdfs

    task_type, clues, reasons = detect_task_type(case, task_text, files)

    # output contract: prefer explicit field, else infer
    output_contract = case.get("output_contract") or case.get("contract") or {}

    case_profile = {
        "case_id": case.get("case_id") or case.get("id") or Path(args.case_dir).name or None,
        "task_type": task_type,
        "task_type_confidence": {k: round(v, 2) for k, v in clues.items()},
        "task_type_reasons": reasons,
        "case_json_path": case_json,
        "task_md_path": task_md,
        "resources_yaml_path": resources_yaml,
        "raw_case_keys": sorted(case.keys()) if isinstance(case, dict) else [],
        "output_contract": output_contract,
        "inputs": files,
        "audience": case.get("audience"),
        "language": case.get("language"),
        "hard_constraints": {
            "max_slides": case.get("max_slides") or case.get("slide_limit"),
            "max_minutes": case.get("max_minutes") or case.get("talk_minutes") or case.get("time_minutes"),
        },
        "environment": common.env_report(),
        "status": "ok",
        "uncertainty": uncertainty,
    }

    template_profile = None
    if template_path and Path(template_path).exists():
        template_profile = _pptx_profile(template_path)
        if not template_profile.get("parseable"):
            uncertainty.append({"topic": "pptx", "detail": template_profile.get("error")})

    out_case = work_dir / "case_profile.json"
    out_tpl = work_dir / "template_profile.json"
    common.jdump(case_profile, out_case)
    if template_profile is not None:
        common.jdump(template_profile, out_tpl)

    print(json_dump_str({
        "ok": True,
        "case_profile": str(out_case),
        "template_profile": str(out_tpl) if template_profile else None,
        "task_type": task_type,
        "files": files,
        "uncertainty": uncertainty,
    }))
    return 0


if __name__ == "__main__":
    sys.exit(main())
