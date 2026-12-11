#!/usr/bin/env python3
"""Stage 6 — version diff, evidence map, and final package validation.

Subcommands:

  * ``diff``     — compare two PPTX versions, emit ``diff_report.md`` and
                   append to ``version_log.json``, print a rollback command.
  * ``evidence`` — build ``evidence_map.json`` / ``evidence_map.md`` from
                   ``deck_ir.json`` (+ ``source_facts.json``).
  * ``package``  — assemble ``result.json``, validating every field in the
                   case's ``output_contract`` and the presence of artifacts.

Usage:
    python3 version_and_package.py diff --v0 v0.pptx --v1 v1.pptx --work-dir /app/work
    python3 version_and_package.py evidence --deck-ir deck_ir.json --work-dir /app/work
    python3 version_and_package.py package --case-dir /input --work-dir /app/work \
        --output-dir /app/output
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
    HAS_PPTX = True
except Exception:
    HAS_PPTX = False


def parse_args():
    ap = argparse.ArgumentParser(description=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("diff")
    p.add_argument("--v0", required=True)
    p.add_argument("--v1", required=True)
    p.add_argument("--work-dir", default="/app/work")
    p.add_argument("--label", default=None, help="change label, e.g. v1")

    p = sub.add_parser("evidence")
    p.add_argument("--deck-ir", required=True)
    p.add_argument("--source-facts", default=None)
    p.add_argument("--work-dir", default="/app/work")
    p.add_argument("--case-id", default=None)

    p = sub.add_parser("package")
    p.add_argument("--case-dir", default="/input")
    p.add_argument("--work-dir", default="/app/work")
    p.add_argument("--output-dir", default="/app/output")
    p.add_argument("--status", default="success", help="success|partial|failed")
    p.add_argument("--sources", default=None, help="comma-separated source files")
    p.add_argument("--uncertainty", default=None, help="comma-separated uncertainty notes")
    return ap.parse_args()


def json_dump_str(obj):
    import json
    return json.dumps(obj, ensure_ascii=False, default=str)


# --------------------------------------------------------------------------- #
# diff
# --------------------------------------------------------------------------- #
def _slide_text(pptx_path):
    prs = Presentation(pptx_path)
    out = []
    for si, slide in enumerate(prs.slides, start=1):
        texts = []
        for sh in slide.shapes:
            if sh.has_text_frame:
                t = sh.text_frame.text.strip()
                if t:
                    texts.append(t)
        out.append({"slide": si, "text": "\n".join(texts)})
    return out


def _diff_slides(a, b):
    """Return per-slide changes between two versions."""
    changes = []
    n = max(len(a), len(b))
    for i in range(n):
        ta = a[i]["text"] if i < len(a) else None
        tb = b[i]["text"] if i < len(b) else None
        if ta is None:
            changes.append({"slide": i + 1, "change": "added", "new": tb[:500]})
        elif tb is None:
            changes.append({"slide": i + 1, "change": "removed", "old": ta[:500]})
        elif ta != tb:
            # line-level diff for readability
            la, lb = set(ta.splitlines()), set(tb.splitlines())
            removed = sorted(la - lb)
            added = sorted(lb - la)
            changes.append({"slide": i + 1, "change": "modified",
                            "removed_lines": removed, "added_lines": added})
    return changes


def cmd_diff(args):
    if not HAS_PPTX:
        common.die("python-pptx is required for diff")
    work_dir = common.ensure_dir(args.work_dir)
    a, b = _slide_text(args.v0), _slide_text(args.v1)
    changes = _diff_slides(a, b)
    label = args.label or Path(args.v1).stem

    entry = {
        "label": label, "v0": args.v0, "v1": args.v1,
        "slide_count": {"v0": len(a), "v1": len(b)},
        "changes": changes,
    }

    vlog_path = work_dir / "version_log.json"
    vlog = common.jload(vlog_path, []) or []
    if not isinstance(vlog, list):
        vlog = [vlog]
    vlog.append(entry)
    common.jdump(vlog, vlog_path)

    # markdown report
    md = [f"# Diff report — {label}", "",
          f"- v0: `{args.v0}`", f"- v1: `{args.v1}`",
          f"- slide count: {len(a)} -> {len(b)}", ""]
    if not changes:
        md.append("No slide-level changes detected.")
    for c in changes:
        md.append(f"## Slide {c['slide']} — {c['change']}")
        for k in ("removed_lines", "added_lines"):
            if c.get(k):
                md.append(f"**{k.replace('_', ' ')}:**")
                for line in c[k]:
                    md.append(f"- {line}")
        if c.get("old"):
            md.append(f"- old: {c['old']}")
        if c.get("new"):
            md.append(f"- new: {c['new']}")
        md.append("")
    diff_md = work_dir / "diff_report.md"
    diff_md.write_text("\n".join(md), encoding="utf-8")

    rollback = f"cp {args.v0} {args.v1}" if args.v0 else "restore from v0 snapshot"
    print(json_dump_str({"ok": True, "diff_report": str(diff_md),
                         "version_log": str(vlog_path),
                         "changes": len(changes),
                         "rollback": rollback}))
    return 0


# --------------------------------------------------------------------------- #
# evidence map
# --------------------------------------------------------------------------- #
def cmd_evidence(args):
    ir = common.jload(args.deck_ir, {}) or {}
    facts = common.jload(args.source_facts, {}) or {}
    slides = ir.get("deck", {}).get("slides", [])
    case_id = args.case_id or ir.get("case_id")

    emap = {"case_id": case_id, "slides": []}
    for s in slides:
        ev = s.get("evidence", [])
        emap["slides"].append({
            "index": s.get("index"),
            "role": s.get("role"),
            "headline": s.get("headline"),
            "evidence": ev,
            "figures": [f.get("source") or f.get("asset") for f in s.get("figures", [])],
        })
    total = len(slides)
    with_ev = sum(1 for s in emap["slides"] if s["evidence"])
    emap["coverage"] = {"total_slides": total, "slides_with_evidence": with_ev,
                        "coverage": round(with_ev / total, 3) if total else 0.0}

    work_dir = common.ensure_dir(args.work_dir)
    common.jdump(emap, work_dir / "evidence_map.json")

    md = [f"# Evidence map — {case_id or ''}", ""]
    for s in emap["slides"]:
        md.append(f"## Slide {s['index']} — {s['role'] or ''}")
        md.append(f"**Claim:** {s.get('headline', '')}")
        if s["evidence"]:
            md.append("**Evidence:**")
            for e in s["evidence"]:
                if isinstance(e, dict):
                    md.append("- " + "; ".join(f"{k}={v}" for k, v in e.items()))
                else:
                    md.append(f"- {e}")
        if s["figures"]:
            md.append(f"**Figures:** {', '.join(str(f) for f in s['figures'] if f)}")
        md.append("")
    md.append(f"Coverage: {with_ev}/{total} slides carry explicit evidence.")
    (work_dir / "evidence_map.md").write_text("\n".join(md), encoding="utf-8")

    print(json_dump_str({"ok": True, "evidence_map": str(work_dir / "evidence_map.json"),
                         "evidence_map_md": str(work_dir / "evidence_map.md"),
                         "coverage": emap["coverage"]}))
    return 0


# --------------------------------------------------------------------------- #
# package (result.json)
# --------------------------------------------------------------------------- #
def _resolve_artifact(output_dir: Path, key: str):
    """Map an output_contract key to a produced file, by extension/keyword."""
    key_l = key.lower()
    if "presentation" in key_l or "pptx" in key_l or "deck" in key_l or "slide" in key_l:
        cands = sorted(output_dir.glob("*.pptx"))
    elif "evidence" in key_l:
        cands = sorted(output_dir.glob("evidence_map.*"))
    elif "render" in key_l or "audit" in key_l or "preview" in key_l:
        cands = sorted(output_dir.glob("render_audit.*"))
    elif "version" in key_l or "diff" in key_l or "change" in key_l:
        cands = sorted(output_dir.glob("version_log.*")) + sorted(output_dir.glob("diff_report.*"))
    elif "pdf" in key_l or "export" in key_l:
        cands = sorted(output_dir.glob("*.pdf"))
    elif "png" in key_l or "image" in key_l or "preview" in key_l:
        cands = sorted(output_dir.glob("*.png"))
    else:
        cands = sorted(output_dir.glob(f"*{key}*")) or sorted(output_dir.glob("*.json"))
    return str(cands[0]) if cands else None


def cmd_package(args):
    work_dir = Path(args.work_dir)
    output_dir = common.ensure_dir(args.output_dir)
    case_dir = Path(args.case_dir)

    case = common.jload(str(case_dir / "case.json"), {}) or {}
    case_id = case.get("case_id") or case.get("id")
    contract = case.get("output_contract") or case.get("contract") or {}

    # copy work products into the output directory
    for name in ("*.pptx", "*.pdf", "*.png", "evidence_map.json", "evidence_map.md",
                 "render_audit.json", "version_log.json", "diff_report.md",
                 "deck_ir.json", "source_facts.json", "case_profile.json"):
        for f in work_dir.glob(name):
            try:
                shutil.copy2(f, output_dir / f.name)
            except Exception:
                pass
    # also copy nested render/ assets
    for f in (work_dir / "render").glob("*") if (work_dir / "render").exists() else []:
        try:
            shutil.copy2(f, output_dir / f.name)
        except Exception:
            pass

    # populate the output_contract fields
    result = {"case_id": case_id}
    missing = []
    for key in contract:
        val = _resolve_artifact(output_dir, key)
        result[key] = val
        if val is None:
            missing.append(key)

    result.setdefault("status", args.status)
    result["sources"] = [s for s in (args.sources.split(",") if args.sources else [])
                         if s]
    if not result["sources"]:
        result["sources"] = sorted(
            str(f) for f in output_dir.glob("*.json")
            if f.name in ("source_facts.json", "deck_ir.json", "evidence_map.json"))
    result["uncertainty"] = [u for u in (args.uncertainty.split(",") if args.uncertainty else [])
                             if u]
    facts = common.jload(output_dir / "source_facts.json", {}) or {}
    for u in facts.get("uncertainty", []):
        result["uncertainty"].append(u)
    vlog = common.jload(output_dir / "version_log.json", []) or []
    result["change_records"] = vlog if isinstance(vlog, list) else [vlog]

    # artifact manifest
    result["artifacts"] = {
        "pptx": _resolve_artifact(output_dir, "pptx"),
        "pdf": _resolve_artifact(output_dir, "pdf"),
        "pngs": sorted(str(f) for f in output_dir.glob("*.png")),
        "evidence_map": str(output_dir / "evidence_map.json") if (output_dir / "evidence_map.json").exists() else None,
        "render_audit": str(output_dir / "render_audit.json") if (output_dir / "render_audit.json").exists() else None,
        "version_log": str(output_dir / "version_log.json") if (output_dir / "version_log.json").exists() else None,
    }
    result["contract_missing_fields"] = missing
    result["_contract_valid"] = not missing

    # validate existence of every contract field + artifacts (before writing)
    ok = not missing
    for v in result["artifacts"].values():
        if isinstance(v, str) and v and not Path(v).exists():
            ok = False
    result["_validated"] = ok

    out = output_dir / "result.json"
    common.jdump(result, out)

    print(json_dump_str({"ok": ok, "result": str(out), "case_id": case_id,
                         "missing_fields": missing, "status": args.status}))
    return 0 if ok else 1


def main():
    args = parse_args()
    if args.cmd == "diff":
        return cmd_diff(args)
    if args.cmd == "evidence":
        return cmd_evidence(args)
    if args.cmd == "package":
        return cmd_package(args)
    common.die("unknown command")
    return 2


if __name__ == "__main__":
    sys.exit(main())
