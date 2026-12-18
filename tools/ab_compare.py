"""Fair, metric-based comparison of two result bundles (baseline vs Skill).

The platform supplies the real baseline. This tool exists so that any two
bundles produced from the *same* case input can be compared on objective,
recomputed metrics rather than prose:

  audit pass rate, evidence mapping coverage, numeric/quote verification,
  render success, contract completeness, slide/notes coverage, artifact hashes.

Usage:
  python tools/ab_compare.py --baseline DIR --candidate DIR --out comparison.json
Both DIRs should each contain result.json (+ audit_report.json when available).
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path


def _load(path, name):
    p = Path(path) / name
    if not p.exists():
        return None
    try:
        return json.loads(p.read_text(encoding="utf-8", errors="replace"))
    except Exception:
        return None


def _metrics(bundle: Path):
    result = _load(bundle, "result.json") or {}
    audit = _load(bundle, "audit_report.json") or (result.get("quality")
                                                   if isinstance(result.get("quality"), dict)
                                                   else {}) or {}
    evidence = _load(bundle, "evidence_map.json") or result.get("evidence_map_data") or {}
    checks = audit.get("checks") or []
    by_id = {c.get("id"): c for c in checks if isinstance(c, dict)}
    summary = audit.get("summary") or {}
    slides = evidence.get("slides") or []
    mapped = sum(1 for s in slides if s.get("status") == "mapped")
    statuses = {s.get("status") for s in slides}
    deck = result.get("presentation") or {}
    preview = result.get("preview") or {}
    # `preview` is a dict in published bundles but a bare path string in some
    # intermediate results; normalise so metrics never crash on a str.
    if not isinstance(preview, dict):
        preview = {"pdf": preview} if isinstance(preview, str) else {}
    contract = result.get("_contract_mapping") or {}

    def passed(cid):
        return by_id.get(cid, {}).get("passed") is True

    return {
        "bundle": str(bundle),
        "status": result.get("status"),
        "slides": len(slides) or deck.get("slide_count"),
        "evidence_total": len(slides),
        "evidence_mapped": mapped,
        "evidence_coverage": round(mapped / len(slides), 3) if slides else None,
        "evidence_missing": sum(1 for s in slides if s.get("status") == "missing"),
        "evidence_verified": sum(1 for s in slides
                                 if s.get("verification_status") == "verified"),
        "audit_status": audit.get("status"),
        "audit_checks": summary.get("checks") or len(checks),
        "audit_passed": summary.get("passed") if summary.get("passed") is not None else
                        sum(1 for c in checks if c.get("passed") is True),
        "audit_errors": summary.get("errors"),
        "audit_warnings": summary.get("warnings"),
        "audit_skipped": summary.get("skipped"),
        "audit_pass_rate": round((summary.get("passed") or 0) / summary.get("checks"), 3)
                           if summary.get("checks") else None,
        "render_ok": preview.get("status") == "success",
        "render_page_match": preview.get("page_count_matches"),
        "has_pdf": bool(preview.get("pdf") or preview.get("pdf_file")),
        "has_png_previews": bool(preview.get("png_dir")),
        "quote_verification": passed("quote_verification"),
        "numeric_trace": passed("numeric_trace"),
        "no_unfilled_placeholders": passed("no_unfilled_placeholders"),
        "integrity_consistent": (result.get("integrity") or {}).get("consistent"),
        "contract_missing": len(contract.get("missing") or []),
        "contract_type_warnings": len(contract.get("type_warnings") or []),
        "notes_present": bool(evidence) and all(
            (s.get("notes_present") is not False) for s in slides) if slides else None,
        "artifact_hashes": bool(result.get("artifact_hashes")),
        "version_record": bool(result.get("version_record")),
    }


def compare(baseline: Path, candidate: Path):
    b = _metrics(baseline)
    c = _metrics(candidate)
    # A comparison is only meaningful if both bundles cover the same case and the
    # same requested slide count. Report a validity flag so a scorer cannot use an
    # apples-to-oranges run as evidence.
    validity = []
    if b.get("slides") and c.get("slides") and b["slides"] != c["slides"]:
        validity.append(f"slide count differs: baseline {b['slides']} vs candidate {c['slides']}")
    bi = _load(baseline, "result.json") or {}
    ci = _load(candidate, "result.json") or {}
    if bi.get("case_id") and ci.get("case_id") and bi["case_id"] != ci["case_id"]:
        validity.append(f"case_id differs: {bi['case_id']} vs {ci['case_id']}")
    if not b.get("audit_checks") or not c.get("audit_checks"):
        validity.append("at least one bundle has no audit report; metrics are incomplete")
    deltas = {}
    for key in ("evidence_coverage", "audit_pass_rate", "audit_passed", "audit_errors",
                "audit_warnings", "audit_skipped", "contract_missing",
                "contract_type_warnings"):
        bv, cv = b.get(key), c.get(key)
        if isinstance(bv, (int, float)) and isinstance(cv, (int, float)):
            deltas[key] = round(cv - bv, 3)
        elif bv is None and isinstance(cv, (int, float)):
            deltas[key] = cv
    booleans = {}
    for key in ("render_ok", "render_page_match", "has_pdf", "has_png_previews",
                "quote_verification", "numeric_trace", "no_unfilled_placeholders",
                "integrity_consistent", "notes_present", "artifact_hashes", "version_record"):
        bv, cv = b.get(key), c.get(key)
        booleans[key] = {"baseline": bv, "candidate": cv,
                         "change": (None if bv is None or cv is None else (cv and not bv) - (bv and not cv))}
    return {
        "schema_version": "slide-ab-comparison/1.0",
        "baseline": b,
        "candidate": c,
        "deltas": deltas,
        "booleans": booleans,
        "comparable": not validity,
        "validity_issues": validity,
        "fairness": {
            "same_input_required": True,
            "note": "Only bundles produced from the same case input, with the same "
                    "tools/permissions, are comparable. The platform supplies the "
                    "authoritative baseline; this tool reports recomputed metrics only.",
        },
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--baseline", required=True)
    ap.add_argument("--candidate", required=True)
    ap.add_argument("--out", default=None)
    args = ap.parse_args()
    data = compare(Path(args.baseline).resolve(), Path(args.candidate).resolve())
    text = json.dumps(data, ensure_ascii=False, indent=2)
    if args.out:
        Path(args.out).write_text(text + "\n", encoding="utf-8")
    print(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())