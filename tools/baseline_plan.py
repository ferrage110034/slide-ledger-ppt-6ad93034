"""Build a deliberately plain baseline plan from a paper, for fair A/B comparison.

This is the "no Skill" control: it uses the same template and the same tools but
does NO evidence mapping, NO speaker notes, NO figure/table binding and NO unit
declaration. It exists so the Skill's gains can be measured by recomputing the
same objective metrics on both bundles, not asserted in prose.

Usage:
  python tools/baseline_plan.py --paper-json paper.json --template t.pptx \
      --out baseline_plan.json [--slides 8]
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path


def sentences(text, limit=40):
    parts = re.split(r"(?<=[.!?。！？])\s+", str(text or ""))
    return [p.strip() for p in parts if 6 <= len(p.strip()) <= 220][:limit]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--paper-json", required=True)
    ap.add_argument("--template", default=None)
    ap.add_argument("--out", required=True)
    ap.add_argument("--slides", type=int, default=8)
    ap.add_argument("--case-id", default="baseline")
    ap.add_argument("--title", default=None)
    args = ap.parse_args()
    data = json.loads(Path(args.paper_json).read_text(encoding="utf-8"))
    pages = data.get("pages") or []
    all_text = "\n".join(p.get("text", "") for p in pages)
    title = args.title or (pages[0]["text"].splitlines()[0].strip("# ").strip()
                           if pages else "Baseline deck")
    sents = sentences(all_text)
    per = max(1, len(sents) // max(1, args.slides - 1)) if sents else 1
    slides = [{"role": "title", "layout": "Title Slide", "title": title,
               "subtitle": data.get("source", {}).get("name", "")}]
    idx = 0
    for i in range(args.slides - 1):
        chunk = sents[idx: idx + per] or ["(no extractable sentence)"]
        idx += per
        slides.append({
            "role": "results" if i < args.slides - 2 else "conclusion",
            "layout": "Title and Content",
            "title": (chunk[0][:90] if chunk else f"Section {i + 2}"),
            "bullets": [c[:160] for c in chunk[:4]],
        })
    plan = {
        "schema_version": "slide-plan/1.0", "case_id": args.case_id, "mode": "build",
        "title": title, "constraints": {"slide_count": args.slides},
        "slides": slides,
        "baseline_note": "Control plan: extractive bullets, no evidence mapping, "
                         "no speaker notes, no figure/table binding, no units.",
    }
    if args.template:
        plan["template"] = args.template
    Path(args.out).write_text(json.dumps(plan, ensure_ascii=False, indent=2) + "\n",
                              encoding="utf-8")
    print(json.dumps({"out": args.out, "slides": len(slides), "mode": "baseline"}))
    return 0


if __name__ == "__main__":
    sys.exit(main())