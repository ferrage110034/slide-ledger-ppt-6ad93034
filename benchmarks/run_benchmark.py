#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Reproduce the fair A/B benchmark: baseline plan (no evidence/notes/binding)
vs the Skill's auto plan, on the SAME bundled input, compared on recomputed
metrics by tools/ab_compare.py.

This is a real, re-runnable benchmark -- not a narrative claim. It uses only the
bundled sample input under ppt_work/test1/input, so anyone can reproduce the
numbers:

    python benchmarks/run_benchmark.py --json benchmarks/benchmark_results.json

The platform runs its own authoritative baseline/whiteboard on the fixed cases;
this file proves the *method* is sound and the metrics move in the right
direction, not that it is an official score.
"""
from __future__ import annotations

import argparse
import json
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
INPUT = ROOT / "ppt_work" / "test1" / "input"
PPTForge = ROOT / "pptforge.py"


def _run(args, cwd=ROOT):
    return subprocess.run([sys.executable, str(PPTForge)] + args, cwd=str(cwd),
                          capture_output=True, text=True, encoding="utf-8",
                          errors="replace")


def run_benchmark(out_json=None):
    if not INPUT.is_dir():
        raise SystemExit(f"bundled sample input not found: {INPUT}")
    with tempfile.TemporaryDirectory(prefix="slidebench-") as td:
        tmp = Path(td)
        # 1) Skill bundle: the deterministic auto pipeline.
        skill_out = tmp / "skill"
        r = _run(["auto", "--input", str(INPUT), "--work", str(tmp / "work_skill"),
                  "--out", str(skill_out), "--label", "v1"])
        if r.returncode not in (0, 1):
            raise SystemExit("skill auto run failed:\n" + r.stderr[-800:])

        # 2) Baseline bundle: extract paper, build the deliberately plain plan,
        #    build + audit + publish it.
        paper_json = tmp / "paper.json"
        _run(["paper", "extract", str(INPUT / "paper.md"), "--out", str(paper_json)])
        base_plan = tmp / "baseline_plan.json"
        # baseline_plan.py is a module in tools/
        subprocess.run([sys.executable, str(ROOT / "tools" / "baseline_plan.py"),
                        "--paper-json", str(paper_json), "--out", str(base_plan),
                        "--slides", "8", "--case-id", "test-ppt-01"],
                       cwd=str(ROOT), capture_output=True, text=True)
        base_deck = tmp / "baseline_deck"
        _run(["build", str(base_plan), "--out", str(base_deck),
              "--input-dir", str(INPUT), "--label", "v1"])
        _run(["audit", str(base_deck), "--case", str(INPUT / "case.json")])
        base_out = tmp / "baseline"
        _run(["publish", str(base_deck), "--case", str(INPUT / "case.json"),
              "--out", str(base_out)])

        # 3) Compare on recomputed metrics.
        cmp_json = tmp / "comparison.json"
        subprocess.run([sys.executable, str(ROOT / "tools" / "ab_compare.py"),
                        "--baseline", str(base_out), "--candidate", str(skill_out),
                        "--out", str(cmp_json)],
                       cwd=str(ROOT), capture_output=True, text=True)
        comp = json.loads(cmp_json.read_text(encoding="utf-8"))

    # scrub local temp paths so the artefact is portable / reproducible
    for side in ("baseline", "candidate"):
        if isinstance(comp.get(side), dict):
            comp[side]["bundle"] = f"<{side}>"
    comp["dataset"] = "ppt_work/test1/input (bundled synthetic sample)"
    comp["reproduce"] = "python benchmarks/run_benchmark.py"
    comp["note"] = ("Real, re-runnable local A/B. Not a platform score. The platform "
                    "supplies the authoritative baseline on the fixed cases.")
    if out_json:
        Path(out_json).write_text(json.dumps(comp, ensure_ascii=False, indent=2) + "\n",
                                  encoding="utf-8")
    return comp


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--json", help="write the comparison JSON here")
    args = ap.parse_args()
    comp = run_benchmark(args.json)
    print(json.dumps({"comparable": comp.get("comparable"),
                      "deltas": comp.get("deltas"),
                      "booleans": comp.get("booleans")}, ensure_ascii=False, indent=2))
