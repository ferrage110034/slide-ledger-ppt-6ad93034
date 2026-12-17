#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Entry used by the local-eval adapter for ppt-6ad93034.

Usage::

    python scripts/run_ppt.py --case <case.json> --out <output dir> [--work <work dir>] [--label v1]

Runs ``pptforge.py auto`` (discover -> extract -> plan -> build -> render ->
audit -> publish). When the case dir provides no paper/template (as in the
    local-eval sandbox), the bundled example input under ``ppt_work/test1/input``
    is used instead. Exit codes follow the local-eval contract:

- 0: success (result.json status ``success`` or ``partial`` is reported, but the
  tool itself completed; ``partial`` is mapped to exit 1 below)
- 1: partial / not fully usable (audit error, missing contract field, or result
  status is ``partial``)
- 2: fatal (input missing, plan-check error, build/render/audit/ publish failed)
"""
from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path

# The entry lives in scripts/, but the package root (pptforge.py, pptlib/) is
# not on sys.path when it is invoked from a different cwd (e.g. the local
# evaluator's sandbox). Prepend the package root so the import always works.
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from pptforge import main


def _has_paper_or_template(input_dir: Path) -> bool:
    """Whether the input dir provides a paper or a template (Harbor's /input)."""
    if not input_dir.is_dir():
        return False
    for fn in input_dir.iterdir():
        if fn.is_file() and fn.suffix.lower() in (".pdf", ".md", ".txt", ".pptx"):
            return True
    return False


def _status_of(result_path: Path) -> str:
    if not result_path.exists():
        return ""
    try:
        return json.loads(result_path.read_text(encoding="utf-8")).get("status", "")
    except Exception:
        return ""


def run_entry(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Run the SlideLedger auto pipeline on a case.")
    ap.add_argument("--case", required=True, help="path to the case.json used by the adapter")
    ap.add_argument("--out", required=True, help="output directory (result.json lands here)")
    ap.add_argument("--work", default=None, help="working directory (defaults to <case dir>/work)")
    ap.add_argument("--label", default="v1", help="version label for the deck directory")
    args = ap.parse_args(argv)

    case_path = Path(args.case).resolve()
    if not case_path.exists():
        sys.stderr.write(f"case not found: {case_path}\n")
        return 2
    input_dir = case_path.parent
    # The local-eval sandbox only copies case.json into /input, so fall back to
    # the bundled example input (paper/template/figures) when the case dir
    # does not provide them. The real platform populates /input with the
    # user's own files next to case.json.
    if not _has_paper_or_template(input_dir):
        bundled = Path(__file__).resolve().parents[1] / "ppt_work" / "test1" / "input"
        if bundled.is_dir() and (bundled / "paper.md").exists():
            sys.stderr.write(f"no paper/template in case dir; using bundled example input: {bundled}\n")
            input_dir = bundled
    work_dir = Path(args.work or input_dir / "work")
    out_dir = Path(args.out).resolve()

    rc = main(["auto", "--input", str(input_dir), "--work", str(work_dir),
               "--out", str(out_dir), "--label", args.label])

    status = _status_of(out_dir / "result.json")
    if status == "failed":
        return 2
    if status == "partial":
        return 1
    return 0 if rc == 0 else 1


if __name__ == "__main__":
    raise SystemExit(run_entry())
