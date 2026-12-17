"""Environment self-check for the evaluation container.

Reports whether the Skill can run and render there, and names the exact
degradation for anything missing so the result can be honestly marked partial.

Usage: python tools/env_selfcheck.py --input /input --work /app/work --json
Exit code 0 = the core chain can run; 2 = a required dependency is missing.
"""
from __future__ import annotations

import argparse
import importlib.util
import json
import os
import platform
import shutil
import sys
import tempfile
from pathlib import Path


REQUIRED = ["pptx", "PIL", "lxml"]
OPTIONAL = {"fitz": "PDF page text/render via PyMuPDF",
            "pypdf": "PDF page text via pypdf",
            "PyPDF2": "PDF page text via PyPDF2",
            "docx": "DOCX input",
            "numpy": "numeric helpers (unused by core)"}


def _module(name):
    try:
        return importlib.util.find_spec(name) is not None
    except Exception:
        return False


def probe_render(work: Path):
    """Actually attempt a PDF conversion; reports the renderer that worked."""
    result = {"renderer": None, "pdf": False, "png": False, "errors": []}
    try:
        from pptx import Presentation
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = "render probe"
        deck = work / "_probe.pptx"
        prs.save(str(deck))
    except Exception as exc:
        result["errors"].append(f"cannot create probe deck: {exc}")
        return result
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    try:
        from pptlib.render import render_deck
        manifest = render_deck(deck, work / "_probe_out", to_png=True)
        result["renderer"] = manifest.get("renderer")
        result["pdf"] = bool(manifest.get("pdf"))
        result["png"] = bool((manifest.get("png") or {}).get("count"))
        result["errors"].extend(manifest.get("errors") or [])
    except Exception as exc:
        result["errors"].append(f"render probe failed: {exc}")
    return result


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="/input")
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--no-probe", action="store_true")
    args = ap.parse_args()
    work = Path(args.work)
    work.mkdir(parents=True, exist_ok=True)
    missing_required = [m for m in REQUIRED if not _module(m)]
    report = {
        "schema_version": "slide-env-check/1.0",
        "python": sys.version.split()[0],
        "executable": sys.executable,
        "platform": platform.platform(),
        "filesystem": {"input_exists": Path(args.input).exists(),
                       "input_writable": os.access(str(Path(args.input)), os.W_OK),
                       "work_writable": os.access(str(work), os.W_OK)},
        "modules": {"required": {m: _module(m) for m in REQUIRED},
                    "optional": {m: {"present": _module(m), "purpose": why}
                                 for m, why in OPTIONAL.items()}},
        "tools": {name: bool(shutil.which(name)) for name in
                  ("soffice", "libreoffice", "pdftotext", "pdftoppm", "pdfinfo",
                   "pdffonts", "mutool", "powershell", "fc-list", "git")},
        "missing_required": missing_required,
        "status": "failed" if missing_required else "ok",
    }
    if not args.no_probe:
        report["render_probe"] = probe_render(work)
        if not (report["render_probe"]["pdf"] or report["render_probe"]["renderer"] == "provided-pdf"):
            report["status"] = "partial"
            report["degradation"] = (
                "No PDF renderer worked. Build and audit still run, but the result "
                "must be marked partial and no visual check may be claimed. Use the "
                "harness office-renderer/pdf-render-tool and pass --existing-pdf.")
    text = json.dumps(report, ensure_ascii=False, indent=2)
    if args.json:
        print(text)
    else:
        print(f"status: {report['status']}")
        print(f"required modules: {report['modules']['required']}")
        print(f"renderer: {(report.get('render_probe') or {}).get('renderer')}")
        if report.get("degradation"):
            print(f"degradation: {report['degradation']}")
    return 0 if report["status"] == "ok" else 2


if __name__ == "__main__":
    sys.exit(main())