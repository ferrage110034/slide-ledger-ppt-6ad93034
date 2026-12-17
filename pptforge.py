#!/usr/bin/env python3
"""SlideLedger command line: discover -> extract -> plan -> build/edit -> render -> audit -> publish."""
from __future__ import annotations

import argparse
import importlib.util
import json
import os
import platform
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

from pptlib import paper as paper_mod
from pptlib import render as render_mod
from pptlib.audit import audit_deck, contract_keys, contract_report, _contract_spec
from pptlib.build import build_deck
from pptlib.inspect import available_fonts, font_report, inspect_deck
from pptlib.publish import publish_deck
from pptlib.util import file_record, find_executable, now_iso, read_json, write_json, write_text
from pptlib.versioning import diff_decks, history as history_record
from pptlib import auto as auto_mod

SCRIPT_VERSION = "1.0.0"


def _print(data):
    sys.stdout.write(json.dumps(data, ensure_ascii=False, indent=2) + "\n")


def _read_case(path):
    if path and Path(path).exists():
        try:
            return read_json(path)
        except Exception:
            return {}
    return {}


GENERATED_DIR_MARKERS = ("deck_v", "build_v", "deck_build", "deck_edit", "output", "versions",
                         "preview", "assets", "scaffold_work", "__pycache__")


def _scan_files(root):
    root = Path(root)
    out = []
    for p in sorted(root.rglob("*")):
        if not p.is_file():
            continue
        parts = p.relative_to(root).parts
        if any(part.startswith(".") for part in parts):
            continue
        # Skip artifacts this tool itself generates, so a reused work/input tree
        # does not make the scaffold mistake an output deck for the case input.
        if any(marker in part for part in parts[:-1] for marker in GENERATED_DIR_MARKERS):
            continue
        if any(part in ("deck.pptx", "deck.pdf", "result.json", "plan.json", "build_report.json",
                        "audit_report.json", "render_manifest.json", "evidence_map.json")
               for part in parts[:-1]):
            continue
        out.append(p)
    return out


def _guess_role(path, case):
    name = path.name.lower()
    role = None
    if any(x in name for x in ("template", "master", "layout")) and path.suffix.lower() in (".pptx", ".potx"):
        role = "template"
    elif any(x in name for x in ("starter", "starting", "draft", "current", "base")) and path.suffix.lower() in (".pptx", ".potx"):
        role = "starting_deck"
    elif path.suffix.lower() in (".pptx", ".potx") and any(x in name for x in ("deck", "slides", "presentation")):
        role = "starting_deck"
    elif path.suffix.lower() == ".pdf":
        role = "paper"
    elif path.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp", ".svg", ".tif", ".tiff", ".bmp"):
        role = "image"
    elif path.suffix.lower() in (".csv", ".tsv", ".xlsx", ".xls", ".json"):
        role = "table_or_data"
    elif path.suffix.lower() == ".md":
        role = "notes_or_readme"
    # Case keys that mention this basename can override the heuristic.
    if isinstance(case, dict):
        for key, val in _iter_kv(case):
            if isinstance(val, str) and Path(val).name.lower() == path.name.lower():
                base_key = key.lower()
                if "template" in base_key or "layout" in base_key:
                    role = "template"
                elif "starting" in base_key or "starter" in base_key or base_key.endswith("deck"):
                    role = "starting_deck"
                elif "paper" in base_key or "pdf" in base_key or "article" in base_key:
                    role = "paper"
    return role


def _iter_kv(obj, prefix=""):
    if isinstance(obj, dict):
        for k, v in obj.items():
            path = f"{prefix}.{k}" if prefix else str(k)
            if not isinstance(v, (dict, list)):
                yield path, v
            else:
                yield from _iter_kv(v, path)
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            if not isinstance(v, (dict, list)):
                yield f"{prefix}[{i}]", v
            else:
                yield from _iter_kv(v, f"{prefix}[{i}]")


def cmd_discover(args):
    input_dir = Path(args.input or "/input")
    if not input_dir.exists() and not args.input:
        input_dir = Path.cwd()
    if not input_dir.exists():
        raise SystemExit(f"input directory not found: {input_dir}")
    work_dir = Path(args.work or "/app/work")
    work_dir.mkdir(parents=True, exist_ok=True)
    case = _read_case(input_dir / "case.json")
    files = _scan_files(input_dir)
    file_rows = []
    for p in files:
        rec = file_record(p)
        rec["role_guess"] = _guess_role(p, case)
        file_rows.append(rec)
    # Inspect PPTX candidates.
    decks = []
    for p in files:
        if p.suffix.lower() in (".pptx", ".potx"):
            try:
                rec = inspect_deck(p, with_shapes=False, with_text=False, with_layouts=True)
                decks.append({
                    "path": str(p), "name": p.name, "slide_count": rec["slide_count"],
                    "layout_count": rec["layout_count"], "slide_size_in": rec["slide_size_in"],
                    "theme_fonts": rec.get("theme_fonts"),
                    "layouts": [{"index": l.get("index"), "name": l["name"],
                                 "placeholders": [{"idx": ph["idx"], "type": ph["type"],
                                                   "name": ph["name"], "area_in2":
                                                   round(ph["width_in"] * ph["height_in"], 2)}
                                                  for ph in l["placeholders"]]}
                                for l in rec.get("layouts", [])],
                    "role_guess": _guess_role(p, case),
                })
            except Exception as exc:
                decks.append({"path": str(p), "name": p.name, "error": str(exc)})
    # PDF candidates.
    pdfs = []
    for p in files:
        if p.suffix.lower() == ".pdf":
            try:
                n = paper_mod.pdf_page_count(p)
            except Exception:
                n = None
            pdfs.append({"path": str(p), "name": p.name, "page_count": n,
                         "role_guess": _guess_role(p, case)})
    # Candidate constraints.
    constraints = {}
    if isinstance(case, dict):
        for key, val in _iter_kv(case):
            k = key.lower().split(".")[-1]
            if any(t in k for t in ("audience", "duration", "minute", "slide_count", "num_slides",
                                     "language", "lang", "template", "starting_deck", "target_slides")):
                constraints[key] = val
    contract = _contract_spec(case)
    keys = contract_keys(contract)
    brief = {
        "schema_version": "case-brief/1.0",
        "generated_at": now_iso(),
        "input_dir": str(input_dir.resolve()),
        "work_dir": str(work_dir.resolve()),
        "case_id": case.get("case_id") if isinstance(case, dict) else None,
        "case_keys": list(case.keys()) if isinstance(case, dict) else None,
        "task": case.get("task") if isinstance(case, dict) else None,
        "question": case.get("question") if isinstance(case, dict) else None,
        "title": case.get("title") if isinstance(case, dict) else None,
        "constraint_candidates": constraints,
        "output_contract": contract,
        "output_contract_keys": keys,
        "files": file_rows,
        "pptx_candidates": decks,
        "pdf_candidates": pdfs,
    }
    write_json(work_dir / "case_brief.json", brief)
    # Markdown brief.
    lines = ["# Case brief", "", f"- case_id: `{brief.get('case_id')}`",
             f"- input: `{brief['input_dir']}`",
             f"- task: {brief.get('task') or ''}", ""]
    if brief.get("question"):
        lines += [f"- question: {brief['question']}", ""]
    lines += ["## Output contract", ""]
    if keys:
        lines += ["| field | required | spec |", "|---|---|---|"]
        for k in keys:
            spec = k.get("spec")
            if not isinstance(spec, str):
                spec = json.dumps(spec, ensure_ascii=False)
            lines.append(f"| `{k['name']}` | {k.get('required', True)} | {spec.replace('|', '/')[:300]} |")
    else:
        lines.append("No explicit `output_contract` was found in case.json. Read task.md and use the generic result fields, then map them explicitly.")
    lines += ["", "## Files", "", "| path | bytes | guessed role |", "|---|---|---|"]
    for f in file_rows:
        lines.append(f"| `{f['path']}` | {f['bytes']} | {f.get('role_guess') or ''} |")
    lines += ["", "## PPTX candidates", ""]
    for d in decks:
        if d.get("error"):
            lines.append(f"- `{d['name']}`: **error** {d['error']}")
            continue
        lines.append(f"- `{d['name']}`: {d['slide_count']} slides, {d['layout_count']} layouts, "
                     f"{d['slide_size_in']['width']}x{d['slide_size_in']['height']} in, role guess `{d['role_guess']}`")
        for lay in d.get("layouts") or []:
            phs = ", ".join(f"{p['type']}:{p['name']}({p['area_in2']} in2)" for p in lay["placeholders"])
            lines.append(f"  - layout {lay.get('index')} `{lay['name']}`: {phs}")
    lines += ["", "## PDF candidates", ""]
    for p in pdfs:
        lines.append(f"- `{p['name']}`: {p['page_count']} pages, role guess `{p['role_guess']}`")
    lines += ["", "## Suggested workflow", "",
              "```bash",
              f"python pptforge.py paper extract <paper.pdf> --out {work_dir}/paper.json",
              f"python pptforge.py inspect-deck <template-or-deck.pptx> --out {work_dir}/deck_inspect.json --with-shapes",
              f"python pptforge.py build {work_dir}/deck_plan.json --out {work_dir}/deck_v1 --case {input_dir}/case.json --input-dir {input_dir} --label v1",
              f"python pptforge.py render {work_dir}/deck_v1/deck.pptx",
              f"python pptforge.py audit {work_dir}/deck_v1 --case {input_dir}/case.json",
              f"python pptforge.py publish {work_dir}/deck_v1 --case {input_dir}/case.json --out /app/output",
              "```", ""]
    write_text((work_dir / "case_brief.md"), "\n".join(lines) + "\n")
    _print({"brief": str(work_dir / "case_brief.md"), "json": str(work_dir / "case_brief.json"),
            "files": len(file_rows), "pptx": len(decks), "pdf": len(pdfs),
            "contract_keys": [k["name"] for k in keys]})


def _pick_layouts(decks):
    """Choose plausible layouts from the inspected candidates."""
    preferred = {}
    if not decks:
        return preferred
    deck = next((d for d in decks if not d.get("error")), None)
    if not deck:
        return preferred
    layouts = deck.get("layouts") or []

    def score(layout, want_title, content_count, want_pic=False):
        name = str(layout.get("name", "")).lower()
        types = [p["type"] for p in layout.get("placeholders") or []]
        n_content = sum(1 for t in types if t in
                        ("BODY", "OBJECT", "PICTURE", "CHART", "TABLE"))
        s = 0
        if want_title and any(t in ("TITLE", "CENTER_TITLE") for t in types):
            s += 2
        if n_content == content_count:
            s += 4
        elif n_content > content_count:
            s += 1
        if want_pic and "PICTURE" in types:
            s += 4
        if "blank" in name:
            s -= 4
        if "vertical" in name:
            s -= 4
        if "section" in name:
            s -= 2
        return s
    title_best = max(layouts, key=lambda l: score(l, True, 0), default=None) if layouts else None
    content_best = max(layouts, key=lambda l: score(l, True, 1), default=None) if layouts else None
    two_best = max(layouts, key=lambda l: score(l, True, 2), default=None) if layouts else None
    pic_best = max(layouts, key=lambda l: score(l, True, 1, want_pic=True), default=None) if layouts else None
    if title_best is not None:
        preferred["title"] = title_best.get("name")
    if content_best is not None:
        preferred["content"] = content_best.get("name")
    if two_best is not None:
        preferred["two_column"] = two_best.get("name")
    if pic_best is not None:
        preferred["picture"] = pic_best.get("name")
    return preferred


def _plan_skeleton(brief, template_name, base_name, paper_name, layout_pick):
    constraints = {}
    for k, v in (brief.get("constraint_candidates") or {}).items():
        short = k.split(".")[-1].lower()
        constraints[short] = v
    n = constraints.get("slide_count") or constraints.get("num_slides") or constraints.get(
        "target_slides") or 8
    try:
        n = int(n)
    except Exception:
        n = 8
    muted_names = ["paper.md", "table1.csv"]
    title_slide = {
        "id": "S1", "role": "title", "layout": layout_pick.get("title"),
        "title": brief.get("title") or "<one-sentence deck title>",
        "subtitle": "<authors | venue | date>",
        "notes": "<2-4 sentences: the question, the headline result, and how the talk is organised>",
        "source": {"type": "text", "page": 1,
                   "quote": "<verbatim sentence from the paper first page>",
                   "locator": "p. 1"},
    }
    body = [
        ("background", "Why this matters: <claim title>", ["<point 1>", "<point 2>", "<point 3>"]),
        ("methods", "<What the study does: claim title>", ["<design>", "<data>", "<analysis>"]),
        ("results", "<Headline result with exact value>", ["<value with unit>", "<comparison>", "<uncertainty>"]),
        ("results", "<Second result or figure>", ["<what the figure/table shows>"]),
    ]
    slides = [title_slide]
    for role, title, bullets in body:
        slides.append({
            "id": f"S{len(slides) + 1}", "role": role, "layout": layout_pick.get("content"),
            "title": title, "bullets": bullets,
            "notes": "<3-5 sentences: explain the evidence, the number, and the caveat>",
            "claims": [
                {"claim": bullets[0],
                 "source": {"type": "text", "page": 2,
                            "quote": "<verbatim sentence supporting this bullet>"}}
            ],
        })
    if base_name:
        slides[0]["layout"] = layout_pick.get("title")
    while len(slides) < n - 1:
        slides.append({
            "id": f"S{len(slides) + 1}", "role": "results",
            "layout": layout_pick.get("content"),
            "title": "<add a claim, or delete this placeholder page>",
            "bullets": ["<point>"],
            "notes": "<talk track>",
            "claims": [{"claim": "<point>",
                        "source": {"type": "text", "page": 2, "quote": "<verbatim source>"}}],
        })
    slides = slides[:max(1, n - 1)]
    slides.append({
        "id": f"S{len(slides) + 1}", "role": "limitations",
        "layout": layout_pick.get("content"),
        "title": "<what limits this conclusion>",
        "bullets": ["<boundary 1>", "<boundary 2>", "<next step>"],
        "notes": "<state the limits honestly; say what evidence would change the conclusion>",
        "claims": [{"claim": "<boundary 1>",
                    "source": {"type": "text", "page": 3, "quote": "<verbatim limitations sentence>"}}],
    })
    plan = {
        "schema_version": "slide-plan/1.0",
        "case_id": brief.get("case_id") or "<copied verbatim>",
        "mode": "edit" if base_name else "build",
        "title": brief.get("title") or "<deck title>",
        "constraints": constraints or {"slide_count": n,
                                        "language": constraints.get("language") or "en"},
        "slides": [] if base_name else slides,
        "operations": [],
        "uncertainties": [],
        "limitations": [],
    }
    if paper_name:
        plan["paper"] = paper_name
        plan["paper_json"] = "paper.json"
    if template_name:
        plan["template"] = template_name
    if base_name:
        # Editing a starting deck: enumerate its actual pages and copy their real
        # titles so the agent edits rather than inventing a new structure.
        base_info = None
        for d in (brief.get("pptx_candidates") or []):
            if d.get("name") == base_name and not d.get("error"):
                base_info = d
                break
        base_slides = (base_info or {}).get("slides") or []
        if not base_slides:
            try:
                from pptlib.inspect import inspect_deck as _inspect
                base_path = next((f.get("path") for f in (brief.get("files") or [])
                                  if Path(f.get("path", "")).name == base_name), None)
                if base_path:
                    rec = _inspect(base_path, with_shapes=False, with_text=True,
                                   with_layouts=False)
                    base_slides = rec.get("slides") or []
            except Exception:
                base_slides = []
        ops = []
        for i, s in enumerate(base_slides, 1):
            ops.append({
                "action": "keep", "base_index": i, "role": "<title|background|methods|results|limitations|conclusion>",
                "title": s.get("title") or "<kept page title>",
                "source": {"type": "text", "page": 1,
                           "quote": "<verbatim sentence that supports this kept page>"},
            })
        if not ops:
            ops = [{"action": "keep", "base_index": 1,
                    "source": {"type": "text", "page": 1,
                               "quote": "<verbatim sentence that supports this kept page>"}}]
        plan["operations"] = ops
        plan["base_deck"] = base_name
        plan["keep_unlisted"] = True
    else:
        plan["slides"] = slides
    return plan


def _is_input_file(path_str, input_dir):
    try:
        p = Path(path_str).resolve()
    except Exception:
        return False
    try:
        p.relative_to(input_dir)
        return True
    except Exception:
        return False


def cmd_scaffold(args):
    input_dir = Path(args.input or "/input").resolve()
    work_dir = Path(args.work or "/app/work").resolve()
    work_dir.mkdir(parents=True, exist_ok=True)
    brief_path = work_dir / "case_brief.json"
    if brief_path.exists():
        brief = read_json(brief_path)
    else:
        cmd_discover(argparse.Namespace(input=str(input_dir), work=str(work_dir)))
        brief = read_json(brief_path)
    template = None
    base = None
    paper_md = None
    paper_pdf = None
    input_str = str(input_dir)
    input_candidates = [d for d in (brief.get("pptx_candidates") or [])
                        if not d.get("error") and _is_input_file(d.get("path", ""), input_dir)]
    for d in input_candidates:
        role = d.get("role_guess")
        if role == "template" and template is None:
            template = d
        elif role == "starting_deck" and base is None:
            base = d
    # A deck inside the input directory that already has slides is a starting deck.
    if base is None:
        for d in sorted(input_candidates, key=lambda x: x.get("slide_count") or 0):
            if (d.get("slide_count") or 0) > 0 and d is not template:
                base = d
                break
    for p in brief.get("files") or []:
        if not _is_input_file(p.get("path", ""), input_dir):
            continue
        name = Path(p.get("path", "")).name
        if name.lower() in ("paper.md", "paper.txt"):
            paper_md = name
        elif Path(name).suffix.lower() == ".pdf" and paper_pdf is None:
            paper_pdf = name
    decks = [d for d in (brief.get("pptx_candidates") or [])
             if _is_input_file(d.get("path", ""), input_dir)]
    layout_pick = _pick_layouts(decks)
    template_name = template.get("name") if template else None
    base_name = base.get("name") if base else None
    plan = _plan_skeleton(brief, template_name, base_name, paper_md or paper_pdf, layout_pick)
    out_path = Path(args.out or (work_dir / "deck_plan.json"))
    out_path.parent.mkdir(parents=True, exist_ok=True)
    write_json(out_path, plan)
    _print({
        "out": str(out_path), "mode": plan["mode"],
        "template": template_name, "starting_deck": base_name,
        "layouts": layout_pick,
        "slides": len(plan.get("slides") or []),
        "operations": len(plan.get("operations") or []),
        "note": "Fill every <placeholder>, delete unused pages, then run plan-check.",
    })


def cmd_run(args):
    """One-shot discover -> build -> render -> audit -> publish with honest stop conditions."""
    input_dir = Path(args.input or "/input").resolve()
    work_dir = Path(args.work or "/app/work").resolve()
    out_dir = Path(args.out or "/app/output").resolve()
    steps = []
    state = {"status": "running", "steps": steps}
    work_dir.mkdir(parents=True, exist_ok=True)
    plan_path = Path(args.plan).resolve() if args.plan else None

    def step(name, fn):
        try:
            value = fn()
            steps.append({"step": name, "status": "ok"})
            return value
        except Exception as exc:
            steps.append({"step": name, "status": "failed",
                          "error": f"{type(exc).__name__}: {exc}"})
            state["status"] = "failed"
            raise

    try:
        if plan_path is None:
            step("discover", lambda: cmd_discover(argparse.Namespace(input=str(input_dir), work=str(work_dir))))
            plan_path = work_dir / "deck_plan.json"
            step("scaffold", lambda: cmd_scaffold(argparse.Namespace(
                input=str(input_dir), work=str(work_dir), out=str(plan_path))))
        check = None
        if not args.skip_plan_check:
            check = plan_check_obj(plan_path, str(input_dir))
            steps.append({"step": "plan-check", "status": "ok" if not check["errors"] else "failed",
                          "errors": check["errors"], "warnings": check["warnings"]})
            if check["errors"]:
                raise SystemExit("plan-check found errors; fix the plan first")
        deck_dir = work_dir / (args.label and f"deck_{args.label}" or "deck_v1")
        if deck_dir.exists() and any(deck_dir.iterdir()):
            raise SystemExit(f"version directory is not empty: {deck_dir}")
        step("build", lambda: build_deck(plan_path, deck_dir, case_path=str(input_dir / "case.json")
                                         if (input_dir / "case.json").exists() else None,
                                         input_dir=str(input_dir),
                                         label=args.label or "v1",
                                         note=args.note or "one-shot run"))
        step("render", lambda: render_mod.render_deck(deck_dir / "deck.pptx", deck_dir,
                                                     dpi=args.dpi))
        report = step("audit", lambda: audit_deck(deck_dir,
                                                   case_path=str(input_dir / "case.json")
                                                   if (input_dir / "case.json").exists() else None))
        step("publish", lambda: publish_deck(
            deck_dir, str(input_dir / "case.json") if (input_dir / "case.json").exists() else None,
            out_dir, contract_values_path=args.contract_values, history_dirs=None))
        state["status"] = "ok"
        result = {"status": report.get("status"),
                  "audit": report.get("summary"),
                  "deck_dir": str(deck_dir), "output_dir": str(out_dir),
                  "plan": str(plan_path), "steps": steps}
        _print(result)
        if report.get("status") == "failed":
            raise SystemExit(1)
    except SystemExit:
        write_json(work_dir / "run_status.json", state)
        raise
    except Exception as exc:
        state["error"] = f"{type(exc).__name__}: {exc}"
        write_json(work_dir / "run_status.json", state)
        _print(state)
        raise SystemExit(1)


def cmd_inspect_deck(args):
    deck = Path(args.deck)
    if deck.is_dir():
        deck = deck / "deck.pptx"
    data = inspect_deck(deck, with_shapes=args.with_shapes, with_text=args.with_text,
                        with_layouts=not args.no_layouts)
    if args.out:
        path = Path(args.out)
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        summary = {
            "out": str(path), "slide_count": data.get("slide_count"),
            "layout_count": data.get("layout_count"),
            "slide_size_in": data.get("slide_size_in"),
            "theme_fonts": data.get("theme_fonts"),
            "fonts_missing": (data.get("fonts") or {}).get("missing"),
            "slides": [{"index": s["index"], "title": s["title"], "layout": s["layout"],
                        "pictures": s["pictures"], "tables": s["tables"], "charts": s["charts"]}
                       for s in data.get("slides", [])],
        }
        _print(summary)
    else:
        _print(data)


def cmd_paper(args):
    sub = args.paper_command
    if sub == "extract":
        rec = paper_mod.extract_paper(args.path, args.out, text_override=args.text)
        _print({"out": str(args.out), "pages": rec["page_count"], "extractor": rec["extractor"],
                "chars": sum(p["chars"] for p in rec["pages"])})
    elif sub == "page":
        bbox = [float(v) for v in args.bbox.split(",")] if args.bbox else None
        bp = [float(v) for v in args.bbox_points.split(",")] if args.bbox_points else None
        rec = paper_mod.render_page(args.path, args.page, args.out, dpi=args.dpi,
                                    bbox=bbox, bbox_points=bp)
        _print(rec)
    elif sub == "pages":
        recs = paper_mod.render_pages(args.path, args.out, pages=args.pages, dpi=args.dpi)
        _print({"out": str(args.out), "pages": len(recs), "results": recs})
    elif sub == "crop":
        bbox = [float(v) for v in args.bbox.split(",")]
        rec = paper_mod.crop_image(args.path, args.out, bbox)
        _print(rec)
    elif sub == "info":
        p = Path(args.path)
        if p.suffix.lower() == ".pdf":
            _print({"path": str(p), "page_count": paper_mod.pdf_page_count(p)})
        else:
            _print(paper_mod.image_info(p))
    else:
        raise SystemExit("unknown paper command")


def cmd_build(args):
    try:
        res = build_deck(args.plan, args.out, template=args.template, base=args.base,
                         case_path=args.case, input_dir=args.input_dir, label=args.label,
                         note=args.note, overwrite=args.overwrite)
        _print(res)
    except Exception as exc:
        _print({"status": "failed", "error": f"{type(exc).__name__}: {exc}"})
        raise SystemExit(1)


def cmd_render(args):
    target = Path(args.deck)
    out_dir = Path(args.out) if args.out else None
    pf = target / "deck.pptx" if target.is_dir() else target
    manifest = render_mod.render_deck(pf, out_dir or pf.parent, dpi=args.dpi,
                                     existing_pdf=args.existing_pdf, to_png=not args.no_png,
                                     renderer=args.renderer, force=args.force,
                                     existing_png_dir=args.existing_png_dir)
    _print({
        "status": manifest.get("status"), "renderer": manifest.get("renderer"),
        "pdf": manifest.get("pdf"), "page_count": manifest.get("page_count"),
        "slide_count": manifest.get("slide_count"),
        "page_count_matches": manifest.get("page_count_matches"),
        "png": (manifest.get("png") or {}).get("count"),
        "warnings": manifest.get("warnings"), "errors": manifest.get("errors"),
        "manifest": str(Path(out_dir or pf.parent) / "render_manifest.json"),
    })
    if manifest.get("status") == "failed":
        raise SystemExit(1)


def cmd_audit(args):
    report = audit_deck(args.deck, case_path=args.case, paper_json=args.paper_json,
                        strict=args.strict)
    _print({
        "status": report.get("status"), "summary": report.get("summary"),
        "errors": report.get("errors"), "warnings": report.get("warnings"),
        "report": str(Path(args.deck) / "audit_report.json"),
    })
    if args.strict and report.get("summary", {}).get("errors", 0):
        raise SystemExit(1)


def cmd_publish(args):
    rename = {}
    if args.rename:
        for pair in args.rename.split(","):
            if "=" in pair:
                a, b = pair.split("=", 1)
                rename[a.strip()] = b.strip()
    res = publish_deck(args.deck, args.case, args.out,
                       contract_values_path=args.contract_values,
                       history_dirs=args.history, copy_sources=not args.no_copy_sources,
                       auto_render=not args.no_auto_render, rename_map=rename,
                       run_audit=not args.no_audit)
    _print(res)
    if res.get("status") in ("failed", "error"):
        raise SystemExit(1)


def cmd_diff(args):
    d = diff_decks(args.old, args.new, args.out_json, args.out_md)
    _print({"added": d["summary"]["added"], "removed": d["summary"]["removed"],
            "modified": d["summary"]["modified"], "moved": d["summary"]["moved"],
            "theme_preserved": d["theme_preserved"]})


def cmd_history(args):
    d = history_record(args.dirs, args.out, args.out_md)
    _print({"versions": len(d.get("versions", [])), "diffs": len(d.get("diffs", [])),
            "out": str(args.out)})


def cmd_fonts(args):
    _print(font_report(args.deck))


def cmd_env(args):
    packages = {}
    for name in ("pptx", "PIL", "lxml", "numpy", "pandas", "docx", "openpyxl", "fitz", "pypdf"):
        try:
            packages[name] = bool(importlib.util.find_spec(name))
        except Exception:
            packages[name] = False
    tools = {name: find_executable([name]) for name in
             ("soffice", "libreoffice", "pdftotext", "pdftoppm", "pdfinfo", "pdffonts",
              "mutool", "powershell", "fc-list", "git")}
    fonts_avail, method = available_fonts()
    _print({
        "version": SCRIPT_VERSION,
        "python": sys.version.split()[0],
        "platform": platform.platform(),
        "executable": sys.executable,
        "packages": packages,
        "tools": tools,
        "font_availability": {"method": method, "known": fonts_avail is not None,
                              "count": len(fonts_avail) if fonts_avail else None},
        "cwd": str(Path.cwd()),
    })


def plan_check_obj(plan_path, input_dir=None):
    args = argparse.Namespace(plan=str(plan_path), input_dir=input_dir)
    plan_path = Path(plan_path).resolve()
    errors = []
    warnings = []
    plan = read_json(plan_path)
    if not isinstance(plan, dict):
        errors.append("plan must be a JSON object")
        plan = {}
    bases = [plan_path.parent, Path(input_dir).resolve() if input_dir else plan_path.parent,
             Path.cwd()]
    mode = plan.get("mode") or ("edit" if plan.get("base_deck") or plan.get("operations") else "build")
    if mode not in ("build", "edit"):
        errors.append(f"unknown mode: {mode}")
    slides = plan.get("slides") if isinstance(plan.get("slides"), list) else []
    operations = plan.get("operations") if isinstance(plan.get("operations"), list) else []
    if not slides and not operations:
        errors.append("plan has neither slides nor operations")
    for key in ("template", "base_deck", "paper"):
        if plan.get(key):
            from pptlib.build import resolve_path
            p = resolve_path(plan[key], bases)
            if not p.exists():
                errors.append(f"{key} does not exist: {p}")
    if mode == "edit" and not plan.get("base_deck") and not any(op.get("base_index") for op in operations):
        warnings.append("edit mode is recommended to declare base_deck")

    def check_evidence(s, label):
        if not isinstance(s, dict):
            return
        if isinstance(s.get("visual"), str):
            warnings.append(f"{label}: visual was a string (use {{'path': ...}})")
        vis = s.get("visual") if isinstance(s.get("visual"), dict) else None
        if vis and vis.get("path") and not vis.get("pdf"):
            from pptlib.build import resolve_path
            p = resolve_path(vis["path"], bases)
            if not p.exists():
                warnings.append(f"{label}: visual path not found: {p}")
        if not (s.get("source") or s.get("sources") or s.get("claims") or s.get("evidence")):
            if (s.get("role") or "content") not in ("title", "section", "thankyou", "references"):
                warnings.append(f"{label}: no source/claims/evidence declared")
        if not s.get("notes"):
            warnings.append(f"{label}: no speaker notes declared")
        if isinstance(s.get("bullets"), str):
            warnings.append(f"{label}: bullets is a string; prefer a list")
        for field, value in s.items():
            if isinstance(value, str) and ("<" in value and ">" in value):
                errors.append(f"{label}.{field} still contains an unfilled placeholder")
                break

    for i, s in enumerate(slides, 1):
        check_evidence(s, f"slide {i}")
    for i, op in enumerate(operations, 1):
        check_evidence(op, f"operation {i}")
    for i, s in enumerate(slides, 1):
        if isinstance(s, dict) and not s.get("title"):
            warnings.append(f"slide {i}: no title")

    def check_visual(s, label):
        if not isinstance(s, dict):
            return
        for side in ("left", "right"):
            if isinstance(s.get(side), dict):
                check_visual(s[side], label + "." + side)
        if isinstance(s.get("table"), dict):
            t = s["table"]
            if not t.get("data_path") and not (t.get("columns") and (t.get("rows") or t.get("data"))):
                warnings.append(f"{label}: table lacks columns/rows or data_path")
        if isinstance(s.get("chart"), dict):
            c = s["chart"]
            if not (c.get("series") or c.get("data_path")):
                warnings.append(f"{label}: chart lacks series/data_path")
    for i, s in enumerate(slides, 1):
        check_visual(s, f"slide {i}")
    for i, op in enumerate(operations, 1):
        check_visual(op, f"operation {i}")
    return {"ok": not errors, "errors": errors, "warnings": warnings,
            "slides": len(slides), "operations": len(operations), "mode": mode}


def cmd_plan_check(args):
    result = plan_check_obj(args.plan, args.input_dir)
    _print(result)


def cmd_contract(args):
    case = _read_case(args.case)
    contract = _contract_spec(case)
    keys = contract_keys(contract)
    out = {"case_id": case.get("case_id") if isinstance(case, dict) else None,
           "contract_found": bool(contract), "keys": keys}
    if args.result and Path(args.result).exists():
        result = read_json(args.result)
        out["check"] = contract_report(result, case)
    _print(out)


def cmd_auto(args):
    """`pptforge.py auto run`: build a content-rich plan from the real inputs and run the chain."""
    try:
        result = auto_mod.run_auto(args)
        _print(result)
        if result.get("status") == "ok":
            sys.exit(0)
        sys.exit(1)
    except SystemExit:
        raise
    except Exception as exc:
        if os.environ.get("SLIDELEDGER_DEBUG"):
            import traceback
            traceback.print_exc()
        sys.stderr.write(f"error: {type(exc).__name__}: {exc}\n")
        sys.exit(2)


def build_parser():
    p = argparse.ArgumentParser(prog="pptforge", description="SlideLedger academic deck toolkit")
    p.add_argument("--version", action="version", version=SCRIPT_VERSION)
    sub = p.add_subparsers(dest="command", required=True)
    d = sub.add_parser("discover", help="scan a case input directory and write case_brief.md/json")
    d.add_argument("--input", default=None)
    d.add_argument("--work", default=None)
    d.set_defaults(func=cmd_discover)
    sc = sub.add_parser("scaffold", help="generate a plan skeleton from the real case inputs")
    sc.add_argument("--input", default=None)
    sc.add_argument("--work", default=None)
    sc.add_argument("--out", default=None)
    sc.set_defaults(func=cmd_scaffold)
    rn = sub.add_parser("run", help="one-shot discover/build/render/audit/publish")
    rn.add_argument("--input", default=None)
    rn.add_argument("--work", default=None)
    rn.add_argument("--out", default=None)
    rn.add_argument("--plan", default=None)
    rn.add_argument("--label", default=None)
    rn.add_argument("--note", default=None)
    rn.add_argument("--dpi", type=int, default=110)
    rn.add_argument("--contract-values", default=None)
    rn.add_argument("--skip-plan-check", action="store_true")
    rn.set_defaults(func=cmd_run)
    i = sub.add_parser("inspect-deck", help="inspect layouts, placeholders, slides and fonts")
    i.add_argument("deck")
    i.add_argument("--out", default=None)
    i.add_argument("--with-shapes", action="store_true")
    i.add_argument("--with-text", action="store_true")
    i.add_argument("--no-layouts", action="store_true")
    i.set_defaults(func=cmd_inspect_deck)
    ppr = sub.add_parser("paper", help="paper extraction and figure rendering")
    psub = ppr.add_subparsers(dest="paper_command", required=True)
    ex = psub.add_parser("extract", help="extract pages to JSON/TXT")
    ex.add_argument("path")
    ex.add_argument("--out", required=True)
    ex.add_argument("--text", default=None, help="externally extracted text file to use instead of PDF parsing")
    ex.set_defaults(func=cmd_paper)
    pg = psub.add_parser("page", help="render/crop one page to PNG")
    pg.add_argument("path")
    pg.add_argument("page", type=int)
    pg.add_argument("--out", required=True)
    pg.add_argument("--dpi", type=int, default=150)
    pg.add_argument("--bbox", default=None, help="fractional crop x0,y0,x1,y1")
    pg.add_argument("--bbox-points", default=None, help="PDF point crop x0,y0,x1,y1")
    pg.set_defaults(func=cmd_paper)
    pgs = psub.add_parser("pages", help="render several pages to PNGs")
    pgs.add_argument("path")
    pgs.add_argument("--out", required=True)
    pgs.add_argument("--pages", default=None, help="e.g. 1,3,5-7")
    pgs.add_argument("--dpi", type=int, default=120)
    pgs.set_defaults(func=cmd_paper)
    cr = psub.add_parser("crop", help="crop an image by fractional bbox")
    cr.add_argument("path")
    cr.add_argument("--out", required=True)
    cr.add_argument("--bbox", required=True)
    cr.set_defaults(func=cmd_paper)
    inf = psub.add_parser("info", help="image/PDF information")
    inf.add_argument("path")
    inf.set_defaults(func=cmd_paper)
    b = sub.add_parser("build", help="build or edit a PPTX from a plan")
    b.add_argument("plan")
    b.add_argument("--out", required=True)
    b.add_argument("--template", default=None)
    b.add_argument("--base", default=None)
    b.add_argument("--case", default=None)
    b.add_argument("--input-dir", default=None)
    b.add_argument("--label", default=None)
    b.add_argument("--note", default=None)
    b.add_argument("--overwrite", action="store_true")
    b.set_defaults(func=cmd_build)
    r = sub.add_parser("render", help="render PPTX to PDF and PNG previews")
    r.add_argument("deck")
    r.add_argument("--out", default=None)
    r.add_argument("--dpi", type=int, default=110)
    r.add_argument("--existing-pdf", default=None)
    r.add_argument("--existing-png-dir", default=None,
                   help="use PNGs produced by the harness/pdf renderer instead of converting the PDF")
    r.add_argument("--no-png", action="store_true")
    r.add_argument("--renderer", default="auto", choices=["auto", "soffice", "libreoffice", "powerpoint"])
    r.add_argument("--force", action="store_true")
    r.set_defaults(func=cmd_render)
    a = sub.add_parser("audit", help="audit evidence, text, render and contract")
    a.add_argument("deck")
    a.add_argument("--case", default=None)
    a.add_argument("--paper-json", default=None)
    a.add_argument("--strict", action="store_true")
    a.set_defaults(func=cmd_audit)
    pub = sub.add_parser("publish", help="copy final artifacts to output dir and map output_contract")
    pub.add_argument("deck")
    pub.add_argument("--case", default=None)
    pub.add_argument("--out", required=True)
    pub.add_argument("--contract-values", default=None)
    pub.add_argument("--history", nargs="*", default=None)
    pub.add_argument("--no-copy-sources", action="store_true")
    pub.add_argument("--no-auto-render", action="store_true")
    pub.add_argument("--no-audit", action="store_true")
    pub.add_argument("--rename", default=None, help="e.g. deck.pptx=slides.pptx,deck.pdf=slides.pdf")
    pub.set_defaults(func=cmd_publish)
    df = sub.add_parser("diff", help="diff two decks")
    df.add_argument("old")
    df.add_argument("new")
    df.add_argument("--out-json", default=None)
    df.add_argument("--out-md", default=None)
    df.set_defaults(func=cmd_diff)
    h = sub.add_parser("history", help="aggregate version records and diffs")
    h.add_argument("dirs", nargs="+")
    h.add_argument("--out", required=True)
    h.add_argument("--out-md", default=None)
    h.set_defaults(func=cmd_history)
    f = sub.add_parser("fonts", help="report font availability for a deck")
    f.add_argument("deck")
    f.set_defaults(func=cmd_fonts)
    e = sub.add_parser("env", help="show runtime and renderer availability")
    e.set_defaults(func=cmd_env)
    pc = sub.add_parser("plan-check", help="validate a deck plan before building")
    pc.add_argument("plan")
    pc.add_argument("--input-dir", default=None)
    pc.set_defaults(func=cmd_plan_check)
    co = sub.add_parser("contract", help="show required output_contract fields")
    co.add_argument("case")
    co.add_argument("--result", default=None)
    co.set_defaults(func=cmd_contract)
    au = sub.add_parser("auto", help="generate a content-rich plan from the paper and run the full chain")
    au.add_argument("--input", default=None)
    au.add_argument("--work", default=None)
    au.add_argument("--out", default=None)
    au.add_argument("--label", default=None)
    au.add_argument("--plan-only", action="store_true", help="stop after writing the plan")
    au.set_defaults(func=cmd_auto)
    return p


def main(argv=None):
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        args.func(args)
    except SystemExit:
        raise
    except Exception as exc:
        if os.environ.get("SLIDELEDGER_DEBUG"):
            import traceback
            traceback.print_exc()
        sys.stderr.write(f"error: {type(exc).__name__}: {exc}\n")
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
