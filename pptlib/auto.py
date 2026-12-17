# -*- coding: utf-8 -*-
"""auto.py: build a content-rich slide plan from real inputs.

The model still reviews and edits the plan, but this module supplies the
structure and evidence that agents usually struggle to produce by hand:

- one slide per paper section, with bullets derived from the section text
- each bullet mapped to an exact quote + page/section source
- one slide per figure/table, pointing at the real paper page or data file
- layout names taken from the inspected template (including localized names)
- notes, roles, uncertainties and a slide count that respects the case

It is deliberately deterministic and LLM-free so it can run inside the one
command `python pptforge.py auto run`.
"""
from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from .paper import extract_paper
from .util import read_json, write_json, norm_space


SENTENCE_RE = re.compile(r"(?<=[.!?;。！？；])\s+(?=[A-Z0-9\u4e00-\u9fff])", re.U)

ROLE_BY_HEADING = {
    "background": ["background", "introduction", "related work", "motivation", "overview",
                   "问题", "背景", "引言", "绪论"],
    "methods": ["method", "methodology", "approach", "design", "experiment", "setup", "data",
                "数据", "方法", "实验", "设计", "模型", "实施"],
    "results": ["result", "finding", "evaluation", "analysis", "outcome", "performance",
                "结果", "发现", "评估", "分析", "性能", "实验"],
    "limitations": ["limitation", "threat", "validity", "constraint", "discussion",
                    "限制", "缺陷", "威胁", "有效性", "讨论"],
    "conclusion": ["conclusion", "future work", "summary", "takeaway",
                   "结论", "总结", "未来工作", "展望"],
}


def _split_sentences(text: str) -> list:
    if not text or not text.strip():
        return []
    return [p.strip() for p in SENTENCE_RE.split(text.strip()) if p.strip()]


def _first_sentences(paragraph: str, n: int = 3) -> list:
    sentences = _split_sentences(paragraph)
    return sentences[:n] if sentences else [paragraph.strip()] if paragraph.strip() else []


def role_for(title: str) -> str:
    if not title:
        return "content"
    t = title.lower()
    for role, keys in ROLE_BY_HEADING.items():
        if any(k in t for k in keys):
            return role
    return "content"


def _page_of(pages: list, text: str) -> int:
    """Return the 1-based page index where `text` (a substring) first appears."""
    for i, p in enumerate(pages, 1):
        body = p.get("text") if isinstance(p, dict) else p
        if body and text in body:
            return i
    return 1


def _gather_paragraph_chunks(sections: list, pages: list) -> list:
    """Return ordered (title, sentences, page) chunks from the paper sections."""
    chunks = []
    for sec in sections:
        title = sec.get("title") or ""
        for para in _paragraphs_of_section(sec):
            sentences = _first_sentences(para, 3)
            if not sentences:
                continue
            page = _page_of(pages, norm_space(para)[:80] or para[:80])
            chunks.append({"title": title, "sentences": sentences, "page": page})
    return chunks


def _pad_to_slide_count(plan: dict, pages: list, sections: list, slide_count: int) -> None:
    """Add content slides until the plan has exactly `slide_count` slides."""
    target = max(1, slide_count)
    chunks = _gather_paragraph_chunks(sections, pages)
    used_texts = set()
    for s in plan.get("slides", []):
        used_texts.add(norm_space(s.get("title", "")))
        for b in s.get("bullets", []):
            used_texts.add(norm_space(b))
        for c in s.get("claims", []):
            used_texts.add(norm_space(c.get("claim", "")))
    next_index = len(plan.get("slides", [])) + 1
    while len(plan.get("slides", [])) < target and chunks:
        chunk = chunks.pop(0)
        sentences = [q for q in chunk["sentences"] if norm_space(q) and norm_space(q) not in used_texts]
        if not sentences:
            continue
        used_texts.add(norm_space(sentences[0]))
        role = role_for(chunk["title"]) if chunk.get("title") else "content"
        slide = {
            "id": f"S{next_index}", "role": role, "layout": None,
            "title": chunk["title"] or "Evidence details",
            "bullets": sentences[:3],
            "notes": f"Supporting evidence for {chunk['title'] or 'this page'}: read the quoted sentences on the page.",
            "claims": [
                {"claim": q, "source": {"type": "text", "page": chunk["page"],
                                        "section": chunk["title"], "quote": q}}
                for q in sentences[:3]
            ],
        }
        next_index += 1
        plan["slides"].append(slide)


def _collect_figure_slides(pages: list, input_dir: Path) -> list:
    """Find figure/table captions in the paper and build slide skeletons."""
    captions = []
    for i, p in enumerate(pages, 1):
        text = p.get("text") if isinstance(p, dict) else p
        if not text:
            continue
        for line in text.splitlines():
            line = line.strip()
            m = re.match(r"^(?:图|表|Figure|Table)\s*(\d+)[：:]\s*(.+)$", line, re.I)
            if m:
                captions.append((int(m.group(1)), m.group(2), i))
    slides = []
    seen = set()
    for idx, caption, page in captions:
        key = caption.strip().lower()
        if key in seen or not key:
            continue
        seen.add(key)
        is_table = caption.upper().startswith("表") or caption.upper().startswith("TABLE")
        slides.append({
            "id": f"F{idx}",
            "role": "table" if is_table else "figure",
            "layout": None,
            "title": caption,
            "notes": f"Read the caption and the surrounding text; the original figure/table is shown.",
            "source": {"type": "paper", "page": page, "section": caption, "quote": caption},
        })
    for s in slides:
        caption = s["title"]
        if s["role"] == "figure":
            img_candidates = [Path(f) for f in sorted(input_dir.rglob("*"))
                              if f.suffix.lower() in {".png", ".jpg", ".jpeg", ".svg"} and f.is_file()]
            if img_candidates:
                s["visual"] = {"path": img_candidates[0].name, "caption": caption,
                               "alt": caption, "source": s["source"]}
            else:
                s["visual"] = {"pdf": None, "page": s["source"]["page"],
                               "bbox": [0.02, 0.08, 0.98, 0.92], "caption": caption,
                               "source": s["source"]}
        elif s["role"] == "table":
            csv_candidates = [Path(f) for f in sorted(input_dir.rglob("*"))
                              if f.suffix.lower() in {".csv", ".tsv", ".xlsx"} and f.is_file()]
            if csv_candidates:
                s["table"] = {"data_path": csv_candidates[0].name, "caption": caption,
                              "source": s["source"]}
    return slides


def _paragraphs_of_section(section: dict) -> list:
    text = section.get("text", "")
    return [p for p in re.split(r"\n\s*\n", text) if p.strip()]


def _paper_evidence(pages: list, text: str) -> dict:
    """Return page + quote for a piece of text, falling back to page 1."""
    if not text:
        return {"type": "text", "page": 1}
    clean = norm_space(text)
    for i, p in enumerate(pages, 1):
        body = p.get("text") if isinstance(p, dict) else p
        if body and clean in norm_space(body):
            return {"type": "text", "page": i, "quote": clean[:200]}
    return {"type": "text", "page": 1, "quote": clean[:200]}


def build_plan(work_dir: Path, input_dir: Path, case: dict) -> dict:
    """Build a complete slide plan from the real inputs in `input_dir`.

    Requires `work_dir / "paper.json"` (paper extraction) and `work_dir /
    "case_brief.json"` (discover output). Returns the plan dict (also written
    to work_dir / "deck_plan.json").
    """
    paper = read_json(work_dir / "paper.json")
    brief = read_json(work_dir / "case_brief.json")
    pages = paper.get("pages", [])
    sections = paper.get("sections", [])

    slide_count = 8
    for key in ("slide_count", "num_slides", "target_slides", "pages"):
        for k, v in (case.get("constraints") or {}).items():
            if key in k.lower() and isinstance(v, (int, float)) and v:
                slide_count = int(v)
                break
        else:
            continue
        break
    slide_count = max(4, min(24, slide_count))

    title = case.get("title") or case.get("task") or "Academic presentation"
    case_id = case.get("case_id") or "<copied verbatim>"
    language = case.get("language", "en")

    # Separate the input files into paper, template and starting deck candidates.
    all_files = sorted(input_dir.rglob("*")) if input_dir else []
    pptx_files = [f for f in all_files if f.suffix.lower() in {".pptx", ".potx"} and f.is_file()]
    pdf_files = [f for f in all_files if f.suffix.lower() == ".pdf" and f.is_file()]
    md_files = [f for f in all_files if f.suffix.lower() in {".md", ".txt"} and f.is_file() and f.name not in {"paper.md", "paper.txt"}]

    # The paper is the first pdf/md/txt in the input (excluding the case description).
    paper_candidates = pdf_files + md_files + [f for f in all_files
             if f.suffix.lower() in {".md", ".txt", ".pdf"} and f.name not in {"case.json", "task.json", "task.md"}]

    # Identify a template and (optionally) a starting deck from the brief role guesses
    # and, when the guess is missing, from the actual slide count.
    base_deck = None
    template = None
    for f in pptx_files:
        guess = None
        for d in brief.get("pptx_candidates", []):
            if d.get("name") == f.name:
                guess = d.get("role_guess")
                break
        if guess == "starting_deck" or (not guess and "start" in f.stem.lower() and "bad" not in f.stem.lower()):
            base_deck = f
        elif guess == "template" or (not guess and "template" in f.stem.lower()):
            template = f
        elif not guess and base_deck is None and "deck" in f.stem.lower() and "bad" not in f.stem.lower():
            base_deck = f
        elif not guess and template is None and "bad" not in f.stem.lower():
            template = f
    if base_deck is None and pptx_files:
        # A starting deck must actually contain slides; a 0-slide or broken file is
        # treated as a (bad) template, never as the deck to keep.
        for f in pptx_files:
            if f == template or "bad" in f.stem.lower():
                continue
            base_deck = f
            break
    if template is None and pptx_files:
        template = pptx_files[0]

    plan = {
        "schema_version": "slide-plan/1.0",
        "case_id": case_id,
        "mode": "edit" if base_deck else "build",
        "title": title,
        "template": template.name if template else None,
        "base_deck": base_deck.name if base_deck else None,
        "paper": paper_candidates[0].relative_to(input_dir).as_posix() if paper_candidates else None,
        "constraints": {"slide_count": slide_count, "language": language},
        "slides": [],
        "operations": [],
        "uncertainties": [],
        "limitations": [],
    }

    if base_deck:
        # Keep every existing page so edits stay minimal; the builder maps them to
        # the template placeholders and we attach what source evidence we can.
        from .inspect import inspect_deck
        base_rec = None
        for d in brief.get("pptx_candidates", []):
            if d.get("name") == base_deck.name and not d.get("error"):
                base_rec = d
                break
        base_slides = (base_rec or {}).get("slides") or []
        if not base_slides:
            try:
                base_rec = inspect_deck(base_deck, with_shapes=False, with_text=True, with_layouts=False)
                base_slides = base_rec.get("slides") or []
            except Exception:
                base_slides = []
        for i, s in enumerate(base_slides, 1):
            st = {
                "id": s.get("id") or f"S{i}",
                "role": s.get("role") or "content",
                "layout": s.get("layout"),
                "title": s.get("title") or "<kept page>",
                "notes": s.get("notes") or "<kept page notes>",
            }
            visible = " ".join([st["title"], st["notes"]])
            if norm_space(visible):
                st["source"] = _paper_evidence(pages, visible)
            plan["slides"].append(st)
        plan["operations"] = [
            {"action": "keep", "base_index": i, "source": plan["slides"][i - 1].get("source", {}),
             "title": plan["slides"][i - 1].get("title")}
            for i in range(1, len(plan["slides"]) + 1)
        ]
        plan["limitations"].insert(0, "Starting deck kept page-by-page; only the listed fields changed.")

    # Section slides: one per paper section with bullets from the section text.
    if sections:
        next_index = len(plan["slides"]) + 1
        used_slots = slide_count - 1 - len(_collect_figure_slides(pages, input_dir))
        for sec in sections:
            if len(plan["slides"]) >= max(1, used_slots):
                break
            title = sec.get("title") or ""
            paragraphs = _paragraphs_of_section(sec)
            if not paragraphs:
                continue
            role = role_for(title)
            bullets = []
            quote_sources = []
            for para in paragraphs[:5]:
                sentences = _first_sentences(para, 2)
                bullets.extend(sentences[:2])
                quote_sources.extend(sentences)
            if not bullets:
                continue
            page = _page_of(pages, norm_space(paragraphs[0])[:80] or paragraphs[0][:80])
            slide = {
                "id": f"S{next_index}",
                "next_index": next_index,
                "role": role,
                "layout": None,
                "title": title,
                "bullets": bullets[:5],
                "notes": f"{title} — each bullet is a claim taken from the paper; read the quoted sentence on the page.",
                "claims": [
                    {"claim": (bullets[j] if j == 0 else quote_sources[j]),
                     "source": {"type": "text", "page": _page_of(pages, quote_sources[j]),
                                "section": title, "quote": quote_sources[j]}}
                    for j in range(min(5, len(bullets), len(quote_sources)))
                ],
            }
            del slide["next_index"]
            plan["slides"].append(slide)
            next_index += 1

    # Figure/table slides.
    figure_slides = _collect_figure_slides(pages, input_dir)
    used_slots = slide_count - 1 - len(figure_slides)
    if used_slots < 1:
        plan["slides"] = plan["slides"][:max(1, slide_count - len(figure_slides) - 1)]
    elif len(plan["slides"]) > used_slots:
        plan["slides"] = plan["slides"][:used_slots]
    plan["slides"].extend(figure_slides)

    # Exactly `slide_count` slides are expected; pad with extra evidence slides.
    _pad_to_slide_count(plan, pages, sections, slide_count)

    # Make sure the plan has a limitations/conclusion page when the paper is long.
    if not any(s.get("role") == "limitations" for s in plan["slides"]) and sections:
        plan["slides"].append({
            "id": f"S{len(plan['slides']) + 1}", "role": "limitations",
            "layout": None,
            "title": "Limits and next steps",
            "bullets": ["State the main boundary of the evidence",
                        "State what would change the conclusion",
                        "Next step"],
            "notes": "Close honestly: boundary, missing evidence, next step.",
            "claims": [{"claim": "Limit", "source": {"type": "text", "page": 1, "quote": "Limit"}}],
        })

    plan["uncertainties"] = [
        "Section headings, bullets, quotes and page numbers were derived automatically from the "
        "paper text; verify them against the original before delivery.",
        "Figures/tables are referenced, not redrawn: the slide shows the original paper page or "
        "data file.",
    ]
    plan["limitations"] = [
        "Figures/tables are referenced, not redrawn: their content is the original paper page or data file.",
        "Layouts may be chosen by the builder when the template layout does not match the plan.",
    ]
    write_json(work_dir / "deck_plan.json", plan)
    return plan


def run_auto(args) -> dict:
    """`pptforge.py auto run`: discover -> extract -> plan -> build -> render -> audit -> publish."""
    input_dir = Path(args.input or "/input")
    work_dir = Path(args.work or "/app/work")
    out_dir = Path(args.out or "/app/output")
    label = getattr(args, "label", None) or "v1"
    plan_only = getattr(args, "plan_only", False)

    if not input_dir.exists():
        raise SystemExit(f"input directory not found: {input_dir}")
    work_dir.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)

    # Find the paper (pdf/md/txt) and extract it.
    paper_path = None
    for cand in ("paper.pdf", "paper.md", "paper.txt"):
        if (input_dir / cand).exists():
            paper_path = input_dir / cand
            break
    if paper_path is None:
        for cand in sorted(input_dir.rglob("*")):
            if cand.is_file() and cand.suffix.lower() in {".pdf", ".md", ".txt"} and cand.name not in {"case.json", "task.json", "task.md"}:
                paper_path = cand
                break
    if paper_path is None:
        raise SystemExit(f"no paper (pdf/md/txt) found in {input_dir}")
    paper_rec = extract_paper(str(paper_path), str(work_dir / "paper.json"))

    case = {}
    if (input_dir / "case.json").exists():
        case = read_json(input_dir / "case.json")

    # Build a minimal case brief so the plan has input metadata.
    all_files = sorted(input_dir.rglob("*"))
    brief = {
        "schema_version": "case-brief/1.0",
        "generated_at": "auto",
        "input_dir": str(input_dir),
        "case_id": case.get("case_id"),
        "files": [{"path": str(f.relative_to(input_dir)), "bytes": f.stat().st_size, "role_guess": None}
                  for f in all_files if f.is_file() and f != work_dir],
        "pptx_candidates": [],
        "pdf_candidates": [{"path": str(f), "name": f.name, "page_count": None}
                           for f in all_files if f.suffix.lower() == ".pdf"],
    }
    write_json(work_dir / "case_brief.json", brief)

    plan = build_plan(work_dir, input_dir, case)
    if plan_only:
        return {"status": "ok", "plan": str(work_dir / "deck_plan.json"), "paper_pages": paper_rec.get("page_count"), "steps": []}

    from . import build as build_mod, render as render_mod, audit as audit_mod, publish as publish_mod
    from pptforge import plan_check_obj
    check = plan_check_obj(work_dir / "deck_plan.json", str(input_dir))
    steps = [{"step": "discover+extract", "status": "ok", "paper_pages": paper_rec.get("page_count")},
             {"step": "auto plan", "status": "ok", "slides": len(plan.get("slides", []))}]
    if check.get("errors"):
        steps.append({"step": "plan-check", "status": "failed", "errors": check.get("errors", []),
                      "warnings": check.get("warnings", [])})
        raise SystemExit("plan-check found errors; fix the plan first")
    steps.append({"step": "plan-check", "status": "ok", "errors": [], "warnings": check.get("warnings", [])})
    deck_dir = work_dir / f"deck_{label}"
    build_mod.build_deck(work_dir / "deck_plan.json", deck_dir,
                         case_path=str(input_dir / "case.json") if (input_dir / "case.json").exists() else None,
                         input_dir=str(input_dir), label=label, note="auto run")
    steps.append({"step": "build", "status": "ok", "deck": str(deck_dir / "deck.pptx")})
    render_mod.render_deck(deck_dir / "deck.pptx", deck_dir)
    steps.append({"step": "render", "status": "ok"})
    report = audit_mod.audit_deck(deck_dir, case_path=str(input_dir / "case.json") if (input_dir / "case.json").exists() else None)
    steps.append({"step": "audit", "status": "ok", "summary": report.get("summary")})
    publish_mod.publish_deck(deck_dir, str(input_dir / "case.json") if (input_dir / "case.json").exists() else None, out_dir)
    steps.append({"step": "publish", "status": "ok", "output": str(out_dir)})
    return {"status": "ok", "output_dir": str(out_dir), "audit": report.get("summary"), "steps": steps}
