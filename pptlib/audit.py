"""Quality, evidence, numeric-trace, render and contract audits for a deck."""
from __future__ import annotations

import json
import os
import re
from pathlib import Path

from pptx import Presentation

from .evidence import collect_sources, format_source
from .inspect import font_report
from .util import (file_record, norm_space, normalize_for_match, now_iso, read_json,
                   read_text, write_json, zip_ok)

NUMBER_RE = re.compile(r"(?<![A-Za-z0-9])[-+]?\d[\d,]*(?:\.\d+)?(?:[eE][-+]?\d+)?%?")
CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff]")


def _add_check(checks, check_id, passed, message, severity="error", details=None):
    checks.append({
        "id": check_id,
        "passed": passed if passed is None else bool(passed),
        "status": "skipped" if passed is None else ("pass" if passed else "fail"),
        "severity": severity,
        "message": message,
        "details": details,
    })


def _slide_title(slide):
    try:
        if slide.shapes.title is not None and slide.shapes.title.has_text_frame:
            return norm_space(slide.shapes.title.text_frame.text)
    except Exception:
        pass
    return ""


def _iter_shapes(shapes):
    for sh in shapes:
        yield sh
        try:
            if sh.shape_type is not None and "GROUP" in str(sh.shape_type).upper():
                yield from _iter_shapes(sh.shapes)
        except Exception:
            pass


def _skip_shape(sh):
    try:
        if sh.name == "Source footer":
            return True
        if getattr(sh, "is_placeholder", False):
            t = getattr(sh.placeholder_format.type, "name", str(sh.placeholder_format.type))
            if t in {"DATE", "FOOTER", "SLIDE_NUMBER", "HEADER"}:
                return True
    except Exception:
        pass
    return False


def _visible_texts(slide):
    texts = []
    for sh in _iter_shapes(slide.shapes):
        if _skip_shape(sh):
            continue
        if getattr(sh, "has_text_frame", False):
            t = sh.text_frame.text or ""
            if t.strip():
                texts.append(t)
        if getattr(sh, "has_table", False):
            for row in sh.table.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        texts.append(cell.text)
        if getattr(sh, "has_chart", False):
            try:
                chart = sh.chart
                if chart.has_title and chart.chart_title.has_text_frame:
                    texts.append(chart.chart_title.text_frame.text)
                for s in chart.series:
                    texts.append(" ".join(str(v) for v in s.values if v is not None))
                try:
                    texts.append(" ".join(str(c.label) for c in chart.plots[0].categories))
                except Exception:
                    pass
            except Exception:
                pass
    return texts


def _notes(slide):
    try:
        if slide.has_notes_slide:
            return slide.notes_slide.notes_text_frame.text or ""
    except Exception:
        pass
    return ""


def _numbers(text):
    out = []
    for m in NUMBER_RE.finditer(str(text or "").replace("−", "-")):
        raw = m.group(0)
        norm = raw.replace(",", "").replace(" ", "")
        if norm in ("", "-", "+"):
            continue
        out.append({"raw": raw, "norm": norm})
    return out


def _number_set(text):
    return {n["norm"] for n in _numbers(text)}


def _declared_units(slide_plan, data_records):
    """Explicit unit declarations for a slide (table/chart/plan), never inferred."""
    units = set()
    if isinstance(slide_plan, dict):
        raw = slide_plan.get("units")
        if isinstance(raw, dict):
            units.update(str(v) for v in raw.values() if v not in (None, ""))
        elif isinstance(raw, str) and raw:
            units.add(raw)
        for key in ("table", "chart", "visual"):
            block = slide_plan.get(key)
            if isinstance(block, dict):
                u = block.get("unit")
                if isinstance(u, str) and u:
                    units.add(u)
                uu = block.get("units")
                if isinstance(uu, dict):
                    units.update(str(v) for v in uu.values() if v not in (None, ""))
        for side in ("left", "right"):
            block = slide_plan.get(side)
            if isinstance(block, dict):
                units |= _declared_units(block, [])
    for rec in data_records or []:
        block = rec.get("units")
        if isinstance(block, dict):
            units.update(str(v) for v in block.values() if v not in (None, ""))
        elif isinstance(block, str) and block:
            units.add(block)
    return sorted(u for u in units if u)


def _evidence_units(evidence_entry):
    """Units declared on the final evidence entry (survives keep/edit mapping)."""
    units = set()
    for key in ("units", "declared_units"):
        raw = (evidence_entry or {}).get(key)
        if isinstance(raw, str) and raw:
            units.add(raw)
        elif isinstance(raw, list):
            units.update(str(v) for v in raw if v not in (None, ""))
        elif isinstance(raw, dict):
            units.update(str(v) for v in raw.values() if v not in (None, ""))
    return sorted(units)


def _unit_match(norm, unit, source_norms):
    """Match a bare number to a unit-qualified source token when the unit is declared."""
    candidates = [norm + unit, norm + " " + unit]
    if unit in ("%", "percent", "percentage"):
        candidates.append(norm + "%")
    return any(c in source_norms for c in candidates)


def _safe_formula_value(expr):
    """Evaluate a declared derived formula using only numbers, + - * / and parentheses."""
    import ast
    import operator
    ops = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul,
           ast.Div: operator.truediv, ast.USub: operator.neg, ast.UAdd: operator.pos}
    node = ast.parse(str(expr).strip(), mode="eval")

    def walk(n):
        if isinstance(n, ast.Expression):
            return walk(n.body)
        if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)) and not isinstance(n.value, bool):
            return float(n.value)
        if isinstance(n, ast.BinOp) and type(n.op) in ops:
            return ops[type(n.op)](walk(n.left), walk(n.right))
        if isinstance(n, ast.UnaryOp) and type(n.op) in ops:
            return ops[type(n.op)](walk(n.operand))
        raise ValueError("unsupported formula")
    return walk(node)


def _derived_ok(slide_plan, declared_value, source_norms):
    """Check a declared derivation against source numbers, using a safe formula subset."""
    derived = (slide_plan or {}).get("derived_numbers") or []
    for item in derived:
        if not isinstance(item, dict):
            continue
        try:
            value = str(item.get("value")).replace(",", "").strip()
        except Exception:
            continue
        if value != declared_value:
            continue
        formula = item.get("formula")
        inputs = [str(x).replace(",", "") for x in (item.get("inputs") or [])]
        if not formula or not inputs:
            return False, "derived number needs a formula and inputs"
        if any(i not in source_norms for i in inputs):
            return False, f"derived inputs not found in source: {[i for i in inputs if i not in source_norms]}"
        try:
            computed = _safe_formula_value(formula)
        except Exception as exc:
            return False, f"formula rejected: {exc}"
        decimals = 0
        for token in inputs + [value]:
            if "." in token:
                decimals = max(decimals, len(token.split(".")[1]))
        tolerance = 0.5 * (10 ** -decimals) + 1e-12
        if abs(computed - float(value)) <= tolerance:
            return True, f"recomputed {formula} = {computed:.6g} (declared {value})"
        return False, f"formula gives {computed:.6g}, declared {value}"
    return False, "not declared as a derived number"


def _norm_num_text(s):
    s = str(s or "")
    s = s.replace(",", "").replace("，", "").replace("−", "-").replace("–", "-")
    s = s.replace("×", "x").replace(" ", "")
    return s


def _load_paper_pages(deck_dir, plan, result, explicit=None):
    candidates = []
    if explicit:
        candidates.append(Path(explicit))
    for key in ("paper_json", "paper_extract"):
        if plan.get(key):
            candidates.append(Path(plan[key]))
    inp = plan.get("input") if isinstance(plan.get("input"), dict) else {}
    for key in ("paper_json", "paper_extract"):
        if inp.get(key):
            candidates.append(Path(inp[key]))
    candidates.extend([deck_dir / "paper.json", deck_dir.parent / "paper.json",
                       deck_dir / "paper_extract.json", deck_dir.parent / "paper_extract.json"])
    src = result.get("sources") if isinstance(result, dict) else None
    if isinstance(src, dict) and isinstance(src.get("paper"), dict):
        p = Path(src["paper"].get("path", ""))
        candidates.append(p.with_suffix(".json"))
        candidates.append(p.with_name("paper.json"))
    for c in candidates:
        try:
            if c.exists():
                data = read_json(c)
                pages = data.get("pages") if isinstance(data, dict) else None
                if pages:
                    return {int(p["page"]): p.get("text", "") for p in pages}, str(c), data
        except Exception:
            continue
    return None, None, None


def _page_text(pages, page):
    try:
        return pages.get(int(page), "") if pages else ""
    except Exception:
        return ""


def _contract_spec(case):
    if not isinstance(case, dict):
        return None
    for key in ("output_contract", "outputContract", "contract"):
        if key in case:
            return case[key]
    return None


def contract_keys(contract):
    """Extract field names/specs from common output_contract shapes."""
    out = []
    if contract is None:
        return out
    if isinstance(contract, dict):
        # A dict with a "fields" member is treated as the fields container.
        if isinstance(contract.get("properties"), dict):
            required = contract.get("required", [])
            return [{"name": k, "spec": v, "required": k in required}
                    for k, v in contract["properties"].items()]
        if isinstance(contract.get("fields"), (dict, list)):
            return contract_keys(contract["fields"])
        # Harbor-style contract: {"required_fields": [...]} or {"required": [...]}
        # (a plain list of field names) is the shape the platform actually injects,
        # so treat any bare list of names as the field container, not as a single
        # field called "required_fields".
        for container in ("required_fields", "required", "field_names", "keys"):
            if isinstance(contract.get(container), list):
                return contract_keys(contract[container])
        for k, v in contract.items():
            if str(k).startswith("_"):
                continue
            required = True
            if isinstance(v, dict) and "required" in v:
                required = bool(v["required"])
            out.append({"name": str(k), "spec": v, "required": required})
        return out
    if isinstance(contract, list):
        for item in contract:
            if isinstance(item, str):
                out.append({"name": item, "spec": "", "required": True})
            elif isinstance(item, dict):
                name = item.get("name") or item.get("field") or item.get("key")
                if name:
                    out.append({"name": str(name), "spec": item.get("spec") or item,
                                "required": bool(item.get("required", True))})
        return out
    return out


def _validate_type(value, spec, path):
    """Validate explicit types recursively; never infer types from descriptions."""
    if isinstance(spec, str):
        raw = spec.lower().strip()
        aliases = {"list": "array", "list of objects": "array", "bool": "boolean", "float": "number"}
        spec = {"type": aliases.get(raw, raw)}
    if not isinstance(spec, dict):
        return []
    kind = spec.get("type")
    if isinstance(kind, list):
        if any(not _validate_type(value, {**spec, "type": k}, path) for k in kind):
            return []
        return [f"{path}: does not match allowed types {kind}"]
    valid = {"string": isinstance(value, str), "array": isinstance(value, list),
             "object": isinstance(value, dict), "boolean": type(value) is bool,
             "integer": type(value) is int, "number": type(value) in (int, float),
             "null": value is None}
    if kind in valid and not valid[kind]:
        label = "list" if kind == "array" else kind
        return [f"{path}: expected {label}, got {type(value).__name__}"]
    errors = []
    if "enum" in spec and not any(type(value) is type(x) and value == x for x in spec["enum"]):
        errors.append(f"{path}: value outside enum")
    if isinstance(value, dict):
        for name in spec.get("required", []) if isinstance(spec.get("required"), list) else []:
            if name not in value:
                errors.append(f"{path}.{name}: required field missing")
        for name, child in spec.get("properties", {}).items():
            if name in value:
                errors.extend(_validate_type(value[name], child, f"{path}.{name}"))
    if isinstance(value, list) and "items" in spec:
        for i, child in enumerate(value):
            errors.extend(_validate_type(child, spec["items"], f"{path}[{i}]"))
    return errors


def contract_report(result, case):
    contract = _contract_spec(case)
    keys = contract_keys(contract)
    missing = []
    type_warnings = []
    present = []
    if not isinstance(result, dict):
        return {"contract_found": bool(contract), "keys": keys, "present": [],
                "missing": [k["name"] for k in keys], "type_warnings": ["result is not a dict"]}
    for k in keys:
        name = k["name"]
        if name not in result:
            if k.get("required", True):
                missing.append(name)
            continue
        val = result[name]
        present.append(name)
        spec = k.get("spec")
        type_warnings.extend(_validate_type(val, spec, name))
    return {"contract_found": bool(contract), "keys": keys, "present": present,
            "missing": missing, "type_warnings": type_warnings}


def _parse_slide_count(value):
    if value is None:
        return None
    if isinstance(value, int):
        return {"exact": value, "min": value, "max": value}
    if isinstance(value, float) and value.is_integer():
        return {"exact": int(value), "min": int(value), "max": int(value)}
    if isinstance(value, dict):
        return {"min": value.get("min"), "max": value.get("max"),
                "exact": value.get("exact") or value.get("value") or value.get("count")}
    s = str(value).strip()
    m = re.match(r"^\s*(\d+)\s*[-~到]\s*(\d+)\s*$", s)
    if m:
        return {"min": int(m.group(1)), "max": int(m.group(2))}
    m = re.match(r"^\s*(\d+)\s*\+\s*$", s)
    if m:
        return {"min": int(m.group(1))}
    m = re.match(r"^\s*(\d+)\s*$", s)
    if m:
        return {"exact": int(m.group(1)), "min": int(m.group(1)), "max": int(m.group(1))}
    return None


def _extract_constraint(constraints, names):
    if not isinstance(constraints, dict):
        return None
    for n in names:
        if n in constraints:
            return constraints[n]
    for k, v in constraints.items():
        if any(n in str(k).lower() for n in names):
            return v
    return None


def _build_plan_slide_map(plan):
    """Map slide ids and 1-based indexes to their plan entries."""
    out = {}
    if not isinstance(plan, dict):
        return out
    for i, s in enumerate(plan.get("slides") or [], 1):
        if isinstance(s, dict):
            for key in (s.get("id"), s.get("slide_id")):
                if key is not None:
                    out[str(key)] = s
            out[f"#{i}"] = s
    for i, op in enumerate(plan.get("operations") or [], 1):
        if isinstance(op, dict):
            for key in (op.get("id"), op.get("slide_id")):
                if key is not None:
                    out[str(key)] = op
            out[f"op#{i}"] = op
    return out


def _allowed_numbers(plan, slide_plan):
    vals = []
    if isinstance(plan, dict):
        for key in ("allowed_numbers", "numeric_exceptions", "derived_numbers"):
            vals.extend(plan.get(key) or [])
        c = plan.get("constraints")
        if isinstance(c, dict):
            for key in ("allowed_numbers", "numeric_exceptions", "derived_numbers"):
                vals.extend(c.get(key) or [])
    if isinstance(slide_plan, dict):
        for key in ("allowed_numbers", "numeric_exceptions", "derived_numbers"):
            vals.extend(slide_plan.get(key) or [])
    return [str(v) for v in vals]


PLACEHOLDER_RE = re.compile(r"<[^<>{}]{2,120}>|\{\{[^}]{1,120}\}\}|\[(?:TODO|TBD|FIXME)[^\]]*\]", re.I)


def _unfilled_placeholders(plan, visible_texts):
    """Detect template/plan placeholders that were never filled in."""
    hits = []
    def scan(obj, path):
        if isinstance(obj, str):
            for m in PLACEHOLDER_RE.finditer(obj):
                hits.append({"where": path, "text": m.group(0)[:80]})
        elif isinstance(obj, list):
            for i, v in enumerate(obj):
                scan(v, f"{path}[{i}]")
        elif isinstance(obj, dict):
            for k, v in obj.items():
                scan(v, f"{path}.{k}")
    scan(plan, "plan")
    for num, text in (visible_texts or {}).items():
        for m in PLACEHOLDER_RE.finditer(text or ""):
            hits.append({"where": f"slide {num}", "text": m.group(0)[:80]})
    seen = set()
    unique = []
    for h in hits:
        key = (h["where"], h["text"])
        if key not in seen:
            seen.add(key)
            unique.append(h)
    return unique


def audit_deck(deck_dir, case_path=None, paper_json=None, strict=False):
    deck_dir = Path(deck_dir).resolve()
    deck_path = deck_dir / "deck.pptx"
    checks = []
    case = {}
    if case_path:
        try:
            case = read_json(case_path)
        except Exception:
            case = {}
    plan = {}
    try:
        if (deck_dir / "plan.json").exists():
            plan = read_json(deck_dir / "plan.json")
    except Exception:
        plan = {}
    result = {}
    try:
        if (deck_dir / "result.json").exists():
            result = read_json(deck_dir / "result.json")
    except Exception:
        result = {}
    build = {}
    try:
        if (deck_dir / "build_report.json").exists():
            build = read_json(deck_dir / "build_report.json")
    except Exception:
        build = {}
    evidence = {}
    try:
        if (deck_dir / "evidence_map.json").exists():
            evidence = read_json(deck_dir / "evidence_map.json")
    except Exception:
        evidence = {}
    manifest = {}
    try:
        if (deck_dir / "render_manifest.json").exists():
            manifest = read_json(deck_dir / "render_manifest.json")
    except Exception:
        manifest = {}
    # 1. Open the deck.
    prs = None
    _add_check(checks, "deck_exists", deck_path.exists(), f"deck file: {deck_path}")
    if deck_path.exists():
        _add_check(checks, "deck_zip", zip_ok(deck_path), "PPTX zip container is readable")
        try:
            prs = Presentation(str(deck_path))
            _add_check(checks, "deck_opens", True,
                       f"python-pptx opens deck with {len(prs.slides)} slides")
        except Exception as exc:
            _add_check(checks, "deck_opens", False, f"python-pptx could not open deck: {exc}")
    if prs is None:
        _add_check(checks, "deck_fatal", False, "deck cannot be inspected", severity="error")
        report = _finalize(deck_dir, checks, evidence, manifest, result, plan, build, case)
        return report
    slide_count = len(prs.slides)
    # 2. Slide count constraints.
    constraints = plan.get("constraints") if isinstance(plan.get("constraints"), dict) else {}
    sc = _parse_slide_count(_extract_constraint(constraints, ["slide_count", "slides", "count", "num_slides"]))
    if sc is None:
        sc = _parse_slide_count(plan.get("slide_count"))
    if sc:
        ok = True
        if sc.get("exact") is not None and slide_count != sc["exact"]:
            ok = False
        if sc.get("min") is not None and slide_count < sc["min"]:
            ok = False
        if sc.get("max") is not None and slide_count > sc["max"]:
            ok = False
        _add_check(checks, "slide_count", ok,
                   f"slide count {slide_count} matches constraint {sc}",
                   details={"actual": slide_count, "constraint": sc})
    else:
        _add_check(checks, "slide_count", True, f"slide count {slide_count} (no explicit constraint)",
                   severity="info")
    # 3. Title/notes/density/accessibility per slide.
    ev_entries = {int(e.get("slide_number", i + 1)): e
                  for i, e in enumerate(evidence.get("slides") or [])}
    plan_map = _build_plan_slide_map(plan)
    missing_titles = []
    empty_notes = []
    short_notes = []
    density = []
    alt_missing = []
    visible_texts = {}
    all_notes_words = 0
    for i, slide in enumerate(prs.slides, 1):
        title = _slide_title(slide)
        notes = _notes(slide)
        ev = ev_entries.get(i, {})
        role = ev.get("role") or "content"
        if not title:
            missing_titles.append(i)
        if not norm_space(notes):
            empty_notes.append({"slide": i, "role": role})
        else:
            wc = len(norm_space(notes).split())
            all_notes_words += wc
            if wc < 15:
                short_notes.append({"slide": i, "role": role, "words": wc})
        texts = _visible_texts(slide)
        visible_texts[i] = "\n".join(texts)
        # bullet density
        paras = []
        for sh in _iter_shapes(slide.shapes):
            if _skip_shape(sh):
                continue
            if not getattr(sh, "has_text_frame", False):
                continue
            if sh is getattr(slide.shapes, "title", None):
                continue
            for p in sh.text_frame.paragraphs:
                tx = norm_space(p.text)
                if tx:
                    paras.append({"text": tx, "words": len(tx.split()), "level": p.level})
        twords = len(title.split())
        if role not in {"title", "section", "references", "thankyou"}:
            if twords > 16:
                density.append({"slide": i, "kind": "title", "words": twords,
                                "message": "title is longer than 16 words"})
            if len(paras) > 7:
                density.append({"slide": i, "kind": "bullets", "count": len(paras),
                                "message": "more than 7 text paragraphs on a content slide"})
            for p in paras:
                if p["words"] > 32:
                    density.append({"slide": i, "kind": "long_paragraph",
                                    "words": p["words"], "preview": p["text"][:120],
                                    "message": "paragraph is longer than 32 words"})
                    break
        # image alt text
        for sh in _iter_shapes(slide.shapes):
            try:
                if "PICTURE" in str(getattr(sh, "shape_type", "")).upper():
                    descr = sh._element.nvPicPr.cNvPr.get("descr") or ""
                    if not str(descr).strip():
                        alt_missing.append({"slide": i, "shape": sh.name})
            except Exception:
                pass
    _add_check(checks, "titles_present", not missing_titles,
               "every slide has a visible title" if not missing_titles
               else f"slides without a title: {missing_titles}",
               severity="error", details={"slides": missing_titles})
    content_empty_notes = [x for x in empty_notes if x["role"] not in
                           {"title", "section", "references", "thankyou", "acknowledgments"}]
    _add_check(checks, "speaker_notes", not content_empty_notes,
               "all content slides have speaker notes" if not content_empty_notes
               else f"content slides without speaker notes: {[x['slide'] for x in content_empty_notes]}",
               severity="error", details={"empty": empty_notes})
    if short_notes:
        _add_check(checks, "notes_length", False,
                   f"short speaker notes: {[x['slide'] for x in short_notes]}",
                   severity="warning", details=short_notes)
    else:
        _add_check(checks, "notes_length", True, "speaker notes are present and substantive",
                   severity="info")
    _add_check(checks, "text_density", not density,
               "slide text density is within the recommended limits" if not density
               else f"{len(density)} density warning(s)", severity="warning",
               details=density[:20])
    _add_check(checks, "image_alt_text", not alt_missing,
               "all images have alt text" if not alt_missing
               else f"{len(alt_missing)} image(s) lack alt text",
               severity="warning", details=alt_missing[:20])
    # Estimated text overflow from the build's fitting pass.
    slide_num_by_id = {s.slide_id: i for i, s in enumerate(prs.slides, 1)}
    overflows = []
    for rec in build.get("fit_records") or []:
        fit = rec.get("fit") or {}
        if fit.get("overflow"):
            overflows.append({
                "slide": slide_num_by_id.get(rec.get("slide"), rec.get("slide")),
                "shape": rec.get("shape"), "role": rec.get("role"),
                "estimated_height_pt": fit.get("estimated_height_pt"),
                "available_height_pt": fit.get("available_height_pt"),
            })
    _add_check(checks, "text_overflow", not overflows,
               "no text frame was estimated to overflow" if not overflows
               else f"{len(overflows)} text frame(s) are estimated to overflow",
               severity="warning", details=overflows[:30])
    # Shapes outside the slide bounds.
    off_slide = []
    sw, sh = int(prs.slide_width), int(prs.slide_height)
    margin = 45720  # 0.05 inch
    for i, slide in enumerate(prs.slides, 1):
        for shape in _iter_shapes(slide.shapes):
            try:
                l, t, w, h = int(shape.left or 0), int(shape.top or 0), int(shape.width or 0), int(shape.height or 0)
                if l < -margin or t < -margin or l + w > sw + margin or t + h > sh + margin:
                    off_slide.append({"slide": i, "shape": shape.name,
                                      "bbox": [l, t, w, h]})
            except Exception:
                continue
    _add_check(checks, "shape_bounds", not off_slide,
               "all shapes are inside the slide bounds" if not off_slide
               else f"{len(off_slide)} shape(s) extend outside the slide",
               severity="warning", details=off_slide[:30])
    # 4. Evidence completeness.
    if not evidence:
        _add_check(checks, "evidence_map", False, "evidence_map.json is missing", severity="error")
    else:
        missing_ev = []
        partial_ev = []
        for i in range(1, slide_count + 1):
            e = ev_entries.get(i)
            if not e:
                missing_ev.append(i)
                continue
            if e.get("status") == "missing":
                missing_ev.append(i)
            elif e.get("status") == "partial":
                partial_ev.append(i)
        content_missing = [i for i in missing_ev
                           if (ev_entries.get(i, {}) or {}).get("role") not in
                           {"title", "section", "references", "thankyou", "acknowledgments"}]
        _add_check(checks, "evidence_complete", not content_missing,
                   "every content slide has a source mapping" if not content_missing
                   else f"content slides with missing evidence: {content_missing}",
                   severity="error",
                   details={"missing": missing_ev, "partial": partial_ev})
        if partial_ev:
            _add_check(checks, "evidence_partial", False,
                       f"slides with partial evidence: {partial_ev}",
                       severity="warning", details={"partial": partial_ev})
        else:
            _add_check(checks, "evidence_partial", True, "no partial evidence entries",
                       severity="info")
    # 5. Quote and numeric trace.
    pages, paper_path, paper_data = _load_paper_pages(deck_dir, plan, result, paper_json)
    quote_issues = []
    numeric_unmatched = []
    numeric_checked = 0
    numeric_no_source = []
    data_by_slide = {}
    for rec in build.get("data_records") or []:
        if isinstance(rec, dict):
            data_by_slide.setdefault(rec.get("slide_id"), []).append(rec)
    if pages:
        all_pages_text = "\n".join(pages.values())
        for i in range(1, slide_count + 1):
            ev = ev_entries.get(i, {})
            # Collect source objects.
            srcs = []
            for c in ev.get("claims") or []:
                srcs.extend(c.get("source") or [])
            for v in ev.get("visuals") or []:
                srcs.extend(v.get("source") or [])
            srcs.extend(ev.get("sources") or [])
            slide_source_text = []
            cited_pages = set()
            for s in srcs:
                if not isinstance(s, dict):
                    quote_issues.append({"slide": i, "reason": "unstructured source is unverified"})
                    continue
                loc = s.get("page", s.get("pages"))
                locs = loc if isinstance(loc, list) else [loc]
                valid_pages = []
                for page in locs:
                    try:
                        pn = int(page)
                        if isinstance(page, bool) or str(pn) != str(page) or pn not in pages:
                            raise ValueError("invalid page")
                        valid_pages.append(pn)
                    except (TypeError, ValueError):
                        pass
                q = s.get("quote")
                located = bool(valid_pages) and len(valid_pages) == len(locs)
                trial = "\n".join(pages[pn] for pn in valid_pages)
                verified = located and (not q or normalize_for_match(q) in normalize_for_match(trial))
                if not verified:
                    quote_issues.append({"slide": i, "quote": norm_space(q or "")[:160],
                                         "page": loc, "reason": "missing/invalid locator or quote absent at cited pages"})
                else:
                    cited_pages.update(valid_pages)
            for p in cited_pages:
                slide_source_text.append(_page_text(pages, p))
            for rec in (ev.get("data") or []) + data_by_slide.get(ev.get("slide_id"), []):
                try:
                    target = Path(rec.get("target", ""))
                    if target.exists():
                        slide_source_text.append(read_text(target))
                except Exception:
                    pass
            source_blob = "\n".join(slide_source_text)
            if not source_blob.strip():
                if visible_texts.get(i, "").strip():
                    numeric_no_source.append(i)
                continue
            slide_plan = plan_map.get(str(ev.get("slide_id"))) or plan_map.get(f"#{i}") or {}
            units = sorted(set(_declared_units(slide_plan, (ev.get("data") or []) + data_by_slide.get(ev.get("slide_id"), []))) | set(_evidence_units(ev)))
            source_norms = _number_set(source_blob)
            for num in _numbers(visible_texts.get(i, "")):
                numeric_checked += 1
                norm = num["norm"]
                if norm in source_norms:
                    continue
                unit_ok = any(_unit_match(norm, u, source_norms) for u in units)
                if unit_ok:
                    continue
                derived_ok, reason = _derived_ok(slide_plan, norm, source_norms)
                if derived_ok:
                    continue
                numeric_unmatched.append({"slide": i, "number": num["raw"],
                                          "declared_units": units,
                                          "derived": reason if reason != "not declared as a derived number" else None})
        _add_check(checks, "quote_verification", not quote_issues,
                   "all quoted evidence strings were found in the extracted paper text"
                   if not quote_issues else f"{len(quote_issues)} quote(s) were not found verbatim",
                   severity="error", details=quote_issues[:30])
        _add_check(checks, "numeric_trace", not numeric_unmatched,
                   f"numeric trace checked {numeric_checked} number(s); "
                   f"{len(numeric_unmatched)} were not found in the cited source text",
                   severity="error", details=numeric_unmatched[:40])
        _add_check(checks, "numeric_source_presence", not numeric_no_source,
                   "numeric trace: every slide with text had source text"
                   if not numeric_no_source else f"slides without source text: {numeric_no_source}",
                   severity="warning", details={"slides": numeric_no_source})
    else:
        _add_check(checks, "quote_verification", None,
                   "paper text extract was not available; quote verification skipped",
                   severity="warning")
        _add_check(checks, "numeric_trace", None,
                   "paper text extract was not available; numeric trace skipped",
                   severity="warning")
    # 6. Render checks.
    if not manifest:
        _add_check(checks, "render", False, "render_manifest.json is missing", severity="error")
    else:
        _add_check(checks, "render_status", manifest.get("status") == "success",
                   f"render status: {manifest.get('status')}",
                   severity="error" if manifest.get("status") == "failed" else "warning",
                   details={"errors": manifest.get("errors"), "warnings": manifest.get("warnings")})
        pdf = manifest.get("pdf")
        _add_check(checks, "render_pdf", bool(pdf) and Path(pdf.get("path", "")).exists(),
                   "rendered PDF exists" if pdf else "no rendered PDF",
                   severity="error")
        if manifest.get("slide_count") is not None and manifest.get("page_count") is not None:
            _add_check(checks, "render_page_count",
                       manifest.get("page_count") == manifest.get("slide_count"),
                       f"PDF pages {manifest.get('page_count')} vs slides {manifest.get('slide_count')}",
                       severity="error")
        png = manifest.get("png") or {}
        _add_check(checks, "render_png", bool(png.get("count")),
                   f"slide PNG previews: {png.get('count', 0)}" if png.get("count") else
                   "no slide PNG previews were generated (use the harness office/pdf renderer if available)",
                   severity="warning")
    # 7. Fonts.
    try:
        fr = font_report(deck_path)
        _add_check(checks, "fonts_available", not fr.get("missing"),
                   "template/run fonts are available" if not fr.get("missing")
                   else f"font families not found locally: {fr.get('missing')}",
                   severity="warning", details=fr)
    except Exception as exc:
        _add_check(checks, "fonts_available", None, f"font check skipped: {exc}", severity="warning")
    # 8. Template / edit preservation.
    if build:
        if not build.get("template_used", True):
            _add_check(checks, "template_used", False,
                       "no supplied template was used; built-in default theme was used",
                       severity="warning")
        else:
            _add_check(checks, "template_used", True, "supplied template/theme was used",
                       severity="info")
        if build.get("errors"):
            _add_check(checks, "build_errors", False,
                       f"{len(build['errors'])} build error(s)", severity="error",
                       details=build["errors"])
    diff_path = deck_dir / "diff_from_base.json"
    if plan.get("mode") == "edit" or build.get("mode") == "edit":
        if diff_path.exists():
            try:
                d = read_json(diff_path)
                _add_check(checks, "edit_theme_preserved", bool(d.get("theme_preserved")),
                           "starting deck theme preserved" if d.get("theme_preserved")
                           else "starting deck theme changed",
                           severity="error", details=d.get("new", {}).get("theme"))
            except Exception as exc:
                _add_check(checks, "edit_theme_preserved", False, f"diff unreadable: {exc}",
                           severity="warning")
        else:
            _add_check(checks, "edit_diff", False, "diff_from_base.json is missing for an edit case",
                       severity="warning")
    # 9. Language / talk time heuristics.
    language = _extract_constraint(constraints, ["language", "lang"])
    if language:
        cjk = len(CJK_RE.findall("\n".join(visible_texts.values())))
        letters = len(re.findall(r"[A-Za-z]", "\n".join(visible_texts.values())))
        ratio = cjk / max(1, cjk + letters)
        lang = str(language).lower()
        if lang.startswith("zh") and ratio < 0.05:
            _add_check(checks, "language", False, "declared Chinese but deck contains almost no CJK text",
                       severity="warning")
        elif lang.startswith("en") and ratio > 0.35:
            _add_check(checks, "language", False, "declared English but deck contains substantial CJK text",
                       severity="warning")
        else:
            _add_check(checks, "language", True, f"language heuristic matches {language}",
                       severity="info")
    duration = _extract_constraint(constraints, ["duration_min", "duration_minutes", "minutes", "time_min"])
    try:
        duration_val = float(duration) if duration is not None else None
    except Exception:
        duration_val = None
    if duration_val and all_notes_words:
        est_min = all_notes_words / 130.0
        okay = abs(est_min - duration_val) <= max(2.0, duration_val * 0.35)
        _add_check(checks, "talk_time", okay,
                   f"notes imply ~{est_min:.1f} min at 130 wpm; target {duration_val:g} min",
                   severity="warning")
    # 9a. Unfilled placeholders in the plan or on the slides.
    placeholders = _unfilled_placeholders(plan, visible_texts)
    _add_check(checks, "no_unfilled_placeholders", not placeholders,
               "the plan and slides contain no unfilled placeholders" if not placeholders
               else f"{len(placeholders)} unfilled placeholder(s) remain",
               severity="error", details=placeholders[:40])
    # 9b. Research-narrative role coverage (advisory, because role labels vary).
    roles_all = [str((ev_entries.get(i, {}) or {}).get("role", "")).lower()
                 for i in range(1, slide_count + 1)]
    missing_roles = []
    if not any("method" in r or "design" in r or "approach" in r for r in roles_all):
        missing_roles.append("methods")
    if not any("result" in r or "finding" in r or "evidence" in r for r in roles_all):
        missing_roles.append("results")
    if not any("limit" in r or "caveat" in r or "boundar" in r for r in roles_all):
        missing_roles.append("limitations")
    if not any("concl" in r or "takeaway" in r or "summary" in r or "outlook" in r for r in roles_all):
        missing_roles.append("conclusion/takeaway")
    _add_check(checks, "narrative_coverage", not missing_roles,
               "the deck covers the expected research-story roles" if not missing_roles
               else f"role coverage is missing: {missing_roles}",
               severity="warning", details={"roles": roles_all, "missing": missing_roles})
    # 10. Output contract awareness.
    contract = contract_report(result, case) if case else {"contract_found": False}
    if case and contract.get("contract_found"):
        _add_check(checks, "contract_awareness", not contract.get("missing"),
                   "all output_contract fields are present in the deck result"
                   if not contract.get("missing")
                   else f"output_contract fields still missing (fill in contract_values before publish): "
                        f"{contract['missing']}",
                   severity="warning", details=contract)
    return _finalize(deck_dir, checks, evidence, manifest, result, plan, build, case)


def _finalize(deck_dir, checks, evidence, manifest, result, plan, build, case):
    errors = [c for c in checks if c["passed"] is False and c["severity"] == "error"]
    warnings = [c for c in checks if c["passed"] is False and c["severity"] == "warning"]
    status = "failed" if any(c["id"] in ("deck_fatal", "deck_opens") and not c["passed"] for c in checks) \
        else ("partial" if errors or any(c["passed"] is None for c in checks) else "success")
    report = {
        "schema_version": "slide-audit/1.0",
        "status": status,
        "generated_at": now_iso(),
        "deck": file_record(deck_dir / "deck.pptx") if (deck_dir / "deck.pptx").exists() else None,
        "summary": {"checks": len(checks), "passed": sum(1 for c in checks if c["passed"]),
                    "errors": len(errors), "warnings": len(warnings),
                     "skipped": sum(c["passed"] is None for c in checks)},
        "errors": [{"id": c["id"], "message": c["message"], "details": c["details"]} for c in errors],
        "warnings": [{"id": c["id"], "message": c["message"], "details": c["details"]} for c in warnings],
        "checks": checks,
        "evidence_summary": evidence.get("summary") if isinstance(evidence, dict) else None,
        "render": {"status": manifest.get("status"), "page_count": manifest.get("page_count"),
                   "slide_count": manifest.get("slide_count")} if manifest else None,
    }
    write_json(deck_dir / "audit_report.json", report)
    # Update result.json quality block.
    try:
        rp = deck_dir / "result.json"
        if rp.exists():
            res = read_json(rp)
            res.setdefault("quality", {})
            res["quality"]["audit"] = {"status": status, "errors": len(errors),
                                       "warnings": len(warnings),
                                       "checks": len(checks)}
            res["quality"]["audit_status"] = status
            if errors:
                res["status"] = "partial"
                existing = res.setdefault("errors", [])
                for e in errors:
                    msg = f"audit:{e['id']}: {e['message']}"
                    if msg not in existing:
                        existing.append(msg)
            write_json(rp, res)
    except Exception:
        pass
    return report
