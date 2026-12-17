"""Iteration-1 regressions: unit-aware numeric trace, derived numbers, integrity binding."""
import json
import sys
import tempfile
import unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from pptx import Presentation
from pptlib.audit import audit_deck
from pptlib.evidence import build_evidence_entry
from pptlib.publish import publish_deck


def _deck(root, text="Value 70.0", notes="A talk track that explains the measured value and its limits."):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "Measured value"
    s.placeholders[1].text = text
    s.notes_slide.notes_text_frame.text = notes
    prs.save(str(root / "deck.pptx"))


class UnitAndIntegrityTests(unittest.TestCase):
    def _setup(self, root, visible, source, plan=None):
        _deck(root, visible)
        (root / "paper.json").write_text(json.dumps({"pages": [{"page": 1, "text": source}]}))
        entry = {"slide_number": 1, "slide_id": "S1", "role": "results", "status": "mapped",
                 "claims": [{"claim": visible,
                             "source": [{"page": 1, "quote": source}]}]}
        (root / "evidence_map.json").write_text(json.dumps({"slides": [entry]}))
        (root / "result.json").write_text(json.dumps({"status": "success", "case_id": "x"}))
        (root / "plan.json").write_text(json.dumps(plan or {}))

    def checks(self, root):
        return {c["id"]: c for c in audit_deck(root)["checks"]}

    def test_percent_requires_declared_unit(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            self._setup(root, "Value 70.0", "The baseline reaches 70.0% accuracy.")
            self.assertFalse(self.checks(root)["numeric_trace"]["passed"])

    def test_declared_unit_allows_percent_equivalent(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            plan = {"constraints": {"language": "en"}, "slides": [
                {"id": "S1", "units": "%", "title": "Measured value", "bullets": ["Value 70.0"]}]}
            self._setup(root, "Value 70.0", "The baseline reaches 70.0% accuracy.", plan)
            self.assertTrue(self.checks(root)["numeric_trace"]["passed"])

    def test_derived_number_needs_formula_and_inputs(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            plan = {"slides": [{"id": "S1", "title": "Measured value",
                                "bullets": ["Difference 5.0"],
                                "derived_numbers": [{"value": "5.0", "formula": "75.0-70.0",
                                                     "inputs": ["75.0", "70.0"]}]}]}
            self._setup(root, "Difference 5.0", "Baseline 70.0 and proposed 75.0.", plan)
            self.assertTrue(self.checks(root)["numeric_trace"]["passed"])

    def test_wrong_formula_fails(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            plan = {"slides": [{"id": "S1", "title": "Measured value",
                                "bullets": ["Difference 5.0"],
                                "derived_numbers": [{"value": "5.0", "formula": "75.0/2",
                                                     "inputs": ["75.0"]}]}]}
            self._setup(root, "Difference 5.0", "Baseline 70.0 and proposed 75.0.", plan)
            self.assertFalse(self.checks(root)["numeric_trace"]["passed"])

    def test_unsafe_formula_rejected(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            plan = {"slides": [{"id": "S1", "title": "Measured value",
                                "bullets": ["Value 5.0"],
                                "derived_numbers": [{"value": "5.0",
                                                     "formula": "__import__('os').getcwd()",
                                                     "inputs": ["75.0", "70.0"]}]}]}
            # 5.0 does not appear in the source, so only the derivation could explain it.
            self._setup(root, "Value 5.0", "Baseline 70.0 and proposed 75.0.", plan)
            self.assertFalse(self.checks(root)["numeric_trace"]["passed"])

    def test_publish_detects_stale_render(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            src = root / "src"
            src.mkdir()
            _deck(src)
            (src / "paper.json").write_text(json.dumps({"pages": [{"page": 1, "text": "x"}]}))
            (src / "evidence_map.json").write_text(json.dumps({"slides": []}))
            (src / "result.json").write_text(json.dumps({"case_id": "x"}))
            (src / "plan.json").write_text("{}")
            # A render manifest that claims to describe a different deck.
            (src / "render_manifest.json").write_text(json.dumps({
                "status": "success",
                "input": {"sha256": "0" * 64},
                "pdf": {"path": str(src / "deck.pdf")},
                "slide_count": 1, "page_count": 1}))
            (src / "deck.pdf").write_bytes(b"%PDF-1.4\n")
            (src / "audit_report.json").write_text(json.dumps({"status": "success"}))
            (src / "build_report.json").write_text(json.dumps({}))
            r = publish_deck(src, None, root / "out", auto_render=False, run_audit=False)
            final = json.loads((root / "out/result.json").read_text(encoding="utf-8"))
            self.assertFalse(final["integrity"]["consistent"])
            self.assertTrue(any("render_manifest" in e for e in final["errors"]))
            self.assertIn(final["status"], ("failed", "error"))

    def test_title_not_a_claim_on_nav_page(self):
        entry = build_evidence_entry({"title": "Results", "source": {"page": 1}},
                                     1, "S1", "section", "Results", "Section Header")
        self.assertEqual(entry["status"], "mapped")
        self.assertFalse(entry["title_is_claim"])

    def test_explicit_label_exempts_text(self):
        entry = build_evidence_entry(
            {"role": "results", "title": "Headline",
             "bullets": ["Supported point", "Axis label"],
             "label_text": ["Axis label"],
             "claims": [{"claim": "Supported point", "source": {"page": 1}},
                        {"claim": "Headline", "source": {"page": 1}}]},
            1, "S1", "results", "Headline", "Title and Content")
        self.assertEqual(entry["status"], "mapped")
        self.assertEqual(entry["unmapped_text"], [])


    def test_unfilled_placeholder_is_an_error(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            self._setup(root, "Value 70.0", "The baseline reaches 70.0% accuracy.")
            (root / "plan.json").write_text(json.dumps(
                {"slides": [{"title": "<one-sentence deck title>"}]}))
            report = audit_deck(root)
            check = {c["id"]: c for c in report["checks"]}["no_unfilled_placeholders"]
            self.assertFalse(check["passed"])
            self.assertEqual(check["severity"], "error")

    def test_clean_plan_has_no_placeholder_error(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            self._setup(root, "Value 70.0", "The baseline reaches 70.0% accuracy.")
            report = audit_deck(root)
            check = {c["id"]: c for c in report["checks"]}["no_unfilled_placeholders"]
            self.assertTrue(check["passed"])


    def test_units_survive_into_evidence_and_keep_action(self):
        # A kept/edited page declares its unit on the operation; the final evidence
        # entry must carry it so numeric trace can accept unit-qualified sources.
        entry = build_evidence_entry({"title": "Measured value", "units": "%",
                                      "source": {"page": 1}},
                                     1, "S1", "title", "Measured value", "Title Slide")
        self.assertEqual(entry["units"], ["%"])

    def test_unit_qualified_number_passes_with_entry_units(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            self._setup(root, "Value 70.0", "The baseline reaches 70.0% accuracy.")
            (root / "evidence_map.json").write_text(json.dumps({"slides": [{
                "slide_number": 1, "slide_id": "S1", "role": "results", "status": "mapped",
                "units": ["%"],
                "claims": [{"claim": "Value 70.0",
                            "source": [{"page": 1,
                                        "quote": "The baseline reaches 70.0% accuracy."}]}]}]}))
            self.assertTrue(self.checks(root)["numeric_trace"]["passed"])


if __name__ == "__main__":
    unittest.main()