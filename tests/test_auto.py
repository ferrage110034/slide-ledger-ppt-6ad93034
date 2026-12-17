"""Tests for the `auto` command: deterministic plan generation and the full build->render->audit->publish chain."""
from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from pptforge import main  # noqa: E402
from pptlib.audit import contract_keys  # noqa: E402

SAMPLE_INPUT = ROOT / "ppt_work" / "test1" / "input"


class AutoPipelineTests(unittest.TestCase):
    def _run_auto(self, work, out):
        """`auto` exits via SystemExit(0); translate that into a return code."""
        try:
            return main(["auto", "--input", str(SAMPLE_INPUT), "--work", str(work),
                         "--out", str(out), "--label", "v1"])
        except SystemExit as exc:
            return exc.code

    def test_auto_chain_on_sample_input(self):
        """`auto` runs the deterministic chain on the bundled sample input and publishes a success result."""
        if not SAMPLE_INPUT.is_dir():
            self.skipTest(f"bundled sample input not found: {SAMPLE_INPUT}")
        with tempfile.TemporaryDirectory(prefix="auto-test-") as td:
            tmp = Path(td)
            out = tmp / "out"
            work = tmp / "work"
            rc = self._run_auto(work, out)
            self.assertEqual(rc, 0, "pptforge.py auto should exit 0")

            result = json.loads((out / "result.json").read_text(encoding="utf-8"))
            self.assertEqual(result["status"], "success")
            self.assertEqual(len(result["slides"]), 8)
            self.assertTrue((out / "deck.pptx").exists())
            self.assertTrue((out / "deck.pdf").exists())
            self.assertTrue((out / "evidence_map.json").exists())
            self.assertTrue((out / "render_manifest.json").exists())
            rendering = result.get("rendering") or {}
            self.assertTrue(rendering.get("ok"))
            self.assertGreaterEqual(len(rendering.get("previews") or []), 1)
            self.assertIn("provenance", result)
            self.assertEqual(result["provenance"]["case_id"], "test-ppt-01")

    def test_auto_contract_coverage(self):
        """The published result covers every field of the bundled case's output_contract."""
        case = json.loads((SAMPLE_INPUT / "case.json").read_text(encoding="utf-8-sig"))
        contract_fields = {k["name"] for k in contract_keys(case.get("output_contract") or {})}
        with tempfile.TemporaryDirectory(prefix="auto-contract-") as td:
            tmp = Path(td)
            out = tmp / "out"
            work = tmp / "work"
            rc = self._run_auto(work, out)
            self.assertEqual(rc, 0)
            result = json.loads((out / "result.json").read_text(encoding="utf-8"))
            missing = sorted(contract_fields - result.keys())
            self.assertEqual(missing, [], f"missing contract fields in result.json: {missing}")


if __name__ == "__main__":
    unittest.main()
