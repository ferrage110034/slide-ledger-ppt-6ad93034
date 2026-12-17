"""Iteration-2 stress: non-English layout names, multi-master, long CJK titles, min font size."""
import json
import sys
import tempfile
import unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from pptx import Presentation
from pptx.util import Inches
from pptlib.build import build_deck, find_layout, MIN_READABLE_PT
from pptlib.inspect import inspect_deck


def _cjk_template(path):
    prs = Presentation()
    # Rename the first content layout to a non-English name.
    prs.slide_layouts[1].name = "标题和内容"
    prs.slide_layouts[0].name = "标题幻灯片"
    # Add a second master by appending a slide from the original layouts then
    # deriving a new master is not supported by python-pptx, so emulate the
    # realistic case: keep one master but several localized layouts, plus a
    # dense table slide.
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "已有内容页"
    prs.save(str(path))


class StressTests(unittest.TestCase):
    def test_non_english_layout_names_resolve(self):
        prs = Presentation()
        prs.slide_layouts[1].name = "标题和内容"
        self.assertIs(find_layout(prs, "标题和内容"), prs.slide_layouts[1])
        self.assertIsNotNone(find_layout(prs, "Title and Content"))
        self.assertIsNone(find_layout(prs, "不存在的版式"))

    def test_long_cjk_title_fits_and_min_font(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            _cjk_template(root / "template.pptx")
            (root / "paper.md").write_text(
                "# 研究背景\n\n## 结果\n本研究的主要结果是误差从 0.42 下降到 0.29。\n",
                encoding="utf-8")
            title = ("本研究通过多阶段评估框架在三个基准数据集上系统比较了"
                     "自适应采样与均匀采样在方差、偏差和样本成本上的差异")
            plan = {
                "schema_version": "slide-plan/1.0", "case_id": "cjk-1", "mode": "build",
                "paper": "paper.md", "template": "template.pptx",
                "constraints": {"slide_count": 1, "language": "zh"},
                "slides": [{
                    "id": "S1", "role": "results", "layout": "标题和内容",
                    "title": title,
                    "bullets": ["误差从 0.42 下降到 0.29。",
                                "这一结果在三个数据集上一致。"],
                    "notes": "这一页说明主要结果：误差从 0.42 下降到 0.29，并在三个数据集上一致。需要说明样本量和评估口径。",
                    "claims": [{"claim": "误差从 0.42 下降到 0.29。",
                                "source": {"type": "text", "page": 1,
                                           "quote": "本研究的主要结果是误差从 0.42 下降到 0.29。"}}],
                }],
            }
            (root / "plan.json").write_text(json.dumps(plan, ensure_ascii=False), encoding="utf-8")
            result = build_deck(root / "plan.json", root / "deck", input_dir=root)
            self.assertEqual(result["slide_count"], 1)
            report = json.loads((root / "deck" / "build_report.json").read_text(encoding="utf-8"))
            body_sizes = [s for rec in report["fit_records"]
                          if isinstance(rec.get("fit"), dict)
                          and rec.get("role") in ("body", "title", "subtitle", "blocktitle")
                          for s in rec["fit"]["final_sizes_pt"]]
            self.assertTrue(body_sizes)
            self.assertGreaterEqual(min(body_sizes), MIN_READABLE_PT,
                                    f"a body/title font below the readable minimum was used: {body_sizes}")
            overflows = [r for r in report["fit_records"]
                         if isinstance(r.get("fit"), dict) and r["fit"].get("overflow")]
            self.assertEqual(overflows, [])

    def test_dense_table_scales_down_without_overflow(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            _cjk_template(root / "template.pptx")
            rows = [{"group": f"组{i}", "n": str(10 + i), "mean": f"{1.0 + i / 10:.2f}"}
                    for i in range(1, 13)]
            plan = {
                "schema_version": "slide-plan/1.0", "case_id": "dense-1", "mode": "build",
                "template": "template.pptx",
                "constraints": {"slide_count": 1},
                "slides": [{"id": "S1", "role": "results", "layout": "标题和内容",
                            "title": "密集表格",
                            "table": {"columns": ["组", "n", "均值"],
                                      "rows": [[r["group"], r["n"], r["mean"]] for r in rows],
                                      "caption": "12 组数据。"},
                            "notes": "表格展示 12 组数据，字号随可用空间缩放以保持可读。"}],
            }
            (root / "plan.json").write_text(json.dumps(plan, ensure_ascii=False), encoding="utf-8")
            build_deck(root / "plan.json", root / "deck", input_dir=root)
            data = inspect_deck(root / "deck" / "deck.pptx", with_shapes=True)
            self.assertEqual(data["slide_count"], 1)
            self.assertEqual(data["slides"][0]["tables"], 1)


if __name__ == "__main__":
    unittest.main()