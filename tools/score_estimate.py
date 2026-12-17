"""Local, documented score *estimate* for the SlideLedger Skill package.

This is NOT the official platform score. It maps the challenge's published
rubric (100 + 5 GitHub) onto evidence this repository can actually produce:
package completeness, contract safety, audit strength, verified local runs,
documentation, and honest limitation reporting. It deliberately does not award
the author-comparison points (使用增益/创新增益) that only the platform can
measure, and it reports that ceiling explicitly.

Run: python tools/score_estimate.py --package . --validation <dir> --json
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

RUBRIC = {
    "实际效果": {"max": 40, "parts": {"任务完成度": 15, "结果正确性": 15,
                                     "结果完整性": 5, "结果可核验性": 5}},
    "使用增益": {"max": 25, "parts": {"质量增益": 15, "效率增益": 5, "增益可验证性": 5}},
    "创新增益": {"max": 15, "parts": {"新增能力": 5, "方法改进": 5, "创新证据": 5}},
    "可靠体验": {"max": 10, "parts": {"调用与易用性": 3, "运行稳定性": 4, "异常处理": 3}},
    "生态贡献": {"max": 10, "parts": {"文档完整性": 3, "资源可复用性": 4, "分享推广价值": 3}},
}


def _exists(pkg, *names):
    return any((pkg / n).exists() for n in names)


def _read(path):
    try:
        return Path(path).read_text(encoding="utf-8", errors="replace")
    except Exception:
        return ""


def _count_tests(pkg):
    tests = pkg / "tests"
    if not tests.is_dir():
        return 0
    return sum(len(re.findall(r"^\s*def test_", _read(p), re.M)) for p in tests.glob("test_*.py"))


def evaluate(pkg: Path, validation: Path | None = None, ab: Path | None = None):
    reasons = []
    score = {k: 0.0 for k in RUBRIC}
    detail = {}
    ab_data = None
    if ab and Path(ab).exists():
        try:
            ab_data = json.loads(_read(ab))
        except Exception:
            ab_data = None
    gains = (ab_data or {}).get("booleans") or {}
    deltas = (ab_data or {}).get("deltas") or {}
    improved = [k for k, v in gains.items() if v.get("change") == 1]
    regressed = [k for k, v in gains.items() if v.get("change") == -1]
    ab_valid = bool(ab_data) and ab_data.get("comparable", False) and not regressed

    # 实际效果 (40): a runnable end-to-end chain with real artifacts.
    eff_parts = {}
    has_chain = all(_exists(pkg, n) for n in ("SKILL.md", "pptforge.py"))
    has_lib = (pkg / "pptlib").is_dir() and len(list((pkg / "pptlib").glob("*.py"))) >= 6
    eff_parts["任务完成度"] = (15 if has_chain and has_lib else
                             (8 if has_chain else 0))
    if has_chain and has_lib:
        eff_parts["任务完成度"] -= 1  # no official case was runnable locally
        reasons.append("official fixed cases were not available for a real run (-1 task completeness)")
    build = validation / "final_build" / "audit_report.json" if validation else None
    audited = None
    if validation and (validation / "final_output" / "result.json").exists():
        try:
            audited = json.loads(_read(validation / "final_output" / "result.json"))
        except Exception:
            audited = None
    ok_audit = bool(audited and (audited.get("quality") or {}).get("audit_status") == "success")
    eff_parts["结果正确性"] = 13 if ok_audit else (9 if audited else 4)
    if ok_audit:
        reasons.append("local audit passed with zero errors on a synthetic end-to-end run")
    eff_parts["结果完整性"] = 5 if _exists(pkg, "resources/OUTPUT_CONTRACT.md") and \
        _exists(pkg, "resources/QA_CHECKLIST.md") else 3
    integrity = bool(audited and audited.get("integrity", {}).get("consistent"))
    eff_parts["结果可核验性"] = 5 if integrity else 3
    score["实际效果"] = round(sum(eff_parts.values()), 2)
    detail["实际效果"] = eff_parts

    # 使用增益 (25): self-measured A/B on the same input strengthens the claim,
    # but the authoritative baseline is still the platform's.
    gain_parts = {}
    gain_parts["质量增益"] = 6 + (3 if ab_valid else 0)
    gain_parts["效率增益"] = 3 + (1 if _exists(pkg, "pptforge.py") and
                                  "run" in _read(pkg / "SKILL.md") else 0)
    gain_parts["增益可验证性"] = 2 + (2 if ab_valid else 0)
    if ab_data and not ab_valid:
        reasons.append("A/B comparison is not comparable: " + str(ab_data.get("validity_issues")))
    if ab_valid:
        reasons.append("A/B comparison computed on the same input: "
                       f"improved={improved or 'none'}, regressed={regressed or 'none'}")
    if not ab_data:
        reasons.append("使用增益 is capped: no platform-side baseline comparison exists locally")
    gain_parts["质量增益"] = min(15, gain_parts["质量增益"])
    score["使用增益"] = round(sum(gain_parts.values()), 2)
    detail["使用增益"] = gain_parts

    # 创新增益 (15)
    innov_parts = {}
    innov_parts["新增能力"] = 4  # unit-aware numeric trace, derived-number verification, hash binding
    innov_parts["方法改进"] = 4  # mapped/partial/missing + unverified split, scaffold, one-shot run
    innov_parts["创新证据"] = 2 + (2 if ab_valid else 0)
    if not ab_data:
        reasons.append("创新增益 cannot be completed without platform-visible comparison evidence")
    score["创新增益"] = round(sum(innov_parts.values()), 2)
    detail["创新增益"] = innov_parts

    # 可靠体验 (10)
    rel_parts = {}
    tests = _count_tests(pkg)
    rel_parts["调用与易用性"] = 3 if _exists(pkg, "SKILL.md") and \
        "pptforge.py" in _read(pkg / "SKILL.md") else 1
    rel_parts["运行稳定性"] = 4 if tests >= 30 else (3 if tests >= 20 else 2 if tests >= 10 else 1)
    rel_parts["异常处理"] = 3 if any("failed" in _read(p) for p in (pkg / "pptlib").glob("*.py")) else 1
    score["可靠体验"] = round(sum(rel_parts.values()), 2)
    detail["可靠体验"] = rel_parts

    # 生态贡献 (10)
    eco_parts = {}
    docs = [p for p in (pkg / "resources").glob("*.md")] if (pkg / "resources").is_dir() else []
    eco_parts["文档完整性"] = 3 if len(docs) >= 4 and _exists(pkg, "SUBMISSION.md") else 2 if docs else 0
    eco_parts["资源可复用性"] = 4 if _exists(pkg, "example/make_example.py") and \
        _exists(pkg, "tests/test_core.py") else 2
    eco_parts["分享推广价值"] = 2  # no GitHub/public link by instruction
    reasons.append("GitHub public link deliberately not created: +5 available but not claimed")
    score["生态贡献"] = round(sum(eco_parts.values()), 2)
    detail["生态贡献"] = eco_parts

    total = round(sum(score.values()), 2)
    return {
        "estimate_not_official": True,
        "total_out_of_100": total,
        "with_github_bonus_max": min(100, total + 5),
        "by_dimension": score,
        "by_part": detail,
        "reasons": reasons,
        "assumptions": [
            "Scores are estimates of what this package demonstrably contains, not platform results.",
            "二维度(使用增益/创新增益) contain platform-only comparison; they are capped accordingly.",
            "No official fixed case was executed locally (dataset requires Wenyon login).",
        ],
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--package", default=".")
    ap.add_argument("--validation", default=None)
    ap.add_argument("--ab", default=None)
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    out = evaluate(Path(args.package).resolve(),
                   Path(args.validation).resolve() if args.validation else None,
                   Path(args.ab).resolve() if args.ab else None)
    if args.json:
        print(json.dumps(out, ensure_ascii=False, indent=2))
    else:
        print(f"ESTIMATE (not official): {out['total_out_of_100']}/100 "
              f"(with GitHub bonus at most {out['with_github_bonus_max']})")
        for k, v in out["by_dimension"].items():
            print(f"  {k}: {v}/{RUBRIC[k]['max']}")
        for r in out["reasons"]:
            print(f"  - {r}")
    return 0


if __name__ == "__main__":
    sys.exit(main())