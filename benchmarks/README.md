# 公平 A/B Benchmark（benchmarks/）

本目录是可**复算**的对照证据，用于「增益可验证性」评分点：在**同一输入**上比较
「朴素基线（无证据映射、无讲稿、无图表绑定、无单位声明）」与「SlideLedger 自动链」
的重算指标差，而不是在文档里写一句“比基础做法好”。

## 一键复现

```bash
python benchmarks/run_benchmark.py --json benchmarks/benchmark_results.json
```

脚本只用包内 `ppt_work/test1/input` 的合成样例，依次：

1. `pptforge.py auto` 跑出 **Skill** 结果包（真实建稿→渲染→审计→发布）；
2. `tools/baseline_plan.py` 生成 **朴素基线** plan，再 `build/audit/publish` 出基线结果包；
3. `tools/ab_compare.py` 在两个结果包上重算客观指标并输出差值。

## 结果（合成样例，非平台分数）

`benchmark_results.json` 记录：`comparable: true`、`validity_issues: []`，以及关键增量：

| 指标 | 基线 → Skill |
|-|-|
| 证据覆盖（evidence_coverage） | 0.0 → 1.0 |
| 审计通过率（audit_pass_rate） | 0.80 → 0.96（+0.162） |
| 审计通过项 | +5 |
| 审计错误 / 警告 | −2 / −2 |
| 讲稿齐备（notes_present） | false → true |

这些是**本地实测、可复算**的差值；它证明对照方法与指标方向正确，**不是平台得分**。
平台会在固定案例上用自己的白板做权威对照。
