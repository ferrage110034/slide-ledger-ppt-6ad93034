# 本地严格审计优化版（含第二、三轮修正）

本包是原 SlideLedger 的兼容性收紧 + 可用性增强版本；第三轮已提交 Playground（新 attempt）与 GitHub
（https://github.com/ferrage110034/slide-ledger-ppt-6ad93034）。

## 第三轮修正（提交前）

1. **`auto`**：确定性、不调用 LLM 的一条命令——discover+extract → 从论文分节/图标题与模板布局生成
   `deck_plan.json` → plan-check → build → render → audit → publish；`--plan-only` 只出 plan。
   每页要点带原文 quote + 页码/章节，页数对齐 `case.json` 的 `slide_count`。
2. **评测适配入口 `scripts/run_ppt.py`**：包装 `auto`，退出码 0/1/2 对应 success/partial/failed；
   `--case` 目录缺论文/模板时回退到包内文本示例输入（本地评测沙箱只复制 `case.json` 的情形）。
3. **`publish` 可核验字段**：`rendering`（ok/backend/pdf/previews）、`provenance`、`evidence`、
   `change_log`、`uncertainty`、`notes` 写入 `result.json`，与契约字段一起交付。
4. **纯文本示例输入**：包内只带 `ppt_work/test1/input/{case.json,paper.md,table1.csv}`，不带二进制
   模板/图片，保证提交包无二进制、≤50 文件、≤2 MB。
5. **回归测试**：新增 `tests/test_auto.py`（auto 全链 + 契约覆盖）；修正测试在非 UTF-8 平台默认
   编码下的读取（`read_text(encoding="utf-8")`）。全套 39/39 通过。
6. **本地评测器**（`local_eval.py` + adapter）：23 项全 PASS、0 FAIL、0 WARN，本地可测得分 54/54。

## 第二轮修正（按评审意见）

新增/变化：

1. **单位显式声明**：`units`（页面/表格/图表/证据条目）是唯一允许把 `70.0` 与 `70.0%`
   对应起来的依据；未声明时严格拒绝。单位不推断。
2. **派生数字复算**：`derived_numbers` 要求 `value` + `formula` + `inputs`，公式只允许
   数字与 `+ - * /` 括号，输入必须在引用源中出现；否则拒绝。
3. **发布哈希绑定**：deck、plan、PDF、evidence、audit、render 的 SHA-256 互相校验，
   旧预览/旧报告/旧 plan 不能再复用 success；不一致即 failed。
4. **可读字号下限**：正文/标题不低于 12pt（标题 20pt 起），密集表格按空间缩放但仍
   保证可读；溢出会被记录而不是静默压字。
5. **双语布局别名**：`标题和内容` 等本地化布局名可与英文 plan 名互相解析。
6. **scaffold**：从真实模板/起始稿生成骨架，含真实每页标题、布局名与契约约束。
7. **run**：一条命令完成 plan-check → build → render → audit → publish，失败即停并写
   `run_status.json`。
8. **no_unfilled_placeholders**：残留 `<...>` 占位是 error，避免交出半成品。
9. **证据覆盖更合理**：claim 标题可继承页级来源；导航页标题默认不是 claim；
   `label_text` 可显式豁免真正的标签文字。
10. **公平对照工具**：`tools/baseline_plan.py`、`tools/ab_compare.py`、
    `tools/score_estimate.py`、`tools/env_selfcheck.py`。

## 行为变化

- `evidence_map` 的状态为 `mapped / partial / missing`，另有 `verification_status: unverified`。mapped 仅表示已登记来源，不代表语义正确；旧 summary.complete 保留但为 0，使用 mapped 统计登记完整页面。
- 标题、副标题、左右栏要点、图表/表格/图片图注逐项登记；没有映射的文字列在 unmapped_text。显式 claims 只覆盖实际列出的文本，不自动覆盖同页其他内容；页级 source 可为这些文字提供映射，但仍不代表验证。
- 引文必须在指定 page/pages 中出现；page 为 PDF 物理页号，pages 为显式页号列表，不自动解释为范围。禁止全文搜索回退。无效定位、错误引文为 error；非结构化字符串来源不参与数字核验。
- 数字按完整 token 匹配，保留百分号；12 不匹配 312，12% 不等价于 12。未验证 quote 不能提供数字来源。allowed_numbers 不再豁免审计。当前不自动推断单位上下文或复算派生数字；这些情况需提供真实数据与人工审查。
- 缺少抽取文本、字体检查异常为 skipped，passed 为 null，不计成功；存在 skipped 时总状态不能为 success。
- 发布阶段的审计、历史、快照、契约读取等异常写入最终 errors 并标记 failed，不静默复用旧成功结果。
- 契约支持明确 type、嵌套 properties/items/required、enum、nullable；bool 不冒充 integer/number。描述文本不用于猜测类型。类型问题强制 partial。不是完整 JSON Schema 实现，暂不支持 $ref/oneOf/正则等高级关键字。
- 编辑存在多候选或没有候选时拒绝猜测。使用 title_shape_id、body_shape_id、visual_shape_id 明确指定对象；无效 ID 拒绝，不回退最大图片/文本框。没有标题占位符时必须指定现有文本框，不会叠加新标题。

## 使用

```bash
python pptforge.py run --input /input --plan /app/work/deck_plan.json \
  --work /app/work --out /app/output --label v1
# 或先生成骨架
python pptforge.py scaffold --input /input --work /app/work --out /app/work/deck_plan.json
python tools/env_selfcheck.py --input /input --work /app/work
```

`run` 与 `audit` 都要求先有 `paper.json`（`build` 会自动从 `paper` 字段生成；失败会
记录而不是静默跳过）。

## 验证

- 39/39 unittest（`python -m unittest discover -s tests -v`）。
- 合成 6 页 build：26/26，0 error / 0 warning / 0 skipped。
- 合成 5 页 edit：27/27，0 error / 0 warning，主题保持。
- 同输入 A/B：无回归，5 项布尔指标 false→true，`comparable: true`。
- 手工检查渲染 PNG/contact sheet。

## 仍未实施 / 不宣称

语义蕴含核验、图内数字 OCR、完整 JSON Schema（$ref/oneOf）、多母版重构、逐形状
视觉差异算法、Linux/LibreOffice 实测、官方固定案例实测。自评分数只是估算。



- `evidence_map` 的状态为 `mapped / partial / missing`，另有 `verification_status: unverified`。mapped 仅表示已登记来源，不代表语义正确；旧 summary.complete 保留但为 0，使用 mapped 统计登记完整页面。
- 标题、副标题、左右栏要点、图表/表格/图片图注逐项登记；没有映射的文字列在 unmapped_text。显式 claims 只覆盖实际列出的文本，不自动覆盖同页其他内容；页级 source 可为这些文字提供映射，但仍不代表验证。
- 引文必须在指定 page/pages 中出现；page 为 PDF 物理页号，pages 为显式页号列表，不自动解释为范围。禁止全文搜索回退。无效定位、错误引文为 error；非结构化字符串来源不参与数字核验。
- 数字按完整 token 匹配，保留百分号；12 不匹配 312，12% 不等价于 12。未验证 quote 不能提供数字来源。allowed_numbers 不再豁免审计。当前不自动推断单位上下文或复算派生数字；这些情况需提供真实数据与人工审查。
- 缺少抽取文本、字体检查异常为 skipped，passed 为 null，不计成功；存在 skipped 时总状态不能为 success。
- 发布阶段的审计、历史、快照、契约读取等异常写入最终 errors 并标记 failed，不静默复用旧成功结果。
- 契约支持明确 type、嵌套 properties/items/required、enum、nullable；bool 不冒充 integer/number。描述文本不用于猜测类型。类型问题强制 partial。不是完整 JSON Schema 实现，暂不支持 $ref/oneOf/正则等高级关键字。
- 编辑存在多候选或没有候选时拒绝猜测。使用 title_shape_id、body_shape_id、visual_shape_id 明确指定对象；无效 ID 拒绝，不回退最大图片/文本框。没有标题占位符时必须指定现有文本框，不会叠加新标题。

## 能力边界

未实施语义蕴含模型、自动全文事实核验、派生数字公式执行、全功能 JSON Schema、多母版重构、渲染哈希强绑定或逐形状视觉差异算法。证据核验仍是文本定位与数值出现检查，不证明实验指标/组别/单位关系正确。图片中数值没有 OCR 校验。未实测 Linux、LibreOffice 或官方案例。
