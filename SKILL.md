---
name: slide-ledger-academic-presentation
description: >-
  Generate or edit an academic PPTX from a paper/manuscript using a supplied
  master/layout template or starting deck. Builds page-level claims, inserts
  real paper figures/tables/charts, writes speaker notes, maps every slide to
  source pages/figures, renders PDF/PNG previews, and audits evidence, numeric
  trace, layout and versions. Use when a task asks to create or revise a
  research presentation, fill a slide template, or deliver an editable deck
  with traceable sources.
---

# SlideLedger：从论文/材料到可复核的学术演示稿

**本地优化版：先读 `OPTIMIZATION_NOTES.md`。该文档覆盖本文及旧资源中较宽松的行为描述。** 证据 mapped 仅表示登记，不表示核验；缺条件的检查为 skipped。引文严格按源页定位，数字按完整 token 匹配，`allowed_numbers` 不再豁免。编辑多候选时必须提供明确 shape ID。

本 Skill 把“读真实输入 → 提取论文证据 → 页序规划 → 按模板建稿/在旧稿上局部编辑 → 渲染预览 → 证据/数字/版面审计 → 版本记录 → 按 output_contract 发布”串成可重复运行的链。**先读 `/input/case.json`、`task.md` 和材料，再实际运行脚本；不要只写方案，也不要把示例里的数字当正式答案。**

## 1. 先确定边界（必须）

1. 读 `/input/case.json`、同目录 `task.md`、`environment/resources.yaml`（若有）。把 `output_contract` 逐项抄成待验清单：字段名、类型、是否必填、文件名/路径、状态枚举、页数/时间/受众/语言约束。记录 `case_id` 原文。
2. 实际检查输入文件：论文 PDF/TXT/DOCX、模板 `.pptx`/`.potx`、起始稿 `.pptx`、图片、CSV/XLSX、数据字典。以真实文件名、列名、页数、布局和 `output_contract` 为准，不从领域标签补造数据。
3. 若提供了模板或起始稿，**必须**沿用其母版、布局、主题字体/配色与页脚风格；不要把模板换成内置默认主题。若确实没有模板，使用内置主题并在结果中写明 `template_used: false` 和原因。
4. 中间产物放 `/app/work`，最终结果放 `/app/output`。不要把 `/app/work` 里的草稿冒充最终交付版；最后必须 `publish`。
5. 不提交预制答案、正式案例输出或本 Skill 示例中的数字。不写账号、密码、令牌或 API Key。

## 2. 快速执行顺序

在 Skill 安装目录（评测约定 `/skills/weekly-skill`；以实际加载路径为准）运行。若系统只有 `python3`，把下面命令的 `python` 换成 `python3`。

```bash
# 1) 扫描输入，生成 case_brief.md/json（输出契约 + 文件清单 + 模板布局）
python pptforge.py discover --input /input --work /app/work

# 2) 提取论文分页文本（PDF 无文本工具时改用 --text；扫描件先 OCR）
python pptforge.py paper extract /input/<paper>.pdf --out /app/work/paper.json

# 3) 查看模板/起始稿的真实布局、占位符和主题
python pptforge.py inspect-deck /input/<template-or-deck>.pptx \
  --out /app/work/deck_inspect.json --with-shapes

# 4) 写 /app/work/deck_plan.json（或 edit_plan.json），先自检
python pptforge.py plan-check /app/work/deck_plan.json --input-dir /input

# 5) 建稿/编辑；一次一个版本目录，目录必须为空
python pptforge.py build /app/work/deck_plan.json --out /app/work/deck_v1 \
  --case /input/case.json --input-dir /input --label v1

# 6) 渲染真实 PDF/PNG，并逐页检查 preview/contact_sheet.png 和 preview/png/
python pptforge.py render /app/work/deck_v1/deck.pptx

# 7) 审计；先消灭 error，再处理 warning
python pptforge.py audit /app/work/deck_v1 --case /input/case.json

# 8) 根据预览/审计改 plan，再建 v2；保留版本并发布
python pptforge.py build /app/work/deck_plan.json --out /app/work/deck_v2 \
  --case /input/case.json --input-dir /input --label v2 --note "fixed overflow"
python pptforge.py render /app/work/deck_v2/deck.pptx
python pptforge.py audit /app/work/deck_v2 --case /input/case.json
python pptforge.py publish /app/work/deck_v2 --case /input/case.json \
  --out /app/output --history /app/work/deck_v1 /app/work/deck_v2
```

### 最快路径：一条命令

环境里已有可用的 plan 时，一条命令完成 校验 → 建稿 → 渲染 → 审计 → 发布：

```bash
python pptforge.py run --input /input --plan /app/work/deck_plan.json \
  --work /app/work --out /app/output --label v1
```

没有 plan 时，先让工具从真实输入生成骨架，再补内容：

```bash
python pptforge.py scaffold --input /input --work /app/work --out /app/work/deck_plan.json
```

`scaffold` 会读真实模板布局名（含中文/本地化名称）和起始稿每页标题，生成带 `<...>` 占位的骨架；`run` 的 `plan-check` 会把任何残留占位当作 error 拒绝，`audit` 也会报 `no_unfilled_placeholders`。**必须把每个 `<...>` 换成真实内容。**

### 全自动路径：`auto`（确定性、不调用 LLM）

没有现成 plan 时，一条命令从真实输入生成 plan 并跑完整链：

```bash
python pptforge.py auto --input /input --work /app/work --out /app/output --label v1
# 只生成 plan、不构建：
python pptforge.py auto --input /input --work /app/work --out /app/output --plan-only
```

`auto` 依次执行 discover+extract → 读取论文分节与图/表标题、模板布局后生成 `deck_plan.json`（每页要点自带原文 quote + 页码/章节定位，页数对齐 `case.json` 的 `slide_count`）→ plan-check → build → render → audit → publish。它不联网、不调用 LLM、不补造数字；审计 warning/error 会如实写进 `result.json`。`auto` 是快速得到**可运行、可复核**产物的路径；正式交付仍应按 §3/§7 复核 plan、预览和审计，必要时改用 `run` 手工修订。

### 评测适配入口（可选）

`scripts/run_ppt.py` 是 `auto` 的薄包装，便于评测框架调用：

```bash
python scripts/run_ppt.py --case /input/case.json --out /app/output [--work /app/work] [--label v1]
```

`--case` 指向的目录里如果已有论文/模板，就用真实输入；若只有 `case.json`（如本地评测沙箱），则回退到包内 `ppt_work/test1/input` 的文本示例输入，保证链路可跑。退出码：0=成功、1=partial、2=失败。

### 环境自检

```bash
python tools/env_selfcheck.py --input /input --work /app/work
```

返回 `ok` 表示核心链可运行；`partial` 表示没有可用 PDF 渲染器（必须降级并在结果里写明，不能声称已目视检查）；非零退出码表示缺必需依赖（`python-pptx`/`Pillow`/`lxml`）。

`discover` 会生成 `case_brief.md`；先读它，再决定案例是“从论文新建”还是“在起始稿上编辑”。

## 3. 规划：把论文变成可讲的页

- **主线**：研究问题/背景 → 方法/设计 → 结果（每个关键结果一页）→ 限制/边界 → 结论/下一步。每页只承担一个主张；标题写成结论句或判断句，不写“Results”。方法压到 3–5 个要点。
- **页数/时间**：按 `case.json` 的固定页数、受众和时长规划。经验值：8–10 分钟约 8–10 页；15 分钟约 12–15 页。每页 3–6 个要点，每条尽量 ≤25 个英文词/≤40 个汉字；避免整段复制摘要。
- **讲稿**：每页 `notes` 写清“这页要讲什么、数字怎么解释、过渡到下一页”，按约 130 词/分钟估算总时长；不要只写“见上文”。章节页/标题页也写简短开场或过渡。
- **证据**：每页写 `source` 或 `claims`。`quote` 必须是论文原文（可被审计逐字核对）；`page`、`section`、`figure`、`table` 写真实定位。总结/改写时把 `quote` 改成原文摘录，不要把转述当逐字引文。
- **数字**：保留原文数值、单位、精度和比较口径；不要按印象取整。审计会把页面数字与引用页/表/数据文件对照；派生数字（如百分比差）要在 `allowed_numbers` 里写明依据，或直接引用原文数值。

## 4. `deck_plan.json` 最小结构

完整字段见 `resources/PLAN_REFERENCE.md`。下面是示意（合成数据，**不是正式案例**）：

```json
{
  "schema_version": "slide-plan/1.0",
  "case_id": "<原样复制>",
  "mode": "build",
  "title": "Deck title",
  "paper": "paper.pdf",
  "template": "template.pptx",
  "constraints": {"audience": "lab meeting", "duration_min": 10, "slide_count": 10, "language": "en"},
  "slides": [
    {
      "id": "S1", "role": "title", "layout": "Title Slide",
      "title": "One-sentence take-home", "subtitle": "Authors | Venue",
      "notes": "Opening narration ...",
      "source": {"type": "text", "page": 1, "section": "Abstract", "quote": "Exact source sentence."}
    },
    {
      "id": "S2", "role": "methods", "layout": "Title and Content",
      "title": "Claim title",
      "bullets": ["Point one", "Point two"],
      "notes": "Explain the design ...",
      "claims": [
        {"claim": "Point one", "source": {"type": "text", "page": 2, "section": "Methods", "quote": "Exact sentence."}}
      ]
    }
  ]
}
```

- `layout` 用 `inspect-deck` 看到的真实布局名；不确定可省略，脚本会按内容选择。`layout` 也可写 0-based 布局索引。
- 图片用 `visual`：`{"path": "fig2.png", "caption": "Figure 2: ...", "alt": "...", "source": {...}}`；也可直接写 `{"pdf": "paper.pdf", "page": 4, "bbox": [0.08,0.18,0.92,0.72], "caption": "..."}` 现场裁取。`bbox` 是页面的 0–1 比例。
- 表格用 `table`：`columns` + `rows`，或 `data_path`（CSV/TSV，`header` 默认 true）；写清 `caption`、`source`、单位。版面会自动缩放，不要手改 PPTX。
- 图表用 `chart`：`type`、`categories` + `series`（或 `data_path`、`category_column`、`value_columns`）、`x_title`、`y_title`、`caption`、`source`。支持 column/bar/stacked/line/pie/doughnut/area/scatter；不要用生成式“占位曲线”代替论文图。
- 左右两栏用 `left`/`right`，每栏可含 `title`、`bullets`、`visual`/`table`/`chart`、`caption`、`source`；模板没有两栏布局时脚本会按主题组合，但优先选用模板的 Two Content/Picture with Caption 等布局。
- 一页同时有要点和图片/表/图时，通常会自动选两栏布局；如果模板布局允许，可显式写 `layout`。

## 5. 编辑已有起始稿

优先采用**最小改动**：保留未改页的排版、图片、备注和页脚。

- 用 `mode: "edit"`、`base_deck: "starter.pptx"`、`keep_unlisted: true`，在 `operations` 中列修改：
  - `{"action":"keep","base_index":1,"source":{...}}`：保留页，仅补充证据映射；
  - `{"action":"edit","base_index":4,"title":"...","bullets":[...],"notes":"..."}`：只替换给出的字段；
  - `{"action":"delete","base_index":6}`、`{"action":"move","base_index":7,"to_index":6}`；
  - `{"action":"new","insert_after":4,"layout":"Title and Content", ...}`：按模板布局插入新页；
  - `{"action":"replace","base_index":3, ...}`：用新页替换旧页（必要时才用）。
- 也可用“最终顺序”模式：`mode: "edit"` + `slides` 列表，每项用 `base_index` 引用旧页或 `action:"new"` 新建；未列出的旧页默认删除，除非 `keep_unlisted: true`。此时 `slides` 顺序就是最终顺序。
- `base_index` 是起始稿 1-based 页序。不要手改 `.pptx`；所有改动写进 plan，重跑可回退/对比。`build` 会自动生成 `diff_from_base.json/md`。

## 6. 模板、版面与渲染

- 先 `inspect-deck --with-shapes` 看布局名、占位符类型/面积和现有页。脚本优先使用模板布局的占位符；只删除未使用的占位符，保留母版、主题字体、配色和页脚。
- 文本按占位符/文本框估算行数与字号并自动缩放；`audit` 会报告估算溢出和越界形状。仍溢出时**改 plan 文案**，不要改 PPTX 二进制。
- 图片按区域等比适配、居中、写入 alt 文本和图注；不拉伸、不裁掉坐标轴。低分辨率图会给出警告。表格/图表可原生编辑；数据源会复制到 `assets/data/`，供数值审计复算。
- 渲染优先用真实 Office 渲染：`pptforge.py render` 自动寻找 LibreOffice 或 Windows PowerPoint。若 Harness 提供 `office-renderer`/`pdf-render-tool`，可先用它生成 PDF/PNG，再运行：
  ```bash
  python pptforge.py render /app/work/deck_v1/deck.pptx \
    --existing-pdf /path/to/deck.pdf --existing-png-dir /path/to/pngs
  ```
  没有 PNG 转换器时，至少保留 PDF，并在结果里写明渲染降级；不要把 HTML 预览冒充 Office 导出。
- 生成后**逐页看** `preview/contact_sheet.png` 和 `preview/png/slide_XX.png`、`render_manifest.json`、`audit_report.json`。检查标题换行、图注、超框、页脚、字体替换、图表轴标签和图像裁切。

## 7. 审计与修订

`audit` 检查：PPTX 可打开/zip 完整、页数约束、标题/讲稿、文本密度、图片 alt、证据完整性、引文逐字核对、数字回源、估算文本溢出、形状越界、渲染 PDF/页数/PNG、字体可用性、模板使用、编辑前后主题保持、语言、讲稿时长和输出契约意识。

- **error** 必须修：例如缺标题、内容页缺讲稿、内容页缺证据、渲染失败、页数不符、编辑后主题丢失、构建错误。
- **warning** 尽量修：例如引文/数字未在源文本找到、文本过密、缺限制/结论角色、PPTX 字体在环境中缺失、无 PNG。无法修的要在 `result.json` 的 `limitations`/`uncertainties` 里如实写明。
- 数字审计用论文分页文本 + 引用页 + 表/图数据文件。派生数字写入 slide/plan 的 `allowed_numbers` 并写理由；不要把未核对数字说成原文。

## 8. 版本、输出与合同

- 每轮 `build` 用新目录（`deck_v1`、`deck_v2`…），保留 `version.json`、`diff_from_base`、`render_manifest`、`audit_report` 和 `assets/`。`publish --history ...` 会生成并复制 `version_record.json` 和 `diffs/`。
- `publish` 会再次审计、渲染（若缺 PDF）、把最终文件复制到 `/app/output`、写 `result.json`/`contract_check.json`/`output_manifest.json`，并复制 `sources/` 下的输入快照。
- 输出的 `result.json` 至少保留：`case_id`、`status`、`presentation`、`preview`、`slides`、`evidence_map`、`render_record`、`version_record`、`quality`、`uncertainties`、`limitations`、`sources`、`artifacts`，以及 `case.json` 的 `output_contract` 全部字段。`publish` 另外写入 `rendering`（渲染是否成功、后端、预览路径）、`provenance`、`evidence`、`change_log`、`uncertainty`、`notes` 等可核验字段。常见字段会自动映射；非标准字段用 `contract_values.json` 明确给值：
  ```json
  {"key_findings": ["...", "...", "..."], "custom_field": {"value": "...", "evidence": "..."}}
  ```
  运行 `python pptforge.py publish ... --contract-values /app/work/contract_values.json`。`contract_check.json` 会列出仍缺失/类型不符的字段。
- `status` 只用 `success`/`partial`/`failed`（若案例契约要求 `success|warning|error`，脚本会按契约映射）。`partial` 必须包含已完成的产物和明确限制；`failed` 说明失败原因。未核对/无法核对的字段写 `null` 或 `not_available`，不要编造。

## 9. 失败处理（不要静默）

- **PDF 无文本抽取器**：安装/使用 Harness 的 `pdf-text-tool` 或 `ocr-tool`，把文本保存后用 `paper extract --text`；没有文本证据就不能声称逐字引文已核对。
- **文本抽取乱码/丢字**：换工具或 OCR；在 `uncertainties` 记录方法/限制。不确定的图号/页码写 `uncertain`，不要猜。
- **无模板/模板损坏**：使用内置主题仍可交付，但 `template_used:false`，在 `limitations` 说明；不要伪造模板。
- **图片缺失/PDF 页无图**：保留原页并加明确“图不可用”说明，或改为原文表格/文字要点；绝不生成假曲线/假图。
- **渲染失败/字体缺失/页数不符**：保留已生成 PPTX 和部分产物，在 `render_manifest.json`/`result.json` 记录错误；修复字体/渲染器后重建。不要声称已目视检查未渲染的页。
- **页数/时长冲突**：先满足 `case.json` 的固定页数/页序；删除低价值内容，不要压缩到不可读。时间冲突在 `uncertainties` 说明。

## 10. 最小示例（仅演示接口，非正式案例）

`example/` 提供自包含的合成案例：`make_example.py` 会生成一个内置主题模板、一个合成论文文本、一张合成图、一张 CSV、两版 build plan（`deck_plan.json`/`deck_plan_v2.json`）和一个 edit plan（`edit_plan.json`）；`deck_plan.json` 演示标题页、两栏图文页、表格页、限制页和结论页。运行：

```bash
python example/make_example.py --out example/_run
cd example/_run
python ../../pptforge.py build deck_plan.json --out deck_v1 --input-dir . --label v1
python ../../pptforge.py render deck_v1/deck.pptx
python ../../pptforge.py audit deck_v1
```

示例中的数字是合成数据，**不是平台固定案例答案**。正式案例必须用真实输入重新提取、规划和运行。

## 11. 资源

- `resources/PLAN_REFERENCE.md`：plan 全字段、布局/图表/编辑操作说明。
- `resources/TEMPLATE_GUIDE.md`：模板/母版/占位符、编辑保真和渲染检查。
- `resources/METHODS_AND_LIMITS.md`：方法、公式/口径、能力边界和已知限制。
- `resources/QA_CHECKLIST.md`：逐项自查清单。
- `resources/OUTPUT_CONTRACT.md`：结果字段、状态、`contract_values` 和失败样例。
- `resources/EXAMPLE_DECK_PLAN.json`、`resources/EXAMPLE_EDIT_PLAN.json`：合成输入/编辑计划示例。
- `tests/`：39 项 unittest（`python -m unittest discover -s tests -v`），含 `test_auto.py` 对 `auto` 全链与契约覆盖的回归。
- `ppt_work/test1/input/`：文本示例输入（`case.json`/`paper.md`/`table1.csv`），供 `auto` 与适配入口离线自测；不含二进制模板。
- `GITHUB_URL.txt`：本 Skill 的公开仓库链接。`GITHUB_URL.txt` 与包内文本均为 UTF-8 无 BOM。
- 依赖：Python 3.10+、`python-pptx`、`Pillow`、`lxml`；可选 `pypdf`/`PyMuPDF`/`pdftotext`、LibreOffice 或 PowerPoint COM、`pdftoppm`/`pdfinfo`/`pdffonts`。无网络、无外部数据请求。
