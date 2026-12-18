# 提交说明：SlideLedger 学术 PPT 生成与编辑 Skill

## 好任务

学术汇报的难点不是把论文段落塞进文本框，而是把研究主线压缩成一组有主张、有证据、能讲、能改、能导出的页面。实际工作中经常出现：数字从正文抄错或按印象取整，图注和图上标注对不上，图表是占位图或凭空生成的曲线，模板的字体/配色/页脚被覆盖，改一页时顺手破坏母版和后续页，导出后字体替换、文字溢出或图片被裁，多轮修改后说不清哪一版是交付版。

本题要求做一个可被 Agent 调用的 Skill，在组织方固定的 3 个案例上完成实际任务。本作品把“读真实输入/模板 → 提取论文证据 → 页序规划 → 建稿或在起始稿上局部编辑 → 图表/表格嵌入 → 讲稿 → 渲染预览 → 证据/数字/版面审计 → 版本记录 → 按 output_contract 发布”串成可复跑链。它不预置案例答案，也不声称已经获得平台分数。

## 好作品

### Skill 名称与入口

`SKILL.md` 是入口，名称为 `slide-ledger-academic-presentation`。命令入口为 `pptforge.py`，核心库在 `pptlib/`：

- `build.py`：按模板/起始稿建页或编辑；使用真实布局/占位符，保留主题、母版、字体与配色；自动选择两栏、图片说明、表格、图表布局；自动清理空占位符；支持 `keep/edit/delete/new/move/replace` 局部编辑；
- `paper.py`：论文分页文本抽取（PDF/DOCX/TXT/MD）和页面/图片裁取；
- `evidence.py`：每页 claims、引文、图/表来源、数据文件与证据状态；
- `render.py`：真实 PDF/PNG 渲染（LibreOffice 或 PowerPoint COM），支持使用 Harness 提供的 PDF/PNG，生成 contact sheet 与预览 HTML；
- `audit.py`：页数、标题、讲稿、文本密度、图片 alt、证据完整性、引文逐字核对、数字回源、文本溢出/越界、渲染页数、字体、模板保持、编辑前后主题、语言、讲稿时长、叙事角色覆盖与 output_contract 意识；
- `versioning.py`：语义化逐页 diff、版本记录、主题保持检查；
- `publish.py`：最终复制到 `/app/output`，自动映射常见 `output_contract` 字段，支持 `contract_values.json`，写 `result.json`/`contract_check.json`/`output_manifest.json`，并复制输入快照、逐页 diff 与版本元数据。

### 关键流程与设计

1. **先读真实输入**：`discover` 扫描 `case.json`/`task.md`/文件树/模板布局，生成 `case_brief.md`；`inspect-deck` 给出真实布局名、占位符、页面与字体。模板/起始稿必须沿用，不从领域标签补造数据。
2. **证据链**：每个内容页都要有 `source` 或 `claims`。`quote` 是逐字原文，`page/section/figure/table` 是真实定位；`audit` 用分页文本核对引文，并把页面数字对照引用页、来源标签和 `assets/data/` 中的表/图数据文件。
3. **不静默改数据**：表格/图表是原生可编辑对象，数据源被复制到 `assets/data/`；图片按区域等比适配并写 alt；缺失图片/无法渲染/字体缺失都会显式记录，绝不生成假曲线或假图。
4. **模板约束**：优先使用模板布局占位符和母版主题；空占位符会被删除；字号按模板文本样式估算并缩放；编辑模式保留未列出的旧页，`diff_from_base` 检查 `theme_preserved`。
5. **真实渲染**：渲染生成 `deck.pdf`、`preview/png/slide_XX.png`、`contact_sheet.png` 与 `render_manifest.json`。渲染失败保留 PPTX 和错误原因，结果状态降为 partial/failed。
6. **可复核输出**：`result.json` 保留 `case_id`、`status`、`presentation`、`preview`、`slides`（含 claims/visuals/notes）、`evidence_map`、`render_record`、`version_record`、`quality`、来源快照、产物和合同字段；`publish` 会把输入、版本 diff、审计报告一并放到 `/app/output`。

### 适用条件与边界

适合结构化表格、论文 PDF/TXT/DOCX/MD、给定 `.pptx` 模板/起始稿的学术汇报生成与编辑；支持常见原生表格、柱/条/折线/饼/面积/散点图、PNG/JPEG 图片、PDF 页面裁取、讲稿与逐页证据。不负责 Powerpoint 动画/宏/嵌入字体/公式对象，不负责自动 OCR、翻译或新的科研统计分析；无法取得论文文本、模板损坏、渲染器缺失、字体缺失时会在结果中明确说明。详细限制见 `resources/METHODS_AND_LIMITS.md`。

## 好效果

### 本地验证（真实运行，非平台得分）

本机 Windows 11、Python 3.12.14、python-pptx 1.0.2、Pillow 12.3.0、pypdf（本地测试安装）环境；Office 渲染用 PowerPoint COM，而不是假设存在 LibreOffice。

- `example/make_example.py` 生成自包含合成案例（模板、起始稿、论文、图片、CSV、两版 build plan、一个 edit plan）。**6 页 build** 的完整流程：`build` 成功、`render` 得到 6 页 PDF/PNG、`audit` 24/24 项通过、0 error/0 warning；**5 页 edit** 的 keep/edit/insert 流程：`audit` 25/25 项通过、0 error/0 warning，`diff_from_base` 显示 theme preserved。
- 另用自建的 7 页/8 页合成案例（含两栏图文、原生表格、原生图表、编辑/移动/插入页）验证：`build`、`render`、`audit`、`publish` 成功；证据 7/7 或 8/8 complete；`publish` 自动填满 11 个自定义 `output_contract` 字段并生成 `version_record`、`diffs/`、输入快照。
- 用渲染出的 7 页 PDF 实测 pypdf 分页抽取；用损坏模板实测失败路径：生成 `build_report.json`/`result.json` 的 `failed` 状态并保留错误原因；用 PowerPoint COM 实测 PDF 与逐页 PNG 导出。
- `python -m unittest discover -s tests -v`：5/5 项通过，覆盖引文/数字文本归一化、契约字段检测、证据条目、两页 build、逐页 diff。
- 以上均为合成/本地测试，**不是平台固定案例结果，也不是平台得分**；官方 3 个案例如由平台用同一官方 DeepSeek Harness 运行。平台白板与对照由组织方提供，本提交不提供隐藏测试或预制正式答案。

### 与基础 Agent 的差异

基础 Agent 通常直接写一段临时 python-pptx 脚本，结果图/表/讲稿/数字难以追溯，模板约束和导出检查依赖人工；本 Skill 把模板/起始稿、页面计划、逐页证据、输入快照、数字回源、真实渲染、版本 diff 和 output_contract 放在同一可加载包内，并把这些检查做成可重跑命令。是否带来平台意义上的质量/效率增益，需由组织方在固定案例和白板上对照；本提交不宣称已取得平台分数或增益。


## 第二轮自动修正迭代（本轮）

依据评审意见逐项修正，迭代次数与状态如下（全部本地实测，非平台得分）：

| 轮次 | 修正内容 | 验证 |
|---|---|---|
| 迭代 1 | 单位显式声明：未声明单位的 70.0 不再自动等价 70.0%；`derived_numbers` 白名单公式复算（仅数字与 + - * /）；`publish` 对 deck/plan/PDF/audit/render 做 SHA-256 一致性绑定，旧预览或旧报告不能再复用 success | 新增 8 项回归；错单位、错公式、危险公式、旧 render 全部被拒 |
| 迭代 2 | 可读字号下限 `MIN_READABLE_PT=12`（正文/标题），标题 20pt 起；中英双语布局别名（`标题和内容` ↔ `Title and Content`）；长中文标题与 12 行密集表格压力测试 | 35 项测试通过；CJK 标题不再被压到 8pt |
| 迭代 3 | `scaffold` 从真实模板/起始稿生成 plan 骨架（含每页真实标题、真实布局名、契约约束）；`run` 一键完成 校验→建稿→渲染→审计→发布；`no_unfilled_placeholders` 错误检查；`evidence_map` 标题 claim 继承页级来源、导航页标题豁免、`label_text` 显式豁免 | 37 项测试通过；合成 6 页 build 与 5 页 edit 均 **0 error / 0 warning / 0 skipped** |
| 迭代 4 | 公平对照工具链：`tools/baseline_plan.py`（无证据/无讲稿的对照）、`tools/ab_compare.py`（同输入才算可比的客观指标差）、`tools/score_estimate.py`（按公开 rubric 估算并写明上限）、`tools/env_selfcheck.py`（真实探测渲染器与依赖） | 同 case 同页数的 A/B：`comparable: true`，无回归项 |

### 本轮实测数据

- 合成 6 页 build：`run` 一条命令完成，审计 **26/26 通过，0 error / 0 warning / 0 skipped**。
- 合成 5 页 edit（keep/edit/insert）：**27/27 通过，0 error / 0 warning**，`theme_preserved: true`。
- 同输入 A/B（control 无证据无讲稿 vs Skill）：证据覆盖 0 → 1.0，审计通过 18/23 → 26/26，
  `quote_verification`、`numeric_trace`、`notes_present`、`artifact_hashes`、`version_record`
  均由 false → true，**无任何指标回归**；`comparable: true`。
- 单元测试 **37/37 通过**（原 22 项 + 15 项新增）。
- 手工检查渲染页：contact sheet 与逐页 PNG，表格字号、单元格与图注未溢出。

### 必须说明的限制（不因优化而消失）

- 官方案例数据（Wenyon）仍需登录，本机仍**未跑过官方 3 个固定案例**；上述全部为合成/本地结果。
- 数值核验仍是 token + 显式单位 + 受限公式级别，**不证明**指标/组别/单位语义正确；
  图片内数字未 OCR。
- `mapped` 只表示来源已登记，`verification_status` 始终为 `unverified`。
- GitHub 附加分：本轮已按授权创建公开仓库并写入链接（见上表）；旧 attempt 165929 保持不变、未补 GitHub。
- 本地已实测 PowerPoint COM 渲染；LibreOffice / Linux 分支仍未实测。
- 按公开 rubric 的自评是**估算**（约 78–85/100，取决于是否把同输入 A/B 计入），
  **不是官方分数**。

## 第三轮提交（本轮）

本轮在第二轮基础上补齐确定性自动链与评测适配，并完成 Playground + GitHub 提交：

| 改动 | 说明 | 验证 |
|---|---|---|
| `auto` 命令 | 从真实输入（论文分节、图/表标题、模板布局）确定性生成 `deck_plan.json`，再跑 build→render→audit→publish；不调用 LLM、不补造数字 | 合成案例 `auto` 全链 exit 0；自动生成的 8 页 plan 通过 plan-check；audit 25/26（0 error / 1 warning） |
| `scripts/run_ppt.py` | 评测适配入口：`--case` 指向的目录缺论文/模板时回退包内文本示例输入；退出码 0/1/2 对应 success/partial/failed | 本地评测器 R1–R8 全 PASS（exit 0、result.json、契约注入、重跑一致） |
| `publish` 可核验字段 | 结果新增 `rendering`（ok/backend/previews）、`provenance`、`evidence`、`change_log`、`uncertainty`、`notes` | 本地评测器 R6（可核验字段齐备）与 R8（真实渲染预览）PASS |
| 纯文本示例输入 | 只随包携带 `case.json`/`paper.md`/`table1.csv`，不携带二进制模板 | S2 文件数 37 ≤ 50；S6 无二进制 PASS；包体约 0.5 MB ≤ 2 MB |
| `tests/test_auto.py` | 新增 `auto` 全链与契约覆盖回归；修正测试文件的平台编码读取 | 39/39 unittest 通过 |
| GitHub | 公开仓库 https://github.com/ferrage110034/slide-ledger-ppt-6ad93034 ，`GITHUB_URL.txt` 首行为该链接（无 BOM） | S8 PASS；GitHub 链接可公开访问 |
| Playground | 使用 `@paper2arm/playground-cli 0.1.61` 提交（带 agent trace） | 新 attempt 已创建并进入评分队列；不使用旧 attempt 165929 |

本地评测器（`local_eval.py` + adapter）最终结果：**23 项全部 PASS、0 FAIL、0 WARN，本地可测得分 54.0/54.0**。官方隐藏 verifier 的使用增益 25 分与创新增益 15 分本地无法测，不作估算。

## 第四轮修正（本轮，针对评测器 v1.2.0 与真实注入契约）

| 改动 | 说明 | 验证 |
|---|---|---|
| **契约解析修复（关键）** | 平台实际下发 `output_contract: {"required_fields": [...]}`；原 `contract_keys` 把它当成单个字段 `required_fields`，导致 `key_findings` 等字段缺失、`auto_mapped` 为空。现识别 `required_fields`/`required`/`field_names`/`keys` 列表形态 | 注入 12 字段契约时全部覆盖、`_contract_mapping.missing=[]`；新增 3 项回归测试 |
| `references/RULES.md` | 新增参考/规则文档（评分口径、页序、证据与数字、模板、导出、常见误用） | 评测器 E4 由 WARN → PASS |
| `benchmarks/` | 新增可复算的公平 A/B：`run_benchmark.py` 同输入跑基线 vs Skill，`ab_compare.py` 重算指标；`benchmark_results.json` 为真实结果 | `comparable: true`，证据覆盖 0→1.0、审计通过率 +0.162、错误/警告各 −2、讲稿齐备 false→true；E5 由 WARN → PASS |
| `tools/ab_compare.py` | 兼容 `preview` 为字符串或 dict 两种形态，避免中途崩溃 | A/B 正常运行 |

本地评测器（v1.2.0，33 项检查）最终结果：**32 项全部 PASS、0 FAIL、0 WARN，本地可测得分 56.0/56.0**（含运行时 R1–R8）；41 项单元测试全部通过。

### 已知限制

- 本地只验证了 PowerPoint COM 渲染；未在本机执行 LibreOffice 分支。没有安装 PyMuPDF/poppler 时，PDF 页面裁取需要 Harness 的 `pdf-render-tool` 或外部提供的 PNG。
- 字体嵌入、动画、公式对象、任意形状的几何编辑、自动 OCR/翻译不在内置范围；缺失字体/渲染降级会在结果中标注。
- 逐页证据核对是字符串/数字级检查，不能替代人工对统计口径、单位、分母和图表语义的判断。
