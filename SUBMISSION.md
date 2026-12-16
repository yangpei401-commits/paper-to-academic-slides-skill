# SUBMISSION

## 1. 好任务（Task understanding）

本题要求把一篇**真实论文 PDF**转成可编辑的学术汇报 PPT，并同时满足四类约束：

1. **论文事实忠实**：PPT 的标题、作者、方法、结果数值/单位、图表与局限性必须来自实际 PDF，而不是文件名、标签或模板占位文字；扫描件/缺文本层必须如实说明，不能编造科学结论。
2. **模板/起始 deck 约束**：如有 `template.pptx` 或 `starting_deck.pptx`，必须沿用其母版、主题、版式、字体、页脚与页码，不得用默认模板重画或把页面压成整页图片；起始 deck 需要在其上编辑/适配。
3. **汇报约束**：满足页数（精确/上限/默认）、语言、听众、时长等要求；每页信息聚焦、可读、不过度溢出；每页有讲稿备注；图表引用与数值可追溯。
4. **交付契约**：`/app/output/result.json` 必须包含 `case_id` 与 `output_contract` 中所有原始字段，同时交付可编辑 `.pptx`、真实渲染的 `.pdf`/PNG 预览、页级证据映射、幻灯片计划、来源/哈希、版本与变更记录；对渲染失败、OCR、字体替换、推断字段等不确定性必须诚实记录。

本题的难点不在“调用一次 `python-pptx`”，而在于：PDF 版式/双栏/图表/表格/扫描件的鲁棒抽取；模板占位符几何与版式的匹配；真实 Office 渲染检查及不可用时的诚实降级；输出契约字段和嵌套路径的完整映射；以及让一个受限预算的 Agent 在 900 秒内稳定完成并复核质量。本 Skill 以 `plan.json` 作为唯一中间接口，把机械步骤脚本化，把科学判断、压缩改写和诚实报告留给 Agent。

## 2. 好作品（What was built）

### 2.1 结构

```text
SKILL.md                         运行契约、红线、快速路径、复核清单
SUBMISSION.md                    本说明
scripts/
  inspect_case.py                输入发现、模板/起始 deck 分类、约束与契约解析、起始 deck 文本读取、工具/依赖检测
  extract_paper.py               真实 PDF 文本/章节/图表/表格/引文抽取，扫描件 OCR 尝试，paper.json + digest
  plan_deck.py                   plan.json 的 draft / normalize / check（页数、引文、数值、图表引用、备注等）
  build_deck.py                  模板/起始 deck 感知的可编辑 PPTX 构建（占位符、图片比例、原生表格、页脚页码、备注、自动适配）
  render_and_audit.py            真实 Office 渲染优先、适配 office-renderer/pdf-render-tool、明确标注的示意降级、27 项审计（含语言匹配与讲稿证据引用）、run_summary.json、输出与 result.json 组装
  run_pipeline.py                端到端确定性封装
  validate_package.py            提交包自检（纯文本、数量/大小、frontmatter、语法、凭证扫描）
references/                      输入输出契约、抽取与证据、plan schema、模板/渲染契约、检查清单、故障排查
examples/                        明确标注为合成的 case/task/plan 示例
```

### 2.2 关键设计

- **真实文件读取**：`inspect_case.py` 扫描 `/input` 及 `case.json` 引用的外部文件，按文件内容/名称/`case.json` 键共同判定论文、模板与起始 deck；`extract_paper.py` 打开实际 PDF（PyMuPDF 优先，`pdftotext` 回退），不假设“答案层”。
- **证据可核验**：每条引文带页码、block/sentence id、locator 与原文 quote；`plan_deck.py check` 与 `render_and_audit.py audit` 分别检查引文匹配、带单位数值可追溯、图表引用可解析、页级证据映射完整；`evidence_map.json` 还包含 `numeric_evidence` 与逐 bullet 的 `bullet_evidence`（最佳支撑引文、页码、locator、匹配分数与 verified），并随结果交付。
- **模板保真**：模板模式移除示例页但保留母版/主题/版式；起始 deck 模式按索引原地复用并增删尾部页；记录受保护部件的 SHA-256，构建后校验 `template_parts_preserved`。版式按占位符类型/面积/正文区评分选择，文本写入占位符以继承模板样式，不扁平化为图片。
- **诚实渲染**：渲染顺序为环境变量指定 → LibreOffice/soffice 常见路径 → helper CLI 常见参数约定 → resources.yaml 提示；Windows PowerPoint COM 默认禁用（易挂起）。无真实渲染器时生成**明确标注**的示意预览、PDF/PNG/contact sheet，设置 `is_real_office_render=false` 与 limitation，最终 `status=partial`，绝不伪造真实渲染记录。
- **契约完备**：`finalize` 生成包含 `case_id` 的丰富 `result.json`，对所有 `output_contract` 字段做别名映射与名称启发式推断（记录 `contract_fields_present`、`contract_fields_inferred`、`contract_fields_unresolved`），并把 `deliverables/...` 等嵌套契约路径复制到 `/app/output` 对应位置，记录 `contract_paths_created` 与 `contract_validation`。
- **主线与语言质量**：自动草稿从支撑句生成 claim-style 标题（章节名仅作 fallback），在 plan/result 中记录 `storyline`（problem/method/main_result/limitation/takeaway）；`language_mismatch` 作为 `plan_deck.py check` 的 error，审计新增 `language_matches_task` 与 `notes_reference_evidence`，避免英文论文配中文任务时未翻译或讲稿缺少证据定位。
- **运行诊断**：`finalize` 输出 `run_summary.json`，集中记录 `status/status_reasons`、渲染器/是否真实渲染、审计摘要、模板保护、论文 OCR 状态、依赖/工具与契约字段统计，便于评测或人工快速定位 partial 原因。
- **降级与边界**：扫描 PDF 尝试 OCR（tesseract 或 `ocr-tool`，限制页数与超时，记录 `ocr_used`/`ocr_langs`/`ocr_dpi`/`ocr_truncated` 并要求核验数值）；完全无文本/OCR 不可用时，计划只生成明确的“文本提取受限”页与原始页面图像，不编造科学内容；PDF 损坏/加密、缺少 python-pptx 等均给出清晰失败信息与部分结果。若构建后某个后续阶段失败，已生成的 `.pptx`/PDF/预览会作为 `partial` 交付保留。
- **运行环境适配**：`inspect_case.py` 检查并记录 Python 模块（python-pptx、PyMuPDF、Pillow、PyYAML 等）与系统工具（LibreOffice/office-renderer、pdf-text-tool、pdf-render-tool、ocr-tool、font-discovery、tesseract 等）；缺失关键依赖时提前失败并说明原因。`template_priority` 优先遵循任务中的“编辑起始 deck / 使用模板”线索，否则比较主题/母版/版式哈希；OCR 或 unresolved 契约字段会令 `result.status=partial`，并记录 `status_reasons`。
- **可复核的本地测试**：仓库外的工作目录用合成案例 A/B/C 回归（不随包提交，避免二进制污染）：
  - Case A：英文 4 页论文 + 带页脚/页码模板 + 精确 7 页 + 11 个契约字段（含嵌套/未知字段），最终 7 页 `template_only`，27 项审计 0 fail 1 warn（唯一 warn 为本地无真实 Office 渲染器，示意降级），模板/主题/母版/版式哈希保持不变，`contract_fields_unresolved=[]`（`custom_deliverable` 通过推断字段填充）。
  - Case B：中文论文 + 5 页起始 deck + 上限 6 页 + `deliverables/...` 嵌套路径，最终 6 页，原地复用 5 页 + 新增 1 页，`base_mode=starting_deck`，`template_preserved=true`，4 个嵌套契约路径全部生成。
  - Case C：纯扫描无文本层 PDF（含合成图）+ 无模板 + 精确 5 页，tesseract 可用时执行 OCR（`ocr_used=true`，`ocr_dpi=300`，`status=partial` 且 `status_reasons` 含 `ocr_text_requires_verification`）并生成 5 页；无 OCR 路径也通过“文本提取受限”页安全降级，不抛异常、不编造内容。
  - Case A10：精确 10 页扩展，使用未使用引文自动插入“Background / Key results (cont.) / Key results (cont.) (2)”等实质内容页，`plan check` 0 error 0 warning，27 项审计 0 fail 1 warn。
  - 模板组合：任务文本明确要求“在起始 deck 基础上修改/起始/初稿/编辑”时优先保留 starting deck（`starting_deck_priority_task`）；无明确任务线索且主题/母版/版式哈希一致时保留 starting deck（`starting_deck_matches_template_design`）；无明确线索且哈希不一致时优先 template（`template_preferred_design_mismatch`）；两种模式下模板保护均为 true。
  - Case Complex：双栏合成论文（含公式文本块、schematic 示意图、data 图、表格）+ 模板，精确 8 页；`Fig. 1` 被分类为 `schematic` 且不携带数值结果 bullet，`Fig. 2` 分类为 `data`，`Table 1` 分类为 `table`，`paper.json.equations` 抽出 1 条公式；27 项审计 0 fail 1 warn。
  - 所有脚本 `py_compile`/内存 compile 检查通过；`validate_package.py` 检查包为纯文本、文件数与大小合规、无凭证，并扫描更广的 token 模式。

### 2.3 限制与诚实说明

- 当前开发机没有可用的 LibreOffice/soffice，PowerPoint COM 自动化在本环境会拒绝调用/挂起，因此本地测试的 PDF/PNG 预览来自**明确标注的示意 fallback**，不是真实 Office 渲染；本地 `result.json.status` 为 `partial` 正反映了这一限制。评测容器若有 `office-renderer`/LibreOffice，脚本会走真实渲染并把 `is_real_office_render` 置为 true。
- 抽取/规划是启发式脚手架，复杂双栏、公式、跨页表格、OCR 数字可能不完美；SKILL.md 要求 Agent 阅读 `paper_digest.md` 后改写/压缩 `plan.json`，不盲信草稿，并在 `uncertainty`/`limitations` 中保留 OCR/表格图像回退等说明。
- 未在本地运行平台官方的 “基础 Agent vs Skill Agent” 正式对照；三个固定案例的正式对照与得分由平台统一生成。本地仅完成了上述合成案例回归与损坏 PDF 失败测试，不宣称未测得的增益或分数。
- GitHub 公开作品仓库：<https://github.com/yangpei401-commits/paper-to-academic-slides-skill>（提交包根目录 `GITHUB_URL.txt` 第一行指向该仓库、第二行指向 `SKILL.md`；仓库仅包含文本 Skill 资源，不含测试二进制输出或任何凭证）。

## 3. 好效果（How to use / expected effect）

### 3.1 给 Agent 的最短指令

```bash
SKILL_DIR=/skills/weekly-skill
python3 "$SKILL_DIR/scripts/run_pipeline.py" --input /input --work /app/work --output /app/output --redraft
# 阅读 /app/work/paper_digest.md、/app/work/plan_summary.md、/input/task.md，必要时修改 /app/work/plan.json
python3 "$SKILL_DIR/scripts/plan_deck.py" check --work /app/work
python3 "$SKILL_DIR/scripts/run_pipeline.py" --input /input --work /app/work --output /app/output
```

或按 `SKILL.md` 的分步命令执行（inspect → extract → draft → 人工/Agent 复核 plan → normalize/check → build → render → audit → finalize）。脚本在 Linux 容器与本地均可运行，`python3`/`python-pptx`/PyMuPDF 缺失时会在 `case_info.json` 与错误信息中明确报告。

### 3.2 质量保障回路

1. `paper_digest.md` + `plan_summary.md` 让 Agent 用少量上下文掌握论文元数据、章节、图表与带定位的引文；
2. `plan_deck.py check` 在构建前拦截引文/数值/图表/页数/备注问题；
3. `build_summary.json`/`template_record.json` 证明版式选择与模板保护；
4. `audit_report.md` 的 27 项检查在交付前发现溢出、字号、文本重叠、讲稿重复、页脚页码、表格结构、空白页、整页图、字体、契约与渲染问题；
5. `result.json` 集中承载契约字段、证据映射、来源哈希、版本、变更与不确定性，便于评测与人工复核。
