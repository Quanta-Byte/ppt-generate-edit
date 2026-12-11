---
name: academic-ppt-engine
description: >-
  Build or edit an academic presentation (学术 PPT / 幻灯片) from a paper or
  research material, with page-level claims, evidence mapping, speaker notes,
  template fidelity, and rendered PDF/PNG previews. Trigger when the task asks
  to 生成/编辑学术 PPT、组会汇报、答辩、开题/中期、项目评审 slides, or to turn a
  paper into a talk deck, fill a template, or revise an existing deck for a new
  audience. Do NOT trigger for literature reviews, novel plotting algorithms,
  academic writing polish, or PPT software development.
---

# Academic PPT Engine

把一个真实的论文/研究材料组织成**可讲、证据可追溯、可编辑、符合模板、导出不塌版**的学术演示稿。本 Skill 负责页级内容取舍、主张-证据绑定、模板槽位填充、图表溯源、局部编辑与版本管理、渲染审计与交付打包；**不负责**文献综述、绘图算法创新、学术写作润色、PPT 软件本体开发。

## 铁律（先读，违背即失效）

1. **事实优先**：一切数字、图题、表值、引用编号以 `/input` 下的真实 PDF/材料与 `source_facts.json` 为准。禁止凭印象取整、禁止编造曲线、禁止把摘要当正文摘抄。
2. **脚本批处理优先**：预算只有 **64 次模型请求 / 900 秒 / 单次 16384 token**。能用脚本完成的（解析、构图、渲染、审计、diff）不要用模型逐条手工做。模型只负责"读材料 + 写 `deck_ir.json`（内容取舍与主张）+ 依据审计结果定向修复"。
3. **早落盘**：跑出第一个可打开的 `v1.pptx` 就立刻把整套可核验产物写进 `/app/output`（含 `result.json`），再进入渲染校验与精修。绝不在临近预算耗尽时才落盘。
4. **诚实记录**：信息缺失、位图无法取数、字体/工具缺失时，在 `status` / `uncertainty` 里如实写，不冒充成功。二进制产物（`.pptx/.pdf/.png`）只出现在 `/app/output` 与 `/app/work`，永远不进提交包。
5. **模板保真**：复用模板 `slide_layouts`、母版、主题色、字体与页脚；**禁止**编辑母版、禁止推倒重做。

## 目录约定

- 本文件所在目录记为 `$SKILL_DIR`（评测时通常是 `/skills/weekly-skill`）。
- 输入：`/input/case.json`、`/input/task.md`、真实 PDF、模板/起始稿 `.pptx`、`/input/environment/resources.yaml`（可能位于子目录）。
- 工作目录：`/app/work`（中间产物）。最终交付：`/app/output`。
- 脚本统一在 `$SKILL_DIR/scripts/`，用 `python3` 运行，均带 `--help`。

## 六阶段闭环（每个阶段有 Gate）

先运行 Stage 0 的命令，读它的输出，再往下走。每步只做必要的模型思考。

### Stage 0 — 环境与输入探查

```bash
python3 "$SKILL_DIR/scripts/inspect_case.py" \
  --case-dir /input --work-dir /app/work
```

读 `/app/work/case_profile.json` 与（若有）`template_profile.json`，确认：

- **任务类型**：`generate_from_paper`（从零生成）/ `fill_template`（模板填充）/ `edit_existing`（起始稿编辑改写）。
- **硬约束**：页数、时长、受众、语言、母版，以及 `output_contract` 的字段名（`result.json` 必须逐字段填）。
- **输入文件**：PDF 列表、模板/起始稿路径、`resources.yaml` 里声明的可用工具（pdf-text/pdf-render/ocr/office-renderer/font-discovery 等）。

**Gate**：能说清"任务类型 + 硬约束 + output_contract 字段 + 输入文件清单"。缺环境依赖（如 python-pptx 不可用）时，先按 `references/exception_playbook.md` 第 8/6 条处理并记录。

### Stage 1 — 论文全量解析，建立事实底座

```bash
mkdir -p /app/work/assets
python3 "$SKILL_DIR/scripts/extract_pdf_facts.py" \
  --pdf <PDF1> --pdf <PDF2> \
  --work-dir /app/work --assets-dir /app/work/assets
```

读 `/app/work/source_facts.json`：`sections`（章节）、`tables`（表格）、`figures`（图与题注/裁剪资产）、`numbers`（含上下文的数值）、`uncertainty`。

**Gate**：关键数字、图表编号、章节定位都在 `source_facts.json` 里有据可查；扫描件/无图/无法取数等情况已出现在 `uncertainty`。

### Stage 2 — 主张-证据-槽位规划（写 `deck_ir.json`）

这是**模型的核心思考环节**。依据 `case.json` 的受众/页数/时长，参考 `references/audience_profiles.yaml` 选叙事节奏，把内容取舍与重排写成 `/app/work/deck_ir.json`（Schema：`$SKILL_DIR/schemas/deck_ir.schema.json`）。每页必须声明：

- `role`（叙事角色：problem/method/experiment/result/comparison/limitation/section 等）
- `headline`（单页核心主张，一句能站住的话）
- `slots`（槽位：`title` / `body`，body 用 `points`，遵守每页 ≤4 要点、每点字数上限——中文 ≤15 字、英文 ≤80 字）
- `figures`（每张图带 `strategy` 与 `source`）
- `evidence`（证据锚点：页码/章节/表号/图号/原句摘录）
- `notes`（Speaker Notes：讲解逻辑 + 时间分配 + 证据出处）

生成模式与编辑模式都写同一个 `deck_ir.json`；编辑模式额外写 `edits` 数组（见 Stage 4）。

**Gate**：`deck_ir.json` 通过 `python3 -m jsonschema -i /app/work/deck_ir.json "$SKILL_DIR/schemas/deck_ir.schema.json"`（无 jsonschema 时人工核对必填字段）。

### Stage 3 — 图表溯源（严格走决策树）

```
有原始矢量/位图且带题注            -> cite_original_crop（裁剪自原 PDF，保留编号/单位/出处）
有可核验结构化数据表且需可视化      -> redraw_from_verified_table（只从 source_facts.json 取数）
材料缺图或位图无法取数              -> missing_or_unextractable（不放假曲线，uncertainty 披露）
```

Stage 1 已用 `cite_original_crop` 把可裁剪的图存进 `/app/work/assets/`；`deck_ir.json` 的 `figures[].asset` 指向这些文件。需要 `redraw_from_verified_table` 时，写一个一次性绘图脚本（用 matplotlib），**数值必须从 `source_facts.json` 的 `tables` 读取**，禁止硬编码，图注沿用原文编号/单位。详见 `references/exception_playbook.md`。

**Gate**：每张上屏图都有明确 `strategy` 与 `source`；没有"凭空生成的曲线"。

### Stage 4 — 模板保真构建 / 外科手术式编辑 + 版本快照

生成/填充模式：

```bash
python3 "$SKILL_DIR/scripts/pptx_composer.py" generate \
  --template <模板.pptx> --deck-ir /app/work/deck_ir.json \
  --out /app/work/v1.pptx
```

编辑模式（先快照 `v0_baseline.pptx`，只改 `edits` 指定的页，保护其余页与母版）：

```bash
python3 "$SKILL_DIR/scripts/pptx_composer.py" edit \
  --template <起始稿.pptx> --deck-ir /app/work/deck_ir.json \
  --out /app/work/v1.pptx --snapshot-dir /app/work
```

**Gate**：`v1.pptx` 已生成、可打开；`deck_ir.json` 的每个证据点都能在该页文本/备注/映射中找到对应。

### Stage 5 — 渲染导出 + 自动化审计 + 受控自修复

```bash
python3 "$SKILL_DIR/scripts/render_and_audit.py" \
  --pptx /app/work/v1.pptx --work-dir /app/work \
  --source-facts /app/work/source_facts.json \
  --deck-ir /app/work/deck_ir.json \
  --max-slides <页数上限>
```

读 `/app/work/render_audit.json`：页数合规、溢出风险、空占位符、字体缺失、图片畸变、**数字与 `source_facts.json` 不一致（错抄/违规四舍五入）**、证据覆盖率。按 `repair_actions` 定向修复 `deck_ir.json`（或一次性修复脚本），**最多修 2 轮**，每轮重跑 composer 与 audit，避免耗尽预算。

**Gate**：`render_audit.json` 的 `status` 为 `pass`（或至少无 `error` 级 finding，且所有 `warning` 都有解释）。

### Stage 6 — 交付打包与契约校验

```bash
python3 "$SKILL_DIR/scripts/version_and_package.py" diff \
  --v0 /app/work/v0_baseline.pptx --v1 /app/work/v1.pptx --work-dir /app/work \
  --label v1
python3 "$SKILL_DIR/scripts/version_and_package.py" evidence \
  --deck-ir /app/work/deck_ir.json --work-dir /app/work \
  --case-id <case_id>
python3 "$SKILL_DIR/scripts/version_and_package.py" package \
  --case-dir /input --work-dir /app/work --output-dir /app/output \
  --status success --sources <pdf1,pdf2> --uncertainty <摘要>
```

`package` 会把 `.pptx/.pdf/.png` 与 `evidence_map.json/.md`、`render_audit.json`、`version_log.json`、`diff_report.md` 复制进 `/app/output`，并按 `case.json` 的 `output_contract` 逐字段填充 `/app/output/result.json`（含 `case_id`、`status`、`sources`、`uncertainty`、`change_records`、`artifacts`）。

**Gate（最终）**：`/app/output/result.json` 存在、`_contract_valid == true`、`_validated == true`；`.pptx` 可打开、`.pdf/.png` 真实存在；`evidence_map`、`version_log`、`diff_report`、`render_audit` 齐全。任何字段缺失/文件缺失都要把 `status` 降为 `partial` 并在 `uncertainty` 写清，**绝不删除字段冒充成功**。

## 异常与降级

遇到问题先查 `references/exception_playbook.md`（8 类典型异常的识别与处置）。核心原则：**记录 > 猜测，早落盘 > 追求完美**。预算见底时执行第 9 条——立即落盘 `partial` 产物。

## 版本与回退

- 每次改动产出 `v0_baseline / v1 / v2 ...` 快照与 `diff_report.md`、`version_log.json`。
- 回退：`cp /app/work/v0_baseline.pptx <目标>`，或按 `diff` 输出里的 `rollback` 命令。
- 交付版始终以 `/app/output` 里的文件为准；`version_log.json` 要能说清"哪版是交付版、每轮改了什么、为什么改"。
