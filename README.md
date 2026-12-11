# academic-ppt-engine

把一个论文/研究材料组织成**可讲、证据可追溯、可编辑、符合模板、导出不塌版**的学术演示稿的 Agent Skill。

## 这是什么

本仓库是一个可被 Agent 加载的 Skill，围绕"学术 PPT 生成与编辑"提供页级内容取舍、主张-证据绑定、模板槽位填充、图表溯源、局部编辑与版本管理、渲染审计与交付打包的完整闭环。它把真实科研材料（PDF 论文、`.pptx` 模板/起始稿）转成：

- 可编辑 `.pptx`（含逐页 Speaker Notes）
- 真实渲染的 `.pdf` 与逐页 `.png` 预览
- 页级证据映射（`evidence_map`）
- 版本与逐页 Diff（`version_log` / `diff_report`）
- 渲染审计报告（`render_audit`）
- 符合 `output_contract` 的 `result.json`

## 目录结构

```
SKILL.md                    入口：六阶段 SOP 与 Gate（Agent 读这个）
scripts/
  common.py                 共享工具（JSON IO、依赖探测、溢出估计、字体枚举）
  inspect_case.py           Stage 0 环境与输入探查 -> case_profile/template_profile
  extract_pdf_facts.py      Stage 1 论文解析 -> source_facts.json + assets/
  pptx_composer.py          Stage 4 模板保真构建 / 外科手术式编辑
  render_and_audit.py       Stage 5 渲染导出 + 自动化版面审计
  version_and_package.py    Stage 6 diff / evidence / package
schemas/
  deck_ir.schema.json       主张-证据-槽位中间表示 Schema
  evidence_map.schema.json  页级证据映射 Schema
references/
  audience_profiles.yaml    五类学术汇报场景的叙事节奏/页数分配/压缩扩写/术语规则
  exception_playbook.md     8 类典型异常的识别与降级处置 + 图表决策树
examples/
  minimal_example.md        最小调用示例（合成示例，非正式案例结果）
```

## 依赖

脚本刻意保持**零私有依赖、优雅降级**：

| 功能 | 首选 | 降级 |
|---|---|---|
| PDF 文本/坐标/渲染 | PyMuPDF（`fitz`/`pymupdf`） | `pdfplumber` → `pypdf` + `pdftotext` |
| PPTX 读写 | `python-pptx`（必需，缺失时报错并提示） | — |
| 渲染 | `soffice`（LibreOffice headless） | 平台 office-renderer / browser-automation |
| 逐页 PNG | `fitz` | `pdftoppm` |
| 字体检查 | `fc-list` | 无则跳过并记为 uncertainty |
| 绘图（可选） | `matplotlib` | 无则不重绘，改走 `cite_original_crop` |

安装（本机开发/评测环境）：

```bash
python3 -m pip install python-pptx pymupdf pdfplumber
```

`python-pptx` 为硬依赖；其余为可降级软依赖。

## 快速开始（Agent 视角）

```bash
export SKILL_DIR=/path/to/this/dir   # 评测时为 /skills/weekly-skill

# 0. 探查
python3 "$SKILL_DIR/scripts/inspect_case.py" --case-dir /input --work-dir /app/work
# 1. 解析事实底座
python3 "$SKILL_DIR/scripts/extract_pdf_facts.py" --pdf /input/paper.pdf \
  --work-dir /app/work --assets-dir /app/work/assets
# 2. （模型写 /app/work/deck_ir.json，见 examples/minimal_example.md）
# 3. 构图 / 编辑
python3 "$SKILL_DIR/scripts/pptx_composer.py" generate \
  --template /input/template.pptx --deck-ir /app/work/deck_ir.json --out /app/work/v1.pptx
# 4. 渲染审计
python3 "$SKILL_DIR/scripts/render_and_audit.py" --pptx /app/work/v1.pptx \
  --work-dir /app/work --source-facts /app/work/source_facts.json --deck-ir /app/work/deck_ir.json
# 5. 打包
python3 "$SKILL_DIR/scripts/version_and_package.py" evidence \
  --deck-ir /app/work/deck_ir.json --work-dir /app/work
python3 "$SKILL_DIR/scripts/version_and_package.py" package \
  --case-dir /input --work-dir /app/work --output-dir /app/output
```

每个脚本都有 `--help`，失败以非零退出码 + JSON 错误对象输出。

## 脚本参数速览

- `inspect_case.py --case-dir --work-dir [--case-json --task-md --resources-yaml --template]`
- `extract_pdf_facts.py --pdf PATH [--pdf PATH2 ...] --work-dir [--assets-dir --max-pages]`
- `pptx_composer.py {generate|edit} --template --deck-ir --out [--snapshot-dir]`
- `render_and_audit.py --pptx --work-dir [--source-facts --deck-ir --max-slides]`
- `version_and_package.py {diff|evidence|package} ...`（子命令各有独立参数）

## 已知限制

- **溢出估计是启发式**：脚本用字符/行估算溢出并触发字号收缩提示，不做字体度量的精确排版；最终以 `render_audit.json` 与 PNG 预览人工/Agent 复核为准。
- **扫描件无文本层**：无法取文本/数值时诚实降级为 `unextractable`，不伪造。
- **位图曲线无数据表**：只 `cite_original_crop` 引用原图，不臆造重绘。
- **`output_contract` 字段名未知时**：`package` 按字段名关键词解析产物文件并逐字段填充；无法匹配的字段会列入 `contract_missing_fields` 并置 `status` 语义由调用方决定。
- **不覆盖**：文献综述、绘图算法创新、学术写作润色、PPT 软件本体开发。

## 自查清单

- [ ] 提交目录无二进制文件、无 symlink、无密钥
- [ ] `SKILL.md` YAML frontmatter 合法（`name`/`description`）
- [ ] 全部脚本 `python3 -m py_compile` 通过
- [ ] `result.json` 满足 `output_contract` 且 `_validated == true`
- [ ] `.pptx` 可打开，`.pdf`/`.png` 真实存在
