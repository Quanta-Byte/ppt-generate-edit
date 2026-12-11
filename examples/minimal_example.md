# 最小调用示例（合成示例，非正式案例结果）

> 以下输入/输出均为**示意**，仅用于说明接口与完整使用流程。评测的正式案例与白板由平台提供/生成；本示例不是任何正式案例的答案，也不冒充正式测评结果。

## 示例输入

`/input/case.json`（示意）：

```json
{
  "case_id": "demo-0001",
  "mode": "generate_from_paper",
  "audience": "lab_meeting",
  "language": "zh",
  "max_slides": 6,
  "output_contract": {
    "editable_presentation": "path to .pptx",
    "evidence_map": "path to evidence_map.json",
    "render_preview": "path to .pdf"
  }
}
```

`/input/task.md`（示意）：把 `/input/demo_paper.pdf` 组织成 6 页以内的组会汇报，每页一个主张，图表需可核对。

## 调用方式

```bash
SKILL_DIR=/skills/weekly-skill   # 示例；实际为 Skill 所在目录

python3 "$SKILL_DIR/scripts/inspect_case.py" --case-dir /input --work-dir /app/work

python3 "$SKILL_DIR/scripts/extract_pdf_facts.py" \
  --pdf /input/demo_paper.pdf --work-dir /app/work --assets-dir /app/work/assets

# 模型依据 source_facts.json 写 /app/work/deck_ir.json（见下）

python3 "$SKILL_DIR/scripts/pptx_composer.py" generate \
  --template /input/template.pptx --deck-ir /app/work/deck_ir.json --out /app/work/v1.pptx

python3 "$SKILL_DIR/scripts/render_and_audit.py" \
  --pptx /app/work/v1.pptx --work-dir /app/work \
  --source-facts /app/work/source_facts.json --deck-ir /app/work/deck_ir.json \
  --max-slides 6

python3 "$SKILL_DIR/scripts/version_and_package.py" evidence \
  --deck-ir /app/work/deck_ir.json --work-dir /app/work --case-id demo-0001

python3 "$SKILL_DIR/scripts/version_and_package.py" package \
  --case-dir /input --work-dir /app/work --output-dir /app/output \
  --status success --sources /input/demo_paper.pdf
```

## 示意 `deck_ir.json`（节选）

```json
{
  "case_id": "demo-0001",
  "mode": "generate",
  "deck": {
    "title": "示例：X 对 Y 的影响",
    "audience": "lab_meeting",
    "language": "zh",
    "slides": [
      {
        "index": 1,
        "role": "problem",
        "headline": "Y 的稳定性是制约 Z 的瓶颈",
        "layout": "Title and Content",
        "slots": [
          {"target": {"type": "TITLE"}, "text": "问题：Y 的稳定性"},
          {"target": {"type": "BODY"}, "points": [
            "Y 波动大导致 Z 不可用",
            "现有方法在 A/B 条件下失效"
          ]}
        ],
        "evidence": [
          {"kind": "section", "ref": "§1 / p.1", "quote": "…Y 的稳定性是…", "verified": true}
        ],
        "notes": "开场 30s：先抛结论——问题是什么、为什么重要。证据见论文 §1。"
      }
    ]
  }
}
```

## 示意 `evidence_map.json`（节选）

```json
{
  "case_id": "demo-0001",
  "slides": [
    {
      "index": 1,
      "role": "problem",
      "headline": "Y 的稳定性是制约 Z 的瓶颈",
      "evidence": [{"kind": "section", "ref": "§1 / p.1", "verified": true}],
      "figures": []
    }
  ],
  "coverage": {"total_slides": 1, "slides_with_evidence": 1, "coverage": 1.0}
}
```

## 示意 `result.json`（节选）

```json
{
  "case_id": "demo-0001",
  "editable_presentation": "/app/output/v1.pptx",
  "evidence_map": "/app/output/evidence_map.json",
  "render_preview": "/app/output/v1.pdf",
  "status": "success",
  "sources": ["/input/demo_paper.pdf"],
  "uncertainty": [],
  "change_records": [],
  "artifacts": {
    "pptx": "/app/output/v1.pptx",
    "pdf": "/app/output/v1.pdf",
    "pngs": ["/app/output/slide_01.png"],
    "evidence_map": "/app/output/evidence_map.json",
    "render_audit": "/app/output/render_audit.json",
    "version_log": "/app/output/version_log.json"
  },
  "_contract_valid": true,
  "_validated": true
}
```

> 说明：`output_contract` 的字段名以真实 `case.json` 为准；`package` 会按字段名关键词解析产物文件并逐字段填充，无法匹配的字段列入 `contract_missing_fields`。
