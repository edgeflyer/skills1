# 最小调用示例（示例说明）

> **注意**：本目录所有文件均为**合成教学示例（EXAMPLE ONLY）**，仅用于展示计划输入格式与结构化输出接口，不代表任何正式评测案例答案或评测结果。

## 文件清单
- `deck_plan.example.json`：示例性的完整幻灯片计划（展示 `storyline.json` 与 `part1.json`/`part2.json` 合并后的页结构、图引用、三类数字声明与四字段讲稿）。
- `result.example.json`：示例性的 `/app/output/result.json`（展示契约字段、展开后的 `{span_id, source_page, quote}` 来源、`changes`、分类 `uncertainty` 与产物相对路径）。

## 最小输入契约示例（`demo_input/case.json`）

```json
{
  "case_id": "example-demo-case",
  "paper_pdf": "example_paper.pdf",
  "template_pptx": "conference_template.pptx",
  "constraints": {
    "audience": "academic conference reviewers",
    "duration_min": 8,
    "min_slides": 6,
    "max_slides": 8,
    "language": "zh"
  },
  "output_contract": {
    "pptx_filename": "presentation.pptx",
    "status_values": ["complete", "incomplete", "blocked", "failed"],
    "required_fields": ["case_id", "status", "sources", "changes", "uncertainty", "artifacts"]
  }
}
```

## 计划分片方式

运行时将 `deck_plan.example.json` 拆为三份写入 `/app/work/plan/`：
- `storyline.json`：仅保留全页 `1..N` 的 `{"slide_no", "role", "claim_title"}`；
- `part1.json`：写入前半段内容页（如第 2–3 页）的完整字段；
- `part2.json`：写入后半段内容页（如第 4–6 页）的完整字段（同 `slide_no` 后写覆盖前写）。

## 最小运行命令示例

```bash
# 1. 准备输入目录（放入 example_paper.pdf、conference_template.pptx、case.json、task.md）
python3 -B scripts/prepare.py \
  --input-dir ./demo_input \
  --work-dir  ./demo_work \
  --output-dir ./demo_output

# 2. 按 brief.json 与 evidence_pack.json 写入 demo_work/plan/storyline.json、part1.json
python3 -B scripts/build.py --work-dir ./demo_work --output-dir ./demo_output
python3 -B scripts/finish.py --work-dir ./demo_work --output-dir ./demo_output --no-render

# 3. 写入 demo_work/plan/part2.json，执行完整构建、渲染与 7 项核验
python3 -B scripts/build.py --work-dir ./demo_work --output-dir ./demo_output
python3 -B scripts/finish.py --work-dir ./demo_work --output-dir ./demo_output
```
