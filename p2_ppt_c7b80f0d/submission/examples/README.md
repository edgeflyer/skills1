# 最小调用示例（示例说明 / EXAMPLE ONLY）

> **注意**：本目录所有文件均为**合成教学示例（EXAMPLE ONLY）**，仅用于演示 v3.0 计划格式与结构化输出契约，不代表任何正式评测案例答案或平台评测结果。

## 3 组可复用示例清单

1. `deck_plan.example.json`（**示例 1：标准论文汇报 + 原生表格 + KPI 卡片 + 归属与量纲核验**）：
   - 展示封面 `highlights` 亮点条、方法页宽图引用、结果页顶层 `table`（`T1` 原生 `<a:tbl>`）+ `metrics`（KPI 卡片含 `attribution` / `value_kind` / `derivation`）+ `takeaway` 结论条，以及 4 段不复述页面的可朗读讲稿。
2. `short_and_edit.example.json`（**示例 2 & 示例 3**；使用时将其中任意子对象的 `{"slides": [...]}` 提取保存为 `plan/deck_plan.json` 即可直接复跑）：
   - `example_2_short_4slide_talk`：展示 4 页 / 120 秒超短闪电汇报，通过 `covers[]`（如 `["problem","method"]`、`["limitation","conclusion"]`）自然覆盖全部核心叙事要素，讲稿估算时长 ~85 秒（符合 55%–115% 节奏区间）；
   - `example_3_stable_id_targeted_edit`：展示 `task_mode="edit_starting_deck"` 下通过 `action: "keep" | "modify" | "add"` 与稳定 `source_slide_id` 保留未改页、原地更新目标页、删除省略页并新增结果页。
3. `result.example.json`（**示例输出**）：
   - 展示 `/app/output/result.json` 完整结构，所有 `span_id` 展开为 `{span_id, source_file, source_page, quote}`，含 `pdf_rendered / png_rendered` 独立状态与诚实产物路径。

## 最小运行命令示例

```bash
# 1. 准备输入目录（放入论文 PDF/MD、可选模板或起始 deck、case.json、task.md）
python3 -B scripts/prepare.py \
  --input-dir ./demo_input \
  --work-dir  ./demo_work \
  --output-dir ./demo_output

# 2. 写入计划（storyline.json + part1.json + part2.json，或直接写 deck_plan.json）
python3 -B scripts/build.py  --work-dir ./demo_work --output-dir ./demo_output
python3 -B scripts/finish.py --work-dir ./demo_work --output-dir ./demo_output
```
