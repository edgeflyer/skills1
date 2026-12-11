---
name: paper-to-academic-ppt
description: Convert a research paper (PDF/MD/TXT/TEX/DOCX + optional supplements) and an editable PPTX/POTX template or starting deck into a storyline-driven, scientifically verified, theme-linked academic presentation with native tables, KPI cards, non-repeating speaker notes, and rendered PDF/PNG verification.
---

适用场景：把科研论文（及补充材料、母版模板或起始 deck、听众/时长/页数约束）重写为主线清晰、科学主张与量纲归属严格可查、真正继承模板母版与配色、含原生表格与不复述讲稿的学术汇报 PPT。

## Workflow（3 命令流）

按以下 3 步执行，目标 10–14 次请求完成。**你只做学术判断**：定主线、写每页主张/要点/表格/KPI/归属、写可朗读且不复述页面的讲稿；解析、抽图抽表、主题配色联动、原生表格、字号排版、渲染与核验全由脚本完成。

### 1. 准备与证据打包

```bash
S=/skills/weekly-skill/scripts; [ -d "$S" ] || S=./scripts
python3 "$S/prepare.py"
```

先读 `/app/work/brief.json`（含 `task_mode`、`task.md`、`case.json`、`paper` 真实作者/机构/年份署名、多源清单 `sources_manifest`、`output_contract`、`slide_slots`、模板/起始 deck 摘要）和 `/app/work/evidence_pack.json`（候选句 `span_id`、带 `visual_kind` 与纵横比的图表清单、带表头单位的表格预览）。需核对细节或边界时，按需读取 `/app/work/pages/page_XX.txt`、`tables.json` 或 `figures.json`。**严格以实际输入与原论文为事实依据，不依错误标签编造数据。**

### 2. 分批写计划、初检与完整构建渲染

写入 `/app/work/plan/storyline.json`（全页 `1..N`；≤4 页短汇报用 `covers[]` 合并要素，如第 4 页 `covers:["limitation","conclusion"]`）与 `part1.json`（或单文件 `deck_plan.json`）做初检；再写 `part2.json`（同 `slide_no` 后写覆盖前写），执行完整构建、150 dpi 渲染与 7 项实盘回读核验：

```bash
# part1 写完后快速初检（不渲染）
python3 "$S/build.py" && python3 "$S/finish.py" --no-render
# part2 写完后完整构建、渲染与 7 项核验
python3 "$S/build.py" && python3 "$S/finish.py"
```

### 3. 定向修复与秒级兜底

- `next="render"`：直接跑 `python3 "$S/finish.py"`；
- `next="repair"`：仅修正 `repair_targets` 指定页（`TITLE_TOO_LONG` 语义重写或写 `short_title`；`ATTRIBUTION_MISMATCH` / `VALUE_KIND_CONFLATION` / `DERIVATION_FAIL` / `UNGROUNDED_METRIC` 核对原文归属与量纲；缺自定义契约键写入 `/app/work/plan/result_extra.json`），重跑一次 `build.py && finish.py`；
- 外部渲染不可恢复时跑 `python3 "$S/finish.py" --final`（零重渲染秒级落盘）。

## 计划格式与学术红线

- **视觉与版式**：① 封面自动填入首页真实作者/机构/年份，在 `title` 页写 `highlights`（3–4 条亮点）；② 方法页引用原图（宽图自动上下分栏+机制卡，方图/竖图左右分栏）；③ **结果页优先用顶层 `"table": {"id": "T1"}`（或内联 `{headers, rows, highlight_row}`）生成原生可编辑表格，并配 2–3 张 `"metrics"` KPI 卡片**（全走模板 `schemeClr` 继承主题色，自动适配亮/暗底与 4:3）；④ 要点写 `引导短语: 说明` 自动加粗分层，可选 `"takeaway"` 结论条。
- **科学红线**：① `claim_title` 控制在 2 行内（12–18 中文字或 ≤11 英文词，绝不截断成 `...`）；② 区分 `attribution: "this_work" | "baseline_prior_work"`，**绝不写反基线与本文结果**；③ 区分 `value_kind`（`absolute | relative_retention | delta_pp | speedup_ratio`），**绝不把相对保留率 `98.2%` 写成绝对精度 `98.2% Accuracy`**，不把单点（如 `64K`）夸大为跨长度趋势；④ 不把 `schematic_or_architecture` 示意图当实验数据；派生复算（`ratio|diff|pct_change|sum|mean`）严格换算量纲（允许 `20 ms == 0.02 s`、`10 pp`，拦截 `20 ms / 10 s = 2×` 与 `20 ms - 10 s = 10 GB`）。
- **起始 deck 编辑**：`task_mode == "edit_starting_deck"` 时可指定 `action: "keep"|"modify"|"add"` 与 `source_slide_id`，未改页与角标 logo 原样保留，省略页自动干净删除。
- **单页示例**（结果页：原生表 + KPI 卡片 + 归属 + 结论条 + 4 段可朗读讲稿）：

```json
{
  "slide_no": 5, "role": "result", "covers": ["result"], "layout": "auto",
  "claim_title": "20% KV Budget Retains 98.2% Full-Cache Accuracy at 4.1× Speedup",
  "bullets": ["Setup: LongBench & RULER on Llama-3-8B / Qwen2.5-14B (single 80GB A100)"],
  "table": {"id": "T1", "highlight_row": "EntropyKV"},
  "metrics": [
    {"value": "98.2%", "label": "Full-Cache Acc Retained", "sub": "98.1 vs 99.9 (+9.7 vs H2O)",
     "span_id": "p1-s04", "attribution": "this_work", "value_kind": "relative_retention"},
    {"value": "4.1×", "label": "64K Decoding Speedup", "sub": "41.0 vs 10.0 tok/s",
     "attribution": "this_work", "value_kind": "speedup_ratio",
     "derivation": {"op": "ratio", "inputs": [
       {"table": "T1", "row": 3, "col": "Throughput", "value": "41.0 tok/s"},
       {"table": "T1", "row": 1, "col": "Throughput", "value": "10.0 tok/s"}
     ]}}
  ],
  "takeaway": "EntropyKV closes 84% of H2O's accuracy drop while sustaining 4.1× throughput at 64K.",
  "evidence": ["p1-s04", "p3-s02"],
  "numbers": [
    {"value": "98.1", "table": "T1", "row": 3, "col": "Acc", "attribution": "this_work", "value_kind": "absolute"},
    {"value": "88.4", "table": "T1", "row": 2, "col": "Acc", "attribution": "baseline_prior_work", "value_kind": "absolute"}
  ],
  "notes": {
    "transition": "Having covered prefill entropy allocation, let us inspect its empirical payoff on LongBench.",
    "emphasis": "Look at the highlighted row in Table 1: at 20% cache, EntropyKV scores 98.1 vs 88.4 for H2O, retaining 98.2% of full-cache accuracy while reaching 41.0 tok/s.",
    "conditions_and_limits": "Measured at 64K decoding on a single 80GB A100 with dense 8B/14B models; short contexts yield smaller speedups.",
    "backup_qa": [{"q": "Prefill profiling overhead?", "a": "Only 2.8% prefill latency.", "span_id": "p2-s06"}]
  }
}
```

- **讲稿**：自然可朗读、不复述页面（中 4-gram / 英 3-gram 重合度 ≤0.35），总时长占目标 **55%–115%**；结果页须交代「看哪里、比谁、成立条件与边界」。

## Validation & Recovery

- `build.py` 先无歧义归一化再**批量返回全部错误**；输出展开后的 `evidence_map.json`（含 `source_file / source_page / quote`）与 `layout_report.json`。
- `finish.py` 从**最终 `.pptx` 实盘回读**全部可见文本/表格/KPI/备注，执行 7 项核验（契约 Schema、证据覆盖、量纲/归属数字、图表实放、150 dpi 渲染/越界/重叠/对比度、讲稿重合度、主线与语速上下限）。仅全源均不可读时才报 `PDF_ENCRYPTED / INPUT_UNREADABLE`；缺 `pdftoppm` 仍导出并登记 PDF。
