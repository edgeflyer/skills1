---
name: paper-to-academic-ppt
description: Convert a research paper PDF and an editable PPTX/POTX template (or starting deck) into a storyline-driven, evidence-mapped, template-compliant academic presentation with non-repeating speaker notes and rendered PDF/PNG verification.
---

适用场景：把科研论文 PDF（及给定母版模板/起始演示文稿、补充材料与听众/时长/页数约束）重写为主线清楚、证据逐页可查、严格继承母版占位符并经真实渲染核验的可编辑学术 PPT。

## Workflow

按以下 3 步执行，目标 10–14 次请求跑完。**你只做三件事**：选学术主线、写每页精炼主张与要点、写不复述页面的讲稿；解析、抽图、排版、字号、渲染与核验全由脚本完成。

### 1. 路径定位与准备

```bash
S=/skills/weekly-skill/scripts; [ -d "$S" ] || S=./scripts
python3 "$S/prepare.py"
```

只读一次 `/app/work/brief.json`（已内置完整 `task.md`、`case.json`、`output_contract`、补充材料与起始 deck 原文）及 `/app/work/evidence_pack.json`（含 `slide_slots`、候选句 `span_id`、带 `visual_kind` 的图表清单与表格预览）。不要通读 PDF；仅缺细节时按需 `cat` 少量 `/app/work/pages/page_XX.txt`（全程 ≤2 次）。**严格以实际输入文件和论文原文为事实依据，不依错误领域标签编造数据。**

### 2. 分批写计划、初检与完整渲染

先写 `/app/work/plan/storyline.json`（全页 `1..N` 的 `{slide_no, role, claim_title}`，覆盖 `problem / method / result / limitation / conclusion` 核心主线并严守页数约束；`title`/`references` 可自动生成）和 `part1.json`（前半段内容页），跑快速初检；再写 `part2.json`（后半段内容页，同 `slide_no` 后写覆盖前写），跑完整构建、渲染与 7 项核验：

```bash
# part1 写完后快速初检（不渲染）
python3 "$S/build.py" && python3 "$S/finish.py" --no-render
# part2 写完后完整构建、渲染与核验
python3 "$S/build.py" && python3 "$S/finish.py"
```

### 3. 定向修复与兜底落盘

若 stdout 末行 `next="render"`（无报错、仅缺渲染），直接运行 `python3 "$S/finish.py"`；若 `next="repair"`，仅修改 `repair_targets` 指定的页（精简超长标题至 12–18 字或 ≤10 英文词以保 ≥26pt 视觉层级、换 `span_id`、改数字/表格行列；若报自定义契约字段缺失，写入 `/app/work/plan/result_extra.json`），再重跑一次完整 `build.py && finish.py`（最多 1 轮）；异常无法渲染时用 `--final` 落盘：

```bash
# 定向修复后重跑（最多 1 轮）
python3 "$S/build.py" && python3 "$S/finish.py"
# 异常兜底落盘
python3 "$S/finish.py" --final
```

## 计划格式与学术红线

- `storyline.json`：`{"slides":[{"slide_no":1,"role":"title","claim_title":"..."}, ...]}`，`slide_no` 唯一且连续 `1..N`；`role` 仅限 `title | problem | method | result | limitation | conclusion | section | references | backup`。
- **学术质量红线**：① `claim_title` 控制在 **12–18 中文字（或 ≤11 英文词）**，确保标题 ≥26–30pt、正文 16–18pt（层级差 ≥8pt）；② 每张内容页写 **3–4 条高信息密度要点**（含方法名、数据集、带单位指标，明确标出“基线 vs 本文”避免把他人结果当本文结果）；③ 核对图表 `visual_kind`，**严禁把 `schematic_or_architecture` 示意图当作实验数据展示**。
- `part1.json` / `part2.json` 单页格式（只写 `span_id`，不手抄原句；`bullets` ≤4 条同层级；`layout="auto"`）：

```json
{
  "slide_no": 5,
  "role": "result",
  "layout": "auto",
  "claim_title": "20% 缓存下保持 98% 精度并加速 4.1×",
  "bullets": ["……", "……", "……"],
  "figure": {"id": "F3", "panel": "b"},
  "evidence": ["p6-s04", "p6-s07"],
  "numbers": [
    {"value": "98%", "span_id": "p6-s04"},
    {"value": "98.1", "table": "T2", "row": 3, "col": "Acc"},
    {"value": "4.1×", "derivation": {"op": "ratio", "inputs": [
      {"span_id": "p6-s05", "value": "41.0"},
      {"span_id": "p6-s06", "value": "10.0"}
    ]}}
  ],
  "notes": {
    "transition": "……",
    "emphasis": "……",
    "conditions_and_limits": "……",
    "backup_qa": [{"q": "……", "span_id": "p9-s02"}]
  }
}
```

- `derivation.op` 仅限 `ratio | diff | pct_change | sum | mean`；表格 `row` 为 1 起数据行号、`col` 为表头列名；讲稿须解释过渡、重点与成立条件，勿复述页面（中 4-gram / 英 3-gram 重合度 ≤0.35）。

## 你不需要做的事

- **不查看 PNG 预览图**：溢出、字号、空白页、标题与正文可读性、字体嵌入由 `finish.py` 自动结构化核验。
- **不通读 PDF、不手抄原文**：计划只写 `span_id`，脚本写 `/app/output/` 时全部展开为 `{span_id, source_page, quote}`，并在每页真实母版页脚与图注条展示来源。
- **不算字号、不改母版、不手建文本框、不手调图片**：占位符填充、`<a:noAutofit/>`、度量字体映射、等比插图、删示例页均由脚本完成。

## Validation

`finish.py` 输出 `verification.json` 与 `result.json`（契约禁额外字段时诊断写 `audit.json`），核对 7 项：契约字段齐全非空与 PPTX 完整、内容页证据覆盖、严格符号/单位感知的两层数字核对、图表编号与落地一致、150 dpi 真实渲染与字号/越界核验、讲稿重合度 ≤0.35、主线角色/页数/双语语速估算。完成后核对 `/app/output/result.json` 是否已包含 `case.json` 中 `output_contract` 的每一个键，若缺自定义键写入 `/app/work/plan/result_extra.json` 重跑 `finish.py`。

## Failure modes & Budget

- 报错以非零退出并输出 `{"ok":false,"error_code":"...","path":"...","hint":"..."}`：`ENV_MISSING / INPUT_UNREADABLE / PDF_ENCRYPTED` 停止并如实报告，禁编造数据；`PLAN_SCHEMA / PLAN_SLIDE_COUNT / SPAN_NOT_FOUND / FIG_NOT_FOUND / LAYOUT_MISSING` 按 `path` 修正后重跑 `build.py`；`OVERFLOW / TITLE_TOO_LONG` 写入 `repair_targets` 缩短对应页文本即可。
- 效率靠精简证据包与分阶段早落盘保障，不人为提前截断；仅当外部渲染异常或工具不可恢复时运行 `finish.py --final` 落盘。
