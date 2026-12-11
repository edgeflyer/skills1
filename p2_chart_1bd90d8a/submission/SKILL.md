---
name: source-bound-chart
description: Build or edit publication figures (bar/dot/box/scatter/line/heatmap, multi-panel) where every mark is bound to a source cell. Scripts read CSV/XLSX/PDF, draw an editable SVG plus PDF/PNG in a journal style, re-read the SVG against the data, check labels/units/legend/significance/n, and write result.json for any output_contract. Use for 科研数据图表生成、期刊格式改图、源数据核对.
---

# Source-bound chart

先逐条读 prepare 打印的 output contract。你只做判断：选图型、把列映射到图元、写编辑指令。其余都由脚本完成。不要读 scripts/ 源码，出错时看 build 打印的 hint。

## When to use / Inputs / Outputs

- 用于：按源数据画图、按期刊改样式、改已有图。SVG 原地改；位图或脚本就重画。不画示意图，不做统计检验。
- 输入：`/input/case.json`、`task.md`、表格（CSV/TSV/XLSX/XLS/JSON）、论文 PDF、旧图。
- 输出（`/app/output`）：`<name>.svg/.pdf/.png`；`mark_map.json/.csv`（图元 → 单元格）；`verification.json`（8 项核对）；`source/`（重跑得到同一 SVG）；改图时的 `edit/`；`result.json`（contract 键在根上，另有 `case_status`、`uncertainty` 等）。

## Workflow

1. 准备。先写一个 incomplete 的 result.json 骨架，再读全部材料：

```bash
S=/skills/weekly-skill/scripts; [ -f "$S/prepare.py" ] || S=$(dirname "$(ls /skills/*/scripts/prepare.py 2>/dev/null | head -1)"); python3 "$S/prepare.py"
```

   prepare 打印 task.md、contract、每张表可引用的区间（如 `S1!B4:B9`）和单位、各面板图注的误差类型和 n、旧图的文字和颜色。PDF 页文本在 `/app/work/pdf_text/`。
2. 写 `/app/work/chart_spec.json`（格式见下），只引用 prepare 打印的区间。两个文件夹里有同名表时写相对路径，如 `a/data.csv!B2:B5`。
3. 构建并核对：

```bash
python3 "${S:-/skills/weekly-skill/scripts}/build.py"
```

   最后一行 JSON 给出 `status`、`hard_fails`（带 `where` 和 `hint`）和 `next`：
   - `done`：结束。结果已写入 verification.json，不要再 cat 输出文件，也不要为了补标注而重跑。
   - `repair`：按 hint 改 spec 再跑，最多 2 次。spec 被拒、渲染超时或崩溃时，上一版图保持不变。
   - `final`：停。
4. 只缺 contract 字段时，在 spec 里补 `contract_values` 后运行 `finish.py`，不重画。需要提前收尾时加 `--final`。

## chart_spec.json 格式（示例）

```json
{
  "figure": {"name": "figure03", "style": "nature", "width": "double", "height_mm": 62, "dpi": 600, "layout": [1, 2]},
  "panels": [
    {"id": "b", "type": "bar", "y_label": "Serum IL-6", "error": "sem", "show_points": true,
     "series": [
       {"name": "WT",     "data": {"Day 0": "S1!B4:B9", "Day 3": "S1!C4:C9"}},
       {"name": "Il6-KO", "data": {"Day 0": "S1!D4:D9", "Day 3": "S1!E4:E9"}}]},
    {"id": "d", "type": "line", "x_label": "Time", "y_label": "Body weight", "y_unit": "g", "error": "sem",
     "unit_note": "S3!D header says mg but values are 1000x the g columns",
     "series": [
       {"name": "WT",     "x": "S3!A4:A8", "y": "S3!B4:B8", "err": "S3!C4:C8"},
       {"name": "Il6-KO", "x": "S3!A4:A8", "y": "S3!D4:D8", "err": "S3!E4:E8", "convert": {"from": "mg", "factor": 0.001}}]}
  ]
}
```

- `type`：
  - bar / dot / box 的 `data` 写成 {类别: 区间}。只有汇总值时写 `{"value": "S2!B5", "err": "S2!C5", "n": "S2!D5"}`。
  - scatter / line 写 `x`、`y`、`err`，按源行配对。
  - heatmap 写 `matrix`、`row_labels`、`col_labels`。
- `error`：sd / sem / ci95 / range / given / none，须与图注一致。label 不写单位。
- `style`：nature / cell / science / plos 等，prepare 会列出全部。`width` 取 single、double 或 `width_mm`。基因名写进 `figure.italic_terms`（如 `["Il6"]`），以斜体输出。
- 单位不同：给对应 series 加 `convert`，并写 `unit_note`。
- 显著性：`"annotations": [{"type": "sig", "from": "WT|Day 3", "to": "Il6-KO|Day 3", "label": "**", "source": "论文原句或 P 值单元格"}]`。原句没写出比较的两组时不画，记入 uncertainty。
- 改图：顶层加 `"edit": {"base": "old.svg", "mode": "inplace", "instructions": "原文要求", "ops": [...]}`。
  - `inplace` 用于已有 SVG：改后的原件就是主交付，几何不动；只改样式时可以不写 `panels`。ops：relabel / recolor / font / delete / set_attr / resize。改刻度或图例文字须给 `region`（yticks / xticks / legend）或 `id`。
  - `rebuild` 用于位图、脚本，或换单位、换样式。ops：style / relabel / recolor / unit（`{"op":"unit","from":"pg/mL","to":"ng/mL","factor":0.001}`）/ font / size / set。
  - 只要求重画时，不写 `edit`。
- `contract_values`：build 报 `CONTRACT_FIELD_UNFILLED` 或 `CONTRACT_SCHEMA_VIOLATION` 时，为列出的键填真实内容（可为 null 或 `[]`，若 schema 允许）。

## 你不需要做的事

- 不算均值、SEM、CI，不做单位换算，不把数字抄进 spec。
- 不打开 PNG 或 PDF，不写 matplotlib，不改 result.json。
- 不为通过检查而改数据、删数据点，也不把缺失值当 0。

## Validation

build 写出 `verification.json`，8 项各为 pass / warn / fail 并附证据：contract 与 schema；按刻度反读每个图元并与源单元格比对；图例；单位和量级；误差类型、n、显著性来源、实体拼写；PDF 矢量与字体嵌入、PNG dpi；源包重跑哈希；uncertainty 三类（`material_missing`、`undeterminable`、`runtime_failure`）。每个面板另有 `annotation_checklist`。没有 hard fail 时 `case_status` 为 complete，材料不足时为 blocked。

## Failure modes

| 症状（code） | 检测 | 动作 |
|---|---|---|
| REF_SYNTAX / SOURCE_AMBIGUOUS / NON_NUMERIC_IN_RANGE | spec 解析 | 用 prepare 打印的区间和相对路径，不含表头 |
| XY_ROWS_NOT_ALIGNED / SUMMARY_NOT_SINGLE / N_NOT_POSITIVE_INTEGER / ERROR_NEGATIVE | 源行配对、单元格 | x/y/err 取同一批行；汇总值各引一个单元格 |
| UNIT_CONFLICT / UNIT_MISMATCH / MIXED_PERCENT_ENCODING | 表头单位、数值编码 | 按 hint 加 `convert` 和 `unit_note` |
| ERROR_TYPE_CONFLICT / N_CAPTION_MISMATCH | 与图注比对 | 把 `error` 改成图注的写法；n 不改 |
| ENTITY_CASE_MISMATCH / ENTITY_TYPO | 逐字比对 | 照抄源表或论文（Il6 ≠ IL6） |
| SIG_SOURCE_NOT_FOUND / SIG_SOURCE_NOT_SIGNIFICANCE | 原句、P 值 | 给出原句或 P < 0.05 的单元格；没有就删掉 |
| TEXT_CLIPPED / TEXT_OVERLAP / LEGEND_OVER_DATA | 文字框几何 | 缩短标签，或改 `figure.style_overrides.legend_loc`、加宽图 |
| CJK_FONT_MISSING | 字体探测 | 换成 prepare 列出的字体 |
| INPLACE_UNIT_CHANGE / EDIT_CHANGED_DATA | 几何签名 | 改用 `rebuild` 加 `unit` op |
| BUILD_TIMEOUT / BUILD_CRASH | 子进程硬超时 | 旧产物保留；简化 spec 或 `finish.py --final` |
| PDF_ENCRYPTED / 扫描版 PDF / XLS_UNREADABLE | prepare | 不猜，照常出图，脚本记入 material_missing |
| 任何 `{"ok":false,...}` | 退出码非 0 | 按 `hint` 修正后重跑 |

## Budget

900 s / 64 次请求，目标 8–12 次：prepare 1 次、写 spec 1 次、build 1–3 次。build 先在 staging 里渲染，通过交付检查才替换 /app/output；全程按 870 s 硬截止，剩余时间不足时跳过重跑检查。result.json 始终可以交付。
