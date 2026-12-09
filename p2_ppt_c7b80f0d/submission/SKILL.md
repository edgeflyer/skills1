---
name: paper-to-academic-ppt
description: Convert a research paper PDF and an editable PPTX/POTX template (or starting deck) into a storyline-driven, evidence-mapped, template-compliant academic presentation with non-repeating speaker notes and rendered PDF/PNG verification.
---

适用场景：把科研论文 PDF 及给定母版模板（或起始演示文稿）和听众/时长/页数约束，重写为主线清楚、证据逐页可查、严格继承模板占位符并经真实渲染核验的可编辑学术 PPT。

## Workflow

按以下 3 步执行，目标 10–14 次请求跑完。**你只做三件事**：从候选证据选主线、写每页主张与要点、写不复述页面的讲稿；解析、切句、抽图、排版、字号、渲染与核验全由脚本完成。

### 1. 路径定位与准备

```bash
S=/skills/weekly-skill/scripts; [ -d "$S" ] || S=./scripts
python3 "$S/prepare.py"
```

只读一次 `/app/work/brief.json` 与 `/app/work/evidence_pack.json`（合计 ≤35 KB，含约束、契约文件名、建议 `slide_slots`、候选句 `span_id`、图表清单与表格预览）。不要通读 PDF；仅证据包缺细节时按需 `cat` 少量 `/app/work/pages/page_XX.txt`（全程 ≤2 次）。

### 2. 分批写计划、初检与完整渲染

依次写入 `/app/work/plan/storyline.json`（全页 `{slide_no, role, claim_title}`，覆盖 `problem / method / result / limitation / conclusion` 五类核心角色并严守页数约束；`title` 与 `references` 可由脚本自动生成）和 `/app/work/plan/part1.json`（前半段内容页），先跑快速初检（几秒内校验 `part1` 并将 `result.json` 如实更新为 `incomplete`）；再写 `part2.json`（后半段内容页，同 `slide_no` 后写覆盖前写，顺手修掉 `part1` 小问题），跑完整构建、渲染与 7 项核验：

```bash
# part1 写完后快速初检（不渲染）
python3 "$S/build.py" && python3 "$S/finish.py" --no-render
# part2 写完后完整构建、渲染与核验
python3 "$S/build.py" && python3 "$S/finish.py"
```

每次均根据 stdout 末行单行 JSON 的 `next` 字段（`write_part2 | repair | done | final`）决定下一步。

### 3. 定向修复与兜底落盘

若 `next="repair"`，仅修改 `repair_targets` 列出的页（缩短文字、换 `span_id`、改数字/表格行列），再跑一次完整 `build.py && finish.py`（最多 1 轮）；任意阶段需兜底落盘时执行 `--final`：

```bash
# 定向修复后重跑（最多 1 轮）
python3 "$S/build.py" && python3 "$S/finish.py"
# 兜底落盘（任意阶段均可运行）
python3 "$S/finish.py" --final
```

## 计划格式

- `storyline.json`：`{"slides":[{"slide_no":1,"role":"title","claim_title":"..."}, ...]}`，`slide_no` 须唯一且连续 `1..N`；`role` 仅限 `title | problem | method | result | limitation | conclusion | section | references | backup`。
- `part1.json` / `part2.json`：`{"slides":[ ... ]}`，单页完整格式如下（只写 `span_id`，不手抄原句；`bullets` ≤4 条同层级；`layout="auto"` 由脚本按 `role` 选真实版式）：

```json
{
  "slide_no": 5,
  "role": "result",
  "layout": "auto",
  "claim_title": "在 20% 缓存预算下仍保持全缓存 98% 的精度",
  "bullets": ["……", "……"],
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

- `derivation.op` 仅允许 `ratio | diff | pct_change | sum | mean`（`ratio=inputs[0]/inputs[1]`，`diff=inputs[0]-inputs[1]`，`pct_change=(inputs[0]-inputs[1])/inputs[1]*100`）；其他派生数不进页面，改写进限制说明。
- 表格引用 `row` 为 1 起数据行号，`col` 为表头列名。讲稿须解释过渡、重点与成立条件，勿复述页面要点（中文 4-gram / 英文 3-gram 重合度须 ≤0.35）。

## 你不需要做的事

- **不查看 PNG 预览图**：字号、溢出、空白页、标题可读性与字体替换由 `finish.py` 通过 `fitz`、`pdftotext`、`pdffonts` 输出结构化结论。
- **不通读 PDF、不手抄原文**：计划只写 `span_id`，所有 `/app/output/` 文件（含 `backup_qa`）由脚本自动展开为 `{span_id, source_page, quote}`。
- **不算字号、不改母版、不新建文本框、不手调图片**：模板占位符、`<a:noAutofit/>`、度量字体映射、等比插图、删示例页、页码与语速估算均由脚本完成。

## Validation

`finish.py` 写入 `/app/output/verification.json` 与 `result.json`（契约禁额外字段时额外诊断写 `audit.json`），核对 7 项：
1. 契约字段齐全非空、PPTX 可打开；
2. 每张内容页至少 1 个有效 `span_id`；
3. 两层数字核对：`numbers[]` 声明须在对应 span/表格/派生复算命中（否则 `hard_fail`），未声明数字须在当页任一引用 span 命中（否则 `soft_warning`）；
4. 图表编号存在且与图注一致；
5. 渲染核验（`--no-render` 跳过）：PDF 页数一致、无空白页、`pdftotext` 抽到标题、`fitz` 查字号不低于下限（标题 20pt / 正文 12pt / 脚注 10pt）且无越界；
6. 讲稿重合度 ≤0.35；
7. 主线 5 个 `role` 齐全、严守页数约束、双语语速估算（中 4.5 字/秒、英 2.2 词/秒）≤1.1× 目标时长。

`hard_fail` 或 `PLAN_PENDING` 判 `incomplete`；`soft_warning` 不阻止 `complete`。完成后检查 `/app/output/result.json` 是否已包含 `/input/case.json` 中 `output_contract` 的每一个键，若缺项立即补齐。

## Failure modes

脚本异常时非零退出并在末行输出 `{"ok":false,"error_code":"...","path":"...","hint":"..."}`：
- `ENV_MISSING / INPUT_UNREADABLE / PDF_ENCRYPTED`：环境或输入不可用，脚本已诚实写 `failed` 或 `blocked`，停止并报告，禁止编造数据。
- `PLAN_SCHEMA / PLAN_SLIDE_COUNT / SPAN_NOT_FOUND / FIG_NOT_FOUND / LAYOUT_MISSING`：按 `path` 与 `hint` 修正计划后重跑 `build.py`。
- `RENDER_TIMEOUT`：渲染超时，运行 `finish.py --final` 落盘并记录限制。
- `OVERFLOW` 不报错退出，而是写入 `repair_targets` 提示缩短字数/行数。

## Budget

唯一兜底规则：任何脚本返回 `elapsed > 600`（或 `next="final"`）时，立即执行 `python3 "$S/finish.py" --final` 结束交付。
