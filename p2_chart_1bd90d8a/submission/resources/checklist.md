# 图表核对清单（build.py 自动执行；可脱离本 Skill 单独作人工复核清单使用）

## 1. 六类检查点（result.json → `checkpoints`）

每类给出 `status`（pass / warn / fail）和 `evidence`。fail 属于 hard fail，此时 status 不会是 complete；warn 只记录，并归入 `uncertainty` 的三类之一。

| 检查点 | 自动检查内容 | fail 条件 | warn 条件 |
|---|---|---|---|
| scientific_entities 科学实体 | 图上每个像基因、蛋白、样本名的词都要在源表、论文或任务文本中原样出现；大小写不同或相差 1–2 个字符都会标出 | `ENTITY_CASE_MISMATCH`（如 IL6 与 Il6）、`ENTITY_TYPO` | `ENTITY_NOT_IN_SOURCE` |
| spatial_relations 空间关系 | 每个类别图元位于对应刻度标签上方；文字是否被裁切或互相重叠；图例是否压住数据；多子图的列是否左对齐 | `TEXT_CLIPPED`、`CATEGORY_MISPLACED` | `TEXT_OVERLAP`、`LEGEND_OVER_DATA`、子图未对齐 |
| data_encoding 数据编码 | 从 SVG 刻度拟合坐标变换（对数轴在对数空间比较），反读每个柱高、柱底、点、误差条两端、箱线四分位和须、热图格、折线顶点，并核对横向位置和 `data-*` 属性；分母固定为应有图元数；按相对路径 + SHA-256 独立重读源单元格，复算均值和误差；x/y/err 按源行严格配对 | `VALUE_MISMATCH_SVG`、`MARK_MISSING_IN_SVG`、`MARK_MOVED_X`、`DATA_ATTR_MISMATCH`、`AXIS_UNREADABLE`、`SOURCE_CELL_CHANGED`、`SOURCE_FILE_CHANGED`、`AGGREGATE_MISMATCH`、`ERRORBAR_MISMATCH`；spec 阶段拒绝：`XY_ROWS_NOT_ALIGNED`、`SUMMARY_NOT_SINGLE`、`N_NOT_POSITIVE_INTEGER`、`ERROR_NEGATIVE`、`SOURCE_AMBIGUOUS` | `XY_DIFFERENT_TABLES`、`ERROR_VALUE_MISSING` |
| legend_and_annotation 图例标注 | 图例项数、名称、颜色与系列一一对应；误差类型和 n 与图注比对；显著性来源须是含比较双方的论文原句或 P 值单元格；轴标签和单位齐全；同轴单位一致 | `LEGEND_SERIES_MISMATCH`、`LEGEND_COLOR_MISMATCH`、`LEGEND_COUNT_MISMATCH`、`ERROR_TYPE_CONFLICT`、`SIG_SOURCE_NOT_FOUND`、`SIG_SOURCE_NOT_SIGNIFICANCE`、`AXIS_LABEL_MISSING`、`UNIT_CONFLICT`、`MIXED_PERCENT_ENCODING` | `N_CAPTION_MISMATCH`、`SIG_OMITTED_COMPARISON_UNSTATED`、`UNIT_UNKNOWN`、`UNIT_CONVERTED`、`ERROR_UNIT_ASSUMED`、`PERCENT_MAGNITUDE`、`MISSING_VALUES_EXCLUDED` |
| editable_source 可编辑源文件 | SVG 中文字保持为 `<text>`；每个数据图元（含折线本体）都有 `id` 和 `data-src/data-value`；`source/make_figure.py` 重跑后 SVG 哈希一致；改图时保留原件，写出 `edit/edit_diff.json`；原地改图的几何签名包含坐标、r、椭圆、父级和 CSS transform、可见性、viewBox、刻度文字和数据图元个数 | `MARK_ID_MISSING`、`SVG_TEXT_OUTLINED`、`EDIT_CHANGED_DATA`、`EDIT_DELETES_DATA`、`EDITED_ORIGINAL_EXPORT_FAILED` | `RERUN_HASH_DIFFERS`、`RERUN_SKIPPED_BUDGET`、`ORIGINAL_NOT_BOUND`、`EDIT_TARGET_PROTECTED` |
| export_format 导出格式 | PDF 实测：嵌入图像数为 0 即为矢量；字体全部嵌入、无 Type 3；页面尺寸等于期刊宽 × 高（±0.6 mm）；文字可提取。PNG：像素等于尺寸 × dpi（±2 px），写入 dpi，并如实记录色彩模式及有无 sRGB/iCCP 标记。CJK 无缺字；色盲模拟后系列颜色 ΔE ≥ 10 | `EXPORT_FONT_NOT_EMBEDDED`、`EXPORT_SIZE`、`EXPORT_PNG_SIZE`、`EXPORT_PNG_DPI`、`PDF_NOT_VECTOR`、`GLYPH_MISSING`、`CJK_FONT_MISSING` | `PDF_TYPE3_FONT`、`PDF_HAS_RASTER_PARTS`、`PDF_PNG_DIFFER`、`CVD_LOW_CONTRAST`、`PDF_TEXT_UNCHECKED` |

## 2. 每个面板的标注清单（result.json → `annotation_checklist`）

| 项 | 判据 |
|---|---|
| axis_labels | y 轴有标签；x 轴有标签或类别刻度 |
| unit | 有单位或声明无量纲；同轴各列单位一致；换算因子与单位表一致 |
| magnitude | 数据范围、对数轴无非正值、% 轴的数值不全在 [-1, 1] 内 |
| legend | 图例项数 = 系列数，名称和颜色一一对应 |
| error_bars | 所画误差类型 = 图注所写误差类型 |
| significance | 只画有来源、且来源写明比较双方的标记；P ≥ 0.05 不算来源；省略的写明原因 |
| sample_size | 每组 n 来自源数据，并写进图注（含缺失值说明，如 “n = 5, one n.d.”）；按面板与论文图注比对，不一致时警告 |

## 3. verification.json 的 8 项

`contract_fields_present`、`values_match_source`、`legend_matches_series`、`units_and_magnitude`、`annotations_sourced`、`exports_verified`、`rerun_identical`、`limitations_declared`。每项写 pass / warn / fail / n/a，附证据和应打开的文件。

## 4. 状态

- `case_status.state`：
  - complete：无 hard fail、contract 键齐全且 schema 通过；
  - blocked：材料本身不足以成图（没有可读的数据表）；
  - failed：运行异常；
  - incomplete：其余情况，骨架阶段也是这个状态。
- `material_status.state`：ok / partial（有表或 PDF 读不全、扫描件、加密、没有论文）/ failed（没有可读的数据表）。
- contract 的状态词表达不了失败时（例如枚举只有 `success`），写真实状态，不写 `success`，并在 `status_detail.contract_status_conflict` 写明；`additionalProperties: false` 且没有 status 字段时，不注入 status。
- 交付：build 在 `/app/work/staging/` 中出图，通过最小交付检查后才替换 `/app/output`；超时（`BUILD_TIMEOUT`）、崩溃（`BUILD_CRASH`）或 spec 被拒时保留上一版，`previous_figure_kept` 为 true。

## 5. uncertainty 三类

- `material_missing` 材料缺失：缺失值（n.d. 等，不当 0）、缺误差值的行、没有论文 PDF、原图只有位图、单位无从得知。
- `undeterminable` 无法判断：n 与图注不符、依靠判断做的单位换算、无单位误差列按数值单位换算、比较对象不明而省略的显著性、原 SVG 没有源数据绑定，以及其他需要人工确认的事项。
- `runtime_failure` 运行失败：重跑哈希不一致、因预算跳过重跑或改前图、改后原图导出失败、渲染超时或崩溃、缺少 PDF 检查工具。

## 6. 交付物（/app/output）

- 图：`<name>.svg`（可编辑主文件）、`<name>.pdf`、`<name>.png`、`<name>_caption.txt`。
- 映射：
  - `mark_map.json` 和 `mark_map.csv`：图元 id → 文件、工作表、行、列、单元格、值、推导方式。
  - `data_to_marks.json`：单元格 → 图元 id。
- 核对：`verification.json`。
- 源包：`source/`，含 spec、样式、数据副本、`make_figure.py` 和库。
- 改图：`edit/`。原地改图时，改后的原件是主交付，重画图用来证明数据绑定。
- 结果：`result.json`。contract 不允许额外字段时，另有 `result_full.json`。
