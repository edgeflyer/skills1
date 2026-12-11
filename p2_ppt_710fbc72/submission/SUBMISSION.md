# 作品提交说明：学术 PPT 模板与格式适配 Skill（`ppt-710fbc72`）

## 一、好任务：解决什么真实痛点，为什么值得做

科研人员在学术会议汇报、组会答辩与课题中期检查中，最常见且最耗时的文档工程痛点不是“从零写几页文字”，而是**把已有学术草稿（如旧 4:3 PPTX）或源论文材料（PDF/Markdown/LaTeX/DOCX/补充表）无损、精准、整册一致地适配到目标会议/机构模板（`.pptx/.potx`）中**。

通用基础 Agent 在面对该任务时经常出现七类典型失真：
1. **假套模板**：把内容塞进新建空白框或硬编码 RGB 配色，破坏 `slideMaster` / `slideLayout` / `theme` 继承，修改母版后成品毫无联动；
2. **只改前三页**：整册迁移时丢弃后续页面、丢失原表格行列、丢失嵌入图或讲稿备注；
3. **装饰遮挡与暗底不可读**：无视模板母版上的机构 Logo、页眉条或会议页脚，或在暗色模板中出现浅字配浅底表头；
4. **图表畸变与错位**：强行拉伸位图导致坐标轴和曲线变形，或图号/表号与正文引用不符；
5. **溢出硬压字号或截断标题**：靠把正文压成 8pt 或把标题截成 `...` 来勉强塞进文本框；
6. **导出渲染失真**：PPTX 看似正常，导出 PDF 后因字体缺失出现 `Type 3` 位图回退、中文豆腐块或元素越界；
7. **不可复核**：缺少模板契约、逐页适配记录、证据定位和失败恢复机制，他人无法复跑核对。

本 Skill 将“模板契约解析 → 模板感知全册构建 → 7 维度真机渲染审计”封装为可复跑、零依赖风险的确定性流水线，让 Agent 只需聚焦学术逻辑组织，将底层 OOXML、视觉一致性与科学核验交给可靠脚本保障。

---

## 二、好作品：核心架构、使用方式与关键创新

### 1. 极简 3 步低摩擦调用（面向文本推理 Harness 深度优化）
整套 Skill 采用纯文本 13 文件自包含结构（零跨目录依赖），Agent 仅需依次执行 3 条无长参数命令（默认读写 `/input`、`/app/work`、`/app/output`），无需模型肉眼读 PNG：
1. `python3 /skills/weekly-skill/scripts/prepare.py`：自动识别 3 种运行模式（**Mode A `migrate`** 已有草稿整册迁移、**Mode B `paper_to_template`** 论文直接套目标模板、**Mode C `hybrid`** 混合迁移并交叉核验论文）；解析多母版/多主题 `.pptx/.potx` 生成 `/app/output/template_contract.json`（含 `slideMaster`/`theme` SHA-256 指纹、`clrMap/clrMapOvr`、亮/暗画布判定、母版装饰区 `master_decorations`、每版式 `safe_content_box_in`、WCAG 2.1 对比度矩阵及 `fc-list` 度量兼容字体映射）；无损抽取源 deck 全部 1..N 页（标题、要点、原生表、嵌入图原始像素尺寸、图表与备注）或论文双栏阅读序句子（`source_page >= 1`）、首页真实作者/机构/年份及图表；并立即落盘诚实 `incomplete` 骨架 `result.json`。
2. `python3 /skills/weekly-skill/scripts/build.py`：容错规范化 `/app/work/adapt_plan.json`（支持单文件与 `storyline + part*.json` 分批计划）；100% 保留目标模板母版与主题、按 OPC 可达性清除模板自带示例页；对干净标题占位符不覆写 `<a:xfrm>` 以保持**真实母版几何联动**，需要调整时先完整落盘四维坐标严防 `cy="0"` 塌陷，并按 ECMA-376 顺序写入 `<a:noAutofit/>`；全册采用 `schemeClr` 主题色（0 硬编码 RGB）、宽图（aspect ≥ 1.8）上下分栏 / 标准图左右分栏等比插图（`distortion ≤ 2%`）、双后端高质量原生可编辑表 `<a:tbl>`、加粗引导词、KPI 指标卡、结论条，并保留原模板会议页脚与原生页码；输出契约 `.pptx`、`adaptation_report.json`、`evidence_map.json` 及 `migration_diff.json`。
3. `python3 /skills/weekly-skill/scripts/finish.py`（支持 `--no-render` 快速结构初检与 `--final` 零重渲染秒级落盘）：调用 LibreOffice + `pdftoppm -r 150` 导出 PDF/PNG；从落盘后的 PPTX 与渲染 PDF 真实回读执行 **7 维度模板保真与批量一致性审计**（写入 `template_fidelity_audit.json` 与 `verification.json`），最后严格按 `output_contract` JSON Schema 落盘 `result.json`（禁用额外字段时自动将诊断分流至 `audit.json`）。

### 2. 双后端零依赖兜底与可复用资源
- **双后端无缝切换**：优先使用 `python-pptx`，缺失时（或设 `PPT_FORCE_STDLIB=1`）自动降级到 `scripts/template_ooxml.py` 内置纯 Python 标准库 OOXML 引擎（支持完整原生表格、PNG/JPEG/GIF/BMP 纯标准库头解析零 Pillow 依赖、讲稿备注及字节级 `slideMaster`/`theme` 零篡改）。
- **可复用资源沉淀**：提供独立的 [`resources/typography_layout_policy.json`](./resources/typography_layout_policy.json)（16:9 与 4:3 字号阶梯、边距、WCAG 阈值与字体映射策略）和 [`resources/template_checklist.json`](./resources/template_checklist.json)（7 维度批量一致性与证据映射字段规范），以及明确标注为示意的 [`examples/`](./examples/) 最小调用示例。

---

## 三、好效果：本地 9 组端到端实测与对抗反例验证（仅报告真实本地实测，不编造平台分）

在本地真实运行环境（Python 3.13 + LibreOffice `soffice` + `pdftoppm` / PyMuPDF `fitz` 150 dpi + `pdffonts` + `fc-list`）上，我们在隔离工作区 `work/run_tests.py` 对本 Skill 完整执行了 **9 组端到端回归测试 + 6 组 Codex 审计 P0 对抗反例**（正负例目录完全隔离），并对导出的 150 dpi PNG 逐页肉眼抽检，全部通过（9/9 PASS，0 未解 P0 缺陷，0 `schema_errors`）：

| 测试组 | 测试场景 | 关键本地实测指标 | 结论 |
|---|---|---|---|
| **Test 1** | Mode A 整册迁移：6 页 4:3 旧草稿（含原生表+PNG/JPEG+长标题+备注）→ 16:9 带顶角 Logo 与会议页脚的亮底模板（含 2 页待清理示例页） | 6/6 页无损全迁（`SOURCE_CONTENT_LOSS=0`）；`title_jitter_mm = 0.0 mm`；`max_aspect_distortion = 0.0`；Logo 碰撞 `0`；会议页脚 `ICML 2026 · Oral Track` 保留；**母版联动实测**：修改输出 PPTX 母版标题 Y（`0.28"→0.63"`）与 `theme1` `accent1` 配色，全部 5 页内容页标题 Y 实测同步联动至 `0.63"` 且原生表头同步变色 | **PASS** (17.04s) |
| **Test 2** | 暗色背景双母版 `.potx` 模板 + 非标准占位符 `idx=37` | 正确改写 `.potx` Content-Type 并识别 `is_dark_bg=true` 与 2 个母版；`min_observed_contrast = 5.75:1`（暗底高对比，表头自动反色，0 处 WCAG 失败）；`cy_zero_count = 0`；150 dpi PDF/PNG 渲染清晰 | **PASS** (12.89s) |
| **Test 3** | Mode B 英文双栏论文 PDF（含宽图 Fig 1、方图 Fig 2、结果表、页 1 真实作者）套目标模板 | 首页自动抽取真实作者与机构（无重复年份、无受众冒充作者）；宽图自动上下分栏、方图左右分栏垂直居中；KPI 卡 + 原生表 + 结论条 + 封面亮点卡渲染规整；讲稿定量推导（`table_ref` `94.2% - 89.6% = 4.6 pp`）、时长与重合度全达标；`Type 3` 字体 = 0 | **PASS** (16.75s) |
| **Test 4** | 中英混排论文 + 溢出治理 + 科学/量纲反例拦截（正负例目录严格隔离） | 正例中英混排无豆腐块（`Type 3` 字体 = 0），放行 `20 ms == 0.02 s` 与 `10 pp`；独立负例目录稳定输出 `ok=false, audit_passed=false`，精准拦截 `20 ms / 10 s = 2x`（`DERIVATION_INVALID`，期望 `0.002`）与归属颠倒（`ATTRIBUTION_SWAP`） | **PASS** (15.15s) |
| **Test 5** | Mode C 混合模式 + 嵌套契约子路径（`exports/talk.pptx`、`reports/review.pdf`）+ 严格 Schema（`additionalProperties: false`）+ 4 页 `covers[]` + `--no-render` / 缺 `pdftoppm` / `--final` / 过短讲稿负例 | 4 页短汇报覆盖全主线；`--no-render` 诚实返回 `incomplete`；缺 `pdftoppm` 时自动降级 PyMuPDF (`fitz`) 150 dpi 渲染预览（`png_backend="fitz"`）；`--final` 校核 `render_stamp.json`（含 `build_id` 与逐页 PNG SHA-256）实测 **0.777s** 零重渲染完成；独立过短讲稿负例（`10s / 60s`）诚实降级为 `partial` 不与 `dim7.passed=false` 矛盾 | **PASS** (35.91s) |
| **Test 6** | 纯标准库 `stdlib_ooxml` 兜底（`PPT_FORCE_STDLIB=1`，零 `python-pptx` / 零 `Pillow`）同时跑 Mode A 6 页全迁 + Mode B 含原生表出稿 | Mode A 与 Mode B 均 `status=completed`；`slideMaster*.xml` 与 `theme*.xml` **原始字节 SHA-256 100% 一致**；纯标准库成品同样通过**母版标题 Y 与主题色联动实测**及 LibreOffice 150 dpi 渲染 | **PASS** (28.65s) |
| **Test 7** | **真实 4:3 目标模板**（10×7.5 in，含顶条、Logo、底栏页脚与 6 行密集原生表）双后端同步验证（`python-pptx` + `stdlib_ooxml`） | `safe_content_box_in` 严格限制在 4:3 底栏页脚上方（绝不撑穿）；双后端 6 行原生表行高与内边距高度一致，0 碰撞、0 越界、150 dpi PNG 渲染规整 | **PASS** (24.67s) |
| **Test 8** | **异构双母版 `.potx`**（Master 0 亮底 Times New Roman + 标题 Y=0.45"；Master 1 暗底 Arial + 标题 Y=0.72"） | 双母版各自保留独立字体族（`['Times New Roman']` vs `['Arial']`）与高对比配色；按 `(layout_path, role_group)` 分组计算标题抖动 `title_jitter_mm = 0.0 mm`，不误杀合法异构母版 | **PASS** (12.36s) |
| **Test 9** | **6 组 Codex 审计 P0 对抗反例全覆盖**（输入发现/作者边界/同路径拒绝/必选模板缺失/Mode A 清空第 2 页正文/多实体归属颠倒/篡改 `table_id` 单元格/科学计数与量纲边界/删 `[Content_Types].xml` 或 `_rels/.rels`/不存在 `idx=999`/残缺 `slide_01+slide_07.png`/字典 `notes` 与 `part2` 优先 `part10` 自然排序/`result_extra.json` 保护键） | 全部 6 组 P0 正反例探针（`p0_1`..`p0_6`）100% 按预期放行或拦截 | **PASS** (15.00s) |

> 注：以上所有实测均在本地构造测试集上完成，用于验证功能、一致性与鲁棒性；平台 3 个隐藏正式案例及与无 Skill 基线 Agent 的对照得分以官方 Harbor 评测为准。
