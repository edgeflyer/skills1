# paper-to-academic-ppt Skill (v3.0)

将科研论文（PDF / MD / TXT / TEX / DOCX 及多源补充材料）与给定的可编辑母版模板（`.pptx` / `.potx`，支持多母版、亮/暗底、16:9 与 4:3）或起始演示文稿（starting deck）转换为**主线清晰、科学主张与量纲归属严格核验、100% 模板母版与主题色联动、含原生可编辑表格与 KPI 卡片、附不复述讲稿并经实盘回读与 150 dpi 渲染核验**的学术汇报 PPT。

## 1. 目录结构

```
submission/
├── SKILL.md                          # Agent 调用指令与 3 步工作流
├── README.md                         # 本使用与方法说明
├── SUBMISSION.md                     # 参赛作品说明（好任务 / 好作品 / 好效果）
├── GITHUB_URL.txt                    # 公开仓库链接
├── scripts/
│   ├── prepare.py                    # 命令 1：多源发现、首页作者/机构/年份提取、1-to-1 抽图抽表、多母版解析、重要性预算打包
│   ├── build.py                      # 命令 2：宽容批量校验、母版占位符与 schemeClr 主题联动排版、原生表/KPI/结论条、稳定 ID 定向编辑
│   ├── finish.py                     # 命令 3：独立 PDF/PNG 状态机、实盘 PPTX 回读、量纲/归属/对比度 7 项核验、Schema 严格落盘
│   └── pptx_lib.py                   # 共用库（多母版/暗底解析、物理量纲复算、实盘回读、python-pptx 与纯标准库双后端）
├── resources/
│   ├── outline.template.json         # 按时长与页数计算角色与 covers[] 配额的复用模板
│   └── evidence_map.template.json    # 页级证据映射表标准模板（含 source_file、table、visible_claims 与展开 span）
└── examples/
    ├── README.md                     # 3 组最小调用示例说明（均标明示例）
    ├── deck_plan.example.json        # 示例 1：含原生表格、KPI 卡片、归属声明与结论条的标准结果页计划
    ├── short_and_edit.example.json   # 示例 2 & 3：4 页短汇报（covers[]）与起始 deck 稳定 ID 定向编辑计划
    └── result.example.json           # 示例输出：契约合规的 result.json 结构
```

## 2. 运行依赖与安装

### Python 依赖（Python 3.10+）
- `PyMuPDF`（`fitz`，PDF 双栏提取、图表 1-to-1 定位裁剪、渲染 PDF 几何与对比度检查；缺失时回退 `pdftotext`）。
- `python-pptx` + `lxml`（**可选优先**：预装时优先使用；缺失时自动切换至**纯 Python 标准库 `zipfile` + `xml.etree.ElementTree` OOXML 后端**，完整支持多母版继承、原生可编辑表格 `<a:tbl>`、KPI 卡片、结论条、`<a:noAutofit/>`、稳定 ID 编辑与母版主题联动）。
- 零 `Pillow` 依赖：PDF 裁剪由 `fitz` 直接完成，PNG 尺寸由纯标准库读取 IHDR。

### 系统工具
- `soffice` / `libreoffice`（无头模式导 PDF，隔离配置目录 `-env:UserInstallation=...`）
- `pdftoppm`（可选：150 dpi PNG 导出；缺失时仍正常导出并登记 PDF）
- `pdftotext` / `pdffonts` / `fc-list`（渲染可读性、字体嵌入与系统字体探测）
- `tesseract`（可选：扫描件低文本页 OCR，最多 6 页、单页 15s 超时）

## 3. 调用方式

```bash
S=/skills/weekly-skill/scripts; [ -d "$S" ] || S=./scripts
python3 "$S/prepare.py"
# 读取 /app/work/brief.json 与 evidence_pack.json，写入 plan/storyline.json + part1.json（或 deck_plan.json）
python3 "$S/build.py" && python3 "$S/finish.py" --no-render
# 写入 plan/part2.json，执行完整构建、渲染与 7 项实盘回读核验
python3 "$S/build.py" && python3 "$S/finish.py"
# 异常秒级落盘（零重渲染）
python3 "$S/finish.py" --final
```

本地独立运行可通过 `--input-dir` / `--work-dir` / `--output-dir` 覆盖目录。

## 4. 核心方法与质量保障

1. **科学主张驱动的证据链**：保留多源相对路径 `source_file`；支持 `attribution`（`this_work` vs `baseline_prior_work`）与 `value_kind`（`absolute | relative_retention | delta_pp | speedup_ratio`）核验；物理量纲感知派生复算（允许 `20 ms == 0.02 s` 与 `10 pp`，拦截 `20 ms / 10 s = 2×` 与 `20 ms - 10 s = 10 GB`）；从最终 `.pptx` 实盘回读全部可见数字、表格单元与 KPI 卡片。
2. **模板感知顶会级视觉 + 100% 主题联动**：解析全部 `slideMaster`、`theme`、`clrMap/clrMapOvr`、实际画布比例（16:9 / 4:3）与亮/暗背景；所有原生表格、KPI 卡片、机制卡片、封面亮点条与结论条均使用 `schemeClr` + `lumMod/lumOff` 继承主题色（0 硬编码死色），修改模板占位符坐标或主题配色后成品自动联动；绝不产生 `cy="0"` 塌陷或 `...` 标题截断。
3. **三种明确模式**：`create_from_template`（新建）、`edit_starting_deck`（按稳定 `slide_id` 定向 `keep/modify/delete/add`，保留未改页与角标 logo 并产出精确 `before_after_diff.json`）、`adapt_to_template`（起始 deck 迁移至独立新模板，绝不混用两包 `layout_index`）。
4. **严格契约注册与 Schema 校验**：保留契约相对子路径（如 `exports/talk.pptx`）；校验 JSON Schema `type / enum / const / additionalProperties`，允许合法空数组与显式 `null`，不为未知字段瞎填 `0`，保护系统字段不被 `result_extra.json` 覆盖。

## 5. 适用范围与限制

- 聚焦「论文材料 → 可讲、可核验、可编辑学术 PPT」转换；不替代独立科研绘图美化。
- 多子图（panel a/b）无法可靠自动分割时显式标注 `full_figure_with_panel_focus` 并展示整图；扫描件缺 OCR 或超 6 页上限时如实标注 `partial` 与 `uncertainty`。
- 版本：`3.0.0`（纯 UTF-8 文本包，无二进制或个人环境依赖）。
