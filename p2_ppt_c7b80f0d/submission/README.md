# paper-to-academic-ppt Skill

将科研论文 PDF 与给定的可编辑母版模板（`.pptx` / `.potx`）或起始演示文稿（starting deck）转换为**主线清晰、证据逐页可回溯、严格继承母版占位符、附不复述页面讲稿并经真实渲染核验**的学术汇报 PPT。

## 1. 目录结构

```
submission/
├── SKILL.md                        # Agent 调用指令与三步工作流
├── README.md                       # 本说明文档
├── SUBMISSION.md                   # 参赛作品说明（好任务 / 好作品 / 好效果）
├── GITHUB_URL.txt                  # 公开仓库链接
├── scripts/
│   ├── prepare.py                  # 命令 1：环境探测、PDF 切句编号、智能抽图抽表、模板解析、生成 ≤35 KB 证据包
│   ├── build.py                    # 命令 2：计划前置校验、合并与母版占位符填充、<a:noAutofit/>、等比插图、展开证据映射
│   ├── finish.py                   # 命令 3：LibreOffice+pdftoppm 150 dpi 渲染、7 项结构化核验、状态判定与 result.json 落盘
│   └── pptx_lib.py                 # 共用库（OOXML、母版/主题解析、字体映射、切句、数字归一化/派生复算、n-gram）
├── resources/
│   ├── outline.template.json       # 按汇报时长与页数上下限计算页面角色配额的复用模板
│   └── evidence_map.template.json  # 页级证据映射表标准字段模板（所有 span_id 展开为 {span_id, source_page, quote}）
└── examples/
    ├── README.md                   # 最小调用示例说明
    ├── deck_plan.example.json      # 计划文件示例（标明示例）
    └── result.example.json         # 结构化输出示例（标明示例）
```

## 2. 运行依赖与安装

### Python 依赖（Python 3.10+）
- `PyMuPDF`（`fitz`，PDF 双栏文本提取、图表区域定位与直接裁剪、渲染 PDF 字号与越界检查；若缺失可退回 `pdftotext`）
- `python-pptx` + `lxml`（**可选优先**：若运行时预装则优先使用；若缺失，脚本自动平滑降级到纯 Python 标准库 `zipfile` + `xml.etree.ElementTree` OOXML 后端，同样支持母版/版式占位符继承、`.potx`、`<a:noAutofit/>`、插图与备注）
- 无需 `Pillow`：PDF 裁剪与缩略图标注由 `fitz` 直接完成，PNG 宽高由纯标准库 `struct.unpack` 解析文件头读取。

本地测试安装方式（建议使用独立虚拟环境，勿放入 `submission/`）：
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install python-pptx pymupdf lxml
```

### 系统工具
- `soffice` / `libreoffice`（无头模式将 `.pptx` 导出为 `.pdf`，使用隔离配置目录 `-env:UserInstallation=...`）
- `pdftoppm`（Poppler，按 150 dpi 导出逐页 PNG 预览）
- `pdftotext`（Poppler，验证渲染 PDF 标题可读性，以及 `fitz` 不可用时的文本回退）
- `pdffonts`（Poppler，核验渲染 PDF 实际嵌入与替换字体）
- `fc-list`（Fontconfig，探测系统已装西文与 CJK 字体）
- `tesseract`（可选，用于扫描件低文本页 OCR，最多 6 页、单页 15s 超时）

## 3. 调用方式

在 Harbor 评测运行时，Skill 挂载在 `/skills/weekly-skill`，默认输入为 `/input`，中间目录为 `/app/work`，输出目录为 `/app/output`：

```bash
S=/skills/weekly-skill/scripts
python3 "$S/prepare.py"
# Agent 读取 /app/work/brief.json 与 evidence_pack.json，写入 plan/storyline.json 与 plan/part1.json
python3 "$S/build.py" && python3 "$S/finish.py" --no-render
# Agent 写入 plan/part2.json
python3 "$S/build.py" && python3 "$S/finish.py"
# 如有 repair_targets，仅修复对应页后再执行一次 build.py && finish.py
# 若 elapsed > 600s 或任意阶段需立即落盘：
python3 "$S/finish.py" --final
```

本地独立复用可通过命令行参数或环境变量覆盖目录：
```bash
python3 scripts/prepare.py --input-dir ./case --work-dir ./work --output-dir ./out
python3 scripts/build.py   --work-dir ./work --output-dir ./out
python3 scripts/finish.py  --work-dir ./work --output-dir ./out
```

## 4. 输入与输出说明

### 输入（`/input`）
- `case.json`：案例标识（`case_id`）、约束（听众、时长、页数上下限/精确页数、语言）、`output_contract` 及材料路径。
- `task.md`：任务说明与附加约束。
- 论文 PDF（必需），以及可选的 `.pptx`/`.potx` 模板和/或起始演示文稿（`starting_deck`）。

### 输出（`/app/output`）
- 契约指定文件名的可编辑 `.pptx`（严格继承模板母版、版式与主题配色；删干净模板示例页；起始 deck 模式下原地修改并生成 `before_after_diff.json`）。
- 渲染预览 PDF 与 `previews/slide_XX.png`（150 dpi）。
- `evidence_map.json`：逐页证据映射表，所有 `span_id`（含 `backup_qa`）全部展开为 `{span_id, source_page, quote}`。
- `layout_report.json`：逐页版式、占位符 `idx`、实际字号、`<a:noAutofit/>`、字体映射与溢出报告。
- `verification.json`：7 项自动核验报告与结构化 `repair_targets`。
- `result.json`（≤20 KB，契约禁止额外字段时额外诊断写入 `audit.json`）：契约字段、诚实状态、展开后的来源定位、修改记录、分类不确定性与产物相对路径。

## 5. 适用范围与限制

- 聚焦「论文内容 → 学术汇报 PPT」的结构重组、母版适配、证据映射与渲染验证；不替代科研绘图美化或独立论文精读。
- 首版直接等比裁剪插入论文原图，不重绘复杂数据图；复杂多公式/无文本扫描页在缺失 OCR 或超过 6 页 OCR 上限时如实标注 `partial` 与 `uncertainty`。
- 派生数字仅对 `ratio | diff | pct_change | sum | mean` 五类做容差复算，其他推断值不放上页而写入不确定性说明。

## 6. 维护信息

- 版本：`1.0.0`
- 许可与复用：本 Skill 脚本、大纲角色模板（`resources/outline.template.json`）及页级证据映射模板（`resources/evidence_map.template.json`）均为无外部隐含路径依赖的 UTF-8 纯文本，可直接复用于任意科研论文汇报任务。
