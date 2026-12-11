# source-bound-chart：每个图元都能回到源数据的科研图表 Skill

把 CSV/XLSX 源数据画成期刊格式的多面板图，或按要求修改已有图。交付物包括：

- 可编辑的 SVG，以及 PDF、PNG；
- 图元到单元格的双向映射；
- 8 项核对结果（`verification.json`）和每个面板的标注清单；
- 结构化的 `result.json`。

模型只写一份引用单元格区间的 `chart_spec.json`。读表、聚合、画图、导出、反读核对、填写 contract 都由脚本完成。

**主攻方向：源数据关联 + 标注校验。** 赛题列出的五个突破方向里，本 Skill 主攻这一个：图上每个数都能找回源单元格，每个标注都要有出处。其余四个方向只做到交付要求。选这个方向，是因为它的结果可以机器核验：

- SVG 按刻度反读的数值与源单元格逐一比对；
- 图例项数、单位和量级、误差类型、显著性来源、样本量逐项打 pass/warn/fail，并附证据；
- 源包重跑后 SVG 哈希一致。

版本 1.1.0。本地测试环境：Python 3.13.5、matplotlib 3.11.2、numpy 2.5.5、PyMuPDF 1.28.2、poppler（pdffonts/pdftotext），macOS。

## 目录

| 文件 | 作用 |
|---|---|
| `SKILL.md` | Agent 读的调用说明：三条命令、spec 格式、失败处理、预算 |
| `scripts/prepare.py` | 盘点 /input：表格分块并给出可直接引用的区间、单位、缺失值、隐藏行、日期格；PDF 图注（误差类型、n）；已有图（SVG/脚本/PPTX/位图）；字体和样式；立即写 incomplete 骨架 result.json |
| `scripts/build.py` | 按 spec 出图、导出、核对，处理改图，写报告和 result.json；渲染在 `/app/work/staging/` 的子进程里进行（硬超时，超时杀整个进程组），通过交付检查后才替换 `/app/output`；最后一行输出 JSON（status、hard_fails、next） |
| `scripts/finish.py` | 依据最新报告写 result.json，不重画：只缺 contract 字段时补 `contract_values` 后运行即可；`--final` 随时可用，之后再运行仍保持 final |
| `scripts/chartlib.py` | 绘图、SVG 标注、反读（含折线）、图例、实体、色盲、导出检查（PDF 矢量/字体、PNG）、原地编辑与几何签名 |
| `scripts/common.py` | 路径、计时、表格读取（自带 XLSX 解析，不依赖 openpyxl）、单位、contract 解析 |
| `resources/journal_styles.json` | 10 套期刊/场景样式（尺寸、字体、字号、线宽、配色、dpi），可直接复用或增加 |
| `resources/checklist.md` | 六类检查点、每面板 7 项标注清单、8 项核对、状态规则和 uncertainty 分类；也可以单独作人工复核清单 |
| `examples/` | 示例：改图任务输入与 spec、dict 和 JSON-Schema 两种 contract 的真实输出，以及可直接运行的 `run_demo.py`（均已标注为示例） |
| `SUBMISSION.md` | 选题、方法和本地测试、A/B 对照结果 |

## 依赖

- 必需：`python3` ≥ 3.9、`matplotlib` ≥ 3.7、`numpy`。
- 可选：`pymupdf`（PDF 文本与图注、SVG 打开检查、原地改图后的 PDF/PNG 导出）；poppler 的 `pdffonts`/`pdftotext`（缺失时改用 PyMuPDF）；`soffice`（只用于 `.xls` 转换）。缺少可选依赖时，对应检查写入 `uncertainty`，不会中断。
- 字体：拉丁字体按 Arial → Helvetica → Liberation Sans → Nimbus Sans → … → DejaVu Sans 回退（衬线同理，Times New Roman 优先）；中文按 Noto Sans CJK SC → Source Han Sans → WenQuanYi → Microsoft YaHei → SimHei → PingFang SC → Heiti SC 等回退。实际使用的字体写入 `result.json → style.font_stack`，PDF 中嵌入为 TrueType。没有中文字体而标签含中文时报 `CJK_FONT_MISSING`，不会输出方框。

## 调用

平台路径：输入 `/input`（`case.json`、`task.md`、数据、PDF、旧图），工作区 `/app/work`，输出 `/app/output`。本地运行可用环境变量 `CHART_INPUT_DIR`、`CHART_WORK_DIR`、`CHART_OUTPUT_DIR` 改路径。

1. `python3 scripts/prepare.py`：打印材料摘要和表格区间（多个文件夹里有同名表时，用相对路径区分，如 `a/data.csv!B2:B5`）。
2. 写 `/app/work/chart_spec.json`（字段见 SKILL.md）；或 `build.py --spec 路径`。
3. `python3 scripts/build.py`：出图并核对；`next` 为 `repair` 时按 hint 改 spec 重跑。
4. `python3 scripts/finish.py --final`：冻结当前结果。

最小可运行示例：`python3 examples/run_demo.py /tmp/chart_demo`。它自己生成一份带 n.d. 缺失值的小表和 JSON-Schema contract，跑完 prepare 和 build，打印状态、8 项核对结果，以及一个图元对应的源单元格。`python3 examples/run_demo.py --edit /tmp/chart_edit` 重放 `examples/example_edit_case.json`：该文件自带全部输入（数据表和待改的原 SVG），跑完改图并打印差异。

所有脚本出错时只打印一行 `{"ok":false,"error_code":...,"path":...,"hint":...}` 并以非 0 退出；spec 有多处错误时一次列出全部（`all_errors`）。

## 输出

`/app/output/` 下有：

- `<name>.svg/.pdf/.png`；
- `<name>_caption.txt`：按数据生成的图注，含误差类型、每组 n、引用的源单元格；
- `mark_map.json` 和 `mark_map.csv`：每个图元一行，含文件、工作表、单元格、值、单位因子、推导方式；
- `data_to_marks.json`；
- `verification.json`：8 项核对，每项 pass/warn/fail/n/a，附证据和文件；
- `source/`（`chart_spec.json`、`style.json`、`sheet_map.json`、数据副本、`make_figure.py`、库代码，可离线重跑出同一 SVG）、改图时的 `edit/`（原件副本、改前图或原地改后的图、`edit_diff.json`）、`result.json`。

`result.json`：output_contract 的每个 key 都放在根层并填入真实内容。contract 可以是“字段 → 说明”的 dict、字段名 list 或 JSON Schema；脚本按字段名和说明匹配内容，按 schema 的 type/enum 转换（如 status 映射为 success/partial/failed 或 done/needs_review/error）。`additionalProperties: false` 时 result.json 只保留 contract 字段，完整内容写到 `result_full.json`。其余固定字段：

- `case_status`：complete / incomplete / blocked / failed，附未填字段、缺失信息和 hard fail；
- `material_status`：哪些材料读不全，例如扫描 PDF、加密、位图原图、缺论文；
- `annotation_checklist`：每个面板的轴标签、单位、量级、图例项数、误差线、显著性、样本量；
- `verification`；
- `status_detail`、`checkpoints`（六类）、`deliverables`、`source_mapping`、`sources`（文件 sha256、用到的工作表和单元格数、引用的图注）、`changes`（每条改动的前后值和原因）、`uncertainty`（material_missing / undeterminable / runtime_failure）、`caption`、`entities`、`style`、`versions`、`reproduce`、`manual_confirmation`、`timing`。

## 方法要点

1. **源绑定**：spec 只能写单元格区间。每个柱、点、误差条、箱线、热图格都有固定 id（如 `m-b-wt-day-3-bar`；中文名用 SHA-256 生成，跨进程不变），SVG 中带 `data-src/data-value/data-n/data-unit`，`mark_map.json` 记录文件、工作表、行、列、单元格、原始值和推导方式（如 “mean of 6 cells”）。源键 = 输入目录内的相对路径 + 文件 SHA-256 + 工作表 + 单元格，`a/data.csv` 与 `b/data.csv` 不会串读，`S1` 等别名照常可用；只写文件名而有重名时报 `SOURCE_AMBIGUOUS`。缺失值（空单元格、n.d.、NA、N/A、#N/A 等）被排除并报告，不当作 0，图注写明（如 “n = 5, one n.d.”）。同一表里的 x/y/err 必须逐行对齐，错位报 `XY_ROWS_NOT_ALIGNED`；汇总值 value/err/n 各引一个单元格，n 须为正整数，误差不能为负。汇总箱线图由 q1/median/q3/须两端五个单元格给出；堆叠柱的正值和负值分别累积（+3 与 −4 都从 0 起）。
2. **反读核对**：不信任绘图过程本身。从输出 SVG 的刻度位置和刻度文字拟合坐标变换（线性/对数），反算每个图元的数值，与源数据比较，容差为轴跨度的 0.2%（对数轴在对数空间比较）；横向位置也核对（误差条、散点、重复点被挪开报 `MARK_MOVED_X`），`data-n/data-value/data-src` 被改报 `DATA_ATTR_MISMATCH`；分母固定为应有的图元数，删掉刻度导致读不出的图元算作失败，不会让分母变小。再独立读一遍源文件（按相对路径和 SHA-256），复算均值、SD、SEM、95% CI。
3. **单位与量级**：同一轴混用不同单位（例如 g 与 mg）直接报 `UNIT_CONFLICT`，指出列并给出换算因子；换算按列执行（例如只换算某个 series 的均值列而不动其误差列），基于判断的换算列入 `uncertainty` 待作者确认。百分数与小数、对数轴上的非正值也会检查。
4. **标注**：
   - 误差类型、n 与论文图注比对。
   - 显著性标记必须引用含比较双方的论文原句，或含星号、P/q 值的单元格；P ≥ 0.05（如 p = 0.9）不算显著性证据。只给了 P 值、没写比较哪两组时，不画，记入 uncertainty。
   - 误差类型和 n 按面板与图注比对（a 面板 SEM、b 面板 SD 不会混在一起）；图注优先取正文 “Figure 3.” 段落，而不是正文中的 “Fig. 3” 引用或 “Extended Data Fig. 3”。
   - 基因名可在 `figure.italic_terms` 中列出，SVG 和 PDF 中都以斜体输出且文字可提取。
   - 图例项数、名称、颜色与系列一一对应。
   - 图上的基因、蛋白、样本名须与源材料逐字一致（区分 Il6 与 IL6）。
   - 无单位的误差列按所属数值的单位换算；"50%" 与 0.5 混在同一区间时拒绝出图；Excel 中百分比格式的单元格按显示值读取。
5. **样式**：期刊尺寸、字体、字号、线宽、配色（默认 Okabe–Ito 色盲友好配色）都来自 `journal_styles.json`；布局自动检测文字裁切、重叠和图例遮挡，并尝试旋转刻度标签。
6. **导出**：SVG 保留 `<text>`（`svg.fonttype=none`），PDF 用 TrueType 嵌入（`pdf.fonttype=42`），检查页面尺寸、字体嵌入、文字可提取、PNG 像素数和 dpi、PDF 与 PNG 一致性；固定 hashsalt 和元数据，重跑 `make_figure.py` 得到相同的 SVG 哈希。
7. **改图**：已有 SVG 用 `inplace` 原地改文字、颜色、字体、尺寸。改后的原件是主交付；重画的图只用来证明数据绑定，改后原件导出失败时状态为 incomplete，不借用重画图报完成。只改样式时，spec 可以不写面板。脚本核对所有几何元素未动：几何签名包含每个元素的坐标、圆的 r、椭圆、所有父级和 CSS 的 transform、可见性（`display:none`、`opacity:0`）、`viewBox`、刻度文字（10 → 100 会被发现）和数据图元个数，整组移动或删点都会被拒绝。relabel 可用 `region`（yticks/xticks/legend）或 `id` 定位，默认不碰刻度和图例；按系列改色时图例色块一起改。要换单位、换样式或原图是位图/脚本时用 `rebuild`，从源数据重画，并输出改前图和按源单元格逐一配对的 `edit_diff.json`（数据是否变化、单位因子、增删的文字、样式前后）。原地改时若只改单位文字而刻度数值不变，报 `INPLACE_UNIT_CHANGE` 并拒绝。

8. **稳健交付**：build 先在 `/app/work/staging/` 中出图，通过最小交付检查（文件存在、非空、SVG 可解析、PDF 头、PNG 签名）后才原子替换 `/app/output` 和 `result.json`；主渲染和 PyMuPDF 导出都在子进程里运行，按同一个 870 s 绝对截止时间设硬超时，超时杀掉整个进程组。超时、崩溃或 spec 被拒时上一版产物原样保留，并在 `runtime_failure` 中记录。剩余时间不足时跳过高 dpi 重跑检查和改前图。
9. **contract**：`figures/figure03.svg`、`qc/preview.svg` 这类安全的相对子路径原样保留，同后缀可以有多个文件；schema 只允许 `success` 而运行失败时，写真实状态并记录 `CONTRACT_STATUS_CONFLICT`，不冒充成功；`additionalProperties: false` 且没有 status 字段时不注入 status；可为 null 的必填字段和空数组 `[]` 视为合法。

## 限制

- 只处理数据图表（bar/dot/box/scatter/line/heatmap 及其多面板组合），不画机制图、流程图等示意图。
- 不做统计检验；显著性标记按引用的来源原样标注。
- 位图原图不做像素测量，只能依据源数据重画；PPTX 中的图不原地编辑，改为重画。
- 原地改外来 SVG 后，PDF/PNG 由 PyMuPDF 导出，字体换成度量兼容的内置字体（Helvetica/Times，中文用回退字体），已在 soft warning 中注明；SVG 本身保留原字体名。PyMuPDF 不可用或导出失败时仍交付改后的 SVG，状态为 incomplete。
- 热图只支持整面板单位换算；自定义图型需要扩展 `chartlib.py`。

## 自查

- 看 `build.py` 最后一行：`reverse_read` 应为 N/N，`rerun_identical` 为 true，`hard_fails` 为空。
- 打开 `mark_map.json` 任取一个 id，到源表对应单元格核对；或在 `data_to_marks.json` 中由单元格找到图元 id，再在 SVG 中搜索该 id。
- 在 `/app/output/source` 下运行 `python3 make_figure.py /tmp/rerun`，比较 SVG 哈希。
- 本地 9 个测试目录共 188 项检查，核对的是产物而不是退出码，全套约 280 秒，结果见 SUBMISSION.md。覆盖：
  - 多面板；
  - 中英文改图，含重画、原地改、只改样式、父级移动、错误单位；
  - 对抗输入；
  - 三种 contract 形式和中文字段名 contract；
  - 健壮性：空行错位、无单位误差列、单位冲突、百分数混用、Excel 百分比格式、引号内分隔符、非显著性单元格、嵌套 schema、被拒的修复保留上一版图、重画时数据被换；
  - P0 回归：渲染超时或崩溃时保留旧产物、x/y/err 错位、`a/data.csv` 与 `b/data.csv`、跨列 g/mg、汇总单元格规则、圆的 r 与刻度 10→100、删点、原地改图导出失败、无 status 的严格 schema、中文 id 跨进程一致、p = 0.9、+3/−4 堆叠、汇总箱线图、横向挪动与 `data-n` 篡改、对数轴容差。

## 实测对照（摘要）

本地对抗案例，GPT 作为执行模型，每个条件跑 1 次，详见 SUBMISSION.md：

- 有无 Skill，SVG 反读的 65 个数值都与源数据一致；8 项标注检查中，有 Skill 的 5 次运行（含终版和一个中间版本）都是 0 错，无 Skill 两次分别是 1 错和 0 错。
- 只有带 Skill 的运行交付了：SVG 图元上的 `data-src`（53 个）、`/app/output/source` 中可重跑且哈希一致的源包、PLOS 要求的 Arial 字体和 190 mm 图宽。
- 同推理强度下，耗时 552 s → 83 s、163 s → 78 s；输出 token 22,712 → 1,289、5,506 → 834。终版：6 条命令、1,837 个输出 token、172 s，其中首次建立字体缓存约 1 分钟。
