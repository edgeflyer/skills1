# 提交说明：source-bound-chart

## 好任务：要解决的问题

科研图最常见的错误不是画不出来，而是画得像却对不上数：柱高与源表差一位小数、把 n.d. 当 0、同一张表里 g 和 mg 混用、图例颜色和系列错配、Il6 写成 IL6、导出的 PDF 文字被转曲或字体没嵌入。这些错误在图面上看不出来，审稿或返修时才暴露。

本 Skill 只解决一件事：**让图上的每个图元都能回到源数据的单元格，并且在交付前被脚本逐一核对。** 适用于柱状、点图、箱线、散点、折线、热图及其多面板组合，包括按期刊格式重画和修改已有图。不做示意图和统计检验。

**主攻方向：源数据关联 + 标注校验**（赛题五个突破方向之一）。选它，是因为它的结果可以由第三方机器核验，不依赖看图：

- 每个图元到单元格的映射，`mark_map.json` 和 `mark_map.csv` 各一份；
- SVG 按刻度反读的数值与源数据逐一比对；
- 每个面板 7 项标注清单：轴标签、单位、量级、图例项数、误差线、显著性、样本量；
- `verification.json` 的 8 项 pass/fail，附证据和文件；
- `case_status` 区分 complete / incomplete / blocked / failed，`material_status` 单独说明哪些材料读不全。

其余四个方向（期刊样式、改图、导出、contract）只做到交付要求。

## 好作品：怎么做

- **模型只做判断，脚本做全部机械工作。** 模型读 `prepare.py` 的摘要后，写一份只含单元格区间的 `chart_spec.json`；聚合、单位换算、画图、导出、核对、填写 `result.json` 都由脚本完成。这样模型不会抄错数字，也不需要看图。
- **图元级源绑定。** 每个柱、点、误差条、箱线、热图格在 SVG 中有固定 id 和 `data-src/data-value/data-n/data-unit`；`mark_map.json`（图元 → 文件/工作表/行/列/单元格/推导方式）和 `data_to_marks.json`（单元格 → 图元）支持双向查找。
- **交付前反读。** 不信任绘图过程：从输出 SVG 的刻度拟合坐标，反算每个图元的数值，与源数据比较；再独立重读源文件，复算均值、SD、SEM、CI。另有图例一一对应、实体拼写与大小写、误差类型与 n 对照图注、单位冲突、色盲 ΔE、字体嵌入、页面尺寸、dpi、CJK 缺字、重跑哈希等检查，归入题目要求的六类检查点。
- **改图保留来源。** 已有 SVG 原地修改文字、颜色、字体，改后的原件就是主交付；脚本证明几何未变，几何签名包含父级 transform；换单位、换期刊样式或原图只有位图时从源数据重画，输出改前图和按源单元格配对的差异文件。只改单位文字而不改刻度的编辑会被拒绝。
- **任意 contract 形式。** dict、list、JSON Schema 三种 output_contract 都按字段名和说明自动填写真实内容，遵守 type、enum 和 `additionalProperties: false`；状态只由 hard fail 决定，soft warning 分到“材料缺失 / 无法判断 / 运行失败”三类。
- **可复用资源。** `resources/journal_styles.json`（10 套期刊和场景样式）、`resources/checklist.md`（六类检查点和错误码）、输出中的 `source/`（spec、样式、数据副本和 `make_figure.py`，离线重跑得到相同 SVG）。

## 好效果：实测结果

### 本地端到端测试

`work/tests/run_tests.py`（不在提交目录中）对 9 个测试目录各跑完整流程，并检查产物本身：独立用 openpyxl/csv 重读单元格核对柱高和散点、SVG 中的 `<text>` 和 id、pdffonts 字体嵌入、PNG dpi、result.json 的 contract 字段、类型和枚举、改图差异文件，以及篡改检测（把一个柱子挪高 8 pt、交换图例文字后，核对必须报错）。

| 测试 | 内容 | 结果 |
|---|---|---|
| case1 多面板 | XLSX 三张表 → 柱+点、散点、折线，Nature 双栏 600 dpi；含 n.d.、图注 n 不一致、未写比较对象的显著性、篡改检测 | 31/31，反读 133/133（含折线顶点），重跑哈希一致；`**` 因原句没写比较双方而不画并记入 uncertainty；verification 8 项无 fail；mark_map.csv 行数 = 图元数 |
| case2 中英文改图 | CSV + 外来 matplotlib SVG：重画（Cell 样式、pg/mL→ng/mL、中文轴标）、原地改（标题、配色、字体）、只改样式、给父级 `<g>` 加位移、错误的单位重命名 | 29/29；PDF 嵌入 Heiti 和 Arial；原地改后的原件是主交付，几何元素全部不变；父级位移和错误单位编辑都被拒；改后原件导出失败时状态为 incomplete，仍交付改后的 SVG，不借用重画图的 PDF |
| case3 对抗输入 | 同轴 g 与 mg 混用、表头行进入区间、不存在的列和工作表、IL6 与 Il6 大小写、只有位图的旧图、JSON-Schema contract | 26/26；三处引用错误一次报出；单位冲突指出列并给出换算因子；状态枚举正确 |
| case4 ×3 | 同一数据分别配 dict、list、JSON Schema 三种 contract | 12/12、12/12、14/14 |

另有 case5：用题目输出要求中的中文字段名（可编辑源文件、导出件、来源与修改记录）和含义模糊的字段（figure、legend、notes）作为 contract，5/5。

case6 健壮性（15/15）：
- x/y 在不同行有空格时按源行配对；
- 无单位的 SEM 列随数值从 mg 换算成 g；
- h 与 min 混在同一 x 轴时报 UNIT_CONFLICT；
- "50%" 与 0.5 混在同一区间时报 MIXED_PERCENT_ENCODING；
- Excel `0%` 格式单元格按显示值读取；
- 引号内的分号不拆列；
- 显著性引用普通测量单元格时报 SIG_SOURCE_NOT_SIGNIFICANCE；
- 嵌套 schema contract 正确填写；
- 被拒的修复保留上一版图；
- 重画时把柱子换到别的单元格，报 EDIT_CHANGED_DATA；
- 状态枚举只有 `success` 而核对失败时写 `incomplete`，不写 `success`，并记录 CONTRACT_STATUS_CONFLICT。

case7 P0 回归（44/44）：第二轮审计的每个复现反例各一条检查，见下文“第二轮审计后的修复”。

合计 188 项检查全部通过，全套运行约 280 秒，其中约 45 秒是故意注入的渲染挂起，用来测硬超时。`examples/run_demo.py` 可以单独运行：自建数据，跑完 prepare 和 build，8 项核对全部 pass。

### 严格复核后的改进

我们按评分维度（40/25/15/10/10）做了一次严格复核，指出 12 个问题，已全部修复，并为每处修复补了测试：

- 数据配对：x/y/err 按源行配对，空格不再错位。
- 单位：误差列继承数值单位；x 轴单位冲突、百分数混用都会拦下；Excel 百分比格式按显示值读取。
- 显著性：证据须是比较双方明确的原句，或 P/q/星号单元格。
- 原地改图：改后原件成为主交付，几何签名包含父级 transform。
- 重画差异：用各图元自己的单位因子比较，有未配对的图元就报 EDIT_CHANGED_DATA。
- contract：实做 JSON Schema 校验（嵌套必填、枚举），并写出 `case_status`。
- 流程安全：先写骨架；spec 校验通过后才清空旧产物；预算不足时跳过重跑并写明原因。
- 导出：PDF 是否为矢量、PNG 色彩标记按实测报告。
- 源包和读入：折线本体也有源绑定并参与反读；CSV 分隔符识别跳过引号内内容；.xls 转换不写到输入目录。

### 第二轮审计后的修复（1.1.0）

第二轮独立审计找出 6 组会影响交付或核对可信度的问题，已全部修复，每个复现反例都写成了回归测试（case7 及 case2、case6 中新增的检查）：

- **交付安全**：build 在 `/app/work/staging/` 中出图，通过最小交付检查后才原子替换 `/app/output`；主渲染和 PyMuPDF 导出在子进程中运行，按同一个绝对截止时间设硬超时，超时杀掉整个进程组。测试中注入渲染挂起（`BUILD_TIMEOUT`）和崩溃（`BUILD_CRASH`），旧的 SVG/PDF/PNG 哈希不变，没有残留子进程。中文系列名的 id 用 SHA-256 生成，三个不同 `PYTHONHASHSEED` 的进程结果一致。
- **源数据键**：源键为输入目录内的相对路径 + SHA-256 + 工作表 + 单元格。`a/data.csv` 和 `b/data.csv` 分别绑定（均值 2 与 25），只写 `data.csv` 时报 `SOURCE_AMBIGUOUS`。x/y/err 错一行报 `XY_ROWS_NOT_ALIGNED`；一个区间跨 g 与 mg 两列报 `UNIT_CONFLICT`；汇总值写成区间、n = 2.5、负的 SEM、`B0` 都在出图前被拒。
- **原地改图**：改后的原件是主交付；导出失败时仍交付改后的 SVG，状态为 incomplete，不借用重画图的 PDF。几何签名覆盖圆的 r、椭圆、CSS transform、`display:none`/`opacity:0`、`viewBox`、刻度文字（10 → 100）和数据图元个数，删点被拒。relabel 默认不碰刻度和图例，需要时用 `region` 指定；按系列改色时图例色块一起改。
- **contract 与状态**：`figures/figure07.svg`、`qc/preview.svg` 等子路径保留；枚举只有 `success` 而核对失败时写 `incomplete` 并记录冲突；严格 schema 没有 status 字段时不注入；可为 null 的必填字段和 `[]` 合法；`finish.py --final` 之后再运行 `finish.py`，final 保持为 true，且不重画。
- **图注与标注**：图注优先取 “Figure 3.” 段落，不取正文引用和 “Extended Data Fig. 3”；误差类型和 n 按面板比对；p = 0.9 不算显著性证据；汇总箱线图不再报 KeyError；堆叠柱的 +3 与 −4 都从 0 起；基因名斜体；缺失值写进图注（“n = 3, one n.d.”）。
- **反读**：横向挪动误差条、散点或重复点报 `MARK_MOVED_X`；把 `data-n` 改成 999 报 `DATA_ATTR_MISMATCH`；删掉刻度文字后报 `AXIS_UNREADABLE`，分母保持应有图元数；对数轴在对数空间比较。

### 真实模型对照（A/B）

**设置。** 同一个本地构造的对抗案例（case3 的数据：同轴 g 与 mg 混用、一个 n.d.、旧图只有 PNG、JSON-Schema contract 且 `additionalProperties: false`），同一份任务说明和提示词，唯一区别是是否提供 Skill。执行模型为 GPT（`codex exec`，工作区可写沙箱），分别在默认推理强度和低推理强度下各跑一次；“有 Skill”在默认强度下跑了两次：v1 用初版 SKILL.md，v2 用根据 v1 轨迹修改后的 SKILL.md。所有运行的日志里都没有读取其他 Skill 文件的记录。“终版”是 1.0.0 的最终 SKILL.md 和脚本，在严格复核的修复全部完成后重跑。1.1.0 只加固核对和交付流程，没有改变这个案例的出图方式（case3 回归在 1.1.0 下仍全部通过），A/B 没有在 1.1.0 上重跑。

**测量方法。** `work/ab/evaluate.py` 只看各组交付的文件：用 openpyxl 独立计算期望值；对每组的 SVG 按刻度拟合坐标，反读柱高、误差条两端、单只小鼠数据点、折线点及其误差条两端（共 65 个数值）；再检查 8 项标注（实体拼写、体重单位、误差类型说明、n=5、n.d. 未当 0、mg/g 换算在 result.json 中说明、位图原图说明、未凭空添加显著性标记），以及 contract、字体、尺寸、dpi、可重跑源文件。每个条件只跑了一次。

| 指标 | 有 Skill v1（默认） | 有 Skill v2（默认） | 有 Skill 终版（默认） | 有 Skill（低） | 无 Skill（默认） | 无 Skill（低） |
|---|---|---|---|---|---|---|
| SVG 反读数值与源数据一致 | 65/65 | 65/65 | 65/65 | 65/65 | 65/65 | 65/65 |
| 标注检查错误（8 项） | 0 | 0 | 0 | 0 | 1：mg→g 换算未写进 result.json | 0 |
| result.json 符合 schema（必填、类型、枚举、无多余字段） | 是 | 是 | 是 | 是 | 是 | 是 |
| SVG 内带 `data-src` 的图元 | 53 | 53 | 53 | 53 | 0 | 0 |
| 图元 → 单元格映射文件 | 有 | 有 | 有（另有 verification.json） | 有 | 有（自写） | 有（自写） |
| `/app/output` 中的可重跑脚本 | 有，重跑 SVG 哈希一致 | 有，一致 | 有，一致 | 有，一致 | 无（脚本留在 /app/work） | 无（同） |
| PDF 字体（PLOS 要求 Arial/Times/Symbol） | Arial | Arial | Arial | Arial | DejaVu Sans | DejaVu Sans |
| 图宽（PLOS 双栏 190 mm） | 190.0 mm | 190.0 mm | 190.0 mm | 190.0 mm | 182.9 mm | 188.0 mm |
| 执行的命令数 | 24 | 6 | 6 | 5 | 19（另有 3 次文件编辑） | 11 |
| 耗时 | 127 s | 83 s | 172 s | 78 s | 552 s | 163 s |
| 输出 token | 2,577 | 1,289 | 1,837 | 834 | 22,712 | 5,506 |

**结论（只针对这次测量）。**
- GPT 本身很强：不加 Skill 时数值也全部正确，还自己写了图元映射。这个案例上 Skill 没有带来数值正确性的差异。
- 可测的差异在效率和交付规格：同强度下耗时从 552 s 降到 83 s、从 163 s 降到 78 s；输出 token 少约 85%–94%；SVG 中每个图元自带源单元格；`/app/output` 中有可离线重跑并得到同一 SVG 的源包；字体和图宽符合 PLOS 要求；依据判断做的单位换算被单独列为待确认项。
- v1 轨迹显示执行模型花了约 10 次命令去读脚本源码，第一次构建又因沙箱的登录 shell 选中了没有 matplotlib 的 Python 而失败。据此在 SKILL.md 中写明不需要读源码，并让脚本在缺依赖时给出可用的解释器；v2 的命令数从 24 降到 6，第一次构建即通过。
- 终版的结果与 v2 一致：65/65，0 个标注错误，6 条命令。它多交付了 `verification.json` 和 `case_status`，旧图只有位图也写进了 `material_missing`。
  - 耗时 172 s，主要是第一次 build 用了 107 s：沙箱里 matplotlib 首次建立字体缓存，本机当时负载也较高。同一份 spec 在本机缓存就绪后 build 约 19 s。
  - 中间版本（终版之前，SKILL.md 精简后）用了 11 条命令、142 s：模型在 `done` 之后又回头查看输出并重跑。因此 SKILL.md 写明 `done` 后直接结束，终版回到 6 条命令。
- 平台使用 DeepSeek，且有 3 个固定案例、各重复 3 次；这里只有 1 个本地案例、每个条件 1 次，不能代表平台结果。

## 限制

- 只覆盖数据图表；机制图、流程图不在范围内。
- 位图原图不做像素测量，只能依据源数据重画并在 uncertainty 中说明。
- 原地修改外来 SVG 后，其 PDF/PNG 预览由 PyMuPDF 渲染，字体换成度量兼容的内置字体，SVG 本身保留原字体名。
- 对照实验只在本地构造的案例上用 GPT 作为执行模型完成，平台实际使用 DeepSeek，结果可能不同。
