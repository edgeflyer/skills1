# 作品说明：paper-to-academic-ppt（论文转学术 PPT）

## 好任务

学术汇报不是把论文摘要和正文段落切块贴进幻灯片，而是一次**跨模态结构重写**：需要从连续叙述的论文中提炼「问题 → 方法 → 证据/结果 → 局限 → 结论」主线，将每一页收敛为一个可讲的主张，把每条数字、图表、结论严密挂回论文原文与图表出处，并在目标会议或机构给定的真实母版模板内排得下、不变形、可编辑、且讲稿不复述页面文字。

通用 Agent 直接写脚本生成 PPT 时，最常见的失分点并非“生成不出文件”，而是：
1. **主线退化与幻觉引用**：按段落顺序搬运，引用不存在的图号/表号或改写数值单位；
2. **假继承母版与版面失控**：新建大量手工文本框覆盖母版占位符与配色，或依赖母版 `normAutofit` 把字号缩到不可读；
3. **讲稿无效与跨机字体崩坏**：备注照抄页面要点、缺失 CJK 字体或度量字体映射导致导出 PDF 乱码或方块；
4. **评测预算浪费**：模型通读整篇 PDF、反复看 PNG 返工，导致请求数与耗时剧增。

## 好作品

本作品以「**机械活全交给确定性脚本、模型只做高价值学术判断**」为核心原则，围绕三个低耦合命令构建极简工作流：

1. `scripts/prepare.py`（准备与证据打包）：
   - 探测环境（含可选 `environment/resources.yaml`、系统字体与可选 OCR），支持 JSON Schema、普通字典（保留含 `pptx_filename` 在内的全部契约键）与字符串列表三类 `output_contract` 写法，立即在 `/app/output/result.json` 写入诚实 `incomplete` 骨架；
   - `fitz` 双栏阅读顺序提取（失败回退 `pdftotext`），保护缩写与小数点后逐句编号 `pX-sYY` 写入 `spans.jsonl` 与 `pages/page_XX.txt`；索引 `/input` 全部补充材料，并在 `brief.json` 中完整透传 `task.md`、`case.json` 与起始 deck 全页正文/备注；
   - 智能定位中英文及附表/附图图注（含 `Figure S1` / `Table A1`），自动标注 `visual_kind`（`schematic_or_architecture` / `experimental_chart` / `table`），结合图像块、矢量绘图、正文与相邻图表边界屏障（保留坐标轴标签）直接用 `fitz` 裁剪至 `figs/`（零 `Pillow` 依赖），并提取结构化表格至 `tables.json`；
   - 沿 `slide → layout → master → theme` 解析 `.pptx`/`.potx` 模板（兼容 UTF-8/UTF-16），严格区分模板与起始 deck，读取 `resources/outline.template.json` 生成建议 `slide_slots`，按优先级裁剪产出预算可控的 `brief.json` + `evidence_pack.json`。
2. `scripts/build.py`（前置校验与母版构建）：
   - 合并 `storyline.json`（强制 `slide_no` 唯一且连续 `1..N`）+ `part1.json` + `part2.json`，前置校验 schema、页数约束、`span_id`、图文件存在性与版式存在性（兼容 `Fig. 3`/`Table 2` 规范化）；
   - 优先使用 `python-pptx`，缺失时自动平滑降级到**纯 Python 标准库（`zipfile` + `xml.etree.ElementTree`）OOXML 后端**，且全程零 `Pillow` 依赖；
   - 按 OPC 可达性彻底清除模板示例页与孤立媒体，按真实占位符 `idx` 填充内容（含主动实例化模板母版真实 `FOOTER` 与 `SLIDE_NUMBER` 占位符，仅当版式确实无页脚位时才回退并记 `fallback_reason`）；在幻灯片级 `<a:bodyPr>` 按 ECMA-376 顺序显式写入 `<a:noAutofit/>` 覆盖母版 `normAutofit`；强制清晰视觉层级（内容页标题 ≥26–30pt、正文 ≤18pt 且与标题差 ≥8pt，过长标题触发 `TITLE_TOO_LONG` 精简修复）；等比插图并在图下方展示带 `[Schematic]`/`[Data]` 标注与页码的页内图注条；起始 deck 模式双后端均真正原地保留既有非占位符形状并按实际保存后的 PPTX 生成 `before_after_diff.json`；
   - 输出 `/app/output/evidence_map.json` 时将全部 `span_id`（含 `backup_qa`）展开为 `{span_id, source_page, quote}`，严格区分 `source_page` 与 `slide_index`，并清理旧渲染残留生成新 `build_id`。
3. `scripts/finish.py`（真实渲染与 7 项结构化核验）：
   - 使用隔离配置目录调用 `soffice` 导 PDF（120s 防挂死超时）与 `pdftoppm` 按 150 dpi 导 `previews/slide_XX.png`（60s 超时）；严格按磁盘实际 `glob` 结果生成预览清单（缺页记 `hard_fail` 并点名缺页号）；不人为设 600s 提前截断，支持 `--no-render` 初检与 `--final` 异常兜底；
   - 执行 7 项检查写入 `verification.json`：全契约必填键存在非空（支持 `/app/work/plan/result_extra.json` 扩展自定义契约字段）与 PPTX 完整性、内容页证据覆盖、严格符号与单位感知的两层数字核对（屏蔽 `Table 2`/`Fig. 3` 结构号误命中，拒绝 `98 ms` 匹配 `98 s`、`5` 匹配 `-5` 及错误比值量纲，支持 5 类派生复算与表格单元查值）、图表编号与实际插图落地一致性、渲染核验、讲稿重合度（≤0.35）、主线角色与双语语速估算；
   - 仅当无 `hard_fail`、无 `PLAN_PENDING`、无阻断 `OVERFLOW` 且本轮真实渲染通过时才判 `complete`；统一契约序列化器绝不将非完成状态误映射为 `complete`。

## 好效果（仅基于本地实测事实）

### 1. 本地同输入真实 Agent 对照（加载本 Skill vs 不加载 Skill 的基础 Agent）

在相同输入（Case A：`entropykv_paper.pdf` + 含 `normAutofit` 与示例页的 `conference_template.pptx` + 普通字典 `output_contract` + 8 页 / 10 分钟约束）与相同环境下，分别由独立基础 Agent（不读取本 Skill）与加载本 Skill 的独立 Agent（仅依据 `SKILL.md` 与证据包、不查看 PNG）各完整执行一次，客观自动审计结果如下：

| 对照指标 | 不加载 Skill（基础 Agent） | 加载本 Skill（仅按 `SKILL.md`） | 实测变化 |
|---|---|---|---|
| 工作流工具调用 / 返工轮次 | 40 次调用（67 条 trace 事件），看图返工 3 轮 | **11 轮 / 14 次调用（30 条 trace 事件），0 看图、0 返工** | **调用数 −65%** |
| 端到端耗时 | ~343 s | **83 s** | **提速 4.1×** |
| 母版联动测试（仅改版式标题 Y `+0.8 in` 与主题 `dk1` 色，不改 `slide*.xml`） | **FAIL**（标题 Y 固定在 `43.3 pt` 未联动，假继承） | **PASS**（标题 Y 精确下移 **`+57.6 pt`** `46.7 → 104.3 pt`，颜色同步联动 `#000000 → #b91c1c`） | **真母版继承** |
| 非占位符自建文本框数 | 78 个（手工卡片覆盖模板） | **7 个**（仅缺失页脚占位符时补来源小脚注，标题与正文 100% 走占位符） | **减少 91%** |
| 幻灯片级 `<a:noAutofit/>` | 0 处 | **23 处（全覆盖）** | **杜绝自动缩字崩版** |
| 契约字段与结构化核验产物 | 缺 `verification.json` / `layout_report.json` / `evidence_map.json` | **全部 3 份核验/证据产物齐全，契约字段全量内联展开（`0 hard_fail / 0 soft_warning`）** | **全链路可复核** |
| 讲稿最大 n-gram 重合度 | 0.2281 | **0.2143**（≤0.35） | **稳定低重合** |

### 2. 本地 5 组确定性与对抗测试套件

在隔离目录 `work/test_cases/` 上全量跑通 5 组端到端、纯标准库兜底与对抗回归用例：

| 本地测试套件 | 覆盖场景 | 实测结果 |
|---|---|---|
| Case A（标准英文论文） | 4 页双栏 PDF + 2 图 1 表 + `.pptx` 模板 + 严格 8 页；`part1 --no-render → part2 → finish` | **PASS**；`pack=7,444 B`，`result=4,698 B`，8 张 150 dpi PNG 无越界，示例页残留 0，耗时 27 s |
| Case B（中英混排 + `.potx`） | 中文论文 + `.potx` 模板 + `OVERFLOW` 触发与修复 + 表格/派生复算 + 讲稿高重合告警 | **PASS**；检出第 2 页 `OVERFLOW` 与第 5 页重合告警，修复后 `complete/done`，中文渲染无方块乱码，耗时 33 s |
| Case C（对抗边界与母版联动） | 密码加密 PDF、扫描页、起始 deck 原地 diff、`forbid_extra_fields`（`audit.json`）、`--final` + 母版联动 | **PASS**；加密返回 `PDF_ENCRYPTED`/`blocked`，扫描标 `partial`，母版联动精确命中 `57.6 pt` 与 `#b91c1c` |
| Case D（纯标准库 OOXML 兜底） | 在完全无 `python-pptx` 且无 `Pillow` 的系统 Python 下完整跑通 Case A | **PASS**；自动切换 `stdlib_ooxml`，产出 8 页合法 `.pptx`（8 份备注、3 张插图），母版联动同样命中 `57.6 pt` 与 `#b91c1c` |
| Case E（对抗审查回归套件） | 单位/符号/结构号（`Table 2`）严格隔离；普通字典/字符串列表/不可填契约字段校验；`lab_slides.pptx` + 题面 `edit/adapt` 不误判起始 deck；stdlib 原地编辑保留独立形状；稀疏页号拒绝；100 图硬限 ≤35 KB | **PASS**；全部边界反例精准拦截，100 图压力包压缩至 `31,749 B ≤ 35 KB` |

> 说明：以上数据均为本机离线实测结果，不代表平台隐藏案例评测分数；正式成绩与增益以平台 3 个固定隐藏案例的统一评测结果为准。
