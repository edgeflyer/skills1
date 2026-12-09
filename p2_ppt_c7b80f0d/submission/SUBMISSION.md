# 作品说明：paper-to-academic-ppt（论文转学术 PPT）

## 好任务

学术汇报不是把论文摘要和正文段落切块贴进幻灯片，而是一次**跨模态结构重写**：需要从连续叙述的论文中提炼「问题 → 方法 → 证据/结果 → 局限 → 结论」主线，将每一页收敛为一个可讲的主张，把每条数字、图表、结论严密挂回论文原文与图表出处，并在目标会议或机构给定的真实母版模板内排得下、不变形、可编辑、且讲稿不复述页面文字。

通用 Agent 直接写脚本生成 PPT 时，最常见的失分点并非“生成不出文件”，而是：
1. **主线退化与幻觉引用**：按段落顺序搬运，引用不存在的图号/表号或改写数值单位；
2. **假继承母版与版面失控**：直接新建文本框覆盖母版占位符与配色，或依赖母版 `normAutofit` 把字号缩到不可读；
3. **讲稿无效与跨机字体崩坏**：备注照抄页面要点、缺失 CJK 字体或度量字体映射导致导出 PDF 乱码或方块；
4. **评测预算浪费**：模型通读整篇 PDF、反复查 PNG 或陷入无效重试，导致超时或未落盘。

## 好作品

本作品以「**机械活全交给确定性脚本、LLM 只做高价值学术判断**」为核心原则，围绕三个低耦合命令构建极简工作流：

1. `scripts/prepare.py`（准备与证据打包）：
   - 探测环境（含可选 `environment/resources.yaml`、系统字体与可选 OCR），通过统一契约序列化器立即在 `/app/output/result.json` 写入诚实 `incomplete` 骨架；
   - `fitz` 双栏阅读顺序提取（失败回退 `pdftotext`），保护缩写与小数点后逐句编号 `pX-sYY` 写入 `spans.jsonl` 与 `pages/page_XX.txt`；扫描低文本页支持限时 OCR 或诚实标 `partial`，加密 PDF 先试空密码失败返回 `PDF_ENCRYPTED` 与 `blocked`；
   - 智能定位中英文图注/表注，结合图像块、矢量绘图、正文与相邻图表边界屏障（并保留坐标轴标签）分高/中/低置信度直接用 `fitz` 裁剪至 `figs/`（零 `Pillow` 依赖），并提取结构化表格至 `tables.json`；
   - 沿 `slide → layout → master → theme` 解析 `.pptx`/`.potx` 模板（兼容 UTF-8/UTF-16 `[Content_Types].xml`）及可选 `starting_deck`，读取 `resources/outline.template.json` 生成建议 `slide_slots`，并按「相关工作 → 背景 → 方法细节 → 讨论」优先级硬性裁剪产出合计 ≤35 KB 的 `brief.json` + `evidence_pack.json`。
2. `scripts/build.py`（前置校验与母版构建）：
   - 合并 `storyline.json`（强制 `slide_no` 唯一且连续 `1..N`）+ `part1.json` + `part2.json`（同号覆盖，未填详页标 `PLAN_PENDING`），前置校验 schema、页数约束、`span_id`、图文件存在性与版式存在性；
   - 优先使用 `python-pptx`，若运行时未预装则自动平滑降级到**纯 Python 标准库（`zipfile` + `xml.etree.ElementTree`）OOXML 后端**，且全程零 `Pillow` 依赖；
   - 清除模板示例页（含 OPC 可达性清理孤立部件与示例媒体），按真实占位符 `idx` 填充内容并保持母版位置与主题色继承，在幻灯片级 `<a:bodyPr>` 按 ECMA-376 顺序显式写入 `<a:noAutofit/>` 覆盖母版 `normAutofit`，执行字号下限（标题 20pt / 正文 12pt / 脚注 10pt）、缺失西文字体度量替换与显式 CJK `<a:ea>` 字体设置、等比插图与四字段讲稿写入（备答附证据简答）；起始 deck 模式在双后端均真正原地保留既有非占位符形状并按实际保存后的 PPTX 生成 `before_after_diff.json`；
   - 输出 `/app/output/evidence_map.json` 时将全部 `span_id`（含 `backup_qa`）展开为 `{span_id, source_page, quote}`，严格区分 `source_page` 与 `slide_index`，并清理旧渲染残留生成新 `build_id`。
3. `scripts/finish.py`（真实渲染与 7 项结构化核验）：
   - 使用隔离配置目录调用 `soffice` 导 PDF 与 `pdftoppm` 按 150 dpi 导 `previews/slide_XX.png`（超时受剩余总预算约束）；支持 `--no-render`（阶段初检，永不误报 `complete`）与 `--final`（任意阶段及 `elapsed > 600s` 兜底落盘）；
   - 执行 7 项检查写入 `verification.json`：契约必填项与 PPTX 完整性、内容页证据覆盖、严格符号与单位感知的两层数字核对（拒绝 `98 ms` 匹配 `98 s`、`98%` 匹配 `98 ms`、`5` 匹配 `-5` 及错误比值量纲，支持 5 类派生复算与表格单元查值）、图表编号与实际插图落地一致性、渲染核验（页数/空白页/`pdftotext` 标题与正文/`fitz` 实测标题+正文+脚注字号与越界/`pdffonts` 嵌入状态）、讲稿重合度（中 4-gram / 英 3-gram ≤0.35）、主线 5 角色与双语语速估算；
   - 仅当无 `hard_fail`、无 `PLAN_PENDING`、无阻断 `OVERFLOW` 且本轮真实渲染通过时才判 `complete`；统一契约序列化器绝不将非完成状态误映射为 `complete`，契约禁额外字段时诊断详情写入 `audit.json`。

## 好效果（仅基于本地实测事实）

本机在隔离目录 `work/test_cases/` 上构造并全量跑通 5 组端到端、纯标准库兜底与 Codex 对抗回归用例（全流程真跑 `prepare → build → finish` + LibreOffice/pdftoppm 150 dpi 渲染 + 抽看渲染 PNG）：

| 本地测试套件 | 覆盖场景 | 实测结果 |
|---|---|---|
| Case A（标准英文论文） | 4 页双栏 PDF + 2 图 1 表 + 含 `normAutofit` 与示例页的 `.pptx` 模板 + 严格 8 页；走通 `part1 --no-render → part2 → finish` | **PASS**；`brief+evidence_pack` = 7,444 B，`result.json` = 4,698 B，8 张 150 dpi PNG 无越界，示例页残留 = 0，`<a:noAutofit/>` 全覆盖，端到端耗时 17 s |
| Case B（中英混排 + `.potx`） | 中文论文 PDF + `.potx` 模板 + 故意触发标题 `OVERFLOW`、表格/派生数字复算（`pct_change` / `ratio`）与讲稿高重合校验 | **PASS**；准确检出第 2 页 `OVERFLOW`（`next=repair`）与第 5 页讲稿重合告警，修复重跑后 `complete/done`，中文渲染无方块乱码，端到端耗时 22 s |
| Case C（对抗边界与母版联动） | 密码加密 PDF、无文本层扫描页、起始 deck 原地修改 diff、`forbid_extra_fields` 契约、`--final` 提前兜底 + **母版联动验证** | **PASS**；加密 PDF 返回 `PDF_ENCRYPTED` + `blocked`，扫描页诚实标 `partial`，生成 `before_after_diff.json` 与 `audit.json`；**仅改副本母版版式标题 Y 坐标（+0.8 in）与主题 `dk1` 色（`#000000 → #b91c1c`）且不改 `slide*.xml`，重新渲染实测标题 Y 同步下移 `57.6 pt`（`42.8 → 100.4 pt`）且字体颜色同步变为 `#b91c1c`** |
| Case D（纯标准库 OOXML 兜底） | 在完全无 `python-pptx` 且无 `Pillow` 的系统 Python 环境下完整跑通 Case A | **PASS**；自动切换 `stdlib_ooxml` 后端，产出合法 8 页 `.pptx`（含 8 份备注与 3 张插图），LibreOffice 正常渲染且母版联动测试同样精确命中 `57.6 pt` 与 `#b91c1c` |
| Case E（Codex 审查回归套件） | 覆盖 Codex 审查发现的全部 P0/P1 反例：单位/符号错配（`98 ms` vs `98 s`、`5` vs `-5`、`ratio(5,10)` 拒 `0.5%` 与 3 输入）、`--no-render` 禁报 `complete`、非完成状态禁映射为 `complete`、stdlib 原地编辑保留独立形状、稀疏 `slide_no` 拒绝、100 图压力下硬限 ≤35 KB | **PASS**；所有反例均被精准拦截或保持原样，100 图压力包压缩至 31,749 B（≤35 KB） |

> 说明：以上数据均为本机离线实测结果，不代表平台隐藏案例评测分数；与不加载 Skill 的基础 Agent 对照增益以平台 3 个固定隐藏案例的统一评测结果为准。
