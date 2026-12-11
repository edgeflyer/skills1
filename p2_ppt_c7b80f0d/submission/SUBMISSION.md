# 作品说明：paper-to-academic-ppt v3.0（论文转学术 PPT）

## 好任务

科研论文是连续的线性叙述，而学术汇报 PPT 是页级离散表达：一页一个清晰主张，主张背后紧扣论文的图、表、数值、单位与成立边界，同时在目标会议/机构的真实母版模板里排得下、不变形、可编辑、且附带不复述页面的讲稿。

通用 Agent 直接写脚本生成 PPT 时，最常见的失分点集中在四类根因：
1. **科学偏移与证据断裂**：把基线结果与本文结果写反、把相对保留率（如 `98.2%`）写成绝对精度、把单点快照夸大为跨长度趋势、派生换算忽视物理量纲（如 `20 ms / 10 s = 2×`）、或仅在计划 JSON 层做形式校验而不回读最终 PPTX；
2. **视觉粗糙或假继承母版**：封面把听众约束当副标题、宽图缩成极小色块悬在留白里、数据结果页只有纯黑平铺文字或模糊截图；反之若手工硬编码 RGB 卡片则彻底破坏模板母版与主题色联动，甚至在暗色/4:3/多母版模板下出现 `cy="0"` 塌陷与低对比度不可读；
3. **自杀门控与运行摩擦**：4 页短汇报因角色硬校验自相矛盾、微小格式差异即整轮崩溃、`--final` 兜底重跑 180 秒渲染、缺 `pdftoppm` 时连已导出的 PDF 也不登记；
4. **起始 deck 编辑与复杂契约失真**：删页后 `notesSlide` 编号冲突、插图误删角标 logo、未改页全标为 `modified_in_place`、契约子目录路径被扁平化或对未知数值字段盲填 `0`。

## 好作品

v3.0 以「**科学主张与量纲强核验 + 模板感知顶会级视觉 100% 主题联动 + 确定性双后端零摩擦**」为核心，围绕三个低耦合命令构建端到端工作流：

1. `scripts/prepare.py`（多源发现与精准抽取）：
   - 统一生成多源相对路径清单 `sources_manifest`（主论文 PDF/MD/TXT/TEX/DOCX + 补充 PDF/CSV/JSON/TXT），区分同名子目录文件，绝不把补充 PDF 误判为主论文，主 PDF 加密/不可读时仍保留其他可读材料降级为 `partial`；
   - 自动从首页标题下方（Abstract 之前）提取真实作者、机构与年份写入 `paper.byline`；支持 `"no more than 4 slides"` / `"120 seconds"` 等中英文约束与 ≤4 页 `covers[]` 合并槽位；
   - 过滤正文 `"Figure 2 shows ..."` 假图注，单/双栏自适应 1-to-1 图注匹配、最近表注表格匹配、无框线/多层表头合并、表头单位（如 `Acc (%)`）与脚注提取；多子图显式标注 `full_figure_with_panel_focus`；证据包按重要性裁剪，避免尾段核心结果图表被直接截掉；
   - 显式区分 `create_from_template`、`edit_starting_deck`、`adapt_to_template` 三种模式；完整解析全部 `slideMaster`、各自 `theme`、`clrMap/clrMapOvr`、亮/暗画布与 4:3/16:9 比例，ECMA-376 省略 `idx` 默认 `0`。
2. `scripts/build.py`（顶会级主题联动排版与稳定 ID 编辑）：
   - 支持分片计划与单文件 `deck_plan.json`，先做无歧义自动规范化再批量返回全部真实错误；
   - **全部视觉组件 100% 使用模板 `schemeClr` + `lumMod/lumOff` 继承主题色（0 硬编码死色），亮/暗底与 4:3 自动高对比度适配**：
     - 封面页：低调听众/时长 eyebrow + 真实论文标题 + 首页提取作者/机构/年份署名 + 主题色亮点条；
     - 方法页：宽图（纵横比 ≥1.8）自动上下分栏（上方宽图居中占足宽 + 下方主题色机制卡片），方/竖图左右分栏居中；
     - 结果页：顶层 `"table"` 生成原生可编辑 `<a:tbl>`（主题 `accent1` 表头、斑马纹、`Ours` 行加粗高亮、自适应列宽，Python 与纯标准库双后端均支持）+ 2–3 张主题色 KPI 指标卡片；
     - 要点与结论页：自动识别冒号前引导短语加粗分层 + 可选 `"takeaway"` 结论条；标题支持两行清晰排布，绝不自动截断成 `...`，超两行才报 `TITLE_TOO_LONG` 交语义重写；改占位符前显式落盘全部四维坐标，杜绝 `cy="0"` 塌陷；保护模板原有会议页脚；
   - 起始 deck 模式按稳定 `slide_id` 精确执行 `keep / modify / delete / add`，保留未改页、角标 logo 与原备注，双后端均按实盘保存前后 XML 生成精确 `before_after_diff.json`（准确区分 `unchanged / modified_in_place / added / deleted`）。
3. `scripts/finish.py`（实盘回读 7 项核验与契约严格序列化）：
   - 独立追踪 `pdf_rendered` 与 `png_rendered`（缺 `pdftoppm` 时仍导出并登记 PDF）；`--final` 零重渲染秒级落盘；
   - 直接从最终保存的 `.pptx` 实盘回读标题、正文、原生表格单元、KPI 卡片、结论条与讲稿，执行 7 项核验：含物理量纲换算派生复算（放行 `20 ms == 0.02 s` 与 `10 pp`，拦截 `20 ms / 10 s = 2×` 与 `20 ms - 10 s = 10 GB`）、`this_work` vs `baseline_prior_work` 归属核验、`relative_retention` 误写绝对精度核验、封堵省略 `numbers[]` 绕过硬校验漏洞、渲染 PDF 完整度/越界/图文重叠/暗底对比度核验、讲稿 n-gram 重合度（≤0.35）与上下限时长（55%–115%）核验；
   - 契约序列化器保留相对子路径（如 `exports/talk.pptx`、`reports/review.pdf`），真实校验 JSON Schema `type / enum / const / additionalProperties`，允许合法空数组与显式 `null`，不为未知字段瞎填 `0`，保护系统字段不被 `result_extra.json` 覆盖。

## 好效果（仅基于本地实测事实）

### 1. 同输入 A/B 视觉与客观质量对比（`entropykv_paper.pdf` + `conference_template.pptx`，8 页 / 10 分钟）

| 对比维度 | 不加载 Skill（基础 Agent） | 本 Skill v1/v2 基线 | 本 Skill **v3.0**（本次升级） |
|---|---|---|---|
| 端到端确定性流水线耗时 | ~343 s（40 次调用、看图返工 3 轮） | 83 s（14 次调用） | **18.9 s（全自动构建 + 150 dpi 渲染 + 7 项实盘回读核验）** |
| 封面署名与信息层级 | 有作者与亮点条，但手工硬编码颜色 | 缺失作者（误把听众放副标题）、无亮点条 | **自动提取真实作者/机构/年份 + 主题色 eyebrow 与亮点条** |
| 方法页宽图与结果页呈现 | 手工卡片表，缺少原论文裁剪图 | 宽图缩成 0.97 英寸小图、结果页纯黑文字无表 | **宽图上下分栏+3 机制卡；结果页原生 `<a:tbl>` + 2 KPI 卡片 + 结论条** |
| 母版与主题三重真联动（仅改模板不改 `slide*.xml`） | **FAIL**（标题 Y 固定、硬编码色不联动） | 仅标题 Y 与 `dk1` 联动 | **PASS 三重联动**：标题 Y 精确下移 **`+57.6 pt`**、`dk1` 同步 **`#b91c1c`**、表头/KPI/结论条 `accent1` 同步 **`#0f766e`** |
| 实盘科学核验与讲稿质量 | 无结构化证据/核验报告；最大重合 0.228 | 仅查计划 JSON；2 分钟短备注仍放行 | **`0 hard_fail`，最大重合 `0.1154`（≤0.35），实盘讲稿 `381.8 s`（10 min 达标）** |

### 2. 本地 7 组全量回归与对抗套件实测（`work/run_tests.py` + `work/test_codex_probes.py`）

| 回归套件 | 覆盖场景 | 本地实测结果 |
|---|---|---|
| Suite 1（16:9 英文全链路 + 三重联动） | 首页作者提取、宽图上下分栏、原生结果表 + KPI + 结论条 + 母版/主题三重联动 | **PASS**（`dy=+57.6 pt`、`dk1=#b91c1c`、`accent1` 真联动、`speech=381.8 s`） |
| Suite 2（4:3 窄画布 + 暗底 + 多母版 + 非标准 `idx`） | 2 套母版（亮/暗 `#0F172A`）、省略 `idx=0` 与 `idx=15/22`、保留会议页脚 | **PASS**（0 处 `cy="0"`、0 处 `LOW_CONTRAST`、会议页脚完整保留、4 张暗底 PNG 清晰） |
| Suite 3（中英 `.potx` + 5 类科学反例 + 合法换算） | 归属写反、`20 ms / 10 s = 2×`、`20 ms - 10 s = 10 GB`、相对保留率误写、无据指标、超两行标题不截断 `...`；合法 `20 ms == 0.02 s` 与 `10 pp` | **PASS**（5 类反例 100% 精准拦截，合法换算与中英无框线表原生渲染全部通过） |
| Suite 4（4 页短汇报 + 宽容批量校验 + 缺 `pdftoppm` + `--final`） | `"no more than 4 slides"` / `"120 seconds"`、`covers[]`、`figure:" F1 "`、批量报错、无 `pdftoppm` 仍登记 PDF、零子进程 `--final` | **PASS**（`--final=0.51 s` 零重渲染/零子进程，缺 `pdftoppm` 正常登记 PDF，4 页无自相矛盾） |
| Suite 5（起始 deck 稳定 ID 编辑双后端） | `keep` 未改页、删中间页、`modify` 清理旧占位符并保留角标 logo、`add` 原生表页（`python-pptx` 与 `stdlib_ooxml` 双后端） | **PASS**（双后端均精确输出 `1 unchanged / 1 modified / 1 added / 1 deleted`，0 残留旧文本、0 `notesSlide` 冲突） |
| Suite 6（复杂契约子路径 + 同名多源 + 加密降级） | `exports/talk.pptx`、`reports/review.pdf`、JSON Schema `enum/const/null/[]`/嵌套递归校验、保护系统键、`dir_a/notes.txt` vs `dir_b/notes.txt`、加密 PDF 独立/混合降级 | **PASS**（全部契约、同名多源与加密降级均通过） |
| Suite 7（纯标准库 `PPT_FORCE_STDLIB=1` 全链路） | 无 `python-pptx`、无 `Pillow` 下跑通 Suite 1 完整流程（含原生 `<a:tbl>`、`notesMaster` 规范兼容与母版三重联动） | **PASS**（`dy=+57.6 pt`、`dk1=#b91c1c`、`accent1` 真联动、`python-pptx` 可无错读取 `notes_master`） |
| 对抗探针 + 本地 Codex 只读复审（4 轮收口） | 无标签 `BM25` 归属反转、换表头原生表交换行、双栏图/表近距隔离、位置编辑+显式删除、描述推断系统字段保护、空封闭 Schema、暗底缺占位符兜底、HTTPS 超链接与实盘空备注检测 | **PASS**（全部对抗探针 100% 通过，本地 Codex CLI 终审 **Verdict: PASS，0 P0 缺陷**） |

> 说明：以上指标均为本机离线测试套件实测结果，不代表平台 3 个固定隐藏案例的正式评测分数。
