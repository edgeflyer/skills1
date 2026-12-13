# 提交说明 — 生物机制与通路图绘制 Skill (`challenge-83d4f050`)

## 一、好任务：直击科研机制图“画得像却不对、不可复核、不可编辑”的痛点

生物机制图与信号通路图不是装饰插图，而是可逐条质疑的机制陈述。基础 Agent 直接绘图常见五类硬伤：实体命名混用（基因/蛋白不分、物种大小写错误）、相互作用语义失真（激活/抑制/结合/磷酸化/推测关系混画）、亚细胞区室错位且节点重叠穿线、只交付不可编辑位图或虚构数据/单位、以及修改第三方 SVG 时破坏原有拓扑结构。

本 Skill（`source-bound-pathway`）将 **“科学判断”与“确定性矢量绘制/核验”解耦**：由调用 Agent 从真实论文与表格做出实体、关系、区室与数据绑定决策并产出结构化 `pathway_spec.json`，由纯 Python 标准库 CLI 管线完成零重叠区室布局、避障边路由、SBGN 语义图元渲染、矢量 PDF + 300 DPI PNG 导出、SVG 回读与几何/字体/数据一致性核验，以及任意 `output_contract` 形态的 `result.json` 装配。

## 二、好作品：核心架构与关键能力

提交包共 14 个纯 UTF-8 文本文件（无二进制、无隐藏文件、无外部 Python 绘图依赖），核心入口为三条 CLI：

1. `scripts/prepare.py`：先向 `/app/output/result.json` 写入诚实的 `incomplete` 骨架，再自动盘点 `/input` 的 PDF、CSV/TSV/XLSX/JSON 表格与已有 SVG，构建句子级 `span` 索引（`spans/catalog.jsonl`）与单元格坐标（`S1!B2`），探测字体与导出器并规范化 `output_contract`。
2. `scripts/build.py` + `scripts/pathway_svg.py`：预检 -> 可强杀子进程（硬超时隔离）暂存渲染 -> 导出矢量 PDF（紧凑裁切 `@page`）与 ≥300 DPI PNG -> 独立 XML 回读校验 -> 双向溯源表（`element_map.json/.csv`、`source_to_elements.json`）-> 独立复跑哈希一致证明（`source/make_figure.py`）-> 原子发布 `/app/output/`。失败、超时或篡改绝不破坏已有合格产物，并持久化 `last_failed_report.json`。
3. `scripts/finish.py [--final]`：秒级重写 `result.json` 与 `verification.json`（不重新渲染）；无 `state.json` 时自动回读 `/input/case.json` 恢复真实 `case_id` 与契约字段，并优先上报持久化失败原因。

**关键工程与科研特性：**
- **零重叠多区室布局与避障路由**：按全角/半角真实字符宽度动态计算节点尺寸，多行均衡排布保证 0 节点重叠（实测 18 节点中英混排密图 0 重叠）；区分质膜双层轮廓、细胞核双层虚线核膜、细胞器轮廓及 PTM 独立偏移徽标；反馈环与跨层边走正交圆角通道，杜绝连线穿模，双向边平行偏移，自环绘平滑弧线；箭头/T-bar/徽标/边标签位于 `<g id="nodes">` 之上最顶层（纯 SVG 1.1 白色底衬，避免 PDF 导出字迹丢失）。
- **图例与量化子图全保真**：统一 `certainty="putative"` 的 `effective_edge_type`，确保图面、图例与 `element_map` 一致；图例按实际标签自适应宽高不截断，颜色编码采用 `<linearGradient>` 连续色条与刻度；柱/点/折线/热图保留完整浮点精度（实测 `0.003/0.004` 小数柱图与 `1e3` 科学计数法准确解析），缺失单元格显式跳过并记录（严禁静默填 `0.0`），补齐 Y 轴刻度、0 基线与精确数值标签，并明确约束禁止凭空编造 CSV 中不存在的单位。
- **CJK 字体安全与零豆腐块校验**：过滤 `.` 开头的私有系统字体，按 `Noto Sans CJK SC > Noto Sans SC > PingFang SC > Heiti SC > WenQuanYi Micro Hei > Source Han Sans SC > Microsoft YaHei > Hiragino Sans GB` 输出安全回退链；导出后结合 `pdffonts` 与 `pdftotext` 实测校验中文 PDF 确实使用 CJK 字体且无乱码/豆腐块。
- **第三方无 ID SVG 原地编辑与拓扑守卫**：支持 `<tspan>` 拆字匹配与改写、行内 `style="fill:...;stroke:..."` CSS 改色、非结构性标签 `delete`；采用内容/结构多重集签名，精准拦截 `<g transform>` 篡改、`marker-end` 删除与未授权结构修改（`EDIT_TOPOLOGY_CHANGED`），发布后统一回填并校验 `/app/output/` 真实路径；`rebuild` 模式同步发布 `edit/before_after_diff.json`。
- **完整契约适配与诚实降级**：支持 list / dict / 严格 JSON Schema（含 `pattern`、`oneOf`、`additionalProperties:false`、`status_key`、dict 型 enum），真实落盘契约指定的相对子路径（如 `figures/requested.pdf`）；`map_status` 既不把失败伪装为成功，也不把成功误映射到失败枚举；`verification.json` 明确区分“引用解析”与“文本命中”。

## 三、好效果：本机实测与盲测验证结果

所有测试均在隔离的 `work/` 目录下对 `submission/` 真实脚本端到端执行：

| 验证项 | 覆盖范围 | 实测结果 |
|---|---|---|
| 经典回归套件 (`work/tests/run_tests.py`) | 5 组端到端用例（经典通路+图表+复跑一致性、原地编辑+4 类篡改拦截、中文+坏 PDF+伪造引用+物种改名、4 种契约形态、子进程卡死/崩溃保护与 `--final`） | **88 / 88 PASS**（0 fail，耗时 51.0s） |
| 专项对抗套件 (`work/tests/run_adversarial.py`) | 18 节点中英混排密图（含自环/双向边/非连续 `organelle-nucleus-organelle`）、`0.003/0.004` 小数与 `1e3`/缺测/折线缺中/热图/纯 `putative`/连续 RGB 插值、第三方无 ID SVG（无 tag 文本选择器/`<tspan>`/行内 CSS/`delete`/`<g transform>` 与 `marker-end` 拦截/`rebuild` diff）、相对子路径+`pattern`/`oneOf`/可选字段/冷跑 `--final` | **45 / 45 PASS**（0 fail） |
| 离线最小示例 (`submission/examples/run_demo.py --png`) | 10 节点 10 边完整示例离线渲染、回读与 300 DPI PNG/PDF 导出 | **PASS**（0 几何告警，0 轮廓化字形） |
| 真盲测 (`work/blind_v2/`, Codex `gpt-6.2-sol`) | 仅读 `SKILL.md` 与 `resources/pathway_checklist.md`（禁止读取 `scripts/*.py`），在干净目录独立完成 IL-6/JAK1/STAT3 + SOCS3 负反馈 + 表达柱状图 | **5 次 shell 调用（6 条命令）一次性 `complete`**（0 hard fail、0 soft warning、11/11 节点与 11/11 边全绑定且文本 100% 命中、9/9 核验全绿、未虚构单位，单次构建 3.2s） |
| 逐张 PNG 视觉实看验收 | 对 `il6_jak_stat3.png`、`dense18_pathway.png`、`cjk_pathway.png`、`tp_edited.png` 及盲测 `il6_jak_stat3_figure03.png` 逐张看图检查 | 标题居中完整、0 节点重叠、0 连线穿模、T-bar 与图例准确无截断、中文零 `□□□`/`☒`、子图刻度与数值清晰 |
