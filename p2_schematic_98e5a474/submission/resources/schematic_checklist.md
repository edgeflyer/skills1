# 示意图核验清单

使用时选择一张输出图，从图上点一个对象，按其 id 在 element_map.json 中找来源，再从 source_to_elements.json 反查。以下六项可独立核对。

| 维度 | 核验动作 | 记录 |
|---|---|---|
| 1. 证据与命名 | 对照段首主图注、正文和分图，不混用补充图。复核物种、大小写、方向、实验条件和限定语。扫描页需人工核查。 | source_file、sha256、span_id、source_page、quote |
| 2. 关系和层级 | 从每个起点端口读到终点。容器包围子项，并列对齐。复核逆向反馈、负反馈与结合。相关性不能出现确定箭头。 | drawing.json 的 groups、nodes、edges、ports |
| 3. 数据和图例 | 回到原表的物理单元格及表头，逐个核对类别、单位和原值。在副本里改一格，检查节点、同类符号、图例和映射。 | cell_range、headers、values、categories |
| 4. 可读性 | 按版面实际宽度查看文字、引线、灰阶和边界。区室边界可以被跨区连线穿越，边不可穿过无关节点。对低于 8 pt、线条交叉、特殊字体作人工复核。 | validation.json 的 min_pt、pdf_min_text_pt、stroke_pt、soft_warning |
| 5. 可编辑性与变更 | 独立选择图层和文字。编辑分支比对父变换、标记定义和几何签名。重建须查明原图无法保留的细节。 | change_records.json、before_after_diff.json、source/original/ |
| 6. 出版与重放 | 对照目标尺寸、分辨率、色彩空间、PDF 字体及打印稿。离线重放核对两份 SVG 的 SHA-256，最后逐键复核契约。 | exports、replay_sha256、run_state.json、result.json |

## 视觉语法

| 语义 | 图形 | 解释 |
|---|---|---|
| contain / parallel | 外框嵌套 / 同轴排列 | 不增加方向 |
| flow / upstream_downstream | 实心单箭头 | 流向或先后 |
| activate / inhibit | 附加折线的箭头 / 平头 T 杠 | 正调控 / 负调控 |
| causal / feedback | 菱形加箭头 / 空心环加返回箭头 | 因果 / 反馈。如果有明确负反馈，使用回指的 inhibit |
| bind / complex | 双箭头 / 双方块 | 结合 / 复合 |
| putative / unknown | 虚线问号加空心箭头 / 虚线问号加双空心圆 | 推测方向 / 无确定方向 |

配色与预设见 [schematic_styles.json](schematic_styles.json)。默认八种色与符号按首次出现顺序绑定，超过八类时会循环，宜分图处理。印刷前仍须按具体期刊要求复核。
