# 可编辑科研关系示意图 · 1.0.0

从原文、原始表格或既有图稿出发，交付一套可编辑、可定位、可离线重绘的科研图。适用于机制链、带区室的结构图、科研流程和已有 SVG 的标签、配色或字体修订。由执行模型判断证据和组织内容，脚本执行确定性的排版、导出与核查。

[Agent 入口](SKILL.md) · [本地验证与边界](SUBMISSION.md) · [六维清单](resources/schematic_checklist.md) · [样式数据](resources/schematic_styles.json)

## 环境

Python 3.9+。SVG、CSV/TSV、JSON、XLSX 读取和离线 SVG 重绘使用标准库。实际导出需要可用的 SVG 转 PDF 后端以及 PDF 读取和栅格化工具。示例验证环境为 Python 3.12.7、CairoSVG 2.9.1、PyMuPDF 1.25.5、jsonschema 4.26.0。开发机可在外部虚拟环境执行以下安装命令。

```sh
python3 -m pip install CairoSVG==2.9.1 PyMuPDF==1.25.5 jsonschema==4.26.0
```

CairoSVG 需要系统 Cairo。Debian/Ubuntu 可用系统包 libcairo2、librsvg2-bin、poppler-utils、fontconfig、fonts-liberation、fonts-noto-cjk。macOS 可安装 Cairo 与 Fontconfig 并使用系统中文字体。用 `fc-list :lang=zh family` 确认实际字体。缺字时优先选含所需字形的已安装字体，在规格内写 font。使用者负责遵守各软件、字体和材料的许可。本包未内附第三方字体、论文或二进制。

- PDF 提取优先用 PyMuPDF，备用 pdftotext。逐页标出加密或疑似扫描材料。未自动 OCR。
- 导出依次尝试可用的 rsvg-convert、Inkscape、CairoSVG、PyMuPDF、LibreOffice。PDF 反读和 PNG 生成使用 PyMuPDF，或使用 pdfinfo、pdffonts 和 pdftoppm。每个渲染进程默认 22 秒，可用 SCHEM_TIMEOUT 调整，单次最多 55 秒。
- jsonschema 可选，用于补充常规 Schema 校验。内置检查覆盖嵌套对象、必需字段、枚举、类型、可空、数组和额外属性约束。复杂引用、组合式 Schema 和跨字段语义仍需复核。

## [EXAMPLE ONLY] 从零复现

在本目录运行。示例材料与调用说明一起保存在 [run_demo.py](examples/run_demo.py) 的开头和函数内，两个规格独立可改。无网络请求，输出写到新的系统临时目录，也可传入 Skill 以外尚不存在的目标目录。

```sh
python3 -B examples/run_demo.py
```

示例先生成 Clock、Gate、Sensor 的控制关系，再在原 SVG 上将 Sensor 改为 Reader，统一替换蓝色。预期在打印出的目录中得到 `new/output/fig/test.svg` 和 `edit/output/fig/updated.svg`，以及各自的 PDF、PNG、证据和状态文件。两个步骤的末行状态都应为 complete。输入见 [新图规格](examples/example_schematic_spec.json) 和 [原图编辑规格](examples/example_edit_spec.json)。

## 实际案例

评测端直接使用 [SKILL.md](SKILL.md) 的两个主命令。以下是本地等价流程。将 case.json、task.md 和实际材料放到独立案例目录的 input/。命令在本 Skill 根目录执行。

```sh
export SCHEM_ROOT=/absolute/path/to/case
python3 -B scripts/prepare.py
# 根据上一步的实际证据写入 $SCHEM_ROOT/work/schematic_spec.json
python3 -B scripts/build.py
```

1. 先核对 prepare 的输入摘要与契约。F 编号按相对路径排序。PDF 以页与句定位，多 PDF 加文件编号。S 编号对应独立工作表，CSV 和 XLSX 行号按物理行计算。JSON 对象数组按字段首次出现顺序生成逻辑表，表头为第一行。XLSX 使用缓存值，不重算公式。大文件 stdout 仅展示片段，完整索引在 work/inventory.json 和 work/spans.txt。
2. 给实体、容器、关系和数值指定原始证据。推荐用单元格绑定类别和数值。同一工作表跨行绑定需要在节点上给 binding_note 说明转置或联接依据。不同区室由局部网格排布。图面颜色和端点随语义同步。编辑只修改输入的副本，原文件始终保留。无 ID 文件可使用摘要中的 @索引选择文字。
3. 检查 build 末行。repair_spec 只修改规格中的报错位置再构建。repair_contract 仅补 contract_values，运行 `python3 -B scripts/finish.py --final`。渲染失败或提前收尾也用该命令，不重新渲染。成功后停止。查看最近失败用 work/last_failure.json。目录可交换时整体切换，挂载点不支持交换时先备份，逐项替换并将 result.json 留到最后。
4. 对新表重跑 prepare 和 build 更新所有证据与导出。只需预览改值时，复制 output/source/，修改副本 data/ 中的原表并在副本根目录执行 `python3 -B scripts/schematic_svg.py`。生成 replayed.svg。未改动时其哈希应等于 validation.json 中的 svg_sha256。字体与 PDF 元数据随系统变化，不承诺 PDF 和 PNG 字节一致。

## 输出导览

| 文件 | 使用方式 |
|---|---|
| schematic.svg / .pdf / .png | 直接编辑主图或检查目标导出件。默认 RGB、180 mm、300 dpi，可在规格中覆盖。 |
| drawing.json | 查看端口、路线、实体层级、类别与图例，原位编辑时查看原件和变更。 |
| element_map.json / .csv | 由图元 id 查原文、页码、表格范围、源文件与摘要。 |
| source_to_elements.json | 由定位符反查关联图元。 |
| validation.json | 反读计数、遮挡、导出参数、字体嵌入、重放哈希与软警告。 |
| change_records.json / before_after_diff.json | 前者记录变更，后者在重建时比较原图与新图。原图不明的层次留空待核。 |
| source/ | 规格、证据快照、需要的源表或原图和独立 SVG 重绘脚本。 |
| result.json / run_state.json | 前者按案例契约给出结果。后者保留案例标识、状态、限制和通过核验的文件摘要。严格契约未声明的状态不强插。 |

## 边界与维护

确定性的证据检查能发现部分错名、错单位、明显反向或过度确定的关系。相邻提及无法证明因果。科学判断、跨句指代、物种约定和证据冲突需对照原文。嵌套、并列在图上由容器和对齐表达，数据中另有关系记录。布线优先避开文字与无关节点，密集图可分组换行，交叉并非全部消除。SVG 文字边界采用字符宽度估计，具备 PyMuPDF 时另测导出文字框。复杂 CSS、滤镜、文字转曲、外链图像与任意蒙版无法保证跨软件等效。仅位图或需结构改动时使用 rebuild 并说明差别。无自动统计推断、CMYK 分色或印刷打样。

仅在可信的独立案例目录中处理已获授权的材料。交付包包含原表和引用片段，分享前核查数据权限。修改样式时同步维护 resources 中的语法说明，跑两段 demo，再对照清单验收。
