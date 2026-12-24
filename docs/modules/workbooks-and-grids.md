# 工作簿与文档表格

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| XLSX Worker、ZIP/XML 与样式/批注/绘图/结构元数据解析 | [xlsx-reader.ts](../../src/xlsx/xlsx-reader.ts)、[xlsx-worker.ts](../../src/xlsx-worker.ts)、[xlsx-package.ts](../../src/xlsx/xlsx-package.ts)、[xlsx-sheet.ts](../../src/xlsx/xlsx-sheet.ts)、[xlsx-styles.ts](../../src/xlsx/xlsx-styles.ts)、[xlsx-comments.ts](../../src/xlsx/xlsx-comments.ts)、[xlsx-drawings.ts](../../src/xlsx/xlsx-drawings.ts)、[xlsx-structured-metadata.ts](../../src/xlsx/xlsx-structured-metadata.ts)、[xlsx-budget.ts](../../src/xlsx/xlsx-budget.ts)、[xlsx-zip.ts](../../src/xlsx/xlsx-zip.ts) | [xlsx-inspection.test.js](../../test/xlsx-inspection.test.js)、[xlsx-sheet.test.js](../../test/xlsx-sheet.test.js)、[office-structures.test.js](../../test/office-structures.test.js) |
| 选区校验、网格投影、单元格记录与合并扫描 | [view/worksheet-reference.ts](../../src/view/worksheet-reference.ts)、[workbook-view.ts](../../src/xlsx/workbook-view.ts)、[xlsx-areas.ts](../../src/xlsx/xlsx-areas.ts)、[selection.ts](../../src/selection.ts)、[grid.ts](../../src/grid.ts)、[cell-records.ts](../../src/cell-records.ts)、[structured-cells.ts](../../src/structured-cells.ts)、[table-records.ts](../../src/table-records.ts)、[table-semantics.ts](../../src/table-semantics.ts)、[merge-sweep.ts](../../src/merge-sweep.ts) | [grid.test.js](../../test/grid.test.js)、[ptc-ergonomics.test.js](../../test/ptc-ergonomics.test.js) |
| 工作簿资源路由、冻结证据与显式重算 | [workbook-resources.ts](../../src/xlsx/workbook-resources.ts)、[workbook-routes.ts](../../src/xlsx/workbook-routes.ts)、[workbook-evidence.ts](../../src/xlsx/workbook-evidence.ts)、[workbook-resource-detail.ts](../../src/xlsx/workbook-resource-detail.ts)、[workbook-recalculator.ts](../../src/xlsx/workbook-recalculator.ts) | [workbook-recalculator.test.js](../../test/workbook-recalculator.test.js) |

## 工作簿解析与预算

- [biff-workbook.ts](../../src/xlsx/biff-workbook.ts) 在工作簿线程中读取 XLS 的 `Workbook` 或 `Book` 流。表名、顺序和可见性来自 `BoundSheet`，偏移核对目标子流的 `BOF` 与类型。按名称、序号和轴范围查询复用同一目录。未选表保留目录记录。共享字符串跨 `Continue` 时按当前片段字符宽度读取。BIFF5 字节串使用声明代码页。
- [biff-sheet.ts](../../src/xlsx/biff-sheet.ts) 读取稀疏单元格、隐藏行列、合并范围、条件规则、校验列表和链接。单元格明细带有流名、记录偏移、类型与 XF 序号。日期系统、数字格式、符号映射和公式缓存经过 [xlsx-cell.ts](../../src/xlsx/xlsx-cell.ts) 统一投影。[biff-formula.ts](../../src/xlsx/biff-formula.ts) 从逆波兰记号还原普通、共享和数组表达式，保留绝对或相对坐标及内部表引用。未还原的表达式以 `{=?}` 标记，令牌字节保存在单元格明细。
- 二进制工作簿的记录依据 [MS-XLS](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/)。[binary-hyperlink.ts](../../src/office/binary-hyperlink.ts) 从 XLS HLink 和 DOC HFD 读取 [Hyperlink Object](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oshared/c0437222-4868-4660-81f8-6b7ee236d3f8) 与 [FileMoniker](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oshared/c28c62d7-adc5-4055-85db-d957069965ac) 中保存的地址。测试见 [biff-native.test.js](../../test/biff-native.test.js)。


- 原生 XLSX 在独立 Node Worker 线程（`xlsx-worker.ts`）中流式解压并解析 XML（`xlsx/xlsx-zip.ts` 在目录边界与注释长度匹配时可识别注释后的至多 512 个零填充字节，忽略 0 字节根目录标记 `'/'` 并校验其本地头与字节区间，对未设置 UTF-8 标志位的 ZIP 成员名同时提供可逆 `utf-8` / `gb18030` 名称别名），保留稀疏单元格记录、公式表达式与保存缓存、数字/日期格式、富文本与符号字体、合并区域、旧式与线程批注、活跃 `autoFilter` 筛选条件、`dataValidations` 与 `conditionalFormatting` 规则、结构化表格（`tablePart`）与数据透视表元数据（`pivotTablePart` + `pivotCacheDefinition`，由 `xlsx/xlsx-structured-metadata.ts` 解析，透视字段、筛选链与存储结果数由 `xlsx/worksheet-annotations.ts` 投影，条件格式按优先级展示适用范围、公式、阈值及停止规则。数据验证与条件格式保留在工作表 `meta/sheets/<N>/report.json`、`meta/sheets/<N>/ir.json` 与单格 `meta/sheets/<N>/cells/<A1>.json`）、DrawingML 形状/锚点图片/嵌入式图表与 SmartArt（`xlsx/xlsx-drawings.ts` 经共享 `office/ooxml-charts.ts` 与 `office/ooxml-diagrams.ts` 提取 `xl/charts/chart*.xml` 与现代 `chartEx` 的标题、图表类型、坐标轴单位、格式化缓存系列数据或无缓存时的工作簿单元格回退数据，以及 SmartArt `data*.xml` / `drawing*.xml` 回退大纲、节点图片统计与 Mermaid，缺失系列时按绘图锚点给出选区），Excel 365 单元格内嵌图片（`xlsx/xlsx-rich-images.ts` 经 `xl/metadata.xml` 与 `xl/richData/` 映射）与工作表浮动原图（直接注册为 `sheets/<N>/figures/<k>/image.png` 无损直读），以及工作表 `<oleObject>` 嵌入的 Office/PDF 文档（经共享 `office/embedded-document-payload.ts` 提取并挂载至 `<workbook>/embedded/<name>`，同时在正文与 `embedded/index.txt` 和 `meta/report.json` 暴露入口）。非内置 `definedNames` 完整收录进工作簿 `index.txt`。
- 核心容量预算取自宿主 `Config`（`maxInputBytes`、`maxArchiveEntries`、`maxUncompressedBytes`、`maxNestingDepth`、`maxRangeCells`、`maxArtifactBytes`、`readMaxLineLength`、`maxImageBytes`、`maxImagePixels`、`maxEmbeddedDepth`）。
- 样式与共享字符串严格按工作簿 OPC 关系解析；`xlsx/xlsx-sheet.ts` 统一识别 `hidden="1"`、零行高 `ht="0"`、零列宽 `width="0"` 与 `<sheetFormatPr>` 默认全隐属性；`xlsx/workbook-hidden.ts` 集中判定隐藏行列、筛选行与隐藏绘图。默认 `content="visible"` 展开可见工作表并折叠隐藏/筛选行、省略隐藏列单元格与隐藏绘图（显式指名隐藏表或窄矩形选区时直接呈现并标注 `[hidden]`/`[filtered]`）；`content="hidden"` 稀疏提取隐藏表与隐藏行列绘图；`content="all"` 展开全部工作表与隐藏行列。闭合 A1 `range` 受 Excel 边界（`XFD1048576`）与 `maxRangeCells` 约束。
- 页字段保留项序号、共享项索引、隐藏状态和声明总数。有效选择、冲突及不完整记录分开标注，截断列表指向所选范围的 IR。[页字段](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/87cd9256-2a8c-462c-805a-1e489575afd0)的读取先解析字段项，再查共享项。两种顺序对应值不一致时，正文标出候选值和隐藏状态。[值字段](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/0736556b-ddde-42e4-ba59-40410c5735c2)区分源字段、显示名、聚合及显示方式。工作表自动筛选、透视表配置与条件格式各自展示。切片器和时间线由 [xlsx-filter-controls.ts](../../src/xlsx/xlsx-filter-controls.ts) 按工作簿引用、缓存和工作表标识匹配，[缓存与透视表的关系](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/24e77636-2133-42cc-9e74-60497618a5d5) 使用工作表 ID 和透视表名，[切片器项](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/369b3e9c-afa7-4792-ac78-c6f0ed44fd6f) 保留选中索引，[时间线](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c4d5b4aa-8ca5-4ff9-886e-d85d4ac83954) 按同一组标识绑定所选时间范围。
- `range="*"` 在同一个解析任务内展开可见、`hidden` 和 `veryHidden` 非图表工作表（`read` 的正文、搜索及 `read_image` 均支持），工作簿目录与共享字符串解析由整批共用。OOXML 独立图表页通过图表页的 drawing 关系读取系列数据和图表属性，索引指向已有的系列或单元。`xlsx/xlsx-projections.ts` 按工作表划分单表证据，其他表仅以目录记录出现。`xlsx/workbook-resources.ts` 在同一次注册表写入中发布各表的正文、JSON、源映射和诊断，`xlsx/workbook-evidence.ts` 在该批次复用相同的目录记录文件。图表的单表公式回退范围与显式选表一致。隐藏表在单元标题中标明 `[hidden]` 或 `[veryHidden]`。

## 正文投影、文档表格与资源路由

[文档表格记录](../../src/table-records.ts)把三至十行、无表头或合并的短单列按内容投影。包含空位或整列为调用表达式且可容纳于一行时，`column-slots` 用行号标明短值，连续空位用行范围标明。整行保留源行区间。普通单列文字按行展开。窄行下先尝试放入完整坐标和值。记录超长且行宽不足以同时放入有效预览和取证地址时，按 `[cell r2c3]` 和 `[continued]` 展开同一格，记录其起止行。合并范围仍由起止格标识。显式设置的更小单元格预览限制单独生效。[行内排版](../../src/office/inline-flow.ts)按公式、样式边界和邻近空格选择断点。

[文字高亮](../../src/office/office-highlights.ts)按原值区间添加到 PPTX 表格的阅读和富文本导出中。检索使用区间里的原文，CSV 和 TSV 从表格中保存的值生成。

图表明细保留列名行及系列前言的位置。分类、值、X、Y 和气泡大小按各列的系列绑定投影。同名系列用图型、轴位置或出现次序区分。无分类序列时用点序号定位。直接进入数据行的窗口复述已离开窗口的标题。复述行与正文行使用不同交付标记，同一资源紧邻续读依据上一次已送达的末行和表头覆盖情况省略重复部分，跨入合并值独立核算。

[formula-legend.ts](../../src/formula-legend.ts) 区分保存缓存、转换副本与 Office 重算结果。网格记录实际含公式的行区间，图例随命中区间披露，后续读取保留值来源。图例位于工具提示层，单元格与续读使用工作表正文行号。搜索结果中，连续命中行与同一字段的连续单行或单列单元格一一对应时，位置说明使用 A1 范围。其他命中保留各自的位置和字段。

- [legacy-xls.ts](../../src/xlsx/legacy-xls.ts) 和原生读取共用 BIFF 表名、偏移及可见性校验。[biff-drawings.ts](../../src/xlsx/biff-drawings.ts) 按 OfficeArt 记录边界绑定 `Obj`、`TxO` 与对象编号，图形使用工作表双单元格锚点。BIFF8 批注通过 `Note` 绑定作者、文本和坐标。BIFF5 批注的连续记录按字节连接后解码。
- [biff-chart-records.ts](../../src/xlsx/biff-chart-records.ts) 和 [biff-charts.ts](../../src/xlsx/biff-charts.ts) 读取独立图表页和工作表中的图表子流。`SIIndex` 缓存按系列编号与点序号定位，`BRAI` 公式引用用于本地单元格取值和差异记录。缺少缓存的维度取自受限引用窗口，读取结果保留选区的单元格边界。[chart-series.ts](../../src/office/chart-series.ts) 共享分类对齐、数字与日期格式、缺失点、缓存差异和图表行生成。
- [xlsx-rich-images.ts](../../src/xlsx/xlsx-rich-images.ts) 在范围裁剪前按工作表源引用顺序给图片目标编号。选区、整表与重复引用共用 `sheets/N/figures/K`。实际载荷按选中的目标读取并校验容器和摘要；`.emf` / `.wmf` 图元文件经共享静态图光栅管线（[office-static-image.ts](../../src/office/office-static-image.ts)、[office-static-png.ts](../../src/office/office-static-png.ts)）转为 PNG 交付。
- [xlsx-drawings.ts](../../src/xlsx/xlsx-drawings.ts) 分别记录绘图锚点 `range` 和可选的 `previewRange`，并按 OOXML `mc:AlternateContent` 规则选择受支持分支或 `mc:Fallback` 内容（如手写墨迹 `xdr:contentPart` 的回退图片）；`verifyLegacyCommentDrawings` 核验仅含批注 `Note` 的 VML 绘图（忽略无图像源属性的空 `v:imagedata` 占位标签）。两格锚点按实际矩形生成图片地址。单格锚点依据 DrawingML 尺寸和偏移量，按 96 DPI、64×20 像素的名义单元格及一格边距计算估算预览区。显示时标为 `Estimated drawing area`，选区相交检查与位置记录使用原始锚点。绝对锚点保留以 EMU 表达的起点和尺寸。提取图表和 SmartArt 前先核对选区，绘图序号来自源容器。关联 XML 按工作簿累计计量节点数和字节数。图片已有 `figureRoute` 时直接显示原图路径。区域图建议按交付行、范围、单元格预算、渲染能力和已交付图片筛选。
- 工作簿索引区分未展开表、无单元格记录的绘图表、未解析的独立图表页与空表。单幅图片可直接引用源图。小图表直接展示系列数据。逐点对应当前可见单元格的系列、超长表格和复杂系列在标题行给出 `sheets/<N>/charts/<K>`。闭合选区的图表地址包含 `ranges/<A1>:<B2>/`，序号对应该选区中的绘图顺序。[workbook-resource-detail.ts](../../src/xlsx/workbook-resource-detail.ts) 从冻结的单表证据读取系列。[office-chart-grid.ts](../../src/office/office-chart-grid.ts) 将列名与数据行投影为 `TableIR`，使用表格阅读与导出的同一套单元格处理函数。

- `read.range` 与 `read_image.range` 支持表名、`Sales!$B$2:$F$18`、`'Q 1'!C:C`、`'O''Brien'!2:8`、数组及 `"*"`；`export.range` 支持单个表名或区域字符串。可与单元格混淆的表名用单引号表示。省略表名的地址按工作表 URI 或唯一可见 worksheet 解析，多候选时返回表名提示。
- `workbook_inventory` 按需检查行列范围。`parseWorksheet` 的坐标扫描覆盖值、公式、内联文本、合并区域和链接。批注与绘图的位置也计入边界。`xlsx/xlsx-areas.ts` 按相交的记录确定开放维度的起止坐标，空选区以首个坐标生成空范围读数。确定的区域使用闭合 A1 资源路由。
- 文本与图像选择按工作簿顺序取表，同表内按请求顺序取区。相同选区归并一次，独立矩形合计面积受 `maxRangeCells` 约束。`range` 在每张表内使用原始 A1 坐标，`lines` 在各个工作表或选区的阅读叶内解释。`view/search-projection.ts` 将单元格记录拆为值、公式、批注和链接片段，各片段带单元格位置。带筛选的分组窗口保留整行及首个命中字段，合并跨入提示按原选区显示。

- 工作簿投影直接生成结构化告警。内容范围以外只存格式的空白单元格计为 `GRID_STYLE_BLANKS` 信息。合并范围的非首格若有存值，`GRID_MERGED_FOLLOWERS` 汇总数量并在 `issues.txt` 标示首个可查的单格证据地址。该单格保留原值和合并锚点。
- **工作簿单元格记录**：整本工作簿与整表读取以 `[Sheet i/N "Name" A1:F20]` 开头，逐行输出稀疏记录（如 `A1:C4="Header"`、`B3=11{=A1*2}`、`D3="文本"[comment "批注"]`）；对全列日期值均为零点整日的列（至少 2 行），单元格日期自动省略 `T00:00:00` 尾缀，含非零时间戳的混合列保留完整时间；显式矩形选区从第 1 行直接输出选区数据（空范围输出 `[Empty range ...]`），公式表示说明通过 `WORKBOOK_FORMULA_LEGEND` 告警按会话首次披露，选区附加属性通过 `WORKSHEET_SELECTION_DETAILS` 告警呈现；超长单元格按 `readMaxLineLength` 优先保留公式/缓存/链接证据并附 `[+N chars meta/sheets/1/cells/K17.json]` 追读路径；工作表跨版本序号变更时，经未版本化别名访问会在首部提示原表名与当前表名。
- **文档表格（Word / PPTX / Ebook）**：无合并且宽度在预算内的简单多列表输出 Markdown 管道表；含合并跨度、结构疑点（`TABLE_STRUCTURE_UNVERIFIED`）、跨度修复（`TABLE_SPAN_OVERLAP_REPAIRED`）或超宽行时改用 `rNcM` 坐标记录，并在首次出现时附自解释微图例；父文表格预览被截断时在表格标记中附表格资源的剩余行起点 `lines`。表格资源的 `TextResource` 保留源 `TableIR`（Word 为 `table`，PPTX/Ebook 为 `raw`）与行起始映射 `tableRows`，`cells=true` 时由 `structured-cells.ts` 仅对交付行提取 `rNcM` 坐标的类型化单元格记录。
- **冻结证据与惰性路由**：`xlsx/workbook-evidence.ts` 按内容摘要分别保存工作簿元数据与各工作表记录，单表、范围、单格 JSON、`read(..., { cells: true })` 的类型化行级单元格提取与导出均按需读取，无需重复解析。

| 路由 | 内容 |
| --- | --- |
| `index.txt`、`issues.txt`、`comments.txt`、`links.txt` | 工作表清单、问题账本、已提取的批注和链接 |
| `sheets/<N或表名>/{reading.txt,image.png}` | 整表正文和图像 |
| `sheets/<N>/ranges/A1:B2/{reading.txt,image.png}` | 选区正文和区域图，单格写为 `A1:A1` |
| `meta/sheets/<N>/cells/A1.json`、`meta/sheets/<N>/figures/<K>/record.json` | 单格详情、插图记录 |
| `meta/{report.json,source-map.json,ir.json}` | 诊断与 `workbook` 审计、逐行映射和完整 IR。工作表和范围的证据路径在 `meta/` 后插入相应单元路径 |
| `recalculated/` | Office 重算后的工作簿、单元与证据 |

[document-resources.ts](../../src/document-resources.ts) 在绑定版本后把百分号编码的工作表名称转换为序号。有效的 1-based 序号优先，存在同名数字表且指向另一张表时返回提示。范围段兼容 `A1-B2`，规范 URI 使用 `A1:B2`。目录中的 `range` 参数按表名引用规则加引号。

- **便携导出**：HTML 与 Markdown 共用 `worksheetCellPortable` 保留单元格值、公式、背景填充色、超链接、绘图、嵌入式图表与批注（Markdown 超 256 列或含合并时输出 HTML `<table>`）；CSV/TSV 仅适用于单张工作表、选区或单张表格，默认输出存储公式表达式，经显式 `recalculate=true`（存在 `recalculation` 基线）时优先输出重算标量值（无重算结果时回退公式表达式）并附 `semantics.json`。

工作表字符串的 `value` 和公式的 `cached.value` 保存源值。富文本 run 的字体优先于单元格样式，读法发生变化时另存 `readingValue` 及具体位置的映射或未决记录。正文、搜索、Markdown 与 HTML 取阅读值。工作表 CSV/TSV 从存储值、公式或显式重算结果导出。

[workbook-routes.ts](../../src/xlsx/workbook-routes.ts) 解析工作表、范围、图表、图像与证据路由。[workbook-view.ts](../../src/xlsx/workbook-view.ts) 在给定工作表 URI 和 `range` 的组合请求中，用绑定后的工作表序号解析文本和图像选区。

[cell-matches.ts](../../src/view/cell-matches.ts) 为单叶字面搜索与分组搜索提供共同的坐标结构和显示文本。同一行的值、公式、批注和链接按 `cell` 与 `field` 去重。首个命中保留在行字段中，两个及以上命中同时写入 `matches`，行号与计数按源行计算。

## 工作表形状

[工作表图片](../../src/xlsx/worksheet-images.ts) 按本次选择的对象和单元格登记阅读行。浮动图片给出锚定区域，按相同来源、说明和可见性合并重复放置。单元格图片在值位置显示短地址与替代文字，按值搜索时可返回相应的单元格。Markdown 和 HTML 导出按图片地址收集资产，分别放入工作表或单元格。未随导出附带的图片使用文字标记。纯图形工作表按图形内容导出。

绘图按部件内的形状 ID 解析显式连接。选区和可见性过滤后分别绑定两端，缺失或重复 ID 保留为未决关系。[形状投影](../../src/office/shape-reading.ts) 用图内节点与锚定范围表达关系，显示线型、隐藏状态、独立文字和未决端点。[SmartArt 投影](../../src/office/diagram-reading.ts) 按读行宽度选择布局序列或文字大纲。
