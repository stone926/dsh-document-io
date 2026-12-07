# 工作簿与文档表格

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| XLSX Worker、ZIP/XML 与样式/批注/绘图解析 | [xlsx-reader.ts](../../src/xlsx-reader.ts)、[xlsx-worker.ts](../../src/xlsx-worker.ts)、[xlsx-package.ts](../../src/xlsx-package.ts)、[xlsx-sheet.ts](../../src/xlsx-sheet.ts)、[xlsx-styles.ts](../../src/xlsx-styles.ts)、[xlsx-comments.ts](../../src/xlsx-comments.ts)、[xlsx-drawings.ts](../../src/xlsx-drawings.ts)、[xlsx-budget.ts](../../src/xlsx-budget.ts)、[xlsx-zip.ts](../../src/xlsx-zip.ts) | [xlsx-inspection.test.js](../../test/xlsx-inspection.test.js)、[xlsx-sheet.test.js](../../test/xlsx-sheet.test.js) |
| 选区校验、网格投影、单元格记录与合并扫描 | [selection.ts](../../src/selection.ts)、[grid.ts](../../src/grid.ts)、[cell-records.ts](../../src/cell-records.ts)、[table-records.ts](../../src/table-records.ts)、[table-semantics.ts](../../src/table-semantics.ts)、[merge-sweep.ts](../../src/merge-sweep.ts) | [grid.test.js](../../test/grid.test.js) |
| 工作簿资源路由、冻结证据与显式重算 | [workbook-resources.ts](../../src/workbook-resources.ts)、[workbook-routes.ts](../../src/workbook-routes.ts)、[workbook-evidence.ts](../../src/workbook-evidence.ts)、[workbook-resource-detail.ts](../../src/workbook-resource-detail.ts)、[workbook-recalculator.ts](../../src/workbook-recalculator.ts) | [workbook-recalculator.test.js](../../test/workbook-recalculator.test.js) |

## 工作簿解析与预算

- 原生 XLSX 在独立 Node Worker 线程（`xlsx-worker.ts`）中流式解压并解析 XML，保留稀疏单元格记录、公式表达式与保存缓存、数字/日期格式、富文本与符号字体、合并区域、旧式与线程批注以及 DrawingML 形状/锚点图片。旧式 `.xls` 经 `ctx.officeKit` 归一化为 XLSX 后共用同一解析器。
- 所有容量预算均来自宿主 `Config`（`maxInputBytes`、`maxArchiveEntries`、`maxUncompressedBytes`、`maxXmlBytes`、`maxXmlDepth`、`maxXmlNodes`、`maxXmlTextChars`、`maxWorkbookSheets`、`maxWorkbookCells`、`maxSelectedCells`、`maxRangeCells`、`maxWorkbookObjects`、`maxSharedStrings`、`maxSharedStringBytes`、`maxViewBytes`、`maxArtifactBytes`、`grid.maxCellCharacters`、`grid.maxMergeChecks`）。
- 样式与共享字符串严格按工作簿 OPC 关系解析；默认展开可见工作表，显式 `sheet` 可选中隐藏表，闭合 A1 `range` 受 Excel 边界（`XFD1048576`）与 `maxRangeCells` 约束。

## 正文投影、文档表格与资源路由

- **工作簿单元格记录**：以 `[Sheet i/N "Name" A1:F20]` 开头，逐行输出稀疏记录（如 `A1:C4="Header"`、`B3=11{=A1*2}`、`D3="文本"[comment "批注"]`）；超长单元格按 `grid.maxCellCharacters` 优先保留公式/缓存/链接证据并附 `[+N chars sheets/s1/cells/K17.json]` 追读路径。
- **文档表格（Word / PPTX / Ebook）**：无合并且宽度在预算内的简单多列表输出 Markdown 管道表；含合并跨度、结构疑点（`TABLE_STRUCTURE_UNVERIFIED`）、跨度修复（`TABLE_SPAN_OVERLAP_REPAIRED`）或超宽行时改用 `rNcM` 坐标记录。
- **冻结证据与惰性路由**：`workbook-evidence.ts` 按内容摘要分别保存工作簿元数据与各工作表记录，单表、范围、单格 JSON 与导出按需读取，无需重复解析。

| 路由 | 内容 |
| --- | --- |
| `sheets/sN/reading.txt`, `sheets/sN/grid.txt` | 指定工作表的正文与紧凑单元格记录（`sN` 为源顺序号） |
| `sheets/sN/ranges/A1-B2/{reading.txt,grid.txt,image.png}` | 精确 A1 范围的正文、网格与区域图（单格记为 `A1-A1`） |
| `sheets/sN/cells/A1.json`, `sheets/sN/.../{raw.json,data.json,index.txt,diagnostics.txt,source-map.json}` | 单格完整详情与工作表/选区 IR、审计数据及来源映射 |
| `.../recalculated/...` | 显式触发 `ctx.officeKit` 对 XLSX 副本重算后的冻结读取与导出路由 |

- **便携导出**：HTML 与 Markdown 共用 `worksheetCellPortable` 保留单元格值、公式、背景填充色、超链接、绘图与批注（Markdown 超 256 列或含合并时输出 HTML `<table>`）；CSV/TSV 仅适用于单张工作表、选区或单张表格，不重算公式并附 `semantics.json`。
