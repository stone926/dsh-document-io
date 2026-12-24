# 导出与文件提交

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 能力矩阵、参数规划、资产收集与打包校验 | [export/types.ts](../../src/export/types.ts)、[export/capabilities.ts](../../src/export/capabilities.ts)、[export/plan.ts](../../src/export/plan.ts)、[export/assets.ts](../../src/export/assets.ts)、[export/package.ts](../../src/export/package.ts)、[export/index.ts](../../src/export/index.ts) | [export-contract.test.js](../../test/export-contract.test.js)、[export-service.test.js](../../test/export-service.test.js) |
| 四类 Producer 与格式辅助 | [export/producers/convert.ts](../../src/export/producers/convert.ts)、[export/producers/render.ts](../../src/export/producers/render.ts)、[export/producers/raw.ts](../../src/export/producers/raw.ts)、[export/producers/extract.ts](../../src/export/producers/extract.ts)、[portable-export.ts](../../src/portable-export.ts)、[portable-text.ts](../../src/portable-text.ts)、[office-conversion.ts](../../src/office/office-conversion.ts)、[ebook-export.ts](../../src/ebook/ebook-export.ts) | [export-contract.test.js](../../test/export-contract.test.js)、[ebook-export.test.js](../../test/ebook-export.test.js)、[document-selectors.test.js](../../test/document-selectors.test.js) |
| 宿主 `export` 工具、双模式提交与展示 | [host/export-tool.ts](../../src/host/export-tool.ts)、[host/export-publisher.ts](../../src/host/export-publisher.ts)、[host/export-paths.ts](../../src/host/export-paths.ts)、[host/binary-publication.ts](../../src/host/binary-publication.ts)、[presentation/export.ts](../../src/presentation/export.ts) | [export-publication.test.js](../../test/export-publication.test.js)、[adapter.test.js](../../test/adapter.test.js) |

## 支持格式与正交参数

必填参数为 `file_path` 与 `format`，可选参数为 `output`、`pages`、`range`、`dpi`、`recalculate`、`content`、`assets`、`evidence`。原文件路径与 Level A 的 `docio://` 根 URI（文档根、版本根、嵌入文档根、基线根）均支持传入选择器与 `dpi`/`recalculate`/`content`；`content`（`visible` | `hidden` | `all`）适用于提取族格式（`text`/`markdown`/`html`/`json`/`csv`/`tsv`），工作簿 CSV/TSV 默认 `visible` 仅导出可见行列并在存在隐藏/筛选行列时通过 `WORKSHEET_HIDDEN_ROWS_EXCLUDED` 提示。`range` 接受单个工作表名或 A1 选区字符串（支持整行、整列与隐式单可见表，由 `resolveWorkbookSelections` 解析为规范选区）。Level B 结构容器与 Level C 终端叶已固定选区，拒绝叠加选择器并在纠错建议中保留已校验的 `format`、选择器、`output`、`dpi`、`recalculate`、`assets`、`evidence` 参数（图像叶允许 `dpi`）。

| 类别 | `format` | 合法单文件扩展名 | 输出语义与适用范围 |
| --- | --- | --- | --- |
| **文档转换（`convert`）** | `pdf`、`docx`、`odt`、`xlsx`、`ods`、`pptx`、`odp` | 与格式同名（`.pdf` 等） | 通过 `ctx.officeKit` 转换整份 Office 文档并校验容器与文件头（Word → `pdf`/`docx`/`odt`；Excel → `pdf`/`xlsx`/`ods`；PowerPoint → `pdf`/`pptx`/`odp`）；缺失字体记入 `notes`。PDF 源配合 `pages` 或单页阅读 URI 时，[pdf-pages.ts](../../src/export/producers/pdf-pages.ts) 使用 PDFium 在隔离进程中导入所选物理页并重新打开输出校验页数及可读性，结果带有文档级书签、签名、表单和跨页链接提示 |
| **结构提取（`extract`）** | `text`、`markdown`、`html`、`json`、`csv`、`tsv` | `.txt`、`.md`/`.markdown`、`.html`/`.htm`、`.json`、`.csv`、`.tsv` | 输出完整干净正文/结构（不向正文拼接诊断文本）；HTML 使用完整 HTML5 壳层；`csv`/`tsv` 适用于工作簿、单张工作表/选区或任意格式（含 Word、演示稿与电子书）的单张表格资源；电子书 `html` 输出离线多章 `index.html` + `chapters/*.html` |
| **视觉渲染（`render`）** | `png` | `.png` | 经 `DocumentResources.renderBatch` 批量光栅化页图、幻灯片图、工作表区域图或导出图像叶（支持 `dpi` 24–600）；省略 `pages` 与 `range` 时在 `maxDocumentPages` 与 `maxArtifactBytes` 预算内渲染整篇或全部可见工作表；命名统一为 `page-0001.png`（PDF/Word/Excel 打印页）、`slide-0001.png`（PPT/PPTX）、`sheet-01[-range].png`（工作表区域）、`image.png`（单图叶）；不要求视觉模型路由 |
| **原始提取（`raw`）** | `original`、`xml` | `original`：源文档或嵌入对象实际扩展名；`xml`：`.xml` | `original` 对所有格式导出源文档、历史版本 `/versions/N/` 或嵌入文档 `/embedded/<name>/` 的原始字节；`xml` 导出 Word 对象的命名空间完整 `source.xml` 子树 |

- **`recalculate` 与 `recalculated/` 路由**：适用于 XLS 与 XLSX 工作簿（转换族的 `xlsx`/`ods`/`pdf` 及提取族的 `csv`/`tsv`/`text`/`markdown`/`html`/`json`）。提取格式重算统一经 `recalculateResourceWorkbook` 与 `mergeRecalculatedWorkbook` 保留源表达式/原缓存并合并 Office 引擎重算结果（`valueOrigin: "recalculated-file"`）；`docio://<alias>/recalculated/...` 在未显式传 `recalculate=false` 时自动按需重算。
- 工作表 CSV/TSV 的 `DELIMITED_FORMULA_LEGEND` 注记区分存储公式与重算值，重算值缺失时保留存储表达式。回执的 `representation` 对重算导出使用 `delimited-recalculated-values`。
- [圈注说明](../../src/office/outline-reading.ts) 在演示稿 Markdown 表格前和 HTML 表格的 `caption` 中标记位置。CSV 与 TSV 按单元格值编码。
- Office 图表的系列可通过表格资源导出 CSV 或 TSV。Word 使用图形对象地址，PowerPoint 使用幻灯片表格地址，Excel 使用工作表或选区下的图表地址。`exportDelimited` 编码已解析的系列列名、格式化值与空字段，证据中的 `valueOrigin` 标记缓存或单元格回退来源。Markdown 和 HTML 使用[图表阅读](../../src/office/chart-reading.ts)保留图题、显示列名、单位、缺失点和图表说明。
- `format="original"` 支持 DOCX、EPUB 的 `media/<K>.<ext>` 和 PPTX 的 `slides/<N>/media/<K>.<ext>`。`export/producers/media.ts` 按注册的部件名从固定版本的源 ZIP 读取一个成员，核对字节数、CRC 与 `image/media-containers.ts` 识别的格式，输出成员原字节。EPUB 媒体还核对提取时保存的 SHA-256。读出量受输入、制品和解压上限约束。

- `pages` 通过 `view/intervals.ts` 与 `view/pages.ts` 解析和归并页码。PDF 和演示稿内容提取对 `1-` 使用整篇资源。部分选区以 `N-` 结尾且源页数未知时，从选中的起始页取得页数，再按选区提取。PNG 导出在图像管线中解析末页。

[PDF 文本导出](../../src/pdf/pdf-resources.ts) 根据来源映射中的生成原因，将图形说明里的页图路径换成导出资产路径或省略说明。原文中的路径按原值保留。[pdf-portable-text.ts](../../src/pdf/pdf-portable-text.ts) 按映射识别续行，拼回同一原生行、图内行或表格行。源文本、图内标签、文字顺序及样式可重建阅读行时，HTML 按记录的范围还原样式，Markdown 按同样的方式输出着重号和红字。其余文本按目标格式转义。[表格导出](../../src/pdf/pdf-portable-table.ts)核对单元格读值和跨度，复用[通用 HTML 表格](../../src/portable-text.ts)在两种格式中表达合并单元格和格内换行。右侧旁注按原行位置标记。PDF 与 Word 共用 [text-emphasis.ts](../../src/text-emphasis.ts) 的着重样式和位置。

[导出工具](../../src/host/export-tool.ts) 与阅读工具共用会话中的页图交付记录。导出结果按来源、版本、页码或幻灯片号以及默认渲染分辨率筛选需查看的图片，合并后按插件与附件服务中较小的单次图片数上限生成参数。导出范围内的内容告警保留在结果中。证据清单记录源告警，页图交付状态只进入本次工具的 `notes`。

[Word 的具名预览](../../src/word/word-render-portable.ts)使用绘图名称作为图片替代文字，图中文字或图片本身链接到对象详情。带独立解码错误的公式保留对象说明。[演示稿的图中标签](../../src/pptx/pptx-portable-details.ts)将窄行续读恢复为原有的逻辑行，Markdown 按行分隔，HTML 保留分栏和缩进。

[演示稿图形明细](../../src/pptx/pptx-portable-details.ts)通过页号与[生成标记](../../src/pptx/pptx-serializer.ts)定位同一页的连线和动画时序。Markdown 和 HTML 复用已发布的文字块，按逻辑行跳过正文已展示的图形部分，并将同一动作的续行合并。动画以 `details` 和预格式文本表示。完整进入图中且来源与文字核对一致的段落随图交付一次。原文中写出的资源地址按原文保留。`text` 导出沿用阅读资源的行序和入口。

[PPTX 句内小图](../../src/pptx/pptx-picture-gaps.ts)以 `source-inline-picture` 记录图文位置。[导出版面](../../src/portable-export.ts)按图片引用行匹配原标记，在 Markdown 句内插入资产链接，在 HTML 段落的对应位置插入随行高缩放的图片。

[表格图片导出](../../src/portable-export.ts)使用已登记的单元格图像区间替换阅读标记，图文混排格保留文字。双栏段落按源列生成 Markdown 表格或带列标题的 HTML 表格。整张表共用的裁切源图紧随对应表格。电子书父表递归带出子表图像，导出的 Markdown 和 HTML 按原单元格顺序呈现嵌套内容。

[portable-text.ts](../../src/portable-text.ts) 按围栏字符和长度识别反引号、波浪线代码块。Markdown 保留块内字符，块外按公式与行内标签规则处理转义。演示稿与图示生成的 Mermaid 围栏长于标签中最长的反引号串。便携 HTML 将完整围栏的正文转义到 `pre/code` 中。

## 单一 `output` 判定与三层分离提交

- **`output` 形态推断（`src/export/plan.ts`）**：
  - 末尾带 `/` 或 `\`（如 `spec.md/`）判定为目录（`delivery: "directory"`）；
  - 无尾斜杠且末尾扩展名属于当前 `format` 合法单文件扩展名集合时判定为单文件（`delivery: "file"`）；若实际产生多个主文件（如多页 `png`、多章电子书 `html`），在写盘前以 `INVALID_ARGS` 拒绝；
  - 其余无尾斜杠路径（无扩展名或非当前格式合法扩展名）推测为目录；
  - 省略 `output` 时托管在当前活跃工作目录的 `.agents/docio/export/<stem>-<12位十六进制随机后缀>` 下：非 PDF 的 `markdown`/`html`（未显式关闭 `assets`）、多主文件、含实际资产或开启 `evidence` 时分配托管目录，其余分配托管单文件。
- **主产物 / 纯媒体资产 / 审计证据三层分离**：
  - **`assets`（`boolean | string`，仅 `text`/`markdown`/`html`/`json`）**：单文件输出时须显式传独立目录路径（不传或 `false` 则不导出，传 `true` 报 `INVALID_ARGS`），主文档自动计算相对路径链接；目录或省略 `output` 时只接受布尔开关（非 PDF 的 `markdown`/`html` 默认 `true`，`text`/`json` 与 PDF 默认 `false`），存放于 `<output>/assets`；资产目录只放纯媒体文件（统一 1-based `image-001.<ext>` 并按 SHA-256 去重；无图时不建空目录）。
  - **`evidence`（`boolean | string`，全格式通用）**：单文件输出时须显式传独立目录路径（不传或 `false` 则不产出，传 `true` 报 `INVALID_ARGS`）；目录或省略 `output` 时只接受布尔开关（默认 `false`），存放于 `<output>/evidence`。`evidence` 目录收纳唯一的 `manifest.json`（含去重后的公开告警，单文件模式 `files[0].relativePath` 为文件名）、`assets.json`（存在资产记录时，含按实际媒体类型记录的 `mediaType`）及格式专属取证 JSON（如 `source-map.json`、`page-index.json`、`raw.json`、`issues.json`、`coverage.json`、`semantics.json`、`ebook-chapters.json`、Word `objects/...` 与 `reading.txt` 等）；Word 开启 `evidence` 时，正文中随包提供的对象证据引用重写为指向 `evidence` 目录的相对路径。
- **发布、权限与回滚**
  - [export-publisher.ts](../../src/host/export-publisher.ts) 校验 `sandboxPolicy`、来源标识、私有资源目录和目标占用状态。单文件模式还检查主文件、外部 `assets` 与外部 `evidence` 的路径重叠。新建转换或 `original` 二进制主文件时，`binaryExportIntents` 为当前调用和目标登记写入意图。
  - [export-paths.ts](../../src/host/export-paths.ts) 为本地发布绑定 DSH 工作区的物理路径。`workspace-write` 模式使用策略指定的根目录。根目录内的目标按相对路径拼接到物理根目录，逐段通过 `lstat` 检查符号链接，再核对宿主解析的目标路径。重叠检查使用绑定后的路径，回执使用宿主提供的显示路径。
  - 全 UTF-8 文本导出直接经 `ctx.fs.writeText` 发布（支持非 `LocalFileSystem` 远程工作区）；含二进制文件时要求 `LocalFileSystem` 并经 `host/binary-publication.ts` 同目录暂存与排他硬链接发布。未提交前失败回滚本次创建的文件与目录，无法清完时在错误 DTO 的 `residualPath` 记录残留路径。
  - 导出回执遵循 `export.schema.json`（含顶层版本根 `root`、`source` 与带可读 `message` 的 `notes`）。渲染文本在导出目标位于当前活跃工作目录内时优先显示工作区相对路径，主文件和同目录附属文件使用相对路径并标明实际大小；独立目录保留完整路径，证据入口是发布的清单。

演示稿的整篇文本导出沿用阅读中的重复图提示，墨迹合图按正文显示的图号导出一次。请求图片资产时，导出器根据重复图行的源块编号恢复各次出现的资源路由，HTML 和 Markdown 在各自幻灯片位置引用图片资产。[演示稿导出](../../src/pptx/pptx-export.ts)

导出对输入 URI 使用阅读端的版本与工作表名称绑定。`meta/ir.json`、`meta/report.json` 与单对象 `record.json` 可作为 JSON 导出来源。Word 的 [word-resource-export.ts](../../src/word/word-resource-export.ts) 按源图键关联对象记录与 `source.xml`，演示稿的 [extract.ts](../../src/export/producers/extract.ts) 在 `tables/` 下写入表格和图片证据。虚拟路径的 `meta/` 层级与实体包中 `assets/`、`evidence/` 的组织方式分别由资源投影与导出器处理。

启用 `evidence` 时，[export/index.ts](../../src/export/index.ts) 在 `evidence/report.json` 中写入导出来源、覆盖情况、告警和选择范围。`meta/ir.json` 的 Word JSON 导出保留源图中的候选表示。单一嵌入源在对象记录中提供 `payload.bin` 路由，`format="original"` 导出和证据包共用 [word-payload.ts](../../src/word/word-payload.ts) 的字节数与 SHA-256 验证。

[package.ts](../../src/export/package.ts) 的 `assetDelivery` 为回执和清单核对资产记录、相对文件与摘要。`assetCoverage` 分列可用和不可用记录，`assets.fileCount` 记录实际文件数，共用文件的多个对象分别计入来源记录。部分资产导出且存在资产清单时，文本标明未交付数和实际的 `assets.json` 路径。

目录回执的 `directory.path` 和可选的 `directory.mainFilePath` 分别是目录与主文件的完整路径。`files[].relativePath` 相对于所属目录。文本回执在目录下显示主文件的相对位置。
