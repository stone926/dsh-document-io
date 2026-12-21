# 导出与文件提交

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 统一查询导出、任务拆分与批次 | [host/query-export.ts](../../src/host/query-export.ts)、[host/query-args.ts](../../src/host/query-args.ts)、[export/outline.ts](../../src/export/outline.ts)、[export/types.ts](../../src/export/types.ts) | [export-query.test.js](../../test/export-query.test.js)、[query-compile.test.js](../../test/query-compile.test.js)、[export-contract.test.js](../../test/export-contract.test.js) |
| 能力矩阵、参数规划、资产收集与打包校验 | [export/capabilities.ts](../../src/export/capabilities.ts)、[export/plan.ts](../../src/export/plan.ts)、[export/assets.ts](../../src/export/assets.ts)、[export/package.ts](../../src/export/package.ts)、[export/index.ts](../../src/export/index.ts) | [export-contract.test.js](../../test/export-contract.test.js)、[export-service.test.js](../../test/export-service.test.js) |
| 四类 Producer 与格式辅助 | [export/producers/convert.ts](../../src/export/producers/convert.ts)、[export/producers/render.ts](../../src/export/producers/render.ts)、[export/producers/raw.ts](../../src/export/producers/raw.ts)、[export/producers/extract.ts](../../src/export/producers/extract.ts)、[portable-export.ts](../../src/portable-export.ts)、[portable-text.ts](../../src/portable-text.ts)、[office-conversion.ts](../../src/office/office-conversion.ts)、[ebook-export.ts](../../src/ebook/ebook-export.ts) | [export-contract.test.js](../../test/export-contract.test.js)、[ebook-export.test.js](../../test/ebook-export.test.js)、[document-selectors.test.js](../../test/document-selectors.test.js) |
| 宿主 `export` 工具、发布器与展示 | [host/export-tool.ts](../../src/host/export-tool.ts)、[host/export-publisher.ts](../../src/host/export-publisher.ts)、[host/export-paths.ts](../../src/host/export-paths.ts)、[host/binary-publication.ts](../../src/host/binary-publication.ts)、[presentation/export.ts](../../src/presentation/export.ts) | [export-publication.test.js](../../test/export-publication.test.js)、[export-query.test.js](../../test/export-query.test.js)、[adapter.test.js](../../test/adapter.test.js) |

## 支持格式与正交参数

`export` 的必填参数为 `query` 与 `format`，可选参数为 `output`、`dpi`、`assets`、`evidence`。`query` 的统一语法决定来源、内容层、计算来源、选区与呈现方式；`format` 和交付参数属于整次调用，所有字段与 `format` 都先于写盘校验，未声明字段被拒绝。原文件路径与 Level A 的 `docio://` 根 URI（文档根、版本根、嵌入文档根、基线根）可携带阶段；`docio://` 携带的 `recalculated/`、`hidden/`、`all/` 基线由查询执行器继承，显式冲突在绑定后拒绝。

- **内容层**：`visible`（默认）、`hidden`、`all` 适用于提取族格式 `text`、`markdown`、`html`、`json`、`csv`、`tsv`；工作簿 CSV/TSV 默认 `visible` 仅导出可见行列，并在存在隐藏/筛选行列时通过 `WORKSHEET_HIDDEN_ROWS_EXCLUDED` 提示，`all` 才合并可提取的可见与隐藏记录。
- **`pages`**：PDF 物理页、源幻灯片或 Word 布局页，使用与 `read` 相同的 `N`、`N-M`、`-M`、`N-` 逗号列表。PDF 源配合 `pages`（或单页阅读 URI）且 `format="pdf"` 时，[pdf-pages.ts](../../src/export/producers/pdf-pages.ts) 把所选物理页复制成一份 PDF；演示稿提取与 PNG 渲染也接受 `pages`。`csv`/`tsv`、`original`、`xml` 不接受 `pages`；除 `pdf` 外的 Office 转换导出整份文档，绑定来源后拒绝 `pages` 或 `range`；对非 PDF 源使用 `pdf` 转换时同样不能叠加 `pages`。
- **`range`**：工作表名、A1 地址、整行、整列，或同一阶段中以空白分隔的多个区域（支持绝对标记、隐式单可见表与 `range *`），由工作表引用解析器规范成选区。一个 `range` 中的多个区域分别成为独立任务；`range *` 单独使用，经 `access.worksheets` 枚举全部普通工作表（含隐藏与 `veryHidden`，跳过图表页）并各自成为任务；独立图表页可通过自身的图表地址导出。`range` 不能与 `original`、`xml` 或任何 Office 转换格式组合，也不能与 `pages` 同时出现。
- **`recalc`**：适用于 XLS 与 XLSX 工作簿，可用于 `xlsx`、`ods`、`pdf` 转换与 `text`、`markdown`、`html`、`json`、`csv`、`tsv` 提取，不能用于 `png`、`original`、`xml` 或其它 Office 转换；非工作簿来源在绑定时报错。[工作簿重算](../../src/xlsx/workbook-recalculator.ts) 保留源表达式与保存缓存，并合并 Office 引擎重算结果（`valueOrigin: "recalculated-file"`）；`docio://<alias>/recalculated/...` 地址继承重算来源。重算失败会报告失败，不会把保存值标作重算结果。
- **`outline`**：仅适用于 `text`、`markdown`、`html`、`json`，输出完整大纲且不输出窗口截断或导航提示；不能启用 `assets`（批次中任意一件含大纲即拒绝 `assets: true`）。`pages` 与大纲组合仅支持 PDF 和演示稿的页/幻灯片单元。
- **`dpi`**：24–600 的整数，仅用于 `png`，不要求当前对话模型具备图像输入能力。
- **`assets`、`evidence`**：单任务与批次的接受形态、位置与默认值见下文“三层分离提交”。

| 类别 | `format` | 合法单文件扩展名 | 输出语义与适用范围 |
| --- | --- | --- | --- |
| **文档转换（`convert`）** | `pdf`、`docx`、`odt`、`xlsx`、`ods`、`pptx`、`odp` | 与格式同名（`.pdf` 等） | 通过 `ctx.officeKit` 转换整份 Office 文档并校验容器与文件头（Word → `pdf`/`docx`/`odt`；Excel → `pdf`/`xlsx`/`ods`；PowerPoint → `pdf`/`pptx`/`odp`）；缺失字体记入 `notes`。PDF 源配合 `pages` 或单页阅读 URI 时，[pdf-pages.ts](../../src/export/producers/pdf-pages.ts) 使用 PDFium 在隔离进程中导入所选物理页并重新打开输出校验页数及可读性，结果带有文档级书签、签名、表单和跨页链接提示 |
| **结构提取（`extract`）** | `text`、`markdown`、`html`、`json`、`csv`、`tsv` | `.txt`、`.md`/`.markdown`、`.html`/`.htm`、`.json`、`.csv`、`.tsv` | 输出完整干净正文/结构（不向正文拼接诊断文本）；HTML 使用完整 HTML5 壳层；`csv`/`tsv` 适用于工作簿、单张工作表/选区或任意格式（含 Word、演示稿与电子书）的单张表格资源；电子书 `html` 输出离线多章 `index.html` + `chapters/*.html`；`outline` 的四种表示见下文 |
| **视觉渲染（`render`）** | `png` | `.png` | 经 `DocumentResources.renderBatch` 批量光栅化页图、幻灯片图、工作表区域图或导出图像叶（支持 `dpi` 24–600）；省略 `pages` 与 `range` 时在 `maxDocumentPages` 与 `maxArtifactBytes` 预算内渲染整篇或全部可见工作表；命名统一为 `page-0001.png`（PDF/Word/Excel 打印页）、`slide-0001.png`（PPT/PPTX）、`sheet-01[-range].png`（工作表区域）、`image.png`（单图叶）；不要求视觉模型路由 |
| **原始提取（`raw`）** | `original`、`xml` | `original`：源文档或嵌入对象实际扩展名；`xml`：`.xml` | `original` 对所有格式导出源文档、历史版本 `/versions/N/` 或嵌入文档 `/embedded/<name>/` 的原始字节；`xml` 导出 Word 对象的命名空间完整 `source.xml` 子树 |

- 工作表 CSV/TSV 的 `DELIMITED_FORMULA_LEGEND` 注记区分存储公式与重算值，重算值缺失时保留存储表达式。回执的 `representation` 对重算导出使用 `delimited-recalculated-values`。
- [圈注说明](../../src/office/outline-reading.ts) 在演示稿 Markdown 表格前和 HTML 表格的 `caption` 中标记位置。CSV 与 TSV 按单元格值编码。
- Office 图表的系列可通过表格资源导出 CSV 或 TSV。Word 使用图形对象地址，PowerPoint 使用幻灯片表格地址，Excel 使用工作表或选区下的图表地址。`exportDelimited` 编码已解析的系列列名、格式化值与空字段，证据中的 `valueOrigin` 标记缓存或单元格回退来源。Markdown 和 HTML 使用[图表阅读](../../src/office/chart-reading.ts)保留图题、显示列名、单位、缺失点和图表说明。
- `format="original"` 支持 DOCX、EPUB 的 `media/<K>.<ext>` 和 PPTX 的 `slides/<N>/media/<K>.<ext>`。`export/producers/media.ts` 按注册的部件名从固定版本的源 ZIP 读取一个成员，核对字节数、CRC 与 `image/media-containers.ts` 识别的格式，输出成员原字节。EPUB 媒体还核对提取时保存的 SHA-256。读出量受输入、制品和解压上限约束。

[PDF 文本导出](../../src/pdf/pdf-resources.ts) 根据来源映射中的生成原因，将图形说明里的页图路径换成导出资产路径或省略说明。原文中的路径按原值保留。[pdf-portable-text.ts](../../src/pdf/pdf-portable-text.ts) 按映射识别续行，拼回同一原生行、图内行或表格行。源文本、图内标签、文字顺序及样式可重建阅读行时，HTML 按记录的范围还原样式，Markdown 按同样的方式输出着重号和红字。其余文本按目标格式转义。[表格导出](../../src/pdf/pdf-portable-table.ts)核对单元格读值和跨度，复用[通用 HTML 表格](../../src/portable-text.ts)在两种格式中表达合并单元格和格内换行。右侧旁注按原行位置标记。PDF 与 Word 共用 [text-emphasis.ts](../../src/text-emphasis.ts) 的着重样式和位置。

[导出工具](../../src/host/export-tool.ts) 与阅读工具共用会话中的页图交付记录。导出结果按来源、版本、页码或幻灯片号以及默认渲染分辨率筛选需查看的图片，合并后按插件与附件服务中较小的单次图片数上限生成参数。导出范围内的内容告警保留在结果中。证据清单记录源告警，页图交付状态只进入本次工具的 `notes`。

[Word 的具名预览](../../src/word/word-render-portable.ts)使用绘图名称作为图片替代文字，图中文字或图片本身链接到对象详情。带独立解码错误的公式保留对象说明。[演示稿的图中标签](../../src/pptx/pptx-portable-details.ts)将窄行续读恢复为原有的逻辑行，Markdown 按行分隔，HTML 保留分栏和缩进。

[演示稿图形明细](../../src/pptx/pptx-portable-details.ts)通过页号与[生成标记](../../src/pptx/pptx-serializer.ts)定位同一页的连线和动画时序。Markdown 和 HTML 复用已发布的文字块，按逻辑行跳过正文已展示的图形部分，并将同一动作的续行合并。动画以 `details` 和预格式文本表示。完整进入图中且来源与文字核对一致的段落随图交付一次。原文中写出的资源地址按原文保留。`text` 导出沿用阅读资源的行序和入口。

[PPTX 句内小图](../../src/pptx/pptx-picture-gaps.ts)以 `source-inline-picture` 记录图文位置。[导出版面](../../src/portable-export.ts)按图片引用行匹配原标记，在 Markdown 句内插入资产链接，在 HTML 段落的对应位置插入随行高缩放的图片。

[表格图片导出](../../src/portable-export.ts)使用已登记的单元格图像区间替换阅读标记，图文混排格保留文字。双栏段落按源列生成 Markdown 表格或带列标题的 HTML 表格。整张表共用的裁切源图紧随对应表格。电子书父表递归带出子表图像，导出的 Markdown 和 HTML 按原单元格顺序呈现嵌套内容。

[portable-text.ts](../../src/portable-text.ts) 按围栏字符和长度识别反引号、波浪线代码块。Markdown 保留块内字符，块外按公式与行内标签规则处理转义。演示稿与图示生成的 Mermaid 围栏长于标签中最长的反引号串。便携 HTML 将完整围栏的正文转义到 `pre/code` 中。

## 查询任务、单件与批次

- **任务形成**：每个过滤后来源的每条独立分支形成一个导出任务，任务顺序与查询分支顺序、来源展开顺序（路径词 → 花括号枚举/序列 → 字符类/通配匹配的码点序）以及右侧分组对逐页/逐区域输入展开的顺序一致；同来源列表的排除词在形成任务前过滤来源。同一路径词上显式写出的不同分支各自保留任务，即使来源相同。一个 `range` 阶段的多个区域分别形成任务；`range *` 在批次规划中通过 `access.worksheets` 解析为每个普通工作表一个任务。一次 `pages` 阶段对同一来源形成一个页集合任务，由对应生产器决定合并 PDF 或逐页 PNG。有限 `pages` 区间在导出任务规划时按该来源实际页数截断超出末页的部分；起点越界使本次导出失败。
- **单任务判定**：仅当任务数、编译分支数与正项路径词数都为 1、AST 中没有任何分组、来源表达式不是模式（Glob、字符类、花括号/序列均按模式处理）、至多一个显式 `range` 区域且不是 `range *` 时，沿用单任务的单文件/目录交付。精确字面路径或精确 `docio://` URI 加单个页集合、单个工作表/区域属于此类；排除词只过滤来源，不计入正项路径词数、分支数或分组，也不单独触发批次。
- **批次判定**：Glob、字符类、花括号/序列、多路径词、`;`、括号分组、多个 `range` 区域或 `range *` 都使用批次目录，即使最终只匹配或只产生一个任务。一个 `output` 文件名路径在批次中会在写入前以 `INVALID_ARGS` 拒绝；批次始终写入新目录，不覆盖已有目录。
- **批次目录与条目**：`output` 给出时作为批次根目录（相对调用工作目录解析）；省略时在调用工作区 `.agents/docio/export/` 下新建 `<首个来源名>-<uuid>` 目录。每个任务占据根目录下的 `0001-<stem>/`、`0002-<stem>/` 等条目目录：四位序号从 1 开始，`stem` 是清理后的来源名（`docio://` 取挂载别名，普通路径取文件名；非法字符替换为 `_`、末尾点与空格去除、截断至 100 字符、Windows 保留设备名前置 `_`）。条目内沿用既有主文件名、相对引用、`assets/` 与 `evidence/` 布局。
- **批次清单**：根目录写入 `manifest.json`，结构为 `{ kind: "docio-export-batch", schemaVersion: 1, query, format, directory, count, tasks }`。每项任务记录 `index`（从 1 起）、`entry`、`directory`、`source`（`id`、`path`、`displayPath`、`queryPath`、`format`、`mount`、`locationKind`、`version`、`versionRoot`、`hostVersion`）、`presentation`（`content`、`recalc`、`outline`、可选 `pages`、`range`）、`selection`、`representation`、`mainFiles`、`files`（相对条目目录，含 `assets/…` 与 `evidence/…`）、`status: "complete"`、`options`（`dpi`、`assets`、`evidence`）与 `notes`。清单与每件 `evidence/manifest.json`（启用证据时）并存。
- **批次回执**：`docio-export` 的 `delivery: "batch"`，含 `status`（`complete` 或 `partial-assets`）、`format`、`category`、`representation: "batch-directory"`、`selection`（规范查询）、聚合的 `coverage`、去重后的 `notes` 与 `batch { directory, manifestPath, count, tasks[] }`。每项 `batch.tasks[]` 含 `index`、`entry`、`directory`、`source`（显示路径）、`format`、`selection`、`mainFile`、`status` 及适用的 `recalculated`、`pageCount`、`dpi`。模型可见回执为 `Exported <format> batch · N tasks · <directory>`、`Manifest: <path>`、最多 8 个条目名（其余 `+N more`）和注记。
- **批次 `assets`/`evidence`**：只接受布尔值；路径字符串在规划阶段以 `INVALID_ARGS` 拒绝，`assets: true` 与含大纲的批次冲突。`assets` 默认按件沿用格式默认值（非 PDF 的 markdown/html 为开，大纲件为关），`evidence` 默认关；二者都位于各自条目目录内。
- **提交与回滚**：批次先解析所有任务与区域（含 `range *` 的工作表枚举），再对批次根做授权与冲突预检（不得位于工作区私有资源目录内、不得替换来源、`workspace-write` 下不得越出根、不得已存在）；随后在不写入的前提下准备并验证全部条目、逐项验证来源版本，并核算整批制品字节（`maxArtifactBytes`）。全部通过后才排他创建批次目录、逐件调用 `publishExport` 并写入根 `manifest.json`。准备阶段任一失败都不会创建目录；发布中失败会清理本次已发布条目、清单和（本地提供方的）批次目录，无法清理完时在错误 DTO 的 `residualPath` 记录残留路径。任何已有目标都不覆盖；新产物不纳入本次输入。

## 大纲导出

[outline.ts](../../src/export/outline.ts) 的 `prepareOutlineExport` 为 `outline` 分支生成完整大纲，复用 `readNavigation` 的冻结阅读与 `createOutlineEntries` 的条目扫描（全范围、无窗口截断），条目为 `{ line, level, anchor, text }`：`line` 是源锚点行号，`anchor` 为 `L<line>`，`level` 取自文本开头的 Markdown `#` 数量（其它条目为 1），`text` 是完整未截断条目文字。不输出 `Next:`、无标题提示、导航命令或窗口提示。

| 格式 | 主产物 |
| --- | --- |
| `text` | 每行 `源行号: 条目全文`，末尾换行 |
| `markdown` | 每个条目写 `<a id="L行号"></a>`，随后原样输出以 `#` 开头的标题行，其它条目写为 `- 条目全文`；空大纲为空文件 |
| `html` | `<!doctype html>` 壳层；标题条目输出 `<hN id="L行号" data-line="行号">内容</hN>`，其它条目输出 `<p id="L行号" data-line="行号" data-level="级别" class="docio-outline-entry">内容</p>` |
| `json` | `{ kind: "docio-outline", source, selection, entries }`，`entries[]` 为上述 `{ line, level, anchor, text }` |

- `pages` 与大纲组合时，`frozen.units` 必须是 `page` 或 `slide`（PDF、演示稿），否则以 `PAGE_TEXT_UNAVAILABLE` 拒绝；只保留锚点跨度落入所选页/幻灯片的条目。
- 选择的描述文本为 `whole document`、`pages …` 或 `range …`，写入回执 `selection` 与清单任务的 `selection`。`evidence` 打开时额外写入 `outline.json`（与 JSON 主产物同构）。
- 大纲导出固定禁用 `assets`；大纲可与全文导出混合成一个批次，每个条目独立决定呈现并在清单的 `presentation.outline` 中记录。`outline | rg` 不属于导出能力：`rg` 阶段在编译期即被 `export` 拒绝。
- 与普通提取相同，`outline` 也受内容层与重算阶段的已校验组合约束；源格式不受 `outline` 限制（`docio://`、Word、演示稿、工作簿、PDF、电子书均可投影）。

## 单一 `output` 判定与三层分离提交

以下规则适用于单任务交付；批次始终使用上一节的目录与清单规则。

- **`output` 形态推断（`src/export/plan.ts`）**：
  - 末尾带 `/` 或 `\`（如 `spec.md/`）判定为目录（`delivery: "directory"`）；
  - 无尾斜杠且末尾扩展名属于当前 `format` 合法单文件扩展名集合时判定为单文件（`delivery: "file"`）；若实际产生多个主文件（如多页 `png`、多章电子书 `html`），在写盘前以 `INVALID_ARGS` 拒绝；
  - 其余无尾斜杠路径（无扩展名或非当前格式合法扩展名）推测为目录；
  - 省略 `output` 时托管在工作区 `.agents/docio/export/` 下：非 PDF 的 `markdown`/`html`（未显式关闭 `assets`）、多主文件、含实际资产或开启 `evidence` 时分配托管目录，其余分配托管单文件。
- **主产物 / 纯媒体资产 / 审计证据三层分离**：
  - **`assets`（`boolean | string`，仅 `text`/`markdown`/`html`/`json`）**：单任务单文件输出时须显式传独立目录路径（不传或 `false` 则不导出，传 `true` 报 `INVALID_ARGS`），主文档自动计算相对路径链接；单任务目录或省略 `output` 时只接受布尔开关（非 PDF 的 `markdown`/`html` 默认 `true`，`text`/`json` 与 PDF 默认 `false`），存放于 `<output>/assets`；资产目录只放纯媒体文件（统一 1-based `image-001.<ext>` 并按 SHA-256 去重；无图时不建空目录）。批次只接受布尔值并逐件使用 `<entry>/assets`。
  - **`evidence`（`boolean | string`，全格式通用）**：单任务单文件输出时须显式传独立目录路径（不传或 `false` 则不产出，传 `true` 报 `INVALID_ARGS`）；单任务目录或省略 `output` 时只接受布尔开关（默认 `false`），存放于 `<output>/evidence`。`evidence` 目录收纳唯一的 `manifest.json`（含去重后的公开告警，单文件模式 `files[0].relativePath` 为文件名）、`assets.json`（存在资产记录时，含按实际媒体类型记录的 `mediaType`）及格式专属取证 JSON（如 `source-map.json`、`page-index.json`、`raw.json`、`issues.json`、`coverage.json`、`semantics.json`、`ebook-chapters.json`、Word `objects/...` 与 `reading.txt` 等）；Word 开启 `evidence` 时，正文中随包提供的对象证据引用重写为指向 `evidence` 目录的相对路径。批次逐件使用 `<entry>/evidence`，同时根目录始终有批次 `manifest.json`。
- **发布、权限与回滚**
  - [export-publisher.ts](../../src/host/export-publisher.ts) 校验 `sandboxPolicy`、来源标识、私有资源目录和目标占用状态。单文件模式还检查主文件、外部 `assets` 与外部 `evidence` 的路径重叠。新建转换或 `original` 二进制主文件时，`binaryExportIntents` 为当前调用和目标登记写入意图。
  - [export-paths.ts](../../src/host/export-paths.ts) 为本地发布绑定 DSH 工作区的物理路径。`workspace-write` 模式使用策略指定的根目录。根目录内的目标按相对路径拼接到物理根目录，逐段通过 `lstat` 检查符号链接，再核对宿主解析的目标路径。重叠检查使用绑定后的路径，回执使用宿主提供的显示路径。
  - 全 UTF-8 文本导出直接经 `ctx.fs.writeText` 发布（支持非 `LocalFileSystem` 远程工作区）；含二进制文件时要求 `LocalFileSystem` 并经 [host/binary-publication.ts](../../src/host/binary-publication.ts) 同目录暂存与排他硬链接发布。未提交前失败回滚本次创建的文件与目录，无法清完时在错误 DTO 的 `residualPath` 记录残留路径。
  - 导出回执遵循 `export.schema.json`。单任务目录回执写一次输出目录绝对路径，主文件和同目录附属文件使用相对路径并标明实际大小。独立目录保留完整路径，证据入口是发布的清单。批次回执与清单结构见上一节。

演示稿的整篇文本导出沿用阅读中的重复图提示，墨迹合图按正文显示的图号导出一次。请求图片资产时，导出器根据重复图行的源块编号恢复各次出现的资源路由，HTML 和 Markdown 在各自幻灯片位置引用图片资产。[演示稿导出](../../src/pptx/pptx-export.ts)

导出对输入 URI 使用阅读端的版本与工作表名称绑定。`meta/ir.json`、`meta/report.json` 与单对象 `record.json` 可作为 JSON 导出来源。Word 的 [word-resource-export.ts](../../src/word/word-resource-export.ts) 按源图键关联对象记录与 `source.xml`，演示稿的 [extract.ts](../../src/export/producers/extract.ts) 在 `tables/` 下写入表格和图片证据。虚拟路径的 `meta/` 层级与实体包中 `assets/`、`evidence/` 的组织方式分别由资源投影与导出器处理。

启用 `evidence` 时，[export/index.ts](../../src/export/index.ts) 在 `evidence/report.json` 中写入导出来源、覆盖情况、告警和选择范围。`meta/ir.json` 的 Word JSON 导出保留源图中的候选表示。单一嵌入源在对象记录中提供 `payload.bin` 路由，`format="original"` 导出和证据包共用 [word-payload.ts](../../src/word/word-payload.ts) 的字节数与 SHA-256 验证。

[package.ts](../../src/export/package.ts) 的 `assetDelivery` 为回执和清单核对资产记录、相对文件与摘要。`assetCoverage` 分列可用和不可用记录，`assets.fileCount` 记录实际文件数，共用文件的多个对象分别计入来源记录。部分资产导出且存在资产清单时，文本标明未交付数和实际的 `assets.json` 路径。

目录回执的 `directory.path` 和可选的 `directory.mainFilePath` 分别是目录与主文件的完整路径。`files[].relativePath` 相对于所属目录。文本回执在目录下显示主文件的相对位置。
