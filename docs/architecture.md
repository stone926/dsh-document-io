# 架构导航

本文档是 `dsh-document-io` 当前实现的客观事实总览与模块代码索引。产品设计原则与取舍见 [设计文档](design.md)。

## 主调用链路

```text
DSH read → host/read-tool.ts → host/query-read.ts
  ├─ query/compile.ts 解析、规范化与阶段/工具校验
  ├─ query/sources.ts → query/tasks.ts 路径、Glob、字符类、花括号与排除展开，冻结有序任务
  ├─ query/plan.ts → 逐分支 ViewPlan → host/read-execute.ts（单分支管线）
  │    ├─ 普通文本 → host/text-resource.ts → DSH fs 的 UTF-8 行流
  │    └─ 文档文本 → WorkspaceServices → DocumentService → DocumentResources
  │                    ↕ ResourceRegistry / Worker / OfficeKit
  │                    → 版本化正文、页、工作表或明细资源
  ├─ 分组 ViewResult → presentation/view.ts 渲染与会话交付确认
  └─ query/cursor.ts 保存不透明续读检查点

DSH read_image → host/image-tool.ts → host/query-image.ts
  ├─ 普通图片 → 宿主图片工具（单图调用）
  └─ 文档图片 → WorkspaceServices.renderResources → ctx.attachments → docio-image

DSH export → host/export-tool.ts → host/query-export.ts
  ├─ 单任务 → host/export-publisher.ts → 文件/目录提交
  └─ 批次 → export/outline.ts 等生产器 → 逐件发布 + manifest.json
```

二进制 Office 的普通读取在插件内完成。[DOC](../src/doc/doc-binary-graph.ts) 由字符片段和格式记录构建 Word 源图，OfficeArt 编组按锚点保存几何记录。[组合图阅读](../src/word/word-drawing-reading.ts) 按相对位置组织标签、图像和几何摘要，示意图由 Word 线程按请求生成，[PPT](../src/pptx/ppt-binary-reader.ts) 由活动幻灯片和形状构建页面，[XLS](../src/xlsx/biff-workbook.ts) 由工作簿流与工作表子流生成稀疏单元格。OfficeKit 处理请求的版面、整页或区域渲染、Office 格式转换和重算。原稿、保存预览与引擎生成的结果各自记录来源。

在 DSH `0.3.0-rc.3` 中，[mount.ts](../src/host/mount.ts) 按作用域注册工具定义。宿主通过 `ToolStep` 捕获模型步骤的工具声明，`read` 的 `guidance` 随定义注册和释放。

[guidance.ts](../src/presentation/guidance.ts) 提供 DSH 的共享查询引导、工具说明和参数示例。读数、图片和导出回执共用 [note-policy.ts](../src/presentation/note-policy.ts) 的告警语义与 [note-lines.ts](../src/presentation/note-lines.ts) 的提示渲染。单元位置、原因和后续动作分开处理，同一窗口的读图建议合并为一组可直接使用的页码。阅读与导出按同一会话的来源、版本、页图和分辨率记录筛选所需页码。公开续读使用 [cursor.ts](../src/query/cursor.ts) 的不透明游标；检查点保存规范查询、冻结来源身份与版本、任务位置和上一窗口的 `limit`，在恢复时重新编译并核验来源。

`src/view/intervals.ts` 解析 `lines` 与 `pages` 的编号区间，并提供按来源页数截断闭合区间末端的页码工具。文本视图在获取资源总页数后展开页码；[host/page-range.ts](../src/host/page-range.ts) 在 `read_image` 与 `export` 的任务规划阶段为绑定来源取得页数并截断有限页区间，起点越界仍保留页越界错误。图片和导出通过 `src/view/pages.ts` 对已知页码和延伸至末页的区间做有界展开。

[数学符号搜索](../src/view/search-math.ts) 与 Office 公式、演示稿上下限共用符号表。转置和负指数可用上下标字形、下划线与脱字符检索，命中沿用显示行号和位置。[课件代码块](../src/pptx/pptx-code-reading.ts) 按同一形状内的连续段落恢复缩进与代码边界。文档表格的[短列阅读](../src/table-records.ts)按行号描述数据和连续空位，来源位置保留行范围。

`src/query/` 将路径、分组、呈现、选区、检索与上下文编译为有类型的计划与有序任务：[compile.ts](../src/query/compile.ts) 解析 AST、展开分组并校验阶段顺序与工具能力，[sources.ts](../src/query/sources.ts) 展开来源，[tasks.ts](../src/query/tasks.ts) 去重并冻结任务，[plan.ts](../src/query/plan.ts) 生成逐分支 `ViewPlan`，[format.ts](../src/query/format.ts) 输出规范查询，[cursor.ts](../src/query/cursor.ts) 管理续读检查点。`rg` 的 `-F`/`-i`/`-Fi`/`--raw`、`-A`/`-B`/`-C` 与 `--field` 绑定到 `ViewPlan` 的匹配器，`outline | rg` 在投影后的大纲条目上检索。`xlsx/workbook-view.ts` 在绑定工作簿版本后解析多区域选区，`xlsx/xlsx-areas.ts` 在 Worker 中按稀疏内容确定整行和整列的边界。公开 `read` 统一经 [view-window.ts](../src/presentation/view-window.ts) 生成分组 `docio-view` 序列窗口，`src/presentation/` 负责窗口预算与渲染。单叶和分组窗口共用版本化的 `Base`。展示地址经相同工具的容器解析核对，分组保留各叶行号和跨页注记。会话披露按挂载、版本、来源层和可见性隔离。宿主返回文本经交付清单核对，图片按实际附件和 DPI 记账。[图片说明](../src/office/object-caption.ts) 筛选标题、替代文字和形状名称，随图片地址进入阅读、搜索和导出。幻灯片的[公式图片](../src/pptx/pptx-latex-pictures.ts)经图片说明和本地对象标签双重核对，数学内容可投影到正文、关系图、时序目标和表格单元格，保存的图片沿用该页原始图号。[工作表图像](../src/xlsx/worksheet-images.ts) 将图片绑定到单元格或锚定区域。[附件编码](../src/image/attachment-image-encoder.ts) 为有透明区域的静态图按边缘笔画的明暗选择阅读底色，图像回执记录合成所用的背景。普通文本每次打开当前文件，续读游标在冻结来源后按保存的位置读取；首次文件状态查询提供宿主写入保护所需的观察记录。文档对象使用带版本的 `docio://` 地址。`DocumentResources` 按需回调 `DocumentService.derive` 和 `render`。

[阅读合同](../src/read-contracts.ts) 为原生与 PTC 注册同一个文本结果 schema。公开 `read` 始终返回 `docio-view`：顶层含 `path`、`query`、`mode`、必要时统一的 `find`、`hints`、`notes`、`groups`、带 `group` 的 `lines` 和 `window`；每组带 `file_path`、`totalLines`、`mode`、`find`、`outline`、`source`、`query` 或 `error`。`window.next` 是 `{resume}` 或 `null`。单分支管线的 `docio-text`、`docio-search` 与 `docio-outline` 形态由 `contracts.ts` 校验，再由 `query-read.ts` 组装为分组结果。分组行与结构化告警按 `group` 关联当前窗口的资源描述。图像沿用同一渲染和授权管线；多源结果附 `sources`；程序绑定收到多张图时，[总览投影](../src/image/overview.ts) 在附件编码线程内生成带位置标签的单张图片，`panels` 记录各原图地址。

[导出合同](../src/export-contracts.ts) 与阅读合同复用来源和告警结构。单任务沿用文件或目录回执；批次使用 `delivery: "batch"`，在批次根写入 `manifest.json`，回执记录目录、清单、任务数及紧凑任务摘要。[outline.ts](../src/export/outline.ts) 将冻结大纲投影为 text、markdown、html、json 四种完整结构。宿主 SDK 展开一个导出对象，发布器按交付类型核验回执后写入文件。阅读版本中的恢复模式也用于演示稿搜索、电子书大纲和 PDF 版面投影。

DSH 网页端通过 [client/index.ts](../src/client/index.ts) 注册 `read` 的展示组件。文本由原生阅读卡片展示，[read-card.ts](../src/presentation/read-card.ts) 将分组窗口投影为单调递增的卡片行号，同时保留各行的组内局部行号。带图片的成功结果复用原生图片行和会话图库。

[配置页面](../src/client/settings/page.tsx) 通过 `plugins.row.config` 注册到 `dsh-document-io#document-io`。宿主的 [可编辑配置](../src/host/live-config.ts) 从 [配置定义](../src/config.ts) 派生，DSH 负责修订号校验和持久化。[AdapterRuntime](../src/host/adapter-runtime.ts) 在工具执行期间持有一组服务和参数。配置更新和服务释放流程见[宿主接入](modules/host-contracts.md)。

## 模块快速导航

| 模块 | 文档 | 核心职责 | 主要源码入口 |
| --- | --- | --- | --- |
| 统一查询编译与执行 | [host-contracts.md](modules/host-contracts.md)、[resources-and-reading.md](modules/resources-and-reading.md) | 词法与语法、规范格式、分组展开与阶段校验、路径/Glob/字符类/花括号与排除/`docio://` 展开、任务冻结、逐分支 `ViewPlan`、不透明续读游标、按工具交付 | `src/query/`（`syntax-types`, `lexer`, `parser`, `format`, `compile`, `path-pattern`, `path-exclusions`, `sources`, `tasks`, `plan`, `cursor`）, `src/host/query-args.ts`, `src/host/query-read.ts`, `src/host/read-execute.ts`, `src/host/query-image.ts`, `src/host/query-export.ts`, `src/export/outline.ts` |
| 宿主接入、配置与展示 | [host-contracts.md](modules/host-contracts.md) | 统一 `Config` 与默认值、agent scope 工具覆写、参数与权限校验、写保护、分组窗口规划、搜索/大纲渲染、输入输出合同 | `src/index.ts`, `src/config.ts`, `src/tool-registry.ts`, `src/host/`, `src/presentation/`, `src/resource-uri.ts`, `src/contracts.ts` |
| 资源、阅读视图与交付窗口 | [resources-and-reading.md](modules/resources-and-reading.md) | 稳定别名与版本化挂载、阅读事实（告警/引用/单元）、统一目录/问题账本/单行源映射、PDF 原生整篇与单页提取、搜索与大纲、叶投影 | `src/document-resources.ts`, `src/resource-binding.ts`, `src/view/`, `src/resource-window.ts`, `src/resource-index.ts`, `src/resource-projection.ts`, `src/reading-facts.ts`, `src/pdf/` |
| 存储、服务与生命周期 | [storage-and-lifecycle.md](modules/storage-and-lifecycle.md) | Workspace 服务实例、只读快照、SingleFlight、LRU 缓存、跨进程锁、内容寻址 payload 树与内存解码缓存 | `src/workspace-services.ts`, `src/document-service.ts`, `src/document-render-service.ts`, `src/pdf/pdf-document-service.ts`, `src/module-digest.ts`, `src/resource-registry.ts`, `src/resource-payloads.ts`, `src/decoded-states.ts`, `src/cache.ts`, `src/paths.ts`, `src/addressed-files.ts`, `src/stored-text.ts` |
| Office 结构提取与子进程 | [worker-and-parsing.md](modules/worker-and-parsing.md) | Node 子进程监督与 JSONL 协议、CFB 校验、PPT/PPTX 全文与按页原生解析、嵌入对象 | `src/worker-supervisor.ts`, `src/worker-termination.ts`, `src/node-worker-launch.ts`, `src/node-worker-server.ts`, `src/office-worker.ts`, `src/office/`, `src/pptx/`, `src/doc/`, `src/cfb/` |
| Word 源图、投影与恢复 | [word-source-graph.md](modules/word-source-graph.md) | DOCX 流式构图、DOC 二进制正文与多故事解析、字段与图片定位、JSONL 源图存储、语义投影、按需证据窗口与布局页 | `src/word-worker.ts`, `src/word/`, `src/doc/` |
| 数学公式与符号解码 | [math-readability.md](modules/math-readability.md) | OMML/EQ/MTEF/AxMath 转 LaTeX、可读性整理、字体绑定符号与 PUA 候选排序规则 | `src/office/office-math-*.ts`, `src/word/word-omml*.ts`, `src/word/word-eq*.ts`, `src/word/word-mtef*.ts`, `src/word/word-axmath.ts`, `src/font/` |
| 工作簿与文档表格 | [workbooks-and-grids.md](modules/workbooks-and-grids.md) | 稀疏 XLSX 与原生 BIFF5/BIFF8 Worker 解析、批注与绘图、图表序列与缓存核验、单元格坐标记录、合并扫描、规范工作表/范围路由与重算 | `src/xlsx-worker.ts`, `src/xlsx/biff-workbook.ts`, `src/xlsx/`, `src/selection.ts`, `src/grid.ts`, `src/cell-records.ts`, `src/table-records.ts`, `src/merge-sweep.ts` |
| 电子书阅读 | [ebooks.md](modules/ebooks.md) | EPUB/AZW3/MOBI 解析线程复用、逐章压缩与共享样式索引、静态 CSS、Ruby、MathML、排版与数据表、图文和媒体、字体解混淆、压缩证据块、离线 HTML 导出 | `src/ebook-worker.ts`, `src/ebook/`, `src/node-document-jobs.ts` |
| 图片与 Office 渲染路径 | [images-and-office.md](modules/images-and-office.md) | 图像查询与多源批次、PDFium 单页与批量页图渲染及字体回退、Sharp 按需图像编码、Windows GDI+ / 跨平台 SVG 图元渲染、`ctx.officeKit` 适配与格式转换 | `src/host/query-image.ts`, `src/pdf/pdfium-*.ts`, `src/image/`, `src/office/office-gdi*.ts`, `src/office/office-metafile*.ts`, `src/office/office-host.ts`, `src/office/office-package-validation.ts`, `src/office/office-conversion.ts`, `src/office/office-pdf-adapter.ts`, `src/office/office-range-renderer.ts`, `src/office/office-slide-renderer.ts` |
| 导出与文件提交 | [exports.md](modules/exports.md) | 声明式导出能力矩阵与四阶段管线（转换/渲染/原始/提取）、统一查询导出与批次（`0001-<stem>/`、`manifest.json`）、完整大纲导出、单一 `output` 单文件与目录交付、纯媒体 `assets` 与 `evidence` 三层物理分离、排他原子提交与远程纯文本支持 | `src/host/query-export.ts`, `src/export/`, `src/export/outline.ts`, `src/portable-export.ts`, `src/portable-text.ts`, `src/export-options.ts`, `src/office/office-export.ts`, `src/host/export-tool.ts`, `src/host/export-publisher.ts`, `src/host/export-paths.ts` |
| 输入校验与错误语义 | [validation-and-errors.md](modules/validation-and-errors.md) | 容器探测、产物协议校验、内存耗尽与预算区分、宿主单行错误归一化与恢复提示 | `src/cfb/cfb-directory.ts`, `src/validate-result.ts`, `src/pdf/validate-pdf-result.ts`, `src/errors.ts`, `src/office/office-errors.ts`, `src/host/errors.ts`, `src/presentation/error.ts` |
| 启动与插件入口 | [initialization.md](modules/initialization.md) | 插件加载、配置派生与服务初始化入口 | `src/index.ts` |
| 开发验证与发布边界 | [development-and-packaging.md](modules/development-and-packaging.md) | 构建模式、包内容清单、测试命令与语料审计 | `package.json`, `scripts/`, `test/` |

## 跨格式共享基础设施

- **配置与预算**：[config.ts](../src/config.ts) 集中定义 `Config`、`DEFAULT_CONFIG`、`resolveConfig` 与 `resolveWorkerHeapMb`。
- **统一查询**：[syntax-types.ts](../src/query/syntax-types.ts) 定义 AST、词法片段、来源列表/排除词、搜索选项与带字符范围的错误；[lexer.ts](../src/query/lexer.ts) 保留每个路径片段的引号、原拼写与范围；[parser.ts](../src/query/parser.ts) 生成优先级与分组；[format.ts](../src/query/format.ts) 生成可往返的规范查询；[compile.ts](../src/query/compile.ts) 展开有序分支并校验阶段、工具与静态参数；[path-pattern.ts](../src/query/path-pattern.ts) 解析字符类、花括号枚举/序列与段匹配模式；[path-exclusions.ts](../src/query/path-exclusions.ts) 校验并编译每来源列表的排除模式；[sources.ts](../src/query/sources.ts) 展开路径、Glob、字符类、花括号与 URI，并在冻结来源前应用排除过滤；[tasks.ts](../src/query/tasks.ts) 按来源列表去重并冻结任务；[plan.ts](../src/query/plan.ts) 生成 `ViewPlan`；[cursor.ts](../src/query/cursor.ts) 保存进程内续读检查点。
- **后端指纹**：[module-digest.ts](../src/module-digest.ts) 按解析或渲染后端选择 Worker 入口与开发构建模块，计算实现摘要。各后端将摘要与对应的映射资源、依赖或处理参数组合为指纹。
- **格式与路由**：[document-formats.ts](../src/document-formats.ts) 统一格式判定；[resource-uri.ts](../src/resource-uri.ts) 统一 `docio://` 路由解析、默认叶与阅读层、`meta/` 证据层的语法。[resource-report.ts](../src/resource-report.ts) 组合源摘要、覆盖、问题及格式专属记录。[resource-index.ts](../src/resource-index.ts) 与 [outline.ts](../src/view/outline.ts) 共用物理页和幻灯片的标题提取。
- **字体与符号**：`font/font-sfnt.ts`（SFNT/TTC/WOFF/WOFF2 解析）、`font/font-charset.ts`（字符集与跨区域别名）、`font/font-catalog.ts`（跨平台系统/用户字体索引）、`font/font-theme.ts`（DrawingML 主题字体）、`font/symbol-maps.ts`（锁定符号编码表）、`font/font-pua.ts` 与 `font/font-pua-policy.ts`（嵌入字面、名义映射与候选消歧）。`recovery-policy.ts` 记录请求的恢复模式与决策性质。阅读配方将模式绑定到具体文档版本，搜索、续读与阅读导出使用该版本的投影。
- **嵌入绘图**　Word 和 PowerPoint 从[程序标识](../src/office/object-caption.ts)取预览名称。已绑定的完整图可附带[图中标签](../src/office/office-preview-labels.ts)，文字从图元坐标恢复。搜索和导出沿用这一组标签，预览图和对象记录仍可分别定位。
- **幻灯片中的图文与着色**　[矢量图文字](../src/office/office-emf-reading.ts)按裁剪框与基线定位图内段落、插图和算式。[着色行](../src/office/office-row-colors.ts)按同一文本框中的列表层级或图中的段落区分常规配色和局部着色。
- **表格与阅读语义**：[文字高亮](../src/office/office-highlights.ts)、[续行](../src/office/inline-flow.ts)、`table-semantics.ts`、`reading-semantics.ts`、`grid.ts`、`cell-records.ts`、`table-records.ts`、`merge-sweep.ts`。
- **图像容器与编码**：`image/sharp-runtime.ts`、`image/original-image.ts`、`image/image-delivery.ts`、`office/office-static-image.ts`、`office/office-bitmap.ts`、`office/office-gdiplus.ts`、`office/office-metafile-svg.ts`。
- **底层容器与压缩**：`zip-inflate.ts`、`xlsx/xlsx-zip.ts`、`opc-paths.ts`、`cfb/cfb-file.ts`、`cfb/cfb-directory.ts`、`xml-types.ts`（XML 错误接口）、`xml-feed.ts`、`stored-text.ts`、`bounded-tasks.ts`。

电子书以 [MathML 结构](../src/ebook/ebook-mathml.ts)表达公式，[版面判别](../src/ebook/ebook-layout.ts)区分正文容器、对齐等式与数据表。[图文标记](../src/ebook/ebook-visual.ts)保留图像说明、SVG 标签和行内符号，[资源核对](../src/ebook/ebook-figure-marks.ts)按标记位置关联图像可用性。电子书正文和章节证据由 [ebook-packing.ts](../src/ebook/ebook-packing.ts) 分块保存，资源登记时通过 [ebook-evidence-store.ts](../src/ebook/ebook-evidence-store.ts) 并行压缩并按序生成检查点。跨表搜索由 [workbook-resources.ts](../src/xlsx/workbook-resources.ts) 批量冻结单表证据。PDF 结构记录由 [pdf-native-structure.ts](../src/pdf/pdf-native-structure.ts) 读取，书签和位图清单绑定到物理页。提取位图时按原图流核对[软蒙版和底色](../src/pdf/pdf-native-raster-mask.ts)，保存直通透明度。[批注定位](../src/pdf/pdf-native-annotation-anchors.ts)与正文共用文字替换和裁剪坐标，页级及整篇字段按选区提供引文。附件通过 [pdf-attachment-resources.ts](../src/pdf/pdf-attachment-resources.ts) 按需挂载，跨格式批注和链接搜索通过 [document-fields.ts](../src/document-fields.ts) 定位。PDF 翻页在单次读取内共享输入快照，连续单页任务按源摘要短时复用交叉引用与页树索引。[字体符号](../src/font/symbol-maps.ts)在阅读文本中用 `[unknown symbol]` 标示未解码字符，字形编码保存在源证据中。PDF 文字投影将字体编码、字形几何与绘图路径分别作为证据，按基线对齐程序行号，通过[闭合网格](../src/pdf/pdf-native-ruled-geometry.ts)定位单元格和跨列文字，并标记文字间的矢量图形。[图内阅读](../src/pdf/pdf-native-diagrams.ts)按照节点、端点、箭头及栏线组织局部层级与标签，校验时按原文区间重建各行。[PDF 文本导出](../src/pdf/pdf-portable-text.ts)按来源映射拼合续行，复用[表格渲染](../src/portable-text.ts)保留行列跨度。[公式行](../src/pdf/pdf-native-math-rows.ts)按分数线和数学基线重组上下排列的文字。[文字对比度](../src/pdf/pdfium-engine-contrast.ts)按需核对合成画面，确认整行白底白字后归入隐藏内容。[数学定界符](../src/pdf/pdf-native-math-brace.ts)按内嵌字体变体、轮廓及成对弧线定位。实心方块、圆点和右单引号通过[字体轮廓](../src/pdf/pdf-native-truetype-marks.ts)、字宽和绘制尺寸核对。简单字体的码宽异常由 [TrueType 字形核对](../src/pdf/pdf-native-truetype.ts) 逐码处理。[字形绑定](../src/pdf/pdf-native-declaration-glyphs.ts) 对连续空格合并的文字对象核对完整读值与绘制顺序。[着重号绑定](../src/pdf/pdf-native-emphasis.ts) 将经轮廓和位置核实的独立墨点关联到正文字符，阅读样式和源声明分别保留修饰范围与绘制证据。Word 将 [VML 组合图](../src/word/word-vml-layout.ts) 和 DOC 组合图映射到局部坐标，按[图注分区](../src/word/word-drawing-panels.ts)与[坐标轴标签](../src/word/word-drawing-axes.ts)组织阅读。Word 的[独立形状](../src/word/word-simple-shapes.ts)、DOC 组合图和演示稿动画共用[线段方向说明](../src/office/shape-connections.ts)。Word 共用行内样式投影，整段或整张表的统一文字颜色在阅读行首或表格标题标记。[故事投影](../src/word/word-story-reading.ts) 按局部地址组织脚注、批注线程和连续文本框。[公式阅读](../src/office/formula-reading.ts)整理统一字重、分支定义及极值与约束。[演示稿的并列段落](../src/pptx/pptx-aligned-columns.ts)在阅读、时序和导出中共用列信息。[EMF 段落](../src/office/office-emf-reading.ts)核对文字、图内公式和裁剪边界，在正文与导出中保留可读内容。演示稿的[表格图像](../src/pptx/pptx-table-reading.ts)按单元格记录位置，核对同源裁切和[公式表备用图](../src/pptx/pptx-table-fallback.ts)后通过表格地址提供图像。演示稿在发布整篇阅读时用首个位置概括同位置的重复图片。逐页资源保留原图号。[墨迹图层](../src/pptx/pptx-ink.ts)核对 InkML 和兼容图片的对应关系，按形状位置合并笔画与可定位的底图。[合图投影](../src/pptx/pptx-ink-projection.ts)在资产可用时合并正文入口，索引与搜索按实际交付的图片统计。标准 WMF 的逻辑窗口由图元记录解析。可补全末尾长度的 EMF 在通过整文件校验后以副本渲染。[Word 图片公式](../src/word/word-metafile-math.ts)解析完整图片框内的 MathType 数据和可核对的字符，组合图按位置汇集图内短标签。各条路径与证据字段分别见[固定窗口阅读](modules/resources-and-reading.md)、[Word 源图](modules/word-source-graph.md)、[演示稿解析](modules/worker-and-parsing.md)和[图元渲染](modules/images-and-office.md)。
Word 和 Excel 图表由 [office-chart-grid.ts](../src/office/office-chart-grid.ts) 投影到文档表格，演示稿的图表表格由 [pptx-charts.ts](../src/pptx/pptx-charts.ts) 生成。[object-coverage.ts](../src/office/object-coverage.ts) 按源容器汇总实例和关系核对结果，报告使用 `coverage.nonText` 记录统计口径、检查范围和分类。[chart-analysis.ts](../src/office/chart-analysis.ts) 保存系列的轴引用、数值来源和绘图设置。[chart-axes.ts](../src/office/chart-axes.ts) 按轴和交叉引用解析归属，[chart-reading.ts](../src/office/chart-reading.ts) 关联列、系列和量纲，生成标题、系列说明和显示值。三者共用 [grid.ts](../src/grid.ts) 的分隔文本导出。演示稿时序树与 Word 墨迹证据随所属幻灯片和图片实例保留。[pptx-timing-subjects.ts](../src/pptx/pptx-timing-subjects.ts) 关联页内目标和子图形，[pptx-timing-graphs.ts](../src/pptx/pptx-timing-graphs.ts) 关联动画和关系图中的同一组节点与连线。[pptx-timing-reading.ts](../src/pptx/pptx-timing-reading.ts) 将 PPT 和 PPTX 的动作、触发与同步关系组织为分组文本。[pptx-region.ts](../src/pptx/pptx-region.ts) 用形状清单和幻灯片画布定位原生表格，按需裁剪已核对的直绘图。工作表读取结合透视缓存、筛选控件和存储记录，按选区投影数据来源、筛选冲突及条件格式。
[ooxml-media.ts](../src/office/ooxml-media.ts) 编目 DOCX 与 PPTX 的音视频关系，[ppt-binary-media.ts](../src/pptx/ppt-binary-media.ts) 关联 PPT 的声音记录、形状与时序引用，[ebook-media.ts](../src/ebook/ebook-media.ts) 关联 EPUB 清单和正文中的音视频。容器识别与路径使用 [media-containers.ts](../src/image/media-containers.ts)，[media-resources.ts](../src/media-resources.ts) 发布媒体目录与原件句柄。
[word-mtef-reader.ts](../src/word/word-mtef-reader.ts) 解析旧式公式中的成对分段条件，[word-mtef-render.ts](../src/word/word-mtef-render.ts) 输出 LaTeX 的 `cases` 环境。Office 公式解码器通过[公式缺口](../src/office/office-math-gaps.ts)标出不可读部分与缺失槽位，原始定位和类型信息随对象诊断保存。[公式正文](../src/office/formula-reading.ts) 按数学结构整理顶层叙述和排版空距。演示稿检索在同一块内按原字符连接工具生成的续行，公式命令在跨行定界符之间仍可用符号查询。

## 类型与构建边界

- **领域类型**：`config.ts`（`DocumentConfig`）、`service-types.ts`（来源、快照与服务调用）、`worker-types.ts`（JSONL 请求/应答）、`office/office-types.ts`（Office 适配边界）、`grid-types.ts`（工作簿与表格 IR）、`resource-types.ts`（文本/图像叶、告警、引用、窗口与导出 bundle）、`view/plan.ts`（定位与筛选）、`view/reading.ts`（绑定视图）、`view/result.ts`（分组结果）、`read-window-types.ts`（单资源窗口与导航）。
- **构建产物**：Node 源码采用严格 TypeScript（`strict`、`noUncheckedIndexedAccess`、ES2022、NodeNext ESM）。开发构建输出模块化 ESM 到 `dist/`；网页入口由 esbuild 输出为 DSH 浏览器模块。生产构建通过 esbuild 以 ESM 代码分割打包 Host 及 5 个 Worker（`ebook-worker.js`、`xlsx-worker.js`、`word-worker.js`、`pdf-worker.js`、`office-worker.js` 及 `dist/chunks/` 共享模块），第三方依赖保持 external，JSON 合同与符号表随包分发。

## Word 目录与页码

[页码域](../src/word/word-page-fields.ts)在页眉、页脚及其文本框中区分保存的页码与总页数。值控件的计数、索引和表单内容共用字段判定。[目录](../src/word/word-contents.ts)保留保存的条目和层级，[内部链接](../src/word/word-bookmarks.ts)把源书签绑定到当前阅读的段落行号。独立域、未决连接和可见条目的记录见 [Word 源图](modules/word-source-graph.md)。

## 普通形状关系

[幻灯片圈注](../src/pptx/pptx-outlines.ts) 在同页可见对象中查找彩色轮廓覆盖的表格、图片或文本框。位置说明供[版面阅读](../src/pptx/pptx-outline-reading.ts)、动画目标和表格投影共用。指向截图局部的明确连线按图内位置描述。

[Word 形状阅读](../src/word/word-simple-shapes.ts) 从独立线段的方向和源段落的可核对空位生成行内箭头。[成对箭头](../src/office/paired-arrows.ts)按独立绘图的四条笔画识别，DOC 与 WMF 共用几何核对。[浮动符号](../src/word/word-sign-layout.ts)按画框与原文留白定位，固定列宽表格还核对单元格边界。[Word 画布](../src/word/word-canvas.ts) 按源连接点和几何记录区分关系图与示意图。示意图与 DOC、VML 组合图共用[几何概要](../src/doc/doc-drawing-marks.ts)。[shape-graph.ts](../src/office/shape-graph.ts) 在单个绘图作用域内解析端点与方向。[shape-reading.ts](../src/office/shape-reading.ts) 将连接关系投影为 Mermaid 或邻接表，区分独立文字、单端连线与推断结果。[分图](../src/office/shape-panels.ts)按独立连通分量和版面区分并排的网络，[演示稿配色](../src/pptx/pptx-diagram-colors.ts)按本地绘制属性、样式引用和主题矩阵解析单色与线型。[图例](../src/office/shape-legend.ts)用本图中的节点代号指示不同的填色、边框和线色。[diagram-reading.ts](../src/office/diagram-reading.ts) 按 SmartArt 的布局和数据层级投影过程、循环、父子项和辐射关系。Word 画布、幻灯片和工作表共用这些投影。演示稿的[版面阅读](../src/pptx/pptx-spatial-reading.ts)按括号跨越的标签列或成组图片的标题组织相邻内容，保留原图路径。兼容图片可标注其对应的 3D 模型预览，音视频的名称由正文、时序与媒体目录共享。密集节点图在[位置视图](../src/office/shape-layout.ts)中以行和相对间距保留独立文字，[双排图题](../src/office/shape-row-captions.ts)按节点组和上方标签的位置组织正文与明细，连接状态由[端点记录](../src/office/shape-connections.ts)表达。[矩形节点序列](../src/office/shape-box-paths.ts)按版面定位无名节点，按箭头串接有向路径。带端点或自有标签的按页关系明细与批注等文本叶一起在 [office-field-readings.ts](../src/office/office-field-readings.ts) 发布。[行内小图](../src/pptx/pptx-picture-gaps.ts)按同组段落中的空白位置和图像几何核对，正文、动画和导出使用同一放置记录。[图形轮廓](../src/pptx/pptx-outlines.ts)区分图片自身的描边和独立图形覆盖的区域。[演示稿导出](../src/pptx/pptx-portable-details.ts)按页和形状归属把连接明细与动画时序放入 Markdown 和 HTML。
