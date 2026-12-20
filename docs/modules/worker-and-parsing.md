# Office 结构提取与子进程

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 子进程监督、启动与 JSONL 协议 | [worker-supervisor.ts](../../src/worker-supervisor.ts)、[worker-termination.ts](../../src/worker-termination.ts)、[node-worker-launch.ts](../../src/node-worker-launch.ts)、[node-worker-server.ts](../../src/node-worker-server.ts)、[office-worker-client.ts](../../src/office/office-worker-client.ts)、[office-worker.ts](../../src/office-worker.ts)、[office-result.ts](../../src/office/office-result.ts) | [supervisor.test.js](../../test/supervisor.test.js)、[office-worker.test.js](../../test/office-worker.test.js) |
| 旧式 CFB / PPT / XLS 检查与修复 | [legacy-office.ts](../../src/office/legacy-office.ts)、[legacy-container.ts](../../src/office/legacy-container.ts)、[legacy-ppt.ts](../../src/pptx/legacy-ppt.ts)、[legacy-ppt-text.ts](../../src/pptx/legacy-ppt-text.ts)、[legacy-ppt-ole.ts](../../src/pptx/legacy-ppt-ole.ts)、[legacy-xls.ts](../../src/xlsx/legacy-xls.ts) | [legacy-office.test.js](../../test/legacy-office.test.js)、[container-preparation.test.js](../../test/container-preparation.test.js) |
| PPTX 解析、版面顺序、表格与内嵌对象 | [pptx-parser.ts](../../src/pptx/pptx-parser.ts)、[pptx-package.ts](../../src/pptx/pptx-package.ts)、[pptx-slide-reader.ts](../../src/pptx/pptx-slide-reader.ts)、[pptx-compat.ts](../../src/pptx/pptx-compat.ts)、[office-reading-order.ts](../../src/office/office-reading-order.ts)、[pptx-tables.ts](../../src/pptx/pptx-tables.ts)、[pptx-charts.ts](../../src/pptx/pptx-charts.ts)、[pptx-embedded-word.ts](../../src/pptx/pptx-embedded-word.ts)、[pptx-ole-documents.ts](../../src/pptx/pptx-ole-documents.ts)、[pptx-ole-math.ts](../../src/pptx/pptx-ole-math.ts)、[pptx-xml-fragments.ts](../../src/pptx/pptx-xml-fragments.ts)、[pptx-artifacts.ts](../../src/pptx/pptx-artifacts.ts) | [pptx-native.test.js](../../test/pptx-native.test.js)、[pptx-ole.test.js](../../test/pptx-ole.test.js)、[pptx-embedded-word.test.js](../../test/pptx-embedded-word.test.js)、[pptx-resources.test.js](../../test/pptx-resources.test.js) |
| 二进制 DOC 盘点、正文与书签准备 | [doc-binary-operations.ts](../../src/doc/doc-binary-operations.ts)、[doc-binary-graph.ts](../../src/doc/doc-binary-graph.ts)、[doc-fields.ts](../../src/doc/doc-fields.ts)、[doc-bookmarks.ts](../../src/doc/doc-bookmarks.ts)、[doc-field-visibility-preparation.ts](../../src/doc/doc-field-visibility-preparation.ts) | [doc-binary-reading.test.js](../../test/doc-binary-reading.test.js)、[doc-fields.test.js](../../test/doc-fields.test.js)、[doc-bookmarks.test.js](../../test/doc-bookmarks.test.js) |

## 子进程监督与协议

- [worker-termination.ts](../../src/worker-termination.ts) 负责进程终止与退出确认。POSIX 子进程独立成组，停止时向整组发送 `SIGKILL`，等待主进程退出，再用信号 0 探测进程组。探测返回 `EPERM` 时继续等待，`ESRCH` 确认进程组消失。发送 `SIGKILL` 时的权限错误会触发清理失败。Windows 按启动配置终止单个进程或调用 `taskkill /T /F` 终止进程树。退出确认的时限为 10 秒。清理失败时监督器记录 `DOCUMENT_PROCESS_CLEANUP_FAILED`，关闭队列并拒绝等待中的请求。
- Office 与 PDFium 各自运行在受 `WorkerSupervisor` 管理的独立串行 Node 子进程中，与 [reader-thread.ts](../../src/reader-thread.ts) 共用 [node-document-jobs.ts](../../src/node-document-jobs.ts) 的 `NodeDocumentJobs` 串行队列与 `IdleTimer` 空闲回收控制器；队列长度受 `maxQueuedJobs` 约束，堆内存由 `resolveWorkerHeapMb` 控制；Electron 桌面宿主经 `DSH_PRIMARY_RUNTIME` 启动独立 Node。
- 通信采用 JSONL 协议（单帧上限 `64 KiB`）；大体积元数据、IR、图片与输入经私有作业目录文件传递（超 60 KiB 的 Office 应答通过临时 JSON 产物传递后删除）。
- [reader-thread.ts](../../src/reader-thread.ts) 管理各工作区 Word、工作簿和电子书解析线程的空闲复用。成功返回后 V8 已用堆与外部内存之和低于 `workerIdleMemoryMb`（默认 64 MiB）时，线程最多保留 `workerIdleMs`（默认 2000 毫秒）。任一配置为零、请求失败、取消、工作区释放或电子书解析指纹变化时回收线程。电子书图像处理使用单独线程。
- 文本任务传递已绑定的阅读恢复模式，PDF 全文提取的分页线程沿用同一模式。Word、XLSX 和电子书线程在处理各自任务时使用对应的模式。文本后端指纹纳入模式与所用映射资源。
- PDFium 文本与渲染两条调度队列在空闲时可互借进程；开始非 PDF 解析、Word 线程时主动释放空闲 PDF 进程。
- [ooxml-media.ts](../../src/office/ooxml-media.ts) 根据 DOCX 包内关系和 PPTX 的幻灯片关系登记内部音视频部件。容器检查按流读取文件头，MP3 跳过 ID3 标签后核对音频帧。原件地址受字节预算和容器标识约束，失效部件在目录中保留原因与原始位置。`media-resources.ts` 在 `media/index.txt` 中按部件合并重复引用，列出源文件名、长度、涉及的幻灯片与原件地址。幻灯片中的媒体标记引用 `slides/<N>/media/<K>.<ext>`，封面通过媒体记录关联。
- PPTX 批注记录保留作者、创建时间和正文。正文为空而带有作者或日期的记录参与批注字段检索，幻灯片阅读按有文字的批注生成正文行。
- PPTX 公式的保存预览按源图序号发布。解码完整的公式在正文显示数学内容，`read_image` 的 `slides/<N>/figures/<K>` 与 `meta/slides/<N>/figures/<K>/record.json` 保留预览和来源，单元格中的公式沿用表格证据路径。
- [pdf-native-page-cache.ts](../../src/pdf/pdf-native-page-cache.ts) 在串行 PDF 子进程中按本次源文件 SHA-256 复用一份交叉引用、页树和结构文本索引。每次单页任务重新打开 PDFium 文档并建立独立的字体、CMap 和内容流解析状态。空闲期由 `workerIdleMs` 控制，堆与外部内存合计达到 `workerIdleMemoryMb`（默认 64 MiB）、配置为零、解析失败、切换文档或开始其他文档任务时释放索引。
- [pdf-job.ts](../../src/pdf/pdf-job.ts) 为 PDF 页数检查、选页复制、附件和独立位图任务绑定输入快照与请求时限，并校验源版本及页数。`pdf_attachments` 读取附件流并生成带 SHA-256 的清单，`pdf_figure` 将指定图像写入独立临时目录。并行正文分片按原始数据、诊断、阅读文本、映射和元数据累计字节，合并时按最终文件再次检查总量。

| `office-worker.ts` 操作 | 作用 |
| --- | --- |
| `health` | 计算代码、符号表、依赖与有效配置的 `parseFingerprint` |
| `inspect` / `prepare_legacy` / `prepare_slide_pdf` | 校验 CFB/BIFF/PPT 活动链、证明尾部零填充补齐、准备隐藏页转换副本 |
| `parse` | 原生解析 PPT、PPTX 全文或指定页，输出 `document.json`、`view.txt`、`line-index.json`、图片与嵌入文档清单 |
| `render_static_image` | 通过 `windows-gdiplus`（Windows）或 `metafile-svg` 渲染 Word WMF/EMF 预览 |
| `word_legacy` / `word_binary` / `word_prepare_doc` / `prepare_doc_field_visibility` | 原始 DOC 的 ObjectPool/字段盘点、原生 Word 源图、字段书签副本与 `sprmCFFldVanish` 副本 |

## PowerPoint 原生解析

- [pptx-furniture.ts](../../src/pptx/pptx-furniture.ts) 统一映射页眉、页脚、日期与幻灯片编号。正文投影使用 `[header]`、`[footer]`、`[date]` 和 `[slide-number]` 标记，索引块保留 `sourceFurniture`。搜索依据块起点和角色跳过生成的标记，保留原文字及命中偏移。

- `pptx/pptx-package.ts` 按 `sldIdLst` 与主关系建立源页序并解析 `p14:sectionLst` 分节结构（融入 `index.txt` 分节分组与 `view="outline"` 节地标），受 `maxDocumentPages` 与包/XML 预算约束；单页请求仅展开目标幻灯片及其关联部件。
- Word、PowerPoint 和 Excel 的图表共用 [chart-analysis.ts](../../src/office/chart-analysis.ts)。系列引用按图型组的 `axId` 和轴的 `crossAx` 关联。绘图证据保留源编号，[图表阅读](../../src/office/chart-reading.ts) 标明可确定的坐标轴与未决绑定。系列明细记录点索引、原值、格式码、来源与已读取单元格的差异，保留空点、显式空值和重复分类。阅读表格前列出轴位置与单位、绘制空值的规则、标签、误差棒和趋势线显示设置。ChartEx 记录已声明的小计索引。[点位说明](../../src/office/chart-labels.ts) 按系列内原始顺序匹配分类文字、空点、小计、标签与差异。图表标题和源部件随幻灯片表格保存。CSV 与 TSV 由列与行生成。
- [pptx-timing.ts](../../src/pptx/pptx-timing.ts) 读取幻灯片切换和时序树。带动作的页面在正文给出 `slides/N/timing.txt`。[目标解析](../../src/pptx/pptx-timing-subjects.ts) 在单页范围内按正文、段落、图表标题、位置和媒体路径标识对象。SmartArt 动画通过 `presOf` 与 `destOrd` 关联演示节点和数据点。[时序阅读](../../src/pptx/pptx-timing-reading.ts) 按包含关系缩进，保留顺序、并行、触发条件、延时和时长。显式跨节点引用使用局部 `cue` 名称，隐藏或未决目标按状态显示。同一并行组中目标与起始条件相同的动作合在一行，多组完全相同的效果可共用说明。源编号与完整条件留在时序记录中。
- 选中 VML 兼容图片时，Word 解析器核对同一兼容块内唯一的 InkML 关系。[ink.ts](../../src/office/ink.ts) 读取通道、画布声明和轨迹数，源图对象证据保留变换及两个部件的地址。正文以图片实例为单位标记轨迹数。
- 幻灯片读取管线组合：`pptx/pptx-compat.ts`（AlternateContent 与 OMML/OLE 分派）、`pptx/pptx-text-styles.ts` + `font/font-theme.ts`（主题与继承字体）、`pptx/pptx-text.ts`（文本与形状 `a:hlinkClick` 外部 URL、`ppaction://hlinksldjump` 跨页跳转与动作链接内联）、`office/office-reading-order.ts`（横带/分栏几何排序）、`pptx/pptx-paragraph-order.ts`（备用透明图分段核对）、`pptx/pptx-positioned-math.ts`（文本框内定位公式回填）、`pptx/pptx-tables.ts` / `pptx/pptx-shape-grid.ts` / `pptx/pptx-table-overlays.ts`（原生表、表格单元格内嵌图片注册与内联路由、形状网格与叠加公式表）、`pptx/pptx-charts.ts`（基于共享 `office/ooxml-charts.ts` 与 `office/ooxml-chart-fallback.ts`，支持 `chart`/`chartEx`、复合图、轴单位/格式码及无缓存图表在 `maxUncompressedBytes` 预算内回退读取嵌入工作簿）与 `office/ooxml-diagrams.ts` / `mermaid-projection.ts`（识别 SmartArt 布局语义、`sibTrans`、`diagrams/drawing*.xml` 文本回退、节点内嵌图片与 Mermaid），并在 `pptx/pptx-slide-reader.ts` 中识别内嵌/外链音视频（`a:videoFile`/`a:audioFile`/`p14:media`）输出音视频原件标记；`pptx/pptx-layout.ts` 提取显式绑定 `stCxn` 与 `endCxn` 的 `p:cxnSp` 连接器关系（按 `headEnd`/`tailEnd` 标记方向）。显式连接和推断连接分开展示。无文字端点和较大图采用摘要，`slides/<N>/relations.txt` 列出节点、连接与未决端点。`pptx/pptx-serializer.ts` 将同页连续重复的 `[drawing]` 占位行折叠为 `[<K> drawings]`，并在 `line-index.json` 中保留全部合并块 ID（`mergedBlockIds`）与源位置坐标。`visualDetail` 定位在本次文本里未充分表达的视觉信息。窗口按覆盖行、可用渲染能力和可见页图选择看图提示。
- 嵌入内容提取：`pptx/pptx-ole-documents.ts` 经共享 `office/embedded-document-payload.ts` 按 `maxEmbeddedDepth` 与宿主容量预算提取嵌套 Office/PDF 文档（含 `Ole10Native`、`Package` 与 CFB `CONTENTS` 流解包，采集 `core.xml`/`/Info /Title` 文档标题与 XLS/XLSX 工作表名清单，并对旧式 BIFF 独立图表经 `xlsx/legacy-xls.ts` 的 `inspectStandaloneBiffChart` 提取图表标题与系列标签），`pptx/pptx-ole-native.ts` 与 `pptx/pptx-ole-name-inventory.ts` 核验 Ole10Native 原文件名，`pptx/pptx-embedded-word.ts` 内联单表 Word OLE 对象，`pptx/pptx-ole-math.ts` 与 `pptx/pptx-xml-fragments.ts` 处理嵌入公式与 XML 片段。正文投影（`resource-projection.ts`）按同页 `sourceObject` 严格配对将同一 OLE 对象的嵌入子文档 URI、工作表名/标题与对应预览图 `slides/<N>/figures/<k>/image.png` 归并输出为单条 `[embedded ...]` 标记，并在 `embedded/index.txt` 与 `meta/report.json` 的 `embedded` 节 保留对应 `previewRoute`。
- [ppt-binary-directory.ts](../../src/pptx/ppt-binary-directory.ts) 按 [MS-PPT](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/) 的 Current User、活动编辑链、持久对象目录与 SlideListWithText 定位源页。页面和演讲者备注的编号双向核对。文字按段落、字符区间、母版级别、字体槽和基线投影。[二进制编号](../../src/pptx/ppt-binary-numbering.ts) 按字符区间的 pp9rt 分组读取形状 PP9 扩展中的 StyleTextProp9，按级别、编号样式和起始值维护计数，保留方案与流内偏移。项目符号使用段落或母版指定的字体解码。记录保留字符偏移与流内范围。
- [ppt-binary-shapes.ts](../../src/pptx/ppt-binary-shapes.ts) 读取 [MS-ODRAW](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-odraw/) 的组坐标、子形状、连接规则、表格标志和图片属性。表格由同组矩形完整铺排的行列边界生成。图片按 BStore 序号定位到记录或 Pictures 流，按声明长度解压，使用共享图片裁剪、预览和发布流程。[时序](../../src/pptx/ppt-binary-timing.ts) 按页面扩展记录中的层级、[节点角色](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/20f25cbe-85c3-47a9-b8ab-5d4f9e82d6ed)、[效果类别](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/989fce31-f9b8-45a8-a358-361ca53d7a3d)、目标和属性值生成时序记录。
- [ppt-binary-media.ts](../../src/pptx/ppt-binary-media.ts) 分别索引活动文档的 SoundCollection 和 ExObjList。形状、切换、交互与动画引用按各自的标识空间解析，重复或不完整的编号保留未决状态。可读取的声音记录经容器头校验后与 PPTX 共用[媒体标记](../../src/pptx/pptx-media.ts)，原件导出按源文档、流内范围与摘要核对字节。外链视频在源页显示链接状态。
- [ppt-binary-reader.ts](../../src/pptx/ppt-binary-reader.ts) 从形状绑定的 OLE 存储读取子文档与公式。公式先读取对象流及 WMF 内封装的 MTEF。[WMF](../../src/office/office-wmf-reading.ts) 与 [EMF](../../src/office/office-emf-equation.ts) 预览按绘制记录核对字体、基线、横线和坐标变换。预览读值沿用原图号，正文窗口标注来源。仅有图像的公式以 `equation preview` 标识图号。[公式定位](../../src/pptx/pptx-positioned-math.ts) 用公式锚框与正文空白配对。单行短空白按行高核对，多段文字按纵向分带再按横坐标匹配，整组的空位与公式一一对应才插入正文。原始段落、公式和位置映射分别保留。PPT 与 PPTX 中行心接近、水平相邻的独立公式和正文框在区域排序时合为一行，输出时按横坐标展开为原始块。无数学内容的公式在 WMF 也确认为空时省略。原生解析测试见 [ppt-binary.test.js](../../test/ppt-binary.test.js) 与 [legacy-office.test.js](../../test/legacy-office.test.js)。

整篇演示稿的图片折叠在阅读投影阶段使用已发布的图片摘要、源摘要、裁剪参数、位置和无障碍文字。至少五页的文稿中，同一普通矩形图片出现于至少四页且覆盖半数幻灯片时，首次出现保留图片行，后续相邻重复项合为一行，注明首次出现页、两处图号和本页阅读入口。图片和祖先编组的可见性、外观效果及交互属性参与折叠资格判定。单页仍按源顺序分配 `slides/N/figures/K/image.png`。合并行的源映射保留各图片对象与位置，带资产的导出按该映射恢复每个出现位置。[折叠投影](../../src/pptx/pptx-repeated-figures.ts)

- 启发式模式下，[pptx-connectors.ts](../../src/pptx/pptx-connectors.ts) 将自由箭线和上、下、左、右、左右、上下六种块箭头的局部端点经形状与编组变换投到幻灯片坐标。端点按距离和方向选择邻近文本框，几何连接在结构记录中带有 `inferred: true`。中点附近的文本以 `inferredLabel` 标记，Mermaid 的边标签独立注明推断来源。Word、PPTX 和 XLSX 的 SmartArt 通过数据部件的单一绘图关系或明确的关系编号匹配伴随图，同时校验关系类型、目标与歧义。普通形状与 Word、Excel 共用 `office/shape-graph.ts`，保留起止连接点、重边、自环和线型。[形状投影](../../src/office/shape-reading.ts) 使用图内局部名称。端点可辨的短图进入 Mermaid，形状语义、连线方向和虚线由绘图记录提供。密集图用邻接表，同一端点的平行边按次数标出。具有同一坐标系的位置可用于按行和列定位。端点未决和独立文本单列。推测的旁置标签记录来源形状。幻灯片视图将完整复现在图中的独立段落并入图块，合并的引用和位置随图块保留。[SmartArt 投影](../../src/office/diagram-reading.ts) 区分有序过程、循环、辐射、层级和列表。助理角色与过渡文字保留在节点文本中。旧 PPT 的叠加矩阵行重建也使用该模式。
- 正文段落在内部行块上记录形状编号和段落序号，水平单段文本框还保留可确定的字号。搜索在同页相邻正文段落间检查句末和列表边界。跨文本框的字面检索与规范化正则检索在启发式模式下核对字号、对齐与间距。


## 二进制 DOC 解析

- [word-scan.ts](../../src/word/word-scan.ts) 对 DOC 使用 `word_binary` 操作。[doc-binary-operations.ts](../../src/doc/doc-binary-operations.ts) 在 Office 子进程中打开同一份源快照，读取活动文本片段、生成字段与存储清单、构建 Word 源图。宿主核对图的来源、文件清单与每份媒体的长度及摘要，发布前复查源版本。
- [doc-binary-source.ts](../../src/doc/doc-binary-source.ts) 按 FIB 选择 `0Table` 或 `1Table`。[doc-binary-pieces.ts](../../src/doc/doc-binary-pieces.ts) 对版本、字段目录、CP 顺序、压缩偏移、字符数和流边界逐项检查。只读 CFB 校验允许末扇区缺少经分配表和流长度验证的空闲字节。
- [cfb-storage.ts](../../src/cfb/cfb-storage.ts) 将 `ObjectPool` 子存储的可达目录、类标识与有效流封装为独立 CFB。目录引用和分配链按子存储重建，未使用的流尾部清零。`cfb-substorage` 标识这种封装。子文档提取遵循 `maxEmbeddedDepth`、`maxInputBytes` 和产物字节预算。
- [doc-field-visibility-preparation.ts](../../src/doc/doc-field-visibility-preparation.ts) 处理布局 PDF 所用的私有副本中普通文字上的 `sprmCFFldVanish=0`。独立的 `word_legacy` 和 `word_prepare_doc` 操作分别输出字段清单和带字段定位书签的副本。
