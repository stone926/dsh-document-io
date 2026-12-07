# Office 结构提取与子进程

| 职责 | 主要源码 | 代表测试 |
| --- | --- | --- |
| 子进程监督、启动与 JSONL 协议 | [worker-supervisor.ts](../../src/worker-supervisor.ts)、[node-worker-launch.ts](../../src/node-worker-launch.ts)、[node-worker-server.ts](../../src/node-worker-server.ts)、[office-worker-client.ts](../../src/office-worker-client.ts)、[office-worker.ts](../../src/office-worker.ts)、[office-result.ts](../../src/office-result.ts) | [supervisor.test.js](../../test/supervisor.test.js)、[office-worker.test.js](../../test/office-worker.test.js) |
| 旧式 CFB / PPT / XLS 检查与修复 | [legacy-office.ts](../../src/legacy-office.ts)、[legacy-container.ts](../../src/legacy-container.ts)、[legacy-ppt.ts](../../src/legacy-ppt.ts)、[legacy-ppt-text.ts](../../src/legacy-ppt-text.ts)、[legacy-ppt-ole.ts](../../src/legacy-ppt-ole.ts)、[legacy-xls.ts](../../src/legacy-xls.ts) | [legacy-office.test.js](../../test/legacy-office.test.js)、[container-preparation.test.js](../../test/container-preparation.test.js) |
| PPTX 结构、顺序、表格与内嵌对象 | [pptx-parser.ts](../../src/pptx-parser.ts)、[pptx-package.ts](../../src/pptx-package.ts)、[pptx-slide-reader.ts](../../src/pptx-slide-reader.ts)、[pptx-compat.ts](../../src/pptx-compat.ts)、[pptx-reading-order.ts](../../src/pptx-reading-order.ts)、[pptx-tables.ts](../../src/pptx-tables.ts)、[pptx-charts.ts](../../src/pptx-charts.ts)、[pptx-diagrams.ts](../../src/pptx-diagrams.ts)、[pptx-embedded-word.ts](../../src/pptx-embedded-word.ts)、[pptx-ole-documents.ts](../../src/pptx-ole-documents.ts)、[pptx-ole-math.ts](../../src/pptx-ole-math.ts)、[pptx-xml-fragments.ts](../../src/pptx-xml-fragments.ts) | [pptx-native.test.js](../../test/pptx-native.test.js)、[pptx-ole.test.js](../../test/pptx-ole.test.js)、[pptx-embedded-word.test.js](../../test/pptx-embedded-word.test.js)、[pptx-resources.test.js](../../test/pptx-resources.test.js) |
| 二进制 DOC 盘点、正文与书签准备 | [doc-binary-operations.ts](../../src/doc-binary-operations.ts)、[doc-binary-graph.ts](../../src/doc-binary-graph.ts)、[doc-fields.ts](../../src/doc-fields.ts)、[doc-bookmarks.ts](../../src/doc-bookmarks.ts)、[doc-field-visibility-preparation.ts](../../src/doc-field-visibility-preparation.ts) | [doc-binary-reading.test.js](../../test/doc-binary-reading.test.js)、[doc-fields.test.js](../../test/doc-fields.test.js)、[doc-bookmarks.test.js](../../test/doc-bookmarks.test.js) |

## 私有协议

宿主、Office 子进程及文档线程在处理需要解码、探测或编码像素的任务时加载 Sharp。[加载器](../../src/sharp-runtime.ts)把组件启动失败报告为图像后端不可用。正文解析仍可完成，文档中的受影响图片记录各自的诊断。解析指纹读取已安装的图像依赖身份，PDF 的文字提取和页图渲染分别取得各自的能力信息。

Office 与 PDFium 各有独立的串行子进程与有界队列。请求时限从入队开始。排队超时移除该请求，执行超时终止在途进程，后续请求等进程停止后开始。`maxQueuedJobs` 默认为 32。完成整篇或批量解析、旧容器检查或导出准备时，若队列已空，Office 进程立即释放。连续单页和图片请求可在 2.5 秒内复用空闲进程。PDFium 采用监督器的 120 秒默认值。

[Node 进程启动器](../../src/node-worker-launch.ts) 在 Node 宿主使用 `process.execPath`，在 Electron 桌面宿主使用 `DSH_PRIMARY_RUNTIME` 下独立的 Node 可执行文件。

协议当前为 `protocolVersion=3` 的 JSONL，请求/响应 frame 上限 64 KiB。响应只携 metadata/私有相对 artifact 名，大型 IR、图片和输入通过私有目录传递。Office 响应超过 60 KiB 时通过有界私有 JSON 文件传输元数据，宿主读取后删除。ID、协议版本、返回形状及 artifact 内容还要经 Node 校验。`word_prepare_doc` 仅在生成副本时返回可选字符串摘要 `preparedSha256`；`unavailable`、`not-needed` 的响应省略该字段，完整 preparation artifact 仍记录状态及诊断。

Node JSONL 响应由 [node-worker-server.ts](../../src/node-worker-server.ts) 写入。宿主跟踪子进程身份、在途请求和文件产物，在取消及超时时结束子进程。Windows 上 Office 和 PDFium 使用直接进程终止。

请求同时携带宿主容量配置。`pageLimit` 控制演示文稿 `inspect` 是否应用阅读页数预算。XML 预算 `maxXmlBytes`（默认 512 MiB）、`maxXmlDepth`（默认 256）、`maxXmlNodes`（默认 10000000）和 `maxXmlTextChars`（默认 33554432），容器预算 `maxArchiveEntries`（默认 50000）与 `maxUncompressedBytes`（默认 2 GiB），以及嵌入文档深度 `maxEmbeddedDepth`（默认 4）均为宿主 `Config` 字段，由同一配置到达各解析器。

| 操作 | 工作范围 |
|---|---|
| `health` | Office 解析代码、符号表、依赖和有效预算的指纹 |
| `inspect` / `prepare_legacy` / `prepare_slide_pdf` | Node 检查 CFB、BIFF 和 PPT 活动编辑链，证明尾部补齐及隐藏幻灯片导出副本的字节范围 |
| `parse` | Node 读取 PPTX 全文或指定页，保留源页号和对象与行的对应关系 |
| `render_static_image` | Office 子进程通过 `windows-gdiplus`（Windows）或 `metafile-svg` 生成 Word 源图所引用的 WMF/EMF 静态预览 |
| `word_legacy` / `word_binary` / `word_prepare_doc` | 原 DOC ObjectPool/字段盘点、原始二进制主 story 图及归一化前字段书签副本。二进制图通过带摘要 manifest 返回，legacy/preparation metadata 通过独立 artifact 返回。 |

Office 子进程保留最近一次 DOC 盘点的字段条目（盘点产物至多 1 MiB）。后续书签准备在请求的原文件 SHA-256 与生效配置均匹配时复用条目，并重新核对原文件摘要和候选字段。子进程处理下一次 DOC 二进制操作时释放先前保留的条目。

## 解析事实

Node PDF 进程使用同一 PDFium 后端检查物理页、提取文字并生成页图。默认的文字和图像队列各自调度。任一队列需要启动进程时，另一队列的空闲进程可转给它使用。有在途或排队任务时各自保留进程。开始执行未命中缓存的其他格式解析、Word 线程任务或旧 Office 归一化时，空闲 PDF 进程会释放。`render_page` 返回 PNG 尺寸和实际裁剪坐标。公共 PDF 文字、文字导出及 Word 布局页的文本处理见 [PDF 原生文字](resources-and-reading.md#pdf-原生文字)。

Node 文字进程把字形边界换算到旋转后的物理页。字形边界与有效页框部分相交时也会保留。对于内容流中的路径裁剪，读取器把各段的端点和曲线控制点换算到页坐标，取各路径外接矩形的交集。嵌套 Form XObject 继承外层裁剪并应用自身变换。与页面坐标轴平行的矩形裁剪范围可直接确定，斜向或曲线路径、内孔以及彼此分离的子路径只确定外接范围。缺少可靠边界的字形保留在原生文本中，页内不可见的 OCR 文字也可读取。完全落在边界外的文字从页字符串及阅读投影中剔除，跨越被剔除文字的已生成分隔符合并为一个边界。无原生字符的页直接进入空页处理。有文字的单页最多遍历一百万个图形对象、裁剪路径和路径段，超出时返回 `DOCUMENT_TOO_LARGE`。实现见 [pdfium-engine-clip.ts](../../src/pdfium-engine-clip.ts)。

当 `FPDFText_GetText` 跳过有原生字符索引的字形时，读取器取该索引上的 Unicode 值，缺少可用值时使用 U+FFFD，并计入 `PDF_UNICODE_MAPPING_ERRORS`。源文本保留控制码，阅读投影把除制表和行尾之外的 C0 控制码、DEL 及 C1 控制码显示为 `\uXXXX`。来源映射采用裁剪和字符恢复后的原生页字符串的 UTF-16 偏移。

PPTX 根据包根关系定位主部件，用 `sldIdLst` 和主部件关系确定来源顺序。`maxDocumentPages` 限制可读前缀。包条目数、解压尺寸及 XML 预算约束来源包和入选部件。单页按真实源页号定位，只展开选定幻灯片及关联部件。

原始 PPT 文本证据从 Current User 指向的活动编辑和 persist 目录读取。字体表来自活动 DocumentContainer 的 DocumentTextInfoContainer，记录字体索引、名称、字符集及原流字节范围。每个入选幻灯片读取自己的 SlideListWithText 和 OfficeArtClientTextbox，OutlineTextRef 将占位符文本关联到形状。`TextCharsAtom` 保存 UTF-16LE，`TextBytesAtom` 每字节扩展为一个 UTF-16 码元。`StyleTextPropAtom` 的段落和字符 run 都以含隐式末尾段落标记的长度核对，字符 run 的显式字体字段和原流字节范围随证据保存。预算、证据状态和原件 SHA-256 记录于审计。

归一化 PPTX 与原 PPT 的活动幻灯片数量一致时，正文符号证据进一步核对形状及完整文本。形状对应由唯一的 RoundTripShapeId 或源 ClientAnchor 与转换后形状四边坐标证明。坐标从 1/576 英寸换算为 EMU，并允许转换器的百之一毫米舍入。相同字符在两个文本体内的 UTF-16 偏移确定 run。符号候选要求原字符在 `U+F000–U+F0FF` 区间内且存在经验证的直接字体映射。阅读审计保留原始码点、源字符及格式记录位置，并通过计数报告超出诊断预算的条目。参见 [MS-PPT 的文本头记录](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/08d31a66-0750-4009-b416-49f2871cd178)、[字符格式示例](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/d88c020e-6702-4be6-9f54-220106a971d6)和[形状锚点示例](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/d959807b-3d30-41dd-a5c4-c914f4f5098c)。

原 PPT 的 OLE 对象沿活跃幻灯片形状的 ExObjRef、文档外部对象表与当前 persist 目录关联到 ExOleObjStg。压缩存储核对声明的展开长度和实际消耗的压缩字节，再将 CFB 交给共享的公式、Office 包和 XML 片段逻辑。原幻灯片与转换后幻灯片通过页数和正文形状配对，对应的 OLE 形状逐边核对坐标。正文不足 12 个 UTF-16 码元时，配对需要短正文的唯一匹配，以及至少两个原始 OLE 对象在转换页中的一一对应坐标和可识别对象形状。未配对的原始公式有页图提示。原始公式与转换后独立公式都可读时，审计记录二者的比较。原始公式可完整解释且转换后内容有差异时，投影在匹配的形状位置使用原始读法。Equation Editor v3 顶层终止标记后的空记录可证明公式内容完整，同时保留未完全解析的结构诊断。原位置上缺少转换后对象时，有独立原始锚点的结果作为单独的阅读块进入排序。源形状、对象引用及存储字节范围与对照结果在 `originalPptOle` 中记录。参见 [MS-PPT 的 OLE 对象示例](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/ff524da9-1f4d-4df5-91e8-7a734530ad11) 和 [MTEF v3 的记录定义](https://rtf2latex2e.sourceforge.net/MTEF3.html#END_record)。

归一化 PPTX 中的嵌入文档采用原 PPT 文件名时，幻灯片正文与对象形状坐标提供对应关系，原对象解出的文件字节与归一化嵌入载荷通过 SHA-256 核对。文件名来自原始 Ole10Native 记录。命中入选对象名称后，原 PPT 活动幻灯片的有界盘点提供名称出现次数，同一原始形状与归一化形状只计一次。

宿主向结构解析请求传入已绑定的 `parserFingerprint`。解析器用当前依赖、版本和配置重新计算身份，身份不同会终止该次读取。

DOCX 与归一化包的 `word-graph.jsonl` 及正文投影由 Node 线程生成，宿主验证并登记摘要。原始 DOC 二进制读取仍由 `DocBinaryArtifacts.publish()` 写出普通 `word-graph.json` 和资产清单；宿主校验其合计字节数、各文件摘要与图引用后转存为同一行式格式。

DOCX 的默认读取指纹由 `WordReader.fingerprint()` 根据 Node 读取和公式转换实现、Node 的 Unicode 数据版本、二进制 DOC 解码器、符号映射和有效预算生成。字段、准入和恢复见 [Word 模块](word-source-graph.md)。

## 演示稿结构与阅读顺序

`pptx-xml.ts` 按部件树中的子节点顺序深度优先遍历，遍历状态随嵌套深度增长。`pptx-compat.ts` 在当前幻灯片 XML 树中解析 AlternateContent 的命名空间和可读 Choice/Fallback，保留 OMML、OLE 预览、符号字体证据和审计记录。`pptx-geometry.ts` 将嵌套组的定位变换到源幻灯片坐标。

`pptx-text-styles.ts` 从运行、段落、列表级别、形状字体引用、对应版式及母版占位符、母版文字样式和演示文稿默认样式确定 DrawingML 字体。`font-theme.ts` 读取 DrawingML 主题的 major/minor 字族、字体槽和文字系统替换项，供 PowerPoint、Word 共用。版式或关联图表、SmartArt 部件声明的主题覆盖参与解析。符号映射在审计中保存字符范围、选择的字体槽、字体声明所在部件和作用域，以及适用的主题部件。图表标题、SmartArt 文本、表格文本和讲者备注采用各自部件的字体上下文。

同层后绘制的轴对齐矩形可证明其覆盖先前文本形状的范围。证据来自不透明实色填充，或格式、显示方式和透明度都已核验的包内 JPEG、PNG。完全覆盖的文字保留在源幻灯片数据，文本形状的大部分已覆盖时阅读标记其可见性待核对。`pptx-layout.ts` 记录有几何证据的表格图层关系、叠加在表格上的连接符和自定义路径，以及图示连接形状的坐标和已声明端点。表格和幻灯片阅读提供页图入口，表格数据展示形状位置和表格的相对图层。被另一表格覆盖范围包围的纯数字表以单元格记录呈现日期或数值，首行外观开关单独保留。

`pptx-positioned-math.ts` 关联完全落在唯一文本框中的独立公式。源文本框为单段、单运行、禁止换行，且内部连续空格的组数与从左到右互不重叠的公式一一对应时，阅读把公式放在相应空格处。源文本与公式记录分别保留，`readingPosition` 保存空格的 UTF-16 区间、公式的来源和位置框。多段文本框或间隙证据不一致时，独立公式带文字关联核对提示和页图入口。

`pptx-paragraph-order.ts` 使用同一 AlternateContent 中锁定的透明 PNG 图像填充核对继承同一坐标的正文占位符。填充边缘和图像宽高比按一个像素的容差核对。非零 alpha 像素的横带与被空段隔开的正文段落逐一对应，且同层形状完整落在相邻横带之间时，投影在该间隔处分开正文块，再用页内坐标排序并核对段落的源顺序。文本、段落位置和形状边界取自正文分支，`readingPosition` 记录用于排序的备用 XML 路径、图像部件、摘要、大小及像素行区间。PNG 读取使用有界的原生 alpha 行解码。每页最多检查 8 份备用图，单图上限为 1 MiB 和 200 万像素。

`pptx-text.ts` 从段落、占位符、版式、母版及演示文稿 `txStyles` 的继承链中读取标题、列表样式（含 `a:buFont` 与 `a:buChar` 符号项目符号经 `symbol-maps.ts` 的锁定解码）及页码等角色。`pptx-compat-symbols.ts` 同时考虑 `a:latin`、`a:sym`、`a:ea` 与 `a:cs` 字体声明。段落投影用源页序和演示文稿的 `firstSlideNum` 计算每个 `slidenum` 域，混合域段落中的日期缓存和普通文字沿用其保存内容。没有显式域且只含数字或 `<number>` 的页码占位符也使用计算值。段落投影读取 DrawingML 运行的 `baseline`，并采用段落 `defRPr` 的缺省值。正值和负值分别用 `<sup>` 和 `<sub>` 表示，连续同方向文字共用一对标签。标签保留运行中的空白与基线偏移，换行和字段保留来源边界。公式继续使用自身的 LaTeX 定界符。脚标标签内的文字和原文中的同名标签经过转义。行宽允许时，`pptx-serializer.ts` 保持上下标标签和转义实体完整。形状正文、表格单元格和讲者备注共用段落投影。讲者备注保留段落内的缩进和空行。`pptx-reading-order.ts` 按可分离的横带或列递归排序，标题占位符优先，同一形状内的段落保持源顺序。演讲者备注、批注及页脚等版式字段在该页正文后输出。

`pptx-tables.ts` 读取原生表格的锚点、跨度、单元格文字及图片格信息。表格单元格记录上下标标签和转义实体的字符范围，缩略预览按完整范围截取。完全落入唯一表格范围但没有确定单元格的独立公式保留在幻灯片正文中，表格标记提示对应页图，表格数据保留公式来源引用。`pptx-charts.ts` 按系列读取有界的图表缓存，散点图保留各系列的 X、Y，气泡图另保留大小。超出预算或缓存数据不足时，阅读标记指向页图。`pptx-shape-grid.ts` 从分组文本框的位置寻找格网，可识别对齐的完整矩形，或由单元格边界拼成且带合并跨度的网格。没有格网证据的组继续按形状读取。SmartArt 通过 `pptx-diagrams.ts` 读取关联数据部件的文本层级。图表、SmartArt 的视觉关系可从相应页图核对。

`pptx-table-overlays.ts` 在已匹配源页的旧版 PPT 转换副本上识别空白表格与定位公式覆盖层。原生表格区间限定列与行带，跨列对齐的独立单列 OMML 矩阵提供有序的结构行。其余行带按多数列中对齐的公式中心定位行，且带中心独占一列的公式可以保留为跨行单元格。表头按形状位置保留同格的多段来源文字。归并后表格数据保留原生行高度和对应的投影行数、形状引用、矩阵内行序和关联依据。正文和格网标注推断结构，格网提供源证据入口，正文表格标记提供相应页图位置。未通过结构或几何检查的覆盖内容沿用独立形状与原生表格的投影。

以内容方式显示的 Word OLE 表格由 `pptx-embedded-word.ts` 通过幻灯片的包内关系读取。内联投影要求单一可见的正文顶层表格。存在分页、分节或行列结构修订证据时，保留诊断和视觉入口。Word 源图与表格投影提供单元格坐标、合并跨度及包部件和 XML 位置，结果在所属形状处加入幻灯片阅读，并保留保存的预览或页图入口。部分可读的表格保留可确认的单元格，并附对应幻灯片的诊断。单包输入受 `min(maxInputBytes, maxArtifactBytes)` 约束，累计输入受 `maxUncompressedBytes` 约束，嵌入数量受 `maxArchiveEntries` 约束，源对象数共享配置的 `maxWordObjects` 预算，单表网格位置受 `maxRangeCells` 约束。

`pptx-ole-documents.ts` 检查选中幻灯片中 `p:embed` 的内部 `package` 或 `oleObject` 关系。OOXML 按包根关系、主部件和内容类型识别，旧版 Office 按 CFB 根目录和相应流识别。CFB 的 `Package` 或可验证的 `Ole10Native` 流可以提供内层文档字节。已确认的 PPTX、PPT、DOCX、DOC、XLSX 和 XLS 以清单及源字节交给宿主，并保留源幻灯片、对象、关系和内外载荷摘要。单个载荷受 `min(maxInputBytes, maxArtifactBytes)` 约束，递归提取深度受 `maxEmbeddedDepth` 约束，整份演示文稿的探测、条目数与产物受 `maxUncompressedBytes`、`maxArchiveEntries` 和 `maxArtifactBytes` 约束。

`pptx-ole-native.ts` 从可验证的打包记录提取原始路径的文件名，优先采用 Unicode 路径，其次采用可直接解释的 ASCII 路径。提取清单保存原文件名及其在父演示稿中的唯一性证据。名称检查复用宿主配置预算，在相关幻灯片的活动嵌入对象中匹配原文件名，比较时应用 Unicode 规范化和大小写折叠。没有可采用的唯一原名时，公开路径采用摘要。原 PPT 归一化产物内的 OOXML 载荷在 `maxUncompressedBytes` 累计成员展开预算内，使用排序后的成员名及成员原始内容 SHA-256 建立路径身份。ZIP 封装时间戳等容器元数据不参与该摘要。宿主仍按载荷字节摘要校验存储和读取。

`pptx-xml-fragments.ts` 识别图形框或包内嵌入关系指向的标准 `c:chartSpace`、`w:tbl`、OMML 根，包括经复合容器封装的 XML 片段。图表使用保存的系列缓存生成表格，Word 表格使用共享的 Word 源图及跨行跨列投影，公式使用共享 OMML 转换器。结果位于来源形状处，记录来源部件、关系及节点。保存的预览继续提供源图，图表读数受缓存内容约束。

嵌入 XLSX 中的图表页经工作簿、图表页、绘图和标准图表关系定位，缓存投影复用 `pptx-charts.ts`。单独的旧式 BIFF Chart 子流可识别为图表对象，阅读位置提供保存的预览或页图，并记录缓存不可读诊断。

`pptx-ole-math.ts` 从选定的包内复合对象复用 Word 的 Equation Native 与 AxMath Contents 读取和 LaTeX 转换。公式源证据包括对象与关系位置、内部流、载荷摘要、支持状态和可用的预览。已识别的公式保留部分解码诊断，缺失或无法解析的公式提供可用预览或文字标记。完整公式的伴生预览保留在形状和图片数据中，部分公式的伴生预览在阅读中明示。已完整解码且按位置唯一关联到表格单元格的公式，其保存预览作为单元格证据发布。表格网格指向含行列坐标和预览资源路径的表格数据。

`pptx-artifacts.ts` 按页写出正文、结构、图片和表格记录及行索引。合并 JSON 片段后释放临时文件。图片另存为 PNG，同一来源及裁剪共享输出。公开资源保存正文、页级阅读和有摘要的图像。

Word 公式按 sourceId 物化。Word 线程内置 [office-math-omml.ts](../../src/office-math-omml.ts) 的 `omml-latex-v8` 将单个 OMML 节点转为 `kind=latex` 阅读表示，覆盖四类分数、前后上下标、根式、定界符、多重积分/求和等运算符及上下限、函数、矩阵、公式数组、重音、上下横线、常见组括号与数学字体样式。根式次数和 n-ary 上下限遵循源隐藏属性；n-ary 上下限以运算符的下标/上标输出，`limLoc` 的取值作为排版偏好记入 layoutNotes，输出中没有 `\limits` / `\nolimits`。Unicode 数学字母数字符号按字体族输出：普通衬线斜体码位输出其基字符（希腊字母为对应命令），粗斜体为 `\boldsymbol{…}`，U+210E 为 `h`，其余字体族保留各自的字体命令，规则见 [数学公式阅读表示](math-readability.md)。矩阵行和单元格对应 LaTeX 的行列分隔。转换使用 OMML 的 transitional/strict namespace，Unicode 符号映射和 TeX 字符转义；中文保存为 UTF-8 `\text{…}`，provenance 列出 amsmath、amssymb 和 Unicode/CJK 字体环境要求。

OMML 转换器返回 LaTeX、sourceCoverage、limitations、provenance 和节点诊断；诊断含相对节点路径、源 XML、代码与消息。未知结构/属性值、缺少或重复必需参数、意外 XML 文本和尾文本有可见 `\text{[OMML …]}` 标记；未解码 PUA 使用 `\text{[U+XXXX]}`，后代内容保留。此时 `sourceCoverage=partial`，职责保持 unresolved；issue 记录 sourceId、源 locator 和 reading/source XML/layout 恢复入口。run 的 Word 字体上下文、OMML 间距/对齐/尺寸偏好保存在 source XML 和 layoutNotes。`m:r` 或 `m:ctrlPr` 的 `w:rPr` 中，已识别的 Word 2010 `textFill/solidFill/schemeClr` 与 `srgbClr` 作为外观元数据处理；合法颜色值及空填充默认值保留在 source XML，`provenance.wordRunAppearance` 对相同填充 XML 去重并记录全部节点路径，颜色变换、其他填充结构及异常属性/内容仍生成源诊断。全角括号 FF08/FF09 映射为 LaTeX 括号并在 layoutNotes 记录宽度限制，U+0305 重音按源参数范围生成 `\overline{…}`。provenance 明确记录颜色、字体排版未精确重建，correctness 保持未经独立验证。形状特殊的定界符、组字符、边框隐藏/划线及 phantom 尺寸有源诊断和占位。

内置 `omml-recursive-text-v4` 同时提供单独 `source-text` 表示，递归表示分数、上下标、根式、函数、定界符、矩阵、公式数组与运算符；未知结构带 `[OMML …]` 标记保留后代文本，缺少必需子节点与未解码 PUA 也有可见标记。该表示的 `kind=text`，provenance 记录其线性结构近似和未重建字体/排版；转换错误或已标记的数学错误使用同源文本恢复。

Word 公式转换器按来源对象保存 LaTeX、递归文本和诊断。图内 OLE 保留静态预览与对象盘点，包含的文本框仍提取为独立 story。

## Word 公式与二进制源证据

DOC 归一化和布局 PDF 转换共用 `doc-field-visibility-preparation.ts` 的转换副本。它根据活动 CLX 的正文字符范围、原字段边界和 CHPX 格式页，确认 `sprmCFFldVanish=0` 只作用于正文普通文本后，从副本的格式记录移除该操作。源文件和字段内的格式数据保持原样。`docFieldVisibilityPreparation` 记录转换输入摘要、副本摘要和修改的格式记录数。

DOCX 嵌入公式由 `word-mtef-reader.ts` 和 `word-mtef-render.ts` 静态读取 CFB 的 Equation Native 流。v5 独立 options byte 与 v3 tag 高位 options 使用不同解码器，统一为有界结构记录后生成 LaTeX。未知记录、模板、专用参数、字符编码及未解释尾部都有 byte offset 诊断；源包 part、stream 起始位置、MTEF/对象摘要和字体元数据记录于 `embeddedMath` / provenance。缺省或未识别的 ProgID 通过有界 CFB metadata 盘点实际 Equation Native 流、root CLSID 和结构化 CompObj ProgID；存在 Equation Native 才进入数学解码，无数学证据的对象以 `embeddedObjects` 和 `EMBEDDED_OBJECT_UNINTERPRETED` 保留类型事实及预览，原始载荷仍进入 `embeddedSources`。部分 LaTeX 的源位置携带 data/recovery 和已有 preview 引用。

Word 与 PPTX 的标准 WMF 预览验证 header、声明长度、最多 100000 条有界 record、最大 record 长度和 EOF。EOF 后位于声明长度内外的全零 padding 合计至多 1 MiB，字节数记录于 provenance，源摘要覆盖原字节。具有单一正逻辑 window extent 的 WMF 加上确定性 placeable wrapper，在 Windows x64/ARM64 上由 GDI+（配合进程私有字体注册和缺失符号回退）光栅化，在其他平台由 `metafile-svg` 转为 SVG 后经 Sharp 光栅化，长边请求为 1024 像素并受图片像素和尺寸预算约束。显式或隐式原点在首次绘制后固定，敏感操作按低字节识别，窗口、escape 与 EOF 要求规范函数号。窗口切换、viewport/map-mode 改写、恢复/翻转映射、无法证明的 frame、非 comment escape 和矛盾 record 保留对象级诊断。`wmf-window-logical-units` 与 `logicalBounds` 记录逻辑边界。图片解码失败详情记录可识别格式、内容类型、源字节数与摘要，以及失败阶段。详见 [图片与 Office 路径](images-and-office.md)。

`word-axmath.ts` 解码受测 AxMath Contents 私有记录；递归槽位中途失败时保留已解析行和缺槽标记。`word_legacy` 盘点 CFB 的 ObjectPool 存储与数据流，静态读取 Equation Native 及由结构化 CompObj ProgID 确认的 AxMath Contents，并通过 `readDocPieces()`、`doc-fields.ts` 和 `doc-styles.ts` 建立原始主 story 字段证据。字段映射按 PlcfldMom CP、活动 CLX/PCD、CHPX BTE/FKP 与已识别直接 SPRM 逐层验证，再由 `sprmCPicLocation` 关联 ObjectPool 存储；零 PCD.PRM、控制符完整性、边界和预算均参与映射准入。字段数、CHPX 页缓存与累计 Equation Native 字节预算按条目生效：超出预算的字段保留结构、来源证据与诊断但不绑定，预算内的字段（含已解码公式）保持绑定；主 story 控制符扫描按已证明的字符前缀分段生效，起点在该前缀之后的字段同样只失去自身绑定，而前缀内出现未列出的控制符、嵌套深度、PlcfldMom 记录数与 CLX 结构错误仍使整份文档的字段候选全部不绑定。`maxWordFieldRecords` 取字段预算的 3 倍，`maxWordFieldPieceVisits` 与字段样式的 `maxWordFieldVisibilityWork` 按活主 story 字符数派生，样式格式页缓存缺省 20000；这些预算按条（按需新页）降级，不使已绑定字段失效。有效范围内的 `sprmCHpsBi`、段落右/左/首行缩进属性不改变对象身份并纳入解析 profile；`sprmPDyaLineSpacing` 的 4 字节操作数经共享 `parseDocLineSpacing()` 校验 dyaLine 与 fMultLinespace 边界并记录行距模式，EQ 显示 profile 与保存结果准入共用该校验。字段样式分析有界读取 STSH、PAPX 和 CHPX，只接受 profile 覆盖的属性及无冲突的样式/直接可见性状态；dirty/edited/locked 作为保存结果状态记录，不作 freshness 或 pixel visibility 证明；超出范围、结构不明或预算耗尽的字段保持 `not-established` 并带诊断。

`word_prepare_doc` 先重新核对原始字段映射和准入。OLE 字段核对完整 Equation Native；EQ 字段核对从原 CP、字体和字符格式重新生成的指令及样式摘要，语法 partial 的已准入 EQ 也可保存位置书签。该副本写入器仅接受 CFB v3 regular WordDocument/Table streams，把 `SttbfBkmk`、`PlcfBkf`、`PlcfBkl` 追加到 Table 并更新 bookmark FIB 项；FAT 不足时按需追加 FAT 扇区并在头部 DIFAT 数组或 DIFAT 扇区中登记，必要时追加 DIFAT 扇区并更新头部 FAT/DIFAT 计数字段，逐流验证除允许的 Table/FIB 改动外内容保持一致；原 DOC 不被修改。旧书签端点与候选边界 tie 时逐字段跳过；其它格式或结构无法安全扩展时返回 unavailable metadata，由主机使用原件进行归一化。

`word_binary` 操作可在 DOC 归一化不可用时生成原始 DOC 图，也可由 `binary/` 路线独立触发，`doc-binary-graph.ts` 从 FIB/CLX 读取原始主 story 文本。OLE 字段公式在 source hash 匹配、字段映射为 `mapped`、准入为 `accepted`，且分隔符后的缓存范围恰为一个 U+0001 时进入该图正文。无缓存分隔符的顶层 EQ 以原 CP、指令及字符格式证据单独准入，完整静态解释生成公式，partial 语法保留未解析标记；嵌套子字段不重复投影。域指令不执行，未映射/未准入对象保持未解析。CP 和 WordDocument 流字节来源进入 locator，保存结果按正文范围输出。压缩文本片段按 `[MS-DOC] 2.9.73 FcCompressed` 解码 `0xA0–0xFF` 及 `0x82–0x9F` 中已定义的 24 个字符，其余 8 个未定义字节（`0x80–0x9F`）与未解释控制字符保留显式标记并记 `DOC_COMPRESSED_ENCODING_UNVERIFIED`。`doc-binary-symbols.ts` 通过 `SttbfFfn` 与 `PlcfBteChpx` 解码 `U+0028` 占位符上的 `sprmCSymbol`（`0x6A09`）及运行字体编码表中可查的私用字符。未解码的字符以 `[DOC symbol …]` 或 `[U+XXXX]` 显式标记，未解码的符号占位另记 `DOC_BINARY_SYMBOL_UNMAPPED`。其它格式、隐藏/删除文本和其它 story 不由此静态读取路径解析。该图使用 Word graph manifest；主机另存其 artifact 身份，与归一化图和 legacy inventory 分开。

归一化后的 DOCX 与原始盘点及 preparation metadata 交给 Node 读取线程时，`word-original-fields.ts` 按唯一书签名/id 对，在 main-document body 的同一直接段落子节点范围内绑定单个直接 `oMath`。EQ 还可在明确空范围内创建来源字段对象，保留静态公式或 unresolved 责任；可忽略的空格式 run 限于已识别格式属性。空范围新增 EQ 对象时，通过独立索引检查已有字段的跨节点区间，并拒绝嵌于其它字段的位置；新对象按 XML 位置并入段落，索引、查询和合并计入工作预算。`oMathPara`、额外实质节点、非 body 段落、重复边界或不唯一原字段不会被替换，对应 normalized 内容维持原来的 reading 表示。成功对象保留 normalized locator 并附原字段 locator；provenance 记录原字段、原/副本/归一化摘要、公式流或 EQ 指令摘要以及验证书签信息。阅读仍不证明公式 freshness、像素可见性或全篇语义等价。

原始 DOC 的 QUOTE 单字符图片结果由 `doc-picf.ts` 验证 PICF、OfficeArt、主显示 pib 和内嵌 PNG；原始字段盘点保留 Data 流范围、源像素摘要与有界载荷。`doc-field-picture.ts` 复核字节身份和准入状态后发布静态预览。准备副本的 `dshPic_` 书签保留原始图片身份；归一化绑定只接受唯一可见零字节媒体对象，保留完整 QUOTE 保存结果结构时还验证 separate/drawing/end 与父字段的一致性。原始图片、normalized XML 和输出资产分别保留，媒体空文件诊断不被删除；未建立来源可见性的图片不进入正文。像素不被解释为文字或公式。

Word health 指纹包含上述解码器、OMML 转换器、`office-math-latex.ts`、`symbol-maps.ts` 及原有 Word 模块内容摘要。内置转换器的 `sourceCoverage=accounted` 表示结构记录已处理，正确性和视觉匹配仍未独立核验。MTEF 模板槽位以实际格式记录和公共 MathType 样本校验；版本3/5的选择器、参数位与字符空间分别解释。

## 阅读序列化

`serialize_slides` 输出逐页的 `[Slide N]` 标记，空页带有指向该页图像的提示。内容块记录源对象引用、页号、可用的边界框和内容层，标记块带 `generated: true`。表格和图片先以对象引用占位，宿主生成可打开的资源路径并重算行映射。阅读与导出复用同一投影。

测试入口包括 [worker 测试](../../worker/tests/)、[资源读取测试](../../test/resources-v4.test.js)和[进程管理测试](../../test/supervisor.test.js)。
