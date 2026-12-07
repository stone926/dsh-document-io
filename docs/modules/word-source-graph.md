# Word 源图、投影和恢复

| 职责 | 主要源码 | 代表测试 |
| --- | --- | --- |
| 扫描、线程读取与包解析 | [word-scan.ts](../../src/word-scan.ts)、[word-reader.ts](../../src/word-reader.ts)、[word-worker.ts](../../src/word-worker.ts)、[word-package.ts](../../src/word-package.ts)、[word-xml.ts](../../src/word-xml.ts) | [word-reader.test.js](../../test/word-reader.test.js)、[word-package.test.js](../../test/word-package.test.js)、[word-scan.test.js](../../test/word-scan.test.js) |
| 源图构建、分批正文与 JSONL 存储 | [word-graph-build.ts](../../src/word-graph-build.ts)、[word-graph-builder.ts](../../src/word-graph-builder.ts)、[word-graph-store.ts](../../src/word-graph-store.ts)、[word-body.ts](../../src/word-body.ts)、[word-plain-paragraph.ts](../../src/word-plain-paragraph.ts) | [word-graph-build.test.js](../../test/word-graph-build.test.js)、[word-body.test.js](../../test/word-body.test.js)、[word-body-window.test.js](../../test/word-body-window.test.js) |
| 样式、编号、字体、符号与绘图 | [word-context.ts](../../src/word-context.ts)、[word-fonts.ts](../../src/word-fonts.ts)、[word-symbols.ts](../../src/word-symbols.ts)、[word-drawings.ts](../../src/word-drawings.ts)、[word-images.ts](../../src/word-images.ts)、[word-preview.ts](../../src/word-preview.ts) | [word-context.test.js](../../test/word-context.test.js)、[word-embedded-font.test.js](../../test/word-embedded-font.test.js)、[word-images.test.js](../../test/word-images.test.js) |
| 公式解码（OMML / EQ / MTEF / AxMath）与原 DOC 字段恢复 | [word-omml.ts](../../src/word-omml.ts)、[word-eq.ts](../../src/word-eq.ts)、[word-embedded-object.ts](../../src/word-embedded-object.ts)、[word-original-fields.ts](../../src/word-original-fields.ts)、[doc-fields.ts](../../src/doc-fields.ts)、[doc-bookmarks.ts](../../src/doc-bookmarks.ts)、[doc-picf.ts](../../src/doc-picf.ts) | [word-omml.test.js](../../test/word-omml.test.js)、[word-embedded-math.test.js](../../test/word-embedded-math.test.js)、[word-original-pictures.test.js](../../test/word-original-pictures.test.js) |
| 语义投影、证据窗口、路由与导出 | [word-projector.ts](../../src/word-projector.ts)、[word-projection-core.ts](../../src/word-projection-core.ts)、[word-projection-model.ts](../../src/word-projection-model.ts)、[word-render-text.ts](../../src/word-render-text.ts)、[word-render-portable.ts](../../src/word-render-portable.ts)、[word-resources.ts](../../src/word-resources.ts)、[word-evidence-windows.ts](../../src/word-evidence-windows.ts)、[word-source-evidence.ts](../../src/word-source-evidence.ts)、[word-export.ts](../../src/word-export.ts) | [word-projector.test.js](../../test/word-projector.test.js)、[word-resources.test.js](../../test/word-resources.test.js)、[word-evidence-windows.test.js](../../test/word-evidence-windows.test.js)、[word-routes.test.js](../../test/word-routes.test.js) |

## 源图构建、分批正文与存储

构建 DOCX 或归一化 DOC 的完整源图时，包由 `WordResources` 经 `scanWord` 交给 `WordReader`。`WordReader` 在一个可终止、托管堆有上限的 Node 线程（`word-worker.ts`）中运行 `buildWordGraph`：`WordPackage` 校验 ZIP 目录、内容类型和全部 OPC 关系，由根关系定位主 part；`WordGraphBuilder` 以元素子节点路径为每个来源对象定位。Strict 与 Transitional 命名空间、选定的 AlternateContent、正文和独立 story 进入 `word-graph-v1`。原位对象包含来源、所属 story、有序子对象、属性、表示 ID 与 issue ID；未知可见子树成为 opaque 责任单元。

XML part 分块送入 `xml-feed.ts` 的读取器：声明 DTD 的 part 被拒绝，元素深度、节点数、单个文本节点的字符数及未结束 token 的字符数各有上限。`word-xml.ts` 的访问器为每个元素选择 `keep`、`stream`、`select` 或 `skip`。主文档、页眉和页脚按 story 根的直接子元素流式读取：一个块（段落、表格等）建成 `XmlNode` 子树，遍历后不再保留，工作集随最大的块和已建成的源图增长。样式、编号、内容类型和关系 part 整棵读入；脚注、尾注和批注 part 的每个容器子元素是一个 story。已解析的段落/run 样式经有界不可变池共享，字体槽按 run 汇总。遍历时解释 OMML 节点并保留结果。完整图在绑定原始 DOC 字段后发布相应的公式表示。源图和分批正文共用字符、公式与嵌入对象的物化步骤。

首次打开原始 DOCX 的正文时，读取线程按主 XML 部件的解压大小选择投影方式。达到 1 MiB 的主部件可由 `word-body.ts` 分批投影。`WordPackage` 在一次顺序读取中核对 ZIP 校验和、XML、样式、正文及附属故事。直接存储、样式可确定且可在一行内显示的普通段落复用文字转义规则，并推进来源编号。其余段落、表格、文本框、图片及公式交给共享的对象构建器和投影器，批次结束后释放对象。脚注、尾注和批注部件仅含空定义或分隔符时可继续分批。存在普通注释内容、需要解析已定义的注释锚点、相关部件超过 128 KiB，或单批对象超出上限时，读取器使用完整源图。在大型 XML 部件中，已通过 SAX 校验的重复平面格式段可在相同命名空间内复用。每个出现位置都保留独立的父节点、子序号及 XML 预算计数。

正文按约 128 KiB 分块，块连续写入内容寻址的 `.wordlines` 文件。清单记录总行数、引用与诊断的行范围、表头位置、责任统计和各块的偏移、长度及 SHA-256。读取 `reading.txt` 与 `body/reading.txt` 时，只取窗口或续读表头所覆盖的块。首次索引仍需读到文档末尾，以取得准确的总行数和全文质量事实。索引在来源复查后发布，后续构建完整源图时保留正文索引及其光标。

持久源图为 `word-graph-rows-v1`（文件后缀 `jsonl`）：UTF-8 JSON Lines，首行保存三类行族之外的全部图字段，其后是分块。对象、表示和 issue 各为一类行；行按位置编码，同类行的公共键值作为模板只写一次，行给出模板编号及自身的值，来源对象以它在对象序列中的位置被引用，相等的 `style`、`provenance`、`fallback` 对象共享一份定义。定义块位于首个使用它的行之前，每块至多 4096 行；不符合该形式的行按原样保存。解码结果与 `JSON.parse(JSON.stringify(graph))` 相同且键序一致，行间共享的值是同一个冻结实例；模板、引用或表头不合法时以 `DOCUMENT_WORKER_PROTOCOL` 拒绝。写入逐行计数并计算 SHA-256，受 `maxArtifactBytes` 约束，失败时删除未完成的文件。源图与模型阅读投影分别存储。

源图不保存对象的 XML 副本。有 XML 证据的对象以 `attributes.sourceXmlKind` 声明其形式：`reserialized-fragment`（一个元素）、`reserialized-field-span`（复杂字段从首个到末个控制符之间的范围）或 `reserialized-bookmark-range`（界定原始 DOC 字段的两个书签）。读取 `source.xml` 叶或导出证据时，`WordSourceEvidence` 取已存的包（DOCX 为 `source.bin`，归一化包为 `normalization.sourceArtifact`）；线程核对包摘要后由 `readSourceXml` 对每个 part 读一遍、读到最后一个目标为止，重序列化结果以 `sourceXml` 映射交给投影器。嵌入对象的字节同样留在包内：`embeddedSources` 条目的 `encoding` 为 `package-part`，记录 part、来源、包摘要、字节数、SHA-256 与媒体类型。

`WordReader` 同一时刻运行一个任务，排队深度取 `maxQueuedJobs`，单个任务受 `parseTimeoutMs` 限制；任务失败、取消或超时时线程被终止。线程的老生代堆上限由 `resolveWorkerHeapMb(config, 'word')` 计算：配置了正整数 `workerMemoryLimitMb` 时直接使用该值，为 0 时按 `maxArtifactBytes` 与 `maxWordObjects` 自动推导；堆耗尽以 `DOCUMENT_TOO_LARGE`（`Word document exceeds the reader memory limit.`）报出。任务结束时堆占用低于 64 MiB 的线程保留 2 秒供后续请求复用，其余线程在应答后终止。线程按文件路径和摘要保留最近一次读取的包字节，连续针对同一文档的 part、XML 和预览请求复用它。

包与 XML 读取的容量键取自宿主 `Config`，`maxArchiveEntries`、`maxUncompressedBytes`、`maxXmlNodes`、`maxXmlTextChars` 和 `maxWordObjects` 缺失时取 `DEFAULT_CONFIG` 的值：`maxArchiveEntries` 50000、`maxArtifactBytes` 256 MiB、`maxUncompressedBytes` 2 GiB（聚合展开量）、`maxXmlBytes` 512 MiB（单个 part）、`maxXmlNodes` 10000000、`maxXmlTextChars` 33554432（单个文本或尾文本节点的字符数）、`maxWordObjects` 400000、`maxXmlDepth` 256。超限以 `DOCUMENT_TOO_LARGE` 报出实际值、上限与单位。

## 样式、字段、EQ 与符号

`word-context.ts` 解析样式、关联 `word/theme/theme1.xml` 主题字体方案（`majorFont`/`minorFont` 的 `latin`、`ea`、`cs`）、字体槽、编号和上下标。复杂字段使用 story 字段栈，正文采用保存结果；任何外层字段的指令区都排除默认正文。字段属性记录 `fieldType` 与 `fieldClass`，分类为数学、编号、交叉引用、外部、日期、字面内容或未知。复杂字段的 `source.xml` 是起止分隔符之间的最小共同祖先范围，包含指令、保存结果和嵌套字段，裁剪范围外的兄弟节点；`sourceSpan` 保存起止 locator，`sourceXmlCompleteness` 区分 `full-span`、`unterminated-span` 和简单字段的 `full-subtree`。未终止字段保持 `resultStatus=unknown`。插入/moveTo 进入当前视图，删除/moveFrom 和隐藏内容留在审阅/证据资源中。结构修订、条件表样式、未解析主题字体和图形组合有明确 issue。脚注、尾注、批注及文本框具有独立 story；分隔用 note definition 排除默认目录。

跨段复杂字段的内容归属于实际来源段落；后续段落使用 `field-fragment`，原字段以非拥有的 `continuationSourceIds` 索引这些片段。正文按物理段落投影；字段局部读取和导出按来源顺序汇集相应范围，并裁去首尾字段外文字。片段记录真实拥有节点或 separate/end 分隔符位置；纯空片段保留段落定位。字段局部 JSON 使用裁剪后的段落壳，完整段落语义另存为 `sourceParagraphAttributes`，避免局部重投影合成额外编号。来源映射同时保留字段、物理段落和叶对象身份。跨单元格或来源容器的字段标记 partial；对象数与投影工作量各受预算约束，JS 投影的对象预算 `maxObjects` 默认为 1000000，字节预算取 `maxViewBytes`（默认 128 MiB）。

`word-eq.ts` 静态解析 DOCX 中缺少保存结果的 EQ 显示指令，使用 `word-eq-static-v2` 有界 profile。完整准入结构包含分数、根号、上边框、居中上移箭头叠印，以及 `\a` 数组和 `\b` 括号。数组支持 al/ac/ar 对齐、1–127 列和完整非空行；vs/hs 的 0–127 点间距保留为来源证据，文字投影不重建点间距。括号支持无选项默认形式、bc 双边形式或完整 lc+rc 指定的圆、方、花括号、竖线和空白隐形边；仅单边选项的另一侧默认值未核验，保留 partial。数组标签中的平衡普通括号按字面内容处理。指令解释上限为 65536 字符、32 层嵌套和 4096 个开关；参数分隔符接受逗号或分号，同一参数组混用会产生诊断。

`instructionRuns` 保留指令字符范围、sourceId、vertAlign 和 position。`\o\al` 只有在两个纯文字参数的源样式明确分别是上标和下标、且没有额外点位移时才形成上下标；不由参数顺序推断位置。已验证的 Symbol 字符可参与独立的 `eqInstruction`，括号、逗号等保留为 EQ 字面字符，映射来源及字表摘要存入 `instructionSymbolMappings`；每个来源 run 只产生一段替换文本，`eqInstructionRuns` 无间隙、无重叠地覆盖 `eqInstruction`。字表未产生单一可准入标量的 Symbol 在指令中保留可见的 `\text{[symbol]}` 占位，其 sourceId 记入 `uninterpretedInstructionSourceIds`。原 `instruction`、XML 和对象身份保持原样。未知字符、未知结构、嵌套字段、未解释非文字节点或不完整边界保留诊断；原始指令始终为 `role=diagnostic`，不混入阅读公式流。已有缓存结果时以缓存结果为正文。域求值与外部目标访问不执行，数学正确性为 `not-independently-verified`。开关语义参考 [Microsoft 的 EQ 实现说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/1ed1a602-444f-40a4-a056-47f49f911a0a)。

`QUOTE` 分类为 literal。只有完整边界、无保存结果、无嵌套/非文字指令内容，且指令精确为 ASCII 空白包围的 `QUOTE` 时，才记录 `emptyDisplay` 并归为元数据。带公式节点、参数、开关或不完整边界的域保持其未解释状态。

`smartTagPr` 属性子树保留在 `inventory.metadata` 中；只含属性元数据时不生成正文责任对象。属性中意外出现文字、公式、字段或图形等内容时，由与其他 Word 属性相同的内容谓词登记为 opaque 责任单元。

段落 `w:tabs/w:tab` 定义制表位，在属性内容判定中属于元数据；正文 run 中的 `w:tab` 保留 TAB 字符。复杂字段证据按起止节点路径裁剪每层子节点范围。EQ 指令中尚未解释的非文字节点具有 `uninterpretedInstructionSourceIds`；这类字段与嵌套字段一样保持 partial，正文显示未解析对象短标记，完整节点保留在来源证据中。未准入的 Symbol 在 `eqInstruction` 中保留 `\text{[symbol]}` 占位，EQ 解析器据此判定指令结构不完整。

各数学转换器的 LaTeX 整理由[数学公式阅读表示](math-readability.md)描述。EQ 在完整静态转换后调用整理器。源指令、原始 XML 与二进制证据独立保留。

下划线、着重号和单双删除线保留默认/样式链继承及显式关闭值。正文读取分别使用 `<u>…</u>`、`<span data-emphasis="dot">…</span>` 和 `<s>…</s>`；非默认线型带 `data-style` 属性。先形成上下标组，再合并连续同装饰范围，因此相同下划线可包住完整 `z_{2}＋z_{1}`；样式或相关语言属性变化时保留局部标签。空白下划线保留原空格，字面 `_` 不改写成格式。Markdown/HTML 导出使用相同的 HTML 语义标签：没有空白的默认下划线直接使用 `<u>`，有空白的范围增加 `white-space:pre-wrap`，非默认线型保留样式。着重号根据源样式及东亚语言生成受限 CSS；未知样式保留属性，不猜测外形。具体字体、线形和像素排版不保证重建。正文字符保留来源跨度，生成边界单独标注。普通上下标去除首尾无格式空白；有装饰的空白保留。TAB 保留真实字符。段落标记属性不作为正文 run 格式继承，段落/单元格边框也不被推断为填空线。

普通运行文字按字符选择字体槽，`w:sym` 使用显式字体。字体表的内部关系将字体族、普通、粗体、斜体或粗斜体字面绑定到字体部件。遇到 PUA 时按需读取匹配的字面。混淆字体使用该条目的 `w:fontKey` 还原前 32 字节。解码证据包含字体部件、来源字节摘要及字形依据。已知符号字体的编码表记录版本、摘要和映射字节。文字、显式符号、数学运行及项目符号的候选读法有分歧时，阅读采用排序结果，来源对象的问题账本和映射证据保留规则、字符及字形定位。未知字符在正文保留 `[U+XXXX]` 标记，转换前的文字可在源图中读取。[Word 字体绑定](../../src/word-fonts.ts) · [字体绑定符号](math-readability.md#字体绑定符号)

Word 线程在当前 XML 子树上解释 OMML，从字段指令和字符区间解释 EQ。可见 OLE 对象经本地 OPC 关系定位部件，`word-math-jobs.ts` 按部件及对象类型复用本批解码结果。每个嵌入对象限 8 MiB。正文、诊断、预览引用和来源摘要绑定到该对象的源位置。

`word-embedded-object.ts` 读取 CFB 根目录的 `Equation Native` 或 `Contents` 流。`word-mtef-reader.ts` 和 `word-mtef-render.ts` 解码 MTEF v3/v5 字符、模板、嵌套槽、矩阵和修饰，`word-axmath.ts` 读取 AxMath 字符和可验证的布局记录。部分可解释的对象保留局部公式、未解释区间及流摘要。

MTEF provenance 分别记录 `mathematicalContent`、`sourceFullyParsed` 和 `fallbackRequired`。全部记录已解析但没有数学内容的源以 `empty-source` 区别于解码失败；未知尾部通过 `uninterpretedRanges` 保存偏移、长度、摘要和有界十六进制预览；按显式长度跳过的未知记录以同一结构保存其负载范围，并附 `recordStatus=skipped-record` 与 `recordTag`，其诊断另带 `payloadOffset` 与 `payloadByteLength`。跳过记录不写入 `failure_start`，`sourceFullyParsed` 由解码是否停止及是否读完全部声明字节决定。纯零尾部保留为 `ignoredZeroTailRange`，不据此宣称全部字节已经解析。诊断的 `offset` 相对 MTEF 起点，`streamOffset` 相对 Equation Native 流；Equation Editor v3 的单个顶层 LINE 或 PILE 在无其他解码诊断且成功消费顶层 END 时，尾部诊断记录该公式主体在 LaTeX 阅读串中的终点 `equationBodyTextEnd`。部分解码内容在问题账本和覆盖统计中保持 unresolved。

`word-axmath.ts` 静态读取 Equation.AxMath 的 CFB Contents。当前语法按 Unicode CString、392 字节设置、23 字节根记录和递归行记录定位；字符、分数、根号、上下标、左侧上下标、圆括号、绝对值及受测运算符生成 LaTeX。路径字形使用存储的显式 Unicode 字段。未知结构、变体、控制字符和截断槽位保留已解码内容、可见 partial 标记及 Contents 偏移。未知记录类型在声明零子记录且其后一字节为记录标记或终止符时，按已读取的记录头跳过并继续，并以 `recordStatus=skipped-record` 的诊断与独立的 `uninterpretedRanges` 范围保存该记录头字节；其余未知记录在该记录自身偏移停止。AxMath 对象始终保存有界原二进制证据；私有语法的字节处理完成与数学等价性分别记录，字体、颜色、路径外形和精确排版未重建。

`WordProjector` 根据同一源图生成正文、局部段落、表格和单元格、公式、来源映射及便携导出。责任叶保留唯一 disposition。正式阅读使用准入的文字或 LaTeX 表示。文字投影省略作为断行提示的软连字符 `U+00AD`，源图保留原字符。只含软连字符的 run 也随之省略，因此不会生成空脚标。已发布静态预览以 `[image body/pictures/1/image.png]` 原位引用，公式转换有损时附 `formula conversion incomplete`，普通嵌入对象的语义解释有缺失时附 `embedded object interpretation incomplete`。带诊断的预览保留对象的恢复入口。图片缺失、绘图残留、公式不可读或字段缺少保存结果时，标记含对应的 `recovery.txt` 路径。编号未解析时显示 `[list number unresolved]`，编号规则及源上下文通过 `index.txt`、问题账本和段落数据访问。标记路径相对于标题中的资源根，详情通过同目录的 `data.json` 访问。

原始 DOCX 的 `index.txt`、`issues.txt`、`coverage.json` 在首次窗口请求时依据完整源图分别生成。registry 记录各自的显示行块和对应图摘要。后续窗口验证图文件和所选块，按需读取显示行。

DOC 的 `normalization/report.json` 在原始二进制盘点之前列出归一化状态、转换证据和页图恢复入口。

默认 `data.json` 和 `source-map.json` 的文本窗口以源图摘要、阅读配方和资源路径绑定行索引。首次请求证据时，Word 线程在构建源图的同一任务内生成请求的索引，或从已存源图生成该索引。源图写入完成后，索引的生成或安装失败只影响请求该索引的读取，已校验的源图仍可供其他读取使用。正文来源映射复用正文布局，累计全局行号并按正文根对象输出来源跨度。存储将紧凑 JSON 记录分块并顺序写入内容寻址文件，按 JSON 结构计算各块在格式化视图中的行范围。窗口读取核对源图摘要和所选块的摘要，再按 Word 资源的 JSON 顺序、缩进和控制字符转义规则排版选定行。完整叶和导出仍各自应用投影和产物预算。

路径标记的引用由投影阶段记录所属对象、行范围与 `inline` 标志。导航资源通过 `index.txt`、`issues.txt` 和 `coverage.json` 发现。问题分组告警以字段保存 `impact`、`count` 和可定位的行范围，逐项原因与来源定位保存在问题账本。recovery 叶将每个地址绑定到打印该地址的行。便携文本在正文之后附资源图例，Markdown 与 HTML 链接到恢复资源，完整原因位于文末 Object notes。

具有网格坐标的表格使用形如 `[table 3x2]` 的尺寸标记，标记标出表格边界与行列数，相邻的表格各有自己的标记。坐标有序、通过结构检查、无合并且可容纳整行的多列表格在标记下使用管道表，首源行充当显示表头。普通单列表格在标记下每格保留文本行。跨行跨列及过宽表格使用 `rNcM` 坐标记录，合并锚点只出现一次，空单元格不生成记录，整行为空时保留该行首个位置的一条空记录。列之间可安全分行，长格指向完整单元格证据。生成的资源标记整体保留或交由完整单元格恢复。Word 保存每个阅读行与对应源单元格、对象的映射，嵌套表按独立块展开。直接指定的清底实色单元格背景以 `[cell background #00B050: r7c1:r9c5]` 显示在表格前。相邻同色单元格合并为坐标范围，最多显示 16 个范围。表格 `data.json` 的单元格记录保留全部已识别的直接背景色。单元格文字行单独保留源段落文字与编号，源图保留段落的大纲级别。便携导出保留各格完整内容。标题按直接/继承的大纲级别及样式名、样式 ID 生成 `#`；显式正文级别和空段不生成标题。列表保留解析编号和缩进；来源摘要包含段落样式与标题、列表语义。文本框内的根表格与嵌套表格按独立块复用表格投影，保留单元格来源范围和锚点覆盖；便携 HTML 在表格边界拆分段落，Markdown 列表中的表格及后续文字按同一列表项缩进。具有 wp:anchor 或 VML absolute 证据的浮动文本框在所属源段正文后展开，内联文本框保留锚点位置。空框省略，单段不超过 80 字符且可在一行完整呈现时使用 `[textbox: 内容]`，其它文本框用 `[textbox]` 和 `[/textbox]` 分行包围。绘图 locator 标识外层绘图容器，容器可以包含多幅图。各文本框按源顺序分别输出。无来源锚点的可见文本框加入正文末尾，锚定于独立故事的文本框保留在所属故事中。故事入口见 `index.txt`，便携导出同时保留文本框故事链接。

脚注、尾注和批注在锚点处采用 `[footnote 5: 内容]` 等形式内联可单行呈现且不超过 200 字符的单段内容。较长、分段或含独立资源的故事指向自身的 `reading.txt`，例如 `[footnote 5 footnotes/5/reading.txt]`。标记序号为源定义 ID。索引提供故事列表，内联的故事计入正文字符范围。内联故事内容中的 `|` 和 `]` 使用反斜杠转义，源字符与生成括号分别记录来源跨度。行首的保留标记形状若来自字面原文，增加反斜杠，来源范围记录转义后的坐标。保留带下划线、删除线或高亮的答题空白及下划线字符、全角空格。普通纯空白行省略。

行宽是优先折行宽度；Markdown 表格行、数字/单位词、生成标记及 URI 保持完整，总字节与行数预算仍限定投影。证据 XML 与恢复操作保留物理行。`meta.json` 的大型清单（如正文 story 的书签和分节）在阅读视图中将较小的记录排成一行；缩进不参与来源定位，字段值、数组次序和 `raw` 不变。

`coverage.json` 与读侧、导出的责任统计统一基于投影后的来源对象；worker 原始计数保留在 `sourceDispositions`。`readingImpact` 区分 blocking、degraded、deferred-visual 和 none。没有可用表示的未解析对象为 blocking，部分文字/公式或存在具体语义转换失败的对象为 degraded；只有保存预览、且没有已知语义转换损失的对象为 deferred-visual，表示仍需查看图片。`knownLossCount` 对 blocking/degraded 来源对象去重，再加无所属对象的显式损失 issue；纯视觉延后读取不计入已知损失。`reportedKnownLossIssueCount` 单独计显式标记的 issue，`semanticQuality` 由统一的已知损失计数决定。读侧摘要分别显示三种非 none 影响，不能只查看 blocking 判断是否存在损失。仅图片和已保存预览明确属于文字读取边界，不凭对象类型猜测其中有公式或文字；`textReadingBoundary` 单列 visual-only 数、可用预览数及正文外 story 的准入来源字符数。字符计数单位为 Unicode scalar，排除生成标记和结构分隔；正文外字符总数按来源对象去重，父 story 与嵌套文本框不重复累计。`unexplainedPartCount` 标明其包部件盘点口径，与正文责任计数独立。

对象 `data.json` 提供阅读影响、图片边界和有序恢复资源：已准入表示、域指令/嵌入证据、保存预览、文档布局；`containsPayload` 表示来源载荷是否可核对。`issues.txt` 按影响、代码统计次数及受影响对象，明细保留 route、nodePath；字体等元数据问题保持独立分类。

相邻独立公式的定界符之间插入一个生成空格，避免 inline 公式的结束 `$` 与下一公式的起始 `$` 拼成 display 标记；各自 inline/display 类型和公式内容保留。该空格不归属任何来源字符，source-map 将其所在行标为含生成内容。源标点、空白和普通文字中的美元符号保持原有文本身份。

表格中间的读取窗口回带表格尺寸和有界的标题上下文。管道表沿用显示表头。坐标表采用源文件标记的连续标题行，或按开头的纵向合并和横跨子标题的分组结构选取源行。窗口起始行仍受上方纵向合并值覆盖时，单独列出合并坐标和值。大型 DOCX 的正文行索引与完整源图投影都保存这些行号，续读游标仍指向正文中的下一行。

正文以 `<span data-color="…">` 标记可解析的有色文字区段。文字主题颜色从样式及主题部件解析，源运行属性保存在对象数据。空下划线样式和空运行不产生下划线标记。HTML 与 Markdown 导出保留粗体、斜体、有明确 RGB 的文字色、区分颜色的高亮，以及具备 HTTP、HTTPS 或 mailto 目标的外部链接。白色单元格底色保存在表格数据，其中非白色的直接填色进入正文坐标附注。正文中的字面标记、标题前缀与样式标签在与生成语法同形时带反斜杠，原文和转义后的阅读分别保存在源图与投影中。

具有 WordprocessingDrawing 锚点或 VML 绝对定位属性的图片随段落锚点出现，并标为 `[floating image …]`。锚点记录定位来源，文档布局页保留实际渲染位置。转换后的零字节媒体部件记录在恢复资源内。通过原始字段书签和主显示角色检查的 PNG 缓存图可作为已验证载荷发布。缺少可用预览时，正文标为转换后不可用，对象恢复资源给出布局索引。

Word 阅读配方标识为 `word-source-graph-v36`。配方版本参与资源绑定、游标和缓存身份检查。

自动编号的生成标记属于独立来源责任，段落文字仍分别计数。已解析的非空标记在空正文、空白答题行及带下划线空格前仍保留；已解析的空标记不生成替代符号。HTML/Markdown 仅移除由当前段落列表结构重新生成的前缀，保留表格单元格、标题及嵌套文本框的来源编号。字母编号采用重复同一字母的序列（26=Z、27=AA、28=BB）。确定型序号在格式范围内解析：`decimalZero`、upper/lowerLetter、upper/lowerRoman、`decimalFullWidth`（U+FF10-U+FF19）、`decimalEnclosedCircle`（1-20 用 U+2460-U+2473，21-35 用 U+3251-U+325F，36-50 用 U+32B1-U+32BF）与 `decimalEnclosedParen`（U+2474-U+2487）；`chineseCounting`、`chineseCountingThousand` 与 `japaneseCounting` 共用同一分组实现，零位记 `〇`，10-19 写出前导 `一`，值限于 1-99999999。`taiwaneseCountingThousand` 使用 `零` 和 `萬`，10–19 省略前导 `一`，在 0–999999 之间生成数字，1,000,000 起保留编号模板的字面文字。上述选择随每个生成的标记记入 `numbering.provenance.levelFormats`；超出这些边界的值（圈号 50 以上、括号号 20 以上、其他拼写格式超出各自范围）保持 unresolved。不认识 `%N` 的格式、越界引用（如 `%10`）或缺失等级保留其余等级的替换结果，仅把该 `%N` 写成可见占位 `[#N?]`，记入 `unresolvedLevels` 并使 `status=partial`；只有当前等级自身的 `isLgl`、`lvlPicBulletId` 或样式链接缺陷才清空标记（`markerFatalCodes`、`status=unresolved`），参与标记的其它等级出错不再影响该标记。`bullet` 的 `lvlText` 私用字符按等级的运行属性解析字体，并用同一套嵌入字体或编码表证据生成 `resolvedMarker`。采用的映射存入 `numbering.provenance.symbols`，未解码的字符以 `[U+XXXX]` 占位并记入 `NUMBERING_SYMBOL_UNRESOLVED`。无法解释的编号仍保留计数状态及 `NUMBERING_*` 问题；有序列表结构和未知原标记分别保留。

## 资源和生命周期

原始 DOC 的字段准入读取顶层表格单元格的段落边界和经过校验的 PAPX 表格深度。规范化图中，直接位于正文段落或单元格段落的空书签边界可以绑定通过原始来源校验的字段对象。

解析入口按容器内容识别 DOC/DOCX，扩展名不匹配不会单独阻断读取。后缀为 `.doc` 的 DOCX 直接建立原始 OOXML 源图，资源 `source.format` 与 `original.docx` 使用实际格式，文件别名仍保留原文件名。CFB 非零 header CLSID 等可恢复缺陷作为原始盘点与阅读 warning 保留，原始字节不改写。

Word URI 使用 `docio://<文档别名>/<类型化资源路径>`，例如 `docio://2022离散.docx/reading.txt`。别名保留可见 Unicode 字符；空白、控制字符和需要转义的 ASCII 字符（如 `%`、`#`、`?`）使用百分号编码，解析时对别名解码一次。别名通常取文件名，同名来源增加目录或数字序号；注册记录仍以 provider 身份和来源摘要隔离。URI 解析后重新通过宿主 provider 授权、快照和版本检查。普通别名读取选择当前版本；`versions/N/` 路径读取已登记的历史版本。

常用资源：

| 路径 | 内容 |
|---|---|
| `reading.txt`、`body/reading.txt` | 当前正文 |
| `index.txt`、`meta.json` | 源内容导航、来源和 story |
| `data.json`、`source-map.json` | 源图及正文来源映射 |
| `issues.txt`、`issues.jsonl`、`coverage.json` | 完整问题与作用域计数 |
| `body/paragraphs/N/reading.txt` | 局部源段落 |
| `body/tables/N/grid.txt`、`cells/N/reading.txt` | 表格预览、完整源格 |
| `body/equations/N/latex.txt`、`candidate.txt` | 已生成 LaTeX、显式候选诊断 |
| `body/objects/N/latex.txt` | 嵌入公式的 LaTeX；未知部分的诊断位于 data/recovery 资源 |
| 对象的 `data.json`、`source.xml`、`recovery.txt` | 对象结构、保留命名空间绑定的重序列化片段（复杂字段为分隔符范围）、恢复步骤 |
| `body/field-fragments/N/data.json` | 跨段复杂字段在后续段落中的片段 |
| 图片/对象的 `image.png` | 保存媒体或对象预览的虚拟资源地址。看图可返回经验证的源图格式，显式 PNG 导出返回 PNG |
| `headers/N`、`footers/N`、`textboxes/N` | 独立 story 的资源族 |
| `footnotes/ID`、`endnotes/ID`、`comments/ID` | 源 w:id 对应的 story；ID 不代表显示注号 |
| `review/reading.txt`、`review/changes.json` | 显式审阅与来源修订 |
| `original.docx`、`original.doc` | 原件导出入口 |
| `normalization/report.json`、`legacy/objects/N/data.json` | DOC 转换前盘点和归一化状态 |
| `legacy/objects/N/latex.txt` | 原始 DOC 存储中的公式及诊断；活引用、正文对应位置未确认 |
| `legacy/fields/{reading.txt,index.txt,data.json}` | 原始 DOC 主 story 字段及来源 CP、ObjectPool 映射、可见性准入与公式；各字段另有 `legacy/fields/N/{reading.txt,latex.txt,data.json}` |
| `binary/reading.txt`、`binary/body/reading.txt` | 原始 DOC 主 story 静态正文；图及来源映射独立于规范化 OOXML |
| `binary/{data.json,source-map.json,coverage.json,issues.txt,issues.jsonl,diagnostics.txt}` | 原始二进制图、正文 CP/流字节映射、覆盖和诊断 |
| `binary/{index.txt,meta.json,review/reading.txt,review/changes.json}` | 原始正文导航、元数据及审阅视图 |
| `binary/body/.../data.json`、`reading.txt`、`image.png` | 原始 DOC 静态兜底对象与已准入缓存图片；路径与规范化 OOXML 对象分开 |
| `layout/index.txt`、`layout/meta.json` | 实际派生 PDF 页数、页面入口和限制 |
| `layout/pages/N/image.png`、`native.txt`、`reading.txt` | 渲染页图、派生 PDF 原生文字、派生 PDF 的页文本阅读和图像恢复入口 |
| `layout/recovery.txt` | 已记录的布局错误、静态对象预览和原件导出操作 |

DOC 在 Office 归一化前由 Node Office 子进程运行 `word_legacy`。`doc-binary-source.ts` 以共享 CFB 读取器检查目录和流分配，`doc-object-pool.ts` 按目录名称顺序盘点 ObjectPool，`doc-binary-inventory.ts` 组合存储信息和主 story 字段，`doc-binary-operations.ts` 写入 `legacy.json`。CFB v3 末扇区不完整时，共享分配图验证缺失字节只处于未使用的末扇区填充，再以原件摘要读取声明流。总活引用数和规范化保真度保持明确 unknown；原始实例的结构绑定与可见性按字段单独记录，与转换后的 OOXML 源图分开。字段准入依据保存结果结构和可验证的源格式，不验证保存结果新鲜度或对应像素在 Word 视图中的可见性。归一化受阻时，已盘点的原来源仍能通过报告和 legacy 资源读取。原文件始终只读。

原始 ObjectPool 的 Equation Native 及由结构化 ProgID 确认为 AxMath 的 Contents 流在盘点时独立转译。流分类与存储查找使用 CFB 目录名比较键，产物保留目录中的实际名称。字段绑定使用直接归属于该存储的 Equation Native 流。每个存储保留 LaTeX、错误、原始 DOC 摘要、完整流路径、流偏移和有界原字节。某个流失败不会阻断其他存储盘点。这些公式不按数量差或存储顺序替换规范化正文中的对象；`legacy/objects/N/latex.txt` 带存储证据边界，完整正文导出另附 `legacy-storage-evidence.json`。

原始主 story 字段盘点由 `doc-fields.ts` 按 PlcfldMom 的 CP 顺序处理。字段到 OLE 存储的绑定逐层验证字段控制符、FIB/CLX 中的活动 PCD、零 PCD.PRM、CHPX FKP 与有界 SPRM，再以字段控制符的 `sprmCFSpec`、`sprmCPicLocation` 等直接属性确定 `ObjectPool/_N`。识别的直接 CHPX 还允许 `sprmCHpsBi`（`0x4A61`）范围内的复合文字字号；右缩进 `0x840E`、左缩进 `0x840F`、首行缩进 `0x8411` 属于可核验段落格式。存储中的 Equation Native 可解码为该字段的公式证据；字段路线保留 CP、PLC/CHPX 字节来源、存储路线及诊断。多个字段声明同一缓存 CP 时不准入任意一个。字段阅读合并同代码、同消息的库存诊断并显示次数，完整证据保留在 `legacy/fields/data.json`；正文资源使用相对路径，便携导出改写为本地 evidence 路径。

OLE 保存结果的可见性与当前正文准入由 `doc-styles.ts` 的有界 profile 分析：检查 STSH 样式链、PAPX 段落边界、CHPX 直接格式和零 PCD.PRM；PAPX 中的 `sprmPDyaLineSpacing` 操作数按 LSPD 规范校验（dyaLine 限定 [0000,7BC0] 或 [8440,FFFF]、fMultLinespace 限定 0/1），并把 dyaLineRaw、fMultLinespace 与 exact/multiple/minimum 模式记入可审计证据；验证后的段落网格开关（`0x2447`）、网格右缩进调整（`0x2448`）及东亚字体垂直对齐（`0x4439`）作为段落布局证据；仅完整验证且 saved-result 范围状态一致的字段标记为 `accepted` 或 `excluded`，其余为 `not-established`。字段末端的 dirty、edited 和 locked 位被记录为保存结果状态，不触发字段计算或新鲜度判断；可见性分析也不核对该字符是否在页面图像中可见。这是源内容准入证据，不执行域指令，也不验证 Word UI 呈现。`doc-binary-graph.ts` 在 OLE 字段身份映射为 `mapped`、准入为 `accepted`，且缓存结果恰为一个 U+0001 字符时，将字段公式纳入原始正文；excluded 字段不会进入正文，未准入映射的对象保留为未解析责任项。原始字段资源仍显示对应证据和准入状态。

原始 `QUOTE` 的单个 U+0001 保存结果还可绑定 `Data` 流中的 PICF 缓存图片。`doc-picf.ts` 和 `doc-picf-png.ts` 从直接 CHPX 的 `CPicLocation` 验证 PICF、OfficeArt 容器、FBSE、BlipPNG 和 PNG 范围；默认继承宿主配置的 `maxInputBytes`、`maxImageBytes` 与 `maxImagePixels`，OfficeArt 嵌套深度默认 16、记录上限 512、PNG chunk 上限 4096。当前 profile 处理 MM_SHAPE 平面图片、一个内嵌 PNG、非隔行 RGB8 及受限 chunk 类型，验证 CRC 与精确解压长度。内联 BLIP 属性的 fComplex/op 按该记录语义忽略；只有唯一主显示 `pib` 属性才准入正文图片，其他资产保留证据和未确认角色。多字段复用图片按 PICF 缓存解码，唯一载荷及序列化结果受 `maxArtifactBytes` 预算约束。

图片可见性使用保存结果的同一有界样式检查，未知状态记为 `not-established`。`doc-field-picture.ts` 核对主显示角色和准入状态。`word-cached-picture.ts` 为原始图和书签绑定的归一化图共用载荷身份、字节和像素预算、尺寸检查，生成由原字段标识和 PNG 摘要定位的按需预览。`doc-picf.ts` 同时读取 OfficeArt 图片裁剪属性，保留定点裁剪所表示的四边比例。原始二进制图保留 PICF、OfficeArt 和 PNG 字节范围，预览使用已准入的字段图片作为来源。

`doc-eq.ts` 为无缓存分隔符的原 DOC EQ 建立独立的显示准入。它保留原 CP、FFN 字体表、样式链及逐字符 CHPX，按有效字体槽、显式 Symbol 字符、上下标和位移生成指令及覆盖完整指令的样式范围；符号生成的分隔符作为 EQ 字面字符转义。指令与样式的规范 JSON 摘要参与副本复核和导出证据。未知格式、字体、大小写转换、非零 PRM 或混合隐藏/删除状态不会生成准入公式；显式位移及未支持语法保留 partial。原始二进制正文只显示顶层已准入 EQ，嵌套子字段保留证据而不重复输出。

在 Office 归一化之前，Node Office 子进程通过 `doc-bookmarks.ts` 为复核通过的原字段生成来源身份标记。`cfb-file.ts` 以追加校验模式读取 CFB v3，`cfb-append.ts` 扩展 regular `Table` stream 时按需追加扇区：FAT 不足以覆盖新扇区时追加 FAT 扇区并将其 id 按 DIFAT 顺序写入头部 109 项数组或 DIFAT 扇区，必要时追加新的 DIFAT 扇区并更新头部 FAT/DIFAT 计数字段。`doc-bookmark-tables.ts` 编解码 `SttbfBkmk`、`PlcfBkf`、`PlcfBkl`。准备过程更新对应 FIB 项，重新解析生成的副本并逐字节验证其余流与 Table 原前缀，再复核原件摘要后写出副本。prepared 结果的 `allocation` 分别记录追加的数据扇区数与追加的 FAT/DIFAT 扇区数。写入前按 UTF-16 单元长度和单字符大写比较验证目录树顺序及名称唯一性，检查流分配无别名，并拒绝活动文本字节与将修改的 FIB 区域重叠的文件。OLE 字段在映射和准入通过、缓存结果为单个 U+0001 时核对原 Equation Native 流摘要和 fresh 解码结果。完整解码的公式和仅有顶层 END 后未解释尾部的 Equation Editor v3 已解码公式主体均可取得唯一 hash 书签。EQ 字段以原 CP、指令及样式摘要独立复核，语法未完整解释的已准入 EQ 也保留身份书签。缓存图片在重新读取源字段、验证主显示角色、可见性及完整 PNG 身份后取得 `dshPic_` 书签；数据流逐字节保留。结构不在受支持范围时 preparation 为 unavailable；已有书签端点与候选边界相同的字段单独跳过。候选数超过 `maxWordBookmarkFieldCandidates`（缺省与 `maxWordBinaryFields` 相同）时按源 CP 顺序保留前 N 个，省略与降级计数写入 `candidateAccounting`、`knownLosses` 及 `DOC_BOOKMARK_CANDIDATES_TRUNCATED` 诊断；复核中新鲜准入为 `not-established` 或 EQ 表示不一致的候选只跳过该字段并记逐条诊断与聚合 `DOC_BOOKMARK_CANDIDATES_DEGRADED` 已知损失；候选的 Equation Native 流超过单流上限（`maxWordBookmarkEquationBytes`，钳制 1 MiB）时单独拒绝该候选（`DOC_BOOKMARK_EQUATION_STREAM_REJECTED`，计入 `rejectedEquationStreamCandidateCount`），累计唯一流字节超过 `maxWordBookmarkEquationTotalBytes`（缺省 128 MiB，与同类累计公式预算同量级）时该候选记 `DOC_BOOKMARK_EQUATION_TOTAL_DEGRADED` 并计入 `degradedEquationTotalBytes`，其字节不再占用预算，已通过复核的候选保留书签；而结构、指令身份、来源哈希不符或新鲜准入为明确排除状态时整份 preparation 仍失败。

目录名比较按 UTF-16 单元长度排序，再逐单元比较 Unicode 简单大写。`ᾀ` 与 `ᾈ` 的比较键相同；`ß` 的比较键保留该单元；代理单元逐个保留。该比较键用于维护目录树顺序、检测重复同级名及查找存储路径，实际目录名称仍逐字节保留。

`word-scan.ts` 将准备副本交给 Office 归一化；副本归一化出现受控转换失败时会重试原件。prepared copy 元数据携原件与副本摘要，连同已存的原始盘点一起交给读取线程。`word-original-fields.ts` 仅通过唯一书签名/id 对和 main document body 中同一直接父段落内的范围建立对应；已有公式替换要求范围含一个直接 OMML `oMath`，其余只可为纯空格式 run。绑定的 Equation Editor v3 公式在正文显示已解码主体，未解释尾部保留在对象、恢复入口和问题账本中，阅读表示记为 `partial` 并附恢复路径。原 EQ 还可在同段的明确空书签范围内创建字段对象；完整静态解释生成 LaTeX，其余保留 unresolved 责任。同段书签共享一份结束标记索引，范围只遍历两个端点之间的子节点。再次读取已完整验证的部件时仍校验 XML 结构、深度及文本预算，不重复累计整包节点数。原字段跨节点区间、段落可见性、子对象 XML 顺序和工作预算均参与检查，prepared mapping 的条数预算与 `maxWordBinaryFields` 共用同一缺省值（当前 200000）；新增字段最后按 XML 位置并入段落。范围内含 `oMathPara` 包装或其它实质节点、边界不唯一或源公式未通过准入时，normalized 表示保留原样并记录拒绝原因。已有公式对象保留 normalized locator，空范围创建的字段对象则以两个书签边界为其 XML 证据（`sourceXmlKind=reserialized-bookmark-range`），`source.xml` 明示该来源区别；两类对象均附原字段 locator。新增 reading representation 的 `sourceId` 指向对应图对象，provenance 记录原字段/公式流或 EQ 指令摘要、书签验证和两侧摘要及 locator。此对应覆盖通过显式书签验证的字段对象；内容解释与全篇规范化、视觉等价性分别保持未核验。

缓存图片的归一化绑定同样限定 main body 直接段落和唯一书签范围，要求一个可见图片对象指向已解析的本地零字节媒体。范围可为单 drawing run，或精确的 separate、drawing、end 三项；后者还核对同段完整 QUOTE 字段的起止范围、分隔符、唯一结果对象与可见性，拒绝额外内容、嵌套字段和未核验的标记样式。原正常媒体不被替换。绑定后的图片对象保留 normalized locator、媒体空文件诊断和对象身份，另附原 DOC 图片及书签对应证据；`original-field-bindings.json` 携图片摘要和 PICF 偏移。图片送达仍与语义理解、视觉核验分开。

DOC 归一化失败或请求原始二进制资源时，Node Office 子进程执行 `word_binary`。`doc-binary-pieces.ts` 从原 CFB 的 FIB/CLX 验证文本片段的版本、CP 和字节界限，`doc-binary-graph.ts` 读取活动主 story。字段控制符及指令不作为普通正文，保存结果中的普通文字按字段栈保留，对象公式按上述来源映射和准入规则处理。CP 与 WordDocument 流字节范围记录于 locator。压缩文本按 `[MS-DOC] 2.9.73 FcCompressed` 解码 `0xA0–0xFF` 及 `0x82–0x9F` 的 24 个已定义字节；`doc-binary-symbols.ts` 经 `SttbfFfn` 和 `PlcfBteChpx` 解码 `U+0028` 上的 `sprmCSymbol`（`0x6A09`）以及运行字体有编码表依据的 BMP 私用字符。未解码的 PUA 在正文保留显式码点标记，未解码的 `sprmCSymbol` 另记 `DOC_BINARY_SYMBOL_UNMAPPED`；对象占位、表格边界、未解释控制字符及 `0x80–0x9F` 中 8 个未定义字节显式标记；未映射 ObjectPool 存储不会被推定为当前位置公式。生成诊断在 source-map 标为 generated。未知 FIB/损坏文本片段产生来源诊断。该路径只提供有界主 story 静态读取：其它文本的隐藏/删除状态、格式、表格语义及其它 story 不随字段局部准入而解析，布局和分页由独立路径提供。

DrawingML/VML drawing 内的图片和文本框分别保留为来源对象或 story。若同一 drawing 还含独立 shape、connector、chart、diagram，或没有可选 fallback 的未解析 AlternateContent，则额外登记一个 opaque 残留责任对象；其 `drawingResiduals` 记录各未解析实体的标签和 locator；所属 opaque 对象的 `source.xml` 可从包内重建，残留图形整体至多生成一个额外正文 marker。图片自身的裁剪/效果和承载文本框的边框几何归属已表示载体，不作为独立残留实体；其余图形语义未重建。

源图在单一无文字、替代说明和超链接的矢量残留上记录 `drawingDecoration`。其依据为显式装饰标记，或置于文字后方的水平细矩形。细矩形检测要求宽度至少 72 pt 且高度至多 1 pt，采用 DrawingML 的 `behindDoc` 与 `wrapNone`，或 VML 的绝对定位与负 `z-index`。标题投影过滤这些残留的标记，只含装饰的标题段按空标题处理。对应的源对象、恢复入口及问题账本记录仍可访问。

非环绕的浮动绘图残留在 `layout` 中记录锚点段落及依据。DrawingML 使用直接的 `wp:anchor` 与 `wp:wrapNone`，VML 使用单个绝对定位形状及 `w10:wrap type="none"`，样式的环绕声明需与其一致。阅读和导出将残留标记按源顺序排列在锚点段落正文之后，源对象位置、恢复 URI 与源映射继续指向原始绘图。

DOC 的瞬时归一化失败生成的 fallback 保留失败类型并在登记中置 `retryNormalization`；原路径首窗口读取触发 native retry，并为重试产生的新私有状态分配版本。固定到旧版本的读取继续使用其已保存的源图。规范化图、原始二进制图和 legacy 盘点分别以 `graphArtifact`、`binaryGraphArtifact`、`legacyArtifact` 保存。`binary/` 图片读取及便携导出使用原始二进制图的字段和图像身份。

Word 源图把预览保存为计划。`artifact.source` 记录包内 part 或 DOC 原字段及转码后端，图像证据保留源格式、字节数、SHA-256、源尺寸和预览尺寸。DrawingML 的 `srcRect` 和同一填充中的 `stretch/fillRect`、VML 图片裁剪和原始 DOC 的 OfficeArt 裁剪按图片实例分别记录。PNG、JPEG、GIF 和 WebP 的原图检查读取容器结构和尺寸。`WordSourceEvidence.original` 在交付无裁剪原图时重新核对源字节数、摘要、媒体类型和显示尺寸。便携导出为这些资产使用实际格式的文件后缀。

显式 PNG 导出和需要裁剪或转码的预览按需生成 PNG。读取线程使用 Sharp 解码位图首帧并应用方向元数据，再按实例裁剪；BMP 的位图解码使用 TypeScript。Windows x64 和 ARM64 上的 WMF/EMF 由 Office 子进程的 `render_static_image` 核对来源并调用带字体检查与进程私有注册的 GDI+；其他平台的 WMF/EMF 在读取线程内由 `metafile-svg` 转为 SVG 后经 Sharp 栅格化。`WordSourceEvidence.preview` 校验生成的 PNG 尺寸，以源摘要、字节数、后端及其版本标识、尺寸和裁剪组成的键登记内容寻址产物。同一预览计划的并发读取共用一次生成。

服务结合登记 key 与资源路由定位窗口内容。持久化叶采用内容寻址的产物名，`binary/body/reading.txt` 等按需投影采用源图身份及投影选项摘要，动态元数据采用其所呈现的依赖和状态摘要。DOC 原生解析重试生成新的编号版本，固定到旧版本的 URI 继续使用其保存的源图。DOC 清单、meta、normalization report 和 `diagnostics.txt` 的文本读取在所选私有版本内保存首次物化的行内容，后续分页沿用这些固定行号。`layout/recovery.txt` 保留当前诊断状态。规范化图重试期间，原始二进制和字段盘点继续使用各自的产物身份。投影发布前核对来源图，拒绝写入旧图的计算结果。`WordResources.current` 在发布前核对来源版本，失败诊断包含检查阶段、版本短摘要、版本相等状态及大小对比。

资源根目录为 `.agents/docio/resources-v7`。registry 保存正文索引、源图、证据索引、图像和投影的内容地址。大型 DOCX 正文索引在字节预算内保存分批投影已准入的包内图片预览计划。后续 `read_image` 校验索引与源快照的身份，以记录的包部件、摘要、尺寸及裁剪信息交付图片。预览路径未命中索引时使用完整源图。需要完整源图时，线程写出 `word-graph.jsonl` 和本次请求所需的投影文件。宿主通过 `registry.putFile` 校验并安装文件，再在 mount 的锁内登记指针。完整正文投影使用 `reading.json`，超出其预算时保留源图。`doc-binary-artifacts.ts` 在子进程的私有任务目录分批写入 `word-graph.json`，并用 `word-manifest-v1` 记录图的路径、大小和摘要。宿主验证产物，再将图转存为行式存储。别名更新在跨进程锁内完成来源复查，先提交私有状态，最后替换公开指针。`window.next.file_path` 与 `window.next.offset` 固定续读版本和起始行号；宿主再次缩小窗口时按该路径复算窗口。

每个服务实例按 mount 和内容寻址 artifact 复用已解析且深度冻结的 Word 源图、持久文字投影；LRU 至多保存 8 项，累计计费上限为 `cacheMaxBytes` 与 `maxArtifactBytes` 的最小值。计费采用产物字节与遍历后的保守对象/字符串估算中较大者，超过上限的图仅在当前请求中持有；实际引擎堆占用随结构变化。每次复用仍重新读取文件并验证路径、大小和 SHA-256，源图同时复核来源摘要。持久叶的 `wordReadSummary` 绑定源摘要和 graph artifact，并携带责任统计与原始字段标志，使暖读可验证图身份而无需展开全图；续读使用已登记的行式投影，不重新计算全部行的摘要。窗口只复制返回的引用、告警和统计元数据，服务关闭释放缓存。资源绑定继续对来源做授权、快照及版本校验；已有注册按需读取经过摘要验证的 `source.bin`，首次创建注册时取得源快照字节。

模型正文投影与便携导出共用 `projectWordDocument`（`word-projection-model.ts`）构建的单次语义块与表格模型，分别交由 `word-render-text.ts` 与 `word-render-portable.ts` 渲染阅读流、HTML 和 Markdown。便携导出通过 `prepareWordPortableExport` 在一次投影会话内收集引用并在本地路径映射完成后按请求格式渲染；全文证据复用来源所有权，仅为过滤掉未准入表示的对象创建包装，局部导出仍裁剪对象和 story 范围。非图投影的 Word 文本叶（如遗留字段或问题清单）导出 HTML/Markdown 时复用 `portable-text.ts`。

同一 mount 的并发首读合并为一次扫描；正文投影完成时一并登记图摘要和对象级损失标志。读取 DOCX 的 `meta.json` 时，registry 校验图文件全长和 SHA-256，仅保留 JSONL 第一条记录。故事根数、书签与分节来自该图头；质量标志只在图摘要匹配时使用。图或标志不匹配时按当前图投影。其余扫描结果在 registry 锁内登记，已有源图且不是刷新时保留既有登记，随后的读取从登记的产物加载。暖读仅需图摘要时以 1 MiB 缓冲区分块校验产物 SHA-256。一次便携导出的预览和本地证据共用图索引，图片仍独立验证字节摘要；被选对象的 XML 在一次请求中从包内取回，写为 `evidence/<对象路径>/source.xml`，对应 `data.json` 的 `sourceEvidence.relativePath` 指向该文件。`package-part` 嵌入来源在导出时从已存包读取并核对包摘要、字节数与 SHA-256。导出证据压缩把 JSON 中以 base64 重复的内嵌字节替换为指向包内同内容二进制文件的 `bundle-file` 引用，在解析所得 JSON 上按需复制改变的路径，未变分支复用该解析结果；源图视图按只读方式消费。

布局由 Office provider 或 Kit 生成 PDF。页图和派生页文字分别使用与原 PDF 共用的 [物理页图渲染器](images-and-office.md#pdf-物理页图) 和 [Node PDFium 原生文字提取器](resources-and-reading.md#pdf-原生文字)。`native.txt` 保留原始提取顺序，`reading.txt` 使用页文本投影，其中同一横排中文行内有位置证据的字体片段按字形排列。页面目录用布局 PDF 的实际页数，保存的 PDF 固定该次布局，各页图片可独立取得。缺字体和字段求值等限制随 image DTO、模型 text block、重放 metadata 与导出 manifest 传递。文档级页面发现保持 `mapping=unknown`。

普通 JSON 阅读导出为 `word-reading-v1`，包含可直接消费的 text、块级语义/行范围和审计文件路径；完整源图通过显式 `data.json` 资源取得。局部导出沿有序子对象及 `attributes.storyRef` 纳入可达 story 的来源对象、表示和问题，再裁剪来源映射与 package inventory；无引用关系的 story 保持在选定作用域之外。HTML 具有完整 html/head/body 文档结构，标题、列表和表格分别使用 h1–h6、ol/ul/li 和带 rowspan/colspan 的 table；空段落不生成 p。Markdown 使用标题、列表和以源首行作为显示表头的管道表，合并或结构复杂的表格使用 HTML；列表渲染对无序项使用 `- `，对符合 CommonMark 十进制格式的编号（如 `1.`、`2)`）使用对应有序列表项，对中文顿号、括号、字母、罗马数字等其他已解析标记以及未解析标记直接保留原标记与安全缩进（避免叠加额外 `1.` 或触发 4 空格代码块）。预览图片在源位置生成 img/Markdown 图片引用；文本导出的 `Resources:` 附录按来源路由保留每处资源出现位置。Text/Markdown/HTML 默认复制图片和正文引用的本地证据，失败记录进入正文及问题账本。`source` 导出接受原生文件路径、原件 URI 或对象 `source.xml`，分别标明原字节和重序列化证据。

## 公式阅读与排版

生成的 LaTeX 片段面向 Unicode TeX 引擎以及 amsmath、amssymb 和 unicode-math。最终字形依赖数学字体和源语言字体。

公式字符映射表的来源与许可见[第三方通知](../../THIRD_PARTY_NOTICES.md)。
